//! The mail database: its own SQLite file next to the Teams cache, with its own
//! `user_version` and migration list (`docs/fork-mail.md`).

use std::collections::{BTreeSet, HashMap};
use std::path::{Path, PathBuf};
use std::sync::{Mutex, MutexGuard};
use std::time::Duration;

use chrono::{DateTime, TimeZone, Utc};
use graph::{
    Importance, MailAddress, MailBody, MailChange, MailFolder, MailMessage, WELL_KNOWN_FOLDERS,
    WellKnownFolder,
};
use rusqlite::{Connection, OptionalExtension, Transaction, params};

use crate::error::{Error, Result};

pub const MAIL_DATABASE_FILE: &str = "mail.sqlite3";
const MIGRATIONS: &[&str] = &[
    include_str!("migrations/0001_initial.sql"),
    include_str!("migrations/0002_drafts.sql"),
    include_str!("migrations/0003_files.sql"),
    include_str!("migrations/0004_reply_to.sql"),
    include_str!("migrations/0005_draft_file_removals.sql"),
];
const BUSY_TIMEOUT: Duration = Duration::from_secs(5);
const MAX_LISTED_SENDERS: usize = 3;
pub const HIGHLIGHT_START: char = '\u{1}';
pub const HIGHLIGHT_END: char = '\u{2}';

/// The mail database and the files SQLite keeps beside it, for sign-out to remove.
/// The Inbox unread count a mail database holds, for the rail badge before Mail opens. Opens
/// the file read-only and never creates or migrates it; `None` when there is none yet.
pub fn cached_inbox_unread(path: &Path) -> Result<Option<u32>> {
    if !path.is_file() {
        return Ok(None);
    }
    let connection = Connection::open_with_flags(
        path,
        rusqlite::OpenFlags::SQLITE_OPEN_READ_ONLY | rusqlite::OpenFlags::SQLITE_OPEN_NO_MUTEX,
    )?;
    let count = connection
        .query_row(
            "SELECT unread FROM folders WHERE well_known = 'inbox'",
            [],
            |row| row.get::<_, u32>(0),
        )
        .optional();
    // A file of an older or newer layout, or one still empty, simply has no count.
    Ok(count.ok().flatten())
}

pub fn mail_database_files(folder: &Path) -> Vec<PathBuf> {
    ["", "-wal", "-shm", "-journal"]
        .iter()
        .map(|suffix| folder.join(format!("{MAIL_DATABASE_FILE}{suffix}")))
        .collect()
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct FolderRow {
    pub id: String,
    pub parent_id: Option<String>,
    pub name: String,
    pub well_known: Option<WellKnownFolder>,
    pub unread: u32,
    pub total: u32,
    /// 0 for a top-level folder.
    pub depth: u32,
}

#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct FolderSync {
    pub next_link: Option<String>,
    pub delta_link: Option<String>,
    /// Set while a round that started from scratch runs: what it sees is marked with it.
    pub round: Option<i64>,
    /// Milliseconds: the start of that round's window.
    pub round_since: Option<i64>,
}

/// Where a list page ends: the next page starts after it.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Cursor {
    pub received: i64,
    pub key: String,
}

/// One list row, prebuilt: a conversation when grouped, else a message.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ListRow {
    /// The conversation key when grouped, else the message id.
    pub key: String,
    pub latest_id: String,
    pub senders: String,
    pub subject: String,
    pub preview: String,
    /// Milliseconds since the epoch.
    pub received: i64,
    pub count: u32,
    pub unread: u32,
    pub flagged: bool,
    pub has_attachments: bool,
    pub high_importance: bool,
}

impl ListRow {
    pub fn cursor(&self) -> Cursor {
        Cursor {
            received: self.received,
            key: self.key.clone(),
        }
    }
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SearchRow {
    pub message_id: String,
    pub folder_id: String,
    pub conv_key: String,
    pub subject: String,
    pub sender: String,
    /// Matches wrapped in [`HIGHLIGHT_START`] and [`HIGHLIGHT_END`].
    pub snippet: String,
    pub received: i64,
    pub is_read: bool,
    pub flagged: bool,
    pub has_attachments: bool,
}

/// A message as the reading pane shows its header.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct MessageDetail {
    pub id: String,
    pub folder_id: String,
    pub conv_key: String,
    pub subject: String,
    pub preview: String,
    pub from: MailAddress,
    pub to: Vec<MailAddress>,
    pub cc: Vec<MailAddress>,
    /// Milliseconds since the epoch.
    pub received: i64,
    pub is_read: bool,
    pub flagged: bool,
    pub has_attachments: bool,
    pub high_importance: bool,
    pub is_draft: bool,
    pub web_link: Option<String>,
    /// Where answers go when the sender asked; empty: to the sender.
    pub reply_to: Vec<MailAddress>,
}

/// What a page of changes did to the folder.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Applied {
    pub upserts: usize,
    pub removals: usize,
    /// Unread messages the database did not hold before: candidates for a notification.
    pub new_unread: Vec<String>,
}

pub struct MailStore {
    connection: Mutex<Connection>,
    /// Counts triage changes and their replies from Outlook, so a read of Outlook's state that
    /// was out while one happened can be told apart and dropped.
    pub(crate) triage_epoch: std::sync::atomic::AtomicU64,
}

fn millis(time: DateTime<Utc>) -> i64 {
    time.timestamp_millis()
}

pub fn from_millis(value: i64) -> DateTime<Utc> {
    Utc.timestamp_millis_opt(value).single().unwrap_or_default()
}

pub(crate) fn address_lines(addresses: &[MailAddress]) -> String {
    addresses
        .iter()
        .map(|address| format!("{}\t{}", address.name, address.address))
        .collect::<Vec<_>>()
        .join("\n")
}

pub(crate) fn parse_address_lines(text: &str) -> Vec<MailAddress> {
    text.lines()
        .filter_map(|line| {
            let (name, address) = line.split_once('\t')?;
            Some(MailAddress {
                name: name.to_owned(),
                address: address.to_owned(),
            })
        })
        .collect()
}

const DETAIL_COLUMNS: &str = "id, folder_id, conv_key, subject, preview, sender_name, sender_address,
    to_list, cc_list, received, is_read, flagged, has_attachments, importance = 2, is_draft, web_link,
    reply_to_list";

/// Outlook's preview keeps the body's line breaks; a row shows it on one line, as Outlook does.
fn one_line(text: String) -> String {
    if !text.contains(['\n', '\r', '\t']) {
        return text;
    }
    text.split_whitespace().collect::<Vec<_>>().join(" ")
}

fn detail_row(row: &rusqlite::Row<'_>) -> rusqlite::Result<MessageDetail> {
    Ok(MessageDetail {
        id: row.get(0)?,
        folder_id: row.get(1)?,
        conv_key: row.get(2)?,
        subject: row.get(3)?,
        preview: one_line(row.get(4)?),
        from: MailAddress {
            name: row.get(5)?,
            address: row.get(6)?,
        },
        to: parse_address_lines(&row.get::<_, String>(7)?),
        cc: parse_address_lines(&row.get::<_, String>(8)?),
        received: row.get(9)?,
        is_read: row.get(10)?,
        flagged: row.get(11)?,
        has_attachments: row.get(12)?,
        high_importance: row.get(13)?,
        is_draft: row.get(14)?,
        web_link: row.get(15)?,
        reply_to: parse_address_lines(&row.get::<_, String>(16)?),
    })
}

fn importance_value(importance: Importance) -> i64 {
    match importance {
        Importance::Low => 0,
        Importance::Normal => 1,
        Importance::High => 2,
    }
}

/// Everything about the recipients the search index should find.
fn recipient_text(message: &MailMessage) -> String {
    message
        .to
        .iter()
        .chain(&message.cc)
        .flat_map(|address| [address.name.as_str(), address.address.as_str()])
        .filter(|text| !text.is_empty())
        .collect::<Vec<_>>()
        .join(" ")
}

impl MailStore {
    pub fn open(path: &Path) -> Result<Self> {
        if let Some(parent) = path
            .parent()
            .filter(|parent| !parent.as_os_str().is_empty())
        {
            let mut builder = std::fs::DirBuilder::new();
            builder.recursive(true);
            #[cfg(unix)]
            {
                use std::os::unix::fs::DirBuilderExt;
                builder.mode(0o700);
            }
            builder.create(parent).map_err(Error::Folder)?;
        }
        #[cfg(unix)]
        {
            use std::os::unix::fs::OpenOptionsExt;
            std::fs::OpenOptions::new()
                .write(true)
                .create(true)
                .truncate(false)
                .mode(0o600)
                .open(path)
                .map_err(Error::Folder)?;
        }
        let connection = Connection::open(path)?;
        connection.busy_timeout(BUSY_TIMEOUT)?;
        connection.pragma_update(None, "journal_mode", "WAL")?;
        connection.pragma_update(None, "synchronous", "NORMAL")?;
        Self::with_connection(connection)
    }

    /// The database a run left, read-only and without migrating it: `None` when there is
    /// none, or its layout is not this version's.
    pub fn open_read_only(path: &Path) -> Result<Option<Self>> {
        if !path.is_file() {
            return Ok(None);
        }
        let connection = Connection::open_with_flags(
            path,
            rusqlite::OpenFlags::SQLITE_OPEN_READ_ONLY | rusqlite::OpenFlags::SQLITE_OPEN_NO_MUTEX,
        )?;
        connection.busy_timeout(BUSY_TIMEOUT)?;
        let version: i64 = connection.pragma_query_value(None, "user_version", |row| row.get(0))?;
        if version != MIGRATIONS.len() as i64 {
            return Ok(None);
        }
        Ok(Some(MailStore {
            connection: Mutex::new(connection),
            triage_epoch: Default::default(),
        }))
    }

    pub fn open_in_memory() -> Result<Self> {
        Self::with_connection(Connection::open_in_memory()?)
    }

    fn with_connection(mut connection: Connection) -> Result<Self> {
        // A draft's files go with it.
        connection.pragma_update(None, "foreign_keys", true)?;
        migrate(&mut connection)?;
        Ok(MailStore {
            connection: Mutex::new(connection),
            triage_epoch: Default::default(),
        })
    }

    pub(crate) fn lock(&self) -> MutexGuard<'_, Connection> {
        // A panic while the lock was held left no transaction open: SQLite rolls it back.
        self.connection
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner())
    }

    pub fn schema_version(&self) -> Result<i64> {
        Ok(self
            .lock()
            .pragma_query_value(None, "user_version", |row| row.get(0))?)
    }

    // ---- folders ----

    /// Replaces the folder list. Folders that are gone take their messages with them.
    pub fn replace_folders(
        &self,
        well_known: &[(WellKnownFolder, String)],
        folders: &[MailFolder],
    ) -> Result<()> {
        let mut connection = self.lock();
        let transaction = connection.transaction()?;
        let names: HashMap<&str, WellKnownFolder> = well_known
            .iter()
            .map(|(folder, id)| (id.as_str(), *folder))
            .collect();
        for folder in folders {
            transaction
                .prepare_cached(
                    "INSERT INTO folders (id, parent_id, name, well_known, unread, total, child_count)
                     VALUES (?1, ?2, ?3, ?4, ?5, ?6, ?7)
                     ON CONFLICT(id) DO UPDATE SET parent_id = ?2, name = ?3, well_known = ?4,
                         unread = ?5, total = ?6, child_count = ?7",
                )?
                .execute(params![
                    folder.id,
                    folder.parent_folder_id,
                    folder.display_name,
                    names.get(folder.id.as_str()).map(|name| name.graph_name()),
                    folder.unread_item_count,
                    folder.total_item_count,
                    folder.child_folder_count,
                ])?;
        }
        let kept: BTreeSet<&str> = folders.iter().map(|folder| folder.id.as_str()).collect();
        let stale: Vec<String> = transaction
            .prepare("SELECT id FROM folders")?
            .query_map([], |row| row.get::<_, String>(0))?
            .collect::<rusqlite::Result<Vec<_>>>()?
            .into_iter()
            .filter(|id| !kept.contains(id.as_str()))
            .collect();
        for id in stale {
            let messages: Vec<String> = transaction
                .prepare_cached("SELECT id FROM messages WHERE folder_id = ?1")?
                .query_map([&id], |row| row.get(0))?
                .collect::<rusqlite::Result<Vec<_>>>()?;
            for message in messages {
                remove_message(&transaction, &message, &mut BTreeSet::new())?;
            }
            transaction.execute("DELETE FROM conversations WHERE folder_id = ?1", [&id])?;
            transaction.execute("DELETE FROM folders WHERE id = ?1", [&id])?;
        }
        transaction.commit()?;
        Ok(())
    }

    /// Well-known folders first in Outlook's order, then the user's own folders by name, each
    /// child under its parent.
    pub fn folders(&self) -> Result<Vec<FolderRow>> {
        let connection = self.lock();
        let rows: Vec<FolderRow> = connection
            .prepare_cached("SELECT id, parent_id, name, well_known, unread, total FROM folders")?
            .query_map([], |row| {
                Ok(FolderRow {
                    id: row.get(0)?,
                    parent_id: row.get(1)?,
                    name: row.get(2)?,
                    well_known: row
                        .get::<_, Option<String>>(3)?
                        .as_deref()
                        .and_then(WellKnownFolder::from_graph_name),
                    unread: row.get(4)?,
                    total: row.get(5)?,
                    depth: 0,
                })
            })?
            .collect::<rusqlite::Result<_>>()?;
        Ok(order_folders(rows))
    }

    pub fn folder_id(&self, folder: WellKnownFolder) -> Result<Option<String>> {
        Ok(self
            .lock()
            .prepare_cached("SELECT id FROM folders WHERE well_known = ?1")?
            .query_row([folder.graph_name()], |row| row.get(0))
            .optional()?)
    }

    pub fn unread(&self, folder_id: &str) -> Result<u32> {
        Ok(self
            .lock()
            .prepare_cached("SELECT unread FROM folders WHERE id = ?1")?
            .query_row([folder_id], |row| row.get(0))
            .optional()?
            .unwrap_or(0))
    }

    // ---- delta state ----

    pub fn folder_sync(&self, folder_id: &str) -> Result<FolderSync> {
        Ok(self
            .lock()
            .prepare_cached(
                "SELECT next_link, delta_link, round, round_since FROM folders WHERE id = ?1",
            )?
            .query_row([folder_id], |row| {
                Ok(FolderSync {
                    next_link: row.get(0)?,
                    delta_link: row.get(1)?,
                    round: row.get(2)?,
                    round_since: row.get(3)?,
                })
            })
            .optional()?
            .unwrap_or_default())
    }

    /// Starts a round from scratch: what it sees is marked, the rest of its window is swept
    /// when it ends. The messages stay listed meanwhile. The mark is above any earlier one, so
    /// a message an earlier round saw never counts as seen by this one.
    pub fn begin_round(
        &self,
        folder_id: &str,
        now: DateTime<Utc>,
        since: DateTime<Utc>,
    ) -> Result<()> {
        self.lock().execute(
            "UPDATE folders SET next_link = NULL, delta_link = NULL, round_since = ?3,
                 round = MAX(?2, 1 + COALESCE(
                     (SELECT MAX(seen_round) FROM messages WHERE folder_id = ?1), 0))
             WHERE id = ?1",
            params![folder_id, millis(now), millis(since)],
        )?;
        Ok(())
    }

    pub fn set_next_link(&self, folder_id: &str, link: &str) -> Result<()> {
        self.lock().execute(
            "UPDATE folders SET next_link = ?2 WHERE id = ?1",
            params![folder_id, link],
        )?;
        Ok(())
    }

    /// Ends a round: keeps the delta link for the next one and, for a round from scratch,
    /// drops the messages of its window it did not see. Returns how many it dropped.
    pub fn finish_round(
        &self,
        folder_id: &str,
        delta_link: &str,
        now: DateTime<Utc>,
    ) -> Result<usize> {
        let mut connection = self.lock();
        let transaction = connection.transaction()?;
        let (round, since): (Option<i64>, Option<i64>) = transaction
            .prepare_cached("SELECT round, round_since FROM folders WHERE id = ?1")?
            .query_row([folder_id], |row| Ok((row.get(0)?, row.get(1)?)))
            .optional()?
            .unwrap_or((None, None));
        let mut swept = 0;
        if let (Some(round), Some(since)) = (round, since) {
            let unseen: Vec<String> = transaction
                .prepare_cached(
                    "SELECT id FROM messages WHERE folder_id = ?1 AND received >= ?2
                     AND seen_round IS NOT ?3
                     AND id NOT IN (SELECT message_id FROM pending_actions)",
                )?
                .query_map(params![folder_id, since, round], |row| row.get(0))?
                .collect::<rusqlite::Result<Vec<_>>>()?;
            let mut touched = BTreeSet::new();
            for id in &unseen {
                remove_message(&transaction, id, &mut touched)?;
            }
            refresh_conversations(&transaction, &touched)?;
            swept = unseen.len();
        }
        transaction.execute(
            "UPDATE folders SET next_link = NULL, delta_link = ?2, round = NULL, round_since = NULL,
                 synced_at = ?3 WHERE id = ?1",
            params![folder_id, delta_link, millis(now)],
        )?;
        transaction.commit()?;
        Ok(swept)
    }

    // ---- messages ----

    /// Applies one delta page to `folder_id`. A removal only counts when the message is still
    /// in this folder: a move shows as a removal here and an upsert in the target folder, in
    /// either order.
    pub fn apply_changes(
        &self,
        folder_id: &str,
        changes: &[MailChange],
        round: Option<i64>,
    ) -> Result<Applied> {
        let mut connection = self.lock();
        let transaction = connection.transaction()?;
        let mut touched = BTreeSet::new();
        let mut applied = Applied::default();
        for change in changes {
            match change {
                MailChange::Upsert(message) => {
                    let mut message = message.clone();
                    if message.folder_id.is_empty() {
                        message.folder_id = folder_id.to_owned();
                    }
                    // A change not yet sent stays on top of what Outlook still reports.
                    crate::actions::overlay_pending(&transaction, &mut message)?;
                    let before = unread_state(&transaction, &message.id)?;
                    let inserted = upsert_message(&transaction, &message, round, &mut touched)?;
                    if round.is_none() {
                        // A round from scratch re-reads mail the folder counts already hold.
                        adjust_counts(
                            &transaction,
                            before,
                            Some((message.folder_id.clone(), !message.is_read)),
                        )?;
                    }
                    applied.upserts += 1;
                    if inserted && !message.is_read && !message.is_draft {
                        applied.new_unread.push(message.id.clone());
                    }
                }
                MailChange::Removed(id) => {
                    let here: Option<String> = transaction
                        .prepare_cached("SELECT folder_id FROM messages WHERE id = ?1")?
                        .query_row([id], |row| row.get(0))
                        .optional()?;
                    if here.as_deref() == Some(folder_id) {
                        let before = unread_state(&transaction, id)?;
                        remove_message(&transaction, id, &mut touched)?;
                        if round.is_none() {
                            adjust_counts(&transaction, before, None)?;
                        }
                        applied.removals += 1;
                    }
                }
            }
        }
        refresh_conversations(&transaction, &touched)?;
        transaction.commit()?;
        Ok(applied)
    }

    /// Older mail loaded by scrolling, outside the delta window.
    pub fn insert_older(&self, messages: &[MailMessage]) -> Result<usize> {
        let mut connection = self.lock();
        let transaction = connection.transaction()?;
        let mut touched = BTreeSet::new();
        for message in messages {
            upsert_message(&transaction, message, None, &mut touched)?;
        }
        refresh_conversations(&transaction, &touched)?;
        transaction.commit()?;
        Ok(messages.len())
    }

    pub fn oldest_received(&self, folder_id: &str) -> Result<Option<DateTime<Utc>>> {
        let oldest: Option<i64> = self
            .lock()
            .prepare_cached("SELECT MIN(received) FROM messages WHERE folder_id = ?1")?
            .query_row([folder_id], |row| row.get(0))?;
        Ok(oldest.map(from_millis))
    }

    pub fn set_history_complete(&self, folder_id: &str) -> Result<()> {
        self.lock().execute(
            "UPDATE folders SET history_complete = 1 WHERE id = ?1",
            [folder_id],
        )?;
        Ok(())
    }

    pub fn history_complete(&self, folder_id: &str) -> Result<bool> {
        Ok(self
            .lock()
            .prepare_cached("SELECT history_complete FROM folders WHERE id = ?1")?
            .query_row([folder_id], |row| row.get::<_, bool>(0))
            .optional()?
            .unwrap_or(false))
    }

    pub fn message_count(&self, folder_id: &str) -> Result<usize> {
        Ok(self
            .lock()
            .prepare_cached("SELECT COUNT(*) FROM messages WHERE folder_id = ?1")?
            .query_row([folder_id], |row| row.get::<_, i64>(0))? as usize)
    }

    /// One page of the list, newest first, starting after `after`. Keyset paging: the cost of
    /// a page does not grow with how far down it is.
    pub fn list(
        &self,
        folder_id: &str,
        after: Option<&Cursor>,
        limit: usize,
        unread_only: bool,
        grouped: bool,
    ) -> Result<Vec<ListRow>> {
        let connection = self.lock();
        let (received, key) = match after {
            Some(cursor) => (Some(cursor.received), Some(cursor.key.as_str())),
            None => (None, None),
        };
        let sql = if grouped {
            "SELECT conv_key, latest_id, senders, subject, preview, latest_received, message_count,
                 unread_count, flagged, has_attachments, high_importance
             FROM conversations
             WHERE folder_id = ?1 AND (?2 IS NULL OR (latest_received, conv_key) < (?2, ?3))
                 AND (?4 = 0 OR unread_count > 0)
             ORDER BY latest_received DESC, conv_key DESC LIMIT ?5"
        } else {
            "SELECT id, id, CASE WHEN sender_name = '' THEN sender_address ELSE sender_name END,
                 subject, preview, received, 1, NOT is_read, flagged, has_attachments,
                 importance = 2
             FROM messages
             WHERE folder_id = ?1 AND (?2 IS NULL OR (received, id) < (?2, ?3))
                 AND (?4 = 0 OR is_read = 0)
             ORDER BY received DESC, id DESC LIMIT ?5"
        };
        let rows = connection
            .prepare_cached(sql)?
            .query_map(
                params![folder_id, received, key, unread_only, limit as i64],
                |row| {
                    Ok(ListRow {
                        key: row.get(0)?,
                        latest_id: row.get(1)?,
                        senders: row.get(2)?,
                        subject: row.get(3)?,
                        preview: one_line(row.get(4)?),
                        received: row.get(5)?,
                        count: row.get(6)?,
                        unread: row.get(7)?,
                        flagged: row.get(8)?,
                        has_attachments: row.get(9)?,
                        high_importance: row.get(10)?,
                    })
                },
            )?
            .collect::<rusqlite::Result<_>>()?;
        Ok(rows)
    }

    pub fn contains(&self, message_id: &str) -> Result<bool> {
        Ok(self
            .lock()
            .prepare_cached("SELECT 1 FROM messages WHERE id = ?1")?
            .query_row([message_id], |_| Ok(()))
            .optional()?
            .is_some())
    }

    /// People mail went to or came from, matching `query` in name or address, most frequent
    /// first: recipient suggestions that work offline.
    pub fn known_addresses(&self, query: &str, limit: usize) -> Result<Vec<MailAddress>> {
        let needle = query.trim().to_lowercase();
        if needle.is_empty() {
            return Ok(Vec::new());
        }
        let connection = self.lock();
        let mut statement = connection.prepare_cached(
            "SELECT sender_name, sender_address, to_list, cc_list FROM messages
             ORDER BY received DESC LIMIT 2000",
        )?;
        let rows = statement.query_map([], |row| {
            Ok((
                row.get::<_, String>(0)?,
                row.get::<_, String>(1)?,
                row.get::<_, String>(2)?,
                row.get::<_, String>(3)?,
            ))
        })?;
        let mut counts: HashMap<String, (MailAddress, usize)> = HashMap::new();
        for row in rows {
            let (name, address, to, cc) = row?;
            let people = std::iter::once(MailAddress { name, address })
                .chain(parse_address_lines(&to))
                .chain(parse_address_lines(&cc));
            for person in people {
                if person.address.is_empty()
                    || !(person.name.to_lowercase().contains(&needle)
                        || person.address.to_lowercase().contains(&needle))
                {
                    continue;
                }
                let key = person.address.to_lowercase();
                let entry = counts.entry(key).or_insert((person, 0));
                entry.1 += 1;
            }
        }
        let mut found: Vec<(MailAddress, usize)> = counts.into_values().collect();
        found.sort_by(|first, second| {
            second
                .1
                .cmp(&first.1)
                .then_with(|| first.0.name.cmp(&second.0.name))
        });
        Ok(found
            .into_iter()
            .take(limit)
            .map(|(address, _)| address)
            .collect())
    }

    /// The ids of a conversation's messages in one folder, for actions on the whole row.
    pub fn conversation_ids(&self, folder_id: &str, conv_key: &str) -> Result<Vec<String>> {
        Ok(self
            .lock()
            .prepare_cached(
                "SELECT id FROM messages WHERE folder_id = ?1 AND conv_key = ?2
                 ORDER BY received DESC, id DESC",
            )?
            .query_map([folder_id, conv_key], |row| row.get(0))?
            .collect::<rusqlite::Result<_>>()?)
    }

    pub fn message(&self, message_id: &str) -> Result<Option<MessageDetail>> {
        Ok(self
            .lock()
            .prepare_cached(&format!(
                "SELECT {DETAIL_COLUMNS} FROM messages WHERE id = ?1"
            ))?
            .query_row([message_id], detail_row)
            .optional()?)
    }

    /// Every cached message of a conversation, in any folder (a sent reply sits in Sent Items),
    /// newest first.
    pub fn conversation(&self, conv_key: &str) -> Result<Vec<MessageDetail>> {
        Ok(self
            .lock()
            .prepare_cached(&format!(
                "SELECT {DETAIL_COLUMNS} FROM messages WHERE conv_key = ?1
                 ORDER BY received DESC, id DESC"
            ))?
            .query_map([conv_key], detail_row)?
            .collect::<rusqlite::Result<_>>()?)
    }

    // ---- bodies ----

    pub fn set_body(&self, message_id: &str, body: &MailBody, now: DateTime<Utc>) -> Result<()> {
        let mut connection = self.lock();
        let transaction = connection.transaction()?;
        transaction.execute(
            "INSERT OR REPLACE INTO bodies (message_id, html, content, fetched_at)
             VALUES (?1, ?2, ?3, ?4)",
            params![message_id, body.html, body.content, millis(now)],
        )?;
        let rowid: Option<i64> = transaction
            .prepare_cached("SELECT rowid FROM messages WHERE id = ?1")?
            .query_row([message_id], |row| row.get(0))
            .optional()?;
        if let Some(rowid) = rowid {
            let text = if body.html {
                store::plain_text(&body.content)
            } else {
                body.content
                    .split_whitespace()
                    .collect::<Vec<_>>()
                    .join(" ")
            };
            transaction.execute(
                "UPDATE message_search SET body = ?2 WHERE rowid = ?1",
                params![rowid, text],
            )?;
        }
        transaction.commit()?;
        Ok(())
    }

    pub fn body(&self, message_id: &str) -> Result<Option<MailBody>> {
        Ok(self
            .lock()
            .prepare_cached("SELECT html, content FROM bodies WHERE message_id = ?1")?
            .query_row([message_id], |row| {
                Ok(MailBody {
                    html: row.get(0)?,
                    content: row.get(1)?,
                })
            })
            .optional()?)
    }

    // ---- search ----

    /// Mail stored on this device matching every word (prefix match), newest first.
    /// `from:`, `to:` and `subject:` limit a word to that field; see [`SearchQuery`].
    pub fn search(&self, query: &str, limit: usize) -> Result<Vec<SearchRow>> {
        self.search_mail(&crate::search::SearchQuery::parse(query), limit)
    }
}

fn migrate(connection: &mut Connection) -> Result<()> {
    let found: i64 = connection.pragma_query_value(None, "user_version", |row| row.get(0))?;
    let known = MIGRATIONS.len() as i64;
    if found > known {
        return Err(Error::TooNew { found, known });
    }
    for (index, script) in MIGRATIONS.iter().enumerate().skip(found as usize) {
        let transaction = connection.transaction()?;
        transaction.execute_batch(script)?;
        transaction.pragma_update(None, "user_version", index as i64 + 1)?;
        transaction.commit()?;
    }
    Ok(())
}

fn order_folders(rows: Vec<FolderRow>) -> Vec<FolderRow> {
    let ids: BTreeSet<&str> = rows.iter().map(|row| row.id.as_str()).collect();
    let mut children: HashMap<Option<String>, Vec<FolderRow>> = HashMap::new();
    for row in rows.iter().cloned() {
        // A parent we do not hold (the mailbox root) makes it a top-level folder.
        let parent = row
            .parent_id
            .clone()
            .filter(|parent| ids.contains(parent.as_str()));
        children.entry(parent).or_default().push(row);
    }
    for list in children.values_mut() {
        list.sort_by(|first, second| {
            let rank = |row: &FolderRow| {
                row.well_known
                    .and_then(|known| WELL_KNOWN_FOLDERS.iter().position(|item| *item == known))
                    .unwrap_or(WELL_KNOWN_FOLDERS.len())
            };
            rank(first)
                .cmp(&rank(second))
                .then_with(|| first.name.to_lowercase().cmp(&second.name.to_lowercase()))
        });
    }
    let mut ordered = Vec::with_capacity(rows.len());
    let mut stack: Vec<(FolderRow, u32)> = children
        .remove(&None)
        .unwrap_or_default()
        .into_iter()
        .rev()
        .map(|row| (row, 0))
        .collect();
    while let Some((mut row, depth)) = stack.pop() {
        row.depth = depth;
        if let Some(list) = children.remove(&Some(row.id.clone())) {
            stack.extend(list.into_iter().rev().map(|child| (child, depth + 1)));
        }
        ordered.push(row);
    }
    ordered
}

/// Inserts or updates a message. True when the database did not hold it before.
pub(crate) fn upsert_message(
    transaction: &Transaction<'_>,
    message: &MailMessage,
    round: Option<i64>,
    touched: &mut BTreeSet<(String, String)>,
) -> Result<bool> {
    let conv_key = message
        .conversation_id
        .clone()
        .unwrap_or_else(|| message.id.clone());
    let before: Option<(String, String)> = transaction
        .prepare_cached("SELECT folder_id, conv_key FROM messages WHERE id = ?1")?
        .query_row([&message.id], |row| Ok((row.get(0)?, row.get(1)?)))
        .optional()?;
    let (sender_name, sender_address) = message
        .from
        .as_ref()
        .map(|from| (from.name.as_str(), from.address.as_str()))
        .unwrap_or(("", ""));
    transaction
        .prepare_cached(
            "INSERT INTO messages (id, folder_id, conv_key, subject, preview, sender_name,
                 sender_address, to_list, cc_list, received, is_read, flagged, has_attachments,
                 importance, is_draft, web_link, seen_round, reply_to_list)
             VALUES (?1, ?2, ?3, ?4, ?5, ?6, ?7, ?8, ?9, ?10, ?11, ?12, ?13, ?14, ?15, ?16, ?17,
                 ?18)
             ON CONFLICT(id) DO UPDATE SET folder_id = ?2, conv_key = ?3, subject = ?4,
                 preview = ?5, sender_name = ?6, sender_address = ?7, to_list = ?8, cc_list = ?9,
                 received = ?10, is_read = ?11, flagged = ?12, has_attachments = ?13,
                 importance = ?14, is_draft = ?15, web_link = ?16,
                 seen_round = COALESCE(?17, seen_round), reply_to_list = ?18",
        )?
        .execute(params![
            message.id,
            message.folder_id,
            conv_key,
            message.subject,
            one_line(message.preview.clone()),
            sender_name,
            sender_address,
            address_lines(&message.to),
            address_lines(&message.cc),
            millis(message.received),
            message.is_read,
            message.flagged,
            message.has_attachments,
            importance_value(message.importance),
            message.is_draft,
            message.web_link,
            round,
            address_lines(&message.reply_to),
        ])?;
    let rowid: i64 = transaction
        .prepare_cached("SELECT rowid FROM messages WHERE id = ?1")?
        .query_row([&message.id], |row| row.get(0))?;
    let body: Option<String> = transaction
        .prepare_cached("SELECT body FROM message_search WHERE rowid = ?1")?
        .query_row([rowid], |row| row.get(0))
        .optional()?;
    transaction
        .prepare_cached("DELETE FROM message_search WHERE rowid = ?1")?
        .execute([rowid])?;
    transaction
        .prepare_cached(
            "INSERT INTO message_search (rowid, subject, sender, recipients, preview, body)
             VALUES (?1, ?2, ?3, ?4, ?5, ?6)",
        )?
        .execute(params![
            rowid,
            message.subject,
            format!("{sender_name} {sender_address}"),
            recipient_text(message),
            message.preview,
            body.unwrap_or_default(),
        ])?;
    if let Some(old) = &before {
        touched.insert(old.clone());
    }
    touched.insert((message.folder_id.clone(), conv_key));
    Ok(before.is_none())
}

/// The folder of a cached message and whether it is unread.
pub(crate) fn unread_state(
    transaction: &Transaction<'_>,
    message_id: &str,
) -> Result<Option<(String, bool)>> {
    Ok(transaction
        .prepare_cached("SELECT folder_id, NOT is_read FROM messages WHERE id = ?1")?
        .query_row([message_id], |row| Ok((row.get(0)?, row.get(1)?)))
        .optional()?)
}

/// Keeps the folder counts Outlook gave in step with a message that arrived, left, moved or
/// changed its read state.
pub(crate) fn adjust_counts(
    transaction: &Transaction<'_>,
    before: Option<(String, bool)>,
    after: Option<(String, bool)>,
) -> Result<()> {
    let change = |folder: &str, total: i64, unread: i64| -> Result<()> {
        transaction
            .prepare_cached(
                "UPDATE folders SET total = MAX(0, total + ?2), unread = MAX(0, unread + ?3)
                 WHERE id = ?1",
            )?
            .execute(params![folder, total, unread])?;
        Ok(())
    };
    match (&before, &after) {
        (Some((from, was)), Some((to, is))) if from == to => {
            change(from, 0, i64::from(*is) - i64::from(*was))?
        }
        _ => {
            if let Some((from, was)) = &before {
                change(from, -1, -i64::from(*was))?;
            }
            if let Some((to, is)) = &after {
                change(to, 1, i64::from(*is))?;
            }
        }
    }
    Ok(())
}

pub(crate) fn remove_message(
    transaction: &Transaction<'_>,
    message_id: &str,
    touched: &mut BTreeSet<(String, String)>,
) -> Result<()> {
    let found: Option<(i64, String, String)> = transaction
        .prepare_cached("SELECT rowid, folder_id, conv_key FROM messages WHERE id = ?1")?
        .query_row([message_id], |row| {
            Ok((row.get(0)?, row.get(1)?, row.get(2)?))
        })
        .optional()?;
    let Some((rowid, folder_id, conv_key)) = found else {
        return Ok(());
    };
    transaction
        .prepare_cached("DELETE FROM message_search WHERE rowid = ?1")?
        .execute([rowid])?;
    transaction
        .prepare_cached("DELETE FROM messages WHERE rowid = ?1")?
        .execute([rowid])?;
    transaction
        .prepare_cached("DELETE FROM bodies WHERE message_id = ?1")?
        .execute([message_id])?;
    transaction
        .prepare_cached("DELETE FROM message_files WHERE message_id = ?1")?
        .execute([message_id])?;
    touched.insert((folder_id, conv_key));
    Ok(())
}

/// Rebuilds the summary row of each touched conversation from its messages in that folder.
pub(crate) fn refresh_conversations(
    transaction: &Transaction<'_>,
    touched: &BTreeSet<(String, String)>,
) -> Result<()> {
    struct Member {
        id: String,
        received: i64,
        is_read: bool,
        flagged: bool,
        has_attachments: bool,
        high: bool,
        subject: String,
        preview: String,
        sender: String,
    }
    for (folder_id, conv_key) in touched {
        let members: Vec<Member> = transaction
            .prepare_cached(
                "SELECT id, received, is_read, flagged, has_attachments, importance = 2, subject,
                     preview, CASE WHEN sender_name = '' THEN sender_address ELSE sender_name END
                 FROM messages WHERE folder_id = ?1 AND conv_key = ?2
                 ORDER BY received DESC, id DESC",
            )?
            .query_map(params![folder_id, conv_key], |row| {
                Ok(Member {
                    id: row.get(0)?,
                    received: row.get(1)?,
                    is_read: row.get(2)?,
                    flagged: row.get(3)?,
                    has_attachments: row.get(4)?,
                    high: row.get(5)?,
                    subject: row.get(6)?,
                    preview: row.get(7)?,
                    sender: row.get(8)?,
                })
            })?
            .collect::<rusqlite::Result<_>>()?;
        let Some(latest) = members.first() else {
            transaction
                .prepare_cached("DELETE FROM conversations WHERE folder_id = ?1 AND conv_key = ?2")?
                .execute(params![folder_id, conv_key])?;
            continue;
        };
        let mut senders: Vec<&str> = Vec::new();
        for member in &members {
            if !member.sender.is_empty() && !senders.contains(&member.sender.as_str()) {
                senders.push(&member.sender);
            }
        }
        senders.truncate(MAX_LISTED_SENDERS);
        transaction
            .prepare_cached(
                "INSERT OR REPLACE INTO conversations (folder_id, conv_key, latest_id,
                     latest_received, message_count, unread_count, flagged, has_attachments,
                     high_importance, subject, senders, preview)
                 VALUES (?1, ?2, ?3, ?4, ?5, ?6, ?7, ?8, ?9, ?10, ?11, ?12)",
            )?
            .execute(params![
                folder_id,
                conv_key,
                latest.id,
                latest.received,
                members.len() as i64,
                members.iter().filter(|member| !member.is_read).count() as i64,
                members.iter().any(|member| member.flagged),
                members.iter().any(|member| member.has_attachments),
                members.iter().any(|member| member.high),
                latest.subject,
                senders.join("; "),
                latest.preview,
            ])?;
    }
    Ok(())
}

#[cfg(test)]
pub(crate) mod mail_store_tests {
    use super::*;

    pub(crate) fn at(day: u32, hour: u32) -> DateTime<Utc> {
        Utc.with_ymd_and_hms(2026, 12, day, hour, 0, 0).unwrap()
    }

    pub(crate) fn message(
        id: &str,
        folder: &str,
        conversation: &str,
        received: DateTime<Utc>,
    ) -> MailMessage {
        MailMessage {
            id: id.into(),
            conversation_id: Some(conversation.into()),
            folder_id: folder.into(),
            subject: format!("Subject {conversation}"),
            preview: format!("Preview of {id}"),
            from: Some(MailAddress {
                name: format!("Sender {id}"),
                address: format!("{id}@example.com"),
            }),
            to: vec![MailAddress {
                name: "Robin Reader".into(),
                address: "robin@example.com".into(),
            }],
            cc: Vec::new(),
            received,
            is_read: false,
            flagged: false,
            has_attachments: false,
            importance: Importance::Normal,
            is_draft: false,
            web_link: None,
            reply_to: Vec::new(),
        }
    }

    fn folder(id: &str, name: &str, parent: Option<&str>) -> MailFolder {
        MailFolder {
            id: id.into(),
            display_name: name.into(),
            parent_folder_id: parent.map(str::to_owned),
            child_folder_count: 0,
            unread_item_count: 0,
            total_item_count: 0,
        }
    }

    pub(crate) fn store_with_inbox() -> MailStore {
        let store = MailStore::open_in_memory().unwrap();
        store
            .replace_folders(
                &[
                    (WellKnownFolder::Inbox, "inbox".into()),
                    (WellKnownFolder::Archive, "archive".into()),
                ],
                &[
                    folder("inbox", "Inbox", Some("root")),
                    folder("archive", "Archive", Some("root")),
                ],
            )
            .unwrap();
        store
    }

    #[test]
    fn a_preview_with_line_breaks_shows_on_one_line() {
        let store = store_with_inbox();
        let mut digest = message("d1", "inbox", "c-d", at(1, 9));
        digest.preview = "Digest: 1 new\r\n\r\nFor Robin\tReader ".into();
        store
            .apply_changes("inbox", &[MailChange::Upsert(digest)], None)
            .unwrap();
        for grouped in [true, false] {
            let rows = store.list("inbox", None, 10, false, grouped).unwrap();
            assert_eq!(rows[0].preview, "Digest: 1 new For Robin Reader");
        }
    }

    #[test]
    fn a_new_database_has_the_latest_version() {
        let store = MailStore::open_in_memory().unwrap();
        assert_eq!(store.schema_version().unwrap(), MIGRATIONS.len() as i64);
    }

    #[test]
    fn a_newer_database_is_refused() {
        let directory = tempfile::tempdir().unwrap();
        let path = directory.path().join(MAIL_DATABASE_FILE);
        drop(MailStore::open(&path).unwrap());
        Connection::open(&path)
            .unwrap()
            .pragma_update(None, "user_version", 99)
            .unwrap();
        assert!(matches!(
            MailStore::open(&path),
            Err(Error::TooNew { found: 99, .. })
        ));
    }

    #[test]
    fn folders_follow_outlook_order_with_children_under_parents() {
        let store = MailStore::open_in_memory().unwrap();
        store
            .replace_folders(
                &[
                    (WellKnownFolder::Inbox, "i".into()),
                    (WellKnownFolder::Sent, "s".into()),
                    (WellKnownFolder::Deleted, "d".into()),
                ],
                &[
                    folder("p", "projects", Some("root")),
                    folder("d", "Deleted Items", Some("root")),
                    folder("c", "Atlas", Some("p")),
                    folder("s", "Sent Items", Some("root")),
                    folder("a", "Accounts", Some("root")),
                    folder("i", "Inbox", Some("root")),
                ],
            )
            .unwrap();
        let order: Vec<(String, u32)> = store
            .folders()
            .unwrap()
            .into_iter()
            .map(|row| (row.name, row.depth))
            .collect();
        assert_eq!(
            order,
            [
                ("Inbox", 0),
                ("Sent Items", 0),
                ("Deleted Items", 0),
                ("Accounts", 0),
                ("projects", 0),
                ("Atlas", 1)
            ]
            .map(|(name, depth)| (name.to_owned(), depth))
        );
    }

    #[test]
    fn a_folder_that_is_gone_takes_its_messages() {
        let store = store_with_inbox();
        store
            .apply_changes(
                "archive",
                &[MailChange::Upsert(message("m1", "archive", "c1", at(1, 9)))],
                None,
            )
            .unwrap();
        store
            .replace_folders(
                &[(WellKnownFolder::Inbox, "inbox".into())],
                &[folder("inbox", "Inbox", None)],
            )
            .unwrap();
        assert!(!store.contains("m1").unwrap());
        assert!(store.search("Subject", 10).unwrap().is_empty());
    }

    #[test]
    fn conversations_group_newest_first_and_keep_counts() {
        let store = store_with_inbox();
        let mut read = message("a2", "inbox", "c-a", at(2, 9));
        read.is_read = true;
        store
            .apply_changes(
                "inbox",
                &[
                    MailChange::Upsert(message("a1", "inbox", "c-a", at(1, 9))),
                    MailChange::Upsert(read),
                    MailChange::Upsert(message("b1", "inbox", "c-b", at(3, 9))),
                ],
                None,
            )
            .unwrap();
        let rows = store.list("inbox", None, 10, false, true).unwrap();
        assert_eq!(rows.len(), 2);
        assert_eq!(rows[0].key, "c-b");
        assert_eq!((rows[1].count, rows[1].unread), (2, 1));
        assert_eq!(rows[1].latest_id, "a2");
        assert_eq!(rows[1].senders, "Sender a2; Sender a1");
        let flat = store.list("inbox", None, 10, false, false).unwrap();
        assert_eq!(flat.len(), 3);
        let unread = store.list("inbox", None, 10, true, false).unwrap();
        assert_eq!(
            unread
                .iter()
                .map(|row| row.key.as_str())
                .collect::<Vec<_>>(),
            ["b1", "a1"]
        );
    }

    #[test]
    fn keyset_pages_cover_every_row_once() {
        let store = store_with_inbox();
        let changes: Vec<MailChange> = (0..25)
            .map(|index| {
                // Pairs share a time, so the key breaks the tie.
                let received = at(1, 0) + chrono::Duration::minutes(index / 2);
                MailChange::Upsert(message(
                    &format!("m{index:02}"),
                    "inbox",
                    &format!("c{index:02}"),
                    received,
                ))
            })
            .collect();
        store.apply_changes("inbox", &changes, None).unwrap();
        for grouped in [true, false] {
            let mut seen = Vec::new();
            let mut cursor = None;
            loop {
                let page = store
                    .list("inbox", cursor.as_ref(), 7, false, grouped)
                    .unwrap();
                let Some(last) = page.last() else { break };
                cursor = Some(last.cursor());
                seen.extend(page.into_iter().map(|row| row.key));
            }
            assert_eq!(seen.len(), 25, "grouped {grouped}");
            let unique: BTreeSet<_> = seen.iter().collect();
            assert_eq!(unique.len(), 25);
        }
    }

    #[test]
    fn a_move_in_either_order_leaves_the_message_in_its_new_folder() {
        for target_first in [true, false] {
            let store = store_with_inbox();
            store
                .apply_changes(
                    "inbox",
                    &[MailChange::Upsert(message("m1", "inbox", "c1", at(1, 9)))],
                    None,
                )
                .unwrap();
            let moved = MailChange::Upsert(message("m1", "archive", "c1", at(1, 9)));
            let removed = MailChange::Removed("m1".into());
            if target_first {
                store.apply_changes("archive", &[moved], None).unwrap();
                store.apply_changes("inbox", &[removed], None).unwrap();
            } else {
                store.apply_changes("inbox", &[removed], None).unwrap();
                store.apply_changes("archive", &[moved], None).unwrap();
            }
            assert!(
                store
                    .list("inbox", None, 10, false, true)
                    .unwrap()
                    .is_empty()
            );
            assert_eq!(
                store.list("archive", None, 10, false, true).unwrap().len(),
                1
            );
        }
    }

    #[test]
    fn search_finds_sender_recipient_subject_and_cached_body() {
        let store = store_with_inbox();
        store
            .apply_changes(
                "inbox",
                &[MailChange::Upsert(message(
                    "m1",
                    "inbox",
                    "budget",
                    at(1, 9),
                ))],
                None,
            )
            .unwrap();
        store
            .set_body(
                "m1",
                &MailBody {
                    html: true,
                    content: "<p>The <b>pineapple</b> forecast</p>".into(),
                },
                at(1, 10),
            )
            .unwrap();
        for query in [
            "pineapple",
            "Sender m1",
            "robin",
            "subject:budget",
            "from:m1@example",
            "to:Reader",
        ] {
            assert_eq!(store.search(query, 10).unwrap().len(), 1, "{query}");
        }
        assert!(store.search("from:robin", 10).unwrap().is_empty());
        let hit = &store.search("pineapple", 10).unwrap()[0];
        assert!(hit.snippet.contains("\u{1}pineapple\u{2}"));
        assert!(store.search("\"", 10).unwrap().is_empty());
    }

    #[test]
    fn a_conversation_spans_folders_and_keeps_recipients() {
        let store = store_with_inbox();
        let mut sent = message("s1", "archive", "c1", at(2, 9));
        sent.cc = vec![MailAddress {
            name: "Casey Copy".into(),
            address: "casey@example.com".into(),
        }];
        store
            .apply_changes(
                "inbox",
                &[MailChange::Upsert(message("m1", "inbox", "c1", at(1, 9)))],
                None,
            )
            .unwrap();
        store
            .apply_changes("archive", &[MailChange::Upsert(sent)], None)
            .unwrap();
        let thread = store.conversation("c1").unwrap();
        assert_eq!(
            thread.iter().map(|m| m.id.as_str()).collect::<Vec<_>>(),
            ["s1", "m1"]
        );
        assert_eq!(thread[0].cc[0].name, "Casey Copy");
        assert_eq!(thread[1].to[0].address, "robin@example.com");
        assert_eq!(store.message("m1").unwrap().unwrap().from.name, "Sender m1");
        assert!(store.message("nope").unwrap().is_none());
    }

    #[test]
    fn database_files_include_sqlite_sidecars() {
        let names: Vec<String> = mail_database_files(Path::new("/data"))
            .into_iter()
            .map(|path| path.file_name().unwrap().to_string_lossy().into_owned())
            .collect();
        assert_eq!(
            names,
            [
                "mail.sqlite3",
                "mail.sqlite3-wal",
                "mail.sqlite3-shm",
                "mail.sqlite3-journal"
            ]
        );
    }
}
