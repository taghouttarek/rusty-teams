//! Drafts written in the app, kept in the mail database until they are sent or discarded: a
//! draft outlives a crash or a restart, and reaches Outlook's Drafts folder when online.

use chrono::{DateTime, Utc};
use graph::{DraftContent, MailAddress};
use rusqlite::{OptionalExtension, params};

use crate::compose::{ComposeKind, outgoing_html};
use crate::error::Result;
use crate::mail_store::{MailStore, address_lines, parse_address_lines};

/// Where a draft stands.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DraftState {
    Editing,
    /// Waiting out undo send, until `send_at` (milliseconds).
    Sending {
        send_at: i64,
    },
    /// The send went out but no answer came: it may have been sent. Never sent again on its
    /// own.
    Unknown,
    /// Outlook refused the send. Nothing went out.
    Failed,
    /// Mail closed while it waited to send: it was not sent.
    Held,
}

impl DraftState {
    fn key(self) -> &'static str {
        match self {
            DraftState::Editing => "editing",
            DraftState::Sending { .. } => "sending",
            DraftState::Unknown => "unknown",
            DraftState::Failed => "failed",
            DraftState::Held => "held",
        }
    }

    fn from_row(key: &str, send_at: Option<i64>) -> DraftState {
        match (key, send_at) {
            ("sending", Some(send_at)) => DraftState::Sending { send_at },
            ("sending", None) | ("held", _) => DraftState::Held,
            ("unknown", _) => DraftState::Unknown,
            ("failed", _) => DraftState::Failed,
            _ => DraftState::Editing,
        }
    }
}

/// A file attached to a draft. The bytes stay in the database until the draft goes.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DraftFile {
    pub local_id: String,
    pub name: String,
    pub content_type: String,
    pub size: u64,
    /// A picture the body shows as `cid:`.
    pub content_id: Option<String>,
    pub server_id: Option<String>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct LocalDraft {
    pub local_id: String,
    pub kind: ComposeKind,
    pub source_id: Option<String>,
    pub conv_key: Option<String>,
    pub server_id: Option<String>,
    pub subject: String,
    pub to: Vec<MailAddress>,
    pub cc: Vec<MailAddress>,
    pub bcc: Vec<MailAddress>,
    pub recipients_edited: bool,
    /// The editor's own format, opaque here.
    pub body_lines: String,
    pub body_html: String,
    pub body_text: String,
    pub quoted_html: Option<String>,
    pub created_at: i64,
    pub updated_at: i64,
    pub saved_version: Option<i64>,
    pub state: DraftState,
    pub files: Vec<DraftFile>,
}

impl LocalDraft {
    pub fn new(local_id: String, kind: ComposeKind, now: DateTime<Utc>) -> Self {
        let now = now.timestamp_millis();
        LocalDraft {
            local_id,
            kind,
            source_id: None,
            conv_key: None,
            server_id: None,
            subject: String::new(),
            to: Vec::new(),
            cc: Vec::new(),
            bcc: Vec::new(),
            recipients_edited: false,
            body_lines: String::new(),
            body_html: String::new(),
            body_text: String::new(),
            quoted_html: None,
            created_at: now,
            updated_at: now,
            saved_version: None,
            state: DraftState::Editing,
            files: Vec::new(),
        }
    }

    pub fn recipient_count(&self) -> usize {
        self.to.len() + self.cc.len() + self.bcc.len()
    }

    /// Outlook has every change.
    pub fn is_saved(&self) -> bool {
        self.server_id.is_some()
            && self.saved_version == Some(self.updated_at)
            && self.files.iter().all(|file| file.server_id.is_some())
    }

    /// What a save writes to Outlook's draft.
    pub fn content(&self, signature: Option<&str>) -> DraftContent {
        DraftContent {
            subject: self.subject.clone(),
            to: self.to.clone(),
            cc: self.cc.clone(),
            bcc: self.bcc.clone(),
            html: outgoing_html(&self.body_html, signature, self.quoted_html.as_deref()),
        }
    }
}

const DRAFT_COLUMNS: &str = "local_id, kind, source_id, conv_key, server_id, subject, to_list,
    cc_list, bcc_list, recipients_edited, body_lines, body_html, body_text, quoted_html,
    created_at, updated_at, saved_version, state, send_at";

fn draft_row(row: &rusqlite::Row<'_>) -> rusqlite::Result<LocalDraft> {
    Ok(LocalDraft {
        local_id: row.get(0)?,
        kind: ComposeKind::from_key(&row.get::<_, String>(1)?),
        source_id: row.get(2)?,
        conv_key: row.get(3)?,
        server_id: row.get(4)?,
        subject: row.get(5)?,
        to: parse_address_lines(&row.get::<_, String>(6)?),
        cc: parse_address_lines(&row.get::<_, String>(7)?),
        bcc: parse_address_lines(&row.get::<_, String>(8)?),
        recipients_edited: row.get(9)?,
        body_lines: row.get(10)?,
        body_html: row.get(11)?,
        body_text: row.get(12)?,
        quoted_html: row.get(13)?,
        created_at: row.get(14)?,
        updated_at: row.get(15)?,
        saved_version: row.get(16)?,
        state: DraftState::from_row(&row.get::<_, String>(17)?, row.get(18)?),
        files: Vec::new(),
    })
}

impl MailStore {
    /// Writes the draft as it is now; its files are kept apart ([`MailStore::add_draft_file`]).
    pub fn save_local_draft(&self, draft: &LocalDraft) -> Result<()> {
        let send_at = match draft.state {
            DraftState::Sending { send_at } => Some(send_at),
            _ => None,
        };
        self.lock().execute(
            "INSERT INTO drafts (local_id, kind, source_id, conv_key, server_id, subject, to_list,
                 cc_list, bcc_list, recipients_edited, body_lines, body_html, body_text,
                 quoted_html, created_at, updated_at, saved_version, state, send_at)
             VALUES (?1, ?2, ?3, ?4, ?5, ?6, ?7, ?8, ?9, ?10, ?11, ?12, ?13, ?14, ?15, ?16, ?17,
                 ?18, ?19)
             ON CONFLICT(local_id) DO UPDATE SET source_id = ?3,
                 conv_key = COALESCE(?4, conv_key),
                 server_id = COALESCE(?5, server_id), subject = ?6, to_list = ?7, cc_list = ?8,
                 bcc_list = ?9, recipients_edited = ?10, body_lines = ?11, body_html = ?12,
                 body_text = ?13, quoted_html = COALESCE(?14, quoted_html), updated_at = ?16,
                 state = ?18, send_at = ?19",
            params![
                draft.local_id,
                draft.kind.key(),
                draft.source_id,
                draft.conv_key,
                draft.server_id,
                draft.subject,
                address_lines(&draft.to),
                address_lines(&draft.cc),
                address_lines(&draft.bcc),
                draft.recipients_edited,
                draft.body_lines,
                draft.body_html,
                draft.body_text,
                draft.quoted_html,
                draft.created_at,
                draft.updated_at,
                draft.saved_version,
                draft.state.key(),
                send_at,
            ],
        )?;
        Ok(())
    }

    /// Removes the drafts the user sent from Outlook: their message is no draft there any
    /// more. One with text Outlook never got stays. Returns which went.
    pub fn drop_sent_drafts(&self, busy: impl Fn(&str) -> bool) -> Result<Vec<String>> {
        let mut dropped = Vec::new();
        for draft in self.local_drafts()? {
            let Some(server_id) = draft.server_id.as_deref().filter(|_| draft.is_saved()) else {
                continue;
            };
            if !busy(&draft.local_id)
                && self
                    .message(server_id)?
                    .is_some_and(|message| !message.is_draft)
            {
                self.remove_local_draft(&draft.local_id)?;
                dropped.push(draft.local_id);
            }
        }
        Ok(dropped)
    }

    /// Writes the draft only if it is not kept yet.
    pub fn keep_local_draft(&self, draft: &LocalDraft) -> Result<()> {
        if self.local_draft(&draft.local_id)?.is_none() {
            self.save_local_draft(draft)?;
        }
        Ok(())
    }

    pub fn local_draft(&self, local_id: &str) -> Result<Option<LocalDraft>> {
        let connection = self.lock();
        let draft = connection
            .prepare_cached(&format!(
                "SELECT {DRAFT_COLUMNS} FROM drafts WHERE local_id = ?1"
            ))?
            .query_row([local_id], draft_row)
            .optional()?;
        let Some(mut draft) = draft else {
            return Ok(None);
        };
        draft.files = files_of(&connection, local_id)?;
        Ok(Some(draft))
    }

    /// Every draft not sent yet, newest change first.
    pub fn local_drafts(&self) -> Result<Vec<LocalDraft>> {
        let connection = self.lock();
        let mut drafts: Vec<LocalDraft> = connection
            .prepare_cached(&format!(
                "SELECT {DRAFT_COLUMNS} FROM drafts ORDER BY updated_at DESC"
            ))?
            .query_map([], draft_row)?
            .collect::<rusqlite::Result<_>>()?;
        for draft in &mut drafts {
            draft.files = files_of(&connection, &draft.local_id)?;
        }
        Ok(drafts)
    }

    /// After a start: a draft that waited to send when Mail closed was not sent, and stays a
    /// draft. Returns how many.
    pub fn hold_interrupted_sends(&self) -> Result<usize> {
        Ok(self.lock().execute(
            "UPDATE drafts SET state = 'held', send_at = NULL WHERE state = 'sending'",
            [],
        )?)
    }

    /// Outlook made the draft: its id, and for a reply its quoted history. Recipients and
    /// subject take Outlook's unless the user changed them meanwhile.
    pub fn link_server_draft(
        &self,
        local_id: &str,
        server: &graph::MailDraft,
    ) -> Result<Option<LocalDraft>> {
        {
            let connection = self.lock();
            connection.execute(
                "UPDATE drafts SET server_id = ?2,
                     quoted_html = CASE WHEN kind = 'new' THEN quoted_html ELSE ?3 END,
                     conv_key = COALESCE(conv_key, ?4)
                 WHERE local_id = ?1",
                params![
                    local_id,
                    server.id,
                    server.body.content,
                    server.conversation_id
                ],
            )?;
            connection.execute(
                "UPDATE drafts SET to_list = ?2, cc_list = ?3, subject = ?4
                 WHERE local_id = ?1 AND kind != 'new' AND recipients_edited = 0",
                params![
                    local_id,
                    address_lines(&server.to),
                    address_lines(&server.cc),
                    server.subject
                ],
            )?;
        }
        self.local_draft(local_id)
    }

    /// Outlook saved the content of `version`. A later edit stays unsaved.
    pub fn mark_draft_saved(&self, local_id: &str, version: i64) -> Result<()> {
        self.lock().execute(
            "UPDATE drafts SET saved_version = ?2 WHERE local_id = ?1",
            params![local_id, version],
        )?;
        Ok(())
    }

    pub fn set_draft_state(&self, local_id: &str, state: DraftState) -> Result<()> {
        let send_at = match state {
            DraftState::Sending { send_at } => Some(send_at),
            _ => None,
        };
        self.lock().execute(
            "UPDATE drafts SET state = ?2, send_at = ?3 WHERE local_id = ?1",
            params![local_id, state.key(), send_at],
        )?;
        Ok(())
    }

    /// Sent or discarded: the draft and its files go.
    pub fn remove_local_draft(&self, local_id: &str) -> Result<()> {
        self.lock()
            .execute("DELETE FROM drafts WHERE local_id = ?1", [local_id])?;
        Ok(())
    }

    pub fn add_draft_file(&self, draft_id: &str, file: &DraftFile, bytes: &[u8]) -> Result<()> {
        self.lock().execute(
            "INSERT INTO draft_files (local_id, draft_id, position, name, content_type,
                 content_id, bytes)
             VALUES (?1, ?2, (SELECT COUNT(*) FROM draft_files WHERE draft_id = ?2), ?3, ?4, ?5,
                 ?6)",
            params![
                file.local_id,
                draft_id,
                file.name,
                file.content_type,
                file.content_id,
                bytes
            ],
        )?;
        Ok(())
    }

    /// Takes a file off the draft. One Outlook already has waits in
    /// [`MailStore::draft_file_removals`] until it is gone there too.
    pub fn remove_draft_file(&self, file_id: &str) -> Result<()> {
        let mut connection = self.lock();
        let transaction = connection.transaction()?;
        transaction.execute(
            "INSERT OR IGNORE INTO draft_file_removals (draft_id, attachment_id)
             SELECT draft_id, server_id FROM draft_files
             WHERE local_id = ?1 AND server_id IS NOT NULL",
            [file_id],
        )?;
        transaction.execute("DELETE FROM draft_files WHERE local_id = ?1", [file_id])?;
        transaction.commit()?;
        Ok(())
    }

    /// Attachments of Outlook's copy that the user removed here.
    pub fn draft_file_removals(&self, draft_id: &str) -> Result<Vec<String>> {
        Ok(self
            .lock()
            .prepare_cached("SELECT attachment_id FROM draft_file_removals WHERE draft_id = ?1")?
            .query_map([draft_id], |row| row.get(0))?
            .collect::<rusqlite::Result<_>>()?)
    }

    pub fn draft_file_removed(&self, draft_id: &str, attachment_id: &str) -> Result<()> {
        self.lock().execute(
            "DELETE FROM draft_file_removals WHERE draft_id = ?1 AND attachment_id = ?2",
            params![draft_id, attachment_id],
        )?;
        Ok(())
    }

    pub fn draft_file_bytes(&self, file_id: &str) -> Result<Option<Vec<u8>>> {
        Ok(self
            .lock()
            .query_row(
                "SELECT bytes FROM draft_files WHERE local_id = ?1",
                [file_id],
                |row| row.get(0),
            )
            .optional()?)
    }

    /// Outlook has the file now. One removed here while it uploaded is noted for removal
    /// there instead. Returns whether the draft still has it.
    pub fn set_draft_file_server(
        &self,
        draft_id: &str,
        file_id: &str,
        server_id: &str,
    ) -> Result<bool> {
        let mut connection = self.lock();
        let transaction = connection.transaction()?;
        let kept = transaction.execute(
            "UPDATE draft_files SET server_id = ?2 WHERE local_id = ?1",
            params![file_id, server_id],
        )? > 0;
        if !kept {
            transaction.execute(
                "INSERT OR IGNORE INTO draft_file_removals (draft_id, attachment_id)
                 SELECT local_id, ?2 FROM drafts WHERE local_id = ?1",
                params![draft_id, server_id],
            )?;
        }
        transaction.commit()?;
        Ok(kept)
    }

    pub fn setting(&self, key: &str) -> Result<Option<String>> {
        Ok(self
            .lock()
            .query_row("SELECT value FROM settings WHERE key = ?1", [key], |row| {
                row.get(0)
            })
            .optional()?)
    }

    pub fn set_setting(&self, key: &str, value: &str) -> Result<()> {
        self.lock().execute(
            "INSERT INTO settings (key, value) VALUES (?1, ?2)
             ON CONFLICT(key) DO UPDATE SET value = ?2",
            params![key, value],
        )?;
        Ok(())
    }
}

fn files_of(connection: &rusqlite::Connection, draft_id: &str) -> Result<Vec<DraftFile>> {
    Ok(connection
        .prepare_cached(
            "SELECT local_id, name, content_type, LENGTH(bytes), content_id, server_id
             FROM draft_files WHERE draft_id = ?1 ORDER BY position",
        )?
        .query_map([draft_id], |row| {
            Ok(DraftFile {
                local_id: row.get(0)?,
                name: row.get(1)?,
                content_type: row.get(2)?,
                size: row.get::<_, i64>(3)? as u64,
                content_id: row.get(4)?,
                server_id: row.get(5)?,
            })
        })?
        .collect::<rusqlite::Result<_>>()?)
}

#[cfg(test)]
mod drafts_tests {
    use super::*;

    fn written(store: &MailStore) -> LocalDraft {
        let mut draft = LocalDraft::new("local-1".into(), ComposeKind::Reply, Utc::now());
        draft.source_id = Some("m1".into());
        draft.conv_key = Some("c1".into());
        draft.subject = "RE: Plan".into();
        draft.to = vec![MailAddress {
            name: "Ada".into(),
            address: "ada@example.com".into(),
        }];
        draft.body_text = "Sounds good".into();
        draft.body_html = "<p>Sounds good</p>".into();
        store.save_local_draft(&draft).unwrap();
        store
            .add_draft_file(
                "local-1",
                &DraftFile {
                    local_id: "file-1".into(),
                    name: "notes.txt".into(),
                    content_type: "text/plain".into(),
                    size: 0,
                    content_id: None,
                    server_id: None,
                },
                b"hello",
            )
            .unwrap();
        draft
    }

    #[test]
    fn a_draft_survives_a_crash() {
        let folder = tempfile::tempdir().unwrap();
        let path = folder.path().join(crate::MAIL_DATABASE_FILE);
        {
            let store = MailStore::open(&path).unwrap();
            written(&store);
            let mut sending = store.local_draft("local-1").unwrap().unwrap();
            sending.state = DraftState::Sending {
                send_at: Utc::now().timestamp_millis() + 10_000,
            };
            store.save_local_draft(&sending).unwrap();
            // No clean close: the process ends here.
            std::mem::forget(store);
        }
        let store = MailStore::open(&path).unwrap();
        assert_eq!(store.hold_interrupted_sends().unwrap(), 1);
        let draft = store.local_draft("local-1").unwrap().unwrap();
        assert_eq!(draft.body_text, "Sounds good");
        assert_eq!(draft.to[0].address, "ada@example.com");
        assert_eq!(
            draft.state,
            DraftState::Held,
            "closed inside undo send: not sent"
        );
        assert_eq!(draft.files.len(), 1);
        assert_eq!(draft.files[0].size, 5);
        assert_eq!(store.draft_file_bytes("file-1").unwrap().unwrap(), b"hello");
    }

    #[test]
    fn outlooks_reply_fills_in_until_the_user_edits_recipients() {
        let store = MailStore::open_in_memory().unwrap();
        let draft = written(&store);
        let server = graph::MailDraft {
            id: "server-1".into(),
            conversation_id: Some("c1".into()),
            subject: "RE: Plan".into(),
            to: vec![MailAddress {
                name: "Ada Reply-To".into(),
                address: "team@example.com".into(),
            }],
            cc: Vec::new(),
            bcc: Vec::new(),
            body: graph::MailBody {
                html: true,
                content: "<hr><p>From: Ada</p>".into(),
            },
            web_link: None,
        };
        let linked = store
            .link_server_draft("local-1", &server)
            .unwrap()
            .unwrap();
        assert_eq!(linked.to[0].address, "team@example.com");
        assert_eq!(linked.quoted_html.as_deref(), Some("<hr><p>From: Ada</p>"));
        assert!(!linked.is_saved(), "the text is not on Outlook yet");

        let mut edited = draft.clone();
        edited.recipients_edited = true;
        edited.server_id = Some("server-1".into());
        store.save_local_draft(&edited).unwrap();
        let relinked = store
            .link_server_draft("local-1", &server)
            .unwrap()
            .unwrap();
        assert_eq!(
            relinked.to[0].address, "ada@example.com",
            "the user's choice stays"
        );
    }

    #[test]
    fn removing_a_draft_takes_its_files() {
        let store = MailStore::open_in_memory().unwrap();
        written(&store);
        store.remove_local_draft("local-1").unwrap();
        assert!(store.local_draft("local-1").unwrap().is_none());
        assert!(store.draft_file_bytes("file-1").unwrap().is_none());
    }
}
