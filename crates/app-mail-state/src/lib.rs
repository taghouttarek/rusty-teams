//! Fork only (docs/fork-mail.md): Outlook mail of the home org, one entity above `AppState`.
//!
//! Nothing here runs before Mail first opens: [`mail`] makes the entity then, and opens the
//! mail database off the UI thread. Every database read runs on the background executor and
//! every Graph call on the network runtime; the UI thread only swaps the results in.

pub mod body;
pub mod compose;
pub mod files;
pub mod search;
pub mod settings;

use std::collections::{HashMap, HashSet, VecDeque};
use std::path::{Path, PathBuf};
use std::sync::Arc;
use std::time::{Duration, Instant};

use app_base::ui_locale::{tr, tr_args};
use chrono::Utc;
use gpui_kit::*;
use graph::{Graph, WellKnownFolder};
use mail::{
    ApiError, FolderRow, Limited, ListRow, MAIL_DATABASE_FILE, MailStore, MessageDetail,
    SyncConfig, Triage, Undo,
};
use state::app_state::{AppState, Mode};
use state::backend::ConnectionState;
use state::notice::NoticeAction;

pub use body::{BodyImage, BodyPart, ImageKind, PreparedBody};
pub use files::{MessageFiles, download_key};
pub use search::{OutlookSearch, SearchFilters, SearchScope, SearchSince, switcher_search};

/// Rows a list read adds; the list asks for more as it nears its end.
pub const LIST_PAGE: usize = 100;
/// Rows from the end of the list at which the next page loads.
pub const LIST_PREFETCH: usize = 30;
const VISIBLE_POLL: Duration = Duration::from_secs(60);
const HIDDEN_POLL: Duration = Duration::from_secs(5 * 60);
/// Conversations after the open one whose newest body is fetched ahead.
pub const PREFETCH_AHEAD: usize = 2;
/// A move waits this long before it goes to Outlook, as long as its notice offers Undo.
const UNDO_HOLD: Duration = Duration::from_secs(6);
/// Read and flag changes wait this long, so quick toggles send once.
const REPLAY_DELAY: Duration = Duration::from_millis(1500);
/// Prepared bodies kept, most recent first.
const BODY_CACHE: usize = 40;

pub(crate) type Api = Limited<Graph>;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum MailStatus {
    /// The database is opening.
    Opening,
    Ready,
    /// The last sync could not reach Outlook; the cached mail stays.
    Offline,
    /// The session needs a new sign-in.
    SignIn,
    /// Outlook refused or the database failed; the cached mail stays when there is any.
    Failed,
}

/// Where the list stands below its last row.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ListEnd {
    /// More rows wait in the database or in Outlook.
    More,
    Loading,
    /// The folder's first message is shown.
    Complete,
}

pub struct MailState {
    app: WeakEntity<AppState>,
    mode: Mode,
    database: Option<PathBuf>,
    store: Option<Arc<MailStore>>,
    api: Option<Arc<Api>>,
    /// Presses Send on Outlook's page, for an account that may not send through Graph.
    pub(crate) web_sender: Option<Arc<dyn mail::WebSender>>,
    status: MailStatus,
    folders: Vec<FolderRow>,
    folder: Option<String>,
    rows: Vec<ListRow>,
    list_end: ListEnd,
    /// Bumped when the folder or the filter changes, so a late read for the old list is dropped.
    list_generation: u64,
    unread_only: bool,
    selected: Option<String>,
    thread: Vec<MessageDetail>,
    expanded: HashSet<String>,
    /// The message a search hit opened, expanded with the newest when its conversation shows.
    pub(crate) hit_message: Option<String>,
    bodies: HashMap<String, Arc<PreparedBody>>,
    body_order: VecDeque<String>,
    loading_bodies: HashSet<String>,
    /// Bodies fetched ahead for the next conversations, by message id.
    prefetch: HashMap<String, Prefetch>,
    failed_bodies: HashSet<String>,
    pictures_shown: HashSet<String>,
    visible: bool,
    online: bool,
    folders_synced: bool,
    syncing: HashSet<String>,
    synced_this_session: HashSet<String>,
    poll: Option<Task<()>>,
    replay: Option<Task<()>>,
    replay_at: Option<Instant>,
    replaying: bool,
    replay_again: bool,
    compose: compose::ComposeSlot,
    files: files::FileSlot,
    search: search::SearchSlot,
    /// A conversation asked for before the database opened.
    pending_open: Option<String>,
    /// Conversations in one row (Outlook's default), or a row per message.
    grouped: bool,
    notify_new_mail: bool,
    /// The MCP mail tools may read this mailbox (`settings.rs`).
    agents_read_mail: bool,
    /// When Mail was first opened, until its list shows: logged once, as a time only.
    opened_at: Option<std::time::Instant>,
    _app_observer: Option<Subscription>,
}

/// The Mail state of `app`'s org, made on first use.
pub fn mail(app: &Entity<AppState>, cx: &mut App) -> Entity<MailState> {
    let existing = app.read(cx).mail.clone();
    if let Some(mail) = existing.and_then(|mail| mail.downcast().ok()) {
        return mail;
    }
    let mail = cx.new(|cx| MailState::new(app, cx));
    let slot = mail.clone().into_any();
    app.update(cx, |state, _| state.mail = Some(slot));
    mail
}

/// The Mail state if Mail has opened in this org; never makes one.
pub fn existing_mail(app: &Entity<AppState>, cx: &App) -> Option<Entity<MailState>> {
    app.read(cx).mail.clone()?.downcast().ok()
}

/// The mail database of the account whose chat cache is `database`: next to it, in the
/// account's own folder, so `--account` keeps them apart and sign-out removes it.
pub fn mail_database_path(database: &Path) -> PathBuf {
    database.parent().map_or_else(
        || PathBuf::from(MAIL_DATABASE_FILE),
        |folder| folder.join(MAIL_DATABASE_FILE),
    )
}

/// Outlook for this org's Mail: none in demo, in a guest org, or before sign-in made the engine.
fn mail_api(state: &AppState) -> Option<Arc<Api>> {
    if state.mode.demo || !state.mail_available() {
        return None;
    }
    let engine = state.engine.as_ref()?;
    Some(Arc::new(Limited::new(Graph::new(
        engine.remote().session().clone(),
    ))))
}

impl MailState {
    fn new(app: &Entity<AppState>, cx: &mut Context<Self>) -> Self {
        let state = app.read(cx);
        let mode = state.mode;
        let database = state.mail_database();
        let online = matches!(state.connection, ConnectionState::Online);
        let api = mail_api(state);
        let observer = cx.observe(app, |this: &mut Self, app, cx| {
            let state = app.read(cx);
            let online = matches!(state.connection, ConnectionState::Online);
            // Mail shown at start opens before sign-in has made the engine: it connects
            // when the engine arrives.
            let connected = this.api.is_none() && {
                this.api = mail_api(state);
                this.api.is_some()
            };
            if connected && this.store.is_some() {
                this.check_outlook_rights(cx);
            }
            if connected || (online && !this.online) {
                this.online = online;
                this.poll_now(cx);
            }
            this.online = online;
        });
        let mut mail = MailState {
            app: app.downgrade(),
            mode,
            database,
            store: None,
            api,
            web_sender: None,
            status: MailStatus::Opening,
            folders: Vec::new(),
            folder: None,
            rows: Vec::new(),
            list_end: ListEnd::Loading,
            list_generation: 0,
            unread_only: false,
            selected: None,
            thread: Vec::new(),
            expanded: HashSet::new(),
            hit_message: None,
            bodies: HashMap::new(),
            body_order: VecDeque::new(),
            loading_bodies: HashSet::new(),
            prefetch: HashMap::new(),
            failed_bodies: HashSet::new(),
            pictures_shown: HashSet::new(),
            visible: false,
            online,
            folders_synced: false,
            syncing: HashSet::new(),
            synced_this_session: HashSet::new(),
            poll: None,
            replay: None,
            replay_at: None,
            replaying: false,
            replay_again: false,
            compose: Default::default(),
            files: Default::default(),
            search: Default::default(),
            pending_open: None,
            grouped: true,
            notify_new_mail: true,
            agents_read_mail: false,
            opened_at: Some(std::time::Instant::now()),
            _app_observer: Some(observer),
        };
        mail.open(cx);
        mail
    }

    // ---- reading ----

    pub fn status(&self) -> MailStatus {
        self.status
    }

    pub fn is_demo(&self) -> bool {
        self.mode.demo
    }

    pub fn read_only(&self) -> bool {
        self.mode.read_only
    }

    pub fn folders(&self) -> &[FolderRow] {
        &self.folders
    }

    pub fn folder(&self) -> Option<&FolderRow> {
        let id = self.folder.as_deref()?;
        self.folders.iter().find(|folder| folder.id == id)
    }

    pub fn rows(&self) -> &[ListRow] {
        &self.rows
    }

    pub fn list_end(&self) -> ListEnd {
        self.list_end
    }

    pub fn unread_only(&self) -> bool {
        self.unread_only
    }

    /// The folder syncs now, so an empty list may still fill.
    pub fn syncing_folder(&self) -> bool {
        self.folder
            .as_ref()
            .is_some_and(|folder| self.syncing.contains(folder))
    }

    pub fn selected(&self) -> Option<&str> {
        self.selected.as_deref()
    }

    /// The selected conversation, newest message first.
    pub fn thread(&self) -> &[MessageDetail] {
        &self.thread
    }

    pub fn is_expanded(&self, message_id: &str) -> bool {
        self.expanded.contains(message_id)
    }

    pub fn body(&self, message_id: &str) -> Option<&Arc<PreparedBody>> {
        self.bodies.get(message_id)
    }

    pub fn body_failed(&self, message_id: &str) -> bool {
        self.failed_bodies.contains(message_id)
    }

    pub fn pictures_shown(&self, message_id: &str) -> bool {
        self.pictures_shown.contains(message_id)
    }

    pub fn inbox_unread(&self) -> u32 {
        self.folders
            .iter()
            .find(|folder| folder.well_known == Some(WellKnownFolder::Inbox))
            .map_or(0, |folder| folder.unread)
    }

    // ---- opening and polling ----

    fn open(&mut self, cx: &mut Context<Self>) {
        let database = self.database.clone();
        let demo = self.mode.demo;
        let opening = cx.background_spawn(async move {
            let store = match (&database, demo) {
                (Some(path), false) => MailStore::open(path)?,
                _ => MailStore::open_in_memory()?,
            };
            if demo {
                mail::demo::seed(&store, Utc::now(), mail::demo::bulk())?;
            }
            let folders = store.folders()?;
            mail::Result::Ok((Arc::new(store), folders))
        });
        cx.spawn(async move |this, cx| {
            let opened = opening.await;
            this.update(cx, |this, cx| match opened {
                Ok((store, folders)) => {
                    this.store = Some(store);
                    this.status = if this.mode.demo {
                        mail::demo::status_shown().map_or(
                            MailStatus::Ready,
                            |status| match status {
                                mail::demo::DemoStatus::Offline => MailStatus::Offline,
                                mail::demo::DemoStatus::Failed => MailStatus::Failed,
                            },
                        )
                    } else {
                        MailStatus::Ready
                    };
                    this.set_folders(folders, cx);
                    this.open_compose(cx);
                    this.load_settings(cx);
                    this.poll_now(cx);
                    if let Some(key) = this.pending_open.take() {
                        this.select(key, cx);
                    }
                }
                Err(error) => {
                    log::warn!("mail: database did not open: {}", error_kind(&error));
                    this.status = MailStatus::Failed;
                    this.list_end = ListEnd::Complete;
                    cx.notify();
                }
            })
            .ok();
        })
        .detach();
    }

    /// Mail shows or hides. Showing polls at once; the poll then runs every minute, and every
    /// five minutes while Mail is hidden.
    pub fn set_visible(&mut self, visible: bool, cx: &mut Context<Self>) {
        if self.visible == visible {
            return;
        }
        self.visible = visible;
        if visible {
            self.poll_now(cx);
        } else {
            self.schedule_poll(cx);
        }
    }

    fn schedule_poll(&mut self, cx: &mut Context<Self>) {
        if self.api.is_none() {
            self.poll = None;
            return;
        }
        let delay = if self.visible {
            VISIBLE_POLL
        } else {
            HIDDEN_POLL
        };
        self.poll = Some(cx.spawn(async move |this, cx| {
            cx.background_executor().timer(delay).await;
            this.update(cx, |this, cx| this.poll_now(cx)).ok();
        }));
    }

    /// Syncs the Inbox, and the open folder while Mail shows.
    pub fn poll_now(&mut self, cx: &mut Context<Self>) {
        if self.store.is_none() || self.api.is_none() {
            return;
        }
        // Changes made offline go out first; one still inside its undo time waits for it.
        if self.replay.is_none() {
            self.replay_now(cx);
        }
        self.check_outlook_rights(cx);
        self.save_waiting(cx);
        self.sync(None, cx);
        if self.visible
            && let Some(folder) = self.folder.clone()
            && self.folder().and_then(|folder| folder.well_known) != Some(WellKnownFolder::Inbox)
        {
            self.sync(Some(folder), cx);
        }
        self.schedule_poll(cx);
    }

    /// Retries after an error, from the banner.
    pub fn retry(&mut self, cx: &mut Context<Self>) {
        if self.store.is_none() {
            self.status = MailStatus::Opening;
            cx.notify();
            self.open(cx);
            return;
        }
        self.poll_now(cx);
    }

    /// Syncs `folder`, or the Inbox; the folder list first when it has not synced this session.
    fn sync(&mut self, folder: Option<String>, cx: &mut Context<Self>) {
        let (Some(store), Some(api)) = (self.store.clone(), self.api.clone()) else {
            return;
        };
        // One sync per folder at a time: two rounds of one folder would sweep each other's
        // messages. "" stands for the Inbox while its id is not known yet.
        let inbox = self.well_known_id(WellKnownFolder::Inbox);
        let is_inbox = folder.is_none() || folder == inbox;
        let resolved = folder.clone().or_else(|| inbox.clone());
        if resolved
            .as_ref()
            .is_some_and(|id| self.syncing.contains(id))
            || (is_inbox && self.syncing.contains(""))
        {
            return;
        }
        let key = folder.clone().unwrap_or_default();
        self.syncing.insert(key.clone());
        if folder.is_none()
            && let Some(inbox) = inbox
        {
            // Syncing it shows on the list too.
            self.syncing.insert(inbox);
        }
        cx.notify();
        let refresh_folders = !self.folders_synced;
        let (signals, mut received) = tokio::sync::mpsc::unbounded_channel::<Signal>();
        let synced = app_base::runtime::spawn(async move {
            if refresh_folders {
                mail::refresh_folders(&*api, &store).await?;
                let _ = signals.send(Signal::Folders);
            }
            let folder = match folder {
                Some(folder) => folder,
                None => match store.folder_id(WellKnownFolder::Inbox)? {
                    Some(inbox) => inbox,
                    None => return Ok(None),
                },
            };
            let outcome = mail::sync_folder(
                &*api,
                &store,
                &folder,
                SyncConfig::default(),
                Utc::now(),
                |_| {
                    let _ = signals.send(Signal::Page);
                },
            )
            .await?;
            let _ = signals.send(Signal::Folders);
            mail::Result::Ok(Some((folder, outcome)))
        });
        cx.spawn(async move |this, cx| {
            while let Some(signal) = received.recv().await {
                let updated = this.update(cx, |this, cx| match signal {
                    Signal::Folders => {
                        this.folders_synced = true;
                        this.reload_folders(cx);
                    }
                    Signal::Page => this.reload_list(cx),
                });
                if updated.is_err() {
                    return;
                }
            }
            let result = synced.await;
            this.update(cx, |this, cx| {
                this.syncing.remove(&key);
                if key.is_empty()
                    && let Some(inbox) = this.well_known_id(WellKnownFolder::Inbox)
                {
                    this.syncing.remove(&inbox);
                }
                match result {
                    Ok(Ok(Some((folder, outcome)))) => {
                        log::info!(
                            "mail: synced a folder: {} pages, {} changed, {} removed, {} swept{}",
                            outcome.pages,
                            outcome.upserts,
                            outcome.removals,
                            outcome.swept,
                            if outcome.restarted { ", restarted" } else { "" }
                        );
                        if this.well_known_id(WellKnownFolder::Inbox).as_ref() == Some(&folder) {
                            this.announce_new_mail(outcome.new_unread, cx);
                        }
                        this.synced_this_session.insert(folder);
                        this.status = MailStatus::Ready;
                    }
                    Ok(Ok(None)) => this.status = MailStatus::Ready,
                    Ok(Err(error)) => this.sync_failed(&error),
                    Err(_) => this.status = MailStatus::Failed,
                }
                cx.notify();
            })
            .ok();
        })
        .detach();
    }

    fn sync_failed(&mut self, error: &mail::Error) {
        log::warn!("mail: sync failed: {}", error_kind(error));
        self.status = match error {
            mail::Error::Api(ApiError::Offline { .. }) => MailStatus::Offline,
            mail::Error::Api(ApiError::SignIn) => MailStatus::SignIn,
            // Outlook asked to wait; the next poll tries again.
            mail::Error::Api(ApiError::Throttled { .. }) => self.status,
            _ => MailStatus::Failed,
        };
    }

    fn well_known_id(&self, well_known: WellKnownFolder) -> Option<String> {
        self.folders
            .iter()
            .find(|folder| folder.well_known == Some(well_known))
            .map(|folder| folder.id.clone())
    }

    // ---- folders ----

    pub(crate) fn reload_folders(&mut self, cx: &mut Context<Self>) {
        let Some(store) = self.store.clone() else {
            return;
        };
        let reading = cx.background_spawn(async move { store.folders() });
        cx.spawn(async move |this, cx| {
            let folders = reading.await;
            this.update(cx, |this, cx| match folders {
                Ok(folders) => this.set_folders(folders, cx),
                Err(error) => log::warn!("mail: folders did not load: {}", error_kind(&error)),
            })
            .ok();
        })
        .detach();
    }

    fn set_folders(&mut self, folders: Vec<FolderRow>, cx: &mut Context<Self>) {
        self.folders = folders;
        if let Some(app) = self.app.upgrade() {
            state::mail_slot::set_mail_unread(app.entity_id(), self.inbox_unread(), cx);
        }
        let current = self
            .folder
            .as_ref()
            .filter(|id| self.folders.iter().any(|folder| &folder.id == *id));
        if current.is_none() {
            match self.well_known_id(WellKnownFolder::Inbox) {
                Some(inbox) => self.open_folder(inbox, cx),
                None => {
                    self.list_end = if self.folders_synced || self.api.is_none() {
                        ListEnd::Complete
                    } else {
                        ListEnd::Loading
                    };
                }
            }
        }
        cx.notify();
    }

    /// Shows `folder_id`. A folder other than the Inbox syncs the first time it opens.
    pub fn open_folder(&mut self, folder_id: String, cx: &mut Context<Self>) {
        let same = self.folder.as_deref() == Some(folder_id.as_str());
        self.folder = Some(folder_id.clone());
        if !same {
            self.list_generation += 1;
            self.rows.clear();
            self.selected = None;
            self.thread.clear();
            self.expanded.clear();
        }
        self.list_end = ListEnd::Loading;
        self.reload_list(cx);
        if !self.synced_this_session.contains(&folder_id) && self.store.is_some() {
            self.sync(Some(folder_id), cx);
        }
        cx.notify();
    }

    pub fn set_unread_only(&mut self, unread_only: bool, cx: &mut Context<Self>) {
        if self.unread_only == unread_only {
            return;
        }
        self.unread_only = unread_only;
        self.list_generation += 1;
        self.rows.clear();
        self.list_end = ListEnd::Loading;
        self.reload_list(cx);
        cx.notify();
    }

    // ---- the list ----

    /// Reads the list again from the top, as long as it is now, after a sync page.
    pub(crate) fn reload_list(&mut self, cx: &mut Context<Self>) {
        let (Some(store), Some(folder)) = (self.store.clone(), self.folder.clone()) else {
            return;
        };
        let limit = self.rows.len().max(LIST_PAGE);
        let generation = self.list_generation;
        let unread_only = self.unread_only;
        let grouped = self.grouped;
        let reading =
            cx.background_spawn(
                async move { store.list(&folder, None, limit, unread_only, grouped) },
            );
        cx.spawn(async move |this, cx| {
            let rows = reading.await;
            this.update(cx, |this, cx| {
                if this.list_generation != generation {
                    return;
                }
                match rows {
                    Ok(rows) => {
                        let full = rows.len() >= limit;
                        if !rows.is_empty()
                            && let Some(at) = this.opened_at.take()
                        {
                            log::info!(
                                "mail: list ready {:.1} ms after Mail opened",
                                at.elapsed().as_secs_f64() * 1000.
                            );
                        }
                        this.rows = rows;
                        this.list_end = if full {
                            ListEnd::More
                        } else {
                            this.end_below()
                        };
                        this.refresh_thread(cx);
                    }
                    Err(error) => {
                        log::warn!("mail: list did not load: {}", error_kind(&error));
                        this.list_end = ListEnd::Complete;
                    }
                }
                cx.notify();
            })
            .ok();
        })
        .detach();
    }

    /// Below the rows the database holds: Outlook may have older mail.
    fn end_below(&self) -> ListEnd {
        if self.api.is_some() && !self.unread_only {
            ListEnd::More
        } else {
            ListEnd::Complete
        }
    }

    /// The list nears its end: the next rows from the database, else older mail from Outlook.
    pub fn load_more(&mut self, cx: &mut Context<Self>) {
        if self.list_end != ListEnd::More {
            return;
        }
        let (Some(store), Some(folder)) = (self.store.clone(), self.folder.clone()) else {
            return;
        };
        self.list_end = ListEnd::Loading;
        let cursor = self.rows.last().map(ListRow::cursor);
        let generation = self.list_generation;
        let unread_only = self.unread_only;
        let grouped = self.grouped;
        let api = self.api.clone().filter(|_| !unread_only);
        let loading = self.run(
            async move {
                let local =
                    store.list(&folder, cursor.as_ref(), LIST_PAGE, unread_only, grouped)?;
                if local.len() >= LIST_PAGE {
                    return mail::Result::Ok((local, true));
                }
                let Some(api) = api else {
                    return Ok((local, false));
                };
                if store.history_complete(&folder)? {
                    return Ok((local, false));
                }
                let came = mail::load_older(&*api, &store, &folder, Utc::now()).await?;
                let rows = store.list(&folder, cursor.as_ref(), LIST_PAGE, unread_only, grouped)?;
                Ok((rows, came > 0))
            },
            cx,
        );
        cx.spawn(async move |this, cx| {
            let loaded = loading.await;
            this.update(cx, |this, cx| {
                if this.list_generation != generation {
                    return;
                }
                match loaded {
                    Some(Ok((rows, more))) => {
                        let known: HashSet<&str> =
                            this.rows.iter().map(|row| row.key.as_str()).collect();
                        let fresh: Vec<ListRow> = rows
                            .into_iter()
                            .filter(|row| !known.contains(row.key.as_str()))
                            .collect();
                        this.rows.extend(fresh);
                        this.list_end = if more {
                            ListEnd::More
                        } else {
                            ListEnd::Complete
                        };
                    }
                    Some(Err(error)) => {
                        this.sync_failed(&error);
                        // Scrolling again retries.
                        this.list_end = ListEnd::More;
                    }
                    None => this.list_end = ListEnd::More,
                }
                cx.notify();
            })
            .ok();
        })
        .detach();
    }

    // ---- triage ----

    /// Changes are allowed: not in read-only mode, and the cache is open.
    pub fn can_triage(&self) -> bool {
        !self.mode.read_only && self.store.is_some()
    }

    /// Where Archive and Delete move to, when the mailbox has those folders and the open
    /// folder is not already that one. Nothing here deletes for good.
    pub fn move_target(&self, action: RowAction) -> Option<String> {
        let well_known = match action {
            RowAction::Archive => WellKnownFolder::Archive,
            RowAction::Delete => WellKnownFolder::Deleted,
            RowAction::MoveTo(ref folder) => {
                return (self.folder.as_ref() != Some(folder)).then(|| folder.clone());
            }
            _ => return None,
        };
        self.well_known_id(well_known)
            .filter(|target| self.folder.as_ref() != Some(target))
    }

    /// Applies `action` to every message of conversation `key` in the open folder.
    pub fn act(&mut self, key: &str, action: RowAction, cx: &mut Context<Self>) {
        if !self.can_triage() {
            return;
        }
        let Some(folder) = self.folder.clone() else {
            return;
        };
        let (triage, notice) = match &action {
            RowAction::Read(read) => (Triage::Read(*read), None),
            RowAction::Flag(flag) => (Triage::Flag(*flag), None),
            RowAction::Archive | RowAction::Delete | RowAction::MoveTo(_) => {
                let Some(target) = self.move_target(action.clone()) else {
                    return;
                };
                let name = self
                    .folders
                    .iter()
                    .find(|folder| folder.id == target)
                    .map_or_else(String::new, |folder| folder.name.clone());
                let text = match action {
                    RowAction::Delete => tr("mail.deleted"),
                    _ => tr_args(
                        "mail.moved_to",
                        &HashMap::from([("folder".to_owned(), name)]),
                    ),
                };
                (Triage::Move(target), Some(text))
            }
        };
        if matches!(triage, Triage::Move(_)) && self.selected.as_deref() == Some(key) {
            // Like Outlook, the next conversation opens in its place.
            let index = self.rows.iter().position(|row| row.key == key);
            let next = index.and_then(|index| {
                self.rows.get(index + 1).or_else(|| {
                    index
                        .checked_sub(1)
                        .and_then(|before| self.rows.get(before))
                })
            });
            match next.map(|row| row.key.clone()) {
                Some(next) => self.select(next, cx),
                None => self.clear_selection(cx),
            }
        }
        if matches!(triage, Triage::Move(_)) {
            // Gone from this list at once.
            self.rows.retain(|row| row.key != key);
            cx.notify();
        }
        let Some(store) = self.store.clone() else {
            return;
        };
        let key = key.to_owned();
        let grouped = self.grouped;
        let finding = cx.background_spawn(async move {
            if grouped {
                store.conversation_ids(&folder, &key)
            } else {
                Ok(vec![key])
            }
        });
        cx.spawn(async move |this, cx| {
            let Ok(ids) = finding.await else {
                return;
            };
            this.update(cx, |this, cx| this.triage_ids(ids, triage, notice, cx))
                .ok();
        })
        .detach();
    }

    fn triage_ids(
        &mut self,
        ids: Vec<String>,
        triage: Triage,
        notice: Option<String>,
        cx: &mut Context<Self>,
    ) {
        let Some(store) = self.store.clone() else {
            return;
        };
        let is_move = matches!(triage, Triage::Move(_));
        let applying = cx.background_spawn(async move { store.triage(&ids, &triage, Utc::now()) });
        cx.spawn(async move |this, cx| {
            let applied = applying.await;
            this.update(cx, |this, cx| {
                match applied {
                    Ok(undo) => {
                        this.after_change(cx);
                        if let Some(text) = notice.filter(|_| !undo.is_empty()) {
                            this.raise_notice(text, Some(undo), cx);
                        }
                        // A move waits out its undo time, so Undo then sends nothing.
                        this.schedule_replay(if is_move { UNDO_HOLD } else { REPLAY_DELAY }, cx);
                    }
                    Err(error) => {
                        log::warn!("mail: a change did not apply: {}", error_kind(&error));
                        this.raise_notice(tr("mail.action_failed"), None, cx);
                        this.after_change(cx);
                    }
                }
            })
            .ok();
        })
        .detach();
    }

    /// Puts messages back as they were, from Undo on the notice.
    pub fn undo(&mut self, undo: Undo, cx: &mut Context<Self>) {
        let Some(store) = self.store.clone() else {
            return;
        };
        let undoing = cx.background_spawn(async move { store.undo(&undo, Utc::now()) });
        cx.spawn(async move |this, cx| {
            let undone = undoing.await;
            this.update(cx, |this, cx| {
                if let Err(error) = undone {
                    log::warn!("mail: undo did not apply: {}", error_kind(&error));
                }
                this.after_change(cx);
                this.schedule_replay(REPLAY_DELAY, cx);
            })
            .ok();
        })
        .detach();
    }

    /// The list, the folder counts and the open conversation read the cache again.
    fn after_change(&mut self, cx: &mut Context<Self>) {
        self.reload_list(cx);
        self.reload_folders(cx);
        self.refresh_thread(cx);
    }

    pub(crate) fn raise_notice(&self, text: String, undo: Option<Undo>, cx: &mut Context<Self>) {
        let Some(app) = self.app.upgrade() else {
            return;
        };
        let mail = cx.entity().downgrade();
        let action = undo.map(|undo| {
            NoticeAction::new(&tr("state.label.undo"), move |_, cx| {
                let (mail, undo) = (mail.clone(), undo.clone());
                // AppState is in its update here; Mail updates after it.
                cx.defer(move |cx| {
                    if let Some(mail) = mail.upgrade() {
                        mail.update(cx, |mail, cx| mail.undo(undo, cx));
                    }
                });
            })
        });
        app.update(cx, |state, cx| state.raise_notice(text, action, cx));
    }

    fn schedule_replay(&mut self, delay: Duration, cx: &mut Context<Self>) {
        if self.api.is_none() {
            return;
        }
        let at = Instant::now() + delay;
        if self.replay.is_some() && self.replay_at.is_some_and(|planned| planned >= at) {
            return;
        }
        self.replay_at = Some(at);
        self.replay = Some(cx.spawn(async move |this, cx| {
            cx.background_executor().timer(delay).await;
            this.update(cx, |this, cx| this.replay_now(cx)).ok();
        }));
    }

    /// Sends queued changes to Outlook, in order.
    fn replay_now(&mut self, cx: &mut Context<Self>) {
        self.replay = None;
        self.replay_at = None;
        // Read-only: changes queued in an earlier run stay queued.
        if self.mode.read_only {
            return;
        }
        let (Some(store), Some(api)) = (self.store.clone(), self.api.clone()) else {
            return;
        };
        if self.replaying {
            self.replay_again = true;
            return;
        }
        self.replaying = true;
        let replaying = app_base::runtime::spawn(async move {
            if store.pending_count()? == 0 {
                return Ok(mail::Replay::default());
            }
            mail::replay_actions(&*api, &store).await
        });
        cx.spawn(async move |this, cx| {
            let replayed = replaying.await;
            this.update(cx, |this, cx| {
                this.replaying = false;
                match replayed {
                    Ok(Ok(replay)) => {
                        if replay.sent > 0 || !replay.rejected.is_empty() {
                            log::info!(
                                "mail: sent {} changes, {} refused",
                                replay.sent,
                                replay.rejected.len()
                            );
                        }
                        if !replay.rejected.is_empty() {
                            this.raise_notice(tr("mail.action_failed"), None, cx);
                            this.after_change(cx);
                        }
                        if let Some(error) = replay.stopped {
                            this.sync_failed(&mail::Error::Api(error));
                            cx.notify();
                        }
                    }
                    Ok(Err(error)) => this.sync_failed(&error),
                    Err(_) => {}
                }
                if std::mem::take(&mut this.replay_again) {
                    this.schedule_replay(REPLAY_DELAY, cx);
                }
            })
            .ok();
        })
        .detach();
    }

    // ---- the reading pane ----

    /// Opens a conversation of the list in the reading pane.
    pub fn select(&mut self, key: String, cx: &mut Context<Self>) {
        if self.selected.as_deref() == Some(key.as_str()) {
            return;
        }
        // An answer being written under another conversation closes; it stays a draft.
        let inline_elsewhere = self.compose().is_some_and(|compose| {
            !compose.popped && compose.draft.conv_key.as_deref() != Some(key.as_str())
        });
        if inline_elsewhere {
            self.close_compose(cx);
        }
        // Like Outlook, a conversation shows the answer kept for it.
        if let Some(draft) = self.draft_for(&key).map(str::to_owned)
            && self.compose().is_none()
        {
            self.open_draft(draft, cx);
        }
        self.selected = Some(key);
        self.thread.clear();
        self.expanded.clear();
        self.hit_message = None;
        self.prefetch_next(cx);
        self.refresh_thread(cx);
        cx.notify();
    }

    /// Opens a conversation from elsewhere (Ctrl+K): now, or once the database is open.
    pub fn open_conversation(&mut self, key: String, cx: &mut Context<Self>) {
        if self.store.is_none() {
            self.pending_open = Some(key);
            return;
        }
        self.select(key, cx);
    }

    /// Fetches ahead the newest body of the next two conversations, so the arrow keys open
    /// them at once. Moving on cancels what is no longer next, request included.
    fn prefetch_next(&mut self, cx: &mut Context<Self>) {
        let index = self
            .selected
            .as_ref()
            .and_then(|key| self.rows.iter().position(|row| &row.key == key));
        let Some(index) = index else {
            self.prefetch.clear();
            return;
        };
        let current = self.rows[index].latest_id.clone();
        let next: Vec<String> = self
            .rows
            .iter()
            .skip(index + 1)
            .take(PREFETCH_AHEAD)
            .map(|row| row.latest_id.clone())
            .collect();
        // The one just opened keeps its fetch: the reading pane waits for it.
        self.prefetch
            .retain(|id, _| *id == current || next.contains(id));
        let Some(store) = self.store.clone() else {
            return;
        };
        for id in next {
            if self.bodies.contains_key(&id)
                || self.loading_bodies.contains(&id)
                || self.prefetch.contains_key(&id)
            {
                continue;
            }
            let (store, api, fetch_id) = (store.clone(), self.api.clone(), id.clone());
            let work = async move {
                let body = match (store.body(&fetch_id)?, api) {
                    (Some(body), _) => body,
                    (None, Some(api)) => {
                        let body = mail::MailApi::body(&*api, &fetch_id).await?;
                        store.set_body(&fetch_id, &body, Utc::now())?;
                        body
                    }
                    (None, None) => return Ok(None),
                };
                mail::Result::Ok(Some(body::prepare(&body)))
            };
            let (fetching, abort): (Task<Option<_>>, _) = if self.api.is_some() {
                let (receiver, abort) = app_base::runtime::spawn_abortable(work);
                (
                    cx.background_spawn(async move { receiver.await.ok() }),
                    Some(abort),
                )
            } else {
                (cx.background_spawn(async move { Some(work.await) }), None)
            };
            let task = cx.spawn({
                let id = id.clone();
                async move |this, cx| {
                    let fetched = fetching.await;
                    this.update(cx, |this, cx| {
                        if this.prefetch.remove(&id).is_none() {
                            return;
                        }
                        let waiting = this.thread.iter().any(|message| message.id == id);
                        match fetched {
                            Some(Ok(Some(prepared))) => {
                                this.cache_body(id.clone(), prepared);
                                if waiting {
                                    this.load_files(&id, cx);
                                    cx.notify();
                                }
                            }
                            // Nothing ahead to show; the reading pane asks again if it needs it.
                            _ if waiting => this.load_body(id, cx),
                            _ => {}
                        }
                    })
                    .ok();
                }
            });
            self.prefetch.insert(
                id,
                Prefetch {
                    _abort: abort.map(AbortOnDrop),
                    _task: task,
                },
            );
        }
    }

    /// Closes the reading pane, for Back in a narrow window.
    pub fn clear_selection(&mut self, cx: &mut Context<Self>) {
        self.selected = None;
        self.prefetch.clear();
        self.thread.clear();
        self.expanded.clear();
        cx.notify();
    }

    /// The next or previous conversation of the list, for the arrow keys.
    pub fn select_adjacent(&mut self, forward: bool, cx: &mut Context<Self>) -> Option<usize> {
        let index = self
            .selected
            .as_ref()
            .and_then(|key| self.rows.iter().position(|row| &row.key == key));
        let next = match (index, forward) {
            (None, _) => 0,
            (Some(index), true) => (index + 1).min(self.rows.len().saturating_sub(1)),
            (Some(index), false) => index.saturating_sub(1),
        };
        let key = self.rows.get(next)?.key.clone();
        self.select(key, cx);
        if next + LIST_PREFETCH >= self.rows.len() {
            self.load_more(cx);
        }
        Some(next)
    }

    pub(crate) fn refresh_thread(&mut self, cx: &mut Context<Self>) {
        let (Some(store), Some(key)) = (self.store.clone(), self.selected.clone()) else {
            return;
        };
        let hidden: Vec<String> = [WellKnownFolder::Deleted, WellKnownFolder::Junk]
            .into_iter()
            .filter_map(|folder| self.well_known_id(folder))
            .filter(|id| self.folder.as_ref() != Some(id))
            // A search hit in Deleted Items or Junk opens like any other.
            .filter(|_| !self.search_active())
            .collect();
        let grouped = self.grouped;
        let reading = cx.background_spawn({
            let key = key.clone();
            async move {
                // One message per row: the row's message, else (from Ctrl+K or a
                // notification) its conversation.
                match store.message(&key) {
                    Ok(Some(message)) if !grouped => Ok(vec![message]),
                    _ => store.conversation(&key),
                }
            }
        });
        cx.spawn(async move |this, cx| {
            let thread = reading.await;
            this.update(cx, |this, cx| {
                // Another conversation opened meanwhile, or the read failed.
                let (true, Ok(mut thread)) = (this.selected.as_ref() == Some(&key), thread) else {
                    return;
                };
                thread.retain(|message| !hidden.contains(&message.folder_id));
                if thread.is_empty() {
                    // Gone from the cache (moved or deleted elsewhere): keep what shows.
                    return;
                }
                if this.expanded.is_empty() && this.can_triage() {
                    // Like Outlook, opening a conversation reads it.
                    let unread: Vec<String> = thread
                        .iter()
                        .filter(|message| !message.is_read)
                        .map(|message| message.id.clone())
                        .collect();
                    if !unread.is_empty() {
                        this.triage_ids(unread, Triage::Read(true), None, cx);
                    }
                }
                if this.expanded.is_empty() {
                    // Like Outlook: the newest message and every unread one open.
                    let mut open: Vec<String> = thread
                        .iter()
                        .filter(|message| !message.is_read)
                        .map(|message| message.id.clone())
                        .collect();
                    if let Some(newest) = thread.first() {
                        open.push(newest.id.clone());
                    }
                    // Like Outlook, the message a search hit found opens too.
                    if let Some(hit) = this.hit_message.take()
                        && thread.iter().any(|message| message.id == hit)
                    {
                        open.push(hit);
                    }
                    this.expanded.extend(open);
                }
                this.thread = thread;
                let wanted: Vec<String> = this
                    .thread
                    .iter()
                    .filter(|message| this.expanded.contains(&message.id))
                    .map(|message| message.id.clone())
                    .collect();
                for id in wanted {
                    this.load_body(id, cx);
                }
                cx.notify();
            })
            .ok();
        })
        .detach();
    }

    /// Opens or closes a message of the conversation.
    pub fn toggle_expanded(&mut self, message_id: &str, cx: &mut Context<Self>) {
        if !self.expanded.remove(message_id) {
            self.expanded.insert(message_id.to_owned());
            self.load_body(message_id.to_owned(), cx);
        }
        cx.notify();
    }

    pub fn show_pictures(&mut self, message_id: &str, cx: &mut Context<Self>) {
        self.pictures_shown.insert(message_id.to_owned());
        cx.notify();
    }

    fn load_body(&mut self, message_id: String, cx: &mut Context<Self>) {
        self.load_files(&message_id, cx);
        if self.bodies.contains_key(&message_id) {
            self.touch_body(&message_id);
            return;
        }
        if self.prefetch.contains_key(&message_id) {
            // On its way already.
            return;
        }
        let Some(store) = self.store.clone() else {
            return;
        };
        if !self.loading_bodies.insert(message_id.clone()) {
            return;
        }
        self.failed_bodies.remove(&message_id);
        let api = self.api.clone();
        let id = message_id.clone();
        let loading = self.run(
            async move {
                let stored = store.body(&id)?;
                let body = match (stored, api) {
                    (Some(body), _) => body,
                    (None, Some(api)) => {
                        let body = mail::MailApi::body(&*api, &id).await?;
                        store.set_body(&id, &body, Utc::now())?;
                        body
                    }
                    (None, None) => graph::MailBody {
                        html: false,
                        content: String::new(),
                    },
                };
                mail::Result::Ok(body::prepare(&body))
            },
            cx,
        );
        cx.spawn(async move |this, cx| {
            let prepared = loading.await;
            this.update(cx, |this, cx| {
                this.loading_bodies.remove(&message_id);
                match prepared {
                    Some(Ok(prepared)) => {
                        this.cache_body(message_id.clone(), prepared);
                        // The list may be waiting for the body to know its pictures.
                        this.load_files(&message_id, cx);
                    }
                    Some(Err(error)) => {
                        this.sync_failed(&error);
                        this.failed_bodies.insert(message_id);
                    }
                    None => {
                        this.failed_bodies.insert(message_id);
                    }
                }
                cx.notify();
            })
            .ok();
        })
        .detach();
    }

    /// Retries a body that did not load.
    pub fn retry_body(&mut self, message_id: &str, cx: &mut Context<Self>) {
        self.load_body(message_id.to_owned(), cx);
        cx.notify();
    }

    fn cache_body(&mut self, message_id: String, prepared: PreparedBody) {
        self.bodies.insert(message_id.clone(), Arc::new(prepared));
        self.touch_body(&message_id);
        while self.body_order.len() > BODY_CACHE {
            if let Some(old) = self.body_order.pop_back() {
                // A body of the open conversation stays.
                if self.thread.iter().any(|message| message.id == old) {
                    self.body_order.push_front(old);
                    break;
                }
                self.bodies.remove(&old);
            }
        }
    }

    fn touch_body(&mut self, message_id: &str) {
        self.body_order.retain(|id| id != message_id);
        self.body_order.push_front(message_id.to_owned());
    }

    /// Runs `work` on the network runtime when it may call Outlook, else on the background
    /// executor (the demo and tests, where no tokio runtime is needed).
    fn run<T: Send + 'static>(
        &self,
        work: impl std::future::Future<Output = T> + Send + 'static,
        cx: &mut Context<Self>,
    ) -> Task<Option<T>> {
        if self.api.is_some() {
            let receiver = app_base::runtime::spawn(work);
            cx.background_spawn(async move { receiver.await.ok() })
        } else {
            cx.background_spawn(async move { Some(work.await) })
        }
    }

    pub fn is_loading_body(&self, message_id: &str) -> bool {
        self.loading_bodies.contains(message_id) || self.prefetch.contains_key(message_id)
    }

    /// The `AppState` this mail belongs to.
    pub fn app(&self) -> Option<Entity<AppState>> {
        self.app.upgrade()
    }
}

/// A body fetch ahead of the reader. Dropping it cancels the fetch, request included.
struct Prefetch {
    _abort: Option<AbortOnDrop>,
    _task: Task<()>,
}

struct AbortOnDrop(tokio::task::AbortHandle);

impl Drop for AbortOnDrop {
    fn drop(&mut self) {
        self.0.abort();
    }
}

/// An action on a row of the list or the open conversation.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum RowAction {
    Read(bool),
    Flag(bool),
    Archive,
    /// To Deleted Items.
    Delete,
    MoveTo(String),
}

enum Signal {
    Folders,
    Page,
}

/// The kind of an error, for logs: never its text, which may quote a mail address.
pub(crate) fn error_kind(error: &mail::Error) -> &'static str {
    match error {
        mail::Error::Database(_) => "database",
        mail::Error::TooNew { .. } => "database too new",
        mail::Error::Folder(_) => "folder",
        mail::Error::Api(ApiError::Gone) => "delta expired",
        mail::Error::Api(ApiError::Throttled { .. }) => "throttled",
        mail::Error::Api(ApiError::Offline { .. }) => "offline",
        mail::Error::Api(ApiError::SignIn) => "sign-in",
        mail::Error::Api(ApiError::Refused { .. }) => "refused",
        mail::Error::Api(ApiError::Unexpected) => "unexpected answer",
    }
}

#[cfg(test)]
mod bench_tests;
#[cfg(test)]
mod compose_tests;
#[cfg(test)]
mod files_tests;
#[cfg(test)]
mod search_tests;
#[cfg(test)]
mod settings_tests;
#[cfg(test)]
mod tests;

impl Drop for MailState {
    /// Agents and the MCP tools stop reading this mailbox with it.
    fn drop(&mut self) {
        if let Some(store) = &self.store {
            state::mail_share::stop_sharing(store);
        }
    }
}
