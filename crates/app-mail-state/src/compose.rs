//! Writing mail: one draft open at a time, inline under the conversation or filling the reading
//! pane. The editor never waits for the network: a draft is saved on this device after each
//! pause and to Outlook every few seconds, where it shows in Drafts. Sending waits out undo
//! send first, and a send whose outcome is unknown is never repeated on its own.

use std::collections::{HashMap, HashSet};
use std::sync::Arc;
use std::time::{Duration, Instant};

use app_base::ui_locale::tr;
use chrono::Utc;
use gpui_kit::*;
use graph::MailAddress;
use mail::compose::{ComposeKind, SendWarning, reply_recipients, reply_subject, send_warnings};
use mail::{ApiError, DraftFile, DraftState, LocalDraft, MailStore, SendOutcome};

use crate::{Api, MailState, error_kind};

/// A local save waits for a pause in typing this long.
const LOCAL_SAVE_DELAY: Duration = Duration::from_millis(400);
/// Outlook gets the draft at most this often while it changes.
const SERVER_SAVE_DELAY: Duration = Duration::from_secs(5);
/// Undo send, unless the setting says otherwise.
pub const DEFAULT_UNDO_SEND: u32 = 10;
/// Choices of the undo send setting, in seconds; 0 turns it off.
/// How often a send waiting for an Outlook save looks again.
const SEND_RECHECK: Duration = Duration::from_millis(250);
pub const UNDO_SEND_CHOICES: [u32; 5] = [0, 5, 10, 20, 30];
/// Outlook's usual size limit of a message, for one file.
pub const MAX_FILE_BYTES: usize = 35 * 1024 * 1024;

const SIGNATURE_KEY: &str = "signature";
const UNDO_SEND_KEY: &str = "undo_send_seconds";
const ME_KEY: &str = "my_addresses";
const DEMO_ME: (&str, &str) = ("Dana Demo", "dana@example.com");

/// Where Outlook's copy of the open draft stands.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum OutlookCopy {
    /// No Outlook here (demo, read-only, or not reached yet).
    None,
    Saving,
    Saved,
    /// The last save did not reach Outlook; the next change or poll tries again.
    Behind,
}

/// The draft being written.
pub struct ComposeSession {
    pub draft: LocalDraft,
    /// Fills the reading pane instead of sitting under the conversation.
    pub popped: bool,
    /// What the user is asked before sending: `NoRecipient` stops it.
    pub warnings: Vec<SendWarning>,
    pub outlook: OutlookCopy,
    /// Bumped when the recipients or subject change from outside the editor (Outlook's reply
    /// draft arrived), so the editor fields read them again.
    pub generation: u64,
    /// A file was refused: too large.
    pub refused_file: Option<String>,
    /// Started here and not changed yet: closing throws it away, as Outlook does with a
    /// reply nobody wrote in. A draft opened again from the drafts is never untouched.
    pub untouched: bool,
}

struct Sending {
    local_id: String,
    until: Instant,
    /// The request has left: Undo can no longer take it back.
    in_flight: bool,
    _timer: Task<()>,
}

struct FileWork {
    left: usize,
    task: Task<()>,
}

#[derive(Default)]
pub(crate) struct ComposeSlot {
    open: Option<ComposeSession>,
    generation: u64,
    local_save: Option<Task<()>>,
    server_save: Option<Task<()>>,
    server_saving: bool,
    /// The signature and the drafts left from before are read: until then closed drafts wait,
    /// or they would reach Outlook without the signature.
    loaded: bool,
    server_again: bool,
    /// A draft closed while a save ran: Outlook gets it when that save ends.
    waiting_drafts: bool,
    /// Drafts Outlook refused, by version: tried again only once they change.
    refused_drafts: HashSet<(String, i64)>,
    /// Files being added to or taken off a draft, in the order the user did it. A send waits
    /// for them.
    file_work: HashMap<String, FileWork>,
    /// Drafts whose files on this device are not what the editor showed: not sent as they are.
    file_failed: HashSet<String>,
    /// Drafts sent, handed to Outlook or discarded: a save that ends late does not bring one
    /// back.
    gone: HashSet<String>,
    /// Mail waiting out undo send or being sent, oldest first. Each goes on its own.
    sending: Vec<Sending>,
    /// Drafts kept on this device, by their conversation and by Outlook's id of the draft
    /// (the list's key when it is not grouped).
    drafts_by_conv: HashMap<String, String>,
    me: Vec<String>,
    can_send: bool,
    /// Outlook answered what this account may do; until then each poll asks again.
    rights_known: bool,
    asking_rights: bool,
    signature: String,
    undo_send: Option<u32>,
    counter: u64,
}

impl MailState {
    // ---- reading ----

    pub fn compose(&self) -> Option<&ComposeSession> {
        self.compose.open.as_ref()
    }

    /// Writing is allowed: not read-only, and the cache is open.
    pub fn can_compose(&self) -> bool {
        !self.mode.read_only && self.store.is_some()
    }

    /// Sending is offered: the session holds `Mail.Send`, Outlook's page can send for it, or
    /// this is the demo.
    pub fn can_send(&self) -> bool {
        self.can_compose() && self.compose.can_send
    }

    pub fn signature(&self) -> &str {
        &self.compose.signature
    }

    pub fn undo_send_seconds(&self) -> u32 {
        self.compose.undo_send.unwrap_or(DEFAULT_UNDO_SEND)
    }

    /// Seconds left before the mail waiting out undo send goes.
    pub fn sending_in(&self) -> Option<u64> {
        let sending = self.undoable()?;
        Some(
            sending
                .until
                .saturating_duration_since(Instant::now())
                .as_secs()
                + 1,
        )
    }

    /// The newest mail Undo can still take back.
    fn undoable(&self) -> Option<&Sending> {
        self.compose
            .sending
            .iter()
            .rev()
            .find(|sending| !sending.in_flight)
    }

    /// The draft kept for conversation `conv_key`, if any.
    pub fn draft_for(&self, conv_key: &str) -> Option<&str> {
        self.compose
            .drafts_by_conv
            .get(conv_key)
            .map(String::as_str)
    }

    fn me_address(&self) -> MailAddress {
        if self.mode.demo {
            return MailAddress {
                name: DEMO_ME.0.into(),
                address: DEMO_ME.1.into(),
            };
        }
        MailAddress {
            name: String::new(),
            address: self.compose.me.first().cloned().unwrap_or_default(),
        }
    }

    // ---- opening ----

    /// After the database opened: drafts left from before, settings, and what Outlook allows.
    pub(crate) fn open_compose(&mut self, cx: &mut Context<Self>) {
        let Some(store) = self.store.clone() else {
            return;
        };
        let demo = self.mode.demo;
        let reading = cx.background_spawn(async move {
            // Mail closed inside undo send: those drafts were not sent.
            let held = store.hold_interrupted_sends()?;
            let drafts = store.local_drafts()?;
            let signature = store.setting(SIGNATURE_KEY)?.unwrap_or_default();
            let undo = store
                .setting(UNDO_SEND_KEY)?
                .and_then(|value| value.parse().ok());
            let me = store.setting(ME_KEY)?.unwrap_or_default();
            mail::Result::Ok((held, drafts, signature, undo, me))
        });
        cx.spawn(async move |this, cx| {
            let Ok((held, drafts, signature, undo, me)) = reading.await else {
                return;
            };
            this.update(cx, |this, cx| {
                if held > 0 {
                    log::info!("mail: {held} drafts were waiting to send at exit and were kept");
                }
                // Oldest first, so the newest draft of a conversation wins.
                this.compose.drafts_by_conv = drafts
                    .iter()
                    .rev()
                    .flat_map(|draft| {
                        draft_keys(draft).map(|key| (key.to_owned(), draft.local_id.clone()))
                    })
                    .collect();
                this.compose.signature = signature;
                this.compose.undo_send = undo;
                this.compose.me = me.lines().map(str::to_owned).collect();
                if demo {
                    this.compose.can_send = !mail::demo::sending_off();
                    this.compose.me = vec![DEMO_ME.1.into()];
                }
                this.compose.loaded = true;
                cx.notify();
                this.check_outlook_rights(cx);
                this.save_waiting(cx);
            })
            .ok();
        })
        .detach();
    }

    pub(crate) fn check_outlook_rights(&mut self, cx: &mut Context<Self>) {
        let (Some(api), Some(store)) = (self.api.clone(), self.store.clone()) else {
            return;
        };
        if self.mode.read_only || self.compose.rights_known || self.compose.asking_rights {
            return;
        }
        self.compose.asking_rights = true;
        let asking = app_base::runtime::spawn(async move {
            let can_send = mail::MailApi::can_send(&*api).await;
            let me = mail::MailApi::my_addresses(&*api).await.ok();
            if let Some(me) = &me {
                store.set_setting(ME_KEY, &me.join("\n")).ok();
            }
            (can_send, me)
        });
        cx.spawn(async move |this, cx| {
            let answer = asking.await;
            this.update(cx, |this, cx| {
                this.compose.asking_rights = false;
                let Ok((can_send, me)) = answer else {
                    return;
                };
                this.compose.rights_known = can_send.is_ok() && me.is_some();
                match can_send {
                    Ok(granted) => {
                        let page = this.outlook_page(cx);
                        this.set_sending(granted, page);
                    }
                    Err(error) => log::info!("mail: sending not known yet: {error}"),
                }
                if let Some(me) = me.filter(|me| !me.is_empty()) {
                    this.compose.me = me;
                }
                cx.notify();
            })
            .ok();
        })
        .detach();
    }

    fn outlook_page(&self, cx: &App) -> Option<Arc<dyn mail::WebSender>> {
        let app = self.app.upgrade()?;
        app.read(cx).browser.as_ref()?.outlook_sender()
    }

    /// Graph sends where Microsoft grants it; Outlook's own page is for the others.
    pub(crate) fn set_sending(&mut self, granted: bool, page: Option<Arc<dyn mail::WebSender>>) {
        self.web_sender = page.filter(|_| !granted);
        self.compose.can_send = granted || self.web_sender.is_some();
        log::info!(
            "mail: sending {}",
            match (granted, &self.web_sender) {
                (true, _) => "granted",
                (false, Some(_)) => "not granted, Outlook's page sends",
                (false, None) => "not granted",
            }
        );
    }

    // ---- starting and editing ----

    fn next_local_id(&mut self) -> String {
        self.compose.counter += 1;
        format!(
            "local-{:x}-{}",
            Utc::now().timestamp_nanos_opt().unwrap_or_default(),
            self.compose.counter
        )
    }

    /// Opens a new mail, or an answer to `source_id`, at once; Outlook's draft is made in the
    /// background.
    pub fn start_compose(
        &mut self,
        kind: ComposeKind,
        source_id: Option<String>,
        cx: &mut Context<Self>,
    ) {
        if !self.can_compose() {
            return;
        }
        // A new mail answers nothing, whatever is open.
        let source = source_id
            .filter(|_| kind != ComposeKind::New)
            .and_then(|id| self.thread.iter().find(|message| message.id == id))
            .cloned();
        if kind != ComposeKind::New && source.is_none() {
            return;
        }
        // An answer already being written in this conversation opens again.
        if let Some(conv_key) = source.as_ref().map(|source| source.conv_key.clone())
            && let Some(local_id) = self.compose.drafts_by_conv.get(&conv_key).cloned()
        {
            self.open_draft_or(local_id, source.map(|source| (kind, source.id)), cx);
            return;
        }
        self.close_compose(cx);
        let mut draft = LocalDraft::new(self.next_local_id(), kind, Utc::now());
        if let Some(source) = &source {
            let recipients = reply_recipients(kind, source, &self.compose.me);
            draft.to = recipients.to;
            draft.cc = recipients.cc;
            draft.subject = reply_subject(kind, &source.subject);
            draft.source_id = Some(source.id.clone());
            draft.conv_key = Some(source.conv_key.clone());
            self.compose
                .drafts_by_conv
                .insert(source.conv_key.clone(), draft.local_id.clone());
        }
        self.compose.generation += 1;
        self.compose.open = Some(ComposeSession {
            draft,
            popped: kind == ComposeKind::New,
            warnings: Vec::new(),
            outlook: OutlookCopy::None,
            generation: self.compose.generation,
            refused_file: None,
            untouched: true,
        });
        self.save_locally(Duration::ZERO, cx);
        // Outlook makes its reply draft now, so its quote is ready when the user stops typing.
        self.save_to_outlook(Duration::ZERO, cx);
        cx.notify();
    }

    /// Opens a draft kept on this device.
    pub fn open_draft(&mut self, local_id: String, cx: &mut Context<Self>) {
        self.open_draft_or(local_id, None, cx);
    }

    /// Opens a draft; when it is gone, starts `answer` (its kind and message) afresh.
    fn open_draft_or(
        &mut self,
        local_id: String,
        answer: Option<(ComposeKind, String)>,
        cx: &mut Context<Self>,
    ) {
        if self
            .compose
            .open
            .as_ref()
            .is_some_and(|open| open.draft.local_id == local_id)
        {
            return;
        }
        let Some(store) = self.store.clone() else {
            return;
        };
        self.close_compose(cx);
        let reading = cx.background_spawn({
            let local_id = local_id.clone();
            async move { store.local_draft(&local_id) }
        });
        cx.spawn(async move |this, cx| {
            let mut draft = match reading.await {
                Ok(Some(draft)) => draft,
                Ok(None) => {
                    this.update(cx, |this, cx| {
                        this.forget_draft(&local_id);
                        if let Some((kind, source)) = answer
                            && this.compose.open.is_none()
                        {
                            this.start_compose(kind, Some(source), cx);
                        }
                    })
                    .ok();
                    return;
                }
                Err(_) => return,
            };
            this.update(cx, |this, cx| {
                if this.compose.open.is_some() {
                    return;
                }
                // Taken back from undo send, it is this conversation's draft again.
                for key in draft_keys(&draft) {
                    this.compose
                        .drafts_by_conv
                        .insert(key.to_owned(), draft.local_id.clone());
                }
                this.compose.file_failed.remove(&draft.local_id);
                // A draft that did not go out is written again.
                if matches!(draft.state, DraftState::Held | DraftState::Failed) {
                    draft.state = DraftState::Editing;
                }
                this.compose.generation += 1;
                let outlook = if draft.is_saved() {
                    OutlookCopy::Saved
                } else {
                    OutlookCopy::None
                };
                this.compose.open = Some(ComposeSession {
                    popped: draft.kind == ComposeKind::New,
                    draft,
                    warnings: Vec::new(),
                    outlook,
                    generation: this.compose.generation,
                    refused_file: None,
                    untouched: false,
                });
                this.save_to_outlook(Duration::ZERO, cx);
                cx.notify();
            })
            .ok();
        })
        .detach();
    }

    /// The editor changed the draft. `recipients` when To, Cc or Bcc changed by hand: Outlook's
    /// reply recipients then no longer replace them.
    pub fn edit_compose(
        &mut self,
        recipients: bool,
        edit: impl FnOnce(&mut LocalDraft),
        cx: &mut Context<Self>,
    ) {
        let Some(open) = self.compose.open.as_mut() else {
            return;
        };
        edit(&mut open.draft);
        open.untouched = false;
        if recipients {
            open.draft.recipients_edited = true;
        }
        // Versions only grow, even within one millisecond.
        open.draft.updated_at = Utc::now().timestamp_millis().max(open.draft.updated_at + 1);
        open.warnings.clear();
        if open.draft.state == DraftState::Unknown {
            // Changed after an unknown send: the user decided.
            open.draft.state = DraftState::Editing;
        }
        self.save_locally(LOCAL_SAVE_DELAY, cx);
        self.save_to_outlook(SERVER_SAVE_DELAY, cx);
        cx.notify();
    }

    pub fn set_compose_popped(&mut self, popped: bool, cx: &mut Context<Self>) {
        if let Some(open) = self.compose.open.as_mut() {
            open.popped = popped;
            cx.notify();
        }
    }

    /// Adds files to the draft. Too large a file is refused and named.
    pub fn attach_files(&mut self, files: Vec<(String, String, Vec<u8>)>, cx: &mut Context<Self>) {
        let Some(store) = self.store.clone() else {
            return;
        };
        let mut added = Vec::new();
        for (name, content_type, bytes) in files {
            if bytes.len() > MAX_FILE_BYTES {
                if let Some(open) = self.compose.open.as_mut() {
                    open.refused_file = Some(name);
                }
                continue;
            }
            let file = DraftFile {
                local_id: self.next_local_id(),
                name,
                content_type,
                size: bytes.len() as u64,
                content_id: None,
                server_id: None,
            };
            added.push((file, bytes));
        }
        let Some(open) = self.compose.open.as_mut() else {
            return;
        };
        if added.is_empty() {
            cx.notify();
            return;
        }
        open.untouched = false;
        let draft_id = open.draft.local_id.clone();
        open.draft
            .files
            .extend(added.iter().map(|(file, _)| file.clone()));
        open.refused_file = None;
        open.warnings.clear();
        // The draft row must exist before its files. Newer text in it stays.
        let draft = open.draft.clone();
        self.change_files(
            draft_id.clone(),
            move || {
                store.keep_local_draft(&draft)?;
                for (file, bytes) in &added {
                    store.add_draft_file(&draft_id, file, bytes)?;
                }
                Ok(())
            },
            cx,
        );
        cx.notify();
    }

    pub fn remove_file(&mut self, file_id: &str, cx: &mut Context<Self>) {
        let (Some(store), Some(open)) = (self.store.clone(), self.compose.open.as_mut()) else {
            return;
        };
        open.draft.files.retain(|file| file.local_id != file_id);
        let file_id = file_id.to_owned();
        let draft_id = open.draft.local_id.clone();
        self.change_files(draft_id, move || store.remove_draft_file(&file_id), cx);
        cx.notify();
    }

    /// Changes the files of a draft on this device, after the changes before it, then brings
    /// Outlook's copy in step.
    fn change_files(
        &mut self,
        draft_id: String,
        change: impl FnOnce() -> mail::Result<()> + Send + 'static,
        cx: &mut Context<Self>,
    ) {
        let (left, before) = match self.compose.file_work.remove(&draft_id) {
            Some(work) => (work.left, Some(work.task)),
            None => (0, None),
        };
        let task = cx.spawn({
            let draft_id = draft_id.clone();
            async move |this, cx| {
                if let Some(before) = before {
                    before.await;
                }
                let changed = cx.background_spawn(async move { change() }).await;
                this.update(cx, |this, cx| this.files_changed(&draft_id, changed, cx))
                    .ok();
            }
        });
        self.compose.file_work.insert(
            draft_id,
            FileWork {
                left: left + 1,
                task,
            },
        );
    }

    fn files_changed(&mut self, draft_id: &str, changed: mail::Result<()>, cx: &mut Context<Self>) {
        if let Err(error) = changed {
            log::warn!(
                "mail: a draft's files were not kept: {}",
                error_kind(&error)
            );
            self.compose.file_failed.insert(draft_id.to_owned());
        }
        if let Some(work) = self.compose.file_work.get_mut(draft_id) {
            work.left -= 1;
            if work.left == 0
                && let Some(work) = self.compose.file_work.remove(draft_id)
            {
                // This runs inside that task: let it end on its own.
                work.task.detach();
            }
        }
        // Other files may be accepted where the last ones were refused.
        self.compose.refused_drafts.retain(|(id, _)| id != draft_id);
        if self.is_open(draft_id) {
            self.save_to_outlook(Duration::ZERO, cx);
        } else {
            self.save_waiting(cx);
        }
    }

    fn is_open(&self, local_id: &str) -> bool {
        self.compose
            .open
            .as_ref()
            .is_some_and(|open| open.draft.local_id == local_id)
    }

    // ---- saving ----

    fn save_locally(&mut self, delay: Duration, cx: &mut Context<Self>) {
        let (Some(store), Some(open)) = (self.store.clone(), self.compose.open.as_ref()) else {
            return;
        };
        let local_id = open.draft.local_id.clone();
        self.compose.local_save = Some(cx.spawn(async move |this, cx| {
            if !delay.is_zero() {
                cx.background_executor().timer(delay).await;
            }
            let Ok(Some(draft)) = this.update(cx, |this, _| {
                this.compose
                    .open
                    .as_ref()
                    .filter(|open| open.draft.local_id == local_id)
                    .map(|open| open.draft.clone())
            }) else {
                return;
            };
            write_draft(store, draft, cx).await;
        }));
    }

    /// Writes the open draft now, as when it closes, then brings Outlook up to date.
    fn flush_local(&mut self, cx: &mut Context<Self>) {
        self.compose.local_save = None;
        let (Some(store), Some(open)) = (self.store.clone(), self.compose.open.as_ref()) else {
            return;
        };
        let draft = open.draft.clone();
        cx.spawn(async move |this, cx| {
            write_draft(store, draft, cx).await;
            this.update(cx, |this, cx| this.save_waiting(cx)).ok();
        })
        .detach();
    }

    /// Saves to Outlook the closed drafts it is behind on, and the open one after a failed
    /// save. Runs after a draft closes and on each poll.
    pub(crate) fn save_waiting(&mut self, cx: &mut Context<Self>) {
        let (Some(api), Some(store)) = (self.api.clone(), self.store.clone()) else {
            return;
        };
        if self.mode.read_only || !self.compose.loaded {
            return;
        }
        if self.compose.server_saving {
            self.compose.waiting_drafts = true;
            return;
        }
        let open = self.compose.open.as_ref();
        if let Some(open) = open.filter(|open| {
            open.outlook == OutlookCopy::Behind
                && !self
                    .compose
                    .refused_drafts
                    .contains(&(open.draft.local_id.clone(), open.draft.updated_at))
        }) {
            // The closed ones go on the next poll: asking again right after a failure would
            // never end.
            let local_id = open.draft.local_id.clone();
            self.save_to_outlook_now(local_id, cx);
            return;
        }
        let open = open.map(|open| open.draft.local_id.clone());
        let sending: HashSet<String> = self
            .compose
            .sending
            .iter()
            .map(|sending| sending.local_id.clone())
            .collect();
        let refused = self.compose.refused_drafts.clone();
        self.compose.server_saving = true;
        let signature = Some(self.compose.signature.clone()).filter(|text| !text.is_empty());
        let saving = app_base::runtime::spawn(async move {
            let busy = |id: &str| open.as_deref() == Some(id) || sending.contains(id);
            let sent = store.drop_sent_drafts(busy)?;
            let tried =
                mail::save_waiting_drafts(&*api, &store, signature.as_deref(), |id, version| {
                    busy(id) || refused.contains(&(id.to_owned(), version))
                })
                .await?;
            mail::Result::Ok((sent, tried))
        });
        cx.spawn(async move |this, cx| {
            let tried = saving.await;
            this.update(cx, |this, cx| {
                match tried {
                    Ok(Ok((sent, tried))) => {
                        for local_id in sent {
                            this.forget_draft(&local_id);
                        }
                        for draft in tried {
                            this.took_waiting(draft, cx);
                        }
                    }
                    Ok(Err(error)) => {
                        log::warn!("mail: drafts were not read: {}", error_kind(&error));
                    }
                    Err(_) => {}
                }
                this.outlook_save_ended(cx);
            })
            .ok();
        })
        .detach();
    }

    fn took_waiting(&mut self, tried: mail::WaitingDraft, cx: &mut Context<Self>) {
        match tried.saved {
            Ok(Some(saved)) => {
                let sending = self
                    .compose
                    .sending
                    .iter()
                    .any(|sending| sending.local_id == saved.local_id);
                if !sending {
                    self.remember_draft(&saved);
                }
                self.took_outlook_copy(saved, cx);
            }
            Ok(None) => {}
            Err(error) => self.outlook_save_failed(tried.local_id, tried.version, &error, cx),
        }
    }

    fn outlook_save_failed(
        &mut self,
        local_id: String,
        version: i64,
        error: &mail::Error,
        cx: &mut Context<Self>,
    ) {
        log::info!("mail: a draft did not reach Outlook: {}", error_kind(error));
        if let Some(open) = self
            .compose
            .open
            .as_mut()
            .filter(|open| open.draft.local_id == local_id)
        {
            open.outlook = OutlookCopy::Behind;
        }
        // Anything else (no network, a server error) is tried again on the next poll.
        if matches!(
            error,
            mail::Error::Api(ApiError::Refused { status: 400..=499 } | ApiError::Unexpected)
        ) {
            self.compose.refused_drafts.insert((local_id, version));
        }
        cx.notify();
    }

    /// An Outlook save ended: what waited for it goes now.
    fn outlook_save_ended(&mut self, cx: &mut Context<Self>) {
        self.compose.server_saving = false;
        if std::mem::take(&mut self.compose.server_again) {
            self.save_to_outlook(SERVER_SAVE_DELAY, cx);
        }
        if std::mem::take(&mut self.compose.waiting_drafts) {
            self.save_waiting(cx);
        }
    }

    /// The conversation of `draft` opens it again.
    fn remember_draft(&mut self, draft: &LocalDraft) {
        if self.compose.gone.contains(&draft.local_id) {
            return;
        }
        for key in draft_keys(draft) {
            self.compose
                .drafts_by_conv
                .entry(key.to_owned())
                .or_insert_with(|| draft.local_id.clone());
        }
    }

    fn forget_draft(&mut self, local_id: &str) {
        self.compose.drafts_by_conv.retain(|_, id| id != local_id);
        self.compose.gone.insert(local_id.to_owned());
    }

    fn save_to_outlook(&mut self, delay: Duration, cx: &mut Context<Self>) {
        if self.api.is_none() || self.mode.read_only {
            return;
        }
        if self.compose.server_saving {
            self.compose.server_again = true;
            return;
        }
        // A save already planned keeps its earlier time.
        if self.compose.server_save.is_some() && !delay.is_zero() {
            return;
        }
        let Some(local_id) = self
            .compose
            .open
            .as_ref()
            .map(|open| open.draft.local_id.clone())
        else {
            return;
        };
        self.compose.server_save = Some(cx.spawn(async move |this, cx| {
            if !delay.is_zero() {
                cx.background_executor().timer(delay).await;
            }
            this.update(cx, |this, cx| this.save_to_outlook_now(local_id, cx))
                .ok();
        }));
    }

    fn save_to_outlook_now(&mut self, local_id: String, cx: &mut Context<Self>) {
        self.compose.server_save = None;
        if self.compose.server_saving {
            // Two saves at once would make the draft or its files twice.
            self.compose.server_again = true;
            return;
        }
        let (Some(api), Some(store)) = (self.api.clone(), self.store.clone()) else {
            return;
        };
        // What the editor holds goes to the database first: Outlook gets that.
        let pending = self
            .compose
            .open
            .as_ref()
            .filter(|open| open.draft.local_id == local_id)
            .map(|open| open.draft.clone());
        if let Some(open) = self.compose.open.as_mut().filter(|_| pending.is_some()) {
            open.outlook = OutlookCopy::Saving;
        }
        self.compose.server_saving = true;
        let signature = Some(self.compose.signature.clone()).filter(|text| !text.is_empty());
        let version = pending.as_ref().map_or(0, |draft| draft.updated_at);
        let saved_id = local_id.clone();
        let saving = app_base::runtime::spawn(async move {
            if let Some(draft) = &pending {
                store.save_local_draft(draft)?;
            }
            mail::save_to_outlook(&*api, &store, &local_id, signature.as_deref()).await
        });
        cx.spawn(async move |this, cx| {
            let saved = saving.await;
            this.update(cx, |this, cx| {
                match saved {
                    Ok(Ok(Some(saved))) => this.took_outlook_copy(saved, cx),
                    Ok(Ok(None)) | Err(_) => {}
                    Ok(Err(error)) => this.outlook_save_failed(saved_id, version, &error, cx),
                }
                this.outlook_save_ended(cx);
            })
            .ok();
        })
        .detach();
    }

    /// Outlook's copy arrived: its id, its quote, and for an answer its own recipients and
    /// subject unless the user changed them.
    fn took_outlook_copy(&mut self, saved: LocalDraft, cx: &mut Context<Self>) {
        let Some(open) = self
            .compose
            .open
            .as_mut()
            .filter(|open| open.draft.local_id == saved.local_id)
        else {
            return;
        };
        let draft = &mut open.draft;
        draft.server_id = saved.server_id.clone();
        // A new mail gets its conversation from Outlook: its row in Drafts opens it again.
        if draft.conv_key.is_none() {
            draft.conv_key = saved.conv_key.clone();
        }
        let opened = draft.clone();
        draft.quoted_html = saved.quoted_html.clone();
        if draft.updated_at == saved.updated_at {
            draft.saved_version = saved.saved_version;
        }
        for file in &mut draft.files {
            if let Some(uploaded) = saved
                .files
                .iter()
                .find(|done| done.local_id == file.local_id)
            {
                file.server_id = uploaded.server_id.clone();
            }
        }
        if !draft.recipients_edited
            && (draft.to != saved.to || draft.cc != saved.cc || draft.subject != saved.subject)
        {
            draft.to = saved.to;
            draft.cc = saved.cc;
            draft.subject = saved.subject;
            self.compose.generation += 1;
            open.generation = self.compose.generation;
        }
        open.outlook = if open.draft.is_saved() {
            OutlookCopy::Saved
        } else {
            OutlookCopy::Saving
        };
        if !open.draft.is_saved() {
            self.save_to_outlook(SERVER_SAVE_DELAY, cx);
        }
        self.remember_draft(&opened);
        cx.notify();
    }

    // ---- closing ----

    /// Closes the editor and keeps the draft, here and in Outlook's Drafts.
    pub fn close_compose(&mut self, cx: &mut Context<Self>) {
        let Some(open) = self.compose.open.as_ref() else {
            return;
        };
        if open.untouched {
            self.discard_compose(cx);
            return;
        }
        self.compose.server_save = None;
        self.flush_local(cx);
        self.compose.open = None;
        cx.notify();
    }

    /// Throws the open draft away, here and in Outlook (to Deleted Items).
    pub fn discard_compose(&mut self, cx: &mut Context<Self>) {
        let Some(open) = self.compose.open.take() else {
            return;
        };
        self.compose.local_save = None;
        self.compose.server_save = None;
        self.forget_draft(&open.draft.local_id);
        self.compose.file_work.remove(&open.draft.local_id);
        let Some(store) = self.store.clone() else {
            return;
        };
        let api = self.api.clone().filter(|_| !self.mode.read_only);
        let local_id = open.draft.local_id;
        let Some(api) = api else {
            // No Outlook (demo, read-only, before sign-in): only this device's copy goes.
            cx.background_spawn(async move {
                if let Err(error) = store.remove_local_draft(&local_id) {
                    log::warn!("mail: a draft was not discarded: {}", error_kind(&error));
                }
            })
            .detach();
            cx.notify();
            return;
        };
        let api = Some(api);
        let discarding = app_base::runtime::spawn(async move {
            mail::discard_draft(api.as_deref(), &store, &local_id).await
        });
        cx.background_spawn(async move {
            if let Ok(Err(error)) = discarding.await {
                log::warn!("mail: a draft was not discarded: {}", error_kind(&error));
            }
        })
        .detach();
        cx.notify();
    }

    // ---- ready, without sending ----

    /// Without the right to send: saves the open draft to Outlook with its files, gives it
    /// the [`mail::READY_CATEGORY`] category, and closes it. The user sends it from Outlook.
    /// No recipient stops it, as for a send.
    pub fn finish_draft(&mut self, cx: &mut Context<Self>) {
        if !self.can_compose() || self.can_send() {
            return;
        }
        let Some(open) = self.compose.open.as_mut() else {
            return;
        };
        if open.draft.recipient_count() == 0 {
            open.warnings = vec![SendWarning::NoRecipient];
            cx.notify();
            return;
        }
        let draft = open.draft.clone();
        self.compose.open = None;
        self.compose.local_save = None;
        self.compose.server_save = None;
        cx.notify();
        let Some(store) = self.store.clone() else {
            return;
        };
        // Written now, as a send does: quitting while Outlook saves keeps every edit.
        let local_id = draft.local_id.clone();
        let written = cx.background_spawn({
            let store = store.clone();
            async move { store.save_local_draft(&draft) }
        });
        let api = self.api.clone().filter(|_| !self.mode.read_only);
        cx.spawn(async move |this, cx| {
            if let Err(error) = written.await {
                log::warn!("mail: a draft was not kept: {}", error_kind(&error));
            }
            this.update(cx, |this, cx| match api {
                Some(api) => this.mark_ready_when_saved(api, store, local_id, cx),
                // The demo has no Outlook: the draft stays here.
                None => this.raise_notice(tr("mail.compose.ready_done"), None, cx),
            })
            .ok();
        })
        .detach();
    }

    fn mark_ready_when_saved(
        &mut self,
        api: Arc<Api>,
        store: Arc<MailStore>,
        local_id: String,
        cx: &mut Context<Self>,
    ) {
        if self.compose.server_saving || self.compose.file_work.contains_key(&local_id) {
            // An Outlook save is running: a second one now would upload its files twice.
            cx.spawn(async move |this, cx| {
                cx.background_executor().timer(SEND_RECHECK).await;
                this.update(cx, |this, cx| {
                    this.mark_ready_when_saved(api, store, local_id, cx)
                })
                .ok();
            })
            .detach();
            return;
        }
        if self.compose.file_failed.contains(&local_id) {
            self.raise_notice(tr("mail.compose.ready_failed"), None, cx);
            self.open_draft(local_id, cx);
            return;
        }
        self.compose.server_saving = true;
        let signature = Some(self.compose.signature.clone()).filter(|text| !text.is_empty());
        let marking = app_base::runtime::spawn({
            let local_id = local_id.clone();
            async move { mail::mark_ready(&*api, &store, &local_id, signature.as_deref()).await }
        });
        cx.spawn(async move |this, cx| {
            let marked = marking.await;
            this.update(cx, |this, cx| {
                match marked {
                    Ok(Ok(true)) => {
                        log::info!("mail: a draft is ready in Outlook");
                        // Outlook holds it now: Reply in this conversation starts afresh.
                        this.forget_draft(&local_id);
                        this.raise_notice(tr("mail.compose.ready_done"), None, cx);
                    }
                    Ok(Ok(false)) | Err(_) => {
                        this.raise_notice(tr("mail.compose.ready_failed"), None, cx);
                    }
                    Ok(Err(error)) => {
                        log::warn!("mail: a draft was not made ready: {}", error_kind(&error));
                        this.raise_notice(tr("mail.compose.ready_failed"), None, cx);
                    }
                }
                this.outlook_save_ended(cx);
                this.poll_now(cx);
            })
            .ok();
        })
        .detach();
    }

    // ---- sending ----

    /// Sends the open draft after undo send. Without `confirmed`, a missing subject or a
    /// mentioned but missing attachment asks first; no recipient always stops it.
    pub fn send_compose(&mut self, confirmed: bool, cx: &mut Context<Self>) {
        if !self.can_send() {
            return;
        }
        let Some(open) = self.compose.open.as_mut() else {
            return;
        };
        let warnings = send_warnings(
            open.draft.recipient_count(),
            &open.draft.subject,
            &open.draft.body_text,
            open.draft.files.len(),
        );
        let blocking = warnings.contains(&SendWarning::NoRecipient);
        if blocking || (!confirmed && !warnings.is_empty()) {
            open.warnings = warnings;
            cx.notify();
            return;
        }
        let seconds = self.undo_send_seconds();
        let mut open = self.compose.open.take().expect("checked above");
        let local_id = open.draft.local_id.clone();
        let until = Instant::now() + Duration::from_secs(u64::from(seconds));
        open.draft.state = DraftState::Sending {
            send_at: Utc::now().timestamp_millis() + i64::from(seconds) * 1000,
        };
        self.compose.drafts_by_conv.retain(|_, id| *id != local_id);
        self.compose.local_save = None;
        self.compose.server_save = None;
        // Written before the wait: closing Mail now keeps it as a draft, not sent.
        // The send reads the draft from the database: it waits for this save.
        let saved = self.store.clone().map(|store| {
            let draft = open.draft.clone();
            cx.background_spawn(async move { store.save_local_draft(&draft) })
        });
        let timer = cx.spawn({
            let local_id = local_id.clone();
            async move |this, cx| {
                if let Some(Err(error)) = match saved {
                    Some(saved) => Some(saved.await),
                    None => None,
                } {
                    log::warn!(
                        "mail: a draft was not saved before sending: {}",
                        error_kind(&error)
                    );
                    // The copy kept is an older one: nothing goes, and the editor comes back.
                    this.update(cx, |this, cx| this.reopen_unsaved(open, cx))
                        .ok();
                    return;
                }
                if seconds > 0 {
                    cx.background_executor()
                        .timer(Duration::from_secs(u64::from(seconds)))
                        .await;
                }
                this.update(cx, |this, cx| this.deliver(local_id, cx)).ok();
            }
        });
        self.compose.sending.push(Sending {
            local_id,
            until,
            in_flight: false,
            _timer: timer,
        });
        self.tick_sending(cx);
        cx.notify();
    }

    /// Gives a mail back to the editor as it was, when it could not be kept for the send.
    pub(crate) fn reopen_unsaved(&mut self, mut open: ComposeSession, cx: &mut Context<Self>) {
        self.compose
            .sending
            .retain(|sending| sending.local_id != open.draft.local_id);
        self.close_compose(cx);
        open.draft.state = DraftState::Failed;
        self.remember_draft(&open.draft);
        self.compose.open = Some(open);
        self.raise_notice(tr("mail.send_failed"), None, cx);
        cx.notify();
    }

    /// Redraws the countdown each second while a mail waits to send.
    fn tick_sending(&self, cx: &mut Context<Self>) {
        cx.spawn(async move |this, cx| {
            loop {
                cx.background_executor().timer(Duration::from_secs(1)).await;
                let waiting = this
                    .update(cx, |this, cx| {
                        cx.notify();
                        this.undoable().is_some()
                    })
                    .unwrap_or(false);
                if !waiting {
                    break;
                }
            }
        })
        .detach();
    }

    /// Takes the mail back while it waits to send, and opens it again.
    pub fn undo_send(&mut self, cx: &mut Context<Self>) {
        let Some(index) = self
            .compose
            .sending
            .iter()
            .rposition(|sending| !sending.in_flight)
        else {
            return;
        };
        let sending = self.compose.sending.remove(index);
        let Some(store) = self.store.clone() else {
            return;
        };
        let local_id = sending.local_id;
        let resetting = cx.background_spawn({
            let local_id = local_id.clone();
            async move { store.set_draft_state(&local_id, DraftState::Editing) }
        });
        cx.spawn(async move |this, cx| {
            resetting.await.ok();
            this.update(cx, |this, cx| {
                this.close_compose(cx);
                this.open_draft(local_id, cx);
            })
            .ok();
        })
        .detach();
        cx.notify();
    }

    fn deliver(&mut self, local_id: String, cx: &mut Context<Self>) {
        let Some(index) = self
            .compose
            .sending
            .iter()
            .position(|sending| sending.local_id == local_id && !sending.in_flight)
        else {
            return;
        };
        let Some(store) = self.store.clone() else {
            return;
        };
        if self.compose.server_saving || self.compose.file_work.contains_key(&local_id) {
            // An Outlook save is running: sending now would upload its files twice.
            cx.spawn(async move |this, cx| {
                cx.background_executor().timer(SEND_RECHECK).await;
                this.update(cx, |this, cx| this.deliver(local_id, cx)).ok();
            })
            .detach();
            return;
        }
        if self.compose.file_failed.contains(&local_id) {
            // The files kept are not the ones the user saw: the draft opens again instead.
            self.compose.sending.remove(index);
            let resetting = cx.background_spawn({
                let local_id = local_id.clone();
                async move { store.set_draft_state(&local_id, DraftState::Failed) }
            });
            cx.spawn(async move |this, cx| {
                resetting.await.ok();
                this.update(cx, |this, cx| {
                    let outcome = SendOutcome::NotSent(ApiError::Unexpected);
                    this.sent(local_id, Ok::<_, std::fmt::Error>(Ok(outcome)), cx)
                })
                .ok();
            })
            .detach();
            return;
        }
        self.compose.sending[index].in_flight = true;
        cx.notify();
        if self.mode.demo {
            let me = self.me_address();
            let delivering = cx.background_spawn({
                let local_id = local_id.clone();
                async move { mail::deliver_locally(&store, &local_id, &me, Utc::now()) }
            });
            cx.spawn(async move |this, cx| {
                let delivered = delivering.await;
                this.update(cx, |this, cx| {
                    this.compose
                        .sending
                        .retain(|sending| sending.local_id != local_id);
                    if let Err(error) = delivered {
                        log::warn!("mail: demo send failed: {}", error_kind(&error));
                    }
                    this.reload_list(cx);
                    this.reload_folders(cx);
                    this.refresh_thread(cx);
                    cx.notify();
                })
                .ok();
            })
            .detach();
            return;
        }
        let Some(api) = self.api.clone() else {
            return;
        };
        let signature = Some(self.compose.signature.clone()).filter(|text| !text.is_empty());
        let web = self.web_sender.clone();
        let sending = app_base::runtime::spawn({
            let local_id = local_id.clone();
            async move {
                let signature = signature.as_deref();
                mail::send_draft(&*api, &store, &local_id, signature, web.as_deref()).await
            }
        });
        cx.spawn(async move |this, cx| {
            let outcome = sending.await;
            this.update(cx, |this, cx| {
                this.compose
                    .sending
                    .retain(|sending| sending.local_id != local_id);
                this.sent(local_id, outcome, cx);
            })
            .ok();
        })
        .detach();
    }

    fn sent(
        &mut self,
        local_id: String,
        outcome: Result<mail::Result<SendOutcome>, impl std::fmt::Debug>,
        cx: &mut Context<Self>,
    ) {
        match outcome {
            Ok(Ok(SendOutcome::Sent)) => {
                log::info!("mail: sent");
                self.forget_draft(&local_id);
                self.poll_now(cx);
            }
            Ok(Ok(SendOutcome::Unknown)) => {
                log::warn!("mail: send outcome unknown; the draft is kept");
                self.raise_notice(tr("mail.send_unknown"), None, cx);
                self.keep_draft_for(local_id, cx);
            }
            Ok(Ok(SendOutcome::NotSent(error))) => {
                log::warn!("mail: not sent: {}", error_kind(&mail::Error::Api(error)));
                self.raise_notice(tr("mail.send_failed"), None, cx);
                self.keep_draft_for(local_id.clone(), cx);
                if self.compose.open.is_none() {
                    self.open_draft(local_id, cx);
                }
            }
            Ok(Err(error)) => {
                log::warn!("mail: not sent: {}", error_kind(&error));
                self.raise_notice(tr("mail.send_failed"), None, cx);
                self.keep_draft_for(local_id, cx);
            }
            Err(_) => {}
        }
        cx.notify();
    }

    /// The conversation shows its draft again.
    fn keep_draft_for(&mut self, local_id: String, cx: &mut Context<Self>) {
        let Some(store) = self.store.clone() else {
            return;
        };
        let reading = cx.background_spawn(async move { store.local_draft(&local_id) });
        cx.spawn(async move |this, cx| {
            if let Ok(Some(draft)) = reading.await {
                this.update(cx, |this, cx| {
                    this.remember_draft(&draft);
                    cx.notify();
                })
                .ok();
            }
        })
        .detach();
    }

    // ---- recipients ----

    /// People for the To, Cc and Bcc fields: those mail went to or came from on this device,
    /// then the directory through the app's people search.
    pub fn suggest_recipients(
        &self,
        query: String,
        cx: &mut Context<Self>,
    ) -> Task<Vec<MailAddress>> {
        let store = self.store.clone();
        let local = cx.background_spawn({
            let query = query.clone();
            async move {
                store
                    .and_then(|store| store.known_addresses(&query, 8).ok())
                    .unwrap_or_default()
            }
        });
        let app = self.app.upgrade();
        let (demo, engine) = app
            .map(|app| {
                let state = app.read(cx);
                (state.mode.demo, state.engine.clone())
            })
            .unwrap_or((true, None));
        let remote: Option<Task<Vec<MailAddress>>> = if demo {
            let found = state::demo::mention_candidates("", &query)
                .into_iter()
                .filter_map(|candidate| match candidate {
                    teams_core::MentionCandidate::Person(person) => Some(MailAddress {
                        address: person.mail?,
                        name: person.display_name,
                    }),
                    _ => None,
                })
                .collect();
            Some(Task::ready(found))
        } else {
            engine
                .filter(|_| query.trim().chars().count() >= 2)
                .map(|engine| {
                    let receiver = app_base::runtime::spawn({
                        let query = query.clone();
                        async move { engine.search_people(&query).await }
                    });
                    cx.background_spawn(async move {
                        match receiver.await {
                            Ok(Ok(users)) => users
                                .into_iter()
                                .filter_map(|user| {
                                    Some(MailAddress {
                                        address: user.mail.or(user.user_principal_name)?,
                                        name: user.display_name.unwrap_or_default(),
                                    })
                                })
                                .collect(),
                            _ => Vec::new(),
                        }
                    })
                })
        };
        cx.background_spawn(async move {
            let mut found = local.await;
            if let Some(remote) = remote {
                for person in remote.await {
                    if !found
                        .iter()
                        .any(|known| known.address.eq_ignore_ascii_case(&person.address))
                    {
                        found.push(person);
                    }
                }
            }
            found.truncate(8);
            found
        })
    }

    // ---- settings ----

    pub fn set_signature(&mut self, signature: String, cx: &mut Context<Self>) {
        self.compose.signature = signature.clone();
        self.write_setting(SIGNATURE_KEY, signature, cx);
    }

    pub fn set_undo_send_seconds(&mut self, seconds: u32, cx: &mut Context<Self>) {
        self.compose.undo_send = Some(seconds);
        self.write_setting(UNDO_SEND_KEY, seconds.to_string(), cx);
        cx.notify();
    }

    fn write_setting(&mut self, key: &'static str, value: String, cx: &mut Context<Self>) {
        if let Some(store) = self.store.clone() {
            cx.background_spawn(async move { store.set_setting(key, &value) })
                .detach();
        }
        cx.notify();
    }
}

/// What a list row of the draft can be keyed by.
fn draft_keys(draft: &LocalDraft) -> impl Iterator<Item = &str> {
    [draft.conv_key.as_deref(), draft.server_id.as_deref()]
        .into_iter()
        .flatten()
}

async fn write_draft(store: Arc<MailStore>, draft: LocalDraft, cx: &mut AsyncApp) {
    let written = cx
        .background_spawn(async move { store.save_local_draft(&draft) })
        .await;
    if let Err(error) = written {
        log::warn!("mail: a draft was not kept: {}", error_kind(&error));
    }
}
