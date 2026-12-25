//! Drafts to Outlook: made, saved, given their files, and sent. A send whose outcome is unknown
//! is never tried again on its own: the draft stays, marked, for the user to check Sent Items.

use chrono::{DateTime, Utc};
use graph::{MailAddress, MailChange, MailMessage, MailUpdate, WellKnownFolder};

use crate::api::{ApiError, MailApi};
use crate::drafts::{DraftState, LocalDraft};
use crate::error::{Error, Result};
use crate::mail_store::MailStore;
use crate::web_send::{NotPressed, Pressed, WebDraft, WebSender, confirm};

/// Brings Outlook's draft in step with the local one: makes it (from `createReply` and the
/// like for an answer), writes the content, uploads the files it lacks, then takes off the
/// files removed here. Fails while a removed file is left there, so it is never sent. Returns
/// the draft as it stands after.
pub async fn save_to_outlook<A: MailApi>(
    api: &A,
    store: &MailStore,
    local_id: &str,
    signature: Option<&str>,
) -> Result<Option<LocalDraft>> {
    let Some(mut draft) = store.local_draft(local_id)? else {
        return Ok(None);
    };
    if draft.server_id.is_none() {
        let version = draft.updated_at;
        let made = match (draft.kind.reply_kind(), &draft.source_id) {
            (Some(kind), Some(source)) => api.reply_draft(source, kind).await?,
            _ => api.new_draft(&draft.content(signature)).await?,
        };
        let answer = draft.kind.reply_kind().is_some();
        let Some(linked) = store.link_server_draft(local_id, &made)? else {
            // Discarded while Outlook made it: Outlook's copy is thrown away too.
            move_to_deleted(api, store, &made.id).await?;
            return Ok(None);
        };
        draft = linked;
        if !answer {
            store.mark_draft_saved(local_id, version)?;
            draft.saved_version = Some(version);
        }
    }
    let Some(server_id) = draft.server_id.clone() else {
        return Ok(Some(draft));
    };
    if draft.saved_version != Some(draft.updated_at) {
        let version = draft.updated_at;
        api.save_draft(&server_id, &draft.content(signature))
            .await?;
        store.mark_draft_saved(local_id, version)?;
        draft.saved_version = Some(version);
    }
    let mut files = Vec::with_capacity(draft.files.len());
    for mut file in std::mem::take(&mut draft.files) {
        if file.server_id.is_none() {
            // Removed since the draft was read.
            let Some(bytes) = store.draft_file_bytes(&file.local_id)? else {
                continue;
            };
            let attached = api.add_attachment(&server_id, &file, &bytes).await?;
            if !store.set_draft_file_server(local_id, &file.local_id, &attached.id)? {
                continue;
            }
            file.server_id = Some(attached.id);
        }
        files.push(file);
    }
    draft.files = files;
    for attachment in store.draft_file_removals(local_id)? {
        match api.remove_attachment(&server_id, &attachment).await {
            Ok(()) | Err(ApiError::Refused { status: 404 }) => {
                store.draft_file_removed(local_id, &attachment)?;
            }
            Err(error) => return Err(error.into()),
        }
    }
    Ok(Some(draft))
}

/// A draft [`save_waiting_drafts`] tried.
#[derive(Debug)]
pub struct WaitingDraft {
    pub local_id: String,
    /// The version tried: a refused one is not tried again until it changes.
    pub version: i64,
    pub saved: Result<Option<LocalDraft>>,
}

/// Brings Outlook up to date with the closed drafts it is behind on: closed during another
/// save, or while Outlook could not be reached. `skip` leaves a draft and version out. Stops
/// at the first answer that says to try later.
pub async fn save_waiting_drafts<A: MailApi>(
    api: &A,
    store: &MailStore,
    signature: Option<&str>,
    skip: impl Fn(&str, i64) -> bool,
) -> Result<Vec<WaitingDraft>> {
    let mut tried = Vec::new();
    for draft in store.local_drafts()? {
        // A send handles its own draft, and one that may have gone out is left alone.
        if matches!(
            draft.state,
            DraftState::Sending { .. } | DraftState::Unknown
        ) || skip(&draft.local_id, draft.updated_at)
            || (draft.is_saved() && store.draft_file_removals(&draft.local_id)?.is_empty())
        {
            continue;
        }
        let saved = save_to_outlook(api, store, &draft.local_id, signature).await;
        let later = matches!(&saved, Err(Error::Api(error)) if error.transient());
        tried.push(WaitingDraft {
            local_id: draft.local_id,
            version: draft.updated_at,
            saved,
        });
        if later {
            break;
        }
    }
    Ok(tried)
}

/// The Outlook category a draft gets when the user is done with it but the app may not send:
/// the user finds it in Drafts and sends it from Outlook.
pub const READY_CATEGORY: &str = "Rusty Teams";

/// Saves the draft to Outlook with its files, then gives it [`READY_CATEGORY`]. Outlook then
/// holds the draft: the local copy goes, so a new answer in the conversation starts afresh.
/// Returns whether Outlook has the draft with its category.
pub async fn mark_ready<A: MailApi>(
    api: &A,
    store: &MailStore,
    local_id: &str,
    signature: Option<&str>,
) -> Result<bool> {
    let Some(draft) = save_to_outlook(api, store, local_id, signature).await? else {
        return Ok(false);
    };
    let saved = draft.is_saved();
    let Some(server_id) = draft.server_id.filter(|_| saved) else {
        return Ok(false);
    };
    api.update(&server_id, MailUpdate::Categories(&[READY_CATEGORY]))
        .await?;
    store.remove_local_draft(local_id)?;
    Ok(true)
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum SendOutcome {
    Sent,
    /// The send left but no answer came back. It may have gone out; the draft stays.
    Unknown,
    /// Nothing went out; the draft stays.
    NotSent(ApiError),
}

/// Saves the draft to Outlook, then sends it, once: from Outlook's page with `web`, else by
/// Graph.
pub async fn send_draft<A: MailApi>(
    api: &A,
    store: &MailStore,
    local_id: &str,
    signature: Option<&str>,
    web: Option<&dyn WebSender>,
) -> Result<SendOutcome> {
    let saved = match save_to_outlook(api, store, local_id, signature).await {
        Ok(Some(draft)) => draft,
        Ok(None) => return Ok(SendOutcome::NotSent(ApiError::Unexpected)),
        Err(Error::Api(error)) => {
            store.set_draft_state(local_id, DraftState::Failed)?;
            return Ok(SendOutcome::NotSent(error));
        }
        Err(error) => return Err(error),
    };
    let Some(server_id) = saved.server_id.clone().filter(|_| saved.is_saved()) else {
        store.set_draft_state(local_id, DraftState::Failed)?;
        return Ok(SendOutcome::NotSent(ApiError::Unexpected));
    };
    let outcome = match web {
        Some(web) => {
            let shown = WebDraft::new(server_id, &saved, signature);
            send_from_page(api, store, local_id, web, shown).await?
        }
        None => {
            // From here the outcome is unknown until the answer comes: a quit or a crash now
            // leaves the draft marked so, never as one to send again.
            store.set_draft_state(local_id, DraftState::Unknown)?;
            match api.send_draft(&server_id).await {
                Ok(()) => SendOutcome::Sent,
                // The request may have reached Outlook before the answer was lost; a server
                // error (a gateway timeout, say) may come after Exchange took it.
                Err(ApiError::Offline { .. } | ApiError::Refused { status: 500..=599 }) => {
                    SendOutcome::Unknown
                }
                Err(error) => SendOutcome::NotSent(error),
            }
        }
    };
    match &outcome {
        SendOutcome::Sent => {
            // It went out either way; the sync clears a copy that stays.
            if let Err(error) = store.remove_local_draft(local_id) {
                log::warn!("mail: a sent draft stays on this device: {error}");
            }
        }
        SendOutcome::Unknown => {}
        SendOutcome::NotSent(_) => store.set_draft_state(local_id, DraftState::Failed)?,
    }
    Ok(outcome)
}

async fn send_from_page<A: MailApi>(
    api: &A,
    store: &MailStore,
    local_id: &str,
    web: &dyn WebSender,
    shown: WebDraft,
) -> Result<SendOutcome> {
    let not_pressed = |reason| {
        SendOutcome::NotSent(match reason {
            NotPressed::SignIn => ApiError::SignIn,
            NotPressed::Page => ApiError::Unexpected,
        })
    };
    let server_id = shown.server_id.clone();
    // Sent already: from Outlook, or by a send whose outcome was unknown.
    match api.is_draft(&server_id).await {
        Ok(true) => {}
        Ok(false) => return Ok(SendOutcome::Sent),
        Err(error) => return Ok(SendOutcome::NotSent(error)),
    }
    let page = match web.open(shown).await {
        Ok(page) => page,
        Err(reason) => return Ok(not_pressed(reason)),
    };
    // Only now may it go out: a quit while the page loads sends nothing.
    if let Err(error) = store.set_draft_state(local_id, DraftState::Unknown) {
        page.close().await;
        return Err(error);
    }
    if let Err(reason) = page.press().await {
        page.close().await;
        return Ok(not_pressed(reason));
    }
    Ok(match confirm(api, &server_id, page).await {
        Pressed::Left => SendOutcome::Sent,
        Pressed::Held => SendOutcome::NotSent(ApiError::Unexpected),
        Pressed::Unknown => SendOutcome::Unknown,
    })
}

/// Throws a draft away: it leaves this device, and Outlook's copy goes to Deleted Items, as
/// Outlook's Discard does. Offline, Outlook's copy stays in Drafts.
pub async fn discard_draft<A: MailApi>(
    api: Option<&A>,
    store: &MailStore,
    local_id: &str,
) -> Result<()> {
    let draft = store.local_draft(local_id)?;
    store.remove_local_draft(local_id)?;
    if let (Some(api), Some(server_id)) = (api, draft.and_then(|draft| draft.server_id)) {
        move_to_deleted(api, store, &server_id).await?;
    }
    Ok(())
}

/// Moves a discarded draft's Outlook copy to Deleted Items, as Outlook's Discard does.
async fn move_to_deleted<A: MailApi>(api: &A, store: &MailStore, server_id: &str) -> Result<()> {
    if let Some(deleted) = store.folder_id(WellKnownFolder::Deleted)? {
        match api.move_to(server_id, &deleted).await {
            Ok(()) | Err(ApiError::Refused { status: 404 }) => {}
            Err(error) => log::info!("mail: a discarded draft stays in Outlook: {error}"),
        }
    }
    Ok(())
}

/// The demo has no Outlook: a sent draft lands in the local Sent Items.
pub fn deliver_locally(
    store: &MailStore,
    local_id: &str,
    from: &MailAddress,
    now: DateTime<Utc>,
) -> Result<bool> {
    let Some(draft) = store.local_draft(local_id)? else {
        return Ok(false);
    };
    let Some(sent) = store.folder_id(WellKnownFolder::Sent)? else {
        return Ok(false);
    };
    let message = MailMessage {
        id: format!("sent-{local_id}"),
        conversation_id: draft.conv_key.clone(),
        folder_id: sent.clone(),
        subject: draft.subject.clone(),
        preview: draft.body_text.chars().take(200).collect(),
        from: Some(from.clone()),
        to: draft.to.clone(),
        cc: draft.cc.clone(),
        received: now,
        is_read: true,
        flagged: false,
        has_attachments: !draft.files.is_empty(),
        importance: graph::Importance::Normal,
        is_draft: false,
        web_link: None,
        reply_to: Vec::new(),
    };
    store.apply_changes(&sent, &[MailChange::Upsert(message.clone())], None)?;
    store.set_body(
        &message.id,
        &graph::MailBody {
            html: true,
            content: draft.content(None).html,
        },
        now,
    )?;
    store.remove_local_draft(local_id)?;
    Ok(true)
}

#[cfg(test)]
mod outbox_tests {
    use std::sync::Mutex;

    use graph::{
        DraftContent, MailAttachment, MailBody, MailDeltaPage, MailDraft, MailFolder, ReplyKind,
    };

    use super::*;
    use crate::api::ApiResult;
    use crate::compose::ComposeKind;
    use crate::drafts::DraftFile;
    use crate::web_send::{DraftPage, WebFuture};

    /// Outlook as far as drafts go, recording every call.
    #[derive(Default)]
    struct Outlook {
        calls: Mutex<Vec<String>>,
        send_answer: Mutex<Option<ApiResult<()>>>,
        /// Runs while Outlook makes a reply draft: the user acting meanwhile.
        while_making: Mutex<Option<Box<dyn FnOnce() + Send>>>,
        /// Runs while a file uploads.
        while_uploading: Mutex<Option<Box<dyn FnOnce() + Send>>>,
        remove_answer: Mutex<Option<ApiResult<()>>>,
        save_answer: Mutex<Option<ApiResult<()>>>,
        /// Whether the draft is still one, look by look; the last answer stays.
        still_draft: Mutex<Vec<ApiResult<bool>>>,
    }

    impl Outlook {
        fn calls(&self) -> Vec<String> {
            self.calls.lock().unwrap().clone()
        }
        fn record(&self, call: String) {
            self.calls.lock().unwrap().push(call);
        }
    }

    impl MailApi for Outlook {
        async fn well_known_folders(&self) -> ApiResult<Vec<(WellKnownFolder, String)>> {
            Ok(Vec::new())
        }
        async fn folders(&self) -> ApiResult<Vec<MailFolder>> {
            Ok(Vec::new())
        }
        async fn delta_start(&self, _: &str, _: DateTime<Utc>) -> ApiResult<MailDeltaPage> {
            Err(ApiError::Unexpected)
        }
        async fn delta_at(&self, _: &str) -> ApiResult<MailDeltaPage> {
            Err(ApiError::Unexpected)
        }
        async fn older(&self, _: &str, _: DateTime<Utc>) -> ApiResult<Vec<MailMessage>> {
            Ok(Vec::new())
        }
        async fn body(&self, _: &str) -> ApiResult<MailBody> {
            Err(ApiError::Unexpected)
        }
        async fn update(&self, message_id: &str, update: MailUpdate) -> ApiResult<()> {
            self.record(format!("update {message_id} {update:?}"));
            Ok(())
        }
        async fn move_to(&self, message_id: &str, folder_id: &str) -> ApiResult<()> {
            self.record(format!("move {message_id} {folder_id}"));
            Ok(())
        }
        async fn reply_draft(&self, message_id: &str, kind: ReplyKind) -> ApiResult<MailDraft> {
            self.record(format!("{kind:?} {message_id}"));
            if let Some(meanwhile) = self.while_making.lock().unwrap().take() {
                meanwhile();
            }
            Ok(MailDraft {
                id: "server-1".into(),
                conversation_id: Some("c1".into()),
                subject: "RE: Plan".into(),
                to: vec![MailAddress {
                    name: "Ada".into(),
                    address: "ada@example.com".into(),
                }],
                cc: Vec::new(),
                bcc: Vec::new(),
                body: MailBody {
                    html: true,
                    content: "<hr><p>Quoted</p>".into(),
                },
                web_link: None,
            })
        }
        async fn save_draft(&self, draft_id: &str, content: &DraftContent) -> ApiResult<()> {
            self.record(format!("save {draft_id} {}", content.html));
            self.save_answer.lock().unwrap().take().unwrap_or(Ok(()))
        }
        async fn send_draft(&self, draft_id: &str) -> ApiResult<()> {
            self.record(format!("send {draft_id}"));
            self.send_answer.lock().unwrap().take().unwrap_or(Ok(()))
        }
        async fn is_draft(&self, _: &str) -> ApiResult<bool> {
            let mut answers = self.still_draft.lock().unwrap();
            if answers.len() > 1 {
                return answers.remove(0);
            }
            answers
                .first()
                .cloned()
                .unwrap_or(Err(ApiError::Unexpected))
        }
        async fn add_attachment(
            &self,
            draft_id: &str,
            file: &DraftFile,
            bytes: &[u8],
        ) -> ApiResult<MailAttachment> {
            self.record(format!("attach {draft_id} {} {}", file.name, bytes.len()));
            if let Some(meanwhile) = self.while_uploading.lock().unwrap().take() {
                meanwhile();
            }
            Ok(MailAttachment {
                id: format!("att-{}", file.local_id),
                name: file.name.clone(),
                content_type: file.content_type.clone(),
                size: bytes.len() as u64,
                is_inline: false,
                content_id: None,
            })
        }
        async fn remove_attachment(&self, draft_id: &str, attachment_id: &str) -> ApiResult<()> {
            self.record(format!("detach {draft_id} {attachment_id}"));
            self.remove_answer.lock().unwrap().take().unwrap_or(Ok(()))
        }
    }

    fn block_on<F: std::future::Future>(future: F) -> F::Output {
        tokio::runtime::Builder::new_current_thread()
            .build()
            .unwrap()
            .block_on(future)
    }

    fn reply(store: &MailStore) {
        let mut draft = LocalDraft::new("local-1".into(), ComposeKind::Reply, Utc::now());
        draft.source_id = Some("m1".into());
        draft.body_html = "<p>Yes</p>".into();
        draft.body_text = "Yes".into();
        store.save_local_draft(&draft).unwrap();
        store
            .add_draft_file(
                "local-1",
                &DraftFile {
                    local_id: "f1".into(),
                    name: "plan.txt".into(),
                    content_type: "text/plain".into(),
                    size: 4,
                    content_id: None,
                    server_id: None,
                },
                b"plan",
            )
            .unwrap();
    }

    /// Closed before Outlook's reply draft arrived: Outlook's copy must not stay in Drafts.
    #[test]
    fn a_draft_discarded_while_outlook_makes_it_is_thrown_away_there_too() {
        let store = std::sync::Arc::new(MailStore::open_in_memory().unwrap());
        store
            .replace_folders(
                &[(WellKnownFolder::Deleted, "deleted".into())],
                &[MailFolder {
                    id: "deleted".into(),
                    display_name: "Deleted Items".into(),
                    parent_folder_id: Some("root".into()),
                    child_folder_count: 0,
                    unread_item_count: 0,
                    total_item_count: 0,
                }],
            )
            .unwrap();
        reply(&store);
        let outlook = Outlook::default();
        let discarding = store.clone();
        *outlook.while_making.lock().unwrap() = Some(Box::new(move || {
            discarding.remove_local_draft("local-1").unwrap();
        }));
        let saved = block_on(save_to_outlook(&outlook, &store, "local-1", None)).unwrap();
        assert!(saved.is_none());
        assert_eq!(outlook.calls(), ["Reply m1", "move server-1 deleted"]);
        assert!(store.local_draft("local-1").unwrap().is_none());
    }

    #[test]
    fn a_ready_draft_is_saved_with_its_files_then_given_the_category() {
        let store = MailStore::open_in_memory().unwrap();
        reply(&store);
        let outlook = Outlook::default();
        assert!(block_on(mark_ready(&outlook, &store, "local-1", None)).unwrap());
        let calls = outlook.calls();
        assert_eq!(calls[0], "Reply m1");
        assert_eq!(calls[2], "attach server-1 plan.txt 4");
        assert_eq!(
            calls.last().unwrap(),
            "update server-1 Categories([\"Rusty Teams\"])"
        );
        assert!(
            !calls.iter().any(|call| call.starts_with("send")),
            "nothing is sent"
        );
        assert!(
            store.local_draft("local-1").unwrap().is_none(),
            "Outlook holds it now"
        );
    }

    #[test]
    fn a_reply_is_made_by_outlook_then_saved_with_its_quote_and_files() {
        let store = MailStore::open_in_memory().unwrap();
        reply(&store);
        let outlook = Outlook::default();
        let saved = block_on(save_to_outlook(&outlook, &store, "local-1", Some("Dana")))
            .unwrap()
            .unwrap();
        assert!(saved.is_saved());
        assert_eq!(saved.to[0].address, "ada@example.com");
        let calls = outlook.calls();
        assert_eq!(calls[0], "Reply m1");
        assert!(calls[1].starts_with("save server-1 <div><p>Yes</p><p>-- <br>Dana</p></div>"));
        assert!(
            calls[1].ends_with("<hr><p>Quoted</p>"),
            "the quote goes back unchanged"
        );
        assert_eq!(calls[2], "attach server-1 plan.txt 4");
        // Nothing changed: a second save sends nothing.
        block_on(save_to_outlook(&outlook, &store, "local-1", Some("Dana"))).unwrap();
        assert_eq!(outlook.calls().len(), 3);
    }

    #[test]
    fn a_sent_draft_leaves_this_device() {
        let store = MailStore::open_in_memory().unwrap();
        reply(&store);
        let outlook = Outlook::default();
        let outcome = block_on(send_draft(&outlook, &store, "local-1", None, None)).unwrap();
        assert_eq!(outcome, SendOutcome::Sent);
        assert!(store.local_draft("local-1").unwrap().is_none());
        assert_eq!(outlook.calls().last().unwrap(), "send server-1");
    }

    /// Outlook's page as a script: what a press gives, and whether it then asks something.
    #[derive(Default)]
    struct Page {
        refused: Option<NotPressed>,
        asking: bool,
        opened: Mutex<Vec<WebDraft>>,
        shown: std::sync::Arc<Shown>,
    }

    #[derive(Default)]
    struct Shown {
        presses: std::sync::atomic::AtomicUsize,
        closed: std::sync::atomic::AtomicBool,
    }

    struct Open {
        asking: bool,
        shown: std::sync::Arc<Shown>,
    }

    impl Page {
        fn presses(&self) -> usize {
            self.shown.presses.load(std::sync::atomic::Ordering::SeqCst)
        }
        fn closed(&self) -> bool {
            self.shown.closed.load(std::sync::atomic::Ordering::SeqCst)
        }
    }

    impl WebSender for Page {
        fn open(
            &self,
            draft: WebDraft,
        ) -> WebFuture<'_, std::result::Result<Box<dyn DraftPage>, NotPressed>> {
            Box::pin(async move {
                self.opened.lock().unwrap().push(draft);
                match self.refused {
                    Some(refused) => Err(refused),
                    None => Ok(Box::new(Open {
                        asking: self.asking,
                        shown: self.shown.clone(),
                    }) as Box<dyn DraftPage>),
                }
            })
        }
    }

    impl DraftPage for Open {
        fn press(&self) -> WebFuture<'_, std::result::Result<(), NotPressed>> {
            self.shown
                .presses
                .fetch_add(1, std::sync::atomic::Ordering::SeqCst);
            Box::pin(async { Ok(()) })
        }
        fn asking(&self) -> WebFuture<'_, bool> {
            Box::pin(async { self.asking })
        }
        fn close(self: Box<Self>) -> WebFuture<'static, ()> {
            self.shown
                .closed
                .store(true, std::sync::atomic::Ordering::SeqCst);
            Box::pin(async {})
        }
    }

    /// Sends from `page` on a paused clock, so the waits take no time.
    fn send_on(page: &Page, answers: Vec<ApiResult<bool>>) -> (MailStore, Outlook, SendOutcome) {
        let store = MailStore::open_in_memory().unwrap();
        reply(&store);
        let outlook = Outlook::default();
        *outlook.still_draft.lock().unwrap() = answers;
        let outcome = tokio::runtime::Builder::new_current_thread()
            .enable_time()
            .start_paused(true)
            .build()
            .unwrap()
            .block_on(send_draft(&outlook, &store, "local-1", None, Some(page)))
            .unwrap();
        assert!(
            !outlook.calls().iter().any(|call| call.starts_with("send")),
            "Graph is not asked to send"
        );
        (store, outlook, outcome)
    }

    fn state(store: &MailStore) -> Option<DraftState> {
        store
            .local_draft("local-1")
            .unwrap()
            .map(|draft| draft.state)
    }

    #[test]
    fn a_mail_sent_from_outlooks_page_counts_once_outlook_says_it_left() {
        let page = Page::default();
        // Still a draft at first: Outlook's own undo send holds it back.
        let (store, outlook, outcome) = send_on(
            &page,
            vec![Ok(true), Ok(true), Err(ApiError::SignIn), Ok(false)],
        );
        assert_eq!(outcome, SendOutcome::Sent);
        assert_eq!(state(&store), None);
        assert_eq!(
            *page.opened.lock().unwrap(),
            [WebDraft {
                server_id: "server-1".into(),
                subject: "RE: Plan".into(),
                text: "Yes".into(),
                quote: true,
                picture: false,
            }]
        );
        assert_eq!(page.presses(), 1);
        assert_eq!(
            outlook.calls().last().unwrap(),
            "attach server-1 plan.txt 4",
            "Outlook has the files first"
        );
        assert!(page.closed());
    }

    #[test]
    fn a_draft_gone_after_the_press_was_sent() {
        let gone = vec![Ok(true), Err(ApiError::Refused { status: 404 })];
        assert_eq!(send_on(&Page::default(), gone).2, SendOutcome::Sent);
    }

    #[test]
    fn a_draft_sent_before_is_not_opened_again() {
        let page = Page::default();
        assert_eq!(send_on(&page, vec![Ok(false)]).2, SendOutcome::Sent);
        assert!(page.opened.lock().unwrap().is_empty());
        // Without an answer, or with the draft deleted, nothing is opened either.
        for error in [
            ApiError::Offline { maybe_sent: false },
            ApiError::Refused { status: 404 },
        ] {
            let (store, _, outcome) = send_on(&page, vec![Err(error.clone())]);
            assert_eq!(outcome, SendOutcome::NotSent(error));
            assert_eq!(state(&store), Some(DraftState::Failed));
            assert!(page.opened.lock().unwrap().is_empty());
        }
    }

    #[test]
    fn a_page_that_never_pressed_send_leaves_the_draft_to_send_again() {
        for (refused, error) in [
            (NotPressed::SignIn, ApiError::SignIn),
            (NotPressed::Page, ApiError::Unexpected),
        ] {
            let page = Page {
                refused: Some(refused),
                ..Page::default()
            };
            let (store, _, outcome) = send_on(&page, vec![Ok(true)]);
            assert_eq!(outcome, SendOutcome::NotSent(error));
            assert_eq!(state(&store), Some(DraftState::Failed));
        }
    }

    #[test]
    fn a_question_on_outlooks_page_means_not_sent() {
        let asking = || Page {
            asking: true,
            ..Page::default()
        };
        let page = asking();
        let (store, _, outcome) = send_on(&page, vec![Ok(true)]);
        assert_eq!(outcome, SendOutcome::NotSent(ApiError::Unexpected));
        assert_eq!(state(&store), Some(DraftState::Failed));
        assert!(page.closed());
        // The mail was on its way all the same: it leaves after the page closed.
        let mut late = vec![Ok(true); 5];
        late.push(Ok(false));
        assert_eq!(send_on(&asking(), late).2, SendOutcome::Sent);
        // One look without an answer after the page closed: nothing certain.
        let mut unclear = vec![Ok(true); 4];
        unclear.extend([Err(ApiError::SignIn), Ok(true)]);
        assert_eq!(send_on(&asking(), unclear).2, SendOutcome::Unknown);
    }

    #[test]
    fn a_pressed_send_without_a_clear_answer_is_unknown() {
        for answer in [Ok(true), Err(ApiError::Offline { maybe_sent: false })] {
            let page = Page::default();
            let (store, _, outcome) = send_on(&page, vec![Ok(true), answer]);
            assert_eq!(outcome, SendOutcome::Unknown);
            assert_eq!(state(&store), Some(DraftState::Unknown));
            assert_eq!(page.presses(), 1, "never pressed twice");
        }
    }

    #[test]
    fn an_unknown_send_outcome_keeps_the_draft_and_never_retries() {
        let store = MailStore::open_in_memory().unwrap();
        reply(&store);
        let outlook = Outlook::default();
        *outlook.send_answer.lock().unwrap() = Some(Err(ApiError::Offline { maybe_sent: true }));
        let outcome = block_on(send_draft(&outlook, &store, "local-1", None, None)).unwrap();
        assert_eq!(outcome, SendOutcome::Unknown);
        let kept = store.local_draft("local-1").unwrap().unwrap();
        assert_eq!(kept.state, DraftState::Unknown);
        let sends = |outlook: &Outlook| {
            outlook
                .calls()
                .iter()
                .filter(|call| call.starts_with("send"))
                .count()
        };
        assert_eq!(sends(&outlook), 1, "sent once, not retried");
        // A restart does not send it either.
        assert_eq!(store.hold_interrupted_sends().unwrap(), 0);
        assert_eq!(
            store.local_draft("local-1").unwrap().unwrap().state,
            DraftState::Unknown
        );
    }

    #[test]
    fn a_file_removed_while_it_uploads_does_not_stay_on_outlooks_draft() {
        let store = std::sync::Arc::new(MailStore::open_in_memory().unwrap());
        reply(&store);
        let outlook = Outlook::default();
        *outlook.while_uploading.lock().unwrap() = Some(Box::new({
            let store = store.clone();
            move || store.remove_draft_file("f1").unwrap()
        }));
        let outcome = block_on(send_draft(&outlook, &store, "local-1", None, None)).unwrap();
        assert_eq!(outcome, SendOutcome::Sent);
        let calls = outlook.calls();
        let at = |call: &str| calls.iter().position(|made| made == call);
        let detached = at("detach server-1 att-f1").expect("taken off Outlook's draft");
        assert!(detached < at("send server-1").unwrap(), "before the send");
    }

    #[test]
    fn a_mail_is_not_sent_while_a_removed_file_is_still_on_it() {
        let store = MailStore::open_in_memory().unwrap();
        reply(&store);
        let outlook = Outlook::default();
        block_on(save_to_outlook(&outlook, &store, "local-1", None)).unwrap();
        store.remove_draft_file("f1").unwrap();
        *outlook.remove_answer.lock().unwrap() = Some(Err(ApiError::Refused { status: 500 }));
        let outcome = block_on(send_draft(&outlook, &store, "local-1", None, None)).unwrap();
        assert!(matches!(outcome, SendOutcome::NotSent(_)));
        assert!(!outlook.calls().contains(&"send server-1".to_owned()));
        // The removal is not forgotten: the next send makes it first.
        let outcome = block_on(send_draft(&outlook, &store, "local-1", None, None)).unwrap();
        assert_eq!(outcome, SendOutcome::Sent);
        assert!(store.draft_file_removals("local-1").unwrap().is_empty());
    }

    #[test]
    fn a_draft_outlook_is_behind_on_is_saved_later() {
        let store = MailStore::open_in_memory().unwrap();
        reply(&store);
        let outlook = Outlook::default();
        let waiting =
            || block_on(save_waiting_drafts(&outlook, &store, None, |_, _| false)).unwrap();
        *outlook.save_answer.lock().unwrap() = Some(Err(ApiError::Offline { maybe_sent: false }));
        assert!(waiting()[0].saved.is_err());
        let tried = waiting();
        assert!(
            tried[0]
                .saved
                .as_ref()
                .unwrap()
                .as_ref()
                .unwrap()
                .is_saved()
        );
        assert!(waiting().is_empty(), "nothing left to save");
        // One that may have been sent is not touched.
        let mut draft = store.local_draft("local-1").unwrap().unwrap();
        draft.updated_at += 1;
        draft.state = DraftState::Unknown;
        store.save_local_draft(&draft).unwrap();
        assert!(waiting().is_empty());
    }

    #[test]
    fn a_new_mail_keeps_the_conversation_outlook_gave_it() {
        let store = MailStore::open_in_memory().unwrap();
        let mut draft = LocalDraft::new("local-1".into(), ComposeKind::New, Utc::now());
        store.save_local_draft(&draft).unwrap();
        let made = MailDraft {
            id: "server-1".into(),
            conversation_id: Some("c9".into()),
            subject: String::new(),
            to: Vec::new(),
            cc: Vec::new(),
            bcc: Vec::new(),
            body: MailBody {
                html: true,
                content: String::new(),
            },
            web_link: None,
        };
        store.link_server_draft("local-1", &made).unwrap();
        // The editor does not know it yet and saves once more.
        draft.body_text = "Hello".into();
        store.save_local_draft(&draft).unwrap();
        let kept = store.local_draft("local-1").unwrap().unwrap();
        assert_eq!(kept.conv_key.as_deref(), Some("c9"));
    }

    #[test]
    fn a_draft_sent_from_outlook_leaves_this_device() {
        let store = MailStore::open_in_memory().unwrap();
        crate::demo::seed(&store, Utc::now(), 0).unwrap();
        let sent = store.folder_id(WellKnownFolder::Sent).unwrap().unwrap();
        reply(&store);
        let outlook = Outlook::default();
        block_on(save_to_outlook(&outlook, &store, "local-1", None)).unwrap();
        assert!(store.drop_sent_drafts(|_| false).unwrap().is_empty());
        // Outlook sent it: the same message, no draft any more.
        reply_message_in(&store, &sent, "server-1");
        assert!(store.drop_sent_drafts(|_| true).unwrap().is_empty());
        assert_eq!(store.drop_sent_drafts(|_| false).unwrap(), ["local-1"]);
        assert!(store.local_draft("local-1").unwrap().is_none());
    }

    fn reply_message_in(store: &MailStore, folder: &str, id: &str) {
        let message = MailMessage {
            id: id.into(),
            conversation_id: Some("c1".into()),
            folder_id: folder.into(),
            subject: "RE: Plan".into(),
            preview: "Yes".into(),
            from: None,
            to: Vec::new(),
            cc: Vec::new(),
            received: Utc::now(),
            is_read: true,
            flagged: false,
            has_attachments: false,
            importance: graph::Importance::Normal,
            is_draft: false,
            web_link: None,
            reply_to: Vec::new(),
        };
        store
            .apply_changes(folder, &[MailChange::Upsert(message)], None)
            .unwrap();
    }

    #[test]
    fn a_server_error_on_send_is_an_unknown_outcome() {
        let store = MailStore::open_in_memory().unwrap();
        reply(&store);
        let outlook = Outlook::default();
        *outlook.send_answer.lock().unwrap() = Some(Err(ApiError::Refused { status: 504 }));
        let outcome = block_on(send_draft(&outlook, &store, "local-1", None, None)).unwrap();
        assert_eq!(outcome, SendOutcome::Unknown);
        assert_eq!(
            store.local_draft("local-1").unwrap().unwrap().state,
            DraftState::Unknown
        );
    }

    #[test]
    fn a_refused_send_keeps_the_draft() {
        let store = MailStore::open_in_memory().unwrap();
        reply(&store);
        let outlook = Outlook::default();
        *outlook.send_answer.lock().unwrap() = Some(Err(ApiError::Refused { status: 403 }));
        let outcome = block_on(send_draft(&outlook, &store, "local-1", None, None)).unwrap();
        assert_eq!(
            outcome,
            SendOutcome::NotSent(ApiError::Refused { status: 403 })
        );
        assert_eq!(
            store.local_draft("local-1").unwrap().unwrap().state,
            DraftState::Failed
        );
    }

    #[test]
    fn the_demo_delivers_to_sent_items() {
        let store = MailStore::open_in_memory().unwrap();
        crate::demo::seed(&store, Utc::now(), 0).unwrap();
        reply(&store);
        let me = MailAddress {
            name: "Dana Demo".into(),
            address: "dana@example.com".into(),
        };
        assert!(deliver_locally(&store, "local-1", &me, Utc::now()).unwrap());
        let sent = store.folder_id(WellKnownFolder::Sent).unwrap().unwrap();
        assert!(store.contains("sent-local-1").unwrap());
        assert!(
            store
                .message("sent-local-1")
                .unwrap()
                .is_some_and(|message| message.folder_id == sent)
        );
    }
}
