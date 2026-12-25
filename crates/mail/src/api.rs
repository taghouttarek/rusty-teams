//! What sync needs from Graph, as a trait so tests can script the answers.

use std::future::Future;
use std::sync::Arc;
use std::time::Duration;

use chrono::{DateTime, Utc};
use graph::{
    DraftContent, Graph, MailAttachment, MailBody, MailDeltaPage, MailDraft, MailFolder,
    MailMessage, MailUpdate, MessageState, ReplyKind, WellKnownFolder,
};
use tokio::sync::Semaphore;

/// Outlook's hits asked for per search; the list shows local ones first.
const SEARCH_TOP: usize = 25;

/// Mail requests at a time. Graph allows 4 per mailbox, and calendar calls share them.
pub const MAX_MAIL_REQUESTS: usize = 3;

#[derive(Debug, Clone, PartialEq, Eq, thiserror::Error)]
pub enum ApiError {
    /// HTTP 410: the delta link expired. The folder syncs again from scratch.
    #[error("delta link expired")]
    Gone,
    /// HTTP 429 or 503 after the session's own retries.
    #[error("throttled")]
    Throttled { retry_after: Option<Duration> },
    /// No answer: no network, or the host did not respond. `maybe_sent` when a write may have
    /// reached Graph before the connection failed.
    #[error("offline")]
    Offline { maybe_sent: bool },
    /// The Teams session needs a sign-in, or has no token for mail.
    #[error("sign-in needed")]
    SignIn,
    /// Graph refused the request. Never retried.
    #[error("HTTP {status}")]
    Refused { status: u16 },
    #[error("unexpected answer")]
    Unexpected,
}

impl ApiError {
    pub fn transient(&self) -> bool {
        matches!(
            self,
            ApiError::Throttled { .. } | ApiError::Offline { .. } | ApiError::SignIn
        )
    }

    /// Only status codes and kinds: the answer text can carry mail data.
    pub fn from_graph(error: &graph::Error) -> Self {
        match error {
            graph::Error::Session(session) => match session {
                session::Error::Api { status, .. } => match *status {
                    0 => ApiError::Offline { maybe_sent: false },
                    // The session already renewed the token once: a 401 left is a sign-in.
                    401 => ApiError::SignIn,
                    410 => ApiError::Gone,
                    429 | 503 => ApiError::Throttled { retry_after: None },
                    status => ApiError::Refused { status },
                },
                session::Error::NoFreshToken { .. } | session::Error::LoginRequired(_) => {
                    ApiError::SignIn
                }
                session::Error::NoBrowser { .. } | session::Error::NoAppTab => {
                    ApiError::Offline { maybe_sent: false }
                }
                session::Error::Cdp(_) => ApiError::Offline { maybe_sent: false },
                session::Error::WriteInterrupted(_) => ApiError::Offline { maybe_sent: true },
            },
            _ => ApiError::Unexpected,
        }
    }
}

pub type ApiResult<T> = std::result::Result<T, ApiError>;

/// Graph's mail calls. Implemented by [`Graph`], and by scripted fakes in tests.
pub trait MailApi: Send + Sync + 'static {
    fn well_known_folders(
        &self,
    ) -> impl Future<Output = ApiResult<Vec<(WellKnownFolder, String)>>> + Send;
    fn folders(&self) -> impl Future<Output = ApiResult<Vec<MailFolder>>> + Send;
    fn delta_start(
        &self,
        folder_id: &str,
        since: DateTime<Utc>,
    ) -> impl Future<Output = ApiResult<MailDeltaPage>> + Send;
    fn delta_at(&self, link: &str) -> impl Future<Output = ApiResult<MailDeltaPage>> + Send;
    fn older(
        &self,
        folder_id: &str,
        before: DateTime<Utc>,
    ) -> impl Future<Output = ApiResult<Vec<MailMessage>>> + Send;
    fn body(&self, message_id: &str) -> impl Future<Output = ApiResult<MailBody>> + Send;
    fn update(
        &self,
        message_id: &str,
        update: MailUpdate,
    ) -> impl Future<Output = ApiResult<()>> + Send;
    fn move_to(
        &self,
        message_id: &str,
        folder_id: &str,
    ) -> impl Future<Output = ApiResult<()>> + Send;

    /// Read and flag state of the folder's newest messages, which delta misses when they
    /// change in Outlook. Fakes without it report nothing.
    fn states(
        &self,
        _folder_id: &str,
        _top: usize,
    ) -> impl Future<Output = ApiResult<Vec<MessageState>>> + Send {
        async { Ok(Vec::new()) }
    }
    /// Unread messages of a folder as Outlook counts them. Fakes without it report none.
    fn folder_unread(
        &self,
        _folder_id: &str,
    ) -> impl Future<Output = ApiResult<Option<u32>>> + Send {
        async { Ok(None) }
    }

    // Drafts and attachments. Fakes that only sync leave these out.

    /// Whether sending is granted; an error when it could not be told. Asks for a token;
    /// sends nothing.
    fn can_send(&self) -> impl Future<Output = ApiResult<bool>> + Send {
        async { Ok(false) }
    }
    /// My own addresses (mail and sign-in name), which reply all leaves out.
    fn my_addresses(&self) -> impl Future<Output = ApiResult<Vec<String>>> + Send {
        async { Ok(Vec::new()) }
    }
    fn reply_draft(
        &self,
        _message_id: &str,
        _kind: ReplyKind,
    ) -> impl Future<Output = ApiResult<MailDraft>> + Send {
        async { Err(ApiError::Unexpected) }
    }
    fn new_draft(
        &self,
        _content: &DraftContent,
    ) -> impl Future<Output = ApiResult<MailDraft>> + Send {
        async { Err(ApiError::Unexpected) }
    }
    fn save_draft(
        &self,
        _draft_id: &str,
        _content: &DraftContent,
    ) -> impl Future<Output = ApiResult<()>> + Send {
        async { Err(ApiError::Unexpected) }
    }
    fn send_draft(&self, _draft_id: &str) -> impl Future<Output = ApiResult<()>> + Send {
        async { Err(ApiError::Unexpected) }
    }
    /// Whether the message is still a draft; false once it was sent.
    fn is_draft(&self, _message_id: &str) -> impl Future<Output = ApiResult<bool>> + Send {
        async { Err(ApiError::Unexpected) }
    }
    fn attachments(
        &self,
        _message_id: &str,
    ) -> impl Future<Output = ApiResult<Vec<MailAttachment>>> + Send {
        async { Err(ApiError::Unexpected) }
    }
    /// Outlook's search, in one folder or the whole mailbox.
    fn search(
        &self,
        _folder_id: Option<&str>,
        _kql: &str,
    ) -> impl Future<Output = ApiResult<Vec<MailMessage>>> + Send {
        async { Err(ApiError::Unexpected) }
    }
    fn attachment_bytes(
        &self,
        _message_id: &str,
        _attachment_id: &str,
    ) -> impl Future<Output = ApiResult<Vec<u8>>> + Send {
        async { Err(ApiError::Unexpected) }
    }
    fn add_attachment(
        &self,
        _draft_id: &str,
        _file: &crate::drafts::DraftFile,
        _bytes: &[u8],
    ) -> impl Future<Output = ApiResult<MailAttachment>> + Send {
        async { Err(ApiError::Unexpected) }
    }
    fn remove_attachment(
        &self,
        _draft_id: &str,
        _attachment_id: &str,
    ) -> impl Future<Output = ApiResult<()>> + Send {
        async { Err(ApiError::Unexpected) }
    }
}

fn mapped<T>(result: graph::Result<T>) -> ApiResult<T> {
    result.map_err(|error| ApiError::from_graph(&error))
}

impl MailApi for Graph {
    async fn can_send(&self) -> ApiResult<bool> {
        mapped(self.can_send_mail().await)
    }

    async fn my_addresses(&self) -> ApiResult<Vec<String>> {
        let me = mapped(self.me().await)?;
        let mut addresses: Vec<String> = me.mail.into_iter().collect();
        if let Some(name) = me.user_principal_name
            && !addresses
                .iter()
                .any(|known| known.eq_ignore_ascii_case(&name))
        {
            addresses.push(name);
        }
        Ok(addresses)
    }

    async fn reply_draft(&self, message_id: &str, kind: ReplyKind) -> ApiResult<MailDraft> {
        mapped(self.create_reply_draft(message_id, kind).await)
    }

    async fn new_draft(&self, content: &DraftContent) -> ApiResult<MailDraft> {
        mapped(self.create_mail_draft(content).await)
    }

    async fn save_draft(&self, draft_id: &str, content: &DraftContent) -> ApiResult<()> {
        mapped(self.update_mail_draft(draft_id, content).await)
    }

    async fn send_draft(&self, draft_id: &str) -> ApiResult<()> {
        mapped(self.send_mail_draft(draft_id).await)
    }

    async fn is_draft(&self, message_id: &str) -> ApiResult<bool> {
        mapped(self.mail_is_draft(message_id).await)
    }

    async fn attachments(&self, message_id: &str) -> ApiResult<Vec<MailAttachment>> {
        mapped(self.mail_attachments(message_id).await)
    }

    async fn search(&self, folder_id: Option<&str>, kql: &str) -> ApiResult<Vec<MailMessage>> {
        mapped(self.search_mail(folder_id, kql, SEARCH_TOP).await)
    }

    async fn attachment_bytes(&self, message_id: &str, attachment_id: &str) -> ApiResult<Vec<u8>> {
        mapped(self.mail_attachment_bytes(message_id, attachment_id).await)
    }

    async fn add_attachment(
        &self,
        draft_id: &str,
        file: &crate::drafts::DraftFile,
        bytes: &[u8],
    ) -> ApiResult<MailAttachment> {
        mapped(
            self.add_mail_attachment(
                draft_id,
                &file.name,
                &file.content_type,
                bytes,
                file.content_id.as_deref(),
            )
            .await,
        )
    }

    async fn remove_attachment(&self, draft_id: &str, attachment_id: &str) -> ApiResult<()> {
        mapped(self.remove_mail_attachment(draft_id, attachment_id).await)
    }

    async fn well_known_folders(&self) -> ApiResult<Vec<(WellKnownFolder, String)>> {
        mapped(self.well_known_folder_ids().await)
    }

    async fn folders(&self) -> ApiResult<Vec<MailFolder>> {
        mapped(self.mail_folders().await)
    }

    async fn delta_start(&self, folder_id: &str, since: DateTime<Utc>) -> ApiResult<MailDeltaPage> {
        mapped(self.mail_delta_start(folder_id, since).await)
    }

    async fn delta_at(&self, link: &str) -> ApiResult<MailDeltaPage> {
        mapped(self.mail_delta_at(link).await)
    }

    async fn older(&self, folder_id: &str, before: DateTime<Utc>) -> ApiResult<Vec<MailMessage>> {
        mapped(self.mail_older(folder_id, before).await)
    }

    async fn states(&self, folder_id: &str, top: usize) -> ApiResult<Vec<MessageState>> {
        mapped(self.mail_states(folder_id, top).await)
    }

    async fn folder_unread(&self, folder_id: &str) -> ApiResult<Option<u32>> {
        mapped(self.mail_folder_unread(folder_id).await)
            .map(|count| Some(u32::try_from(count).unwrap_or(u32::MAX)))
    }

    async fn body(&self, message_id: &str) -> ApiResult<MailBody> {
        mapped(self.mail_body(message_id).await)
    }

    async fn update(&self, message_id: &str, update: MailUpdate) -> ApiResult<()> {
        mapped(self.update_mail(message_id, update).await)
    }

    async fn move_to(&self, message_id: &str, folder_id: &str) -> ApiResult<()> {
        mapped(self.move_mail(message_id, folder_id).await)
    }
}

/// At most [`MAX_MAIL_REQUESTS`] calls of the inner API at a time, over all clones.
pub struct Limited<A> {
    inner: Arc<A>,
    permits: Arc<Semaphore>,
    /// Throttled: no mail request leaves before this.
    paused_until: Arc<std::sync::Mutex<Option<std::time::Instant>>>,
}

/// The pause after a throttled answer that named no wait. The session has already retried a
/// 429 with its `Retry-After` up to three times by then.
pub const THROTTLE_PAUSE: Duration = Duration::from_secs(60);

impl<A> Clone for Limited<A> {
    fn clone(&self) -> Self {
        Limited {
            inner: self.inner.clone(),
            permits: self.permits.clone(),
            paused_until: self.paused_until.clone(),
        }
    }
}

impl<A: MailApi> Limited<A> {
    pub fn new(inner: A) -> Self {
        Limited {
            inner: Arc::new(inner),
            permits: Arc::new(Semaphore::new(MAX_MAIL_REQUESTS)),
            paused_until: Arc::default(),
        }
    }

    pub fn inner(&self) -> &A {
        &self.inner
    }

    async fn run<T, F: Future<Output = ApiResult<T>>>(
        &self,
        call: impl FnOnce(Arc<A>) -> F,
    ) -> ApiResult<T> {
        let _permit = self
            .permits
            .acquire()
            .await
            .map_err(|_| ApiError::Unexpected)?;
        let now = std::time::Instant::now();
        let paused = *self
            .paused_until
            .lock()
            .unwrap_or_else(|poison| poison.into_inner());
        if let Some(until) = paused.filter(|until| *until > now) {
            return Err(ApiError::Throttled {
                retry_after: Some(until - now),
            });
        }
        let answer = call(self.inner.clone()).await;
        if let Err(ApiError::Throttled { retry_after }) = &answer {
            let until = std::time::Instant::now() + retry_after.unwrap_or(THROTTLE_PAUSE);
            log::info!("mail: throttled, pausing mail requests");
            *self
                .paused_until
                .lock()
                .unwrap_or_else(|poison| poison.into_inner()) = Some(until);
        }
        answer
    }
}

impl<A: MailApi> MailApi for Limited<A> {
    async fn well_known_folders(&self) -> ApiResult<Vec<(WellKnownFolder, String)>> {
        self.run(|api| async move { api.well_known_folders().await })
            .await
    }

    async fn folders(&self) -> ApiResult<Vec<MailFolder>> {
        self.run(|api| async move { api.folders().await }).await
    }

    async fn delta_start(&self, folder_id: &str, since: DateTime<Utc>) -> ApiResult<MailDeltaPage> {
        self.run(|api| async move { api.delta_start(folder_id, since).await })
            .await
    }

    async fn delta_at(&self, link: &str) -> ApiResult<MailDeltaPage> {
        self.run(|api| async move { api.delta_at(link).await })
            .await
    }

    async fn older(&self, folder_id: &str, before: DateTime<Utc>) -> ApiResult<Vec<MailMessage>> {
        self.run(|api| async move { api.older(folder_id, before).await })
            .await
    }

    async fn states(&self, folder_id: &str, top: usize) -> ApiResult<Vec<MessageState>> {
        self.run(|api| async move { api.states(folder_id, top).await })
            .await
    }

    async fn folder_unread(&self, folder_id: &str) -> ApiResult<Option<u32>> {
        self.run(|api| async move { api.folder_unread(folder_id).await })
            .await
    }

    async fn body(&self, message_id: &str) -> ApiResult<MailBody> {
        self.run(|api| async move { api.body(message_id).await })
            .await
    }

    async fn update(&self, message_id: &str, update: MailUpdate) -> ApiResult<()> {
        self.run(|api| async move { api.update(message_id, update).await })
            .await
    }

    async fn move_to(&self, message_id: &str, folder_id: &str) -> ApiResult<()> {
        self.run(|api| async move { api.move_to(message_id, folder_id).await })
            .await
    }

    async fn can_send(&self) -> ApiResult<bool> {
        self.run(|api| async move { api.can_send().await }).await
    }

    async fn my_addresses(&self) -> ApiResult<Vec<String>> {
        self.run(|api| async move { api.my_addresses().await })
            .await
    }

    async fn reply_draft(&self, message_id: &str, kind: ReplyKind) -> ApiResult<MailDraft> {
        self.run(|api| async move { api.reply_draft(message_id, kind).await })
            .await
    }

    async fn new_draft(&self, content: &DraftContent) -> ApiResult<MailDraft> {
        self.run(|api| async move { api.new_draft(content).await })
            .await
    }

    async fn save_draft(&self, draft_id: &str, content: &DraftContent) -> ApiResult<()> {
        self.run(|api| async move { api.save_draft(draft_id, content).await })
            .await
    }

    async fn send_draft(&self, draft_id: &str) -> ApiResult<()> {
        self.run(|api| async move { api.send_draft(draft_id).await })
            .await
    }

    async fn is_draft(&self, message_id: &str) -> ApiResult<bool> {
        self.run(|api| async move { api.is_draft(message_id).await })
            .await
    }

    async fn attachments(&self, message_id: &str) -> ApiResult<Vec<MailAttachment>> {
        self.run(|api| async move { api.attachments(message_id).await })
            .await
    }

    async fn search(&self, folder_id: Option<&str>, kql: &str) -> ApiResult<Vec<MailMessage>> {
        self.run(|api| async move { api.search(folder_id, kql).await })
            .await
    }

    async fn attachment_bytes(&self, message_id: &str, attachment_id: &str) -> ApiResult<Vec<u8>> {
        self.run(|api| async move { api.attachment_bytes(message_id, attachment_id).await })
            .await
    }

    async fn add_attachment(
        &self,
        draft_id: &str,
        file: &crate::drafts::DraftFile,
        bytes: &[u8],
    ) -> ApiResult<MailAttachment> {
        self.run(|api| async move { api.add_attachment(draft_id, file, bytes).await })
            .await
    }

    async fn remove_attachment(&self, draft_id: &str, attachment_id: &str) -> ApiResult<()> {
        self.run(|api| async move { api.remove_attachment(draft_id, attachment_id).await })
            .await
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn graph_errors_map_to_kinds_without_text() {
        let api = |status| {
            graph::Error::Session(session::Error::api(
                status,
                "https://graph.microsoft.com/v1.0/me/messages",
                serde_json::json!({ "error": { "message": "someone@example.com" } }),
            ))
        };
        assert_eq!(ApiError::from_graph(&api(410)), ApiError::Gone);
        assert_eq!(
            ApiError::from_graph(&api(0)),
            ApiError::Offline { maybe_sent: false }
        );
        assert!(ApiError::from_graph(&api(429)).transient());
        assert_eq!(
            ApiError::from_graph(&api(404)),
            ApiError::Refused { status: 404 }
        );
        let interrupted = graph::Error::Session(session::Error::WriteInterrupted("tab".into()));
        assert_eq!(
            ApiError::from_graph(&interrupted),
            ApiError::Offline { maybe_sent: true }
        );
    }
}
