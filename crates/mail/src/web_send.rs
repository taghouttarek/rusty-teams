//! Sending for accounts without `Mail.Send`: Outlook's own page sends the draft Outlook holds.
//! The app hands the page in as a [`WebSender`]; whether the mail left is read from Graph, not
//! from the page.

use std::future::Future;
use std::pin::Pin;
use std::time::Duration;

use crate::api::{ApiError, MailApi};

pub type WebFuture<'a, T> = Pin<Box<dyn Future<Output = T> + Send + 'a>>;

/// Outlook's own undo send holds a mail for up to 10 seconds; slow answers come on top.
const CONFIRM_TIMEOUT: Duration = Duration::from_secs(45);
const CONFIRM_POLL: Duration = Duration::from_millis(1500);

/// What Outlook's page must show before Send is pressed.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct WebDraft {
    pub server_id: String,
    pub subject: String,
    pub has_text: bool,
}

/// Send was not pressed, so nothing went out.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum NotPressed {
    SignIn,
    Page,
}

pub trait WebSender: Send + Sync {
    /// Presses Send on the draft's page, once. `Ok` when it was pressed or may have been.
    fn press_send(
        &self,
        draft: WebDraft,
    ) -> WebFuture<'_, Result<Box<dyn PressedPage>, NotPressed>>;
}

/// The page after Send was pressed. It stays open until the mail left.
pub trait PressedPage: Send + Sync {
    /// The page still shows the draft, with a question instead of sending it.
    fn asking(&self) -> WebFuture<'_, bool>;
    fn close(self: Box<Self>) -> WebFuture<'static, ()>;
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Pressed {
    Left,
    /// Outlook's page asked something and still holds the draft.
    Held,
    Unknown,
}

/// Waits until Outlook says the draft left, the page asks something, or the time is up.
pub(crate) async fn confirm<A: MailApi>(
    api: &A,
    server_id: &str,
    page: Box<dyn PressedPage>,
) -> Pressed {
    let deadline = tokio::time::Instant::now() + CONFIRM_TIMEOUT;
    let mut asked_before = false;
    let mut held = false;
    while tokio::time::Instant::now() < deadline {
        if left(api, server_id).await == Some(true) {
            page.close().await;
            return Pressed::Left;
        }
        // Twice in a row: the page shows a passing dialog while it sends.
        let asking = page.asking().await;
        if asking && asked_before {
            held = true;
            break;
        }
        asked_before = asking;
        tokio::time::sleep(CONFIRM_POLL).await;
    }
    page.close().await;
    // The page is gone and cannot send any more: this look settles it.
    match left(api, server_id).await {
        Some(true) => Pressed::Left,
        Some(false) if held => Pressed::Held,
        _ => Pressed::Unknown,
    }
}

/// Whether the draft is one no longer. `None` when Outlook did not say.
async fn left<A: MailApi>(api: &A, server_id: &str) -> Option<bool> {
    match api.is_draft(server_id).await {
        Ok(draft) => Some(!draft),
        // Sent without a copy kept in Sent Items.
        Err(ApiError::Refused { status: 404 }) => Some(true),
        Err(_) => None,
    }
}
