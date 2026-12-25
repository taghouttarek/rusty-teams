//! Sending for accounts without `Mail.Send`: Outlook's own page sends the draft Outlook holds.
//! The app hands the page in as a [`WebSender`]; whether the mail left is read from Graph, not
//! from the page.

use std::future::Future;
use std::pin::Pin;
use std::time::Duration;

use crate::api::{ApiError, MailApi};
use crate::compose::outgoing_html;
use crate::drafts::LocalDraft;

pub type WebFuture<'a, T> = Pin<Box<dyn Future<Output = T> + Send + 'a>>;

/// Outlook's own undo send holds a mail for up to 10 seconds; slow answers come on top.
const CONFIRM_TIMEOUT: Duration = Duration::from_secs(45);
const CONFIRM_POLL: Duration = Duration::from_millis(1500);
/// Looks at the draft after a page with a question closed: a send already on its way shows.
const HELD_LOOKS: u32 = 6;

/// What Outlook's page must show before Send is pressed.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct WebDraft {
    pub server_id: String,
    pub subject: String,
    /// The letters and digits of the text and the signature, in order.
    pub text: String,
    /// The mail quoted below them has text too.
    pub quote: bool,
    /// There is no text at all, only pictures.
    pub picture: bool,
}

impl WebDraft {
    pub(crate) fn new(server_id: String, draft: &LocalDraft, signature: Option<&str>) -> Self {
        let written = outgoing_html(&draft.body_html, signature, None);
        let quoted = draft.quoted_html.as_deref().unwrap_or_default();
        let text = letters(&written);
        let quote = !letters(quoted).is_empty();
        WebDraft {
            server_id,
            subject: draft.subject.clone(),
            picture: text.is_empty()
                && !quote
                && (written.contains("<img") || quoted.contains("<img")),
            text,
            quote,
        }
    }
}

/// The letters and digits a reader sees: spacing and punctuation change on the way through
/// Outlook's editor.
fn letters(html: &str) -> String {
    let html = scraper::Html::parse_fragment(html);
    html.root_element()
        .descendants()
        .filter(|node| {
            !node
                .parent()
                .and_then(|parent| parent.value().as_element())
                .is_some_and(|element| matches!(element.name(), "style" | "script" | "title"))
        })
        .filter_map(|node| node.value().as_text())
        .flat_map(|text| text.chars())
        .filter(|character| character.is_alphanumeric())
        .collect()
}

/// Send was not pressed, so nothing went out.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum NotPressed {
    SignIn,
    Page,
}

pub trait WebSender: Send + Sync {
    /// Opens the draft on Outlook's page and waits until it is ready to send.
    fn open(&self, draft: WebDraft) -> WebFuture<'_, Result<Box<dyn DraftPage>, NotPressed>>;
}

/// Outlook's page with the draft. It stays open until the mail left.
pub trait DraftPage: Send + Sync {
    /// Presses Send, once. `Ok` when it was pressed or may have been.
    fn press(&self) -> WebFuture<'_, Result<(), NotPressed>>;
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
    page: Box<dyn DraftPage>,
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
    // A request the page made before it closed may still arrive.
    let looks = if held { HELD_LOOKS } else { 1 };
    let mut draft_throughout = held;
    for look in 0..looks {
        if look > 0 {
            tokio::time::sleep(CONFIRM_POLL).await;
        }
        match left(api, server_id).await {
            Some(true) => return Pressed::Left,
            Some(false) => {}
            None => draft_throughout = false,
        }
    }
    if draft_throughout {
        Pressed::Held
    } else {
        Pressed::Unknown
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

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn the_page_must_show_what_was_written_and_the_quote() {
        let mut draft = LocalDraft::new(
            "local-1".into(),
            crate::compose::ComposeKind::Forward,
            chrono::Utc::now(),
        );
        draft.body_html = "<p>Café &amp; <b>2</b> plans</p>".into();
        draft.quoted_html = Some("<style>p{color:red}</style><p>Old</p>".into());
        let page = WebDraft::new("s".into(), &draft, Some("Dana"));
        assert_eq!(page.text, "Café2plansDana");
        assert!(page.quote && !page.picture);

        draft.body_html = String::new();
        let page = WebDraft::new("s".into(), &draft, None);
        assert!(
            page.text.is_empty() && page.quote,
            "only the mail forwarded"
        );

        draft.quoted_html = Some("<style>p{}</style><img src=\"cid:1\">".into());
        let page = WebDraft::new("s".into(), &draft, None);
        assert!(!page.quote && page.picture);
    }
}
