//! Fork only (docs/fork-mail.md): hands Mail the hidden browser's Outlook page to send from.

use std::sync::Arc;

use browser::{Browser, OutlookDraft, SendPage};
use mail::{DraftPage, NotPressed, WebDraft, WebFuture, WebSender};

struct OutlookPage(Browser);

struct Page(SendPage);

pub(crate) fn sender(browser: Browser) -> Option<Arc<dyn WebSender>> {
    browser
        .sends_from_outlook()
        .then(|| Arc::new(OutlookPage(browser)) as Arc<dyn WebSender>)
}

fn not_pressed(error: browser::NotPressed) -> NotPressed {
    log::warn!("mail: Outlook's page did not send: {error}");
    match error {
        browser::NotPressed::SignIn => NotPressed::SignIn,
        _ => NotPressed::Page,
    }
}

impl WebSender for OutlookPage {
    fn open(&self, draft: WebDraft) -> WebFuture<'_, Result<Box<dyn DraftPage>, NotPressed>> {
        Box::pin(async move {
            let draft = OutlookDraft {
                id: draft.server_id,
                subject: draft.subject,
                text: draft.text,
                quote: draft.quote,
                picture: draft.picture,
            };
            let page = self.0.open_outlook_draft(draft).await;
            page.map(|page| Box::new(Page(page)) as Box<dyn DraftPage>)
                .map_err(not_pressed)
        })
    }
}

impl DraftPage for Page {
    fn press(&self) -> WebFuture<'_, Result<(), NotPressed>> {
        Box::pin(async { self.0.press().await.map_err(not_pressed) })
    }

    fn asking(&self) -> WebFuture<'_, bool> {
        Box::pin(self.0.asking())
    }

    fn close(self: Box<Self>) -> WebFuture<'static, ()> {
        Box::pin(self.0.close())
    }
}
