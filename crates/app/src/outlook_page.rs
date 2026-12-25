//! Fork only (docs/fork-mail.md): hands Mail the hidden browser's Outlook page to send from.

use std::sync::Arc;

use browser::{Browser, OutlookDraft};
use mail::{NotPressed, PressedPage, WebDraft, WebFuture, WebSender};

struct OutlookPage(Browser);

struct Pressed(browser::PressedSend);

pub(crate) fn sender(browser: Browser) -> Option<Arc<dyn WebSender>> {
    browser
        .sends_from_outlook()
        .then(|| Arc::new(OutlookPage(browser)) as Arc<dyn WebSender>)
}

impl WebSender for OutlookPage {
    fn press_send(
        &self,
        draft: WebDraft,
    ) -> WebFuture<'_, Result<Box<dyn PressedPage>, NotPressed>> {
        Box::pin(async move {
            let draft = OutlookDraft {
                id: draft.server_id,
                subject: draft.subject,
                has_text: draft.has_text,
            };
            match self.0.press_outlook_send(draft).await {
                Ok(page) => Ok(Box::new(Pressed(page)) as Box<dyn PressedPage>),
                Err(error) => {
                    log::warn!("mail: Outlook's page did not send: {error}");
                    Err(match error {
                        browser::NotPressed::SignIn => NotPressed::SignIn,
                        _ => NotPressed::Page,
                    })
                }
            }
        })
    }
}

impl PressedPage for Pressed {
    fn asking(&self) -> WebFuture<'_, bool> {
        Box::pin(self.0.asking())
    }

    fn close(self: Box<Self>) -> WebFuture<'static, ()> {
        Box::pin(self.0.close())
    }
}
