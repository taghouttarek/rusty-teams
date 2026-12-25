//! Fork only (docs/fork-mail.md): sends a draft Outlook already holds, from Outlook's own page
//! in the hidden signed-in browser. For accounts whose Teams token has no `Mail.Send`.
//!
//! The draft opens by its id in a tab of its own, which [`Browser::tabs`] leaves out: its
//! sign-in redirects are not the app's sign-in. Send is pressed once, only on the page that
//! shows that draft. What came of it is for the caller to ask Outlook; the page stays open
//! until then, as Outlook may hold a mail back for its own undo send.

use std::time::Duration;

use serde::Deserialize;
use serde_json::{Value, json};
use tokio::sync::OwnedMutexGuard;

use crate::browser::Browser;
use crate::devtools::Devtools;
use crate::error::BrowserError;

/// Outlook's page and its silent sign-in take this long at most.
const READY_TIMEOUT: Duration = Duration::from_secs(45);
const READY_POLL: Duration = Duration::from_millis(700);
const CALL_TIMEOUT: Duration = Duration::from_secs(10);

/// What the page must show before Send is pressed.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct OutlookDraft {
    /// Graph's immutable id.
    pub id: String,
    pub subject: String,
    /// The draft has text, so an editor that is still empty has not loaded it.
    pub has_text: bool,
}

/// Send was not pressed: nothing went out.
#[derive(Debug, thiserror::Error)]
pub enum NotPressed {
    #[error("Outlook's page asks for a sign-in")]
    SignIn,
    #[error("Outlook's page did not show the draft ready to send ({0})")]
    Page(&'static str),
    #[error(transparent)]
    Browser(#[from] BrowserError),
}

#[derive(Debug, Default, Clone, PartialEq, Eq, Deserialize)]
#[serde(default)]
struct Seen {
    login: bool,
    outlook: bool,
    draft: bool,
    subject: bool,
    body: usize,
    send: usize,
    asking: bool,
    pressed: bool,
}

/// The page of a pressed Send. Dropping it closes the tab.
pub struct PressedSend {
    tab: SendTab,
    draft: OutlookDraft,
}

impl PressedSend {
    /// Outlook asks something instead of sending (a missing subject, a forgotten file).
    pub async fn asking(&self) -> bool {
        self.tab
            .evaluate(&script(&self.draft, false))
            .await
            .is_ok_and(|seen| seen.draft && seen.subject && seen.asking)
    }

    pub async fn close(mut self) {
        self.tab.close().await;
    }
}

struct SendTab {
    browser: Browser,
    devtools: Devtools,
    id: Option<String>,
    _one_at_a_time: OwnedMutexGuard<()>,
}

impl SendTab {
    async fn call(&self, method: &str, params: Value) -> Result<Value, BrowserError> {
        let id = self.id.as_deref().unwrap_or_default();
        self.devtools
            .page_call(id, method, params, CALL_TIMEOUT)
            .await
    }

    async fn evaluate(&self, expression: &str) -> Result<Seen, BrowserError> {
        let answer = self
            .call(
                "Runtime.evaluate",
                json!({ "expression": expression, "returnByValue": true }),
            )
            .await?;
        let value = answer.pointer("/result/value").cloned().unwrap_or_default();
        serde_json::from_value(value).map_err(|error| BrowserError::Parse(error.to_string()))
    }

    async fn close(&mut self) {
        if let Some(id) = self.id.take() {
            let _ = self.devtools.close_tab(&id).await;
            self.browser.set_send_tab(None);
        }
    }
}

impl Drop for SendTab {
    fn drop(&mut self) {
        let Some(id) = self.id.take() else {
            return;
        };
        let (browser, devtools) = (self.browser.clone(), self.devtools.clone());
        if let Ok(runtime) = tokio::runtime::Handle::try_current() {
            runtime.spawn(async move {
                let _ = devtools.close_tab(&id).await;
                browser.forget_send_tab(&id);
            });
        } else {
            browser.forget_send_tab(&id);
        }
    }
}

impl Browser {
    /// Whether [`Browser::press_outlook_send`] works here: Chromium on a work account, not
    /// behind the MCAS proxy, whose Outlook lives on another host.
    pub fn sends_from_outlook(&self) -> bool {
        self.bidi().is_none() && self.has_teams() && !self.behind_mcas()
    }

    /// Opens `draft` on Outlook's page and presses Send, once. `Ok` says that it was pressed or
    /// may have been: the caller asks Outlook whether the mail left. Never call it again for
    /// a draft it returned `Ok` for.
    pub async fn press_outlook_send(&self, draft: OutlookDraft) -> Result<PressedSend, NotPressed> {
        if !self.sends_from_outlook() || self.is_visible_managed() {
            return Err(NotPressed::Page("no hidden browser for it"));
        }
        let one_at_a_time = self.send_lock().lock_owned().await;
        self.wake_from_sleep(true).await?;
        let devtools = self
            .devtools()
            .ok_or_else(|| BrowserError::NoBrowser("the browser is not running".into()))?;
        let id = devtools.open_blank_tab(CALL_TIMEOUT).await?;
        self.set_send_tab(Some(id.clone()));
        let tab = SendTab {
            browser: self.clone(),
            devtools,
            id: Some(id),
            _one_at_a_time: one_at_a_time,
        };
        tab.call("Page.navigate", json!({ "url": draft_url(&draft.id) }))
            .await?;
        wait_until_ready(&tab, &draft).await?;
        match tab.evaluate(&script(&draft, true)).await {
            Ok(seen) if !seen.pressed => return Err(NotPressed::Page("it changed")),
            Ok(_) => {}
            // The answer was lost, the press may not be.
            Err(error) => log::warn!("mail: no answer to pressing Send: {error}"),
        }
        Ok(PressedSend { tab, draft })
    }
}

async fn wait_until_ready(tab: &SendTab, draft: &OutlookDraft) -> Result<(), NotPressed> {
    let deadline = tokio::time::Instant::now() + READY_TIMEOUT;
    let look = script(draft, false);
    let mut before: Option<Seen> = None;
    loop {
        // An error is a page between two navigations.
        let seen = tab.evaluate(&look).await.ok();
        if let Some(seen) = &seen
            && ready(seen, draft)
            && before.as_ref() == Some(seen)
        {
            return Ok(());
        }
        if tokio::time::Instant::now() >= deadline {
            return Err(not_ready(seen.as_ref()));
        }
        before = seen;
        tokio::time::sleep(READY_POLL).await;
    }
}

fn ready(seen: &Seen, draft: &OutlookDraft) -> bool {
    seen.outlook
        && seen.draft
        && seen.subject
        && seen.send == 1
        && !seen.asking
        && (seen.body > 0 || !draft.has_text)
}

fn not_ready(seen: Option<&Seen>) -> NotPressed {
    match seen {
        Some(seen) if seen.login => NotPressed::SignIn,
        None => NotPressed::Page("no answer"),
        Some(seen) if !seen.outlook => NotPressed::Page("not on Outlook"),
        Some(seen) if !seen.draft => NotPressed::Page("another page"),
        Some(seen) if !seen.subject => NotPressed::Page("no matching subject"),
        Some(seen) if seen.asking => NotPressed::Page("a question is open"),
        Some(seen) if seen.send != 1 => NotPressed::Page("no Send button"),
        Some(_) => NotPressed::Page("the text did not load"),
    }
}

/// Graph writes ids in the URL-safe alphabet, Outlook's page in the standard one.
fn page_id(id: &str) -> String {
    id.replace('-', "/").replace('_', "+")
}

fn draft_url(id: &str) -> String {
    let id: String = url::form_urlencoded::byte_serialize(page_id(id).as_bytes()).collect();
    format!("https://outlook.cloud.microsoft/mail/deeplink/compose/{id}")
}

/// Looks at the page, and with `press` clicks Send in the same step when everything still
/// matches. It goes by structure, not by words: Outlook's page is in the user's language.
fn script(draft: &OutlookDraft, press: bool) -> String {
    let want = json!({
        "id": page_id(&draft.id),
        "subject": draft.subject,
        "text": draft.has_text,
        "press": press,
    });
    format!("({LOOK})({want})")
}

const LOOK: &str = r#"(want) => {
  const flat = (text) => (text || '').replace(/[\p{Cf}\p{Co}\s]+/gu, ' ').trim();
  const shown = (element) => element.getClientRects().length > 0;
  const all = (selector) => [...document.querySelectorAll(selector)].filter(shown);
  const host = location.hostname;
  let path = '';
  try { path = decodeURIComponent(location.pathname); } catch {}
  const subjects = all('input[id$="_SUBJECT"]');
  const bodies = all('div[role="textbox"][contenteditable="true"]');
  const sends = all('button[id^="splitButton-"][id$="primaryActionButton"]')
    .filter((button) => !button.disabled && button.getAttribute('aria-disabled') !== 'true');
  const seen = {
    login: /^login\./.test(host),
    outlook: location.protocol === 'https:'
      && (host === 'outlook.cloud.microsoft' || host === 'outlook.office.com'),
    draft: path === '/mail/deeplink/compose/' + want.id,
    subject: subjects.length === 1 && flat(subjects[0].value) === flat(want.subject),
    body: bodies.length === 1 ? flat(bodies[0].innerText).length : 0,
    send: sends.length,
    asking: all('[role="dialog"], [role="alertdialog"]').some((dialog) => flat(dialog.innerText)),
    pressed: false,
  };
  if (want.press && seen.outlook && seen.draft && seen.subject && seen.send === 1
      && !seen.asking && (seen.body > 0 || !want.text)) {
    sends[0].click();
    seen.pressed = true;
  }
  return seen;
}"#;

#[cfg(test)]
mod tests {
    use super::*;

    fn draft() -> OutlookDraft {
        OutlookDraft {
            id: "AAk-b_c=".into(),
            subject: "Plan \"B\"".into(),
            has_text: true,
        }
    }

    fn loaded() -> Seen {
        Seen {
            outlook: true,
            draft: true,
            subject: true,
            body: 12,
            send: 1,
            ..Seen::default()
        }
    }

    #[test]
    fn the_id_opens_in_the_alphabet_of_outlooks_page() {
        assert_eq!(
            draft_url("AAk-b_c="),
            "https://outlook.cloud.microsoft/mail/deeplink/compose/AAk%2Fb%2Bc%3D"
        );
    }

    #[test]
    fn send_waits_for_the_right_draft_with_its_text() {
        assert!(ready(&loaded(), &draft()));
        for change in [
            (|seen: &mut Seen| seen.outlook = false) as fn(&mut Seen),
            |seen| seen.draft = false,
            |seen| seen.subject = false,
            |seen| seen.body = 0,
            |seen| seen.send = 0,
            |seen| seen.send = 2,
            |seen| seen.asking = true,
        ] {
            let mut seen = loaded();
            change(&mut seen);
            assert!(!ready(&seen, &draft()), "{seen:?}");
        }
        let empty = OutlookDraft {
            has_text: false,
            ..draft()
        };
        assert!(ready(
            &Seen {
                body: 0,
                ..loaded()
            },
            &empty
        ));
    }

    #[test]
    fn a_page_left_on_the_sign_in_says_so() {
        let seen = Seen {
            login: true,
            ..Seen::default()
        };
        assert!(matches!(not_ready(Some(&seen)), NotPressed::SignIn));
        assert!(matches!(not_ready(None), NotPressed::Page("no answer")));
    }

    #[test]
    fn the_subject_reaches_the_page_as_data() {
        let script = script(&draft(), true);
        assert!(script.contains(r#""subject":"Plan \"B\"""#));
        assert!(script.contains(r#""press":true"#));
    }
}
