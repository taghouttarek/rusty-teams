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
const OUTLOOK: &str = "https://outlook.cloud.microsoft";

/// What the page must show before Send is pressed.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct OutlookDraft {
    /// Graph's immutable id.
    pub id: String,
    pub subject: String,
    /// The letters and digits of the text written, in order: the page must show the version
    /// just saved.
    pub text: String,
    /// More text follows it: the mail quoted.
    pub quote: bool,
    /// There is no text at all, only pictures.
    pub picture: bool,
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
    body: bool,
    length: usize,
    send: usize,
    asking: bool,
    pressed: bool,
}

/// Outlook's page with the draft ready to send. Dropping it closes the tab.
pub struct SendPage {
    tab: SendTab,
    draft: OutlookDraft,
}

impl SendPage {
    /// Presses Send. `Ok` says that it was pressed or may have been: the caller asks Outlook
    /// whether the mail left, and never presses again for this draft.
    pub async fn press(&self) -> Result<(), NotPressed> {
        match self.tab.evaluate(&script(&self.draft, true)).await {
            Ok(seen) if !seen.pressed => return Err(NotPressed::Page("it changed")),
            Ok(_) => {}
            // The answer was lost, the press may not be.
            Err(error) => log::warn!("mail: no answer to pressing Send: {error}"),
        }
        Ok(())
    }

    /// Outlook asks something instead of sending (a missing subject, a forgotten file).
    pub async fn asking(&self) -> bool {
        self.tab
            .evaluate(&script(&self.draft, false))
            .await
            .is_ok_and(|seen| seen.draft && seen.subject && seen.asking)
    }

    pub async fn close(mut self) {
        if let Some(id) = self.tab.id.clone() {
            close_tab(&self.tab.browser, &self.tab.devtools, &id).await;
            self.tab.id = None;
        }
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
}

impl Drop for SendTab {
    fn drop(&mut self) {
        let Some(id) = self.id.take() else {
            return;
        };
        let (browser, devtools) = (self.browser.clone(), self.devtools.clone());
        if let Ok(runtime) = tokio::runtime::Handle::try_current() {
            runtime.spawn(async move { close_tab(&browser, &devtools, &id).await });
        } else {
            browser.forget_send_tab(&id);
        }
    }
}

/// Closes the tab, then shows its id to the app again. A tab that stays open in a running
/// browser stays hidden too: its sign-in page would read as the app's.
async fn close_tab(browser: &Browser, devtools: &Devtools, id: &str) {
    if devtools.close_tab(id).await.is_ok()
        || devtools.close_tab(id).await.is_ok()
        || !devtools.answers().await
    {
        browser.forget_send_tab(id);
    } else {
        log::warn!("mail: the tab a mail was sent from did not close");
    }
}

impl Browser {
    /// Whether [`Browser::open_outlook_draft`] works here: Chromium on a work account, not
    /// behind the MCAS proxy, whose Outlook lives on another host.
    pub fn sends_from_outlook(&self) -> bool {
        self.bidi().is_none() && self.has_teams() && !self.behind_mcas()
    }

    /// Opens `draft` on Outlook's page and waits until it is ready to send. One at a time.
    pub async fn open_outlook_draft(&self, draft: OutlookDraft) -> Result<SendPage, NotPressed> {
        let one_at_a_time = self.send_lock().lock_owned().await;
        if self.is_asleep() {
            self.wake_from_sleep(true).await?;
        }
        let (devtools, id) = self.open_send_tab().await?;
        let tab = SendTab {
            browser: self.clone(),
            devtools,
            id: Some(id),
            _one_at_a_time: one_at_a_time,
        };
        // Outlook keeps mail on the device: without its copies the page shows the version just
        // saved. Its sign-in lives elsewhere (local storage, cookies) and stays.
        tab.call(
            "Storage.clearDataForOrigin",
            json!({
                "origin": OUTLOOK,
                "storageTypes": "indexeddb,service_workers,cache_storage",
            }),
        )
        .await?;
        // Answers only once the page starts to load, which a sign-in can hold up: the wait
        // below decides.
        if let Err(error) = tab
            .call("Page.navigate", json!({ "url": draft_url(&draft.id) }))
            .await
        {
            log::info!("mail: Outlook's page is slow to open: {error}");
        }
        wait_until_ready(&tab, &draft).await?;
        Ok(SendPage { tab, draft })
    }

    /// A blank tab the rest of the app does not see. Under the lock that launches, stops and
    /// sleeps the browser, so it never lands in a sign-in window.
    async fn open_send_tab(&self) -> Result<(Devtools, String), NotPressed> {
        let _guard = self.operation().lock().await;
        if !self.sends_from_outlook() || self.is_visible_managed() || !self.is_wanted() {
            return Err(NotPressed::Page("no hidden browser for it"));
        }
        let devtools = self
            .devtools()
            .ok_or_else(|| BrowserError::NoBrowser("the browser is not running".into()))?;
        let id = devtools.open_blank_tab(CALL_TIMEOUT).await?;
        self.set_send_tab(Some(id.clone()));
        Ok((devtools, id))
    }
}

async fn wait_until_ready(tab: &SendTab, draft: &OutlookDraft) -> Result<(), NotPressed> {
    let deadline = tokio::time::Instant::now() + READY_TIMEOUT;
    let look = script(draft, false);
    let mut before: Option<Seen> = None;
    loop {
        // An error is a page between two navigations, or a browser that went away.
        let seen = tab.evaluate(&look).await.ok();
        if seen.is_none() && !tab.devtools.answers().await {
            return Err(NotPressed::Page("the browser closed"));
        }
        if let Some(seen) = &seen
            && ready(seen)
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

fn ready(seen: &Seen) -> bool {
    seen.outlook && seen.draft && seen.subject && seen.body && seen.send == 1 && !seen.asking
}

fn not_ready(seen: Option<&Seen>) -> NotPressed {
    match seen {
        Some(seen) if seen.login => NotPressed::SignIn,
        None => NotPressed::Page("no answer"),
        Some(seen) if !seen.outlook => NotPressed::Page("not on Outlook"),
        Some(seen) if !seen.draft => NotPressed::Page("another page"),
        Some(seen) if !seen.subject => NotPressed::Page("no matching subject"),
        Some(seen) if !seen.body => NotPressed::Page("not the text saved"),
        Some(seen) if seen.asking => NotPressed::Page("a question is open"),
        Some(_) => NotPressed::Page("no Send button"),
    }
}

/// Graph writes ids in the URL-safe alphabet, Outlook's page in the standard one.
fn page_id(id: &str) -> String {
    id.replace('-', "/").replace('_', "+")
}

fn draft_url(id: &str) -> String {
    let id: String = url::form_urlencoded::byte_serialize(page_id(id).as_bytes()).collect();
    format!("{OUTLOOK}/mail/deeplink/compose/{id}")
}

/// Looks at the page, and with `press` clicks Send in the same step when everything still
/// matches. It goes by structure, not by words: Outlook's page is in the user's language.
fn script(draft: &OutlookDraft, press: bool) -> String {
    let want = json!({
        "id": page_id(&draft.id),
        "subject": draft.subject,
        "text": draft.text,
        "quote": draft.quote,
        "picture": draft.picture,
        "press": press,
    });
    format!("({LOOK})({want})")
}

const LOOK: &str = r#"(want) => {
  const flat = (text) => (text || '').replace(/[\p{Cf}\p{Co}\s]+/gu, ' ').trim();
  const shown = (element) => element.getClientRects().length > 0;
  const all = (selector) => [...document.querySelectorAll(selector)].filter(shown);
  const letters = (body) => {
    const copy = body.cloneNode(true);
    copy.querySelectorAll('style, script').forEach((element) => element.remove());
    return copy.textContent.replace(/[^\p{Alphabetic}\p{N}]+/gu, '');
  };
  const host = location.hostname;
  let path = '';
  try { path = decodeURIComponent(location.pathname); } catch {}
  const subjects = all('input[id$="_SUBJECT"]');
  const bodies = all('div[role="textbox"][contenteditable="true"]');
  const sends = all('button[id^="splitButton-"][id$="primaryActionButton"]')
    .filter((button) => !button.disabled && button.getAttribute('aria-disabled') !== 'true');
  const text = bodies.length === 1 ? letters(bodies[0]) : '';
  const seen = {
    login: /^login\./.test(host),
    outlook: location.protocol === 'https:'
      && (host === 'outlook.cloud.microsoft' || host === 'outlook.office.com'),
    draft: path === '/mail/deeplink/compose/' + want.id,
    subject: subjects.length === 1 && flat(subjects[0].value) === flat(want.subject),
    body: bodies.length === 1 && text.includes(want.text)
      && (!want.quote || text.length > want.text.length)
      && (!want.picture || bodies[0].querySelector('img') !== null),
    length: text.length,
    send: sends.length,
    asking: all('[role="dialog"], [role="alertdialog"]').some((dialog) => flat(dialog.innerText)),
    pressed: false,
  };
  if (want.press && seen.outlook && seen.draft && seen.subject && seen.body
      && seen.send === 1 && !seen.asking) {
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
            text: "Hello".into(),
            ..OutlookDraft::default()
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
        let loaded = Seen {
            outlook: true,
            draft: true,
            subject: true,
            body: true,
            length: 12,
            send: 1,
            ..Seen::default()
        };
        assert!(ready(&loaded));
        for change in [
            (|seen: &mut Seen| seen.outlook = false) as fn(&mut Seen),
            |seen| seen.draft = false,
            |seen| seen.subject = false,
            |seen| seen.body = false,
            |seen| seen.send = 0,
            |seen| seen.send = 2,
            |seen| seen.asking = true,
        ] {
            let mut seen = loaded.clone();
            change(&mut seen);
            assert!(!ready(&seen), "{seen:?}");
        }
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
