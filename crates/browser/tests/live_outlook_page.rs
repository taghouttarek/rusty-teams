//! Fork only (docs/fork-mail.md): sending from Outlook's page, on a real Chromium with a
//! throwaway profile and a made-up page under Outlook's host name. No account, no network:
//! `cargo test --workspace --test live_outlook_page -- --ignored --nocapture`. Needs
//! `python3` and `openssl`.
#![cfg(target_os = "linux")]

use std::path::Path;
use std::process::{Child, Command, Stdio};
use std::time::{Duration, Instant};

use browser::{Browser, Config, NotPressed, OutlookDraft};

/// The parts of Outlook's compose page the sender goes by. Send counts its presses in the
/// title, then the editor goes, or a question comes for the subject "ask".
const PAGE: &str = r#"<!doctype html><title>0</title><body><script>
setTimeout(() => {
  const subject = decodeURIComponent(location.pathname).split('=').pop();
  document.body.innerHTML = `
    <div id=editor><button id="splitButton-x__primaryActionButton" aria-label="Envoyer">Envoyer</button>
    <button id="splitButton-y__primaryActionButton" style="display:none">hidden</button>
    <input id="MSG_1_SUBJECT"><div role=textbox contenteditable=true style="min-height:9px"></div></div>`;
  document.querySelector('input').value = subject;
  setTimeout(() => document.querySelector('[role=textbox]').innerHTML = 'Hel<b>lo</b>!<hr>Quoted', 1200);
  document.querySelector('button').onclick = () => {
    document.title = String(Number(document.title) + 1);
    fetch('/pressed');
    if (subject === 'ask') {
      document.body.insertAdjacentHTML('beforeend', '<div role=alertdialog>Send anyway?</div>');
    } else {
      document.getElementById('editor').remove();
    }
  };
}, 800);
</script>"#;

const SERVER: &str = r#"
import http.server, ssl, sys
class Page(http.server.BaseHTTPRequestHandler):
    def do_GET(self):
        if self.path == '/pressed':
            open('pressed', 'a').write('x')
        body = open('page.html', 'rb').read()
        self.send_response(200)
        self.send_header('Content-Type', 'text/html; charset=utf-8')
        self.send_header('Content-Length', str(len(body)))
        self.end_headers()
        self.wfile.write(body)
    def log_message(self, *_): pass
server = http.server.ThreadingHTTPServer(('127.0.0.1', 0), Page)
tls = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
tls.load_cert_chain('cert.pem', 'key.pem')
server.socket = tls.wrap_socket(server.socket, server_side=True)
open('port.tmp', 'w').write(str(server.server_address[1]))
import os; os.rename('port.tmp', 'port')
server.serve_forever()
"#;

struct Stop(Vec<Child>, Vec<std::path::PathBuf>);

impl Drop for Stop {
    fn drop(&mut self) {
        for child in &mut self.0 {
            let _ = child.kill();
            let _ = child.wait();
        }
        std::thread::sleep(Duration::from_millis(500));
        for path in &self.1 {
            let _ = std::fs::remove_dir_all(path);
            let _ = std::fs::remove_file(path);
        }
    }
}

fn read_when_there(path: &Path) -> String {
    let end = Instant::now() + Duration::from_secs(20);
    loop {
        if let Ok(text) = std::fs::read_to_string(path) {
            return text;
        }
        assert!(Instant::now() < end, "no {}", path.display());
        std::thread::sleep(Duration::from_millis(100));
    }
}

fn draft(subject: &str) -> OutlookDraft {
    OutlookDraft {
        id: format!("AAk-b_c={subject}"),
        subject: subject.into(),
        text: "Hello".into(),
        quote: true,
        ..OutlookDraft::default()
    }
}

#[tokio::test(flavor = "multi_thread")]
#[ignore = "starts a real Chromium with a throwaway profile on a made-up page"]
async fn send_is_pressed_once_on_the_drafts_page() {
    let folder = tempfile::tempdir().unwrap();
    let at = folder.path();
    std::fs::write(at.join("page.html"), PAGE).unwrap();
    let made = Command::new("openssl")
        .args([
            "req", "-x509", "-newkey", "rsa:2048", "-nodes", "-days", "1",
        ])
        .args(["-subj", "/CN=outlook.cloud.microsoft"])
        .args(["-keyout", "key.pem", "-out", "cert.pem"])
        .current_dir(at)
        .stderr(Stdio::null())
        .status()
        .unwrap();
    assert!(made.success());
    let mut stop = Stop(Vec::new(), Vec::new());
    stop.0.push(
        Command::new("python3")
            .args(["-c", SERVER])
            .current_dir(at)
            .spawn()
            .unwrap(),
    );
    let page_port = read_when_there(&at.join("port"));

    let name = format!("rusty-teams-chrome-outlook-test-{}", std::process::id());
    let config = Config::detect()
        .unwrap()
        .with_profile_name(&name)
        .with_debug_port(9447);
    stop.1.push(config.profile.clone().into());
    stop.1.push(config.mode_file.clone());
    stop.0.push(
        Command::new(config.executable().unwrap())
            .args([
                "--headless=new",
                "--no-first-run",
                "--ignore-certificate-errors",
                "--remote-debugging-port=9447",
                &format!("--user-data-dir={}", config.profile),
                &format!("--host-resolver-rules=MAP * 127.0.0.1:{page_port}"),
                "https://teams.cloud.microsoft/robots.txt",
            ])
            .stdout(Stdio::null())
            .stderr(Stdio::null())
            .spawn()
            .unwrap(),
    );
    let browser = Browser::new(config);
    let end = Instant::now() + Duration::from_secs(20);
    while !browser.is_running().await {
        assert!(Instant::now() < end, "Chromium did not start");
        tokio::time::sleep(Duration::from_millis(200)).await;
    }
    let unwanted = browser.open_outlook_draft(draft("Plan")).await;
    assert!(
        matches!(unwanted, Err(NotPressed::Page(_))),
        "a browser the app stopped, or never started, is left alone"
    );
    browser.ensure_running().await.unwrap();
    let presses = || {
        std::fs::read_to_string(at.join("pressed"))
            .unwrap_or_default()
            .len()
    };
    let open_pages = async || browser.tabs().await.unwrap().len();
    let before = open_pages().await;

    let sent = browser.open_outlook_draft(draft("Plan")).await.unwrap();
    assert_eq!(open_pages().await, before, "the app does not see the tab");
    assert_eq!(presses(), 0, "opening sends nothing");
    sent.press().await.unwrap();
    tokio::time::sleep(Duration::from_millis(500)).await;
    assert!(!sent.asking().await);
    sent.close().await;
    assert_eq!(presses(), 1);
    assert_eq!(open_pages().await, before, "the tab is closed");

    let held = browser.open_outlook_draft(draft("ask")).await.unwrap();
    held.press().await.unwrap();
    tokio::time::sleep(Duration::from_millis(500)).await;
    assert!(held.asking().await);
    assert!(held.press().await.is_err(), "not over a question");
    held.close().await;
    assert_eq!(presses(), 2);

    // The page shows an older version of the text.
    let edited = OutlookDraft {
        text: "Hello again".into(),
        ..draft("Plan")
    };
    let refused = browser.open_outlook_draft(edited).await;
    assert!(matches!(
        refused,
        Err(NotPressed::Page("not the text saved"))
    ));
    tokio::time::sleep(Duration::from_millis(500)).await;
    assert_eq!(presses(), 2, "it is not sent");
    assert_eq!(open_pages().await, before);
}
