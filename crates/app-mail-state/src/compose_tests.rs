use std::sync::Arc;

use gpui_kit::{AppContext as _, Entity, TestAppContext};
use graph::{MailAddress, WellKnownFolder};
use mail::compose::{ComposeKind, SendWarning};
use state::app_state::{AppState, Mode};
use store::Store;

use super::compose::OutlookCopy;
use super::{MailState, mail};

fn opened(cx: &mut TestAppContext) -> (Entity<AppState>, Entity<MailState>) {
    let store = Arc::new(Store::open_in_memory().unwrap());
    let mode = Mode {
        demo: true,
        ..Mode::default()
    };
    let app = cx.update(|cx| cx.new(|_| AppState::new(store, mode)));
    let mail = cx.update(|cx| mail(&app, cx));
    cx.run_until_parked();
    mail.update(cx, |mail, cx| mail.select("demo-conv-rollout".into(), cx));
    cx.run_until_parked();
    (app, mail)
}

fn newest(mail: &Entity<MailState>, cx: &mut TestAppContext) -> String {
    cx.update(|cx| mail.read(cx).thread()[0].id.clone())
}

fn sent_count(mail: &Entity<MailState>, cx: &mut TestAppContext) -> usize {
    cx.update(|cx| {
        let mail = mail.read(cx);
        let store = mail.store.clone().unwrap();
        let sent = store.folder_id(WellKnownFolder::Sent).unwrap().unwrap();
        store
            .list(&sent, None, 100, false, true)
            .unwrap()
            .iter()
            .map(|row| row.count as usize)
            .sum()
    })
}

fn write(mail: &Entity<MailState>, text: &str, cx: &mut TestAppContext) {
    let text = text.to_owned();
    mail.update(cx, |mail, cx| {
        mail.edit_compose(
            false,
            |draft| {
                draft.body_text = text.clone();
                draft.body_html = format!("<p>{text}</p>");
            },
            cx,
        )
    });
}

#[gpui_kit::test]
fn reply_all_opens_at_once_without_me_and_is_kept(cx: &mut TestAppContext) {
    let (_, mail) = opened(cx);
    let source = newest(&mail, cx);
    mail.update(cx, |mail, cx| {
        mail.start_compose(ComposeKind::ReplyAll, Some(source.clone()), cx)
    });
    let local_id = cx.update(|cx| {
        let mail = mail.read(cx);
        let compose = mail.compose().expect("the editor opens at once");
        assert!(!compose.popped, "a reply sits under the conversation");
        assert!(compose.draft.subject.starts_with("RE: "));
        let everyone: Vec<&MailAddress> =
            compose.draft.to.iter().chain(&compose.draft.cc).collect();
        assert!(!everyone.is_empty());
        assert!(
            everyone
                .iter()
                .all(|address| !address.address.eq_ignore_ascii_case("dana@example.com")),
            "reply all leaves me out"
        );
        assert_eq!(
            compose.outlook,
            OutlookCopy::None,
            "the demo has no Outlook"
        );
        compose.draft.local_id.clone()
    });
    write(&mail, "Friday works", cx);
    cx.run_until_parked();
    mail.update(cx, |mail, cx| mail.close_compose(cx));
    cx.run_until_parked();
    cx.update(|cx| {
        let mail = mail.read(cx);
        assert!(mail.compose().is_none());
        assert_eq!(mail.draft_for("demo-conv-rollout"), Some(local_id.as_str()));
        let kept = mail
            .store
            .clone()
            .unwrap()
            .local_draft(&local_id)
            .unwrap()
            .unwrap();
        assert_eq!(kept.body_text, "Friday works");
    });
    // Answering again opens the same draft.
    mail.update(cx, |mail, cx| {
        mail.start_compose(ComposeKind::Reply, Some(source), cx)
    });
    cx.run_until_parked();
    cx.update(|cx| {
        let compose = mail.read(cx).compose().unwrap();
        assert_eq!(compose.draft.local_id, local_id);
        assert_eq!(compose.draft.body_text, "Friday works");
    });
}

#[gpui_kit::test]
fn undo_send_takes_the_mail_back(cx: &mut TestAppContext) {
    let (_, mail) = opened(cx);
    let before = sent_count(&mail, cx);
    let source = newest(&mail, cx);
    mail.update(cx, |mail, cx| {
        mail.start_compose(ComposeKind::Reply, Some(source), cx)
    });
    write(&mail, "Sounds good", cx);
    mail.update(cx, |mail, cx| mail.send_compose(false, cx));
    cx.update(|cx| {
        let mail = mail.read(cx);
        assert!(mail.compose().is_none(), "the editor closes while it waits");
        assert!(mail.sending_in().is_some());
    });
    mail.update(cx, |mail, cx| mail.undo_send(cx));
    cx.run_until_parked();
    cx.update(|cx| {
        let mail = mail.read(cx);
        assert!(mail.sending_in().is_none());
        assert_eq!(mail.compose().unwrap().draft.body_text, "Sounds good");
    });
    cx.executor()
        .advance_clock(std::time::Duration::from_secs(30));
    cx.run_until_parked();
    assert_eq!(sent_count(&mail, cx), before, "nothing went out");
}

#[gpui_kit::test]
fn a_sent_reply_lands_in_sent_items_after_undo_send(cx: &mut TestAppContext) {
    let (_, mail) = opened(cx);
    let before = sent_count(&mail, cx);
    let source = newest(&mail, cx);
    mail.update(cx, |mail, cx| {
        mail.start_compose(ComposeKind::Reply, Some(source), cx)
    });
    write(&mail, "On it", cx);
    mail.update(cx, |mail, cx| mail.send_compose(false, cx));
    cx.executor()
        .advance_clock(std::time::Duration::from_secs(5));
    cx.run_until_parked();
    assert_eq!(sent_count(&mail, cx), before, "still inside undo send");
    cx.executor()
        .advance_clock(std::time::Duration::from_secs(10));
    cx.run_until_parked();
    assert_eq!(sent_count(&mail, cx), before + 1);
    cx.update(|cx| {
        let mail = mail.read(cx);
        assert!(mail.sending_in().is_none());
        assert!(mail.draft_for("demo-conv-rollout").is_none());
    });
}

#[gpui_kit::test]
fn sending_asks_first_and_never_goes_without_a_recipient(cx: &mut TestAppContext) {
    let (_, mail) = opened(cx);
    mail.update(cx, |mail, cx| {
        mail.set_undo_send_seconds(0, cx);
        mail.start_compose(ComposeKind::New, None, cx)
    });
    write(&mail, "See the attached plan", cx);
    mail.update(cx, |mail, cx| mail.send_compose(true, cx));
    cx.update(|cx| {
        let compose = mail.read(cx).compose().expect("not sent");
        assert!(compose.popped, "new mail fills the reading pane");
        assert!(compose.warnings.contains(&SendWarning::NoRecipient));
    });
    mail.update(cx, |mail, cx| {
        mail.edit_compose(
            true,
            |draft| {
                draft.to = vec![MailAddress {
                    name: "Ada".into(),
                    address: "ada@example.com".into(),
                }]
            },
            cx,
        )
    });
    mail.update(cx, |mail, cx| mail.send_compose(false, cx));
    cx.update(|cx| {
        let warnings = &mail.read(cx).compose().unwrap().warnings;
        assert_eq!(
            warnings,
            &[SendWarning::NoSubject, SendWarning::MissingAttachment]
        );
    });
    let before = sent_count(&mail, cx);
    mail.update(cx, |mail, cx| mail.send_compose(true, cx));
    cx.run_until_parked();
    assert_eq!(sent_count(&mail, cx), before + 1, "sent anyway, at once");
}

#[gpui_kit::test]
fn read_only_mode_writes_no_mail(cx: &mut TestAppContext) {
    let store = Arc::new(Store::open_in_memory().unwrap());
    let mode = Mode {
        demo: true,
        read_only: true,
        ..Mode::default()
    };
    let app = cx.update(|cx| cx.new(|_| AppState::new(store, mode)));
    let mail = cx.update(|cx| mail(&app, cx));
    cx.run_until_parked();
    mail.update(cx, |mail, cx| {
        mail.start_compose(ComposeKind::New, None, cx)
    });
    cx.update(|cx| {
        let mail = mail.read(cx);
        assert!(!mail.can_compose() && !mail.can_send());
        assert!(mail.compose().is_none());
    });
}

#[gpui_kit::test]
fn new_mail_starts_empty_even_with_a_conversation_open(cx: &mut TestAppContext) {
    let (_, mail) = opened(cx);
    let source = newest(&mail, cx);
    mail.update(cx, |mail, cx| {
        mail.start_compose(ComposeKind::New, Some(source), cx)
    });
    cx.run_until_parked();
    cx.update(|cx| {
        let compose = mail.read(cx).compose().expect("a new mail opens");
        assert_eq!(compose.draft.kind, ComposeKind::New);
        assert!(compose.draft.subject.is_empty());
        assert_eq!(compose.draft.recipient_count(), 0);
        assert!(compose.draft.conv_key.is_none());
        assert!(compose.popped, "a new mail fills the reading pane");
    });
}

#[gpui_kit::test]
fn an_answer_closes_with_its_conversation_and_comes_back_with_it(cx: &mut TestAppContext) {
    let (_, mail) = opened(cx);
    let source = newest(&mail, cx);
    mail.update(cx, |mail, cx| {
        mail.start_compose(ComposeKind::Reply, Some(source), cx)
    });
    write(&mail, "Half a thought", cx);
    cx.run_until_parked();
    let other = cx.update(|cx| {
        mail.read(cx)
            .rows()
            .iter()
            .find(|row| row.key != "demo-conv-rollout")
            .map(|row| row.key.clone())
            .unwrap()
    });
    mail.update(cx, |mail, cx| mail.select(other, cx));
    cx.run_until_parked();
    cx.update(|cx| assert!(mail.read(cx).compose().is_none()));
    mail.update(cx, |mail, cx| mail.select("demo-conv-rollout".into(), cx));
    cx.run_until_parked();
    cx.update(|cx| {
        let compose = mail.read(cx).compose().expect("the answer is back");
        assert_eq!(compose.draft.body_text, "Half a thought");
        assert_eq!(compose.draft.kind, ComposeKind::Reply);
    });
}

#[gpui_kit::test]
fn a_second_send_inside_undo_send_does_not_cancel_the_first(cx: &mut TestAppContext) {
    let (_, mail) = opened(cx);
    let before = sent_count(&mail, cx);
    let source = newest(&mail, cx);
    mail.update(cx, |mail, cx| {
        mail.start_compose(ComposeKind::Reply, Some(source.clone()), cx)
    });
    write(&mail, "First", cx);
    mail.update(cx, |mail, cx| mail.send_compose(false, cx));
    cx.executor()
        .advance_clock(std::time::Duration::from_secs(3));
    mail.update(cx, |mail, cx| {
        mail.start_compose(ComposeKind::ReplyAll, Some(source), cx)
    });
    write(&mail, "Second", cx);
    mail.update(cx, |mail, cx| mail.send_compose(false, cx));
    cx.run_until_parked();
    // Undo takes back the newest only.
    mail.update(cx, |mail, cx| mail.undo_send(cx));
    cx.run_until_parked();
    assert_eq!(
        cx.update(|cx| mail.read(cx).compose().unwrap().draft.body_text.clone()),
        "Second"
    );
    cx.executor()
        .advance_clock(std::time::Duration::from_secs(30));
    cx.run_until_parked();
    assert_eq!(sent_count(&mail, cx), before + 1, "the first one went");
    assert!(cx.update(|cx| mail.read(cx).sending_in().is_none()));
}

/// Outlook throws away a reply nobody wrote in: closing it leaves no draft behind, here or
/// in Outlook. A draft opened again from the drafts stays, even unchanged.
#[gpui_kit::test]
fn a_reply_closed_unwritten_leaves_no_draft(cx: &mut TestAppContext) {
    let (_, mail) = opened(cx);
    let source = newest(&mail, cx);
    mail.update(cx, |mail, cx| {
        mail.start_compose(ComposeKind::Reply, Some(source.clone()), cx)
    });
    cx.run_until_parked();
    let local_id = cx.update(|cx| mail.read(cx).compose().unwrap().draft.local_id.clone());
    mail.update(cx, |mail, cx| mail.close_compose(cx));
    cx.run_until_parked();
    cx.update(|cx| {
        let mail = mail.read(cx);
        assert!(mail.compose().is_none());
        assert_eq!(mail.draft_for("demo-conv-rollout"), None);
    });
    let store = cx.update(|cx| mail.read(cx).store.clone().unwrap());
    assert!(
        store.local_draft(&local_id).unwrap().is_none(),
        "the unwritten reply is not kept"
    );

    // Written in, closed, opened again and closed unchanged: it stays.
    mail.update(cx, |mail, cx| {
        mail.start_compose(ComposeKind::Reply, Some(source.clone()), cx)
    });
    write(&mail, "Later", cx);
    cx.run_until_parked();
    mail.update(cx, |mail, cx| mail.close_compose(cx));
    cx.run_until_parked();
    mail.update(cx, |mail, cx| {
        mail.start_compose(ComposeKind::Reply, Some(source), cx)
    });
    cx.run_until_parked();
    let kept = cx.update(|cx| mail.read(cx).compose().unwrap().draft.local_id.clone());
    mail.update(cx, |mail, cx| mail.close_compose(cx));
    cx.run_until_parked();
    cx.update(|cx| {
        let mail = mail.read(cx);
        assert_eq!(mail.draft_for("demo-conv-rollout"), Some(kept.as_str()));
        assert!(
            mail.store
                .clone()
                .unwrap()
                .local_draft(&kept)
                .unwrap()
                .is_some()
        );
    });
}

/// Undo send gives the answer back to its conversation: Reply opens it, not a second draft.
#[gpui_kit::test]
fn a_reply_taken_back_from_undo_send_stays_the_conversations_draft(cx: &mut TestAppContext) {
    let (_, mail) = opened(cx);
    let source = newest(&mail, cx);
    mail.update(cx, |mail, cx| {
        mail.start_compose(ComposeKind::Reply, Some(source.clone()), cx)
    });
    write(&mail, "Not yet", cx);
    let local_id = cx.update(|cx| mail.read(cx).compose().unwrap().draft.local_id.clone());
    mail.update(cx, |mail, cx| mail.send_compose(false, cx));
    mail.update(cx, |mail, cx| mail.undo_send(cx));
    cx.run_until_parked();
    mail.update(cx, |mail, cx| mail.close_compose(cx));
    cx.run_until_parked();
    cx.update(|cx| {
        assert_eq!(
            mail.read(cx).draft_for("demo-conv-rollout"),
            Some(local_id.as_str())
        )
    });
    mail.update(cx, |mail, cx| {
        mail.start_compose(ComposeKind::Reply, Some(source), cx)
    });
    cx.run_until_parked();
    cx.update(|cx| {
        let compose = mail.read(cx).compose().unwrap();
        assert_eq!(compose.draft.local_id, local_id);
        assert_eq!(compose.draft.body_text, "Not yet");
    });
}

/// A draft that is gone does not keep Reply from starting a new one.
#[gpui_kit::test]
fn a_draft_that_is_gone_does_not_block_reply(cx: &mut TestAppContext) {
    let (_, mail) = opened(cx);
    let source = newest(&mail, cx);
    mail.update(cx, |mail, cx| {
        mail.start_compose(ComposeKind::Reply, Some(source.clone()), cx)
    });
    write(&mail, "Old", cx);
    cx.run_until_parked();
    let gone = cx.update(|cx| mail.read(cx).compose().unwrap().draft.local_id.clone());
    mail.update(cx, |mail, cx| mail.close_compose(cx));
    cx.run_until_parked();
    let store = cx.update(|cx| mail.read(cx).store.clone().unwrap());
    store.remove_local_draft(&gone).unwrap();
    mail.update(cx, |mail, cx| {
        mail.start_compose(ComposeKind::Reply, Some(source), cx)
    });
    cx.run_until_parked();
    cx.update(|cx| {
        let compose = mail.read(cx).compose().expect("a new answer opens");
        assert_ne!(compose.draft.local_id, gone);
    });
}

/// Attaching and removing right after each other leaves what the editor shows, and a send at
/// once waits for both.
#[gpui_kit::test]
fn files_change_in_the_order_the_user_did_it(cx: &mut TestAppContext) {
    let (_, mail) = opened(cx);
    let source = newest(&mail, cx);
    mail.update(cx, |mail, cx| {
        mail.start_compose(ComposeKind::Reply, Some(source), cx)
    });
    let file = |name: &str| (name.to_owned(), "text/plain".to_owned(), b"text".to_vec());
    let local_id = mail.update(cx, |mail, cx| {
        mail.attach_files(vec![file("wrong.txt"), file("right.txt")], cx);
        let draft = &mail.compose().unwrap().draft;
        let (local_id, wrong) = (draft.local_id.clone(), draft.files[0].local_id.clone());
        mail.remove_file(&wrong, cx);
        local_id
    });
    // Written after the files were chosen: attaching must not put older text back.
    write(&mail, "The right one", cx);
    cx.run_until_parked();
    let store = cx.update(|cx| mail.read(cx).store.clone().unwrap());
    let kept = store.local_draft(&local_id).unwrap().unwrap();
    let names: Vec<&str> = kept.files.iter().map(|file| file.name.as_str()).collect();
    assert_eq!(names, ["right.txt"]);
    let before = sent_count(&mail, cx);
    mail.update(cx, |mail, cx| {
        mail.set_undo_send_seconds(0, cx);
        mail.attach_files(vec![file("late.txt")], cx);
        mail.send_compose(true, cx);
    });
    cx.run_until_parked();
    cx.executor()
        .advance_clock(std::time::Duration::from_secs(2));
    cx.run_until_parked();
    assert_eq!(sent_count(&mail, cx), before + 1);
}

struct Page;

impl mail::WebSender for Page {
    fn open(
        &self,
        _: mail::WebDraft,
    ) -> mail::WebFuture<'_, Result<Box<dyn mail::DraftPage>, mail::NotPressed>> {
        Box::pin(async { Err(mail::NotPressed::Page) })
    }
}

#[gpui_kit::test]
fn outlooks_page_sends_only_where_graph_may_not(cx: &mut TestAppContext) {
    let (_, mail) = opened(cx);
    let page = || Some(Arc::new(Page) as Arc<dyn mail::WebSender>);
    for (granted, page, can_send, by_page) in [
        (false, None, false, false),
        (false, page(), true, true),
        (true, page(), true, false),
    ] {
        mail.update(cx, |mail, _| {
            mail.set_sending(granted, page);
            assert_eq!(mail.can_send(), can_send);
            assert_eq!(mail.web_sender.is_some(), by_page);
        });
    }
}

#[gpui_kit::test]
fn a_mail_that_could_not_be_kept_comes_back_as_written(cx: &mut TestAppContext) {
    let (_, mail) = opened(cx);
    let before = sent_count(&mail, cx);
    let source = newest(&mail, cx);
    mail.update(cx, |mail, cx| {
        mail.start_compose(ComposeKind::Reply, Some(source), cx)
    });
    write(&mail, "The last words", cx);
    mail.update(cx, |mail, cx| {
        let draft = mail.compose().unwrap().draft.clone();
        mail.send_compose(true, cx);
        let open = super::compose::ComposeSession {
            draft,
            popped: false,
            warnings: Vec::new(),
            outlook: OutlookCopy::None,
            generation: 0,
            refused_file: None,
            untouched: false,
        };
        mail.reopen_unsaved(open, cx);
        assert_eq!(mail.sending_in(), None, "nothing waits to send");
        assert_eq!(mail.compose().unwrap().draft.body_text, "The last words");
    });
    cx.executor()
        .advance_clock(std::time::Duration::from_secs(60));
    cx.run_until_parked();
    assert_eq!(sent_count(&mail, cx), before, "nothing went out");
}
