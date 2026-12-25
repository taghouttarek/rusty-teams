//! Outlook mail without UI: the mail database, delta sync and the triage queue.
//! Fork only: see `docs/fork-mail.md`.
//!
//! Every call here does SQLite or network work: callers run it off the UI thread.

mod actions;
mod api;
pub mod compose;
pub mod demo;
mod drafts;
mod error;
mod files;
mod mail_store;
mod mail_sync;
mod outbox;
mod search;
mod web_send;

pub use actions::{PendingAction, Replay, Triage, Undo, replay_actions};
pub use api::{ApiError, Limited, MailApi};
pub use drafts::{DraftFile, DraftState, LocalDraft};
pub use error::{Error, Result};
pub use files::{INLINE_PICTURE_LIMIT, file_bytes, inline_file, message_files};
pub use mail_store::{
    Cursor, FolderRow, FolderSync, HIGHLIGHT_END, HIGHLIGHT_START, ListRow, MAIL_DATABASE_FILE,
    MailStore, MessageDetail, SearchRow, cached_inbox_unread, from_millis, mail_database_files,
};
pub use mail_sync::{FolderOutcome, SyncConfig, load_older, refresh_folders, sync_folder};
pub use outbox::{
    READY_CATEGORY, SendOutcome, WaitingDraft, deliver_locally, discard_draft, mark_ready,
    save_to_outlook, save_waiting_drafts, send_draft,
};
pub use search::{HitSource, SearchHit, SearchQuery, highlight, merge_hits};
pub use web_send::{NotPressed, PressedPage, WebDraft, WebFuture, WebSender};
