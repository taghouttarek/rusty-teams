//! Outlook mail through Graph (`/me/mailFolders`, `/me/messages`). Fork only: see
//! `docs/fork-mail.md`.
//!
//! The app asks for exactly `Mail.ReadWrite`: `fetch.js` matches scope names literally, so
//! `Mail.Read` is refused even where `Mail.ReadWrite` is granted. The Teams web client is not
//! granted `Mail.Send`: [`Graph::send_mail_draft`] asks for it on its own and is only offered
//! where [`Graph::can_send_mail`] found it granted. Drafts need only `Mail.ReadWrite`.
//!
//! Every request asks for immutable ids (`Prefer: IdType="ImmutableId"`): a message keeps its
//! id when it moves to another folder, so a move queued offline and a flag queued after it name
//! the same message.

use base64::Engine as _;
use base64::engine::general_purpose::STANDARD;
use chrono::{DateTime, Utc};
use serde::Deserialize;
use serde_json::{Value, json};
use session::{ApiResponse, App, Method, Request, Scope};

use crate::client::{Graph, ensure_graph_url};
use crate::error::{Error, Result};
use crate::urls;

pub const MAIL_SCOPE: &str = "Mail.ReadWrite";
pub const MAIL_SEND_SCOPE: &str = "Mail.Send";
/// Messages per delta or list page (`Prefer: odata.maxpagesize`).
pub const MAIL_PAGE_SIZE: usize = 50; // keep in step with PAGE_SIZE_PREFERENCE

const IMMUTABLE_IDS: &str = r#"IdType="ImmutableId""#;
const PAGE_SIZE_PREFERENCE: &str = "odata.maxpagesize=50";
const HTML_BODY_PREFERENCE: &str = r#"outlook.body-content-type="html""#;
/// Header fields of a list row. No body: that is fetched when a message opens.
const MESSAGE_FIELDS: &str = "id,conversationId,subject,bodyPreview,from,toRecipients,ccRecipients,receivedDateTime,isRead,flag,hasAttachments,importance,parentFolderId,webLink,isDraft,replyTo";
const FOLDER_FIELDS: &str =
    "id,displayName,parentFolderId,childFolderCount,unreadItemCount,totalItemCount";

/// Folders Outlook shows first, in its order, by their Graph well-known names.
pub const WELL_KNOWN_FOLDERS: [WellKnownFolder; 6] = [
    WellKnownFolder::Inbox,
    WellKnownFolder::Drafts,
    WellKnownFolder::Sent,
    WellKnownFolder::Archive,
    WellKnownFolder::Deleted,
    WellKnownFolder::Junk,
];

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum WellKnownFolder {
    Inbox,
    Drafts,
    Sent,
    Archive,
    Deleted,
    Junk,
}

impl WellKnownFolder {
    pub fn graph_name(self) -> &'static str {
        match self {
            WellKnownFolder::Inbox => "inbox",
            WellKnownFolder::Drafts => "drafts",
            WellKnownFolder::Sent => "sentitems",
            WellKnownFolder::Archive => "archive",
            WellKnownFolder::Deleted => "deleteditems",
            WellKnownFolder::Junk => "junkemail",
        }
    }

    pub fn from_graph_name(name: &str) -> Option<Self> {
        WELL_KNOWN_FOLDERS
            .into_iter()
            .find(|folder| folder.graph_name() == name)
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct MailFolder {
    pub id: String,
    #[serde(default)]
    pub display_name: String,
    #[serde(default)]
    pub parent_folder_id: Option<String>,
    #[serde(default)]
    pub child_folder_count: u32,
    #[serde(default)]
    pub unread_item_count: u32,
    #[serde(default)]
    pub total_item_count: u32,
}

#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct MailAddress {
    pub name: String,
    pub address: String,
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub enum Importance {
    Low,
    #[default]
    Normal,
    High,
}

/// One row of a folder: everything the list shows, nothing of the body.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct MailMessage {
    pub id: String,
    pub conversation_id: Option<String>,
    pub folder_id: String,
    pub subject: String,
    pub preview: String,
    pub from: Option<MailAddress>,
    pub to: Vec<MailAddress>,
    pub cc: Vec<MailAddress>,
    pub received: DateTime<Utc>,
    pub is_read: bool,
    pub flagged: bool,
    pub has_attachments: bool,
    pub importance: Importance,
    pub is_draft: bool,
    pub web_link: Option<String>,
    /// Where answers go when the sender asked (mailing lists); empty: to the sender.
    pub reply_to: Vec<MailAddress>,
}

/// An entry of a delta page: a message added or changed in the folder, or one that left it
/// (deleted, or moved to another folder).
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum MailChange {
    Upsert(MailMessage),
    Removed(String),
}

/// The read and flag state of one message, without the rest of it.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct MessageState {
    pub id: String,
    pub is_read: bool,
    pub flagged: bool,
}

#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct MailDeltaPage {
    pub changes: Vec<MailChange>,
    pub next_link: Option<String>,
    pub delta_link: Option<String>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct MailBody {
    pub html: bool,
    pub content: String,
}

/// A change to the flags of a message (`PATCH /me/messages/{id}`).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum MailUpdate {
    Read(bool),
    Flagged(bool),
    /// Replaces the message's Outlook categories.
    Categories(&'static [&'static str]),
}

impl MailUpdate {
    pub fn body(self) -> Value {
        match self {
            MailUpdate::Read(read) => json!({ "isRead": read }),
            MailUpdate::Flagged(flagged) => json!({
                "flag": { "flagStatus": if flagged { "flagged" } else { "notFlagged" } }
            }),
            MailUpdate::Categories(names) => json!({ "categories": names }),
        }
    }
}

/// One `Prefer` header: the session sends headers as a map, so a second one would replace the
/// first.
fn mail_request(method: Method, url: String, body: Option<Value>, prefer: &[&str]) -> Request {
    let mut request = match body {
        Some(body) => Request::with_body(method, url, body),
        None => Request {
            method,
            ..Request::get(url)
        },
    };
    let mut values = vec![IMMUTABLE_IDS.to_owned()];
    values.extend(prefer.iter().map(|value| (*value).to_owned()));
    request.headers.push(("Prefer".into(), values.join(", ")));
    request
}

fn paged_request(url: String) -> Request {
    mail_request(Method::Get, url, None, &[PAGE_SIZE_PREFERENCE])
}

impl Graph {
    fn mail_scope() -> Scope {
        Scope::graph(MAIL_SCOPE)
    }

    async fn mail_send(&self, request: Request) -> Result<ApiResponse> {
        ensure_graph_url(&request.url)?;
        Ok(self.session().send(request, &Self::mail_scope()).await?)
    }

    /// Unread messages in one folder, as Outlook counts them.
    pub async fn mail_folder_unread(&self, folder_id: &str) -> Result<u64> {
        let url = format!("{}?$select=unreadItemCount", urls::mail_folder(folder_id));
        let body = self
            .mail_send(mail_request(Method::Get, url.clone(), None, &[]))
            .await?
            .body;
        parse_unread_count(&body)
            .ok_or_else(|| Error::from(session::Error::api(200, &url, Value::Null)))
    }

    /// Unread messages in the Inbox (`/me/mailFolders/inbox?$select=unreadItemCount`).
    pub async fn inbox_unread_count(&self) -> Result<u64> {
        let url = format!("{}?$select=unreadItemCount", urls::mail_folder("inbox"));
        let body = self.get(&url, &Self::mail_scope()).await?;
        parse_unread_count(&body)
            .ok_or_else(|| Error::from(session::Error::api(200, &url, Value::Null)))
    }

    /// The ids of the well-known folders, in one batch. A mailbox without one (no Archive
    /// folder yet) leaves it out.
    pub async fn well_known_folder_ids(&self) -> Result<Vec<(WellKnownFolder, String)>> {
        let requests: Vec<Request> = WELL_KNOWN_FOLDERS
            .iter()
            .map(|folder| {
                mail_request(
                    Method::Get,
                    format!("{}?$select=id", urls::mail_folder(folder.graph_name())),
                    None,
                    &[],
                )
            })
            .collect();
        // One at a time: a batch runs its requests at once, past Mail's limit of 3.
        let mut answers = Vec::with_capacity(requests.len());
        for request in requests {
            answers.extend(
                self.session()
                    .batch(&[request], &Self::mail_scope())
                    .await?,
            );
        }
        let mut found = Vec::new();
        for (folder, answer) in WELL_KNOWN_FOLDERS.iter().zip(answers) {
            if answer.is_success() {
                if let Some(id) = answer.body.get("id").and_then(Value::as_str) {
                    found.push((*folder, id.to_owned()));
                }
            } else if answer.status != 404 {
                let url = urls::mail_folder(folder.graph_name());
                return Err(session::Error::api(answer.status, &url, answer.body).into());
            }
        }
        Ok(found)
    }

    /// Every folder of the mailbox with its hierarchy: the top level, then the children of each
    /// folder that has some.
    pub async fn mail_folders(&self) -> Result<Vec<MailFolder>> {
        let mut folders = Vec::new();
        let mut pending = vec![format!(
            "{}?$select={FOLDER_FIELDS}&$top=250",
            urls::mail_folders()
        )];
        while let Some(url) = pending.pop() {
            let mut link = Some(url);
            while let Some(url) = link.take() {
                let body = self
                    .mail_send(mail_request(Method::Get, url, None, &[]))
                    .await?
                    .body;
                let (page, next) = parse_folders(&body)?;
                for folder in &page {
                    if folder.child_folder_count > 0 {
                        pending.push(format!(
                            "{}?$select={FOLDER_FIELDS}&$top=250",
                            urls::mail_child_folders(&folder.id)
                        ));
                    }
                }
                folders.extend(page);
                link = next;
            }
        }
        Ok(folders)
    }

    /// The first page of a new delta round over a folder: newest first, only messages received
    /// since `since`.
    pub async fn mail_delta_start(
        &self,
        folder_id: &str,
        since: DateTime<Utc>,
    ) -> Result<MailDeltaPage> {
        let url = urls::mail_delta(folder_id, MESSAGE_FIELDS, &graph_time(since));
        self.mail_delta_at(&url).await
    }

    /// A `nextLink` or `deltaLink` of an earlier page.
    pub async fn mail_delta_at(&self, link: &str) -> Result<MailDeltaPage> {
        let body = self.mail_send(paged_request(link.to_owned())).await?.body;
        parse_delta_page(&body)
    }

    /// Messages of a folder received before `before`, newest first: older mail than the delta
    /// window, loaded when the list scrolls to its end. Delta does not track these.
    pub async fn mail_older(
        &self,
        folder_id: &str,
        before: DateTime<Utc>,
    ) -> Result<Vec<MailMessage>> {
        let url = urls::mail_older(
            folder_id,
            MESSAGE_FIELDS,
            &graph_time(before),
            MAIL_PAGE_SIZE,
        );
        let body = self.mail_send(paged_request(url)).await?.body;
        parse_delta_page(&body).map(|page| {
            page.changes
                .into_iter()
                .filter_map(|change| match change {
                    MailChange::Upsert(message) => Some(message),
                    MailChange::Removed(_) => None,
                })
                .collect()
        })
    }

    /// Read and flag state of a folder's newest messages. A delta link does not report a read
    /// state changed in Outlook, measured on a real mailbox (`docs/fork-mail-qa.md`, bug 9),
    /// so each poll compares these.
    pub async fn mail_states(&self, folder_id: &str, top: usize) -> Result<Vec<MessageState>> {
        let url = urls::mail_states(folder_id, top);
        let body = self.mail_send(paged_request(url)).await?.body;
        Ok(parse_states(&body))
    }

    /// Outlook's search over the whole mailbox, or one folder: what this device does not hold.
    pub async fn search_mail(
        &self,
        folder_id: Option<&str>,
        kql: &str,
        top: usize,
    ) -> Result<Vec<MailMessage>> {
        let url = urls::mail_search(folder_id, MESSAGE_FIELDS, kql, top);
        let body = self
            .mail_send(mail_request(Method::Get, url, None, &[]))
            .await?
            .body;
        Ok(parse_search(&body))
    }

    pub async fn mail_body(&self, message_id: &str) -> Result<MailBody> {
        let url = format!("{}?$select=body", urls::mail_message(message_id));
        let request = mail_request(Method::Get, url.clone(), None, &[HTML_BODY_PREFERENCE]);
        let body = self.mail_send(request).await?.body;
        parse_body(&body).ok_or_else(|| session::Error::api(200, &url, Value::Null).into())
    }

    /// Whether the message is still a draft. False once it was sent.
    pub async fn mail_is_draft(&self, message_id: &str) -> Result<bool> {
        let url = format!("{}?$select=isDraft", urls::mail_message(message_id));
        let body = self
            .mail_send(mail_request(Method::Get, url.clone(), None, &[]))
            .await?
            .body;
        body["isDraft"]
            .as_bool()
            .ok_or_else(|| session::Error::api(200, &url, Value::Null).into())
    }

    /// The Outlook categories of one message.
    pub async fn mail_categories(&self, message_id: &str) -> Result<Vec<String>> {
        let url = format!("{}?$select=categories", urls::mail_message(message_id));
        let body = self
            .mail_send(mail_request(Method::Get, url, None, &[]))
            .await?
            .body;
        Ok(body["categories"]
            .as_array()
            .map(|names| {
                names
                    .iter()
                    .filter_map(|name| name.as_str().map(str::to_owned))
                    .collect()
            })
            .unwrap_or_default())
    }

    pub async fn update_mail(&self, message_id: &str, update: MailUpdate) -> Result<()> {
        self.mail_send(mail_request(
            Method::Patch,
            urls::mail_message(message_id),
            Some(update.body()),
            &[],
        ))
        .await?;
        Ok(())
    }

    /// Whether the session can get a `Mail.Send` token. Asks for a token only; sends nothing.
    ///
    /// An error means it could not be told (no network, a tab still loading), not a refusal.
    pub async fn can_send_mail(&self) -> Result<bool> {
        let token = self
            .session()
            .access_token(App::Teams, &Scope::graph(MAIL_SEND_SCOPE), false)
            .await;
        match token {
            Ok(_) => Ok(true),
            Err(error) if send_refused(&error) => Ok(false),
            Err(error) => Err(error.into()),
        }
    }

    /// Outlook's draft of a reply, reply all or forward, in Drafts: recipients, subject and
    /// quoted history as Outlook makes them.
    pub async fn create_reply_draft(&self, message_id: &str, kind: ReplyKind) -> Result<MailDraft> {
        let url = urls::mail_create_response(message_id, kind.action());
        let request = mail_request(
            Method::Post,
            url.clone(),
            Some(json!({})),
            &[HTML_BODY_PREFERENCE],
        );
        let body = self.mail_send(request).await?.body;
        parse_draft(&body).ok_or_else(|| session::Error::api(200, &url, Value::Null).into())
    }

    /// A new draft in Drafts.
    pub async fn create_mail_draft(&self, content: &DraftContent) -> Result<MailDraft> {
        let url = urls::mail_messages();
        let request = mail_request(
            Method::Post,
            url.clone(),
            Some(content.body()),
            &[HTML_BODY_PREFERENCE],
        );
        let body = self.mail_send(request).await?.body;
        parse_draft(&body).ok_or_else(|| session::Error::api(200, &url, Value::Null).into())
    }

    pub async fn update_mail_draft(&self, draft_id: &str, content: &DraftContent) -> Result<()> {
        self.mail_send(mail_request(
            Method::Patch,
            urls::mail_message(draft_id),
            Some(content.body()),
            &[],
        ))
        .await?;
        Ok(())
    }

    /// Sends a saved draft. Needs `Mail.Send`, asked for here only.
    pub async fn send_mail_draft(&self, draft_id: &str) -> Result<()> {
        let url = urls::mail_send_draft(draft_id);
        ensure_graph_url(&url)?;
        self.session()
            .send(
                mail_request(Method::Post, url, None, &[]),
                &Scope::graph(MAIL_SEND_SCOPE),
            )
            .await?;
        Ok(())
    }

    /// The attachments of a message, without their content.
    pub async fn mail_attachments(&self, message_id: &str) -> Result<Vec<MailAttachment>> {
        let url = format!(
            "{}?$select={ATTACHMENT_FIELDS}",
            urls::mail_attachments(message_id)
        );
        let body = self
            .mail_send(mail_request(Method::Get, url, None, &[]))
            .await?
            .body;
        Ok(parse_attachments(&body))
    }

    /// The bytes of one attachment.
    pub async fn mail_attachment_bytes(
        &self,
        message_id: &str,
        attachment_id: &str,
    ) -> Result<Vec<u8>> {
        let url = format!(
            "{}/$value",
            urls::mail_attachment(message_id, attachment_id)
        );
        ensure_graph_url(&url)?;
        let mut request = Request::binary_get(url.clone());
        request
            .headers
            .push(("Prefer".into(), IMMUTABLE_IDS.to_owned()));
        let answer = self.session().send(request, &Self::mail_scope()).await?;
        answer
            .body
            .get("base64")
            .and_then(Value::as_str)
            .and_then(|encoded| STANDARD.decode(encoded).ok())
            .ok_or_else(|| session::Error::api(200, &url, Value::Null).into())
    }

    /// Attaches a file to a draft: in one request up to 3 MB, through an upload session above.
    /// `content_id` makes it an inline picture the body names as `cid:`.
    pub async fn add_mail_attachment(
        &self,
        draft_id: &str,
        name: &str,
        content_type: &str,
        bytes: &[u8],
        content_id: Option<&str>,
    ) -> Result<MailAttachment> {
        if bytes.len() <= ATTACHMENT_INLINE_LIMIT {
            let mut item = json!({
                "@odata.type": "#microsoft.graph.fileAttachment",
                "name": name,
                "contentType": content_type,
                "contentBytes": STANDARD.encode(bytes),
                "isInline": content_id.is_some(),
            });
            if let Some(content_id) = content_id {
                item["contentId"] = json!(content_id);
            }
            let body = self
                .mail_send(mail_request(
                    Method::Post,
                    urls::mail_attachments(draft_id),
                    Some(item),
                    &[],
                ))
                .await?
                .body;
            return parse_attachment(&body)
                .ok_or_else(|| Error::Upload("no attachment in the answer".into()));
        }
        let mut item = json!({
            "attachmentType": "file",
            "name": name,
            "size": bytes.len(),
            "isInline": content_id.is_some(),
        });
        if let Some(content_id) = content_id {
            item["contentId"] = json!(content_id);
        }
        let created = self
            .mail_send(mail_request(
                Method::Post,
                urls::mail_attachment_upload_session(draft_id),
                Some(json!({ "AttachmentItem": item })),
                &[],
            ))
            .await?
            .body;
        let upload_url = created
            .get("uploadUrl")
            .and_then(Value::as_str)
            .ok_or_else(|| Error::Upload("no upload URL in the answer".into()))?
            .to_owned();
        ensure_outlook_upload_url(&upload_url)?;
        let total = bytes.len();
        let mut start = 0;
        let mut last = Value::Null;
        while start < total {
            let end = (start + ATTACHMENT_CHUNK).min(total);
            let request = Request::anonymous_bytes(
                Method::Put,
                upload_url.clone(),
                vec![(
                    "Content-Range".to_owned(),
                    crate::files::content_range(start as u64, end as u64 - 1, total as u64),
                )],
                STANDARD.encode(&bytes[start..end]),
            );
            last = self
                .session()
                .send(request, &Self::mail_scope())
                .await?
                .body;
            start = end;
        }
        // The last answer names the attachment where Outlook gives it; else the list does.
        if let Some(found) = parse_attachment(&last) {
            return Ok(found);
        }
        self.mail_attachments(draft_id)
            .await?
            .into_iter()
            .rev()
            .find(|attachment| attachment.name == name && attachment.size == total as u64)
            .ok_or_else(|| Error::Upload("the attachment did not arrive".into()))
    }

    /// Takes an attachment off a draft.
    pub async fn remove_mail_attachment(&self, draft_id: &str, attachment_id: &str) -> Result<()> {
        self.mail_send(mail_request(
            Method::Delete,
            urls::mail_attachment(draft_id, attachment_id),
            None,
            &[],
        ))
        .await?;
        Ok(())
    }

    /// Moves a message to `folder_id`. With immutable ids it keeps its id.
    pub async fn move_mail(&self, message_id: &str, folder_id: &str) -> Result<()> {
        self.mail_send(mail_request(
            Method::Post,
            urls::mail_move(message_id),
            Some(json!({ "destinationId": folder_id })),
            &[],
        ))
        .await?;
        Ok(())
    }
}

/// Which draft Outlook makes from a message.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum ReplyKind {
    Reply,
    ReplyAll,
    Forward,
}

impl ReplyKind {
    fn action(self) -> &'static str {
        match self {
            ReplyKind::Reply => "createReply",
            ReplyKind::ReplyAll => "createReplyAll",
            ReplyKind::Forward => "createForward",
        }
    }
}

/// A draft as Outlook holds it. For a reply, the body is Outlook's: the quoted history below
/// an empty space for the answer.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct MailDraft {
    pub id: String,
    pub conversation_id: Option<String>,
    pub subject: String,
    pub to: Vec<MailAddress>,
    pub cc: Vec<MailAddress>,
    pub bcc: Vec<MailAddress>,
    pub body: MailBody,
    pub web_link: Option<String>,
}

/// What a save writes to a draft.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct DraftContent {
    pub subject: String,
    pub to: Vec<MailAddress>,
    pub cc: Vec<MailAddress>,
    pub bcc: Vec<MailAddress>,
    pub html: String,
}

impl DraftContent {
    fn body(&self) -> Value {
        let recipients = |list: &[MailAddress]| -> Vec<Value> {
            list.iter()
                .map(|address| {
                    json!({ "emailAddress": { "name": address.name, "address": address.address } })
                })
                .collect()
        };
        json!({
            "subject": self.subject,
            "toRecipients": recipients(&self.to),
            "ccRecipients": recipients(&self.cc),
            "bccRecipients": recipients(&self.bcc),
            "body": { "contentType": "html", "content": self.html },
        })
    }
}

/// A file attached to a message. `content_id` names an inline picture (`cid:`).
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct MailAttachment {
    pub id: String,
    pub name: String,
    pub content_type: String,
    pub size: u64,
    pub is_inline: bool,
    pub content_id: Option<String>,
}

/// Larger files go through an upload session; smaller ones in one request.
pub const ATTACHMENT_INLINE_LIMIT: usize = 3 * 1024 * 1024;
/// Outlook takes upload chunks of at most 4 MB; a multiple of 320 KiB stays safe.
const ATTACHMENT_CHUNK: usize = 10 * 320 * 1024;
const ATTACHMENT_FIELDS: &str =
    "id,name,contentType,size,isInline,microsoft.graph.fileAttachment/contentId";

/// An upload session URL comes from the answer: data goes only to Outlook's own hosts.
fn ensure_outlook_upload_url(url: &str) -> Result<()> {
    let refused = || Error::Upload("upload URL outside Outlook".into());
    let rest = url.strip_prefix("https://").ok_or_else(refused)?;
    let authority = rest.split(['/', '?', '#']).next().unwrap_or_default();
    let outlook = ["outlook.office.com", "outlook.office365.com"]
        .iter()
        .any(|allowed| authority.eq_ignore_ascii_case(allowed));
    if !outlook {
        return Err(refused());
    }
    Ok(())
}

fn parse_unread_count(body: &Value) -> Option<u64> {
    body.get("unreadItemCount")?.as_u64()
}

/// Graph's `DateTimeOffset` in UTC, without fractions: it goes into a `$filter`.
pub fn graph_time(time: DateTime<Utc>) -> String {
    time.format("%Y-%m-%dT%H:%M:%SZ").to_string()
}

fn next_link(body: &Value) -> Result<Option<String>> {
    match body.get("@odata.nextLink").and_then(Value::as_str) {
        Some(link) => {
            ensure_graph_url(link)?;
            Ok(Some(link.to_owned()))
        }
        None => Ok(None),
    }
}

pub fn parse_folders(body: &Value) -> Result<(Vec<MailFolder>, Option<String>)> {
    let folders = match body.get("value") {
        Some(value) => serde_json::from_value(value.clone())?,
        None => Vec::new(),
    };
    Ok((folders, next_link(body)?))
}

pub fn parse_delta_page(body: &Value) -> Result<MailDeltaPage> {
    let delta_link = match body.get("@odata.deltaLink").and_then(Value::as_str) {
        Some(link) => {
            ensure_graph_url(link)?;
            Some(link.to_owned())
        }
        None => None,
    };
    let changes = body
        .get("value")
        .and_then(Value::as_array)
        .into_iter()
        .flatten()
        .filter_map(parse_change)
        .collect();
    Ok(MailDeltaPage {
        changes,
        next_link: next_link(body)?,
        delta_link,
    })
}

fn parse_change(item: &Value) -> Option<MailChange> {
    let id = item.get("id")?.as_str()?.to_owned();
    if item.get("@removed").is_some() {
        return Some(MailChange::Removed(id));
    }
    parse_message(item).map(MailChange::Upsert)
}

fn text(item: &Value, key: &str) -> String {
    item.get(key)
        .and_then(Value::as_str)
        .unwrap_or_default()
        .to_owned()
}

fn address(value: &Value) -> Option<MailAddress> {
    let email = value.get("emailAddress")?;
    let address = MailAddress {
        name: text(email, "name"),
        address: text(email, "address"),
    };
    (!address.name.is_empty() || !address.address.is_empty()).then_some(address)
}

fn addresses(item: &Value, key: &str) -> Vec<MailAddress> {
    item.get(key)
        .and_then(Value::as_array)
        .into_iter()
        .flatten()
        .filter_map(address)
        .collect()
}

pub fn parse_message(item: &Value) -> Option<MailMessage> {
    let received = item
        .get("receivedDateTime")
        .and_then(Value::as_str)
        .and_then(|time| DateTime::parse_from_rfc3339(time).ok())?
        .with_timezone(&Utc);
    Some(MailMessage {
        id: item.get("id")?.as_str()?.to_owned(),
        conversation_id: item
            .get("conversationId")
            .and_then(Value::as_str)
            .filter(|id| !id.is_empty())
            .map(str::to_owned),
        folder_id: text(item, "parentFolderId"),
        subject: text(item, "subject"),
        preview: text(item, "bodyPreview"),
        from: item.get("from").and_then(address),
        to: addresses(item, "toRecipients"),
        cc: addresses(item, "ccRecipients"),
        reply_to: addresses(item, "replyTo"),
        received,
        is_read: item.get("isRead").and_then(Value::as_bool).unwrap_or(true),
        flagged: item.pointer("/flag/flagStatus").and_then(Value::as_str) == Some("flagged"),
        has_attachments: item
            .get("hasAttachments")
            .and_then(Value::as_bool)
            .unwrap_or(false),
        importance: match item.get("importance").and_then(Value::as_str) {
            Some("high") => Importance::High,
            Some("low") => Importance::Low,
            _ => Importance::Normal,
        },
        is_draft: item
            .get("isDraft")
            .and_then(Value::as_bool)
            .unwrap_or(false),
        web_link: item
            .get("webLink")
            .and_then(Value::as_str)
            .map(str::to_owned),
    })
}

pub fn parse_states(body: &Value) -> Vec<MessageState> {
    body.get("value")
        .and_then(Value::as_array)
        .into_iter()
        .flatten()
        .filter_map(|item| {
            Some(MessageState {
                id: item.get("id")?.as_str()?.to_owned(),
                is_read: item.get("isRead")?.as_bool()?,
                flagged: item.pointer("/flag/flagStatus").and_then(Value::as_str)
                    == Some("flagged"),
            })
        })
        .collect()
}

/// The messages of a search page; Outlook gives no removals here.
pub fn parse_search(body: &Value) -> Vec<MailMessage> {
    body.get("value")
        .and_then(Value::as_array)
        .map(|items| items.iter().filter_map(parse_message).collect())
        .unwrap_or_default()
}

pub fn parse_body(item: &Value) -> Option<MailBody> {
    let body = item.get("body")?;
    Some(MailBody {
        html: body
            .get("contentType")
            .and_then(Value::as_str)
            .is_some_and(|kind| kind.eq_ignore_ascii_case("html")),
        content: text(body, "content"),
    })
}

pub fn parse_draft(item: &Value) -> Option<MailDraft> {
    Some(MailDraft {
        id: item.get("id")?.as_str()?.to_owned(),
        conversation_id: item
            .get("conversationId")
            .and_then(Value::as_str)
            .map(str::to_owned),
        subject: text(item, "subject"),
        to: addresses(item, "toRecipients"),
        cc: addresses(item, "ccRecipients"),
        bcc: addresses(item, "bccRecipients"),
        body: parse_body(item).unwrap_or(MailBody {
            html: true,
            content: String::new(),
        }),
        web_link: item
            .get("webLink")
            .and_then(Value::as_str)
            .map(str::to_owned),
    })
}

fn parse_attachment(item: &Value) -> Option<MailAttachment> {
    Some(MailAttachment {
        id: item.get("id")?.as_str()?.to_owned(),
        name: text(item, "name"),
        content_type: text(item, "contentType"),
        size: item.get("size").and_then(Value::as_u64).unwrap_or(0),
        is_inline: item
            .get("isInline")
            .and_then(Value::as_bool)
            .unwrap_or(false),
        content_id: item
            .get("contentId")
            .and_then(Value::as_str)
            .filter(|id| !id.is_empty())
            .map(|id| id.trim_matches(['<', '>']).to_owned()),
    })
}

pub fn parse_attachments(body: &Value) -> Vec<MailAttachment> {
    body.get("value")
        .and_then(Value::as_array)
        .into_iter()
        .flatten()
        .filter_map(parse_attachment)
        .collect()
}

/// The session answered that the app has no grant for the scope.
fn send_refused(error: &session::Error) -> bool {
    matches!(error, session::Error::LoginRequired(reason) if reason.contains("not granted"))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn only_a_missing_grant_means_mail_cannot_be_sent() {
        let refused = "the Teams web app is not granted https://graph.microsoft.com/Mail.Send";
        assert!(send_refused(&session::Error::LoginRequired(refused.into())));
        assert!(!send_refused(&session::Error::LoginRequired(
            "sign in in the browser window".into()
        )));
        assert!(!send_refused(&session::Error::NoAppTab));
        assert!(!send_refused(&session::Error::NoFreshToken {
            scope: "https://graph.microsoft.com/Mail.Send".into(),
            detail: " (token refresh failed in teams: TypeError: Failed to fetch)".into(),
        }));
    }

    #[test]
    fn states_carry_read_and_flag_and_skip_what_lacks_them() {
        let body = json!({ "value": [
            { "id": "m1", "isRead": false, "flag": { "flagStatus": "flagged" } },
            { "id": "m2", "isRead": true, "flag": { "flagStatus": "notFlagged" } },
            { "id": "m3" }
        ]});
        assert_eq!(
            parse_states(&body),
            [
                MessageState {
                    id: "m1".into(),
                    is_read: false,
                    flagged: true
                },
                MessageState {
                    id: "m2".into(),
                    is_read: true,
                    flagged: false
                },
            ]
        );
    }

    #[test]
    fn a_reply_draft_keeps_outlooks_recipients_and_quote() {
        let draft = parse_draft(&json!({
            "id": "draft-1",
            "conversationId": "conv-1",
            "subject": "RE: Quarterly numbers",
            "toRecipients": [{ "emailAddress": { "name": "Ada Example", "address": "ada@example.com" } }],
            "ccRecipients": [],
            "bccRecipients": [],
            "body": { "contentType": "html", "content": "<p></p><hr><p>From: Ada</p>" }
        }))
        .unwrap();
        assert_eq!(draft.to[0].address, "ada@example.com");
        assert!(draft.body.html && draft.body.content.contains("<hr>"));
    }

    #[test]
    fn a_save_writes_every_recipient_list_and_an_html_body() {
        let content = DraftContent {
            subject: "Hello".into(),
            to: vec![MailAddress {
                name: "Ada".into(),
                address: "ada@example.com".into(),
            }],
            cc: Vec::new(),
            bcc: vec![MailAddress {
                name: String::new(),
                address: "grace@example.com".into(),
            }],
            html: "<p>Hi</p>".into(),
        };
        let body = content.body();
        assert_eq!(
            body["toRecipients"][0]["emailAddress"]["address"],
            "ada@example.com"
        );
        assert_eq!(body["bccRecipients"].as_array().unwrap().len(), 1);
        assert_eq!(body["ccRecipients"].as_array().unwrap().len(), 0);
        assert_eq!(body["body"]["contentType"], "html");
    }

    #[test]
    fn attachments_name_their_inline_pictures() {
        let found = parse_attachments(&json!({ "value": [
            { "id": "a1", "name": "chart.png", "contentType": "image/png", "size": 2048,
              "isInline": true, "contentId": "<chart@example>" },
            { "id": "a2", "name": "notes.pdf", "contentType": "application/pdf", "size": 9000,
              "isInline": false }
        ]}));
        assert_eq!(found[0].content_id.as_deref(), Some("chart@example"));
        assert!(found[1].content_id.is_none() && !found[1].is_inline);
    }

    #[test]
    fn uploads_go_to_outlook_only() {
        assert!(ensure_outlook_upload_url("https://outlook.office.com/api/v2.0/Users('x')/Messages('y')/AttachmentSessions('z')?authtoken=t").is_ok());
        assert!(ensure_outlook_upload_url("https://evil.example.com/upload").is_err());
        assert!(ensure_outlook_upload_url("http://outlook.office.com/upload").is_err());
        assert!(ensure_outlook_upload_url("https://user@outlook.office.com/upload").is_err());
    }

    fn message(id: &str) -> Value {
        json!({
            "id": id,
            "conversationId": "conv-1",
            "subject": "Quarterly numbers",
            "bodyPreview": "Here are the numbers",
            "from": { "emailAddress": { "name": "Ada Example", "address": "ada@example.com" } },
            "toRecipients": [
                { "emailAddress": { "name": "Grace Example", "address": "grace@example.com" } },
                { "emailAddress": {} }
            ],
            "ccRecipients": [],
            "receivedDateTime": "2026-12-20T09:30:00Z",
            "isRead": false,
            "flag": { "flagStatus": "flagged" },
            "hasAttachments": true,
            "importance": "high",
            "parentFolderId": "inbox-id",
            "webLink": "https://outlook.office365.com/owa/?ItemID=x",
            "isDraft": false
        })
    }

    #[test]
    fn reads_the_unread_count() {
        assert_eq!(
            parse_unread_count(&json!({ "unreadItemCount": 7 })),
            Some(7)
        );
        assert_eq!(parse_unread_count(&json!({})), None);
    }

    #[test]
    fn a_message_keeps_every_list_field() {
        let parsed = parse_message(&message("m1")).unwrap();
        assert_eq!(parsed.id, "m1");
        assert_eq!(parsed.conversation_id.as_deref(), Some("conv-1"));
        assert_eq!(parsed.folder_id, "inbox-id");
        assert_eq!(parsed.from.unwrap().name, "Ada Example");
        assert_eq!(parsed.to.len(), 1, "an empty recipient is dropped");
        assert!(!parsed.is_read && parsed.flagged && parsed.has_attachments);
        assert_eq!(parsed.importance, Importance::High);
        assert_eq!(parsed.received.to_rfc3339(), "2026-12-20T09:30:00+00:00");
    }

    #[test]
    fn a_delta_page_separates_removals_and_keeps_its_links() {
        let body = json!({
            "value": [message("m1"), { "id": "m2", "@removed": { "reason": "deleted" } }],
            "@odata.nextLink": "https://graph.microsoft.com/v1.0/me/mailFolders/x/messages/delta?$skiptoken=a"
        });
        let page = parse_delta_page(&body).unwrap();
        assert!(matches!(&page.changes[0], MailChange::Upsert(message) if message.id == "m1"));
        assert_eq!(page.changes[1], MailChange::Removed("m2".into()));
        assert!(page.next_link.is_some() && page.delta_link.is_none());
    }

    #[test]
    fn a_link_outside_graph_is_refused() {
        let body = json!({ "value": [], "@odata.deltaLink": "https://example.com/delta" });
        assert!(matches!(
            parse_delta_page(&body),
            Err(Error::ForeignNextLink)
        ));
    }

    #[test]
    fn updates_use_graph_field_names() {
        assert_eq!(MailUpdate::Read(true).body(), json!({ "isRead": true }));
        assert_eq!(
            MailUpdate::Flagged(false).body(),
            json!({ "flag": { "flagStatus": "notFlagged" } })
        );
    }

    #[test]
    fn urls_select_list_fields_and_filter_by_time() {
        let url = urls::mail_delta("f 1", MESSAGE_FIELDS, "2026-11-22T00:00:00Z");
        assert!(
            url.starts_with(
                "https://graph.microsoft.com/v1.0/me/mailFolders/f%201/messages/delta?"
            )
        );
        assert!(url.contains("$select=id,conversationId"));
        assert!(!url.contains("body,"), "no body in a list page");
        assert!(url.contains("$filter=receivedDateTime%20ge%202026-11-22T00:00:00Z"));
        assert!(url.contains("$orderby=receivedDateTime%20desc"));
        let request = paged_request(url);
        assert_eq!(
            request.headers,
            vec![(
                "Prefer".to_owned(),
                r#"IdType="ImmutableId", odata.maxpagesize=50"#.to_owned()
            )]
        );
        assert_eq!(
            WellKnownFolder::from_graph_name("sentitems"),
            Some(WellKnownFolder::Sent)
        );
    }

    #[test]
    fn search_asks_outlook_with_quoted_kql_and_reads_messages() {
        let url = crate::urls::mail_search(Some("inbox"), "id,subject", "budget from:priya", 25);
        assert!(url.ends_with(
            "/me/mailFolders/inbox/messages?$search=%22budget%20from%3Apriya%22&$select=id,subject&$top=25"
        ));
        assert!(
            crate::urls::mail_search(None, "id", "x", 5).contains("/v1.0/me/messages?$search=")
        );
        let page = serde_json::json!({"value": [{
            "id": "m1", "conversationId": "c1", "subject": "Budget", "bodyPreview": "p",
            "receivedDateTime": "2026-12-01T09:00:00Z", "isRead": false,
            "parentFolderId": "inbox"
        }]});
        let found = super::parse_search(&page);
        assert_eq!(found.len(), 1);
        assert_eq!(found[0].folder_id, "inbox");
    }
}
