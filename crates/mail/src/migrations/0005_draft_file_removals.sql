-- Files the user took off a draft that are still on Outlook's copy: the next save removes them
-- there, and no draft is sent while one is left.
CREATE TABLE draft_file_removals (
    draft_id TEXT NOT NULL REFERENCES drafts (local_id) ON DELETE CASCADE,
    attachment_id TEXT NOT NULL,
    PRIMARY KEY (draft_id, attachment_id)
);
