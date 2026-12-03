# Claude Cloud sessions on this repo

This repo is only the AVNI Phone download page. App source lives elsewhere.

## Publish your progress to AVNI Toolbox (every turn that changes something)

AVNI Toolbox capture of Claude Cloud chats runs on the PC and stops when the PC is off.
So each Claude Cloud session publishes its own permitted progress into the existing tables
(Supabase project "Sehgal Hero"). No new tables, no new sync engine.

- `avni_toolbox_chats_meta`: one row, upsert on `chat_key`.
  `chat_key` = `Claude Code:<session id>` (session id from `get_session`), `platform` = `Claude Code`,
  `project` = `Cloud session (claude.ai/code)`, `url` = `https://claude.ai/code/<session id>`,
  `privacy_tier` = 2, `complete` = false until the work ends.
  No Drive copy yet: `drive_file_id` = '', `drive_path` = '', `chat_md_status` = `not_on_drive`.
- `avni_toolbox_chat_chunks`: the record in sections of at most ~800 characters,
  `chunk_id` = `<chat_key>#<seq>`, upsert on `chunk_id`; delete your own rows with a higher `seq`.
- `search_tsv` is generated with the `simple` dictionary: test with `plainto_tsquery('simple', ...)`.
- When the PC comes back, its own capture replaces these rows under the same key. That is expected.

Tier 2 only: no customer names, phone numbers, vehicle numbers or emails in the text, no credentials.
Keep the title free of the brain-bridge private words (for example audit, security, travel, customer),
or Tier 2 search hides it. Never write PC-owned rows such as `avni_live_pulse`.
