# Changelog

All notable changes to this project are listed here. Versions follow [Semantic Versioning](https://semver.org/).

## 0.9.0 (2026-12-25)

Includes a security fix. Upgrade recommended if you use sender rules. The index is rebuilt once on the first call.

- Privacy filter: a sender rule could miss a message when the sender's display name had brackets, an `@`, a parenthesis or a quote outside quotation marks, for example `Atención [Madrid] <info@bank.example>`. Names with accents travel encoded, and decoding them always leaves them that way. Python's parser gives up on such a header, so no address was compared with the rules. Up to 0.8.0 those messages were indexed and could be read. The rules now check every address the header can be read as, before and after decoding, including one written in the display name. The same change gives `reply` the right recipient for those messages.
- New `view_image` tool: shows the assistant a picture received by mail (PNG, JPEG, GIF or WebP, up to 7 MB and 8,000 pixels a side). `get_message` now says how many small pictures the text has, and `view_image` takes them as `p1`, `p2`...
- New `find_contact` tool: the addresses of a person from the headers of the indexed mail, those the user has written to first. Addresses covered by a sender rule are left out.
- New `pending_replies` tool: conversations whose last message waits for the user's answer, and those the user wrote and nobody answered. Newsletters, lists and automatic mail are left out.
- New `open_message` tool: shows a message in Thunderbird, which may mark it as read. Until now no tool could change that.
- Body rules also look at the file names of the small pictures inside the text.
- Add `mcp__thunderbird__open_message` to your client's "ask" rules, and the other three next to the reading tools if you let those run freely.

## 0.8.0 (2026-12-25)

- Pictures inside the text: `compose` and `reply` take a new `images` list of file paths, and the marks `[image 1]`, `[image 2]`... in the text say where each one goes. `[image 1, 400px]` sets the width it is shown at; without it, a picture is shown at its own width up to 600 pixels. A picture without a mark goes below the text, above the quote in a reply. PNG, JPEG, GIF and WebP are accepted, up to 10 MB each.
- The files follow the attachment rules (`attachment_dirs`, `allow_any_path`, `never_attach` and what is always refused). They must also start like a real picture, whatever their name says. The answer of the tool and `audit.log` name every embedded file, because Thunderbird does not list them in the attachment bar.
- `compose` with pictures opens from a draft file, as `reply` with attachments already did, so it has no limit on the length of the text. Without pictures it works as before.
- The tools now say that Thunderbird adds no automatic signature to a window opened from a draft file, and warn when the message takes more than 20 MB.
- Marks are read only in the text the assistant writes. The same characters in the quoted original stay as text.

## 0.7.0 (2026-11-30)

- A reply with attachments now opens with the text, the quote and the files all in the window. The server writes the reply as an unsent draft (an `.eml` file with `X-Unsent: 1`, the recipients, `In-Reply-To` and `References`, an HTML body and the attachments) and opens it with `thunderbird -file`, which Thunderbird 160 opens as a draft in a compose window. Until now such a reply used Thunderbird's own reply window, which drops the text, and left the text on the clipboard, where it was lost as soon as anything else was copied.
- Draft files go to a `thunderbird-local-mcp-drafts` folder in the system's temporary folder, not the data folder: an MCP client that runs the server inside an app package (Claude Desktop on Windows) can keep new folders under `%LOCALAPPDATA%` out of Thunderbird's sight. Drafts older than a day are deleted when the next one is written.
- The draft's `From` is your own address that the original was sent to, so Thunderbird picks the same identity as its Reply button.
- A reply with attachments no longer marks the original as replied, the same as a reply without them.
- Message ids from the original that are not one plain token are left out of `In-Reply-To` and `References`.
- The clipboard code is gone; `reply` no longer touches the clipboard.

## 0.6.0 (2026-11-26)

- Attachments from any folder: `allow_any_path = true` in `[compose]` lets `compose`, `reply` and `forward` attach files from anywhere. It stays off by default, as does `attachment_dirs`.
- More files are always refused, in every mode: hidden files and folders anywhere in the path when any path is allowed, credential stores (rclone, Windows credentials and keys, macOS keychains), browser profiles, key and password files by extension or name (`.pem`, `.p12`, `.pfx`, `.ppk`, `.kdbx`, `id_ed25519`...), and any file that starts with a private key block. `.key` files are judged by their content, since Keynote uses that extension.
- New `[compose] never_attach` list of folders that are never attached from.
- `config.toml` is read again whenever it changes, so edits apply on the next call without restarting; new exclusion rules rebuild the index on their own. If the file has a mistake, the last good settings stay in use and the tool output says so.
- Refusals say what to change, for example which line to add to `config.toml`.

## 0.5.0 (2026-11-26)

- `reply` opens with the assistant's text already in the window. Without attachments it builds a `mailto:` reply with `In-Reply-To` and `References` (Thunderbird 160 keeps them, so the reply stays in the conversation), the recipients (`Reply-To` or sender, plus To and Cc for a reply to all, minus the user's own addresses from `prefs.js`) and, below a header line, the original quoted as Thunderbird's Reply button quotes it: an HTML body (`html-body`) with a `blockquote type="cite"`, nested once more for each earlier quote level. A `format=flowed` original is unwrapped first, and lines that were only typed with a `>` stay text. A quote passed as plain text arrived as literal `>` characters, because Thunderbird space-stuffs such lines when it sends `format=flowed`. The original is not marked as replied in this mode.
- A reply with attachments still uses Thunderbird's own reply window, the only one that takes attachments, with the text on the clipboard.
- New `[compose] reply_header` setting for the line above the quote, with `{date}`, `{time}` and `{sender}`.
- Long originals are quoted only in part so the window still opens; the reply text is never cut.
- New `save_attachment` tool: writes an attachment as the original file into the folder set in the new `[attachments] save_dir` setting (off until set). It never overwrites, cleans the sender's file name (folders, reserved names, hidden dot-files, bidirectional overrides), marks the file as downloaded from the Internet on Windows, refuses excluded messages and, like `read_attachment`, attachments whose text matches a body rule. Add `mcp__thunderbird__save_attachment` to your client's "ask" rules.

## 0.4.0 (2026-11-25)

- New `reply` tool: opens Thunderbird's own reply window for a message id, so the reply stays in the same conversation, quotes the original and is marked as replied once sent. Reply-all by default, sender only on request, attachments from allowed folders. Thunderbird drops text passed to a reply window, so the reply text is copied to the clipboard for the user to paste.
- New `forward` tool: opens Thunderbird's forward window with the original attached as an `.eml` file (its attachments inside), the user's text in the body, and extra files from allowed folders.
- Both refuse messages excluded by the privacy filter and messages that only have a provisional id.
- A refused call no longer writes the text of the message being written to `audit.log`; only its length is logged.
- Add `mcp__thunderbird__reply` and `mcp__thunderbird__forward` to your client's "ask" rules, next to `compose`.

## 0.3.0 (2026-11-25)

Security release, from a review of 0.2.0. Upgrade recommended. The index is rebuilt once on the first call, because the filter now excludes more.

- Privacy filter: sender and subject rules also apply to messages forwarded as attachments, and a message carrying an excluded one is excluded as a whole. Body rules also apply to every text part (forwarded ones included) and to attachment names. In 0.2.0 an excluded invitation forwarded by a colleague, or a confidential text sent only as an attachment, could be read with `read_attachment`.
- `read_attachment` checks that the message it reads from the mailbox is the one that was indexed (exact Message-ID, or sender, subject and date when there is none), runs the filter on it again, and refuses to show attachment text that matches a body rule. In 0.2.0, after a compaction, an excluded message could be read through the id of another one that had no Message-ID.
- `compose` no longer takes `thunderbird` from the current folder or from a relative `PATH` entry, and on Windows accepts only `thunderbird.exe`. In 0.2.0, with an MCP client that does not set `NoDefaultCurrentDirectoryInExePath`, a `thunderbird.bat` in the folder the client started from ran on the first `compose`.
- Output: headers, bodies and attachment text sit between markers with a random tag that changes on every call, so an email cannot fake the end of its own block. Control characters and bidirectional overrides are removed from everything returned.
- `list_folders` gives the number of excluded folders, not their names.
- On Linux and macOS the data folder (index and log) is made `700` and the config created by `--init` `600`.
- Limits against malformed attachments: Office files that would inflate past 200 MB are refused, PDFs are read up to 2,000 pages, and HTML is cut at one million characters before parsing.
- The reading tools are annotated `openWorldHint: true`, since they return text written by others.
- README: install pinned to a release tag; a warning about letting reading tools and internet tools both run without asking; `SECURITY.md` with how to report a vulnerability. CI actions pinned by commit and Dependabot configured.

## 0.2.0 (2026-11-23)

- `compose` can attach local files (`attachments`: a list of absolute paths). Attachments are off until you list folders in the new `[compose] attachment_dirs` setting. Even inside those folders, hidden files and folders, the Thunderbird profile and the server's own files (config, index and log) are refused, and links are resolved before the check.
- Configurations written for 0.1.0 keep working: without a `[compose]` section, attachments stay off.

## 0.1.0 (2026-11-21)

First public release.

- Six tools: `list_folders`, `search`, `get_message`, `get_thread`, `read_attachment` and `compose`.
- Reads Thunderbird's mbox files and `.msf` summaries (own Mork reader) without writing to the profile.
- Privacy filter by folder, sender, subject, body and whole conversation, applied before indexing.
- SQLite FTS5 index with accent-insensitive search and incremental refresh.
- Text extraction from PDF, DOCX, XLSX and plain-text attachments.
- `--init`, `--report`, `--rebuild` and `--version` on the command line.
- Profile, executable, configuration and data locations for Windows, Linux and macOS.
