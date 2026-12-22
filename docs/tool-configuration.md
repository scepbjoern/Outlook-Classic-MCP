# Local MCP tool configuration

For the optional client-directed write policy, see [Approval workflow](approval-workflow.md).

By default, the server exposes all 38 Outlook tools. To restrict which MCP
operations are advertised and callable, create a **local user-specific JSON**
configuration file. No repository configuration is required.

## Config file location and startup

On Windows, the default is `%APPDATA%\outlook-classic-mcp\config.json`
(typically `C:\Users\<user>\AppData\Roaming\outlook-classic-mcp\config.json`).
On other platforms, it is `$XDG_CONFIG_HOME/outlook-classic-mcp/config.json`
or `~/.config/outlook-classic-mcp/config.json` when `XDG_CONFIG_HOME` is unset.
These paths refer to the machine **running the MCP server**, not the LLM host.

If the default file does not exist, the historic full tool set remains enabled.
To select a different file, set `OUTLOOK_MCP_CONFIG` **before** starting the
server. For example, in PowerShell:

```powershell
$env:OUTLOOK_MCP_CONFIG = 'C:\MCP-config\outlook-tools.json'
outlook-mcp
```

For MCP clients that launch the server, configure the variable in the client's
server environment. Restart the server process after editing the file. Reconnect
the client and request `tools/list` again to refresh its cached tool descriptions.
The running server keeps the policy it loaded at startup.

**Fail-closed startup:** An explicitly configured path that is missing,
unreadable or empty causes an error and process exit code 2. Any existing but
invalid default config also aborts startup **before Outlook is started**.
Unknown groups/tools/fields, duplicate JSON keys, unsupported versions, invalid
types, malformed JSON or invalid UTF-8 cause errors instead of being ignored.
Files are limited to 1 MiB.

## Format and precedence

This version 1 example disables mail deletion and the Rules group.

```json
{
  "version": 1,
  "tools": {
    "disabled_tools": ["outlook_delete_mail"],
    "disabled_groups": ["rules"]
  }
}
```

`version` is optional and defaults to `1`. The optional `tools` object
supports four case-sensitive arrays:

| Property | Meaning |
| --- | --- |
| `enabled_groups` | If present, restrict to these groups (group allowlist). |
| `disabled_groups` | Deny every tool within these groups. |
| `enabled_tools` | If present, restrict to these individual tools (tool allowlist). |
| `disabled_tools` | Deny these individual tools. |

**Precedence:** Both allowlists must permit a tool when both are provided (the
intersection). Either deny list overrides every allowlist. An omitted allowlist
imposes no restriction, while an explicitly empty allowlist `[]` permits
nothing. An empty deny list denies nothing. Tool-specific allowances **cannot**
override a denied group. If a name occurs in both allow and deny lists, denial
wins.

For example, this limits access to **read-only calendar tools** and account
discovery:

```json
{
  "version": 1,
  "tools": {
    "enabled_groups": ["calendar", "account"],
    "disabled_tools": [
      "outlook_create_event", "outlook_update_event",
      "outlook_delete_event", "outlook_respond_event"
    ]
  }
}
```

Supported groups: `mail`, `folders`, `calendar`, `contacts`, `tasks`,
`followups`, `reminders`, `categories`, `rules`, `out_of_office`, `account`. Prefix the names in
the [README Tools table](../README.md#tools) with `outlook_` when using them in a policy. The
authoritative tool inventory is `src/outlook_mcp/config.py`. If you add a tool
to the source code, add it to that inventory and update the registration tests;
an unlisted tool decorator otherwise rejects registration.

## Reminder tools

The `reminders` group contains three independently configurable tools. To enable only reminder listing, allow `outlook_list_reminders` and grant the account read access. To enable individual changes, also allow `outlook_preview_reminder_action` and `outlook_apply_reminder_action` and grant that account write access. Explicitly disabling the mail, calendar or tasks group disables these cross-item tools. [Preview, confirmation and provider limits](reminders.md)

## Due query coverage

The `followups` group registers one read-only tool, `outlook_query_due`. For a minimal discovery and due-query policy use `tools.enabled_tools = ["outlook_whoami", "outlook_query_due"]` and grant the intended accounts read access. An explicit denial of any of the `mail`, `tasks` or `calendar` groups disables this combined tool too. Individual tool denials continue to apply to the named operations.

Each call selects one delivery store. The server opens its To-Do and default Tasks folders, verifies the folder and each candidate's parent StoreID, and deduplicates by EntryID within that store. The To-Do view supplies the provider's indexed tasks and flagged mail. Local provider views determine coverage. An unavailable To-Do folder can leave only the default Tasks folder readable. Each source reports its own status. Separate archives, other stores and provider-specific custom fields are outside this search. [Store.GetDefaultFolder](https://learn.microsoft.com/en-us/office/vba/api/outlook.store.getdefaultfolder) · [Outlook folder types](https://learn.microsoft.com/en-us/office/vba/api/outlook.oldefaultfolders)

| Outlook class | Evidence used for an outstanding due item |
| --- | --- |
| `MailItem` | `IsMarkedAsTask` is true, native `PidTagFlagStatus` is 2 (active), `TaskCompletedDate` is empty, and `TaskDueDate` supplies a date. [Follow-up properties](https://learn.microsoft.com/en-us/office/vba/outlook/concepts/electronic-business-cards/setting-items-for-follow-up) · [Flag states](https://learn.microsoft.com/en-us/office/client-developer/outlook/mapi/pidtagflagstatus-canonical-property) |
| `TaskItem` | `Complete` is false and `DueDate` supplies a date. [TaskItem.Complete](https://learn.microsoft.com/en-us/office/vba/api/outlook.taskitem.complete) · [TaskItem.DueDate](https://learn.microsoft.com/en-us/office/vba/api/outlook.taskitem.duedate) |
| `AppointmentItem` | The query reads each current reminder's associated item, verifies its store and applies calendar privacy before reading alert details. Only appointments permitted full detail contribute rows. Private titles are omitted even under full access. Series masters contribute neither title nor appointment start. [Application.Reminders](https://learn.microsoft.com/en-us/office/vba/api/outlook.application.reminders) · [Reminder.Item](https://learn.microsoft.com/en-us/office/vba/api/outlook.reminder.item) |

Calendar dates use the next reminder time. A visible reminder remains active after the appointment ends. An invisible current reminder with a next time later than its original time is reported as snoozed, an unchanged time as scheduled, and an unavailable original time as pending. A dismissal removes the current alert from the results once Outlook updates its collection. Outlook supplies a current snapshot and no dismissal history. [Visibility](https://learn.microsoft.com/en-us/office/vba/api/outlook.reminder.isvisible) · [Next reminder](https://learn.microsoft.com/en-us/office/vba/api/outlook.reminder.nextreminderdate) · [Original reminder](https://learn.microsoft.com/en-us/office/vba/api/outlook.reminder.originalreminderdate)

The tool compares the local date fields supplied by Outlook. Null and Outlook's empty date (4501-01-01) count as undated. Completed and undated items are omitted. Unreadable due or completion fields make the source partial. Returned mail and task subjects are null for private or unknown sensitivity. The query reads no message bodies. [Outlook flag date defaults](https://learn.microsoft.com/en-us/office/vba/api/outlook.olmarkinterval) · [Agent usage and pagination](../skills/outlook/references/tools.md#outlook_query_due)

## Account selection and migration

Existing tool-only files use version 1, including files with no version field.
To add account permissions, set `version` to `2`, keep your `tools` settings
and add an `accounts` object. Both versions reject unknown properties. An
older server rejects version 2. On downgrade, restore the original tool-only
file and review the older server's mailbox access before starting it.

```json
{
  "version": 2,
  "tools": {"disabled_tools": ["outlook_delete_mail"]},
  "accounts": {
    "read": ["alpha@example.test", "beta@example.test"],
    "write": ["beta@example.test"]
  }
}
```

| Policy | One account loaded | Several accounts loaded |
| --- | --- | --- |
| Missing default file or version 1 | The sole account has read and write access. Selection is optional. | Mailbox operations require a version 2 policy. |
| Version 2 | The sole account is selected automatically. Its configured permissions apply. | Each call requires an explicit selector and the appropriate permissions. |

Version 2 requires `accounts`. Omitted or empty `read` and `write` lists grant
zero permissions for that access type. Each entry is an exact SMTP address.
The server validates the entire JSON file before starting COM. It checks
account membership, uniqueness and delivery-store identity against Outlook
during each call. An address absent from the loaded profile grants no access.

Call `outlook_whoami` for accessible accounts, their permissions and StoreIDs.
Pass `account` (SMTP address) or `store_id` (delivery StoreID). When supplied
together, both must identify the same unique account. Duplicate addresses
and shared delivery stores are ambiguous. Multiple accounts always require
a selector, even if only one is authorized. Use the `store_id` returned with an
`entry_id` for later operations. A move can produce a new EntryID.

Reading mailbox data, including saving attachments to disk, requires read
access. Creating mail or drafts, events, folders and tasks, updating event
fields and completing tasks require write access. Mail replies, forwarding,
moving, deletion and marking, meeting responses, event deletion, setting
categories and toggling rules require both rights because these actions also
return or transmit information about existing items.

## Drafts with sending disabled

Copy the [draft-only example policy](../examples/config.example.json) to the
local config path and replace `b@example.test` with the intended account.
Its version 2 allowlist exposes only `outlook_whoami` and `outlook_draft_mail`.
Only the named account has write access. After restarting the server and
reconnecting, verify those two names with `tools/list`. Send, reply and
forward are unavailable even to a caller using their names directly.

For the default preview workflow, configure the interactive client to prompt for each `outlook_draft_mail` call.
For Codex, set `approval_mode = "prompt"` under
`[mcp_servers.outlook.tools.outlook_draft_mail]` for a server named `outlook`.
Show the account, To/Cc/Bcc, subject, body, attachments and any formatting,
signature or importance options. Ask to save one draft in that account.
Call once after approval of the exact preview. On cancellation stop before the
call, and on edits request approval of the revised preview. The client owns this
confirmation. A direct MCP caller with the configured write permission can save
a draft without a human prompt.

A successful call returns `status: "saved_to_drafts"`, `local_outcome: "saved"`,
the local `entry_id`, `store_id` and `subject`, and `exchange_sync: "unverified"`.
If a save or receipt is uncertain, inspect the selected account's Drafts in
Outlook before considering a retry. Existing clients can continue to use
`outlook_send_mail(save_only=true)` when that tool is enabled.

For native responses, add `outlook_draft_reply` and/or `outlook_draft_forward` individually to `tools.enabled_tools` and grant the selected account both `accounts.read` and `accounts.write`. Keep `outlook_send_mail`, `outlook_reply_mail` and `outlook_forward_mail` outside the allowlist. Configure client approval for each new tool, restart the server, reconnect and verify the advertised names. Supply the source message's StoreID and EntryID. Expose discovery or source-reading tools separately if the workflow needs them.

In a profile with two delivery stores, native response drafts are available only for a source in the profile's default delivery store. For a source in the other store, report the limitation and stop before opening the message. Do not switch the source to the default account or substitute a newly composed message.

Outlook's native response methods take the source message and return a new mail item. None accepts a destination folder. For a new item, `Save()` can use the default folder for its type. [Reply](https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.reply%28method%29), [ReplyAll](https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.replyall%28method%29), [Forward](https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.forward%28method%29), [Save](https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.save)

Selecting the account's Drafts folder gives the caller a folder reference. The response's `Parent` is read-only, and `SendUsingAccount` selects the sending account. Neither binds the first write to that folder. [Store.GetDefaultFolder](https://learn.microsoft.com/en-us/office/vba/api/outlook.store.getdefaultfolder), [Parent](https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.parent), [SendUsingAccount](https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.sendusingaccount)

`Move(destination)` specifies the final folder. Microsoft gives no guarantee about where an unsaved response is first persisted during a move, including when the call fails. Moving after a save would already have allowed a write to the default store. Folder-scoped `Items.Add` creates a separate item. Creating an item from an Outlook template also creates a new message and has no documented guarantee of preserving the native response relationship. [Move](https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.move), [Items.Add](https://learn.microsoft.com/en-us/office/vba/api/outlook.items.add), [CreateItemFromTemplate](https://learn.microsoft.com/en-us/office/vba/api/outlook.application.createitemfromtemplate)

Outlook must provide a new unsent response in that store's default Drafts folder. The tool checks the parent folder and bound sender before saving, then reopens the saved EntryID in that store to verify the folder, sender and unsent state. If Outlook supplies another folder or the destination cannot be verified, the tool declines the save. After a save with an uncertain outcome, inspect Drafts before issuing a new request.

## Calendar privacy

After upgrading and restarting, a missing config, version 1 (including an
omitted version), and existing version 2 files all default to `busy_only`.
The new setting governs results from native calendar appointments. Tool
registration and account read/write permissions still apply independently.

| Effective mode | Native Private (2) | Unreliable or unknown sensitivity |
| --- | --- | --- |
| `busy_only` (default) | “Appointment”, start, end and busy status only | Same |
| `exclude` | Omitted from calendar lists. Direct detail returns the same error as a missing item. | Same |
| `full` | Full fields, including subject, ID and body where provided by the tool | Availability only |

To restore the previous detail view for **known** private appointments in a
single-account installation, add `"calendar_privacy": {"default": "full"}`
to the existing file. To configure individual accounts, use version 2.
For example, this configuration grants both stores read access, permits edits
in one, and hides private appointments in the other.

```json
{
  "version": 2,
  "accounts": {
    "read": ["alpha@example.test", "beta@example.test"],
    "write": ["alpha@example.test"]
  },
  "calendar_privacy": {
    "default": "busy_only",
    "accounts": {"beta@example.test": "exclude"}
  }
}
```

The per-account key is the exact SMTP address of the authorized delivery
store, matched with the same case rules as account permissions. Selection
by StoreID uses the same policy. A global `exclude` takes precedence over
every override. Invalid settings abort startup. Older server versions reject
the new configuration field. Review the older version's disclosure behaviour
before downgrading.

The availability record has exactly four fields. `busy_status` uses Outlook's
codes 0 (free), 1 (tentative), 2 (busy), 3 (out of office) and 4 (working
elsewhere). Unreadable availability values are `null`. The list envelope
identifies the selected store and requested date range. Its count and limit
apply only to visible rows. Under `exclude`, raw folder item and unread totals
are also suppressed because mixed folders can contain hidden appointments.

Each expanded occurrence or exception uses its own sensitivity. With an
occurrence selector the server classifies the resolved instance. A legacy
detail read by EntryID may describe the series master.
Its disclosure is limited by the strictest live exception. Inaccessible
recurrence information triggers the unknown-sensitivity fallback.
[Outlook recurrence exceptions](https://learn.microsoft.com/en-us/office/vba/api/outlook.recurrencepattern.exceptions)

Create, edit, delete, meeting-response and category operations on protected
appointments return a status acknowledgement. A `busy_only` create also
returns the availability fields. Write permission still allows an explicit
change of sensitivity, including removing the Private flag. Subsequent reads
use the new classification. Assigning a color category named “Privat” has no
effect on classification. Separately stored meeting requests in mail folders
follow the mail tools' permissions.

## Outlook provider behaviour

- Each account maps to its delivery store in the loaded MAPI profile. Separate profiles require separate Outlook sessions. Archive PSTs and delegate-only stores without an account mapping cannot be selected.
- Calendar events, mail drafts and tasks are created in the selected store's corresponding folder. Sending binds the Outlook account. Use exact SMTP recipient addresses in multi-account profiles. Item lookup supplies the StoreID and verifies the returned parent folder before accessing the item.
- Folder paths and move destinations stay within the selected store. Prefixing a path with a store display name cannot select a different account.
- Saved contacts come from the selected store. Exchange directory search compares the provider section UID of the store with that of each Global Address List. An unavailable or ambiguous match leaves `searched_directory` false. Outlook's Ctrl+K name resolver is available only in a single-account, single-store profile. [Microsoft's store-specific address list lookup](https://learn.microsoft.com/en-us/office/vba/outlook/concepts/address-book/identify-the-global-address-list-or-a-set-of-address-lists-with-a-store)
- Category listing uses the selected Exchange mailbox. Other providers require a single-account, single-store profile because secondary providers can return the primary category list. [Microsoft's Store.Categories reference](https://learn.microsoft.com/en-us/office/vba/api/outlook.store.categories)
- Rules use the selected store's rule collection. Enabling a rule in a multi-account or multi-store profile requires inspectable, mailbox-local actions. Move and copy destinations must belong to the same store. OOO reads the selected store's provider property and reports `unknown` if unavailable.
- If Outlook disconnects during a write, inspect the selected store before retrying. A provider may have completed part of the operation, such as saving a meeting before sending its invitation.

## Security boundary

Disallowed tools are filtered **at registration time** and are absent from MCP
`tools/list`. Direct calls to those names cannot invoke Outlook operations.
MCP App resources are static and may still display controls for disabled tools;
those controls cannot invoke unregistered tools.

The server checks account rights on every registered mailbox operation. To allow
calendar reads and event creation only, use a version 2 policy with
`tools.enabled_tools` set to `outlook_whoami`, `outlook_list_events`,
`outlook_get_event` and `outlook_create_event`. Give write access only to
the account intended for new events. Keep the account lists local.

Interactive clients can show the proposed event and ask for one-time approval.
In [Codex](https://learn.chatgpt.com/docs/extend/mcp), set
`mcp_servers.<id>.tools.outlook_create_event.approval_mode` to `"prompt"`
and use human review for the call. A client calling the server directly can
create events in a write-authorized account without that prompt. Enabling
`outlook_create_event` also permits invitations and recurring events. The
tool allowlist filters names only. Server-side approval for individual actions
is discussed in [issue #3](https://github.com/scepbjoern/Outlook-Classic-MCP/issues/3).

Allowed tool outputs may also be transmitted to the MCP client or its LLM
provider; running the COM bridge locally does not prevent that.

Whoever can edit, replace or remove the policy or change the server environment
can change the tool set at the next startup. For a mandatory policy, set
`OUTLOOK_MCP_CONFIG` explicitly so a missing file stops startup. Protect the
file, its parent directory and the client's launch settings with local filesystem
permissions. Store personal policies in an untracked location. Never commit
personal mailbox names, customer identities, credentials or secrets into an
example configuration.
