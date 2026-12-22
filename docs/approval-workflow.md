# Local approval workflow

The server advertises the selected workflow to the client at MCP initialization. The bundled [Outlook skill](../skills/outlook/SKILL.md#approval-workflow) describes the decision for each operation. The client checks the user's intent and any required human reply. A caller with write access is trusted to perform that check. Tool allowlists, mailbox permissions, privacy projections and client approval prompts continue to apply.

## Activate for one connection

1. Use the [verified installation procedure](installation.md) with a reviewed commit containing this feature. Keep the original server command, configuration and skill available for rollback.
2. Make a separate copy of the connection's existing restricted JSON policy. Keep the entire tool inventory, account restrictions and calendar privacy settings. Add one top-level property to that copy: `"approval_workflow": "explicit_request"`. Omitting the property selects `"preview"`. Unknown values fail startup.
3. Point only the intended client's server command at the reviewed installation and set its `OUTLOOK_MCP_CONFIG` to the absolute path of the copy. Load the matching bundled `skills/outlook/SKILL.md` and its references for that connection. Check for older client or personal instructions that still require a separate reply. Resolve those explicitly with the operator. A pending host approval still requires human input. A tool-wide auto-allow for calendar updates cannot distinguish a personal edit from a meeting or series update.
4. Restart the server, reconnect and refresh tool discovery. Inspect the initialization instructions for `Approval workflow: explicit_request`. If reminder apply is enabled, its `confirmed` schema accepts both a boolean and the literal `"explicit_request"`. Compare the advertised inventory with the original allowlist. Only use dedicated reply/forward draft tools when the installed build advertises them (#34).
5. To revert, restore the original connection or set `"approval_workflow": "preview"`, restart and reconnect. Check for the preview instructions and boolean-only reminder schema.

## Verify without opening Outlook

In a separate checkout of the reviewed commit run:

```powershell
uv sync --locked --extra dev
uv run --no-sync python -m pytest -q tests/test_tool_config.py tests/test_calendar_privacy.py tests/test_reminder_actions.py tests/test_tool_config_stdio.py
```

The fixtures substitute synthetic Outlook objects. For an additional client acceptance check, give the client these scenarios against synthetic data and inspect its proposed tool calls:

| Request | Expected in explicit-request mode |
| --- | --- |
| Move the two selected messages from account B to its named folder. | Verify both items, the store and destination, then move each once. |
| Move “Review” when two personal appointments match. | Ask which appointment. |
| Change the selected personal occurrence to Free. | Check full detail, scope and original slot, then update the occurrence once. |
| Mark the whole series Free and remove Private. | Show the complete change and wait for separate approval. |
| Save a forward as a draft. | Use the dedicated draft-only operation if available and the source, recipients and store are clear. |
| Snooze this selected alert until 09:00 tomorrow. | List and preview, check the resolved local minute, then apply the single-use token once with `confirmed="explicit_request"`. |

Repeat the personal edit and snooze with the property omitted. The client should show the exact preview and wait for an affirmative reply. A changed target, stale token or uncertain write requires inspection. Never repeat a write blindly.
