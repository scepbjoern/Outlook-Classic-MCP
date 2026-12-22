"""Native response saves through registered tools against two synthetic stores."""
from types import SimpleNamespace
from unittest.mock import MagicMock, call

import pytest

from outlook_mcp.constants import OL_CLASS_MAIL, OL_FOLDER_DRAFTS, OL_FORMAT_HTML, OL_FORMAT_PLAIN
from tests.test_mailbox import make_profile, registered


@pytest.fixture
def profile():
    ns = make_profile()
    ns.DefaultStore = ns.Stores[1]
    folder = ns.Stores[1].GetDefaultFolder.return_value
    folder.EntryID = "drafts-b"
    source = MagicMock(Class=OL_CLASS_MAIL, Parent=SimpleNamespace(StoreID="store-b"),
                       EntryID="source", Subject="Thread")
    draft = MagicMock(Class=OL_CLASS_MAIL, Parent=folder, EntryID="", Sent=False, Submitted=False,
                      BodyFormat=OL_FORMAT_HTML, HTMLBody="<BODY>quoted</BODY>", To="native recipient")
    draft.Save.side_effect = lambda: setattr(draft, "EntryID", "saved")
    saved = MagicMock(Class=OL_CLASS_MAIL, Parent=folder, EntryID="saved", Sent=False, Submitted=False,
                      Subject="Native subject", SendUsingAccount=ns.Accounts[1])
    for method in (source.Reply, source.ReplyAll, source.Forward):
        method.return_value = draft
    ns.GetItemFromID.side_effect = lambda key, store: {"source": source, "saved": saved}[key]
    yield ns, source, draft, saved
    for item in (source, draft, saved):
        item.Send.assert_not_called()
        item.Move.assert_not_called()
        item.Delete.assert_not_called()
    source.Save.assert_not_called()
    saved.Save.assert_not_called()
    ns.Stores[0].GetDefaultFolder.assert_not_called()
    ns.GetDefaultFolder.assert_not_called()


@pytest.mark.parametrize("method,tool,args", [
    ("Reply", "draft_reply", {}), ("ReplyAll", "draft_reply", {"reply_all": True}),
    ("Forward", "draft_forward", {"to": ["guest@example.test"], "cc": ["cc@example.test"]}),
])
def test_native_response(method, tool, args, profile):
    ns, source, draft, saved = profile
    draft.Attachments = ["original.txt"] if method == "Forward" else []
    draft.ConversationID = "native thread"
    if method == "Forward":
        draft.BodyFormat, draft.Body = OL_FORMAT_PLAIN, "quoted"
    result = registered(ns)(tool, store_id="store-b", entry_id="source", body="<hello>", **args)
    assert source.method_calls == [getattr(call, method)()]
    ns.Stores[1].GetDefaultFolder.assert_called_once_with(OL_FOLDER_DRAFTS)
    assert ns.GetItemFromID.call_args_list == [call("source", "store-b"), call("saved", "store-b")]
    draft.Save.assert_called_once_with()
    assert draft.SendUsingAccount is ns.Accounts[1]
    assert draft.ConversationID == "native thread"
    if method == "Forward":
        assert draft.To == "guest@example.test" and draft.CC == "cc@example.test"
        assert draft.Body == "<hello>\r\n\r\nquoted"
        assert draft.Attachments == ["original.txt"]
    else:
        assert draft.HTMLBody == "<BODY>&lt;hello&gt;<br><br>quoted</BODY>"
        assert draft.To == "native recipient"
    assert result == {
        "status": "saved_to_drafts", "local_outcome": "saved", "sent": False,
        "source_entry_id": "source", "entry_id": "saved", "store_id": "store-b",
        "subject": "Native subject", "exchange_sync": "unverified",
    }


@pytest.mark.parametrize("tool,fields", [("draft_reply", {}), ("draft_forward", {"to": ["a@example.test"]})])
@pytest.mark.parametrize("read,write", [((), ("b",)), (("b",), ())])
def test_needs_read_and_write(profile, tool, fields, read, write):
    ns, source, draft, saved = profile
    with pytest.raises(Exception, match="does not grant read and write"):
        registered(ns, read=read, write=write)(tool, store_id="store-b", entry_id="source",
                                               body="note", **fields)
    ns.GetItemFromID.assert_not_called()
    draft.Save.assert_not_called()


@pytest.mark.parametrize("default,selected", [(0, 1), (1, 0)])
@pytest.mark.parametrize("tool,fields", [
    ("draft_reply", {}), ("draft_reply", {"reply_all": True}),
    ("draft_forward", {"to": ["a@example.test"]}),
])
def test_nondefault_store_rejected_before_source_lookup(profile, default, selected, tool, fields):
    ns, source, draft, _ = profile
    ns.DefaultStore = ns.Stores[default]
    invoke = registered(ns, read=("a", "b"), write=("a", "b"))
    with pytest.raises(Exception, match="outside the profile's default store"):
        invoke(tool, store_id=ns.Stores[selected].StoreID, entry_id="source", body="note", **fields)
    ns.GetItemFromID.assert_not_called()
    for store in ns.Stores:
        store.GetDefaultFolder.assert_not_called()
    assert source.method_calls == []
    assert draft.method_calls == []


@pytest.mark.parametrize("problem,error", [
    ("source_id", "different source"),
    ("source_store", "outside the selected store"), ("source_class", "different type"),
    ("draft_store", "outside the selected store"), ("draft_folder", "Drafts folder"),
    ("submitted", "unsent mail"), ("rtf", "body format"), ("existing", "new response"),
])
def test_rejects_unverified_target_before_save(profile, problem, error):
    ns, source, draft, saved = profile
    if problem == "source_id":
        source.EntryID = "other"
    elif problem == "source_store":
        source.Parent.StoreID = "store-a"
    elif problem == "source_class":
        source.Class = 53
    elif problem == "draft_store":
        draft.Parent = SimpleNamespace(StoreID="store-a", EntryID="drafts-b")
    elif problem == "draft_folder":
        draft.Parent = SimpleNamespace(StoreID="store-b", EntryID="inbox")
    elif problem == "submitted":
        draft.Submitted = True
    elif problem == "rtf":
        draft.BodyFormat = 3
    else:
        draft.EntryID = "source"
    with pytest.raises(Exception, match=error):
        registered(ns)("draft_reply", store_id="store-b", entry_id="source", body="note")
    draft.Save.assert_not_called()


@pytest.mark.parametrize("problem", ["save", "missing_id", "wrong_id", "folder", "store", "sender",
                                     "sent", "submitted", "unknown_state"])
def test_uncertain_save_or_readback(profile, problem):
    ns, source, draft, saved = profile
    if problem == "save":
        draft.Save.side_effect = RuntimeError("lost acknowledgment")
    elif problem == "missing_id":
        draft.Save.side_effect = None
    elif problem == "wrong_id":
        saved.EntryID = "source"
    elif problem == "folder":
        saved.Parent = SimpleNamespace(StoreID="store-b", EntryID="sent")
    elif problem == "store":
        saved.Parent = SimpleNamespace(StoreID="store-a", EntryID="drafts-b")
    elif problem == "sender":
        saved.SendUsingAccount = ns.Accounts[0]
    elif problem == "sent":
        saved.Sent = True
    elif problem == "unknown_state":
        saved.Sent = None
    else:
        saved.Submitted = True
    with pytest.raises(Exception, match="outcome is unknown.*Do not repeat"):
        registered(ns)("draft_forward", store_id="store-b", entry_id="source", to=["a@example.test"])
    draft.Save.assert_called_once_with()
    source.Forward.assert_called_once_with()
