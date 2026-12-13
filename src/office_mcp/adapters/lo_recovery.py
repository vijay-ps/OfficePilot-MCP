"""Worker-side recovery guarded by document modification events and undo titles."""
from uuid import uuid4

_STATES = []


def state_for(doc):
    for known, state in _STATES:
        if known == doc:
            return state
    import unohelper
    from com.sun.star.util import XModifyListener

    class State(unohelper.Base, XModifyListener):
        revision = 0
        record = None
        disposed = False

        def modified(self, event):
            self.revision += 1

        def disposing(self, event):
            self.disposed = True
            self.record = None

    state = State()
    doc.addModifyListener(state)
    _STATES.append((doc, state))
    return state


def forget_document(doc):
    for known, state in _STATES:
        if known == doc and not state.disposed:
            doc.removeModifyListener(state)
    _STATES[:] = [entry for entry in _STATES if entry[0] != doc]


def mutate(doc, request, operation):
    state = state_for(doc)
    state.record = None
    manager = doc.getUndoManager()
    title = 'Office MCP ' + uuid4().hex
    manager.enterUndoContext(title)
    try:
        result = operation(doc, request)
    finally:
        manager.leaveUndoContext()
    if result.get('ok'):
        native = manager.isUndoPossible() and manager.getCurrentUndoActionTitle() == title
        state.record = (state.revision, title, native)
        result['undo_available'] = native
    return result


def undo(doc, request):
    state = state_for(doc)
    record = state.record
    if record is None or state.disposed:
        return unavailable('No recoverable server operation remains.')
    revision, title, native = record
    manager = doc.getUndoManager()
    if state.revision != revision:
        return unavailable('Document changed after the server operation; refusing to undo later edits.')
    if not native or not manager.isUndoPossible() or manager.getCurrentUndoActionTitle() != title:
        return unavailable('The server operation is no longer the current undo action.')
    state.record = None
    manager.undo()
    return {'ok': True, 'undone': True}


def unavailable(message):
    return {'ok': False, 'error_code': 'UNDO_UNAVAILABLE', 'message': message}
