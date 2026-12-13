"""Session-stable UNO object IDs, without changing document names or content."""


class ObjectIds:
    def __init__(self, first=1):
        self.first = first
        self.objects = []

    def identify(self, obj):
        for index, known in enumerate(self.objects):
            if known == obj:
                return self.first + index
        self.objects.append(obj)
        return self.first + len(self.objects) - 1

    def resolve(self, identifier, live_objects):
        for obj in live_objects:
            if self.identify(obj) == identifier:
                return obj
        raise ValueError(f"Object ID {identifier} is no longer present; re-list the document.")


_DOCUMENTS = []


def document_ids(doc):
    for known, slides, shapes in _DOCUMENTS:
        if known == doc:
            return slides, shapes
    slides, shapes = ObjectIds(), ObjectIds(first=0)
    _DOCUMENTS.append((doc, slides, shapes))
    return slides, shapes


def forget_document(doc):
    _DOCUMENTS[:] = [entry for entry in _DOCUMENTS if entry[0] != doc]


def slide_id(doc, page):
    return document_ids(doc)[0].identify(page)


def shape_id(doc, shape):
    return document_ids(doc)[1].identify(shape)


def find_slide(doc, identifier):
    pages = doc.getDrawPages()
    return document_ids(doc)[0].resolve(identifier, [pages.getByIndex(i) for i in range(pages.getCount())])


def find_shape(doc, page, identifier):
    if not hasattr(page, "getByIndex"):
        raise ValueError(f"Shape ID {identifier} is no longer present; re-list the document.")
    return document_ids(doc)[1].resolve(identifier, [page.getByIndex(i) for i in range(page.getCount())])
