"""
Builds a Writer document that mimics what Zotero's LibreOffice plugin leaves
behind, without needing Zotero itself installed:

  - A body paragraph containing an inline citation "(Jiang, 2021)" wrapped in
    a ReferenceMark named the way Zotero names citation marks:
    "ZOTERO_ITEM CSL_CITATION {<CSL JSON>}"
  - A "References" heading followed by one bibliography entry, wrapped in a
    ReferenceMark named "ZOTERO_BIBL {...} CSL_BIBLIOGRAPHY", containing a
    URL and an email address (to exercise ZCL_LinkBibliographyURLs /
    ZCL_LinkEmails too)
  - A "ZOTERO_PREF_1" user-defined document property containing Zotero's
    preferences JSON blob (style ID, field-storage type, etc.), which
    ZoteroLinkCitation reads to determine the citation style and confirm
    ReferenceMarks storage is in use

IMPORTANT: ReferenceMark and Bookmark both require bAbsorb=True in
insertTextContent() to actually wrap the selected range - with False, LO
silently drops the selection and inserts a zero-width mark instead. This
tripped us up during development (see README.md) - the "real" macro
(ZoteroCiteLinker.bas) doesn't create ReferenceMarks (only Zotero does), but
it does create Bookmarks, and that code path relies on this same behavior.
"""
import uno
from test_harness import make_prop

PARA_BREAK = uno.getConstantByName("com.sun.star.text.ControlCharacter.PARAGRAPH_BREAK")

CITATION_JSON = (
    'ZOTERO_ITEM CSL_CITATION {"citationID":"abc123","citationItems":'
    '[{"id":9323,"itemData":{"id":9323,"title":"A deep learning approach",'
    '"author":[{"family":"Jiang","given":"X"}],'
    '"issued":{"date-parts":[["2021"]]}}}]}'
)
BIBLIOGRAPHY_MARK_NAME = 'ZOTERO_BIBL {"uncited":[],"omitted":[],"custom":[]} CSL_BIBLIOGRAPHY'
BIBLIOGRAPHY_TEXT = (
    "Jiang, X. (2021). A deep learning approach. Journal of Something. "
    "See https://example.com/paper and contact jiang@example.com for data."
)
PREFS_JSON = (
    '{"dataVersion":4,"zoteroVersion":"6.0.27","sessionID":"sess1",'
    '"style":{"styleID":"http://www.zotero.org/styles/apa",'
    '"hasBibliography":true,"bibliographyStyleHasBeenSet":true},'
    '"prefs":{"fieldType":"ReferenceMark","noteType":0}}'
)


def find_range(doc, text_obj, needle):
    """Find a substring in the document and return a TextCursor spanning
    exactly that substring. Using the search descriptor (rather than tracking
    cursor positions through a sequence of insertString calls) sidesteps
    cursor-gravity ambiguity at insertion points - see README.md."""
    sd = doc.createSearchDescriptor()
    sd.SearchString = needle
    found = doc.findFirst(sd)
    if found is None:
        raise RuntimeError("substring not found in document: " + needle)
    return text_obj.createTextCursorByRange(found)


def build_synthetic_zotero_document(desktop):
    """Returns a hidden Writer document with synthetic Zotero content, as
    described in the module docstring above."""
    doc = desktop.loadComponentFromURL(
        "private:factory/swriter", "_blank", 0, tuple([make_prop("Hidden", True)])
    )
    text = doc.getText()
    cursor = text.createTextCursor()

    text.insertString(cursor, "As shown in the literature (Jiang, 2021), the method performs well.", False)
    text.insertControlCharacter(cursor, PARA_BREAK, False)
    text.insertString(cursor, "References", False)
    text.insertControlCharacter(cursor, PARA_BREAK, False)
    text.insertString(cursor, BIBLIOGRAPHY_TEXT, False)

    cite_range = find_range(doc, text, "(Jiang, 2021)")
    bibl_range = find_range(doc, text, BIBLIOGRAPHY_TEXT)

    citation_mark = doc.createInstance("com.sun.star.text.ReferenceMark")
    citation_mark.setName(CITATION_JSON)
    text.insertTextContent(cite_range, citation_mark, True)  # bAbsorb=True - see docstring

    biblio_mark = doc.createInstance("com.sun.star.text.ReferenceMark")
    biblio_mark.setName(BIBLIOGRAPHY_MARK_NAME)
    text.insertTextContent(bibl_range, biblio_mark, True)  # bAbsorb=True - see docstring

    ud_props = doc.getDocumentProperties().UserDefinedProperties
    ud_props.addProperty("ZOTERO_PREF_1", 0, "")
    ud_props.setPropertyValue("ZOTERO_PREF_1", PREFS_JSON)

    return doc
