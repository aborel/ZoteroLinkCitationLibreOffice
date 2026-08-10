"""
Shared helpers for connecting to a headless LibreOffice instance via UNO.

All other scripts in this folder import from here. You don't run this file
directly.
"""
import os
import uno
from com.sun.star.beans import PropertyValue


def connect(port=2002):
    """Connect to a LibreOffice instance already listening on the given port
    (see README.md for how to start one)."""
    local_context = uno.getComponentContext()
    resolver = local_context.ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", local_context
    )
    ctx = resolver.resolve(
        "uno:socket,host=localhost,port=%d;urp;StarOffice.ComponentContext" % port
    )
    smgr = ctx.ServiceManager
    desktop = smgr.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
    return ctx, smgr, desktop


def make_prop(name, value):
    p = PropertyValue()
    p.Name = name
    p.Value = value
    return p


def new_hidden_writer_doc(desktop):
    """Open a blank, hidden Writer document to run macros against."""
    return desktop.loadComponentFromURL(
        "private:factory/swriter", "_blank", 0, tuple([make_prop("Hidden", True)])
    )


def load_module_into_doc(doc, module_source, library_name="TestLib", module_name="Mod1"):
    """Insert Basic source code into a fresh document-local library, replacing
    any library of the same name left over from a previous run."""
    libs = doc.BasicLibraries
    if libs.hasByName(library_name):
        libs.removeLibrary(library_name)
    libs.createLibrary(library_name)
    lib = libs.getByName(library_name)
    lib.insertByName(module_name, module_source)
    return lib


def invoke_macro(doc, library_name, module_name, sub_name):
    """Invoke a Basic Sub/Function embedded in doc via the script provider.
    Returns whatever script.invoke() returns - for a Sub this is generally
    uninformative (None, (), ()), which is why the test scripts communicate
    results back via a result file instead of a return value (StarBasic's
    UNO script-provider return-value marshaling is unreliable for this use
    case - see README.md, "Why result files instead of return values?")."""
    sp = doc.getScriptProvider()
    uri = "vnd.sun.star.script:%s.%s.%s?language=Basic&location=document" % (
        library_name, module_name, sub_name,
    )
    script = sp.getScript(uri)
    return script.invoke((), (), ())


def read_result_file(path):
    if not os.path.exists(path):
        return None
    with open(path, "r", encoding="utf-8") as f:
        return f.read()


def remove_if_exists(path):
    if os.path.exists(path):
        os.remove(path)
