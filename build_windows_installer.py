"""Build the per-user Windows installer from the PyInstaller folder using Python 3.12."""
import hashlib
import sys
import uuid
from pathlib import Path
import msilib as m
from msilib import schema, sequence

root, output, version = Path(sys.argv[1]).resolve(), Path(sys.argv[2]).resolve(), sys.argv[3]
assert (root / "PDFStudio.exe").is_file()
# The application processes command-line paths at import time.
del sys.argv[1:]
from pdf_studio import ALL_EXT
family = uuid.UUID("ce72fb1a-4134-451d-955a-255b0596b069")

def guid(label):
    return "{" + str(uuid.uuid5(family, label)).upper() + "}"

def ident(prefix, label):
    return prefix + hashlib.sha256(label.encode()).hexdigest()[:26]

db = m.init_database(str(output), schema, "PDF Studio", guid("version/" + version), version, "vsajjadx")
def add(table, *rows):
    m.add_data(db, table, list(rows))

for name in ("InstallUISequence", "InstallExecuteSequence", "AdminExecuteSequence", "AdminUISequence", "AdvtExecuteSequence"):
    rows = getattr(sequence, name)
    for action, condition, seq in rows:
        if name == "AdminUISequence" and seq < 0:
            continue
        if action == "LaunchConditions":
            seq = 410
        if action == "RemoveExistingProducts":
            seq = 1501
        add(name, (action, condition, seq))
upgrade = "{" + str(family).upper() + "}"
add("Property", ("UpgradeCode", upgrade), ("SecureCustomProperties", "OLDERFOUND;NEWERFOUND"),
    ("REINSTALLMODE", "amus"), ("DefaultUIFont", "NormalFont"), ("MSIRESTARTMANAGERCONTROL", "DisableShutdown"))
add("Upgrade", (upgrade, None, version, None, 1, None, "OLDERFOUND"),
    (upgrade, version, None, None, 2, None, "NEWERFOUND"))
add("LaunchCondition", ("NOT NEWERFOUND", "A newer version of PDF Studio is already installed."))
add("Directory", ("TARGETDIR", None, "SourceDir"), ("LocalAppDataFolder", "TARGETDIR", "."),
    ("ProgramsDir", "LocalAppDataFolder", "Programs"), ("APPDIR", "ProgramsDir", "PDFSTU~1|PDF Studio"),
    ("ProgramMenuFolder", "TARGETDIR", "."))
add("Feature", ("App", None, "PDF Studio", None, 1, 1, "APPDIR", 0))
cab = m.CAB("payload.cab")
dirs = {root:"APPDIR"}
def component(key, directory, flags, keypath):
    cid = ident("C", key)
    add("Component", (cid, guid(key), directory, flags, None, keypath))
    add("FeatureComponents", ("App", cid))
    return cid

for path in sorted(root.rglob("*"), key=lambda p:p.relative_to(root).parts):
    rel = path.relative_to(root).as_posix()
    parent = dirs[path.parent]
    short = ident("X", rel)[0:8].upper()
    name = short + "|" + path.name if path.name.upper() != short else short
    if path.is_dir():
        dirs[path] = ident("D", rel)
        add("Directory", (dirs[path], parent, name))
        continue
    fid = ident("F", rel)
    comp = component("file/" + rel, parent, 256, fid)
    number, _ = cab.append(str(path), path.name, fid)
    add("File", (fid, comp, name, path.stat().st_size, None, None, 512, number))
    if rel == "PDFStudio.exe":
        exe = "[#" + fid + "]"
        add("Shortcut", ("AppShortcut", "ProgramMenuFolder", "PDFSTU~1|PDF Studio", comp, exe,
                         None, "PDF Studio", None, None, None, 1, "APPDIR"))

verb = r"Software\Classes\SystemFileAssociations"
prog = r"Software\Classes\PDFStudio.pdf"
caps = r"Software\PDFStudio\Capabilities"
registry = []
for ext in ALL_EXT:
    key = verb + "\\" + ext + r"\shell\PDFStudioCombine"
    registry.extend([(key,"MUIVerb","Combine (PDF Studio)"),(key,"Icon",exe+",0"),
                     (key,"MultiSelectModel","Player"),(key+r"\command",None,'"'+exe+'" --merge "%1"')])
open_cmd = '"'+exe+'" "%1"'
edit = verb + r"\.pdf\shell\PDFStudioEdit"
registry.extend([(edit,"MUIVerb","Open with PDF Studio"),(edit,"Icon",exe+",0"),
                 (edit+r"\command",None,open_cmd),(prog,None,"PDF Document (PDF Studio)"),
                 (prog+r"\DefaultIcon",None,exe+",0"),(prog+r"\shell\open\command",None,open_cmd),
                 (caps,"ApplicationName","PDF Studio"),(caps,"ApplicationIcon",exe+",0"),
                 (caps+r"\FileAssociations",".pdf","PDFStudio.pdf"),
                 (r"Software\RegisteredApplications","PDF Studio",caps),
                 (r"Software\Classes\.pdf\OpenWithProgids","PDFStudio.pdf","")])
for key, name, value in registry:
    label = "reg/" + key + "/" + (name or "")
    rid = ident("R",label)
    comp = component(label, "APPDIR",260,rid)
    add("Registry",(rid,1,key,name,value,comp))
add("TextStyle", ("NormalFont", "Segoe UI", 9, None, None))
dlg = m.Dialog(db,"Welcome",50,50,340,125,3,"PDF Studio Setup","Install","Install","Cancel")
dlg.text("Text",15,15,310,55,3,"Install or update PDF Studio for this Windows account. Close PDF Studio, including its tray icon, before continuing.")
dlg.pushbutton("Install",150,92,85,18,3,"Install / Update","Cancel").event("EndDialog","Return")
dlg.pushbutton("Cancel",244,92,80,18,3,"Cancel","Install").event("EndDialog","Exit")
add("InstallUISequence",("Welcome","NOT Installed AND NOT REMOVE",1100))
for name, text in [("ExitDialog","Setup completed."),("FatalError","Setup could not complete."),("UserExit","Setup was cancelled.")]:
    dlg = m.Dialog(db,name,50,50,300,95,3,"PDF Studio Setup","Close","Close","Close")
    dlg.text("Message",12,12,270,30,3,text)
    dlg.pushbutton("Close",210,60,78,18,3,"Close",None).event("EndDialog","Return")
cab.commit(db)
db.Commit()
print(output, cab.index, "files")

