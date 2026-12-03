# -*- coding: utf-8 -*-
# Revit Data Manager Pro  -  ONE FILE FOR MANY REVIT VERSIONS
#   * Detects the running Revit version (title bar shows it) and picks the right API calls:
#       ElementId 32-bit (<=2023) / 64-bit (2024+), ParameterType vs SpecTypeId (2022+),
#       BuiltInParameterGroup vs GroupTypeId (2022+).
#   * Excel import/export works WITH Excel (COM) and WITHOUT it (reads/writes .xlsx directly).
#   * Run it from RevitPythonShell or pyRevit (IronPython engine).
import clr
import csv
import json
import traceback
import math
import System
import sys
import os
import re

# Revit API Imports
clr.AddReference('RevitAPI')
clr.AddReference('RevitAPIUI')
import Autodesk.Revit.DB as DB
import Autodesk.Revit.UI as UI

# Windows Forms & Drawing
clr.AddReference('System.Windows.Forms')
clr.AddReference('System.Drawing')
try:
    clr.AddReference('System.IO.Compression')
except Exception:
    pass
try:
    clr.AddReference('System.Xml')
except Exception:
    pass
import System.IO
import System.Xml
from System.Windows.Forms import (Form, Label, ComboBox, Button, DialogResult, 
                                    SaveFileDialog, OpenFileDialog, CheckedListBox, DataGridView, 
                                    ScrollBars, FormStartPosition, ComboBoxStyle,
                                    TextBox, TreeView, TreeNode, TreeViewAction,
                                    AnchorStyles, Keys, Clipboard, DataGridViewClipboardCopyMode,
                                    DataGridViewSelectionMode, Panel, ListBox, SplitContainer,
                                    GroupBox, ColorDialog, CheckState, Application, 
                                    MessageBox, MessageBoxButtons, MessageBoxIcon, IWin32Window,
                                    RadioButton, DataGridViewCellMouseEventArgs, MouseButtons,
                                    CheckBox, Cursors, ToolStripDropDown, ToolStripButton, ToolStripSeparator,
                                    ToolStripControlHost,
                                    NumericUpDown, FontDialog, AutoCompleteMode, AutoCompleteSource,
                                    AutoCompleteStringCollection, DataGridViewColumnSortMode,
                                    DataGridViewEditingControlShowingEventArgs, PictureBox, PictureBoxSizeMode)
from System.Drawing import Point, Size, Color, Font, FontStyle, ColorTranslator, Rectangle, SolidBrush, Pen, FontFamily
from System import Array, String, IntPtr, Object

# Excel Integration
try:
    clr.AddReference("Microsoft.Office.Interop.Excel")
    import Microsoft.Office.Interop.Excel as Excel
    EXCEL_AVAILABLE = True
except Exception:
    EXCEL_AVAILABLE = False

uidoc = __revit__.ActiveUIDocument
doc = uidoc.Document

# REVIT VERSION MODE ("old" = 2019-2023 ElementId API, "new" = 2024+) - auto-detected
# since this single-file build has no separate version-picker window.
try:
    _detected_revit_year = int(doc.Application.VersionNumber)
except Exception:
    try:
        _detected_revit_year = int(__revit__.Application.VersionNumber)
    except Exception:
        _detected_revit_year = 2023
REVIT_YEAR = _detected_revit_year
REVIT_MODE = "old" if REVIT_YEAR <= 2023 else "new"
# Feature detection - APIs are checked by what exists, not only by year number.
HAS_SPEC_TYPE_ID = hasattr(DB, "SpecTypeId")      # Revit 2022+  (replaces ParameterType)
HAS_GROUP_TYPE_ID = hasattr(DB, "GroupTypeId")    # Revit 2022+  (replaces BuiltInParameterGroup)

# Image boxes: the tool rewrites these two lines when you pick an image (click a box).
IMAGE1_PATH = ""
IMAGE2_PATH = ""

# ----------------------------------------------------
# 1. CORE COMPATIBILITY HELPERS
# ----------------------------------------------------
try:
    _INT_STR_TYPES = (int, long, str)
except NameError:
    _INT_STR_TYPES = (int, str)

def GetIdVal(elem_or_id):
    if elem_or_id is None:
        return -1
    if isinstance(elem_or_id, _INT_STR_TYPES):
        try:
            return int(elem_or_id)
        except:
            return -1
    eid = elem_or_id.Id if hasattr(elem_or_id, "Id") else elem_or_id
    if hasattr(eid, "Value"):
        return int(eid.Value)
    elif hasattr(eid, "IntegerValue"):
        return int(eid.IntegerValue)
    try:
        return int(eid)
    except:
        return -1

def MakeElementId(elem_or_id):
    if elem_or_id is None:
        return None
    if isinstance(elem_or_id, DB.ElementId):
        return elem_or_id
    val_int = GetIdVal(elem_or_id)
    if val_int == -1:
        return None
    if REVIT_YEAR >= 2024:                      # ElementId became 64-bit
        try:
            return DB.ElementId(System.Int64(int(val_int)))
        except Exception:
            return DB.ElementId(int(val_int))
    try:
        return DB.ElementId(int(val_int))
    except Exception:
        return DB.ElementId(System.Int64(int(val_int)))

def GetRobustNames(elem_type, elem):
    fam_name = "System Family"
    type_name = "Unknown Type"
    if elem_type:
        param_t = elem_type.get_Parameter(DB.BuiltInParameter.SYMBOL_NAME_PARAM)
        if param_t and param_t.HasValue:
            type_name = param_t.AsString() or "Unknown Type"
        elif hasattr(elem_type, "Name") and elem_type.Name:
            type_name = elem_type.Name
        param_f = elem_type.get_Parameter(DB.BuiltInParameter.SYMBOL_FAMILY_NAME_PARAM)
        if param_f and param_f.HasValue:
            fam_name = param_f.AsString() or "System Family"
        elif hasattr(elem_type, "FamilyName") and elem_type.FamilyName:
            fam_name = elem_type.FamilyName
    else:
        if hasattr(elem, "Name") and elem.Name:
            type_name = elem.Name
    return fam_name, type_name

# ----------------------------------------------------
# EXCEL HELPERS - work with Excel installed (COM) AND without it (pure .xlsx read/write)
# ----------------------------------------------------
try:
    _STR_TYPES = (str, unicode)
except NameError:
    _STR_TYPES = (str,)

def _excel_cell_text(v):
    if v is None:
        return ""
    try:
        if isinstance(v, float) and v == int(v):
            return str(int(v))          # 123456.0 -> "123456" (Element IDs typed as numbers)
    except Exception:
        pass
    return str(v).strip()

def _read_excel_interop(path):
    """Read the first worksheet through Excel (COM) -> (headers, rows). Bounds-safe."""
    excel = Excel.ApplicationClass()
    excel.Visible = False
    excel.DisplayAlerts = False
    wb = None
    try:
        wb = excel.Workbooks.Open(path)
        ws = wb.Worksheets(1)
        val = ws.UsedRange.Value2
        if val is None:
            return [], []
        if not hasattr(val, "GetLowerBound"):          # a single cell comes back as a scalar
            return [_excel_cell_text(val)], []
        r0, r1 = val.GetLowerBound(0), val.GetUpperBound(0)
        c0, c1 = val.GetLowerBound(1), val.GetUpperBound(1)
        table = []
        for r in range(r0, r1 + 1):
            table.append([_excel_cell_text(val.GetValue(r, c)) for c in range(c0, c1 + 1)])
    finally:
        try:
            if wb is not None:
                wb.Close(False)
        except Exception:
            pass
        try:
            excel.Quit()
        except Exception:
            pass
    if not table:
        return [], []
    return table[0], table[1:]

def _xlsx_col_index(letters):
    n = 0
    for ch in letters.upper():
        n = n * 26 + (ord(ch) - 64)
    return n - 1

def _xlsx_col_letter(idx):
    s = ""
    n = idx + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return s

def _read_xlsx_no_excel(path):
    """Read the first worksheet of an .xlsx straight from the zip (no Excel needed)."""
    import System.IO.Compression as ZC
    import System.Xml
    fs = System.IO.FileStream(path, System.IO.FileMode.Open, System.IO.FileAccess.Read, System.IO.FileShare.ReadWrite)
    try:
        za = ZC.ZipArchive(fs, ZC.ZipArchiveMode.Read)
        try:
            def entry_xml(name):
                e = za.GetEntry(name)
                if e is None:
                    return None
                st = e.Open()
                try:
                    d = System.Xml.XmlDocument()
                    d.Load(st)
                    return d
                finally:
                    st.Close()

            shared = []
            sd = entry_xml("xl/sharedStrings.xml")
            if sd is not None:
                for si in sd.SelectNodes("//*[local-name()='si']"):
                    parts = []
                    for t in si.SelectNodes(".//*[local-name()='t']"):
                        if t.ParentNode is not None and t.ParentNode.LocalName == "rPh":
                            continue
                        parts.append(t.InnerText)
                    shared.append("".join(parts))

            sheet_path = "xl/worksheets/sheet1.xml"
            try:
                wbx = entry_xml("xl/workbook.xml")
                rels = entry_xml("xl/_rels/workbook.xml.rels")
                if wbx is not None and rels is not None:
                    first = wbx.SelectSingleNode("//*[local-name()='sheets']/*[local-name()='sheet']")
                    rid = None
                    if first is not None:
                        for a in first.Attributes:
                            if a.LocalName == "id":
                                rid = a.Value
                    if rid:
                        for rel in rels.SelectNodes("//*[local-name()='Relationship']"):
                            if rel.GetAttribute("Id") == rid:
                                tgt = rel.GetAttribute("Target").lstrip("/")
                                sheet_path = tgt if tgt.startswith("xl/") else "xl/" + tgt
            except Exception:
                pass

            sh = entry_xml(sheet_path)
            if sh is None:
                raise Exception("Worksheet '%s' not found inside the file." % sheet_path)

            cells = {}
            max_r = -1
            max_c = -1
            for row in sh.SelectNodes("//*[local-name()='sheetData']/*[local-name()='row']"):
                for c in row.SelectNodes("*[local-name()='c']"):
                    m = re.match(r"([A-Za-z]+)(\d+)", c.GetAttribute("r"))
                    if not m:
                        continue
                    ci = _xlsx_col_index(m.group(1))
                    ri = int(m.group(2)) - 1
                    t = c.GetAttribute("t")
                    v = c.SelectSingleNode("*[local-name()='v']")
                    val = ""
                    if t == "s" and v is not None:
                        idx = int(v.InnerText)
                        val = shared[idx] if 0 <= idx < len(shared) else ""
                    elif t == "inlineStr":
                        isn = c.SelectSingleNode("*[local-name()='is']")
                        val = isn.InnerText if isn is not None else ""
                    elif v is not None:
                        val = v.InnerText
                        if t in ("", "n"):
                            try:
                                f = float(val)
                                val = str(int(f)) if f == int(f) else val
                            except Exception:
                                pass
                    cells[(ri, ci)] = ("" if val is None else str(val).strip())
                    if ri > max_r:
                        max_r = ri
                    if ci > max_c:
                        max_c = ci
            if max_r < 0:
                return [], []
            table = []
            for r in range(max_r + 1):
                table.append([cells.get((r, c), "") for c in range(max_c + 1)])
            return table[0], table[1:]
        finally:
            za.Dispose()
    finally:
        fs.Close()

def ReadExcelTable(path):
    """First worksheet -> (headers, rows). Uses Excel when present, else reads the .xlsx directly."""
    first_err = None
    if EXCEL_AVAILABLE:
        try:
            return _read_excel_interop(path)
        except Exception as ex:
            first_err = ex
    if path.lower().endswith((".xlsx", ".xlsm")):
        try:
            return _read_xlsx_no_excel(path)
        except Exception as ex2:
            raise Exception("Could not read the workbook (Excel unavailable%s).\n%s" %
                            ("; Excel error: %s" % first_err if first_err else "", ex2))
    raise Exception("Excel is not available to open this older .xls file - save it as .xlsx or .csv first.%s" %
                    ("\n(%s)" % first_err if first_err else ""))

def _xlsx_text(v):
    s = "" if v is None else (v if isinstance(v, _STR_TYPES) else str(v))
    s = re.sub(u"[\x00-\x08\x0b\x0c\x0e-\x1f]", u"", s)
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")

def _build_xlsx_parts(headers, rows):
    """Returns [(zip entry name, xml text)] for a minimal valid .xlsx (inline strings)."""
    def row_xml(rnum, values):
        cs = []
        for ci, v in enumerate(values):
            if v is None or v == "":
                continue
            cs.append('<c r="%s%d" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>'
                      % (_xlsx_col_letter(ci), rnum, _xlsx_text(v)))
        return '<row r="%d">%s</row>' % (rnum, "".join(cs))
    body = [row_xml(1, headers)]
    for i, r in enumerate(rows):
        body.append(row_xml(i + 2, r))
    sheet = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
             '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
             '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
             '<sheetData>%s</sheetData></worksheet>') % "".join(body)
    return [
        ("[Content_Types].xml",
         '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
         '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
         '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
         '<Default Extension="xml" ContentType="application/xml"/>'
         '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
         '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
         '</Types>'),
        ("_rels/.rels",
         '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
         '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
         '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
         '</Relationships>'),
        ("xl/workbook.xml",
         '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
         '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
         'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
         '<sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>'),
        ("xl/_rels/workbook.xml.rels",
         '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
         '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
         '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
         '</Relationships>'),
        ("xl/worksheets/sheet1.xml", sheet),
    ]

def WriteXlsxNoExcel(path, headers, rows):
    """Write a real .xlsx without Excel installed."""
    import System.IO.Compression as ZC
    parts = _build_xlsx_parts(headers, rows)
    if System.IO.File.Exists(path):
        System.IO.File.Delete(path)
    fs = System.IO.FileStream(path, System.IO.FileMode.Create)
    try:
        za = ZC.ZipArchive(fs, ZC.ZipArchiveMode.Create)
        try:
            for name, text in parts:
                entry = za.CreateEntry(name)
                es = entry.Open()
                sw = System.IO.StreamWriter(es, System.Text.UTF8Encoding(False))
                sw.Write(text)
                sw.Flush()
                sw.Close()
        finally:
            za.Dispose()
    finally:
        fs.Close()

# ----------------------------------------------------
# 2. REVIT EVENT HANDLERS & WINDOW WRAPPER
# ----------------------------------------------------
class RevitWindowWrapper(IWin32Window):
    def __init__(self, hwnd):
        self._hwnd = hwnd

    @property
    def Handle(self):
        return self._hwnd

class GenericActionHandler(UI.IExternalEventHandler):
    def __init__(self):
        self.action = None
        self.args = None

    def Execute(self, app):
        if self.action:
            try:
                active_uidoc = app.ActiveUIDocument
                if active_uidoc:
                    self.action(active_uidoc, self.args)
            except Exception as ex:
                UI.TaskDialog.Show("Execution Error", str(ex))
            finally:
                self.action = None
                self.args = None

    def GetName(self):
        return "GenericActionHandler"

class QueuedActionHandler(UI.IExternalEventHandler):
    """Runs queued jobs, one per Execute call.  A job may queue the NEXT job while it runs: this handler keeps it
    (GenericActionHandler empties its single slot after every run, which silently threw such chained jobs away -
    that is why the Parameter Handler's lists stayed empty)."""
    def __init__(self):
        self.queue = []
        self.event = None

    def Execute(self, app):
        job = None
        try:
            if self.queue:
                job = self.queue.pop(0)
        except Exception:
            job = None
        if job is not None:
            try:
                job(app.ActiveUIDocument, None)
            except Exception as ex:
                UI.TaskDialog.Show("Execution Error", str(ex))
        try:
            if self.queue and self.event is not None:
                self.event.Raise()
        except Exception:
            pass

    def GetName(self):
        return "QueuedActionHandler"

class ZoomToElementHandler(UI.IExternalEventHandler):
    def __init__(self):
        self.target_element_ids = []
        self.target_view_id = None

    def Execute(self, app):
        try:
            active_uidoc = app.ActiveUIDocument
            if not active_uidoc or not self.target_element_ids:
                return

            elem_ids = System.Collections.Generic.List[DB.ElementId]()
            for eid in self.target_element_ids:
                if eid and eid != DB.ElementId.InvalidElementId:
                    elem_ids.Add(eid)

            if elem_ids.Count == 0:
                return

            if self.target_view_id is not None and self.target_view_id != DB.ElementId.InvalidElementId:
                try:
                    target_view = active_uidoc.Document.GetElement(self.target_view_id)
                    if target_view is not None:
                        active_uidoc.ActiveView = target_view
                except Exception as ex:
                    UI.TaskDialog.Show("View Switch Error", str(ex))

            active_uidoc.Selection.SetElementIds(elem_ids)
            try:
                active_uidoc.ShowElements(elem_ids)
            except:
                pass
            self.target_element_ids = []
            self.target_view_id = None
        except Exception as ex:
            UI.TaskDialog.Show("Zoom Error", str(ex))

    def GetName(self):
        return "ZoomToElementHandler"

class SelectElementHandler(UI.IExternalEventHandler):
    def __init__(self):
        self.target_element_ids = []

    def Execute(self, app):
        try:
            active_uidoc = app.ActiveUIDocument
            if not active_uidoc or not self.target_element_ids:
                return

            elem_collection = System.Collections.Generic.List[DB.ElementId]()
            for eid in self.target_element_ids:
                if eid and eid != DB.ElementId.InvalidElementId:
                    elem_collection.Add(eid)

            if elem_collection.Count > 0:
                active_uidoc.Selection.SetElementIds(elem_collection)
            self.target_element_ids = []
        except Exception as ex:
            UI.TaskDialog.Show("Selection Error", str(ex))

    def GetName(self):
        return "SelectElementHandler"

# ----------------------------------------------------
# 3. POPUP DIALOGS & UTILITY FORMS
# ----------------------------------------------------
class PrefixSuffixForm(Form):
    def __init__(self, selected_count=0):
        self.Text = "Add Prefix / Suffix"
        self.Size = Size(420, 230)
        self.StartPosition = FormStartPosition.CenterParent
        self.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
        self.MaximizeBox = False
        self.MinimizeBox = False
        self.prefix_val = ""
        self.suffix_val = ""

        lbl_info = Label(Text="Apply to {} selected cell(s):".format(selected_count), Location=Point(15, 15), Size=Size(380, 20))
        lbl_info.Font = Font(lbl_info.Font, FontStyle.Bold)
        self.Controls.Add(lbl_info)

        Label(Text="Prefix Text:", Location=Point(15, 48), Size=Size(95, 20)).Parent = self
        self.txt_prefix = TextBox(Location=Point(120, 45), Size=Size(265, 22))
        self.Controls.Add(self.txt_prefix)

        Label(Text="Suffix Text:", Location=Point(15, 83), Size=Size(95, 20)).Parent = self
        self.txt_suffix = TextBox(Location=Point(120, 80), Size=Size(265, 22))
        self.Controls.Add(self.txt_suffix)

        self.btn_ok = Button(Text="Apply", Location=Point(210, 130), Size=Size(85, 30), DialogResult=DialogResult.OK, BackColor=Color.LightGreen)
        self.btn_ok.Click += self.OnOkClick
        self.Controls.Add(self.btn_ok)

        self.btn_cancel = Button(Text="Cancel", Location=Point(305, 130), Size=Size(80, 30), DialogResult=DialogResult.Cancel)
        self.Controls.Add(self.btn_cancel)

        self.AcceptButton = self.btn_ok
        self.CancelButton = self.btn_cancel

    def OnOkClick(self, sender, event):
        self.prefix_val = self.txt_prefix.Text
        self.suffix_val = self.txt_suffix.Text

class TextInputForm(Form):
    def __init__(self, title, prompt_text, default_value=""):
        self.Text = title
        self.Size = Size(420, 160)
        self.StartPosition = FormStartPosition.CenterParent
        self.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
        self.MaximizeBox = False
        self.MinimizeBox = False
        self.result_text = default_value

        lbl = Label(Text=prompt_text, Location=Point(15, 15), Size=Size(375, 20))
        self.Controls.Add(lbl)
        self.txt_input = TextBox(Location=Point(15, 40), Size=Size(375, 22), Text=default_value)
        self.Controls.Add(self.txt_input)

        self.btn_ok = Button(Text="OK", Location=Point(220, 80), Size=Size(80, 28), DialogResult=DialogResult.OK, BackColor=Color.LightGreen)
        self.btn_ok.Click += lambda s, e: setattr(self, 'result_text', self.txt_input.Text)
        self.Controls.Add(self.btn_ok)

        self.btn_cancel = Button(Text="Cancel", Location=Point(310, 80), Size=Size(80, 28), DialogResult=DialogResult.Cancel)
        self.Controls.Add(self.btn_cancel)

        self.AcceptButton = self.btn_ok
        self.CancelButton = self.btn_cancel

class LevelSelectorForm(Form):
    def __init__(self, level_dict, preselected_levels=None):
        self.Text = "Select Target Levels"
        self.Size = Size(420, 520)
        self.StartPosition = FormStartPosition.CenterParent
        self.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
        self.MaximizeBox = False
        self.MinimizeBox = False
        self.level_dict = level_dict
        self.selected_levels = set(preselected_levels) if preselected_levels else set(level_dict.keys())

        Label(Text="Search Levels:", Location=Point(15, 15), Size=Size(100, 20)).Parent = self
        self.txt_search = TextBox(Location=Point(120, 12), Size=Size(265, 22))
        self.txt_search.TextChanged += self.OnSearch
        self.txt_search.Parent = self

        self.clb = CheckedListBox(Location=Point(15, 45), Size=Size(370, 360), CheckOnClick=True)
        self.clb.ItemCheck += self.OnItemCheck
        self.clb.Parent = self

        btn_all = Button(Text="Select All", Location=Point(15, 420), Size=Size(85, 26))
        btn_all.Click += self.SetAllTrue
        btn_all.Parent = self

        btn_none = Button(Text="Clear All", Location=Point(105, 420), Size=Size(85, 26))
        btn_none.Click += self.SetAllFalse
        btn_none.Parent = self

        self.btn_ok = Button(Text="OK", Location=Point(225, 420), Size=Size(75, 28), DialogResult=DialogResult.OK, BackColor=Color.LightGreen)
        self.btn_ok.Parent = self
        self.btn_cancel = Button(Text="Cancel", Location=Point(310, 420), Size=Size(75, 28), DialogResult=DialogResult.Cancel)
        self.btn_cancel.Parent = self

        self.AcceptButton = self.btn_ok
        self.CancelButton = self.btn_cancel
        self.PopulateList("")

    def PopulateList(self, search_text):
        self.clb.Items.Clear()
        for lvl in sorted(list(self.level_dict.keys())):
            if search_text == "" or search_text.lower() in lvl.lower():
                idx = self.clb.Items.Add(lvl)
                if lvl in self.selected_levels:
                    self.clb.SetItemChecked(idx, True)

    def OnSearch(self, sender, event):
        self.PopulateList(self.txt_search.Text)

    def OnItemCheck(self, sender, event):
        lvl = self.clb.Items[event.Index]
        if event.NewValue == CheckState.Checked:
            self.selected_levels.add(lvl)
        else:
            self.selected_levels.discard(lvl)

    def SetAllTrue(self, sender, event):
        for i in range(self.clb.Items.Count):
            self.clb.SetItemChecked(i, True)
            self.selected_levels.add(self.clb.Items[i])

    def SetAllFalse(self, sender, event):
        for i in range(self.clb.Items.Count):
            self.clb.SetItemChecked(i, False)
            self.selected_levels.discard(self.clb.Items[i])

class ViewSelectorForm(Form):
    """Lets the user pick which open-able view to switch to before zooming to an element."""
    def __init__(self, view_dict, current_view_name=None):
        self.Text = "Select View to Open"
        self.Size = Size(420, 500)
        self.StartPosition = FormStartPosition.CenterParent
        self.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
        self.MaximizeBox = False
        self.MinimizeBox = False
        self.view_dict = view_dict
        self.selected_view_id = None

        Label(Text="Search Views:", Location=Point(15, 15), Size=Size(100, 20)).Parent = self
        self.txt_search = TextBox(Location=Point(120, 12), Size=Size(265, 22))
        self.txt_search.TextChanged += self.OnSearch
        self.txt_search.Parent = self

        self.lst = ListBox(Location=Point(15, 45), Size=Size(370, 350))
        self.lst.Font = Font("Segoe UI", 9)
        self.lst.DoubleClick += lambda s, e: self.OnOk(s, e)
        self.Controls.Add(self.lst)

        self.chk_use_active = CheckBox(Text="Use current active view instead (don't switch)", Location=Point(15, 400), Size=Size(370, 22))
        self.Controls.Add(self.chk_use_active)

        self.btn_ok = Button(Text="Open & Zoom", Location=Point(210, 430), Size=Size(85, 30), DialogResult=DialogResult.OK, BackColor=Color.LightGreen)
        self.btn_ok.Click += self.OnOk
        self.Controls.Add(self.btn_ok)

        self.btn_cancel = Button(Text="Cancel", Location=Point(305, 430), Size=Size(80, 30), DialogResult=DialogResult.Cancel)
        self.Controls.Add(self.btn_cancel)

        self.AcceptButton = self.btn_ok
        self.CancelButton = self.btn_cancel
        self.PopulateList("")

        if current_view_name and current_view_name in self.view_dict:
            for i in range(self.lst.Items.Count):
                if str(self.lst.Items[i]) == current_view_name:
                    self.lst.SelectedIndex = i
                    break

    def PopulateList(self, search_text):
        self.lst.Items.Clear()
        for v_name in sorted(list(self.view_dict.keys())):
            if search_text == "" or search_text.lower() in v_name.lower():
                self.lst.Items.Add(v_name)

    def OnSearch(self, sender, event):
        self.PopulateList(self.txt_search.Text)

    def OnOk(self, sender, event):
        if self.chk_use_active.Checked:
            self.selected_view_id = None
        elif self.lst.SelectedItem:
            self.selected_view_id = self.view_dict.get(str(self.lst.SelectedItem))
        else:
            UI.TaskDialog.Show("Select View", "Please pick a view from the list, or check 'Use current active view'.")
            return
        self.DialogResult = DialogResult.OK
        self.Close()

class CategorySelectorForm(Form):
    def __init__(self, category_dict, checked_cats):
        self.Text = "Select Revit Categories"
        self.Size = Size(520, 620)
        self.StartPosition = FormStartPosition.CenterParent
        self.FormBorderStyle = System.Windows.Forms.FormBorderStyle.SizableToolWindow
        self.category_dict = category_dict
        self.all_category_names = sorted(list(self.category_dict.keys()))
        self.checked_cats = set(checked_cats)

        Label(Text="Search Categories:", Location=Point(15, 15), Size=Size(120, 20)).Parent = self
        self.txt_search = TextBox(Location=Point(140, 12), Size=Size(345, 22))
        self.txt_search.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        self.txt_search.TextChanged += self.OnSearch
        self.txt_search.Parent = self

        self.clb = CheckedListBox(Location=Point(15, 45), Size=Size(470, 480), CheckOnClick=True)
        self.clb.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        self.clb.ItemCheck += self.OnItemCheck
        self.clb.Parent = self

        btn_check_all = Button(Text="Select All", Location=Point(15, 535), Size=Size(95, 28))
        btn_check_all.Anchor = AnchorStyles.Bottom | AnchorStyles.Left
        btn_check_all.Click += self.SetAllTrue
        btn_check_all.Parent = self

        btn_clear_all = Button(Text="Clear All", Location=Point(115, 535), Size=Size(95, 28))
        btn_clear_all.Anchor = AnchorStyles.Bottom | AnchorStyles.Left
        btn_clear_all.Click += self.SetAllFalse
        btn_clear_all.Parent = self

        self.btn_ok = Button(Text="Apply Selection", Location=Point(335, 532), Size=Size(150, 34))
        self.btn_ok.Anchor = AnchorStyles.Bottom | AnchorStyles.Right
        self.btn_ok.DialogResult = DialogResult.OK
        self.btn_ok.BackColor = Color.LightGreen
        self.btn_ok.Parent = self

        self.AcceptButton = self.btn_ok
        self.PopulateList("")

    def PopulateList(self, search_text):
        self.clb.Items.Clear()
        for cat in self.all_category_names:
            if search_text == "" or search_text.lower() in cat.lower():
                idx = self.clb.Items.Add(cat)
                if cat in self.checked_cats:
                    self.clb.SetItemChecked(idx, True)

    def OnSearch(self, sender, event):
        self.PopulateList(self.txt_search.Text)

    def OnItemCheck(self, sender, event):
        cat = self.clb.Items[event.Index]
        if event.NewValue == CheckState.Checked:
            self.checked_cats.add(cat)
        else:
            self.checked_cats.discard(cat)

    def SetAllTrue(self, sender, event):
        for i in range(self.clb.Items.Count):
            self.clb.SetItemChecked(i, True)
            self.checked_cats.add(self.clb.Items[i])

    def SetAllFalse(self, sender, event):
        for i in range(self.clb.Items.Count):
            self.clb.SetItemChecked(i, False)
            self.checked_cats.discard(self.clb.Items[i])

class GridSettingsForm(Form):
    def __init__(self, headers, current_keys, colors):
        self.Text = "Grid Formatting & Grouping"
        self.Size = Size(460, 470)
        self.StartPosition = FormStartPosition.CenterParent
        self.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
        self.updated_keys = list(current_keys)
        self.updated_colors = dict(colors)
        self.headers = ["None"] + headers
        self.combo_boxes = []

        grp_keys = GroupBox(Text="Group Rows By Key Parameters", Location=Point(15, 10), Size=Size(415, 195))
        self.Controls.Add(grp_keys)
        Label(Text="Select parameters to sort and divide data rows visually:", Location=Point(15, 22), Size=Size(385, 20)).Parent = grp_keys

        for i in range(5):
            Label(Text="Key {}:".format(i+1), Location=Point(15, 52 + (i*26)), Size=Size(50, 20)).Parent = grp_keys
            cb = ComboBox(Location=Point(70, 50 + (i*26)), Size=Size(325, 24), DropDownStyle=ComboBoxStyle.DropDownList)
            for h in self.headers:
                cb.Items.Add(h)
            if i < len(self.updated_keys) and self.updated_keys[i] in self.headers:
                cb.SelectedItem = self.updated_keys[i]
            else:
                cb.SelectedIndex = 0
            self.combo_boxes.append(cb)
            cb.Parent = grp_keys

        grp_colors = GroupBox(Text="Grid Theme & Status Colors", Location=Point(15, 215), Size=Size(415, 155))
        self.Controls.Add(grp_colors)
        color_configs = [("Separator Row:", "separator"), ("Read-Only Cells:", "readonly"), 
                         ("Highlight Selection:", "highlight"), ("Duplicate Values:", "duplicate")]

        self.color_buttons = {}
        for i, (label_text, color_key) in enumerate(color_configs):
            Label(Text=label_text, Location=Point(15, 25 + (i*28)), Size=Size(130, 20)).Parent = grp_colors
            btn = Button(Location=Point(150, 22 + (i*28)), Size=Size(245, 24))
            btn.BackColor = self.updated_colors[color_key]
            btn.Tag = color_key
            btn.Click += self.ChooseColor
            btn.Parent = grp_colors
            self.color_buttons[color_key] = btn

        self.btn_ok = Button(Text="Apply", Location=Point(265, 385), Size=Size(80, 28), DialogResult=DialogResult.OK, BackColor=Color.LightGreen)
        self.btn_ok.Click += self.OnApply
        self.Controls.Add(self.btn_ok)
        self.btn_cancel = Button(Text="Cancel", Location=Point(350, 385), Size=Size(80, 28), DialogResult=DialogResult.Cancel)
        self.Controls.Add(self.btn_cancel)

    def ChooseColor(self, sender, event):
        dlg = ColorDialog()
        dlg.Color = sender.BackColor
        if dlg.ShowDialog() == DialogResult.OK:
            sender.BackColor = dlg.Color
            self.updated_colors[sender.Tag] = dlg.Color

    def OnApply(self, sender, event):
        self.updated_keys = []
        seen = set()
        for cb in self.combo_boxes:
            if cb.SelectedItem != "None" and cb.SelectedItem not in seen:
                self.updated_keys.append(cb.SelectedItem)
                seen.add(cb.SelectedItem)

# ----------------------------------------------------
# EXCEL COLUMN FILTER FORM (DYNAMIC FILTER DATA)
# ----------------------------------------------------
class ExcelColumnFilterForm(Form):
    def __init__(self, column_name, unique_values, current_rule_dict):
        self.Text = "Filter: " + column_name
        self.Size = Size(460, 640)
        self.StartPosition = FormStartPosition.Manual
        self.FormBorderStyle = System.Windows.Forms.FormBorderStyle.SizableToolWindow
        self.column_name = column_name
        self.all_values = unique_values

        self.rule = current_rule_dict if current_rule_dict else {
            'begins': '',
            'ends': '',
            'contains': ['', '', ''],
            'logic': 'AND',
            'checked': set(unique_values)
        }
        self.selected_values = set(self.rule.get('checked', set(unique_values)))

        grp_rules = GroupBox(Text="Text Filters (Conditions)", Location=Point(10, 5), Size=Size(425, 230))
        grp_rules.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        self.Controls.Add(grp_rules)

        Label(Text="Begins with:", Location=Point(10, 22), Size=Size(85, 20)).Parent = grp_rules
        self.txt_begins = TextBox(Location=Point(100, 19), Size=Size(310, 20), Text=self.rule.get('begins', ''))
        self.txt_begins.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        self.txt_begins.Parent = grp_rules

        Label(Text="Ends with:", Location=Point(10, 48), Size=Size(85, 20)).Parent = grp_rules
        self.txt_ends = TextBox(Location=Point(100, 45), Size=Size(310, 20), Text=self.rule.get('ends', ''))
        self.txt_ends.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        self.txt_ends.Parent = grp_rules

        contains_list = self.rule.get('contains', ['', '', ''])
        Label(Text="Contains 1:", Location=Point(10, 75), Size=Size(85, 20)).Parent = grp_rules
        self.txt_c1 = TextBox(Location=Point(100, 72), Size=Size(310, 20), Text=contains_list[0] if len(contains_list) > 0 else '')
        self.txt_c1.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        self.txt_c1.Parent = grp_rules

        Label(Text="Contains 2:", Location=Point(10, 102), Size=Size(85, 20)).Parent = grp_rules
        self.txt_c2 = TextBox(Location=Point(100, 99), Size=Size(310, 20), Text=contains_list[1] if len(contains_list) > 1 else '')
        self.txt_c2.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        self.txt_c2.Parent = grp_rules

        Label(Text="Contains 3:", Location=Point(10, 129), Size=Size(85, 20)).Parent = grp_rules
        self.txt_c3 = TextBox(Location=Point(100, 126), Size=Size(310, 20), Text=contains_list[2] if len(contains_list) > 2 else '')
        self.txt_c3.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        self.txt_c3.Parent = grp_rules

        Label(Text="Logic Mode:", Location=Point(10, 160), Size=Size(100, 20)).Parent = grp_rules
        self.rb_and = RadioButton(Text="AND (All match)", Location=Point(115, 158), Size=Size(140, 22), Checked=(self.rule.get('logic', 'AND') == 'AND'))
        self.rb_and.Parent = grp_rules
        self.rb_or = RadioButton(Text="OR (Any match)", Location=Point(265, 158), Size=Size(140, 22), Checked=(self.rule.get('logic', 'AND') == 'OR'))
        self.rb_or.Parent = grp_rules

        self.btn_apply_rules = Button(Text="Select by Text Rules Above", Location=Point(10, 190), Size=Size(400, 28), BackColor=Color.LightSkyBlue)
        self.btn_apply_rules.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        self.btn_apply_rules.Click += self.ApplyTextRulesToChecks
        self.btn_apply_rules.Parent = grp_rules

        Label(Text="Check Items (Only Visible Data):", Location=Point(10, 245), Size=Size(180, 20)).Parent = self
        self.txt_search = TextBox(Location=Point(195, 242), Size=Size(240, 20))
        self.txt_search.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        self.txt_search.TextChanged += self.OnSearch
        self.txt_search.Parent = self

        self.clb = CheckedListBox(Location=Point(10, 270), Size=Size(425, 260), CheckOnClick=True)
        self.clb.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        self.clb.ItemCheck += self.OnItemCheck
        self.clb.Parent = self

        btn_all = Button(Text="Select All", Location=Point(10, 538), Size=Size(85, 25))
        btn_all.Anchor = AnchorStyles.Bottom | AnchorStyles.Left
        btn_all.Click += self.SetAllTrue
        btn_all.Parent = self

        btn_none = Button(Text="Clear All", Location=Point(100, 538), Size=Size(85, 25))
        btn_none.Anchor = AnchorStyles.Bottom | AnchorStyles.Left
        btn_none.Click += self.SetAllFalse
        btn_none.Parent = self

        self.btn_ok = Button(Text="Apply Filter", Location=Point(220, 565), Size=Size(105, 32), DialogResult=DialogResult.OK, BackColor=Color.LightGreen)
        self.btn_ok.Anchor = AnchorStyles.Bottom | AnchorStyles.Right
        self.btn_ok.Click += self.OnFinalApply
        self.btn_ok.Parent = self

        self.btn_clear = Button(Text="Reset Column", Location=Point(330, 565), Size=Size(105, 32))
        self.btn_clear.Anchor = AnchorStyles.Bottom | AnchorStyles.Right
        self.btn_clear.Click += self.ResetFilter
        self.btn_clear.Parent = self

        self.AcceptButton = self.btn_ok
        self.PopulateList("")

    def PopulateList(self, search_text):
        self.clb.Items.Clear()
        for val in sorted(self.all_values, key=lambda x: str(x).lower()):
            disp_val = "(Blank)" if val == "" else str(val)
            if search_text == "" or search_text.lower() in disp_val.lower():
                idx = self.clb.Items.Add(disp_val)
                if val in self.selected_values:
                    self.clb.SetItemChecked(idx, True)

    def ApplyTextRulesToChecks(self, sender, event):
        bw = self.txt_begins.Text.strip().lower()
        ew = self.txt_ends.Text.strip().lower()
        c_words = [t.strip().lower() for t in [self.txt_c1.Text, self.txt_c2.Text, self.txt_c3.Text] if t.strip()]
        is_and = self.rb_and.Checked

        matched = set()
        for val in self.all_values:
            val_str = str(val).lower()
            passes = True
            if bw and not val_str.startswith(bw):
                passes = False
            if ew and not val_str.endswith(ew):
                passes = False
            if c_words:
                if is_and:
                    if not all(w in val_str for w in c_words):
                        passes = False
                else:
                    if not any(w in val_str for w in c_words):
                        passes = False
            if passes:
                matched.add(val)

        self.selected_values = matched
        self.PopulateList(self.txt_search.Text)
        UI.TaskDialog.Show("Text Filter", "{} matching items checked in list below.".format(len(matched)))

    def OnSearch(self, sender, event):
        self.PopulateList(self.txt_search.Text)

    def OnItemCheck(self, sender, event):
        disp_val = self.clb.Items[event.Index]
        val = "" if disp_val == "(Blank)" else disp_val
        if event.NewValue == CheckState.Checked:
            self.selected_values.add(val)
        else:
            self.selected_values.discard(val)

    def SetAllTrue(self, sender, event):
        for i in range(self.clb.Items.Count):
            self.clb.SetItemChecked(i, True)
            disp_val = self.clb.Items[i]
            val = "" if disp_val == "(Blank)" else disp_val
            self.selected_values.add(val)

    def SetAllFalse(self, sender, event):
        for i in range(self.clb.Items.Count):
            self.clb.SetItemChecked(i, False)
            disp_val = self.clb.Items[i]
            val = "" if disp_val == "(Blank)" else disp_val
            self.selected_values.discard(val)

    def OnFinalApply(self, sender, event):
        self.rule['begins'] = self.txt_begins.Text
        self.rule['ends'] = self.txt_ends.Text
        self.rule['contains'] = [self.txt_c1.Text, self.txt_c2.Text, self.txt_c3.Text]
        self.rule['logic'] = 'AND' if self.rb_and.Checked else 'OR'
        self.rule['checked'] = self.selected_values

    def ResetFilter(self, sender, event):
        self.rule = None
        self.DialogResult = DialogResult.OK
        self.Close()

class MultiValueFilterForm(Form):
    def __init__(self, headers, active_col=None):
        self.Text = "Multi-Value Batch Filter"
        self.Size = Size(500, 480)
        self.StartPosition = FormStartPosition.CenterParent
        self.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
        self.MaximizeBox = False
        self.MinimizeBox = False

        self.selected_column = active_col
        self.parsed_values = set()

        Label(Text="Target Column:", Location=Point(15, 15), Size=Size(100, 20)).Parent = self
        self.cb_col = ComboBox(Location=Point(120, 12), Size=Size(345, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        for h in headers:
            self.cb_col.Items.Add(h)
        if active_col and active_col in headers:
            self.cb_col.SelectedItem = active_col
        elif self.cb_col.Items.Count > 0:
            self.cb_col.SelectedIndex = 0
        self.cb_col.Parent = self

        Label(Text="Paste multiple data items below (one per line, comma, or tab):", Location=Point(15, 45), Size=Size(450, 20)).Parent = self
        self.txt_data = TextBox(Location=Point(15, 70), Size=Size(450, 280), Multiline=True, ScrollBars=ScrollBars.Both)
        self.txt_data.Parent = self

        self.chk_match_case = CheckBox(Text="Match Case", Location=Point(15, 360), Size=Size(120, 22), Checked=False)
        self.chk_match_case.Parent = self

        self.btn_apply = Button(Text="Apply Filter", Location=Point(260, 395), Size=Size(100, 32), DialogResult=DialogResult.OK, BackColor=Color.LightGreen)
        self.btn_apply.Click += self.OnApply
        self.Controls.Add(self.btn_apply)

        self.btn_cancel = Button(Text="Cancel", Location=Point(370, 395), Size=Size(95, 32), DialogResult=DialogResult.Cancel)
        self.Controls.Add(self.btn_cancel)

    def OnApply(self, sender, event):
        self.selected_column = self.cb_col.SelectedItem
        raw_text = self.txt_data.Text
        raw_tokens = [t.strip() for t in re.split(r'[\r\n,;\t]+', raw_text) if t.strip()]
        if not self.chk_match_case.Checked:
            self.parsed_values = {t.lower() for t in raw_tokens}
        else:
            self.parsed_values = set(raw_tokens)

class TagGeneratorForm(Form):
    def __init__(self, parent_main_form):
        self.Text = "Advanced Modeless Tag Generator"
        self.Size = Size(680, 720)
        self.StartPosition = FormStartPosition.CenterParent
        self.FormBorderStyle = System.Windows.Forms.FormBorderStyle.SizableToolWindow
        self.parent_main_form = parent_main_form
        
        self.selected_font = Font("Arial", 10, FontStyle.Regular)
        self.selected_color = Color.Black

        grp_settings = GroupBox(Text="Tag Generation Parameters", Location=Point(15, 12), Size=Size(635, 230))
        grp_settings.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        self.Controls.Add(grp_settings)

        Label(Text="Prefix Value:", Location=Point(15, 25), Size=Size(110, 20)).Parent = grp_settings
        self.txt_prefix = TextBox(Location=Point(130, 22), Size=Size(180, 20), Text="LT-L3-AD-")
        self.txt_prefix.Parent = grp_settings

        Label(Text="Mid Value:", Location=Point(15, 55), Size=Size(110, 20)).Parent = grp_settings
        self.txt_mid = TextBox(Location=Point(130, 52), Size=Size(180, 20), Text="")
        self.txt_mid.Parent = grp_settings

        Label(Text="Suffix Value:", Location=Point(15, 85), Size=Size(110, 20)).Parent = grp_settings
        self.txt_suffix = TextBox(Location=Point(130, 82), Size=Size(180, 20), Text="")
        self.txt_suffix.Parent = grp_settings

        Label(Text="Changing Variable:", Location=Point(335, 25), Size=Size(110, 20)).Parent = grp_settings
        self.cb_variable = ComboBox(Location=Point(450, 22), Size=Size(160, 22), DropDownStyle=ComboBoxStyle.DropDownList)
        self.cb_variable.Items.AddRange(Array[String](["Prefix Value", "Mid Value", "Suffix Value", "Number"]))
        self.cb_variable.SelectedIndex = 3
        self.cb_variable.Parent = grp_settings

        Label(Text="Start Number:", Location=Point(335, 55), Size=Size(110, 20)).Parent = grp_settings
        self.num_start = NumericUpDown(Location=Point(450, 52), Size=Size(160, 20), Minimum=0, Maximum=99999, Value=1)
        self.num_start.Parent = grp_settings

        Label(Text="End Number:", Location=Point(335, 85), Size=Size(110, 20)).Parent = grp_settings
        self.num_end = NumericUpDown(Location=Point(450, 82), Size=Size(160, 20), Minimum=1, Maximum=99999, Value=10)
        self.num_end.Parent = grp_settings

        Label(Text="Digits:", Location=Point(15, 118), Size=Size(110, 20)).Parent = grp_settings
        self.num_digits = NumericUpDown(Location=Point(130, 115), Size=Size(180, 20), Minimum=1, Maximum=6, Value=2)
        self.num_digits.Parent = grp_settings

        Label(Text="Step Size:", Location=Point(335, 118), Size=Size(110, 20)).Parent = grp_settings
        self.num_step = NumericUpDown(Location=Point(450, 115), Size=Size(160, 20), Minimum=1, Maximum=1000, Value=1)
        self.num_step.Parent = grp_settings

        Label(Text="Repeated Times:", Location=Point(15, 150), Size=Size(110, 20)).Parent = grp_settings
        self.num_repeat = NumericUpDown(Location=Point(130, 147), Size=Size(180, 20), Minimum=1, Maximum=100, Value=1)
        self.num_repeat.Parent = grp_settings

        Label(Text="Sorting Order:", Location=Point(335, 150), Size=Size(110, 20)).Parent = grp_settings
        self.cb_sort = ComboBox(Location=Point(450, 147), Size=Size(160, 22), DropDownStyle=ComboBoxStyle.DropDownList)
        self.cb_sort.Items.AddRange(Array[String](["Ascending", "Descending"]))
        self.cb_sort.SelectedIndex = 0
        self.cb_sort.Parent = grp_settings

        self.btn_generate = Button(Text="Generate Tags (Editable Grid)", Location=Point(15, 182), Size=Size(595, 32), BackColor=Color.LightSkyBlue)
        self.btn_generate.Font = Font(self.btn_generate.Font, FontStyle.Bold)
        self.btn_generate.Click += self.GenerateTags
        self.btn_generate.Parent = grp_settings

        self.grid = DataGridView(Location=Point(15, 255), Size=Size(635, 345))
        self.grid.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        self.grid.AllowUserToAddRows = True
        self.grid.ReadOnly = False
        self.grid.ColumnCount = 2
        self.grid.Columns[0].Name = "Index"
        self.grid.Columns[0].Width = 70
        self.grid.Columns[0].ReadOnly = True
        self.grid.Columns[1].Name = "Generated Tag"
        self.grid.Columns[1].Width = 530
        self.Controls.Add(self.grid)

        self.btn_insert_row = Button(Text="Insert Row Below", Location=Point(15, 615), Size=Size(115, 32), BackColor=Color.LightYellow)
        self.btn_insert_row.Anchor = AnchorStyles.Bottom | AnchorStyles.Left
        self.btn_insert_row.Click += self.InsertRowBelow
        self.Controls.Add(self.btn_insert_row)

        self.btn_font = Button(Text="Text Formatting...", Location=Point(135, 615), Size=Size(120, 32), BackColor=Color.LightGray)
        self.btn_font.Anchor = AnchorStyles.Bottom | AnchorStyles.Left
        self.btn_font.Click += self.OpenFontFormatting
        self.Controls.Add(self.btn_font)

        self.btn_push_to_main = Button(Text="Push to Main Grid Column", Location=Point(260, 615), Size=Size(160, 32), BackColor=Color.LightCyan)
        self.btn_push_to_main.Anchor = AnchorStyles.Bottom | AnchorStyles.Left
        self.btn_push_to_main.Font = Font(self.btn_push_to_main.Font, FontStyle.Bold)
        self.btn_push_to_main.Click += self.PushTagsToMainGridColumn
        self.Controls.Add(self.btn_push_to_main)

        self.btn_export = Button(Text="Export CSV", Location=Point(425, 615), Size=Size(95, 32), BackColor=Color.LightGreen)
        self.btn_export.Anchor = AnchorStyles.Bottom | AnchorStyles.Left
        self.btn_export.Click += self.ExportTags
        self.Controls.Add(self.btn_export)

        self.btn_close = Button(Location=Point(530, 615), Size=Size(120, 32), Text="Close")
        self.btn_close.Anchor = AnchorStyles.Bottom | AnchorStyles.Right
        self.btn_close.Click += lambda s, e: self.Close()
        self.Controls.Add(self.btn_close)

    def GenerateTags(self, sender, event):
        self.grid.Rows.Clear()
        prefix = self.txt_prefix.Text
        mid = self.txt_mid.Text
        suffix = self.txt_suffix.Text
        var_type = self.cb_variable.SelectedItem
        start = int(self.num_start.Value)
        end = int(self.num_end.Value)
        step = int(self.num_step.Value)
        digits = int(self.num_digits.Value)
        repeat = int(self.num_repeat.Value)
        is_desc = (self.cb_sort.SelectedItem == "Descending")

        if step < 1:
            step = 1

        nums = []
        curr = start
        if start <= end:
            while curr <= end:
                nums.append(curr)
                curr += step
        else:
            while curr >= end:
                nums.append(curr)
                curr -= step

        if is_desc:
            nums.reverse()

        generated_list = []
        for n in nums:
            num_str = "{0:0{1}d}".format(n, digits)
            p_val = prefix
            m_val = mid
            s_val = suffix
            
            if var_type == "Prefix Value":
                p_val = "{}{}".format(prefix, num_str)
            elif var_type == "Mid Value":
                m_val = "{}{}".format(mid, num_str)
            elif var_type == "Suffix Value":
                s_val = "{}{}".format(suffix, num_str)

            parts = []
            if p_val: parts.append(p_val)
            if m_val: parts.append(m_val)
            if var_type == "Number":
                parts.append(num_str)
            if s_val: parts.append(s_val)

            tag_str = "".join(parts)
            for _ in range(repeat):
                generated_list.append(tag_str)

        for idx, tag in enumerate(generated_list):
            r_idx = self.grid.Rows.Add(Array[String]([str(idx + 1), tag]))
            self.grid.Rows[r_idx].DefaultCellStyle.Font = self.selected_font
            self.grid.Rows[r_idx].DefaultCellStyle.ForeColor = self.selected_color

    def InsertRowBelow(self, sender, event):
        cur_idx = self.grid.CurrentCell.RowIndex if self.grid.CurrentCell else self.grid.Rows.Count
        if cur_idx < 0: cur_idx = 0
        self.grid.Rows.Insert(cur_idx + 1, Array[String](["", "New Tag"]))
        for i, row in enumerate(self.grid.Rows):
            if not row.IsNewRow:
                row.Cells[0].Value = str(i + 1)
                row.DefaultCellStyle.Font = self.selected_font
                row.DefaultCellStyle.ForeColor = self.selected_color

    def OpenFontFormatting(self, sender, event):
        font_dlg = FontDialog()
        font_dlg.Font = self.selected_font
        if font_dlg.ShowDialog() == DialogResult.OK:
            self.selected_font = font_dlg.Font
            self.selected_color = font_dlg.Color
            for row in self.grid.Rows:
                if not row.IsNewRow:
                    row.DefaultCellStyle.Font = self.selected_font
                    row.DefaultCellStyle.ForeColor = self.selected_color
            UI.TaskDialog.Show("Formatting Updated", "Selected text formatting applied successfully.")

    def PushTagsToMainGridColumn(self, sender, event):
        tag_values = []
        for r in range(self.grid.Rows.Count):
            row = self.grid.Rows[r]
            if not row.IsNewRow:
                v = row.Cells[1].Value
                tag_values.append("" if v is None else str(v))

        if not tag_values:
            UI.TaskDialog.Show("Warning", "No generated tags found in the table.")
            return

        if not self.parent_main_form or self.parent_main_form.grid.Rows.Count == 0:
            UI.TaskDialog.Show("Warning", "No rows loaded in the main grid.")
            return

        editable_columns = []
        for c in range(self.parent_main_form.grid.ColumnCount):
            col_obj = self.parent_main_form.grid.Columns[c]
            raw_h = col_obj.Name.replace(" [Filtered]", "").strip()
            if not self.parent_main_form.IsHeaderReadOnly(raw_h) and not col_obj.ReadOnly:
                editable_columns.append(raw_h)

        if not editable_columns:
            UI.TaskDialog.Show("Warning", "No editable columns are available in the main grid.")
            return

        picker_dlg = Form()
        picker_dlg.Text = "Select Target Column"
        picker_dlg.Size = Size(420, 200)
        picker_dlg.StartPosition = FormStartPosition.CenterParent
        picker_dlg.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
        picker_dlg.MaximizeBox = False
        picker_dlg.MinimizeBox = False

        Label(Text="Select column to populate with generated tags:", Location=Point(15, 15), Size=Size(375, 20)).Parent = picker_dlg
        cb_cols = ComboBox(Location=Point(15, 45), Size=Size(375, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        for h in editable_columns:
            cb_cols.Items.Add(h)

        curr_col_name = None
        if self.parent_main_form.grid.CurrentCell:
            curr_col_idx = self.parent_main_form.grid.CurrentCell.ColumnIndex
            curr_col_name = self.parent_main_form.grid.Columns[curr_col_idx].Name.replace(" [Filtered]", "").strip()

        if curr_col_name and curr_col_name in editable_columns:
            cb_cols.SelectedItem = curr_col_name
        elif cb_cols.Items.Count > 0:
            cb_cols.SelectedIndex = 0
        cb_cols.Parent = picker_dlg

        btn_apply = Button(Text="Apply", Location=Point(215, 105), Size=Size(85, 30), DialogResult=DialogResult.OK, BackColor=Color.LightGreen)
        btn_apply.Parent = picker_dlg
        btn_cancel = Button(Text="Cancel", Location=Point(305, 105), Size=Size(85, 30), DialogResult=DialogResult.Cancel)
        btn_cancel.Parent = picker_dlg
        picker_dlg.AcceptButton = btn_apply
        picker_dlg.CancelButton = btn_cancel

        if picker_dlg.ShowDialog() != DialogResult.OK or not cb_cols.SelectedItem:
            return

        target_col_name = str(cb_cols.SelectedItem)
        main_grid_col_idx = -1
        for c in range(self.parent_main_form.grid.ColumnCount):
            raw_h = self.parent_main_form.grid.Columns[c].Name.replace(" [Filtered]", "").strip()
            if raw_h == target_col_name:
                main_grid_col_idx = c
                break

        if main_grid_col_idx == -1:
            return

        master_col_idx = -1
        if target_col_name in self.parent_main_form.master_headers:
            master_col_idx = self.parent_main_form.master_headers.index(target_col_name)

        undo_batch = []
        updated_count = 0
        total_tags = len(tag_values)

        for r in range(self.parent_main_form.grid.Rows.Count):
            main_row = self.parent_main_form.grid.Rows[r]
            if not main_row.Cells[1].Value or str(main_row.Cells[1].Value).strip() == "":
                continue

            if updated_count >= total_tags:
                break

            new_val = tag_values[updated_count]
            old_val = str(main_row.Cells[main_grid_col_idx].Value or "")
            main_row.Cells[main_grid_col_idx].Value = new_val

            row_serial = str(main_row.Cells[0].Value or "")
            undo_batch.append((r, main_grid_col_idx, target_col_name, row_serial, old_val, new_val))

            if master_col_idx != -1:
                for m_row in self.parent_main_form.master_rows:
                    if str(m_row[0]) == row_serial:
                        m_row[master_col_idx] = new_val
                        break

            updated_count += 1

        if undo_batch:
            self.parent_main_form.PushUndoAction(undo_batch)

        UI.TaskDialog.Show("Success", "Pushed {} tag(s) to column '{}' successfully.".format(updated_count, target_col_name))

    def ExportTags(self, sender, event):
        if self.grid.Rows.Count == 0:
            UI.TaskDialog.Show("Warning", "No tags to export.")
            return

        save_dialog = SaveFileDialog()
        save_dialog.Filter = "CSV File (*.csv)|*.csv"
        save_dialog.FileName = "Generated_Tags.csv"
        if save_dialog.ShowDialog() == DialogResult.OK:
            with open(save_dialog.FileName, 'w' if sys.version_info[0] >= 3 else 'wb') as f:
                writer = csv.writer(f, lineterminator='\n')
                writer.writerow(["Index", "Generated Tag"])
                for r in range(self.grid.Rows.Count):
                    cell_val = self.grid.Rows[r].Cells[1].Value
                    if cell_val:
                        writer.writerow([str(r + 1), str(cell_val)])
            UI.TaskDialog.Show("Success", "Tags successfully exported.")

class MultiColumnExtractorForm(Form):
    def __init__(self, parent_form):
        self.Text = "Multi-Column Data Extraction & Conditional Builder"
        self.Size = Size(1180, 780)
        self.StartPosition = FormStartPosition.CenterParent
        self.FormBorderStyle = System.Windows.Forms.FormBorderStyle.Sizable
        self.MinimumSize = Size(1000, 650)
        self.parent_form = parent_form

        self.available_cols = [h for h in self.parent_form.master_headers if h != "Serial No"]
        self.component_rows = []
        self.condition_rows = []

        self.SetupUI()
        self.AddDefaultComponents()
        self.AddConditionRow()
        self.RefreshPreview(None, None)

    def SetupUI(self):
        self.grp_extract = GroupBox(Text="1. Extraction Components (Add columns to combine)", Location=Point(15, 10), Size=Size(1135, 160))
        self.grp_extract.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        self.Controls.Add(self.grp_extract)

        self.pnl_components = Panel(Location=Point(10, 20), Size=Size(1115, 80))
        self.pnl_components.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        self.pnl_components.AutoScroll = True
        self.grp_extract.Controls.Add(self.pnl_components)

        self.btn_add_source = Button(Text="+ Add Source Component", Location=Point(15, 115), Size=Size(190, 32), BackColor=Color.LightSkyBlue)
        self.btn_add_source.Font = Font(self.btn_add_source.Font, FontStyle.Bold)
        self.btn_add_source.Click += lambda s, e: self.AddComponentRow()
        self.grp_extract.Controls.Add(self.btn_add_source)

        Label(Text="Join Delimiter between components:", Location=Point(230, 122), Size=Size(210, 20)).Parent = self.grp_extract
        self.txt_join_delimiter = TextBox(Location=Point(445, 119), Size=Size(60, 22), Text="-")
        self.txt_join_delimiter.Parent = self.grp_extract

        self.grp_logic = GroupBox(Text="2. Conditional Logic (IF extracted data matches, REPLACE with value)", Location=Point(15, 180), Size=Size(1135, 120))
        self.grp_logic.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        self.Controls.Add(self.grp_logic)

        self.pnl_conditions = Panel(Location=Point(10, 20), Size=Size(1115, 55))
        self.pnl_conditions.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        self.pnl_conditions.AutoScroll = True
        self.grp_logic.Controls.Add(self.pnl_conditions)

        self.btn_add_if = Button(Text="+ Add IF Condition", Location=Point(15, 80), Size=Size(160, 28), BackColor=Color.LightGoldenrodYellow)
        self.btn_add_if.Click += lambda s, e: self.AddConditionRow()
        self.grp_logic.Controls.Add(self.btn_add_if)

        self.grid_preview = DataGridView(Location=Point(15, 310), Size=Size(1135, 330))
        self.grid_preview.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        self.grid_preview.AllowUserToAddRows = False
        self.grid_preview.ReadOnly = True
        self.grid_preview.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        self.Controls.Add(self.grid_preview)

        pnl_bottom = Panel(Location=Point(15, 650), Size=Size(1135, 80))
        pnl_bottom.Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        self.Controls.Add(pnl_bottom)

        self.btn_preview = Button(Text="Refresh Preview", Location=Point(15, 15), Size=Size(150, 42), BackColor=Color.LightSkyBlue)
        self.btn_preview.Font = Font(self.btn_preview.Font, FontStyle.Bold)
        self.btn_preview.Click += self.RefreshPreview
        pnl_bottom.Controls.Add(self.btn_preview)

        Label(Text="Target New Column Name:", Location=Point(180, 15), Size=Size(150, 20)).Parent = pnl_bottom
        self.txt_target_col = TextBox(Location=Point(340, 12), Size=Size(200, 22), Text="Calculated_Code")
        self.txt_target_col.Parent = pnl_bottom

        Label(Text="Or Overwrite Existing Column:", Location=Point(180, 42), Size=Size(160, 20)).Parent = pnl_bottom
        self.cb_overwrite_col = ComboBox(Location=Point(340, 39), Size=Size(200, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        self.cb_overwrite_col.Items.Add("-- Create as New Column --")
        for h in self.available_cols:
            if not self.parent_form.IsHeaderReadOnly(h):
                self.cb_overwrite_col.Items.Add(h)
        self.cb_overwrite_col.SelectedIndex = 0
        self.cb_overwrite_col.Parent = pnl_bottom

        self.btn_apply = Button(Text="Apply Create Column in Grid", Location=Point(560, 12), Size=Size(260, 48), BackColor=Color.LightGreen)
        self.btn_apply.Font = Font(self.btn_apply.Font, FontStyle.Bold)
        self.btn_apply.Click += self.ApplyCreateColumn
        pnl_bottom.Controls.Add(self.btn_apply)

        self.btn_close = Button(Text="Close", Location=Point(1030, 18), Size=Size(90, 36))
        self.btn_close.Click += lambda s, e: self.Close()
        pnl_bottom.Controls.Add(self.btn_close)

    def AddDefaultComponents(self):
        c1 = "Element ID" if "Element ID" in self.available_cols else (self.available_cols[0] if self.available_cols else "")
        c2 = "Category" if "Category" in self.available_cols else (self.available_cols[1] if len(self.available_cols) > 1 else "")
        self.AddComponentRow(c1)
        self.AddComponentRow(c2)

    def AddComponentRow(self, default_col=None):
        idx = len(self.component_rows)
        y = idx * 30

        lbl = Label(Text="Part {}:".format(idx + 1), Location=Point(5, y + 4), Size=Size(50, 20))
        self.pnl_components.Controls.Add(lbl)

        cb_col = ComboBox(Location=Point(60, y + 1), Size=Size(170, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        for h in self.available_cols:
            cb_col.Items.Add(h)
        if default_col and default_col in cb_col.Items:
            cb_col.SelectedItem = default_col
        elif cb_col.Items.Count > 0:
            cb_col.SelectedIndex = 0
        self.pnl_components.Controls.Add(cb_col)

        Label(Text="Mode:", Location=Point(240, y + 4), Size=Size(45, 20)).Parent = self.pnl_components
        cb_mode = ComboBox(Location=Point(290, y + 1), Size=Size(150, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        cb_mode.Items.AddRange(Array[String](["Full Text", "Left (N chars)", "Right (N chars)", "Mid (Start,Len)", "Regex Match", "Split Delimiter Index"]))
        cb_mode.SelectedIndex = 0
        self.pnl_components.Controls.Add(cb_mode)

        Label(Text="Args (e.g. 2 or 0,2 or -):", Location=Point(450, y + 4), Size=Size(135, 20)).Parent = self.pnl_components
        txt_args = TextBox(Location=Point(590, y + 1), Size=Size(100, 22))
        self.pnl_components.Controls.Add(txt_args)

        Label(Text="Prefix/Suffix:", Location=Point(700, y + 4), Size=Size(80, 20)).Parent = self.pnl_components
        txt_wrap = TextBox(Location=Point(785, y + 1), Size=Size(90, 22))
        self.pnl_components.Controls.Add(txt_wrap)

        btn_del = Button(Text="X", Location=Point(885, y), Size=Size(26, 24), BackColor=Color.LightCoral)
        self.pnl_components.Controls.Add(btn_del)

        row_data = {
            'lbl': lbl, 'cb_col': cb_col, 'cb_mode': cb_mode,
            'txt_args': txt_args, 'txt_wrap': txt_wrap, 'btn_del': btn_del
        }
        btn_del.Click += lambda s, e: self.RemoveComponentRow(row_data)
        self.component_rows.append(row_data)
        self.pnl_components.Height = max(80, len(self.component_rows) * 32)
        self.grp_extract.Height = self.pnl_components.Height + 80

    def RemoveComponentRow(self, row_data):
        if len(self.component_rows) <= 1:
            return
        for ctrl in [row_data['lbl'], row_data['cb_col'], row_data['cb_mode'], row_data['txt_args'], row_data['txt_wrap'], row_data['btn_del']]:
            self.pnl_components.Controls.Remove(ctrl)
        self.component_rows.remove(row_data)
        for i, r in enumerate(self.component_rows):
            y = i * 30
            r['lbl'].Text = "Part {}:".format(i + 1)
            r['lbl'].Location = Point(5, y + 4)
            r['cb_col'].Location = Point(60, y + 1)
            r['cb_mode'].Location = Point(290, y + 1)
            r['txt_args'].Location = Point(590, y + 1)
            r['txt_wrap'].Location = Point(785, y + 1)
            r['btn_del'].Location = Point(885, y)
        self.pnl_components.Height = max(80, len(self.component_rows) * 32)
        self.grp_extract.Height = self.pnl_components.Height + 80

    def AddConditionRow(self):
        idx = len(self.condition_rows)
        y = idx * 30

        lbl_if = Label(Text="IF output", Location=Point(5, y + 4), Size=Size(60, 20))
        self.pnl_conditions.Controls.Add(lbl_if)

        cb_op = ComboBox(Location=Point(70, y + 1), Size=Size(120, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        cb_op.Items.AddRange(Array[String](["Equals", "Contains", "Starts With", "Ends With", "Does Not Equal", "Is Blank", "Is Not Blank"]))
        cb_op.SelectedIndex = 0
        self.pnl_conditions.Controls.Add(cb_op)

        txt_match = TextBox(Location=Point(195, y + 1), Size=Size(175, 22))
        self.pnl_conditions.Controls.Add(txt_match)

        Label(Text="THEN Replace With:", Location=Point(380, y + 4), Size=Size(120, 20)).Parent = self.pnl_conditions
        txt_replace = TextBox(Location=Point(505, y + 1), Size=Size(190, 22))
        self.pnl_conditions.Controls.Add(txt_replace)

        chk_case = CheckBox(Text="Match Case", Location=Point(705, y + 2), Size=Size(95, 22), Checked=False)
        self.pnl_conditions.Controls.Add(chk_case)

        btn_del = Button(Text="X", Location=Point(805, y), Size=Size(26, 24), BackColor=Color.LightCoral)
        self.pnl_conditions.Controls.Add(btn_del)

        row_data = {
            'lbl_if': lbl_if, 'cb_op': cb_op, 'txt_match': txt_match,
            'txt_replace': txt_replace, 'chk_case': chk_case, 'btn_del': btn_del
        }
        btn_del.Click += lambda s, e: self.RemoveConditionRow(row_data)
        self.condition_rows.append(row_data)
        self.pnl_conditions.Height = max(55, len(self.condition_rows) * 32)
        self.grp_logic.Height = self.pnl_conditions.Height + 70

    def RemoveConditionRow(self, row_data):
        for ctrl in [row_data['lbl_if'], row_data['cb_op'], row_data['txt_match'], row_data['txt_replace'], row_data['chk_case'], row_data['btn_del']]:
            self.pnl_conditions.Controls.Remove(ctrl)
        self.condition_rows.remove(row_data)
        for i, r in enumerate(self.condition_rows):
            y = i * 30
            r['lbl_if'].Location = Point(5, y + 4)
            r['cb_op'].Location = Point(70, y + 1)
            r['txt_match'].Location = Point(195, y + 1)
            r['txt_replace'].Location = Point(505, y + 1)
            r['chk_case'].Location = Point(705, y + 2)
            r['btn_del'].Location = Point(805, y)
        self.pnl_conditions.Height = max(55, len(self.condition_rows) * 32)
        self.grp_logic.Height = self.pnl_conditions.Height + 70

    def EvaluateRow(self, master_row):
        join_delimit = self.txt_join_delimiter.Text
        parts = []

        for comp in self.component_rows:
            col_name = str(comp['cb_col'].SelectedItem or "")
            mode = str(comp['cb_mode'].SelectedItem or "Full Text")
            args = comp['txt_args'].Text.strip()
            wrapper = comp['txt_wrap'].Text

            val = ""
            if col_name in self.parent_form.master_headers:
                c_idx = self.parent_form.master_headers.index(col_name)
                if c_idx < len(master_row):
                    val = str(master_row[c_idx] or "").strip()

            extracted = val
            try:
                if mode == "Left (N chars)" and args.isdigit():
                    extracted = val[:int(args)]
                elif mode == "Right (N chars)" and args.isdigit():
                    extracted = val[-int(args):]
                elif mode == "Mid (Start,Len)" and "," in args:
                    sp = args.split(",")
                    s_idx = int(sp[0].strip())
                    l_idx = int(sp[1].strip())
                    extracted = val[s_idx:s_idx+l_idx]
                elif mode == "Regex Match" and args:
                    m = re.search(args, val)
                    extracted = m.group(0) if m else ""
                elif mode == "Split Delimiter Index" and "," in args:
                    sp = args.split(",")
                    d = sp[0]
                    i = int(sp[1].strip())
                    tokens = val.split(d)
                    extracted = tokens[i] if 0 <= i < len(tokens) else ""
            except:
                pass

            if wrapper and extracted:
                extracted = wrapper.replace("{0}", extracted) if "{0}" in wrapper else (wrapper + extracted)
            parts.append(extracted)

        joined_output = join_delimit.join([p for p in parts if p])

        for cond in self.condition_rows:
            op = cond['cb_op'].SelectedItem
            target = cond['txt_match'].Text
            rep = cond['txt_replace'].Text
            match_case = cond['chk_case'].Checked

            val_to_test = joined_output if match_case else joined_output.lower()
            target_to_test = target if match_case else target.lower()

            matched = False
            if op == "Equals" and val_to_test == target_to_test: matched = True
            elif op == "Contains" and target_to_test in val_to_test: matched = True
            elif op == "Starts With" and val_to_test.startswith(target_to_test): matched = True
            elif op == "Ends With" and val_to_test.endswith(target_to_test): matched = True
            elif op == "Does Not Equal" and val_to_test != target_to_test: matched = True
            elif op == "Is Blank" and val_to_test == "": matched = True
            elif op == "Is Not Blank" and val_to_test != "": matched = True

            if matched:
                joined_output = rep
                break

        return joined_output

    def RefreshPreview(self, sender, event):
        self.grid_preview.Columns.Clear()
        self.grid_preview.Rows.Clear()

        if not self.parent_form.master_rows:
            return

        cols_to_show = ["Serial No"]
        for comp in self.component_rows:
            c_name = str(comp['cb_col'].SelectedItem or "")
            if c_name and c_name not in cols_to_show:
                cols_to_show.append(c_name)
        cols_to_show.append("Calculated_Output")

        for h in cols_to_show:
            self.grid_preview.Columns.Add(h, h)

        for row in self.parent_form.master_rows[:150]:
            row_vals = []
            for h in cols_to_show[:-1]:
                if h in self.parent_form.master_headers:
                    idx = self.parent_form.master_headers.index(h)
                    row_vals.append(str(row[idx] or "") if idx < len(row) else "")
                else:
                    row_vals.append("")
            calc_val = self.EvaluateRow(row)
            row_vals.append(calc_val)
            self.grid_preview.Rows.Add(Array[String](row_vals))

        if self.grid_preview.Columns.Count > 0:
            last_col = self.grid_preview.Columns[self.grid_preview.Columns.Count - 1]
            last_col.DefaultCellStyle.BackColor = Color.LightYellow
            last_col.DefaultCellStyle.Font = Font(self.grid_preview.Font, FontStyle.Bold)

    def ApplyCreateColumn(self, sender, event):
        if not self.parent_form.master_rows:
            UI.TaskDialog.Show("Warning", "No master data rows available.")
            return

        target_col = self.txt_target_col.Text.strip()
        if self.cb_overwrite_col.SelectedIndex > 0:
            target_col = self.cb_overwrite_col.SelectedItem

        if not target_col:
            UI.TaskDialog.Show("Warning", "Please provide a target column name.")
            return

        if target_col not in self.parent_form.master_headers:
            self.parent_form.master_headers.append(target_col)
            for r in self.parent_form.master_rows:
                r.append("")
            c_idx = self.parent_form.grid.Columns.Add(target_col, target_col)
            self.parent_form.grid.Columns[c_idx].ReadOnly = False
            self.parent_form.grid.Columns[c_idx].SortMode = DataGridViewColumnSortMode.NotSortable
            self.parent_form.cb_dup.Items.Add(target_col)

        target_idx = self.parent_form.master_headers.index(target_col)
        for r in self.parent_form.master_rows:
            calc_val = self.EvaluateRow(r)
            while len(r) <= target_idx:
                r.append("")
            r[target_idx] = calc_val

        self.parent_form.PopulateGrid(self.parent_form.txt_search.Text.lower())
        UI.TaskDialog.Show("Success", "Formula calculations successfully applied to column '{}' across all rows.".format(target_col))
        self.Close()

class TextToColumnsForm(Form):
    def __init__(self, parent_form, column_name):
        self.Text = "Text to Columns & Segment Editor: " + column_name
        self.Size = Size(1180, 780)
        self.StartPosition = FormStartPosition.CenterParent
        self.FormBorderStyle = System.Windows.Forms.FormBorderStyle.Sizable
        self.MinimumSize = Size(1000, 650)
        self.parent_form = parent_form
        self.column_name = column_name

        self.segment_count = 5
        self.SetupUI()
        self.ExecuteSplit(None, None)

    def SetupUI(self):
        grp_settings = GroupBox(Text="1. Split Settings", Location=Point(15, 10), Size=Size(1135, 90))
        grp_settings.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        self.Controls.Add(grp_settings)

        self.rb_delimiter = RadioButton(Text="Split by Character / Delimiter:", Location=Point(15, 20), Size=Size(185, 22), Checked=True)
        self.rb_delimiter.Parent = grp_settings

        self.cb_delimiter = ComboBox(Location=Point(205, 18), Size=Size(115, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        self.cb_delimiter.Items.AddRange(Array[String](["Hyphen (-)", "Underscore (_)", "Space ( )", "Period (.)", "Slash (/)", "Colon (:)", "Custom"]))
        self.cb_delimiter.SelectedIndex = 0
        self.cb_delimiter.SelectedIndexChanged += lambda s, e: setattr(self.txt_custom_del, 'Enabled', self.cb_delimiter.SelectedItem == "Custom")
        self.cb_delimiter.Parent = grp_settings

        self.txt_custom_del = TextBox(Location=Point(325, 19), Size=Size(60, 22), Enabled=False)
        self.txt_custom_del.Parent = grp_settings

        self.rb_lengths = RadioButton(Text="Split by Character Lengths (e.g. 2,1,2,1,2):", Location=Point(15, 52), Size=Size(255, 22))
        self.rb_lengths.Parent = grp_settings

        self.txt_lengths = TextBox(Location=Point(275, 50), Size=Size(200, 22), Text="2, 1, 2, 1, 2")
        self.txt_lengths.Parent = grp_settings

        self.btn_reset_split = Button(Text="Reset / Refresh Split", Location=Point(960, 16), Size=Size(160, 42), BackColor=Color.LightSkyBlue)
        self.btn_reset_split.Font = Font(self.btn_reset_split.Font, FontStyle.Bold)
        self.btn_reset_split.Click += self.ExecuteSplit
        self.btn_reset_split.Anchor = AnchorStyles.Top | AnchorStyles.Right
        self.btn_reset_split.Parent = grp_settings

        self.btn_add_seg = Button(Text="+ Add Segment Col", Location=Point(15, 108), Size=Size(145, 30), BackColor=Color.LightGreen)
        self.btn_add_seg.Font = Font(self.btn_add_seg.Font, FontStyle.Bold)
        self.btn_add_seg.Click += self.AddSegmentColumn
        self.Controls.Add(self.btn_add_seg)

        self.btn_del_seg = Button(Text="- Delete Segment Col", Location=Point(165, 108), Size=Size(145, 30), BackColor=Color.LightSalmon)
        self.btn_del_seg.Click += self.DeleteSegmentColumn
        self.Controls.Add(self.btn_del_seg)

        self.btn_prefix_suffix = Button(Text="Prefix / Suffix Manager (Add / Remove)", Location=Point(315, 108), Size=Size(245, 30), BackColor=Color.Khaki)
        self.btn_prefix_suffix.Click += self.OpenPrefixSuffixManager
        self.Controls.Add(self.btn_prefix_suffix)

        self.btn_fr = Button(Text="Find Replace (Ctrl+H)", Location=Point(565, 108), Size=Size(160, 30))
        self.btn_fr.Click += self.OpenGridFindReplace
        self.Controls.Add(self.btn_fr)

        self.btn_clear_filters = Button(Text="Clear Segment Filters", Location=Point(730, 108), Size=Size(160, 30), BackColor=Color.LightGoldenrodYellow)
        self.btn_clear_filters.Click += lambda s, e: self.ExecuteSplit(None, None)
        self.Controls.Add(self.btn_clear_filters)

        self.grid = DataGridView(Location=Point(15, 145), Size=Size(1135, 520))
        self.grid.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        self.grid.AllowUserToAddRows = False
        self.grid.SelectionMode = DataGridViewSelectionMode.CellSelect
        self.Controls.Add(self.grid)

        pnl_merge = Panel(Location=Point(15, 675), Size=Size(1135, 55))
        pnl_merge.Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        self.Controls.Add(pnl_merge)

        Label(Text="Re-Combine Delimiter:", Location=Point(15, 18), Size=Size(140, 20)).Parent = pnl_merge
        self.txt_merge_del = TextBox(Location=Point(155, 15), Size=Size(55, 22), Text="-")
        self.txt_merge_del.Parent = pnl_merge

        self.btn_merge_save = Button(Text="Merge Update Original Column", Location=Point(230, 10), Size=Size(270, 36), BackColor=Color.LightGreen)
        self.btn_merge_save.Font = Font(self.btn_merge_save.Font, FontStyle.Bold)
        self.btn_merge_save.Click += self.MergeSaveBack
        pnl_merge.Controls.Add(self.btn_merge_save)

        self.btn_cancel = Button(Text="Cancel", Location=Point(1030, 10), Size=Size(95, 36))
        self.btn_cancel.Click += lambda s, e: self.Close()
        pnl_merge.Controls.Add(self.btn_cancel)

    def GetDelimiter(self):
        sel = self.cb_delimiter.SelectedItem
        if sel == "Hyphen (-)": return "-"
        if sel == "Underscore (_)": return "_"
        if sel == "Space ( )": return " "
        if sel == "Period (.)": return "."
        if sel == "Slash (/)": return "/"
        if sel == "Colon (:)": return ":"
        if sel == "Custom": return self.txt_custom_del.Text
        return "-"

    def ExecuteSplit(self, sender, event):
        self.grid.Columns.Clear()
        self.grid.Rows.Clear()

        if self.column_name not in self.parent_form.master_headers:
            return

        src_col_idx = self.parent_form.master_headers.index(self.column_name)
        delimit = self.GetDelimiter()
        is_fixed_length = self.rb_lengths.Checked

        lengths = []
        if is_fixed_length:
            try:
                lengths = [int(x.strip()) for x in self.txt_lengths.Text.split(",") if x.strip().isdigit()]
            except:
                lengths = [2, 1, 2, 1, 2]

        parsed_rows = []
        max_segments = self.segment_count

        for idx, row in enumerate(self.parent_form.master_rows):
            serial_val = str(row[0] or "")
            orig_val = str(row[src_col_idx] or "") if src_col_idx < len(row) else ""
            segments = []

            if orig_val:
                if is_fixed_length and lengths:
                    curr_pos = 0
                    for l in lengths:
                        segments.append(orig_val[curr_pos:curr_pos+l])
                        curr_pos += l
                    if curr_pos < len(orig_val):
                        segments.append(orig_val[curr_pos:])
                else:
                    segments = orig_val.split(delimit)
            parsed_rows.append((serial_val, orig_val, segments))
            max_segments = max(max_segments, len(segments))

        self.segment_count = max(self.segment_count, max_segments)

        self.grid.Columns.Add("Serial No", "Serial No")
        self.grid.Columns[0].ReadOnly = True
        self.grid.Columns[0].Width = 70

        orig_header = "Original ({})".format(self.column_name)
        self.grid.Columns.Add("Original", orig_header)
        self.grid.Columns[1].ReadOnly = True
        self.grid.Columns[1].Width = 160
        self.grid.Columns[1].DefaultCellStyle.BackColor = Color.WhiteSmoke

        for s_i in range(self.segment_count):
            c_name = "Segment {}".format(s_i + 1)
            c_idx = self.grid.Columns.Add(c_name, c_name)
            self.grid.Columns[c_idx].ReadOnly = False
            self.grid.Columns[c_idx].Width = 110

        for s_no, o_val, segs in parsed_rows:
            row_data = [s_no, o_val]
            for s_i in range(self.segment_count):
                row_data.append(segs[s_i] if s_i < len(segs) else "")
            self.grid.Rows.Add(Array[String](row_data))

    def AddSegmentColumn(self, sender, event):
        self.segment_count += 1
        c_name = "Segment {}".format(self.segment_count)
        c_idx = self.grid.Columns.Add(c_name, c_name)
        self.grid.Columns[c_idx].ReadOnly = False
        self.grid.Columns[c_idx].Width = 110

    def DeleteSegmentColumn(self, sender, event):
        if self.segment_count > 1 and self.grid.ColumnCount > 2:
            self.grid.Columns.RemoveAt(self.grid.ColumnCount - 1)
            self.segment_count -= 1

    def OpenPrefixSuffixManager(self, sender, event):
        prompt = TextInputForm("Prefix / Suffix Manager", "Enter Prefix or Suffix (e.g. +PREFIX_ or _SUFFIX+):", "")
        if prompt.ShowDialog() == DialogResult.OK and prompt.result_text:
            token = prompt.result_text
            for cell in self.grid.SelectedCells:
                if cell.ColumnIndex >= 2:
                    curr = str(cell.Value or "")
                    if token.startswith("+"):
                        cell.Value = token[1:] + curr
                    elif token.endswith("+"):
                        cell.Value = curr + token[:-1]
                    else:
                        cell.Value = token + curr

    def OpenGridFindReplace(self, sender, event):
        prompt_f = TextInputForm("Find", "Text to Find:", "")
        if prompt_f.ShowDialog() == DialogResult.OK:
            prompt_r = TextInputForm("Replace", "Replace with:", "")
            if prompt_r.ShowDialog() == DialogResult.OK:
                f_str = prompt_f.result_text
                r_str = prompt_r.result_text
                count = 0
                for r in range(self.grid.Rows.Count):
                    for c in range(2, self.grid.ColumnCount):
                        v = self.grid.Rows[r].Cells[c].Value
                        if v and f_str in str(v):
                            self.grid.Rows[r].Cells[c].Value = str(v).replace(f_str, r_str)
                            count += 1
                UI.TaskDialog.Show("Find & Replace", "Updated {} segment cells.".format(count))

    def MergeSaveBack(self, sender, event):
        delimit = self.txt_merge_del.Text
        if self.column_name not in self.parent_form.master_headers:
            return

        target_idx = self.parent_form.master_headers.index(self.column_name)
        for r_idx in range(self.grid.Rows.Count):
            segs = []
            for c in range(2, self.grid.ColumnCount):
                val = str(self.grid.Rows[r_idx].Cells[c].Value or "").strip()
                if val:
                    segs.append(val)
            recombined = delimit.join(segs)

            serial_no = str(self.grid.Rows[r_idx].Cells[0].Value or "")
            for m_row in self.parent_form.master_rows:
                if str(m_row[0]) == serial_no:
                    m_row[target_idx] = recombined
                    break

        self.parent_form.PopulateGrid(self.parent_form.txt_search.Text.lower())
        UI.TaskDialog.Show("Merge Complete", "Original column '{}' successfully updated with recombined segment data.".format(self.column_name))
        self.Close()

class NearestElementFinderForm(Form):
    def __init__(self, parent_form):
        self.Text = "Identify Nearest Element"
        self.Size = Size(460, 260)
        self.StartPosition = FormStartPosition.CenterParent
        self.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
        self.parent_form = parent_form

        Label(Text="Finds the closest element to the currently selected grid row,", Location=Point(15, 18), Size=Size(410, 20)).Parent = self
        Label(Text="measured in 3D space (host document only).", Location=Point(15, 38), Size=Size(410, 20)).Parent = self

        Label(Text="Search Category Filter (optional):", Location=Point(15, 68), Size=Size(200, 20)).Parent = self
        self.txt_cat_filter = TextBox(Location=Point(220, 65), Size=Size(205, 22))
        self.txt_cat_filter.Parent = self

        self.lbl_result = Label(Text="", Location=Point(15, 100), Size=Size(410, 60))
        self.lbl_result.Parent = self

        self.btn_run = Button(Text="Find Closest Element", Location=Point(15, 175), Size=Size(410, 38), BackColor=Color.LightSkyBlue)
        self.btn_run.Click += self.RunFinder
        self.btn_run.Parent = self

    def GetElementLocationPoint(self, elem):
        try:
            loc = getattr(elem, "Location", None)
            if isinstance(loc, DB.LocationPoint):
                return loc.Point
            if isinstance(loc, DB.LocationCurve):
                return loc.Curve.Evaluate(0.5, True)
            bbox = elem.get_BoundingBox(None)
            if bbox:
                return DB.XYZ((bbox.Min.X + bbox.Max.X) * 0.5,
                               (bbox.Min.Y + bbox.Max.Y) * 0.5,
                               (bbox.Min.Z + bbox.Max.Z) * 0.5)
        except Exception:
            pass
        return None

    def RunFinder(self, sender, event):
        if not self.parent_form.master_rows or not self.parent_form.grid.CurrentCell:
            UI.TaskDialog.Show("Nearest Element", "Please select a row in the main grid first.")
            return

        row_idx = self.parent_form.grid.CurrentCell.RowIndex
        if row_idx < 0 or row_idx >= self.parent_form.grid.Rows.Count:
            UI.TaskDialog.Show("Nearest Element", "Please select a valid row in the main grid first.")
            return

        source_id_val = self.parent_form.grid.Rows[row_idx].Cells[1].Value
        if not source_id_val:
            UI.TaskDialog.Show("Nearest Element", "The selected row has no Element ID.")
            return

        source_elem_id = MakeElementId(str(source_id_val))
        source_elem = doc.GetElement(source_elem_id)
        if not source_elem:
            UI.TaskDialog.Show("Nearest Element", "Source element could not be found in the model.")
            return

        source_pt = self.GetElementLocationPoint(source_elem)
        if source_pt is None:
            UI.TaskDialog.Show("Nearest Element", "Could not determine a location point for the selected element.")
            return

        cat_filter = self.txt_cat_filter.Text.strip().lower()
        best_elem = None
        best_dist = None

        for row in self.parent_form.master_rows:
            other_id_str = str(row[1]) if len(row) > 1 else ""
            if not other_id_str or other_id_str == str(GetIdVal(source_elem_id)):
                continue

            other_elem_id = MakeElementId(other_id_str)
            other_elem = doc.GetElement(other_elem_id) if other_elem_id else None
            if not other_elem:
                continue

            if cat_filter and other_elem.Category and cat_filter not in other_elem.Category.Name.lower():
                continue

            other_pt = self.GetElementLocationPoint(other_elem)
            if other_pt is None:
                continue

            dist = source_pt.DistanceTo(other_pt)
            if best_dist is None or dist < best_dist:
                best_dist = dist
                best_elem = other_elem

        if best_elem is None:
            self.lbl_result.Text = "No matching elements with a valid location were found."
            UI.TaskDialog.Show("Nearest Element", "No matching elements with a valid location were found.")
            return

        best_type = doc.GetElement(best_elem.GetTypeId()) if best_elem.GetTypeId() != DB.ElementId.InvalidElementId else None
        fam_name, type_name = GetRobustNames(best_type, best_elem)
        dist_ft = round(best_dist, 3)
        cat_name = best_elem.Category.Name if best_elem.Category else "N/A"

        self.lbl_result.Text = "Closest: ID {} | {} | {} : {} | Distance: {} ft".format(
            GetIdVal(best_elem), cat_name, fam_name, type_name, dist_ft)

        try:
            self.parent_form.zoom_handler.target_element_ids = [MakeElementId(GetIdVal(best_elem))]
            self.parent_form.zoom_event.Raise()
        except Exception:
            pass

        UI.TaskDialog.Show("Nearest Element Found", self.lbl_result.Text)

class RegexValidatorForm(Form):
    def __init__(self, parent_form, grid, headers, active_col):
        self.Text = "Automated Regex Validation Rules"
        self.Size = Size(520, 560)
        self.StartPosition = FormStartPosition.CenterParent
        self.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
        self.parent_form = parent_form
        self.grid = grid
        self.headers = headers
        self.active_col = active_col

        Label(Text="Target Column:", Location=Point(15, 15), Size=Size(100, 20)).Parent = self
        self.cb_col = ComboBox(Location=Point(120, 12), Size=Size(370, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        editable_headers = [h for h in headers if not self.parent_form.IsHeaderReadOnly(h)]
        for h in editable_headers:
            self.cb_col.Items.Add(h)
        if active_col and active_col in editable_headers:
            self.cb_col.SelectedItem = active_col
        elif self.cb_col.Items.Count > 0:
            self.cb_col.SelectedIndex = 0
        self.cb_col.Parent = self

        Label(Text="Regular Expression Pattern:", Location=Point(15, 48), Size=Size(300, 20)).Parent = self
        self.txt_pattern = TextBox(Location=Point(15, 73), Size=Size(475, 22), Text=r"^[A-Z0-9-]+$")
        self.txt_pattern.Parent = self

        self.chk_allow_blank = CheckBox(Text="Treat blank cells as valid (skip)", Location=Point(15, 105), Size=Size(300, 22), Checked=True)
        self.chk_allow_blank.Parent = self

        self.btn_validate = Button(Text="Run Validation Check", Location=Point(15, 138), Size=Size(475, 36), BackColor=Color.LightSkyBlue)
        self.btn_validate.Click += self.RunValidation
        self.btn_validate.Parent = self

        self.btn_highlight = Button(Text="Highlight Failing Cells in Grid", Location=Point(15, 180), Size=Size(230, 30), BackColor=Color.LightCoral)
        self.btn_highlight.Click += self.HighlightFailures
        self.btn_highlight.Parent = self

        self.btn_clear_hi = Button(Text="Clear Highlights", Location=Point(255, 180), Size=Size(235, 30))
        self.btn_clear_hi.Click += self.ClearHighlights
        self.btn_clear_hi.Parent = self

        self.lst_failures = ListBox(Location=Point(15, 220), Size=Size(475, 290))
        self.lst_failures.Font = Font("Consolas", 8.5)
        self.Controls.Add(self.lst_failures)

        self.failing_cells = []

    def RunValidation(self, sender, event):
        col_name = self.cb_col.SelectedItem
        pattern = self.txt_pattern.Text
        if not col_name:
            UI.TaskDialog.Show("Warning", "Please select a target column.")
            return

        try:
            regex = re.compile(pattern)
        except Exception as ex:
            UI.TaskDialog.Show("Invalid Pattern", "The regular expression could not be compiled:\n" + str(ex))
            return

        col_idx = -1
        for c in range(self.grid.ColumnCount):
            if self.grid.Columns[c].Name.replace(" [Filtered]", "").strip() == col_name:
                col_idx = c
                break

        if col_idx == -1:
            UI.TaskDialog.Show("Warning", "Column could not be located in the grid.")
            return

        self.failing_cells = []
        self.lst_failures.Items.Clear()
        pass_count = 0
        fail_count = 0
        skip_count = 0

        for r in range(self.grid.Rows.Count):
            if not self.grid.Rows[r].Cells[1].Value:
                continue
            val = str(self.grid.Rows[r].Cells[col_idx].Value or "")
            if val == "" and self.chk_allow_blank.Checked:
                skip_count += 1
                continue

            if regex.match(val):
                pass_count += 1
            else:
                fail_count += 1
                serial = str(self.grid.Rows[r].Cells[0].Value or "")
                elem_id = str(self.grid.Rows[r].Cells[1].Value or "")
                self.failing_cells.append(r)
                self.lst_failures.Items.Add("Row {} (ID {}): '{}'".format(serial, elem_id, val))

        summary = "Validation complete for column '{}'.\n\nPassed: {}\nFailed: {}\nSkipped (blank): {}".format(
            col_name, pass_count, fail_count, skip_count)
        UI.TaskDialog.Show("Validation Results", summary)

    def HighlightFailures(self, sender, event):
        if not self.failing_cells:
            UI.TaskDialog.Show("Info", "Run validation first, or there are no failing cells to highlight.")
            return
        col_name = self.cb_col.SelectedItem
        col_idx = -1
        for c in range(self.grid.ColumnCount):
            if self.grid.Columns[c].Name.replace(" [Filtered]", "").strip() == col_name:
                col_idx = c
                break
        if col_idx == -1:
            return
        for r in self.failing_cells:
            if 0 <= r < self.grid.Rows.Count:
                self.grid.Rows[r].Cells[col_idx].Style.BackColor = self.parent_form.grid_colors["duplicate"]
                elem_id_str = str(self.grid.Rows[r].Cells[1].Value or "")
                if elem_id_str:
                    self.parent_form.highlighted_cells.add((elem_id_str, col_name))

    def ClearHighlights(self, sender, event):
        col_name = self.cb_col.SelectedItem
        for r in self.failing_cells:
            if 0 <= r < self.grid.Rows.Count:
                elem_id_str = str(self.grid.Rows[r].Cells[1].Value or "")
                if elem_id_str:
                    self.parent_form.highlighted_cells.discard((elem_id_str, col_name))
        self.parent_form.PopulateGrid(self.parent_form.txt_search.Text.lower())

# ----------------------------------------------------
# SHORTCUTS & OPTIONS HELP
# ----------------------------------------------------
class GroupByRuleForm(Form):
    """Creates ad-hoc row groups by matching a rule against a column, instead of
    hand-picking rows. Reuses the same collapsible manual-group mechanism, so
    stays a one-time snapshot: re-run after Sync/Refresh if you want it reapplied."""
    def __init__(self, parent_form):
        self.Text = "Group By Rule"
        self.Size = Size(480, 400)
        self.StartPosition = FormStartPosition.CenterParent
        self.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
        self.MaximizeBox = False
        self.parent_form = parent_form

        Label(Text="Column:", Location=Point(15, 15), Size=Size(90, 20)).Parent = self
        self.cb_col = ComboBox(Location=Point(115, 12), Size=Size(340, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        for h in parent_form.master_headers:
            if h != "Serial No":
                self.cb_col.Items.Add(h)
        if self.cb_col.Items.Count > 0:
            self.cb_col.SelectedIndex = 0
        self.cb_col.Parent = self

        Label(Text="Rule:", Location=Point(15, 50), Size=Size(90, 20)).Parent = self
        self.cb_rule = ComboBox(Location=Point(115, 47), Size=Size(200, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        self.cb_rule.Items.AddRange(Array[String](["Equals", "Contains", "Begins With", "Ends With", "Regex", "Numeric Range"]))
        self.cb_rule.SelectedIndex = 1
        self.cb_rule.SelectedIndexChanged += self.OnRuleChanged
        self.cb_rule.Parent = self

        Label(Text="Value:", Location=Point(15, 85), Size=Size(90, 20)).Parent = self
        self.txt_arg1 = TextBox(Location=Point(115, 82), Size=Size(340, 22))
        self.txt_arg1.Parent = self

        self.lbl_arg2 = Label(Text="To (range max):", Location=Point(15, 115), Size=Size(90, 20))
        self.lbl_arg2.Parent = self
        self.txt_arg2 = TextBox(Location=Point(115, 112), Size=Size(340, 22))
        self.txt_arg2.Parent = self
        self.lbl_arg2.Visible = False
        self.txt_arg2.Visible = False

        Label(Text="Group Name:", Location=Point(15, 150), Size=Size(90, 20)).Parent = self
        self.txt_name = TextBox(Location=Point(115, 147), Size=Size(340, 22), Text="Rule Group 1")
        self.txt_name.Parent = self

        self.lst_log = ListBox(Location=Point(15, 185), Size=Size(440, 140))
        self.lst_log.Font = Font("Consolas", 9)
        self.Controls.Add(self.lst_log)

        btn_create = Button(Text="Create Group From Rule", Location=Point(15, 335), Size=Size(220, 32), BackColor=Color.LightGreen)
        btn_create.Font = Font(btn_create.Font, FontStyle.Bold)
        btn_create.Click += self.OnCreate
        self.Controls.Add(btn_create)

        btn_close = Button(Text="Close", Location=Point(355, 335), Size=Size(100, 32))
        btn_close.Click += lambda s, e: self.Close()
        self.Controls.Add(btn_close)

    def OnRuleChanged(self, sender, event):
        is_range = (self.cb_rule.SelectedItem == "Numeric Range")
        self.lbl_arg2.Visible = is_range
        self.txt_arg2.Visible = is_range
        if is_range:
            self.lbl_arg2.Text = "To (range max):"

    def OnCreate(self, sender, event):
        if self.cb_col.SelectedIndex < 0:
            UI.TaskDialog.Show("Warning", "Pick a column.")
            return
        col = str(self.cb_col.SelectedItem)
        rule = str(self.cb_rule.SelectedItem)
        arg1 = self.txt_arg1.Text
        arg2 = self.txt_arg2.Text
        name = self.txt_name.Text.strip() or "Rule Group"
        n = self.parent_form.CreateManualGroupFromRule(col, rule, arg1, arg2, name)
        self.lst_log.Items.Add("'{0}' on [{1}] {2} '{3}'{4}  ->  {5} row(s) grouped".format(
            name, col, rule, arg1, (" to '{0}'".format(arg2) if rule == "Numeric Range" else ""), n))
        self._bump_name()

    def _bump_name(self):
        base = self.txt_name.Text.strip()
        m = re.match(r'^(.*?)(\d+)$', base)
        if m:
            self.txt_name.Text = "{0}{1}".format(m.group(1), int(m.group(2)) + 1)

class ShortcutsHelpForm(Form):
    def __init__(self):
        self.Text = "Shortcuts & Options Help"
        self.Size = Size(640, 660)
        self.StartPosition = FormStartPosition.CenterParent
        self.FormBorderStyle = System.Windows.Forms.FormBorderStyle.Sizable
        self.MinimumSize = Size(480, 400)

        lst = ListBox(Location=Point(15, 15), Size=Size(595, 560))
        lst.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        lst.Font = Font("Consolas", 9)
        self.Controls.Add(lst)

        entries = [
            ("--- Keyboard Shortcuts ---", ""),
            ("Ctrl+Z", "Undo last change"),
            ("Ctrl+Y", "Redo last undone change"),
            ("Ctrl+C", "Copy selected cell(s)/row(s)"),
            ("Ctrl+V", "Paste from clipboard into selection"),
            ("Delete", "Clear selected cell(s)"),
            ("Ctrl+H / Ctrl+F", "Open Find and Replace / Select (All)"),
            ("Ctrl+Shift+F", "Clear all column filters"),
            ("Ctrl+E", "Open Multi-Column Extract (Formula Builder)"),
            ("Ctrl+Shift+E", "Export to Excel / CSV"),
            ("Ctrl+T", "Open Text to Columns"),
            ("Ctrl+G", "Open Tag Generator"),
            ("Ctrl+B", "Open Select Types & Params (Bulk Selection)"),
            ("Ctrl+R / F5", "Sync / Refresh Data"),
            ("Ctrl+S", "Save Settings profile"),
            ("Ctrl+O", "Load Settings profile"),
            ("Ctrl+Shift+V", "Automated Regex Validation Rules"),
            ("Ctrl+Shift+A", "Push Changes to Revit Model"),
            ("Ctrl+Shift+Z", "Zoom to element in the CURRENT view"),
            ("Ctrl+Alt+Z", "Zoom to element - pick which view to open"),
            ("Ctrl+M", "Row Match drop list while typing: ON / OFF"),
            ("Ctrl+I", "Import Excel / CSV"),
            ("Ctrl+D", "Check duplicates (column in Duplicates box)"),
            ("Ctrl+Shift+N", "Nearest Element finder"),
            ("Ctrl+P", "Open Parameter Handler (Project / Shared / Global parameters)"),
            ("Ctrl+Shift+S", "Select In Revit (grid selection)"),
            ("F1", "Show this Help window"),
            ("", ""),
            ("--- Buttons / Menus ---", ""),
            ("Select Types & Params", "Choose categories, family types and parameters to extract"),
            ("Tag Generator", "Build sequential tag strings and push them into a column"),
            ("Sync / Refresh", "Re-pull live Revit data for the current Type/Param selection"),
            ("Clear Filters", "Remove all active per-column filters"),
            ("Batch Filter...", "Paste a list of values to filter one column by"),
            ("Nearest Element", "Find and zoom to the closest element to the selected row"),
            ("Multi-Col Extract", "Combine/derive a new column from other columns via rules"),
            ("Regex Rules", "Validate a column's values against a regex pattern"),
            ("Show Serial Tags", "Place temporary numbered text notes in the view"),
            ("Find & Replace...", "Search and replace values across the grid"),
            ("Text to Columns", "Split a column into segments and re-merge them"),
            ("+ Add Column / - Delete Col", "Add or remove a custom editable column"),
            ("Highlight / Clear Hi", "Manually mark or clear cell highlight color"),
            ("Group Rows By This Column", "Right-click a column: toggle grouping rows by that column's values"),
            ("Parameter Handler", "Project parameters (add / edit / remove / instance<->type), shared parameter files (create, rename, delete), global parameters, and batch copy / set / replace of element values (Ctrl+P)"),
            ("Row Grouping button", "Group selected rows (collapsible +/-), group by a rule, or ungroup"),
            ("Group Selected Rows", "Select 2+ rows, then collapse them under one clickable +/- header with a count"),
            ("Group By Rule...", "Auto-group rows into named buckets by a column + text/number rule"),
            ("Row Match: List size", "Normal/Large/X-Large - makes the match drop-list show more rows at once"),
            ("Highlight Revit Selection In Grid", "View menu toggle: selecting an element in Revit highlights & scrolls to it here, if loaded"),
            ("Formulas (fx)...", "Add calculated columns: =[Width]*[Height], =IF(..), =SUM([Area]) ... saved with your settings (Ctrl+Shift+X)"),
            ("Data Summary...", "Separate window: per-column stats, value counts, quick stats of selected cells (Ctrl+Shift+D)"),
            ("Selected counter", "Top panel shows how many rows / cells you have selected"),
            ("Compare 2 Files...", "Load two Excel/CSV files side by side; shows a cell-match percentage and color-codes differences"),
            ("Zoom", "Regular zoom to the selected element in the current view"),
            ("Zoom + Pick View", "Choose which view to open, then zoom to the element"),
            ("Row Match List", "Tick = while typing in a cell, a drop list of matching rows (editable columns only); click one to fill the row"),
            ("Push Changes to Revit Model", "Write modified cell values back to live elements"),
            ("Export to Excel / CSV", "Save the current grid to a file"),
            ("Theme 1 / Theme 2", "Switch between compact (menu-only) and full-panel layout"),
        ]
        for k, v in entries:
            if k.startswith("---"):
                lst.Items.Add(k)
            elif k == "" and v == "":
                lst.Items.Add("")
            else:
                lst.Items.Add(str(k).ljust(28) + str(v))

        btn_close = Button(Text="Close", Location=Point(520, 585), Size=Size(90, 32))
        btn_close.Anchor = AnchorStyles.Bottom | AnchorStyles.Right
        btn_close.Click += lambda s, e: self.Close()
        self.Controls.Add(btn_close)

# ----------------------------------------------------
# FIND & REPLACE + FIND & SELECT DIALOG (WITH PERSISTENT HIGHLIGHT)
# ----------------------------------------------------
class FindReplaceForm(Form):
    def __init__(self, parent_main_form, active_col=None, preselected_cells=None):
        self.Text = "Find and Replace / Select"
        self.Size = Size(490, 310)
        self.StartPosition = FormStartPosition.CenterParent
        self.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
        self.MaximizeBox = False
        self.MinimizeBox = False

        self.parent_form = parent_main_form
        self.grid = parent_main_form.grid
        self.active_col = active_col
        self.preselected_cells = preselected_cells or []

        Label(Text="Find what:", Location=Point(15, 20), Size=Size(90, 20)).Parent = self
        self.txt_find = TextBox(Location=Point(115, 17), Size=Size(340, 22))
        self.txt_find.Parent = self

        Label(Text="Replace with:", Location=Point(15, 55), Size=Size(90, 20)).Parent = self
        self.txt_replace = TextBox(Location=Point(115, 52), Size=Size(340, 22))
        self.txt_replace.Parent = self

        # Column Selection Dropdown
        Label(Text="Target Column:", Location=Point(15, 90), Size=Size(95, 20)).Parent = self
        self.cb_target_col = ComboBox(Location=Point(115, 87), Size=Size(340, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        self.cb_target_col.Items.Add("All Columns (Search in All)")
        for h in self.parent_form.master_headers:
            self.cb_target_col.Items.Add(h)

        if active_col and active_col in self.parent_form.master_headers:
            self.cb_target_col.SelectedItem = active_col
        else:
            self.cb_target_col.SelectedIndex = 0
        self.cb_target_col.Parent = self

        # Scope: Selection only vs Entire grid
        grp_scope = GroupBox(Text="Operation Scope", Location=Point(15, 122), Size=Size(440, 75))
        self.Controls.Add(grp_scope)

        has_selection = len(self.preselected_cells) > 0
        self.rb_selected_only = RadioButton(Text="Selection Only ({} Cell(s)/Col(s))".format(len(self.preselected_cells)), Location=Point(15, 22), Size=Size(400, 22), Checked=has_selection)
        self.rb_selected_only.Parent = grp_scope

        self.rb_all_cells = RadioButton(Text="All Rows / Entire Data", Location=Point(15, 46), Size=Size(250, 22), Checked=not has_selection)
        self.rb_all_cells.Parent = grp_scope

        self.chk_match_case = CheckBox(Text="Match Case", Location=Point(15, 215), Size=Size(90, 22), Checked=False)
        self.Controls.Add(self.chk_match_case)

        # Action Buttons
        self.btn_find_select = Button(Text="Find & Select", Location=Point(110, 210), Size=Size(115, 34), BackColor=Color.LightSkyBlue)
        self.btn_find_select.Click += self.ExecuteFindAndSelect
        self.Controls.Add(self.btn_find_select)

        self.btn_replace_all = Button(Text="Replace All", Location=Point(235, 210), Size=Size(130, 34), BackColor=Color.LightGreen)
        self.btn_replace_all.Click += self.ExecuteReplace
        self.Controls.Add(self.btn_replace_all)

        self.btn_cancel = Button(Text="Close", Location=Point(375, 210), Size=Size(80, 34))
        self.btn_cancel.Click += lambda s, e: self.Close()
        self.Controls.Add(self.btn_cancel)

    def GetMatchingCells(self):
        find_str = self.txt_find.Text
        if not find_str:
            return []

        match_case = self.chk_match_case.Checked
        selected_col_choice = str(self.cb_target_col.SelectedItem or "")
        is_all_columns = (self.cb_target_col.SelectedIndex == 0)

        cells_to_check = []
        if self.rb_selected_only.Checked:
            cells_to_check = [c for c in self.preselected_cells]
        else:
            for r in range(self.grid.Rows.Count):
                for c in range(self.grid.ColumnCount):
                    cells_to_check.append(self.grid.Rows[r].Cells[c])

        matched_cells = []
        for cell in cells_to_check:
            col_idx = cell.ColumnIndex
            raw_col_name = self.grid.Columns[col_idx].Name.replace(" [Filtered]", "").strip()
            if not is_all_columns and raw_col_name != selected_col_choice:
                continue

            curr_val = str(cell.Value or "")
            is_matched = (find_str in curr_val) if match_case else (find_str.lower() in curr_val.lower())
            if is_matched:
                matched_cells.append(cell)

        return matched_cells

    def ExecuteFindAndSelect(self, sender, event):
        find_str = self.txt_find.Text
        if not find_str:
            UI.TaskDialog.Show("Warning", "Please enter a value to find.")
            return

        matched_cells = self.GetMatchingCells()
        if not matched_cells:
            UI.TaskDialog.Show("Find & Select", "No matching cells were found.")
            return

        self.grid.ClearSelection()
        for cell in matched_cells:
            cell.Selected = True
            # Persistent highlight
            elem_id_str = str(self.grid.Rows[cell.RowIndex].Cells[1].Value)
            col_name = self.grid.Columns[cell.ColumnIndex].Name.replace(" [Filtered]", "").strip()
            if elem_id_str:
                self.parent_form.highlighted_cells.add((elem_id_str, col_name))
                cell.Style.BackColor = self.parent_form.grid_colors["highlight"]

        first_cell = matched_cells[0]
        self.grid.CurrentCell = first_cell

        UI.TaskDialog.Show("Find & Select", "Located, selected, and persistently highlighted {} cell(s).".format(len(matched_cells)))
        self.Close()

    def ExecuteReplace(self, sender, event):
        find_str = self.txt_find.Text
        replace_str = self.txt_replace.Text
        if not find_str:
            UI.TaskDialog.Show("Warning", "Please enter a value to find.")
            return

        matched_cells = self.GetMatchingCells()
        if not matched_cells:
            UI.TaskDialog.Show("Find & Replace", "No matching cells found to replace.")
            return

        match_case = self.chk_match_case.Checked
        undo_batch = []
        count = 0

        for cell in matched_cells:
            col_idx = cell.ColumnIndex
            r_idx = cell.RowIndex

            if self.grid.Columns[col_idx].ReadOnly:
                continue

            curr_val = str(cell.Value or "")
            if match_case:
                new_val = curr_val.replace(find_str, replace_str)
            else:
                regex_pattern = re.compile(re.escape(find_str), re.IGNORECASE)
                new_val = regex_pattern.sub(replace_str, curr_val)

            if new_val != curr_val:
                raw_col_name = self.grid.Columns[col_idx].Name.replace(" [Filtered]", "").strip()
                row_serial = str(self.grid.Rows[r_idx].Cells[0].Value or "")
                undo_batch.append((r_idx, col_idx, raw_col_name, row_serial, curr_val, new_val))
                cell.Value = new_val

                # Persistent highlight of replaced cells
                elem_id_str = str(self.grid.Rows[r_idx].Cells[1].Value)
                if elem_id_str:
                    self.parent_form.highlighted_cells.add((elem_id_str, raw_col_name))
                    cell.Style.BackColor = self.parent_form.grid_colors["highlight"]

                if raw_col_name in self.parent_form.master_headers:
                    m_idx = self.parent_form.master_headers.index(raw_col_name)
                    for m_row in self.parent_form.master_rows:
                        if str(m_row[0]) == row_serial:
                            m_row[m_idx] = new_val
                            break
                count += 1

        if undo_batch:
            self.parent_form.PushUndoAction(undo_batch)

        UI.TaskDialog.Show("Find & Replace", "Replacement complete.\nTotal cells updated & highlighted: {}".format(count))
        self.Close()

class BulkConfigForm(Form):
    def __init__(self, checked_cats, category_dict, link_name, link_doc, link_inst, saved_state, action_handler, action_event, get_target_elements_fn):
        self.Text = 'Family Type & Element Selection'
        self.Size = Size(960, 840)
        self.StartPosition = FormStartPosition.CenterParent
        self.MinimumSize = Size(850, 700)
        self.checked_cats = checked_cats
        self.category_dict = category_dict
        self.link_name = link_name
        self.link_doc = link_doc
        self.link_inst = link_inst
        self.saved_state = saved_state
        self.action_handler = action_handler
        self.action_event = action_event
        self.get_target_elements = get_target_elements_fn

        self.tree_data = {}
        self.is_updating_checks = False
        self.master_checked_types = set()
        self.all_host_params = set()
        self.checked_host_params = set()
        self.all_linked_params = set()
        self.checked_linked_params = set()
        self.export_rows = []
        self.headers = []
        self.host_params_list = []
        self.linked_params_list = []
        self.selected_types = {}
        self.total_selected_elements = 0
        self.type_element_counts = {}

        if saved_state:
            for tid in saved_state.get('checked_types', []):
                elem_id = MakeElementId(tid)
                if elem_id:
                    self.master_checked_types.add(elem_id)
            self.checked_host_params = set(saved_state.get('host_params', []))
            self.checked_linked_params = set(saved_state.get('link_params', []))

        self.SetupControls()
        self.PopulateTreeData()
        self.PopulateLinkedRoomParams()
        self.UpdateSelectionReport()

    def SetupControls(self):
        self.split_container = SplitContainer()
        self.split_container.Location = Point(0, 0)
        self.split_container.Size = Size(940, 780)
        self.split_container.Dock = System.Windows.Forms.DockStyle.Fill
        self.split_container.Orientation = System.Windows.Forms.Orientation.Vertical
        self.split_container.SplitterDistance = 600
        self.Controls.Add(self.split_container)

        left_panel = self.split_container.Panel1
        lbl3 = Label(Text="SEARCH AND SELECT FAMILY TYPES (Right-Click for Options):", Location=Point(10, 10), Size=Size(440, 20))
        left_panel.Controls.Add(lbl3)
        self.txt_search = TextBox(Location=Point(10, 30), Size=Size(440, 20))
        self.txt_search.TextChanged += lambda s, e: self.BuildTree(self.txt_search.Text)
        left_panel.Controls.Add(self.txt_search)

        self.btn_count_selected = Button(Text="Count Selected", Location=Point(460, 28), Size=Size(100, 25))
        self.btn_count_selected.Click += lambda s, e: (self.UpdateSelectionTracking(), self.UpdateSelectionReport())
        left_panel.Controls.Add(self.btn_count_selected)

        self.btn_expand = Button(Text="Expand All", Location=Point(10, 55), Size=Size(80, 22))
        self.btn_expand.Click += lambda s, e: self.tv_types.ExpandAll()
        left_panel.Controls.Add(self.btn_expand)
        self.btn_collapse = Button(Text="Collapse All", Location=Point(95, 55), Size=Size(80, 22))
        self.btn_collapse.Click += lambda s, e: self.tv_types.CollapseAll()
        left_panel.Controls.Add(self.btn_collapse)
        self.btn_check_all = Button(Text="Check All", Location=Point(180, 55), Size=Size(80, 22))
        self.btn_check_all.Click += lambda s, e: self.SetAllNodesChecked(True)
        left_panel.Controls.Add(self.btn_check_all)
        self.btn_uncheck_all = Button(Text="Clear All", Location=Point(265, 55), Size=Size(80, 22))
        self.btn_uncheck_all.Click += lambda s, e: self.SetAllNodesChecked(False)
        left_panel.Controls.Add(self.btn_uncheck_all)

        self.tv_types = TreeView(Location=Point(10, 82), Size=Size(550, 143), CheckBoxes=True)
        self.tv_types.AfterCheck += self.OnNodeAfterCheck
        self.tv_types.NodeMouseClick += self.OnTreeNodeMouseClick
        self.tv_types.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        left_panel.Controls.Add(self.tv_types)

        self.tree_menu = System.Windows.Forms.ContextMenuStrip()
        menu_rename = System.Windows.Forms.ToolStripMenuItem("Rename Type")
        menu_rename.Click += self.OnRenameType
        self.tree_menu.Items.Add(menu_rename)
        menu_dup = System.Windows.Forms.ToolStripMenuItem("Duplicate Type")
        menu_dup.Click += self.OnDuplicateType
        self.tree_menu.Items.Add(menu_dup)
        self.tv_types.ContextMenuStrip = self.tree_menu

        lbl4 = Label(Text="SEARCH & CHECK HOST PARAMETERS:", Location=Point(10, 235), Size=Size(440, 20))
        left_panel.Controls.Add(lbl4)
        self.txt_host_search = TextBox(Location=Point(10, 255), Size=Size(440, 20))
        self.txt_host_search.TextChanged += lambda s, e: self.UpdateHostParamsList(self.txt_host_search.Text)
        left_panel.Controls.Add(self.txt_host_search)

        self.clb_params = CheckedListBox(Location=Point(10, 280), Size=Size(550, 110), CheckOnClick=True)
        self.clb_params.ItemCheck += self.OnHostParamCheck
        self.clb_params.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        left_panel.Controls.Add(self.clb_params)

        lbl5 = Label(Text="SEARCH & CHECK LINKED ROOM PARAMETERS:", Location=Point(10, 400), Size=Size(440, 20))
        left_panel.Controls.Add(lbl5)
        self.txt_link_search = TextBox(Location=Point(10, 420), Size=Size(440, 20))
        self.txt_link_search.TextChanged += lambda s, e: self.UpdateLinkedParamsList(self.txt_link_search.Text)
        left_panel.Controls.Add(self.txt_link_search)

        self.clb_link_params = CheckedListBox(Location=Point(10, 445), Size=Size(550, 100), CheckOnClick=True)
        self.clb_link_params.ItemCheck += self.OnLinkParamCheck
        self.clb_link_params.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        left_panel.Controls.Add(self.clb_link_params)

        self.btn_process = Button(Text="Extract Data to Grid", Location=Point(10, 570), Size=Size(550, 40), BackColor=Color.LightGreen)
        self.btn_process.Font = Font(self.btn_process.Font, FontStyle.Bold)
        self.btn_process.Click += self.ProcessData
        self.btn_process.Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        left_panel.Controls.Add(self.btn_process)

        self.lbl_status = Label(Text="Ready", Location=Point(10, 620), Size=Size(550, 20))
        self.lbl_status.Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        left_panel.Controls.Add(self.lbl_status)

        right_panel = self.split_container.Panel2
        lbl_report_title = Label(Text="SELECTION REPORT", Location=Point(10, 10), Size=Size(200, 25))
        lbl_report_title.Font = Font(lbl_report_title.Font, FontStyle.Bold)
        right_panel.Controls.Add(lbl_report_title)

        grp_summary = GroupBox(Text="Summary", Location=Point(10, 40), Size=Size(310, 120))
        right_panel.Controls.Add(grp_summary)
        self.lbl_categories_count = Label(Text="Categories: 0", Location=Point(15, 25), Size=Size(250, 20))
        grp_summary.Controls.Add(self.lbl_categories_count)
        self.lbl_families_count = Label(Text="Families: 0", Location=Point(15, 45), Size=Size(250, 20))
        grp_summary.Controls.Add(self.lbl_families_count)
        self.lbl_types_count = Label(Text="Types: 0", Location=Point(15, 65), Size=Size(250, 20))
        grp_summary.Controls.Add(self.lbl_types_count)
        self.lbl_elements_count = Label(Text="Total Elements: 0", Location=Point(15, 85), Size=Size(250, 20))
        grp_summary.Controls.Add(self.lbl_elements_count)

        grp_params = GroupBox(Text="Selected Parameters", Location=Point(10, 170), Size=Size(310, 80))
        right_panel.Controls.Add(grp_params)
        self.lbl_host_params_count = Label(Text="Host Parameters: 0", Location=Point(15, 25), Size=Size(250, 20))
        grp_params.Controls.Add(self.lbl_host_params_count)
        self.lbl_link_params_count = Label(Text="Link Parameters: 0", Location=Point(15, 50), Size=Size(250, 20))
        grp_params.Controls.Add(self.lbl_link_params_count)

        lbl_detail = Label(Text="Detailed View:", Location=Point(10, 260), Size=Size(200, 20))
        right_panel.Controls.Add(lbl_detail)
        self.lst_report = ListBox(Location=Point(10, 280), Size=Size(310, 280))
        self.lst_report.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        self.lst_report.Font = Font("Consolas", 8)
        self.lst_report.ScrollAlwaysVisible = True
        right_panel.Controls.Add(self.lst_report)

        self.btn_clear_selection = Button(Text="Clear Selections", Location=Point(10, 580), Size=Size(135, 30))
        self.btn_clear_selection.Click += self.ClearAllSelections
        self.btn_clear_selection.Anchor = AnchorStyles.Bottom | AnchorStyles.Left
        right_panel.Controls.Add(self.btn_clear_selection)

        self.btn_export_report = Button(Text="Export Report", Location=Point(155, 580), Size=Size(135, 30))
        self.btn_export_report.Click += self.ExportReportToText
        self.btn_export_report.Anchor = AnchorStyles.Bottom | AnchorStyles.Left
        right_panel.Controls.Add(self.btn_export_report)

    def OnTreeNodeMouseClick(self, sender, event):
        if event.Button == MouseButtons.Right:
            self.tv_types.SelectedNode = event.Node

    def SetAllNodesChecked(self, is_checked):
        self.is_updating_checks = True
        for node in self.tv_types.Nodes:
            node.Checked = is_checked
            self.CheckAllChildNodes(node, is_checked)
        self.is_updating_checks = False
        self.UpdateSelectionTracking()
        self.UpdateSelectionReport()

    def ClearAllSelections(self, sender, event):
        self.SetAllNodesChecked(False)
        self.master_checked_types.clear()
        for i in range(self.clb_params.Items.Count):
            self.clb_params.SetItemChecked(i, False)
        self.checked_host_params.clear()
        for i in range(self.clb_link_params.Items.Count):
            self.clb_link_params.SetItemChecked(i, False)
        self.checked_linked_params.clear()
        self.UpdateSelectionReport()

    def OnRenameType(self, sender, event):
        node = self.tv_types.SelectedNode
        if not node or node.Tag is None:
            UI.TaskDialog.Show("Warning", "Please right-click a specific Type node.")
            return
        type_elem = doc.GetElement(node.Tag)
        if not type_elem:
            return
        fam_name, current_name = GetRobustNames(type_elem, None)
        prompt = TextInputForm("Rename Type", "Enter new name for type '{}':".format(current_name), current_name)
        if prompt.ShowDialog() == DialogResult.OK and prompt.result_text:
            def rename_act(active_uidoc, args):
                t = DB.Transaction(active_uidoc.Document, "Rename Family Type")
                try:
                    t.Start()
                    type_elem.Name = args['new_name']
                    t.Commit()
                    UI.TaskDialog.Show("Success", "Renamed to: " + args['new_name'])
                    self.PopulateTreeData()
                except Exception as ex:
                    if t.HasStarted():
                        t.RollBack()
                    UI.TaskDialog.Show("Error", str(ex))
            self.action_handler.action = rename_act
            self.action_handler.args = {'new_name': prompt.result_text}
            self.action_event.Raise()

    def OnDuplicateType(self, sender, event):
        node = self.tv_types.SelectedNode
        if not node or node.Tag is None:
            UI.TaskDialog.Show("Warning", "Please right-click a specific Type node.")
            return
        type_elem = doc.GetElement(node.Tag)
        if not type_elem:
            return
        fam_name, current_name = GetRobustNames(type_elem, None)
        prompt = TextInputForm("Duplicate Type", "Enter name for new duplicate type:", current_name + " - Copy")
        if prompt.ShowDialog() == DialogResult.OK and prompt.result_text:
            def duplicate_act(active_uidoc, args):
                t = DB.Transaction(active_uidoc.Document, "Duplicate Family Type")
                try:
                    t.Start()
                    new_type = type_elem.Duplicate(args['new_name'])
                    t.Commit()
                    if new_type:
                        self.master_checked_types.add(new_type.Id)
                    UI.TaskDialog.Show("Success", "Duplicated to: " + args['new_name'])
                    self.PopulateTreeData()
                except Exception as ex:
                    if t.HasStarted():
                        t.RollBack()
                    UI.TaskDialog.Show("Error", str(ex))
            self.action_handler.action = duplicate_act
            self.action_handler.args = {'new_name': prompt.result_text}
            self.action_event.Raise()

    def PopulateTreeData(self):
        self.clb_params.Items.Clear()
        self.tree_data.clear()
        self.all_host_params.clear()
        self.type_element_counts.clear()

        elements = self.get_target_elements()
        cat_id_set = {GetIdVal(self.category_dict[c_name]) for c_name in self.checked_cats if c_name in self.category_dict}

        for cat_name in self.checked_cats:
            self.tree_data[cat_name] = {}

        for elem in elements:
            if not elem.Category or GetIdVal(elem.Category) not in cat_id_set:
                continue
            cat_name = elem.Category.Name
            if cat_name not in self.tree_data:
                self.tree_data[cat_name] = {}

            t_id = elem.GetTypeId()
            self.type_element_counts[t_id] = self.type_element_counts.get(t_id, 0) + 1

            for p in elem.Parameters:
                if p.Definition:
                    self.all_host_params.add(p.Definition.Name)

            if t_id and t_id != DB.ElementId.InvalidElementId:
                elem_type = doc.GetElement(t_id)
                if elem_type:
                    for p in elem_type.Parameters:
                        if p.Definition:
                            self.all_host_params.add(p.Definition.Name)
                    fam_name, t_name = GetRobustNames(elem_type, elem)
                    if fam_name not in self.tree_data[cat_name]:
                        self.tree_data[cat_name][fam_name] = set()
                    self.tree_data[cat_name][fam_name].add((t_id, t_name))

        self.UpdateHostParamsList("")
        self.BuildTree(self.txt_search.Text)

    def PopulateLinkedRoomParams(self):
        self.clb_link_params.Items.Clear()
        self.all_linked_params.clear()
        if self.link_doc:
            rooms = DB.FilteredElementCollector(self.link_doc).OfCategory(DB.BuiltInCategory.OST_Rooms).WhereElementIsNotElementType().ToElements()
            if rooms and len(rooms) > 0:
                room = rooms[0]
                for p in room.Parameters:
                    if p.Definition:
                        self.all_linked_params.add(p.Definition.Name)
        self.UpdateLinkedParamsList("")

    def UpdateHostParamsList(self, search_term):
        self.clb_params.Items.Clear()
        for p_name in sorted(list(self.all_host_params)):
            if search_term == "" or search_term.lower() in p_name.lower():
                idx = self.clb_params.Items.Add(p_name)
                if p_name in self.checked_host_params:
                    self.clb_params.SetItemChecked(idx, True)

    def UpdateLinkedParamsList(self, search_term):
        self.clb_link_params.Items.Clear()
        for p_name in sorted(list(self.all_linked_params)):
            if search_term == "" or search_term.lower() in p_name.lower():
                idx = self.clb_link_params.Items.Add(p_name)
                if p_name in self.checked_linked_params:
                    self.clb_link_params.SetItemChecked(idx, True)

    def OnHostParamCheck(self, sender, event):
        val = self.clb_params.Items[event.Index]
        if event.NewValue == CheckState.Checked:
            self.checked_host_params.add(val)
        else:
            self.checked_host_params.discard(val)
        self.UpdateSelectionReport()

    def OnLinkParamCheck(self, sender, event):
        val = self.clb_link_params.Items[event.Index]
        if event.NewValue == CheckState.Checked:
            self.checked_linked_params.add(val)
        else:
            self.checked_linked_params.discard(val)
        self.UpdateSelectionReport()

    def BuildTree(self, search_text=""):
        self.is_updating_checks = True
        self.tv_types.Nodes.Clear()
        search_text = search_text.lower()

        for cat_name, fam_dict in sorted(self.tree_data.items()):
            cat_node = TreeNode(cat_name)
            cat_element_count = 0

            for fam_name, types in sorted(fam_dict.items()):
                fam_node = TreeNode(fam_name)
                fam_element_count = 0

                for t_id, t_name in sorted(list(types), key=lambda x: x[1]):
                    type_instances_count = self.type_element_counts.get(t_id, 0)
                    if search_text == "" or search_text in t_name.lower() or search_text in fam_name.lower() or search_text in cat_name.lower():
                        type_node = TreeNode("{} [{}]".format(t_name, type_instances_count))
                        type_node.Tag = t_id
                        if t_id in self.master_checked_types:
                            type_node.Checked = True
                        fam_node.Nodes.Add(type_node)
                        fam_element_count += type_instances_count

                if fam_node.Nodes.Count > 0:
                    fam_node.Text = "{} [{}]".format(fam_name, fam_element_count)
                    if all(n.Checked for n in fam_node.Nodes):
                        fam_node.Checked = True
                    cat_node.Nodes.Add(fam_node)
                    cat_element_count += fam_element_count

            if cat_node.Nodes.Count > 0:
                cat_node.Text = "{} [{}]".format(cat_name, cat_element_count)
                if all(n.Checked for n in cat_node.Nodes):
                    cat_node.Checked = True
                self.tv_types.Nodes.Add(cat_node)

        if search_text:
            self.tv_types.ExpandAll()
        self.is_updating_checks = False
        self.UpdateSelectionTracking()
        self.UpdateSelectionReport()

    def OnNodeAfterCheck(self, sender, event):
        if event.Action != TreeViewAction.Unknown:
            if not self.is_updating_checks:
                self.is_updating_checks = True
                self.CheckAllChildNodes(event.Node, event.Node.Checked)
                if event.Node.Tag is not None:
                    if event.Node.Checked:
                        self.master_checked_types.add(event.Node.Tag)
                    else:
                        self.master_checked_types.discard(event.Node.Tag)
                self.is_updating_checks = False
                self.UpdateSelectionTracking()
                self.UpdateSelectionReport()

    def CheckAllChildNodes(self, treeNode, nodeChecked):
        for node in treeNode.Nodes:
            node.Checked = nodeChecked
            if node.Tag is not None:
                if nodeChecked:
                    self.master_checked_types.add(node.Tag)
                else:
                    self.master_checked_types.discard(node.Tag)
            if node.Nodes.Count > 0:
                self.CheckAllChildNodes(node, nodeChecked)

    def UpdateSelectionTracking(self):
        self.selected_types.clear()
        for cat_name, fam_dict in self.tree_data.items():
            for fam_name, types in fam_dict.items():
                for t_id, t_name in types:
                    if t_id in self.master_checked_types:
                        self.selected_types[t_id] = (fam_name, t_name, cat_name)

    def UpdateSelectionReport(self):
        categories = set()
        families = set()
        self.total_selected_elements = 0

        for t_id, (fam_name, type_name, cat_name) in self.selected_types.items():
            categories.add(cat_name)
            families.add(fam_name)
            self.total_selected_elements += self.type_element_counts.get(t_id, 0)

        self.lbl_categories_count.Text = "Categories: {}".format(len(categories))
        self.lbl_families_count.Text = "Families: {}".format(len(families))
        self.lbl_types_count.Text = "Types: {}".format(len(self.selected_types))
        self.lbl_elements_count.Text = "Total Elements: {}".format(self.total_selected_elements)
        self.lbl_host_params_count.Text = "Host Parameters: {}".format(len(self.checked_host_params))
        self.lbl_link_params_count.Text = "Link Parameters: {}".format(len(self.checked_linked_params))

        self.lst_report.Items.Clear()
        self.lst_report.Items.Add("=== SELECTED HOST PARAMETERS ===")
        if self.checked_host_params:
            for p in sorted(list(self.checked_host_params)):
                self.lst_report.Items.Add("   + " + p)
        else:
            self.lst_report.Items.Add("   (None Selected)")
        self.lst_report.Items.Add("")

        self.lst_report.Items.Add("=== SELECTED LINK PARAMETERS ===")
        if self.checked_linked_params:
            for p in sorted(list(self.checked_linked_params)):
                self.lst_report.Items.Add("   + " + p)
        else:
            self.lst_report.Items.Add("   (None Selected)")
        self.lst_report.Items.Add("")

        self.lst_report.Items.Add("=== SELECTED FAMILY TYPES ===")
        if self.selected_types:
            cat_fam_dict = {}
            for fam_name, type_name, cat_name in self.selected_types.values():
                if cat_name not in cat_fam_dict:
                    cat_fam_dict[cat_name] = {}
                if fam_name not in cat_fam_dict[cat_name]:
                    cat_fam_dict[cat_name][fam_name] = []
                cat_fam_dict[cat_name][fam_name].append(type_name)

            for cat_name in sorted(cat_fam_dict.keys()):
                self.lst_report.Items.Add("   [{}]".format(cat_name))
                for fam_name in sorted(cat_fam_dict[cat_name].keys()):
                    self.lst_report.Items.Add("     Family: {}".format(fam_name))
                    for type_name in sorted(cat_fam_dict[cat_name][fam_name]):
                        self.lst_report.Items.Add("       - {}".format(type_name))
        else:
            self.lst_report.Items.Add("   (None Selected)")

        self.lbl_status.Text = "Elements Tracked: {} | Ready to extract.".format(self.total_selected_elements)

    def ExportReportToText(self, sender, event):
        save_dialog = SaveFileDialog()
        save_dialog.Filter = "Text File (*.txt)|*.txt"
        save_dialog.FileName = "Selection_Report.txt"
        if save_dialog.ShowDialog() == DialogResult.OK:
            with open(save_dialog.FileName, 'w') as f:
                for item in self.lst_report.Items:
                    f.write(str(item) + "\n")
            UI.TaskDialog.Show("Export Complete", "Report exported successfully.")

    def ExtractFormattedParameterValue(self, param):
        if not param or not param.HasValue:
            return ""
        if param.StorageType == DB.StorageType.String:
            return param.AsString() or ""
        try:
            val_str = param.AsValueString()
            if val_str:
                return val_str
        except:
            pass

        if param.StorageType == DB.StorageType.Double:
            return str(round(param.AsDouble(), 3))
        if param.StorageType == DB.StorageType.Integer:
            return str(param.AsInteger())
        if param.StorageType == DB.StorageType.ElementId:
            return str(GetIdVal(param.AsElementId()))
        return ""

    def ProcessData(self, sender, event):
        self.UpdateSelectionTracking()
        if not self.master_checked_types:
            UI.TaskDialog.Show("Warning", "Please check at least one Family Type in the tree.")
            return

        self.host_params_list = sorted(list(self.checked_host_params))
        self.linked_params_list = sorted(list(self.checked_linked_params))
        self.saved_state['checked_types'] = [GetIdVal(t) for t in self.master_checked_types]
        self.saved_state['host_params'] = self.host_params_list
        self.saved_state['link_params'] = self.linked_params_list

        link_transform = DB.Transform.Identity
        if self.link_doc and self.link_inst:
            link_transform = self.link_inst.GetTotalTransform()

        self.headers = ['Element ID', 'Category', 'Family', 'Type', 'Room Name', 'Room Number', 'Level'] + ["Host: " + p for p in self.host_params_list] + ["Link: " + p for p in self.linked_params_list]
        self.export_rows = []

        all_elements = self.get_target_elements()
        for elem in all_elements:
            t_id = elem.GetTypeId()
            if t_id in self.master_checked_types:
                elem_type = doc.GetElement(t_id)
                elem_id = str(GetIdVal(elem))
                cat_name = elem.Category.Name if elem.Category else "N/A"
                fam_name, type_name = GetRobustNames(elem_type, elem)

                level_name = "N/A"
                if hasattr(elem, 'LevelId') and elem.LevelId:
                    level = doc.GetElement(elem.LevelId)
                    if level:
                        level_name = level.Name

                room_name = "N/A"
                room_number = "N/A"
                found_room = None
                if self.link_doc and hasattr(elem, "Location") and elem.Location:
                    loc = elem.Location
                    pt = None
                    if isinstance(loc, DB.LocationPoint):
                        pt = loc.Point
                    elif isinstance(loc, DB.LocationCurve):
                        pt = loc.Curve.Evaluate(0.5, True)
                    if pt:
                        inverted_pt = link_transform.Inverse.OfPoint(pt)
                        found_room = self.link_doc.GetRoomAtPoint(inverted_pt)
                        if found_room:
                            rn = found_room.get_Parameter(DB.BuiltInParameter.ROOM_NAME)
                            rnum = found_room.get_Parameter(DB.BuiltInParameter.ROOM_NUMBER)
                            room_name = rn.AsString() if rn else "N/A"
                            room_number = rnum.AsString() if rnum else "N/A"

                host_vals = []
                for p_name in self.host_params_list:
                    p = elem.LookupParameter(p_name)
                    if not p and elem_type:
                        p = elem_type.LookupParameter(p_name)
                    host_vals.append(self.ExtractFormattedParameterValue(p))

                link_vals = []
                for p_name in self.linked_params_list:
                    if found_room:
                        p = found_room.LookupParameter(p_name)
                        link_vals.append(self.ExtractFormattedParameterValue(p))
                    else:
                        link_vals.append("")

                self.export_rows.append([elem_id, cat_name, fam_name, type_name, room_name, room_number, level_name] + host_vals + link_vals)

        if not self.export_rows:
            UI.TaskDialog.Show("Zero Elements Found", "No matching physical instances located for the selected scope.")
            return

        self.DialogResult = DialogResult.OK
        self.Close()

# ----------------------------------------------------
# 4. MAIN WINDOW FORM (Full Implementation & Upgrades)
# ----------------------------------------------------
# ----------------------------------------------------
# PARAMETER HANDLER helpers
# ----------------------------------------------------
SHARED_FILE_HEADER = ("# This is a Revit shared parameter file.\n# Do not edit manually.\n"
                      "*META\tVERSION\tMINVERSION\nMETA\t2\t1\n*GROUP\tID\tNAME\n"
                      "*PARAM\tGUID\tNAME\tDATATYPE\tDATACATEGORY\tGROUP\tVISIBLE\tDESCRIPTION\tUSERMODIFIABLE\tHIDEWHENNOVALUE\n")

def _sp_read(path):
    """-> (text, encoding) of a shared parameter file (Revit writes UTF-16 or UTF-8)"""
    with open(path, 'rb') as f:
        raw = f.read()
    if raw[:2] in (b'\xff\xfe', b'\xfe\xff'):
        return raw.decode('utf-16'), 'utf-16'
    if raw[:3] == b'\xef\xbb\xbf':
        return raw[3:].decode('utf-8'), 'utf-8-sig'
    try:
        return raw.decode('utf-8'), 'utf-8'
    except Exception:
        return raw.decode('cp1252'), 'cp1252'

def _sp_write(path, text, enc):
    import codecs
    if enc == 'utf-16':
        data = codecs.BOM_UTF16_LE + text.encode('utf-16-le')
    elif enc == 'utf-8-sig':
        data = codecs.BOM_UTF8 + text.encode('utf-8')
    else:
        data = text.encode(enc)
    with open(path, 'wb') as f:
        f.write(data)

def sp_parse(text):
    """-> (groups, params) as lists of dicts, read straight from the file text"""
    groups, params = [], []
    for i, line in enumerate(text.replace("\r\n", "\n").split("\n")):
        f = line.split("\t")
        if f[0] == "GROUP" and len(f) >= 3:
            groups.append({'id': f[1], 'name': f[2], 'line': i})
        elif f[0] == "PARAM" and len(f) >= 6:
            params.append({'guid': f[1], 'name': f[2], 'type': f[3], 'group': f[5], 'line': i})
    return groups, params

def _sp_edit(text, fn):
    nl = "\r\n" if "\r\n" in text else "\n"
    lines = text.replace("\r\n", "\n").split("\n")
    out = []
    for line in lines:
        res = fn(line, line.split("\t"))
        if res is None:
            continue
        out.append(res)
    return nl.join(out)

def sp_rename_param(text, guid, new_name):
    def fn(line, f):
        if f[0] == "PARAM" and len(f) >= 6 and f[1] == guid:
            f[2] = new_name
            return "\t".join(f)
        return line
    return _sp_edit(text, fn)

def sp_delete_param(text, guid):
    return _sp_edit(text, lambda line, f: None if (f[0] == "PARAM" and len(f) >= 6 and f[1] == guid) else line)

def sp_rename_group(text, gid, new_name):
    def fn(line, f):
        if f[0] == "GROUP" and len(f) >= 3 and f[1] == gid:
            f[2] = new_name
            return "\t".join(f)
        return line
    return _sp_edit(text, fn)

def sp_delete_group(text, gid):
    """removes the group AND every parameter in it"""
    def fn(line, f):
        if f[0] == "GROUP" and len(f) >= 3 and f[1] == gid:
            return None
        if f[0] == "PARAM" and len(f) >= 6 and f[5] == gid:
            return None
        return line
    return _sp_edit(text, fn)

def _pfx_label_group(definition):
    try:
        return DB.LabelUtils.GetLabelForGroup(definition.GetGroupTypeId())
    except Exception:
        pass
    try:
        return DB.LabelUtils.GetLabelFor(definition.ParameterGroup)
    except Exception:
        return ""

def _pfx_label_type(definition):
    try:
        return DB.LabelUtils.GetLabelForSpec(definition.GetDataType())
    except Exception:
        pass
    try:
        return DB.LabelUtils.GetLabelFor(definition.ParameterType)
    except Exception:
        return ""

def _param_text(p):
    """what the Revit UI shows for a parameter (works for every storage type)"""
    st = p.StorageType
    if st == DB.StorageType.String:
        return p.AsString() or ""
    s = None
    try:
        s = p.AsValueString()
    except Exception:
        pass
    if s:
        return s
    if st == DB.StorageType.Integer:
        return str(p.AsInteger())
    if st == DB.StorageType.Double:
        return str(p.AsDouble())
    if st == DB.StorageType.ElementId:
        return str(GetIdVal(p.AsElementId()))
    return ""

def _set_param_text(p, text):
    """set a parameter from text, parsed the way the Revit UI would (project units). -> True/False"""
    st = p.StorageType
    if st == DB.StorageType.String:
        return bool(p.Set(text))
    if st == DB.StorageType.Double:
        return bool(p.SetValueString(text))
    if st == DB.StorageType.Integer:
        t = text.strip().lower()
        if t in ("yes", "true"):
            return bool(p.Set(1))
        if t in ("no", "false"):
            return bool(p.Set(0))
        try:
            if p.SetValueString(text):
                return True
        except Exception:
            pass
        try:
            return bool(p.Set(int(float(text))))
        except Exception:
            return False
    if st == DB.StorageType.ElementId:
        try:
            return bool(p.Set(MakeElementId(int(float(text)))))
        except Exception:
            return False
    return False


class CategoryPickerForm(Form):
    """Small dialog: tick the categories (used when editing a project parameter)."""
    def __init__(self, title, names, checked, is_instance, group_options, show_group=True):
        self.Text = title
        self.Size = Size(560, 640)
        self.StartPosition = FormStartPosition.CenterParent
        self.MinimumSize = Size(480, 520)
        self.result_names = []
        self.result_instance = is_instance
        self.result_group = None
        self._all = sorted(names)
        self._checked = set(checked)
        self.rb_inst = RadioButton(Text="Instance parameter", Location=Point(15, 12), Size=Size(170, 22), Checked=is_instance)
        self.rb_type = RadioButton(Text="Type parameter", Location=Point(195, 12), Size=Size(150, 22), Checked=not is_instance)
        self.rb_inst.Parent = self
        self.rb_type.Parent = self
        self.cb_group = None
        self._group_options = group_options
        if show_group:
            Label(Text="Group under:", Location=Point(15, 44), Size=Size(80, 20)).Parent = self
            self.cb_group = ComboBox(Location=Point(100, 41), Size=Size(300, 24), DropDownStyle=ComboBoxStyle.DropDownList)
            self.cb_group.Items.Add("(keep current group)")
            for label, val in group_options:
                self.cb_group.Items.Add(label)
            self.cb_group.SelectedIndex = 0
            self.cb_group.Parent = self
        Label(Text="Search:", Location=Point(15, 76), Size=Size(50, 20)).Parent = self
        self.txt_search = TextBox(Location=Point(70, 73), Size=Size(300, 22))
        self.txt_search.TextChanged += lambda s, e: self._fill()
        self.txt_search.Parent = self
        self.clb = CheckedListBox(Location=Point(15, 102), Size=Size(515, 400))
        self.clb.CheckOnClick = True
        self.clb.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        self.clb.ItemCheck += self._on_item_check
        self.clb.Parent = self
        self._fill()
        b1 = Button(Text="Tick all shown", Location=Point(380, 71), Size=Size(150, 26))
        b1.Click += lambda s, e: self._tick_shown(True)
        b1.Anchor = AnchorStyles.Top | AnchorStyles.Right
        b1.Parent = self
        self.lbl_count = Label(Text="", Location=Point(15, 512), Size=Size(300, 20))
        self.lbl_count.Anchor = AnchorStyles.Bottom | AnchorStyles.Left
        self.lbl_count.Parent = self
        ok = Button(Text="OK", Location=Point(350, 565), Size=Size(85, 30), BackColor=Color.LightGreen)
        ok.Anchor = AnchorStyles.Bottom | AnchorStyles.Right
        ok.Click += self._on_ok
        ok.Parent = self
        cancel = Button(Text="Cancel", Location=Point(445, 565), Size=Size(85, 30), DialogResult=DialogResult.Cancel)
        cancel.Anchor = AnchorStyles.Bottom | AnchorStyles.Right
        cancel.Parent = self
        self.CancelButton = cancel
        self._update_count()

    def _fill(self):
        self._loading = True
        self.clb.Items.Clear()
        q = self.txt_search.Text.strip().lower()
        for n in self._all:
            if q == "" or q in n.lower():
                self.clb.Items.Add(n, n in self._checked)
        self._loading = False
        self._update_count()

    def _on_item_check(self, sender, e):
        if getattr(self, '_loading', False):
            return
        name = str(self.clb.Items[e.Index])
        if e.NewValue == System.Windows.Forms.CheckState.Checked:
            self._checked.add(name)
        else:
            self._checked.discard(name)
        self._update_count()

    def _tick_shown(self, state):
        for i in range(self.clb.Items.Count):
            self.clb.SetItemChecked(i, state)

    def _update_count(self):
        try:
            self.lbl_count.Text = "{0} categor{1} ticked".format(len(self._checked), "y" if len(self._checked) == 1 else "ies")
        except Exception:
            pass

    def _on_ok(self, sender, e):
        if not self._checked:
            UI.TaskDialog.Show("Parameter Handler", "Tick at least one category.")
            return
        self.result_names = sorted(self._checked)
        self.result_instance = self.rb_inst.Checked
        if self.cb_group is not None and self.cb_group.SelectedIndex > 0:
            self.result_group = self._group_options[self.cb_group.SelectedIndex - 1][1]
        self.DialogResult = DialogResult.OK
        self.Close()

class ParameterHandlerForm(Form):
    """Project / Shared / Global parameters and batch element-value operations.
    Every Revit call runs through the main form's external event (queued, one at a time),
    and every list refreshes itself AFTER the change has really happened."""

    def __init__(self, parent_form):
        self.Text = "Parameter Handler"
        self.Size = Size(1140, 800)
        self.StartPosition = FormStartPosition.CenterParent
        self.FormBorderStyle = System.Windows.Forms.FormBorderStyle.Sizable
        self.MinimumSize = Size(960, 680)
        self.parent_form = parent_form
        self._queue = []
        self._busy = False
        self._busy_since = 0
        self._defs = []
        self._shown_defs = []
        self._shared_groups = []
        self._shared_path = ""
        self._gp_items = []
        self._batch_params = []
        self._group_opts = None
        self._type_opts = None
        self._cat_dict = {}
        self._cat_names = []
        self._ready = False

        self.tabs = System.Windows.Forms.TabControl()
        self.tabs.Location = Point(8, 8)
        self.tabs.Size = Size(1108, 702)
        self.tabs.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        self.Controls.Add(self.tabs)
        self.tab_project = System.Windows.Forms.TabPage("Project Parameters")
        self.tab_shared = System.Windows.Forms.TabPage("Shared Parameters")
        self.tab_global = System.Windows.Forms.TabPage("Global Parameters")
        self.tab_batch = System.Windows.Forms.TabPage("Element Values (batch)")
        self.tab_log = System.Windows.Forms.TabPage("Log / Self-test")
        for t in (self.tab_project, self.tab_shared, self.tab_global, self.tab_batch, self.tab_log):
            self.tabs.TabPages.Add(t)
        self._build_log_tab()

        self.lbl_status = Label(Text="Ready.", Location=Point(12, 720), Size=Size(960, 40))
        self.lbl_status.Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        self.lbl_status.Parent = self
        btn_close = Button(Text="Close", Location=Point(1026, 722), Size=Size(90, 30))
        btn_close.Anchor = AnchorStyles.Bottom | AnchorStyles.Right
        btn_close.Click += lambda s, e: self.Close()
        btn_close.Parent = self
        self.lbl_busy = Label(Text="", Location=Point(900, 728), Size=Size(120, 20))
        self.lbl_busy.ForeColor = Color.DarkOrange
        self.lbl_busy.Anchor = AnchorStyles.Bottom | AnchorStyles.Right
        self.lbl_busy.Parent = self

        self._build_project_tab()
        self._build_shared_tab()
        self._build_global_tab()
        self._build_batch_tab()
        self.tabs.SelectedIndexChanged += self.OnTabChanged
        self._watch = System.Windows.Forms.Timer()           # tells you when Revit is slow to answer
        self._watch.Interval = 1000
        self._watch.Tick += self._on_watch
        self._watch.Start()
        self.FormClosed += self._on_ph_closed
        self.Run("Loading categories", self._job_categories, self._after_categories, write=False)

    # ------------------------------------------------------------------ log / self-test
    def _build_log_tab(self):
        t = self.tab_log
        Label(Text=("Every Revit request this window makes is listed here, with the full error text when one fails.\n"
                    "If something does not work: press 'Run self-test', then 'Copy log' and send it."),
              Location=Point(10, 10), Size=Size(1060, 36)).Parent = t
        b = Button(Text="Run self-test", Location=Point(10, 52), Size=Size(140, 30), BackColor=Color.LightSkyBlue)
        b.Click += self.RunSelfTest
        b.Parent = t
        b = Button(Text="Copy log", Location=Point(160, 52), Size=Size(100, 30))
        b.Click += lambda s, e: Clipboard.SetText(self.txt_log.Text if self.txt_log.Text else " ")
        b.Parent = t
        b = Button(Text="Clear", Location=Point(270, 52), Size=Size(80, 30))
        b.Click += lambda s, e: setattr(self.txt_log, 'Text', "")
        b.Parent = t
        self.txt_log = TextBox(Location=Point(10, 92), Size=Size(1070, 550), Multiline=True, ReadOnly=True, ScrollBars=ScrollBars.Both)
        self.txt_log.Font = Font("Consolas", 9)
        self.txt_log.WordWrap = False
        self.txt_log.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        self.txt_log.Parent = t

    def _log(self, msg):
        try:
            import time
            self.txt_log.AppendText("[{0}] {1}\r\n".format(time.strftime("%H:%M:%S"), str(msg).replace("\n", "\r\n")))
        except Exception:
            pass

    def _on_watch(self, sender, event):
        import time
        if self._busy:
            waited = int(time.time() - self._busy_since)
            if waited >= 5:
                self.lbl_busy.Text = "Waiting for Revit {0}s".format(waited)
                self.SetStatus("Revit runs requests when it is idle. If this stays: move the mouse over the Revit window, "
                               "or click in Revit once.", None)

    def _on_ph_closed(self, sender, event):
        try:
            self._watch.Stop()
        except Exception:
            pass

    def RunSelfTest(self, sender, event):
        self._log("---- self-test ----")
        self.Run("Self-test", self._job_selftest, self._after_selftest, write=False)

    def _job_selftest(self, adoc, kw, uidoc):
        results = []

        def probe(name, fn):
            try:
                results.append((name, True, str(fn())))
            except Exception as ex:
                results.append((name, False, "{0}: {1}".format(type(ex).__name__, ex)))

        def bindings():
            it = adoc.ParameterBindings.ForwardIterator()
            it.Reset()
            n = 0
            while it.MoveNext():
                n += 1
            return "{0} project parameter(s)".format(n)

        def shared():
            app = adoc.Application
            path = app.SharedParametersFilename
            if not path:
                return "no shared parameter file set (fine - set / create one in the Shared Parameters tab)"
            df = app.OpenSharedParameterFile()
            return "{0}  ->  {1} group(s)".format(path, len(list(df.Groups)) if df is not None else "cannot open")

        def globals_():
            if not DB.GlobalParametersManager.AreGlobalParametersAllowed(adoc):
                return "not allowed in this document"
            return "{0} global parameter(s)".format(len(list(DB.GlobalParametersManager.GetAllGlobalParameters(adoc))))

        def walls():
            return "{0} wall(s) in the project".format(DB.FilteredElementCollector(adoc).OfCategory(DB.BuiltInCategory.OST_Walls).WhereElementIsNotElementType().GetElementCount())

        def tx():
            t = DB.Transaction(adoc, "Parameter Handler self-test")
            t.Start()
            t.RollBack()
            return "can open and roll back a transaction"

        probe("Revit", lambda: "{0} ({1}), project '{2}'".format(adoc.Application.VersionName, adoc.Application.VersionNumber, adoc.Title))
        probe("Categories that accept parameters", lambda: "{0} categories".format(len([c for c in adoc.Settings.Categories if c.AllowsBoundParameters])))
        probe("Project parameters", bindings)
        probe("Shared parameter file", shared)
        probe("Global parameters", globals_)
        probe("Reading elements", walls)
        probe("Transaction", tx)
        probe("Parameter group list", lambda: "{0} groups".format(len(self.GetParamGroupOptions())))
        probe("Data type list", lambda: "{0} types".format(len(self.GetParamTypeOptions())))
        probe("Queued external events", lambda: "ok - this request ran through the queue")
        return results

    def _after_selftest(self, result, err):
        if err is not None:
            self._log("self-test could not run: {0}".format(err))
            self.SetStatus("Self-test could not run: {0}".format(err), False)
            return
        bad = 0
        for name, ok, detail in result:
            self._log("{0:<5} {1:<34} {2}".format("OK" if ok else "FAIL", name, detail))
            if not ok:
                bad += 1
        self.SetStatus("Self-test: {0} check(s) OK, {1} failed - see the Log / Self-test tab.".format(len(result) - bad, bad), bad == 0)
        self.tabs.SelectedIndex = 4

    # ------------------------------------------------------------------ job runner (one Revit call at a time)
    def SetStatus(self, text, ok=None):
        self.lbl_status.Text = text
        self.lbl_status.ForeColor = Color.DarkGreen if ok is True else (Color.Firebrick if ok is False else Color.DimGray)

    def Run(self, label, fn, after=None, write=True, **kwargs):
        """fn(adoc, kwargs, uidoc) runs in Revit's API context (inside a transaction when write=True).
        after(result, error) runs afterwards and updates the screen."""
        self._queue.append((label, fn, after, write, kwargs))
        self._pump()

    def _pump(self):
        import time
        if self._busy and (time.time() - self._busy_since) > 45:
            self._busy = False                      # Revit never answered - don't stay stuck
        if self._busy or not self._queue:
            return
        label, fn, after, write, kwargs = self._queue.pop(0)
        self._busy = True
        self._busy_since = time.time()
        self.lbl_busy.Text = "Working..."
        form = self

        def act(active_uidoc, args):
            result = None
            err = None
            form._log("START  " + label)
            try:
                if active_uidoc is None:
                    raise Exception("No Revit project is open.")
                adoc = active_uidoc.Document
                if write:
                    t = DB.Transaction(adoc, "Parameter Handler: " + label)
                    t.Start()
                    try:
                        result = fn(adoc, kwargs, active_uidoc)
                        t.Commit()
                    except Exception:
                        try:
                            if t.HasStarted():
                                t.RollBack()
                        except Exception:
                            pass
                        raise
                else:
                    result = fn(adoc, kwargs, active_uidoc)
            except Exception as ex:
                err = ex
                form._log("ERROR  {0}: {1}\n{2}".format(label, ex, traceback.format_exc()))
            else:
                form._log("DONE   " + label)
            form._busy = False
            try:
                if after is not None:
                    after(result, err)
                elif err is not None:
                    form.SetStatus("{0} failed: {1}".format(label, err), False)
            except Exception as ex2:
                form.SetStatus("Screen update failed: {0}".format(ex2), False)
            if not form._queue and not form._busy:
                form.lbl_busy.Text = ""
            form._pump()

        self.parent_form.param_handler.queue.append(act)
        self.parent_form.param_event.Raise()

    # ------------------------------------------------------------------ shared option lists
    def GetParamTypeOptions(self):
        if self._type_opts is not None:
            return self._type_opts
        out = []
        if not HAS_SPEC_TYPE_ID:
            names = [("Text", "Text"), ("Multiline Text", "MultilineText"), ("Integer", "Integer"), ("Number", "Number"),
                     ("Length", "Length"), ("Area", "Area"), ("Volume", "Volume"), ("Angle", "Angle"), ("Slope", "Slope"),
                     ("Yes/No", "YesNo"), ("Material", "Material"), ("URL", "URL"), ("Image", "Image"), ("Currency", "Currency"),
                     ("Force", "Force"), ("Electrical Current", "ElectricalCurrent"), ("Electrical Potential", "ElectricalPotential"),
                     ("Electrical Power", "ElectricalPower"), ("Frequency", "Frequency")]
            for label, n in names:
                v = getattr(DB.ParameterType, n, None)
                if v is not None:
                    out.append((label, v))
        else:
            paths = [("Text", "String.Text"), ("Multiline Text", "String.MultilineText"), ("Integer", "Int.Integer"),
                     ("Number", "Number"), ("Length", "Length"), ("Area", "Area"), ("Volume", "Volume"), ("Angle", "Angle"),
                     ("Slope", "Slope"), ("Yes/No", "Boolean.YesNo"), ("Material", "Reference.Material"),
                     ("URL", "String.Url"), ("Image", "Reference.Image"), ("Currency", "Currency"), ("Force", "Force"),
                     ("Electrical Current", "Current"), ("Electrical Potential", "ElectricalPotential"),
                     ("Electrical Power", "ElectricalPower"), ("Frequency", "Frequency")]
            for label, path in paths:
                try:
                    obj = DB.SpecTypeId
                    for part in path.split("."):
                        obj = getattr(obj, part)
                    out.append((label, obj))
                except Exception:
                    pass
        self._type_opts = out
        return out

    def GetParamGroupOptions(self):
        """[(label, {'forge':..., 'bip':...})] - every parameter group this Revit knows"""
        if self._group_opts is not None:
            return self._group_opts
        out = []
        try:
            if REVIT_YEAR >= 2024 and HAS_GROUP_TYPE_ID:
                for n in dir(DB.GroupTypeId):
                    if n.startswith("_"):
                        continue
                    try:
                        v = getattr(DB.GroupTypeId, n)
                    except Exception:
                        continue
                    if not isinstance(v, DB.ForgeTypeId):
                        continue
                    try:
                        label = DB.LabelUtils.GetLabelForGroup(v)
                    except Exception:
                        label = n
                    out.append((label or n, {'forge': v, 'bip': None}))
            elif hasattr(DB, "BuiltInParameterGroup"):
                for v in System.Enum.GetValues(DB.BuiltInParameterGroup):
                    if str(v) == "INVALID":
                        continue
                    try:
                        label = DB.LabelUtils.GetLabelFor(v)
                    except Exception:
                        label = str(v)
                    out.append((label or str(v), {'forge': None, 'bip': v}))
        except Exception:
            pass
        seen = set()
        uniq = []
        for label, val in sorted(out, key=lambda x: x[0].lower()):
            if label not in seen:
                seen.add(label)
                uniq.append((label, val))
        self._group_opts = uniq
        return uniq

    def _fill_combo(self, cb, options, select=None):
        cb.Items.Clear()
        for label, val in options:
            cb.Items.Add(label)
        if cb.Items.Count > 0:
            idx = 0
            if select:
                for i in range(cb.Items.Count):
                    if str(cb.Items[i]) == select:
                        idx = i
                        break
            cb.SelectedIndex = idx

    # ------------------------------------------------------------------ startup
    def _job_categories(self, adoc, kw, uidoc):
        out = {}
        for c in adoc.Settings.Categories:
            try:
                if c.AllowsBoundParameters:
                    out[c.Name] = c
            except Exception:
                pass
        self.GetParamGroupOptions()          # these read Revit enums / labels - do it here, inside the API context
        self.GetParamTypeOptions()
        return out

    def _after_categories(self, result, err):
        if err is not None:
            self.SetStatus("Could not read the categories: {0}".format(err), False)
            return
        self._cat_dict = result
        self._cat_names = sorted(result.keys())
        self._fill_combo(self.cb_param_group, self.GetParamGroupOptions(), "Data")
        self._fill_combo(self.cb_new_proj_type, self.GetParamTypeOptions(), "Text")
        self._fill_combo(self.cb_new_param_type, self.GetParamTypeOptions(), "Text")
        self._fill_combo(self.cb_gp_type, self.GetParamTypeOptions(), "Length")
        self.PopulateCatCheckList("")
        self._fill_combo(self.cb_batch_cat, [(n, None) for n in self._cat_names])
        self._ready = True
        self.RefreshProjectList()
        self.RefreshSharedTree()
        self.RefreshGlobalList()

    def OnTabChanged(self, sender, event):
        i = self.tabs.SelectedIndex
        if not self._ready:
            return
        if i == 0:
            self.RefreshProjectList()
        elif i == 1:
            self.RefreshSharedTree()
        elif i == 2:
            self.RefreshGlobalList()

    # ================================================================== PROJECT PARAMETERS
    def _build_project_tab(self):
        t = self.tab_project
        cw = t.ClientSize.Width
        Label(Text="Find:", Location=Point(10, 12), Size=Size(40, 20)).Parent = t
        self.txt_proj_find = TextBox(Location=Point(52, 9), Size=Size(220, 22))
        self.txt_proj_find.TextChanged += lambda s, e: self._show_project_list()
        self.txt_proj_find.Parent = t
        for text, x, w, handler, col in (("Refresh", 285, 80, lambda s, e: self.RefreshProjectList(), None),
                                         ("Edit...", 372, 80, self.EditProjectParam, Color.LightSkyBlue),
                                         ("Remove", 459, 80, self.RemoveProjectParam, Color.LightCoral),
                                         ("Instance <-> Type", 546, 130, self.ToggleProjectParamBinding, None)):
            b = Button(Text=text, Location=Point(x, 7), Size=Size(w, 27))
            if col is not None:
                b.BackColor = col
            b.Click += handler
            b.Parent = t
        self.lbl_proj_count = Label(Text="", Location=Point(690, 12), Size=Size(380, 20))
        self.lbl_proj_count.ForeColor = Color.DimGray
        self.lbl_proj_count.Parent = t

        self.grid_proj = DataGridView(Location=Point(10, 40), Size=Size(cw - 20, 255))
        self.grid_proj.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        self.grid_proj.ReadOnly = True
        self.grid_proj.AllowUserToAddRows = False
        self.grid_proj.RowHeadersVisible = False
        self.grid_proj.MultiSelect = False
        self.grid_proj.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        self.grid_proj.BackgroundColor = Color.White
        self.grid_proj.ColumnCount = 6
        for i, (h, w) in enumerate([("Name", 220), ("Applies to", 80), ("Group", 150), ("Data type", 130), ("Shared", 70), ("Categories", 380)]):
            self.grid_proj.Columns[i].Name = h
            self.grid_proj.Columns[i].HeaderText = h
            self.grid_proj.Columns[i].Width = w
        self.grid_proj.DoubleClick += self.EditProjectParam
        t.Controls.Add(self.grid_proj)

        g = GroupBox(Text="Add a project parameter", Location=Point(10, 302), Size=Size(cw - 20, 350))
        g.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        t.Controls.Add(g)
        self.rb_existing = RadioButton(Text="Use a shared parameter from the file:", Location=Point(14, 24), Size=Size(260, 22), Checked=True)
        self.rb_existing.Parent = g
        self.cb_shared_pick = ComboBox(Location=Point(280, 22), Size=Size(380, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        self.cb_shared_pick.Parent = g
        self.rb_new = RadioButton(Text="Create a NEW shared parameter:", Location=Point(14, 54), Size=Size(230, 22))
        self.rb_new.Parent = g
        Label(Text="Name:", Location=Point(250, 57), Size=Size(45, 20)).Parent = g
        self.txt_new_proj_name = TextBox(Location=Point(298, 54), Size=Size(190, 22))
        self.txt_new_proj_name.Parent = g
        Label(Text="Type:", Location=Point(498, 57), Size=Size(38, 20)).Parent = g
        self.cb_new_proj_type = ComboBox(Location=Point(538, 54), Size=Size(150, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        self.cb_new_proj_type.Parent = g
        Label(Text="in file group:", Location=Point(698, 57), Size=Size(80, 20)).Parent = g
        self.cb_new_proj_fgroup = ComboBox(Location=Point(780, 54), Size=Size(190, 24), DropDownStyle=ComboBoxStyle.DropDown)
        self.cb_new_proj_fgroup.Text = "Project Parameters"
        self.cb_new_proj_fgroup.Parent = g
        self.rb_instance = RadioButton(Text="Instance", Location=Point(14, 88), Size=Size(85, 22), Checked=True)
        self.rb_instance.Parent = g
        self.rb_type = RadioButton(Text="Type", Location=Point(104, 88), Size=Size(65, 22))
        self.rb_type.Parent = g
        Label(Text="Show under group:", Location=Point(190, 91), Size=Size(120, 20)).Parent = g
        self.cb_param_group = ComboBox(Location=Point(312, 88), Size=Size(260, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        self.cb_param_group.Parent = g
        Label(Text="Categories - search:", Location=Point(14, 122), Size=Size(120, 20)).Parent = g
        self.txt_cat_search = TextBox(Location=Point(138, 119), Size=Size(250, 22))
        self.txt_cat_search.TextChanged += lambda s, e: self.PopulateCatCheckList(self.txt_cat_search.Text)
        self.txt_cat_search.Parent = g
        self.clb_categories = CheckedListBox(Location=Point(14, 146), Size=Size(560, 190))
        self.clb_categories.CheckOnClick = True
        self.clb_categories.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left
        self.clb_categories.ItemCheck += self._on_cat_item_check
        self.clb_categories.Parent = g
        self._cat_checked = set()
        b = Button(Text="Tick all shown", Location=Point(584, 146), Size=Size(130, 27))
        b.Click += lambda s, e: self._tick_shown_cats(True)
        b.Parent = g
        b = Button(Text="Untick all shown", Location=Point(584, 178), Size=Size(130, 27))
        b.Click += lambda s, e: self._tick_shown_cats(False)
        b.Parent = g
        self.lbl_cat_count = Label(Text="0 ticked", Location=Point(584, 212), Size=Size(150, 20))
        self.lbl_cat_count.ForeColor = Color.DimGray
        self.lbl_cat_count.Parent = g
        b = Button(Text="Create / bind parameter", Location=Point(740, 146), Size=Size(230, 44), BackColor=Color.LightGreen)
        b.Font = Font(b.Font, FontStyle.Bold)
        b.Click += self.CreateProjectParam
        b.Parent = g
        Label(Text=("Tip: ticked categories stay ticked while you search. A parameter that is already bound is updated\n"
                    "instead of duplicated. The shared file is created for you if none is set."),
              Location=Point(584, 246), Size=Size(400, 60)).Parent = g

    def _on_cat_item_check(self, sender, e):
        if getattr(self, '_loading_cats', False):
            return
        name = str(self.clb_categories.Items[e.Index])
        if e.NewValue == System.Windows.Forms.CheckState.Checked:
            self._cat_checked.add(name)
        else:
            self._cat_checked.discard(name)
        self.lbl_cat_count.Text = "{0} ticked".format(len(self._cat_checked))

    def _tick_shown_cats(self, state):
        for i in range(self.clb_categories.Items.Count):
            self.clb_categories.SetItemChecked(i, state)

    def PopulateCatCheckList(self, search_text):
        self._loading_cats = True
        self.clb_categories.Items.Clear()
        q = (search_text or "").strip().lower()
        for name in self._cat_names:
            if q == "" or q in name.lower():
                self.clb_categories.Items.Add(name, name in self._cat_checked)
        self._loading_cats = False
        self.lbl_cat_count.Text = "{0} ticked".format(len(self._cat_checked))

    # ---- reading ----
    def RefreshProjectList(self):
        self.Run("Reading project parameters", self._job_read_project, self._after_read_project, write=False)

    def _job_read_project(self, adoc, kw, uidoc):
        out = []
        it = adoc.ParameterBindings.ForwardIterator()
        it.Reset()
        while it.MoveNext():
            d = it.Key
            b = it.Current
            cats = []
            try:
                for c in b.Categories:
                    cats.append(c.Name)
            except Exception:
                pass
            shared = False
            guid = ""
            try:
                el = adoc.GetElement(d.Id)
                if isinstance(el, DB.SharedParameterElement):
                    shared = True
                    guid = str(el.GuidValue)
            except Exception:
                pass
            out.append({'name': d.Name, 'definition': d, 'binding': b, 'instance': isinstance(b, DB.InstanceBinding),
                        'cats': sorted(cats), 'group': _pfx_label_group(d), 'dtype': _pfx_label_type(d),
                        'shared': shared, 'guid': guid})
        out.sort(key=lambda x: x['name'].lower())
        return out

    def _after_read_project(self, result, err):
        if err is not None:
            self.SetStatus("Could not read the project parameters: {0}".format(err), False)
            return
        self._defs = result
        self._show_project_list()
        self.SetStatus("{0} project parameter(s).".format(len(result)), True)

    def _show_project_list(self):
        q = self.txt_proj_find.Text.strip().lower()
        self.grid_proj.Rows.Clear()
        self._shown_defs = []
        for d in self._defs:
            hay = (d['name'] + " " + " ".join(d['cats'])).lower()
            if q and q not in hay:
                continue
            self._shown_defs.append(d)
            cats = ", ".join(d['cats'])
            self.grid_proj.Rows.Add(Array[String]([d['name'], "Instance" if d['instance'] else "Type", d['group'], d['dtype'],
                                                    "Shared" if d['shared'] else "Project", cats]))
        self.lbl_proj_count.Text = "{0} of {1} shown".format(len(self._shown_defs), len(self._defs))

    def _selected_def(self):
        if self.grid_proj.SelectedRows.Count == 0:
            UI.TaskDialog.Show("Parameter Handler", "Select a parameter in the list first.")
            return None
        i = self.grid_proj.SelectedRows[0].Index
        return self._shown_defs[i] if 0 <= i < len(self._shown_defs) else None

    # ---- bind helper (runs in API context) ----
    def _bind(self, adoc, definition, binding, group_val, reinsert):
        """Insert / ReInsert with whichever group type this Revit accepts. group_val: dict or None."""
        cands = []
        if group_val is not None:
            cands = [g for g in (group_val.get('forge'), group_val.get('bip')) if g is not None]
        last = None
        for g in cands + [None]:
            try:
                if reinsert:
                    ok = adoc.ParameterBindings.ReInsert(definition, binding, g) if g is not None else adoc.ParameterBindings.ReInsert(definition, binding)
                else:
                    ok = adoc.ParameterBindings.Insert(definition, binding, g) if g is not None else adoc.ParameterBindings.Insert(definition, binding)
                return bool(ok)
            except Exception as ex:
                last = ex
        if last is not None:
            raise last
        return False

    def _make_binding(self, adoc, cat_names, is_instance):
        cat_set = adoc.Application.Create.NewCategorySet()
        n = 0
        for name in cat_names:
            cat = self._cat_dict.get(name)
            if cat is not None:
                cat_set.Insert(cat)
                n += 1
        if n == 0:
            raise Exception("None of the ticked categories could be used.")
        return adoc.Application.Create.NewInstanceBinding(cat_set) if is_instance else adoc.Application.Create.NewTypeBinding(cat_set)

    # ---- edit / remove / toggle ----
    def EditProjectParam(self, sender=None, event=None):
        d = self._selected_def()
        if d is None:
            return
        dlg = CategoryPickerForm("Edit '{0}'".format(d['name']), self._cat_names, d['cats'], d['instance'], self.GetParamGroupOptions())
        if dlg.ShowDialog() != DialogResult.OK:
            return
        removed = [c for c in d['cats'] if c not in dlg.result_names]
        if removed:
            if MessageBox.Show("Un-ticking {0} categor{1} deletes this parameter's values on their elements:\n{2}\n\nContinue?".format(
                    len(removed), "y" if len(removed) == 1 else "ies", ", ".join(removed[:8])), "Confirm",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes:
                return

        def fn(adoc, kw, uidoc):
            binding = self._make_binding(adoc, kw['cats'], kw['inst'])
            self._bind(adoc, kw['definition'], binding, kw['group'], True)
            return kw['name']
        self.Run("Updating '{0}'".format(d['name']), fn, self._after_change("Updated '{0}'.".format(d['name'])),
                 definition=d['definition'], cats=dlg.result_names, inst=dlg.result_instance, group=dlg.result_group, name=d['name'])

    def RemoveProjectParam(self, sender, event):
        d = self._selected_def()
        if d is None:
            return
        if MessageBox.Show("Remove project parameter '{0}'?\nIts values on all elements are lost.".format(d['name']), "Confirm",
                           MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes:
            return

        def fn(adoc, kw, uidoc):
            if not adoc.ParameterBindings.Remove(kw['definition']):
                raise Exception("Revit refused to remove it (built-in or still in use?).")
            return True
        self.Run("Removing '{0}'".format(d['name']), fn, self._after_change("Removed '{0}'.".format(d['name'])), definition=d['definition'])

    def ToggleProjectParamBinding(self, sender, event):
        d = self._selected_def()
        if d is None:
            return

        def fn(adoc, kw, uidoc):
            binding = self._make_binding(adoc, kw['cats'], not kw['inst'])
            self._bind(adoc, kw['definition'], binding, None, True)
            return True
        self.Run("Switching '{0}'".format(d['name']), fn,
                 self._after_change("'{0}' is now a {1} parameter.".format(d['name'], "Type" if d['instance'] else "Instance")),
                 definition=d['definition'], cats=d['cats'], inst=d['instance'])

    def _after_change(self, ok_message):
        def after(result, err):
            if err is not None:
                self.SetStatus("Failed: {0}".format(err), False)
            else:
                self.SetStatus(ok_message, True)
            self.RefreshProjectList()
        return after

    # ---- create ----
    def CreateProjectParam(self, sender, event):
        cats = sorted(self._cat_checked)
        if not cats:
            UI.TaskDialog.Show("Parameter Handler", "Tick at least one category to bind to.")
            return
        groups = self.GetParamGroupOptions()
        group_val = groups[self.cb_param_group.SelectedIndex][1] if 0 <= self.cb_param_group.SelectedIndex < len(groups) else None
        kw = {'cats': cats, 'inst': self.rb_instance.Checked, 'group': group_val}
        if self.rb_existing.Checked:
            if self.cb_shared_pick.SelectedIndex < 0 or self.cb_shared_pick.SelectedIndex >= len(self._pick_keys):
                UI.TaskDialog.Show("Parameter Handler", "Pick a shared parameter (Shared Parameters tab sets / creates the file).")
                return
            kw['mode'] = 'existing'
            kw['key'] = self._pick_keys[self.cb_shared_pick.SelectedIndex]
            label = kw['key'][1]
        else:
            name = self.txt_new_proj_name.Text.strip()
            if name == "":
                UI.TaskDialog.Show("Parameter Handler", "Type a name for the new parameter.")
                return
            types = self.GetParamTypeOptions()
            if self.cb_new_proj_type.SelectedIndex < 0:
                UI.TaskDialog.Show("Parameter Handler", "Pick a data type.")
                return
            kw['mode'] = 'new'
            kw['name'] = name
            kw['ptype'] = types[self.cb_new_proj_type.SelectedIndex][1]
            kw['fgroup'] = self.cb_new_proj_fgroup.Text.strip() or "Project Parameters"
            label = name
        path = self._shared_path
        if not path:
            path = self._ask_new_shared_file()
            if not path:
                return
        kw['path'] = path

        def fn(adoc, kw, uidoc):
            app = adoc.Application
            if app.SharedParametersFilename != kw['path']:
                app.SharedParametersFilename = kw['path']
            df = app.OpenSharedParameterFile()
            if df is None:
                raise Exception("Revit could not open the shared parameter file:\n" + kw['path'])
            if kw['mode'] == 'existing':
                ext = self._find_ext_def(df, kw['key'][0], kw['key'][1])
                if ext is None:
                    raise Exception("'{0}' was not found in the shared parameter file.".format(kw['key'][1]))
            else:
                grp = None
                for g in df.Groups:
                    if g.Name == kw['fgroup']:
                        grp = g
                        break
                if grp is None:
                    grp = df.Groups.Create(kw['fgroup'])
                ext = None
                for d in grp.Definitions:
                    if d.Name == kw['name']:
                        ext = d
                        break
                if ext is None:
                    ext = grp.Definitions.Create(DB.ExternalDefinitionCreationOptions(kw['name'], kw['ptype']))
            binding = self._make_binding(adoc, kw['cats'], kw['inst'])
            if not self._bind(adoc, ext, binding, kw['group'], False):
                self._bind(adoc, ext, binding, kw['group'], True)       # already bound -> update it
            return ext.Name

        def after(result, err):
            if err is not None:
                self.SetStatus("Could not create the parameter: {0}".format(err), False)
            else:
                self.SetStatus("'{0}' is now a project parameter on {1} categor{2}.".format(result, len(kw['cats']),
                                                                                           "y" if len(kw['cats']) == 1 else "ies"), True)
                self.RefreshSharedTree()
            self.RefreshProjectList()
        self.Run("Binding '{0}'".format(label), fn, after, **kw)

    def _find_ext_def(self, df, group_name, name):
        for g in df.Groups:
            if g.Name == group_name:
                for d in g.Definitions:
                    if d.Name == name:
                        return d
        return None

    def _ask_new_shared_file(self):
        dlg = SaveFileDialog()
        dlg.Title = "No shared parameter file is set - create one"
        dlg.Filter = "Shared Parameter File (*.txt)|*.txt"
        dlg.FileName = "SharedParameters.txt"
        if dlg.ShowDialog() != DialogResult.OK:
            return None
        try:
            _sp_write(dlg.FileName, SHARED_FILE_HEADER, 'utf-16')
        except Exception as ex:
            UI.TaskDialog.Show("Parameter Handler", "Could not create the file:\n" + str(ex))
            return None
        self._shared_path = dlg.FileName
        return dlg.FileName

    # ================================================================== SHARED PARAMETERS
    def _build_shared_tab(self):
        t = self.tab_shared
        self._pick_keys = []
        self.lbl_shared_file = Label(Text="Shared parameter file: (none set)", Location=Point(10, 12), Size=Size(1050, 20))
        self.lbl_shared_file.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        self.lbl_shared_file.Parent = t
        for text, x, w, handler in (("Browse existing file...", 10, 170, self.BrowseSharedFile),
                                    ("Create new file...", 188, 150, self.CreateSharedFile),
                                    ("Reload", 346, 80, lambda s, e: self.RefreshSharedTree())):
            b = Button(Text=text, Location=Point(x, 38), Size=Size(w, 28))
            b.Click += handler
            b.Parent = t
        self.tv_shared = TreeView(Location=Point(10, 76), Size=Size(470, 560))
        self.tv_shared.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left
        t.Controls.Add(self.tv_shared)

        g1 = GroupBox(Text="Groups", Location=Point(495, 76), Size=Size(580, 92))
        g1.Anchor = AnchorStyles.Top | AnchorStyles.Right
        t.Controls.Add(g1)
        Label(Text="Name:", Location=Point(12, 28), Size=Size(45, 20)).Parent = g1
        self.txt_group = TextBox(Location=Point(60, 25), Size=Size(220, 22))
        self.txt_group.Parent = g1
        for text, x, w, handler in (("Add group", 292, 90, self.AddSharedGroup), ("Rename selected", 388, 120, self.RenameSharedGroup),
                                    ("Delete selected", 12, 120, self.DeleteSharedGroup)):
            b = Button(Text=text, Location=Point(x, 25 if x != 12 else 56), Size=Size(w, 26))
            b.Click += handler
            b.Parent = g1

        g2 = GroupBox(Text="Parameters", Location=Point(495, 176), Size=Size(580, 300))
        g2.Anchor = AnchorStyles.Top | AnchorStyles.Right
        t.Controls.Add(g2)
        Label(Text="In group:", Location=Point(12, 28), Size=Size(60, 20)).Parent = g2
        self.cb_target_group = ComboBox(Location=Point(80, 25), Size=Size(260, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        self.cb_target_group.Parent = g2
        Label(Text="Name:", Location=Point(12, 60), Size=Size(60, 20)).Parent = g2
        self.txt_new_param_name = TextBox(Location=Point(80, 57), Size=Size(260, 22))
        self.txt_new_param_name.Parent = g2
        Label(Text="Type:", Location=Point(12, 92), Size=Size(60, 20)).Parent = g2
        self.cb_new_param_type = ComboBox(Location=Point(80, 89), Size=Size(260, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        self.cb_new_param_type.Parent = g2
        Label(Text="Description:", Location=Point(12, 124), Size=Size(70, 20)).Parent = g2
        self.txt_new_param_desc = TextBox(Location=Point(80, 121), Size=Size(260, 22))
        self.txt_new_param_desc.Parent = g2
        self.chk_visible = CheckBox(Text="Visible", Location=Point(80, 150), Size=Size(80, 22), Checked=True)
        self.chk_visible.Parent = g2
        self.chk_usermod = CheckBox(Text="User can edit the value", Location=Point(165, 150), Size=Size(175, 22), Checked=True)
        self.chk_usermod.Parent = g2
        b = Button(Text="Add parameter", Location=Point(80, 182), Size=Size(150, 30), BackColor=Color.LightGreen)
        b.Click += self.AddSharedParameter
        b.Parent = g2
        Label(Text="Selected parameter:", Location=Point(360, 28), Size=Size(150, 20)).Parent = g2
        self.txt_rename_param = TextBox(Location=Point(360, 52), Size=Size(205, 22))
        self.txt_rename_param.Parent = g2
        b = Button(Text="Rename", Location=Point(360, 82), Size=Size(100, 28))
        b.Click += self.RenameSharedParameter
        b.Parent = g2
        b = Button(Text="Delete", Location=Point(466, 82), Size=Size(100, 28), BackColor=Color.LightCoral)
        b.Click += self.DeleteSharedParameter
        b.Parent = g2
        b = Button(Text="Bind to categories...", Location=Point(360, 118), Size=Size(206, 28), BackColor=Color.LightSkyBlue)
        b.Click += self.BindSelectedSharedParameter
        b.Parent = g2
        self.lbl_shared_info = Label(Text="", Location=Point(12, 226), Size=Size(555, 64))
        self.lbl_shared_info.ForeColor = Color.DimGray
        self.lbl_shared_info.Parent = g2
        Label(Text=("Rename / delete edit the shared-parameter text file directly (Revit's API cannot). Parameters that are already\n"
                    "bound in this project keep working - only the file entry changes. Make a copy of the file first if it is shared\n"
                    "with colleagues."), Location=Point(495, 486), Size=Size(580, 60)).Parent = t
        self.tv_shared.AfterSelect += self.OnSharedSelect

    def BrowseSharedFile(self, sender, event):
        dlg = OpenFileDialog()
        dlg.Filter = "Shared Parameter File (*.txt)|*.txt"
        if dlg.ShowDialog() != DialogResult.OK:
            return
        path = dlg.FileName

        def fn(adoc, kw, uidoc):
            adoc.Application.SharedParametersFilename = kw['path']
            return kw['path']
        self.Run("Setting the shared file", fn, lambda r, e: self._after_file_set(r, e), write=False, path=path)

    def CreateSharedFile(self, sender, event):
        path = self._ask_new_shared_file()
        if not path:
            return

        def fn(adoc, kw, uidoc):
            adoc.Application.SharedParametersFilename = kw['path']
            return kw['path']
        self.Run("Setting the shared file", fn, lambda r, e: self._after_file_set(r, e), write=False, path=path)

    def _after_file_set(self, result, err):
        if err is not None:
            self.SetStatus("Could not set the shared file: {0}".format(err), False)
            return
        self._shared_path = result
        self.SetStatus("Shared parameter file set.", True)
        self.RefreshSharedTree()

    def RefreshSharedTree(self):
        self.Run("Reading the shared parameter file", self._job_read_shared, self._after_read_shared, write=False)

    def _job_read_shared(self, adoc, kw, uidoc):
        app = adoc.Application
        path = app.SharedParametersFilename
        info = {'path': path or "", 'groups': [], 'error': None}
        if not path:
            return info
        if not os.path.isfile(path):
            info['error'] = "The file does not exist any more:\n" + path
            return info
        try:
            txt, enc = _sp_read(path)
            if "*META" not in txt and txt.strip() == "":
                _sp_write(path, SHARED_FILE_HEADER, 'utf-16')          # empty file -> give it a valid header
        except Exception:
            pass
        try:
            df = app.OpenSharedParameterFile()
        except Exception as ex:
            info['error'] = "Revit could not open the file: " + str(ex)
            return info
        if df is None:
            info['error'] = "Revit could not open the file."
            return info
        txt, enc = _sp_read(path)
        gl, pl = sp_parse(txt)
        for g in df.Groups:
            plist = []
            for d in g.Definitions:
                guid = ""
                try:
                    guid = str(d.GUID)
                except Exception:
                    pass
                plist.append({'name': d.Name, 'guid': guid, 'type': _pfx_label_type(d), 'visible': getattr(d, 'Visible', True)})
            gid = ""
            for x in gl:
                if x['name'] == g.Name:
                    gid = x['id']
                    break
            info['groups'].append({'name': g.Name, 'id': gid, 'params': plist})
        return info

    def _after_read_shared(self, result, err):
        if err is not None:
            self.SetStatus("Could not read the shared parameter file: {0}".format(err), False)
            return
        self._shared_path = result['path']
        self.lbl_shared_file.Text = "Shared parameter file: " + (result['path'] if result['path'] else "(none set)")
        self.tv_shared.Nodes.Clear()
        self.cb_target_group.Items.Clear()
        self.cb_shared_pick.Items.Clear()
        self.cb_new_proj_fgroup.Items.Clear()
        self._pick_keys = []
        self._shared_groups = result['groups']
        if result['error']:
            self.SetStatus(result['error'], False)
        for g in result['groups']:
            gnode = TreeNode("{0}  ({1})".format(g['name'], len(g['params'])))
            gnode.Tag = ("group", g['name'], g['id'])
            self.cb_target_group.Items.Add(g['name'])
            self.cb_new_proj_fgroup.Items.Add(g['name'])
            for p in g['params']:
                n = TreeNode("{0}    [{1}]".format(p['name'], p['type']))
                n.Tag = ("param", g['name'], p['guid'], p['name'])
                gnode.Nodes.Add(n)
                self.cb_shared_pick.Items.Add("{0}  /  {1}".format(g['name'], p['name']))
                self._pick_keys.append((g['name'], p['name']))
            self.tv_shared.Nodes.Add(gnode)
        self.tv_shared.ExpandAll()
        if self.cb_target_group.Items.Count > 0:
            self.cb_target_group.SelectedIndex = 0
        if self.cb_shared_pick.Items.Count > 0:
            self.cb_shared_pick.SelectedIndex = 0

    def OnSharedSelect(self, sender, event):
        node = self.tv_shared.SelectedNode
        if node is None or node.Tag is None:
            return
        tag = node.Tag
        if tag[0] == "group":
            self.txt_group.Text = tag[1]
            for i in range(self.cb_target_group.Items.Count):
                if str(self.cb_target_group.Items[i]) == tag[1]:
                    self.cb_target_group.SelectedIndex = i
            self.lbl_shared_info.Text = "Group '{0}'".format(tag[1])
        else:
            self.txt_rename_param.Text = tag[3]
            self.lbl_shared_info.Text = "GUID: {0}".format(tag[2])

    def _selected_shared(self, kind):
        node = self.tv_shared.SelectedNode
        if node is None or node.Tag is None or node.Tag[0] != kind:
            UI.TaskDialog.Show("Parameter Handler", "Select a {0} in the tree first.".format(kind))
            return None
        return node.Tag

    def _need_file(self):
        if not self._shared_path or not os.path.isfile(self._shared_path):
            UI.TaskDialog.Show("Parameter Handler", "Set or create a shared parameter file first.")
            return False
        return True

    def _edit_file(self, fn_text, ok_message):
        try:
            txt, enc = _sp_read(self._shared_path)
            new_txt = fn_text(txt)
            _sp_write(self._shared_path, new_txt, enc)
        except Exception as ex:
            self.SetStatus("Could not edit the file: {0}".format(ex), False)
            return
        self.SetStatus(ok_message, True)
        self.RefreshSharedTree()

    def AddSharedGroup(self, sender, event):
        name = self.txt_group.Text.strip()
        if name == "":
            UI.TaskDialog.Show("Parameter Handler", "Type a group name.")
            return
        if not self._need_file():
            return

        def fn(adoc, kw, uidoc):
            df = adoc.Application.OpenSharedParameterFile()
            for g in df.Groups:
                if g.Name == kw['name']:
                    return "exists"
            df.Groups.Create(kw['name'])
            return "created"
        self.Run("Adding group", fn, lambda r, e: self._after_file_op(r, e, "Group '{0}' ready.".format(name)), write=False, name=name)

    def _after_file_op(self, result, err, ok_message):
        if err is not None:
            self.SetStatus("Failed: {0}".format(err), False)
        else:
            self.SetStatus(ok_message, True)
        self.RefreshSharedTree()

    def RenameSharedGroup(self, sender, event):
        tag = self._selected_shared("group")
        new = self.txt_group.Text.strip()
        if tag is None or not self._need_file():
            return
        if new == "" or tag[2] == "":
            UI.TaskDialog.Show("Parameter Handler", "Type the new name in the Name box.")
            return
        self._edit_file(lambda t: sp_rename_group(t, tag[2], new), "Group renamed to '{0}'.".format(new))

    def DeleteSharedGroup(self, sender, event):
        tag = self._selected_shared("group")
        if tag is None or not self._need_file():
            return
        if MessageBox.Show("Delete group '{0}' and ALL parameters in it from the file?".format(tag[1]), "Confirm",
                           MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes:
            return
        self._edit_file(lambda t: sp_delete_group(t, tag[2]), "Group '{0}' deleted.".format(tag[1]))

    def AddSharedParameter(self, sender, event):
        if self.cb_target_group.SelectedIndex < 0:
            UI.TaskDialog.Show("Parameter Handler", "Pick or create a group first.")
            return
        name = self.txt_new_param_name.Text.strip()
        if name == "":
            UI.TaskDialog.Show("Parameter Handler", "Type a parameter name.")
            return
        if not self._need_file():
            return
        types = self.GetParamTypeOptions()
        if self.cb_new_param_type.SelectedIndex < 0:
            return
        kw = {'group': str(self.cb_target_group.SelectedItem), 'name': name, 'ptype': types[self.cb_new_param_type.SelectedIndex][1],
              'visible': self.chk_visible.Checked, 'usermod': self.chk_usermod.Checked, 'desc': self.txt_new_param_desc.Text}

        def fn(adoc, kw, uidoc):
            df = adoc.Application.OpenSharedParameterFile()
            grp = None
            for g in df.Groups:
                if g.Name == kw['group']:
                    grp = g
            if grp is None:
                raise Exception("Group not found.")
            for d in grp.Definitions:
                if d.Name == kw['name']:
                    raise Exception("'{0}' already exists in that group.".format(kw['name']))
            opts = DB.ExternalDefinitionCreationOptions(kw['name'], kw['ptype'])
            opts.Visible = kw['visible']
            try:
                opts.UserModifiable = kw['usermod']
            except Exception:
                pass
            if kw['desc']:
                try:
                    opts.Description = kw['desc']
                except Exception:
                    pass
            grp.Definitions.Create(opts)
            return True

        def after(result, err):
            self._after_file_op(result, err, "Parameter '{0}' added.".format(name))
            if err is None:
                self.txt_new_param_name.Text = ""
        self.Run("Adding parameter", fn, after, write=False, **kw)

    def RenameSharedParameter(self, sender, event):
        tag = self._selected_shared("param")
        new = self.txt_rename_param.Text.strip()
        if tag is None or not self._need_file():
            return
        if new == "":
            UI.TaskDialog.Show("Parameter Handler", "Type the new name in the box.")
            return
        self._edit_file(lambda t: sp_rename_param(t, tag[2], new), "Parameter renamed to '{0}'.".format(new))

    def DeleteSharedParameter(self, sender, event):
        tag = self._selected_shared("param")
        if tag is None or not self._need_file():
            return
        if MessageBox.Show("Delete '{0}' from the shared parameter file?".format(tag[3]), "Confirm",
                           MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes:
            return
        self._edit_file(lambda t: sp_delete_param(t, tag[2]), "Parameter '{0}' deleted from the file.".format(tag[3]))

    def BindSelectedSharedParameter(self, sender, event):
        tag = self._selected_shared("param")
        if tag is None:
            return
        for i, k in enumerate(self._pick_keys):
            if k == (tag[1], tag[3]):
                self.cb_shared_pick.SelectedIndex = i
        self.rb_existing.Checked = True
        self.tabs.SelectedIndex = 0
        self.SetStatus("Tick the categories below, then press 'Create / bind parameter'.", None)

    # ================================================================== GLOBAL PARAMETERS
    def _build_global_tab(self):
        t = self.tab_global
        self.grid_gp = DataGridView(Location=Point(10, 40), Size=Size(780, 480))
        self.grid_gp.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        self.grid_gp.ReadOnly = True
        self.grid_gp.AllowUserToAddRows = False
        self.grid_gp.RowHeadersVisible = False
        self.grid_gp.MultiSelect = False
        self.grid_gp.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        self.grid_gp.BackgroundColor = Color.White
        self.grid_gp.ColumnCount = 4
        for i, (h, w) in enumerate([("Name", 260), ("Data type", 150), ("Value", 220), ("Kind", 120)]):
            self.grid_gp.Columns[i].Name = h
            self.grid_gp.Columns[i].HeaderText = h
            self.grid_gp.Columns[i].Width = w
        self.grid_gp.SelectionChanged += self.OnGlobalSelect
        t.Controls.Add(self.grid_gp)
        Label(Text="Global parameters in this project:", Location=Point(10, 14), Size=Size(300, 20)).Parent = t
        b = Button(Text="Refresh", Location=Point(310, 9), Size=Size(80, 27))
        b.Click += lambda s, e: self.RefreshGlobalList()
        b.Parent = t

        g = GroupBox(Text="Create / edit", Location=Point(805, 40), Size=Size(275, 480))
        g.Anchor = AnchorStyles.Top | AnchorStyles.Right
        t.Controls.Add(g)
        Label(Text="Name:", Location=Point(12, 28), Size=Size(60, 20)).Parent = g
        self.txt_gp_name = TextBox(Location=Point(12, 50), Size=Size(250, 22))
        self.txt_gp_name.Parent = g
        Label(Text="Data type (for new):", Location=Point(12, 80), Size=Size(150, 20)).Parent = g
        self.cb_gp_type = ComboBox(Location=Point(12, 102), Size=Size(250, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        self.cb_gp_type.Parent = g
        b = Button(Text="Create new", Location=Point(12, 134), Size=Size(120, 28), BackColor=Color.LightGreen)
        b.Click += self.CreateGlobalParam
        b.Parent = g
        Label(Text="Value (units allowed, e.g. 3000 mm):", Location=Point(12, 178), Size=Size(250, 20)).Parent = g
        self.txt_gp_value = TextBox(Location=Point(12, 200), Size=Size(250, 22))
        self.txt_gp_value.Parent = g
        b = Button(Text="Set value on selected", Location=Point(12, 230), Size=Size(160, 28), BackColor=Color.LightSkyBlue)
        b.Click += self.SetGlobalParamValue
        b.Parent = g
        Label(Text="New name for selected:", Location=Point(12, 276), Size=Size(200, 20)).Parent = g
        self.txt_gp_rename = TextBox(Location=Point(12, 298), Size=Size(250, 22))
        self.txt_gp_rename.Parent = g
        b = Button(Text="Rename selected", Location=Point(12, 328), Size=Size(140, 28))
        b.Click += self.RenameGlobalParam
        b.Parent = g
        b = Button(Text="Delete selected", Location=Point(12, 372), Size=Size(140, 28), BackColor=Color.LightCoral)
        b.Click += self.DeleteGlobalParam
        b.Parent = g

    def RefreshGlobalList(self):
        self.Run("Reading global parameters", self._job_read_global, self._after_read_global, write=False)

    def _gp_spec(self, gp):
        d = gp.GetDefinition()
        if HAS_SPEC_TYPE_ID:
            return d.GetDataType()
        return d.UnitType if hasattr(d, "UnitType") else None

    def _gp_format(self, adoc, gp):
        v = gp.GetValue()
        if v is None:
            return ""
        if isinstance(v, DB.StringParameterValue):
            return v.Value or ""
        if isinstance(v, DB.IntegerParameterValue):
            try:
                if HAS_SPEC_TYPE_ID and self._gp_spec(gp) == DB.SpecTypeId.Boolean.YesNo:
                    return "Yes" if v.Value else "No"
            except Exception:
                pass
            try:
                if (not HAS_SPEC_TYPE_ID) and gp.GetDefinition().ParameterType == DB.ParameterType.YesNo:
                    return "Yes" if v.Value else "No"
            except Exception:
                pass
            return str(v.Value)
        if isinstance(v, DB.DoubleParameterValue):
            units = adoc.GetUnits()
            spec = self._gp_spec(gp)
            for call in (lambda: DB.UnitFormatUtils.Format(units, spec, v.Value, False),
                         lambda: DB.UnitFormatUtils.Format(units, spec, v.Value, False, False)):
                try:
                    return call()
                except Exception:
                    pass
            return str(v.Value)
        if isinstance(v, DB.ElementIdParameterValue):
            return str(GetIdVal(v.Value))
        return str(v)

    def _job_read_global(self, adoc, kw, uidoc):
        if not DB.GlobalParametersManager.AreGlobalParametersAllowed(adoc):
            return {'allowed': False, 'items': []}
        items = []
        for gid in DB.GlobalParametersManager.GetAllGlobalParameters(adoc):
            gp = adoc.GetElement(gid)
            if gp is None:
                continue
            try:
                dtype = _pfx_label_type(gp.GetDefinition())
            except Exception:
                dtype = ""
            kind = "Value"
            try:
                if gp.IsReporting:
                    kind = "Reporting"
                elif gp.GetFormula():
                    kind = "Formula"
            except Exception:
                pass
            try:
                val = self._gp_format(adoc, gp)
            except Exception as ex:
                val = "(?) " + str(ex)
            items.append({'id': gid, 'name': gp.Name, 'dtype': dtype, 'value': val, 'kind': kind})
        items.sort(key=lambda x: x['name'].lower())
        return {'allowed': True, 'items': items}

    def _after_read_global(self, result, err):
        if err is not None:
            self.SetStatus("Could not read the global parameters: {0}".format(err), False)
            return
        self.grid_gp.Rows.Clear()
        self._gp_items = result['items']
        if not result['allowed']:
            self.SetStatus("Global parameters are not available in this document.", False)
            return
        for it in self._gp_items:
            self.grid_gp.Rows.Add(Array[String]([it['name'], it['dtype'], it['value'], it['kind']]))
        self.SetStatus("{0} global parameter(s).".format(len(self._gp_items)), True)

    def OnGlobalSelect(self, sender, event):
        i = self._gp_index()
        if i >= 0:
            self.txt_gp_rename.Text = self._gp_items[i]['name']
            self.txt_gp_value.Text = self._gp_items[i]['value']

    def _gp_index(self):
        if self.grid_gp.SelectedRows.Count == 0:
            return -1
        i = self.grid_gp.SelectedRows[0].Index
        return i if 0 <= i < len(self._gp_items) else -1

    def _gp_after(self, ok_message):
        def after(result, err):
            if err is not None:
                self.SetStatus("Failed: {0}".format(err), False)
            else:
                self.SetStatus(ok_message, True)
            self.RefreshGlobalList()
        return after

    def CreateGlobalParam(self, sender, event):
        name = self.txt_gp_name.Text.strip()
        types = self.GetParamTypeOptions()
        if name == "" or self.cb_gp_type.SelectedIndex < 0:
            UI.TaskDialog.Show("Parameter Handler", "Type a name and pick a data type.")
            return

        def fn(adoc, kw, uidoc):
            if not DB.GlobalParametersManager.IsUniqueName(adoc, kw['name']):
                raise Exception("A global parameter named '{0}' already exists.".format(kw['name']))
            DB.GlobalParameter.Create(adoc, kw['name'], kw['ptype'])
            return True
        self.Run("Creating global parameter", fn, self._gp_after("Created '{0}'.".format(name)), name=name,
                 ptype=types[self.cb_gp_type.SelectedIndex][1])

    def _gp_parse_value(self, adoc, gp, text):
        cur = gp.GetValue()
        t = text.strip()
        if isinstance(cur, DB.StringParameterValue):
            return DB.StringParameterValue(text)
        if isinstance(cur, DB.IntegerParameterValue):
            low = t.lower()
            if low in ("yes", "true", "y"):
                return DB.IntegerParameterValue(1)
            if low in ("no", "false", "n"):
                return DB.IntegerParameterValue(0)
            return DB.IntegerParameterValue(int(float(t)))
        if isinstance(cur, DB.DoubleParameterValue):
            units = adoc.GetUnits()
            spec = self._gp_spec(gp)
            try:
                ok, val = DB.UnitFormatUtils.TryParse(units, spec, t)
                if ok:
                    return DB.DoubleParameterValue(val)
            except Exception:
                pass
            try:
                return DB.DoubleParameterValue(float(t))
            except Exception:
                raise Exception("Could not read '{0}' as a value (try adding units, e.g. 3000 mm).".format(text))
        raise Exception("This kind of global parameter value cannot be edited here.")

    def SetGlobalParamValue(self, sender, event):
        i = self._gp_index()
        if i < 0:
            UI.TaskDialog.Show("Parameter Handler", "Select a global parameter first.")
            return
        if self._gp_items[i]['kind'] != "Value":
            UI.TaskDialog.Show("Parameter Handler", "Reporting / formula parameters get their value from Revit and cannot be set.")
            return

        def fn(adoc, kw, uidoc):
            gp = adoc.GetElement(kw['id'])
            gp.SetValue(self._gp_parse_value(adoc, gp, kw['text']))
            return True
        self.Run("Setting value", fn, self._gp_after("Value set on '{0}'.".format(self._gp_items[i]['name'])),
                 id=self._gp_items[i]['id'], text=self.txt_gp_value.Text)

    def RenameGlobalParam(self, sender, event):
        i = self._gp_index()
        new = self.txt_gp_rename.Text.strip()
        if i < 0 or new == "":
            UI.TaskDialog.Show("Parameter Handler", "Select a global parameter and type its new name.")
            return

        def fn(adoc, kw, uidoc):
            adoc.GetElement(kw['id']).Name = kw['name']
            return True
        self.Run("Renaming", fn, self._gp_after("Renamed to '{0}'.".format(new)), id=self._gp_items[i]['id'], name=new)

    def DeleteGlobalParam(self, sender, event):
        i = self._gp_index()
        if i < 0:
            UI.TaskDialog.Show("Parameter Handler", "Select a global parameter first.")
            return
        if MessageBox.Show("Delete global parameter '{0}'?".format(self._gp_items[i]['name']), "Confirm",
                           MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes:
            return

        def fn(adoc, kw, uidoc):
            adoc.Delete(kw['id'])
            return True
        self.Run("Deleting", fn, self._gp_after("Deleted."), id=self._gp_items[i]['id'])

    # ================================================================== ELEMENT VALUES (batch)
    BATCH_OPS = ["Copy value from parameter A  ->  parameter B", "Set parameter B to a fixed value", "Clear text parameter B",
                 "Add prefix / suffix to text parameter B", "Find & replace in text parameter B"]
    BATCH_SCOPES = ["Elements selected in Revit", "Elements visible in the active view", "Every element of the category"]

    def _build_batch_tab(self):
        t = self.tab_batch
        Label(Text=("Change parameter values on many elements at once. Parameters are read from real elements - pick the category, "
                    "press 'Load parameters', then choose what to do."),
              Location=Point(10, 10), Size=Size(1060, 36)).Parent = t
        Label(Text="Category:", Location=Point(10, 56), Size=Size(65, 20)).Parent = t
        self.cb_batch_cat = ComboBox(Location=Point(78, 53), Size=Size(250, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        self.cb_batch_cat.Parent = t
        Label(Text="Elements:", Location=Point(342, 56), Size=Size(62, 20)).Parent = t
        self.cb_batch_scope = ComboBox(Location=Point(406, 53), Size=Size(280, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        for s in self.BATCH_SCOPES:
            self.cb_batch_scope.Items.Add(s)
        self.cb_batch_scope.SelectedIndex = 0
        self.cb_batch_scope.Parent = t
        b = Button(Text="Load parameters", Location=Point(700, 51), Size=Size(140, 28), BackColor=Color.LightSkyBlue)
        b.Click += self.LoadBatchParams
        b.Parent = t
        self.lbl_batch_info = Label(Text="", Location=Point(850, 56), Size=Size(220, 20))
        self.lbl_batch_info.ForeColor = Color.DimGray
        self.lbl_batch_info.Parent = t

        Label(Text="Action:", Location=Point(10, 100), Size=Size(50, 20)).Parent = t
        self.cb_batch_op = ComboBox(Location=Point(62, 97), Size=Size(380, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        for o in self.BATCH_OPS:
            self.cb_batch_op.Items.Add(o)
        self.cb_batch_op.SelectedIndex = 0
        self.cb_batch_op.SelectedIndexChanged += self._batch_op_changed
        self.cb_batch_op.Parent = t
        Label(Text="Parameter A (source):", Location=Point(10, 134), Size=Size(140, 20)).Parent = t
        self.cb_batch_a = ComboBox(Location=Point(150, 131), Size=Size(290, 24), DropDownStyle=ComboBoxStyle.DropDown)
        self.cb_batch_a.Parent = t
        Label(Text="Parameter B (target):", Location=Point(460, 134), Size=Size(140, 20)).Parent = t
        self.cb_batch_b = ComboBox(Location=Point(602, 131), Size=Size(290, 24), DropDownStyle=ComboBoxStyle.DropDown)
        self.cb_batch_b.Parent = t
        self.lbl_batch_x = Label(Text="Value:", Location=Point(10, 170), Size=Size(140, 20))
        self.lbl_batch_x.Parent = t
        self.txt_batch_x = TextBox(Location=Point(150, 167), Size=Size(290, 22))
        self.txt_batch_x.Parent = t
        self.lbl_batch_y = Label(Text="", Location=Point(460, 170), Size=Size(140, 20))
        self.lbl_batch_y.Parent = t
        self.txt_batch_y = TextBox(Location=Point(602, 167), Size=Size(290, 22))
        self.txt_batch_y.Parent = t
        self.chk_batch_type = CheckBox(Text="Also look at the element TYPE (type parameters - changes every element of that type)",
                                        Location=Point(10, 202), Size=Size(560, 22))
        self.chk_batch_type.Parent = t
        self.chk_batch_case = CheckBox(Text="Match case (find & replace)", Location=Point(580, 202), Size=Size(220, 22))
        self.chk_batch_case.Parent = t
        self.chk_batch_blank = CheckBox(Text="Copy even when A is empty", Location=Point(810, 202), Size=Size(220, 22))
        self.chk_batch_blank.Parent = t
        b = Button(Text="Preview (count only)", Location=Point(10, 236), Size=Size(170, 32))
        b.Click += lambda s, e: self.RunBatch(True)
        b.Parent = t
        b = Button(Text="Run on the elements", Location=Point(190, 236), Size=Size(190, 32), BackColor=Color.LightGreen)
        b.Font = Font(b.Font, FontStyle.Bold)
        b.Click += lambda s, e: self.RunBatch(False)
        b.Parent = t
        self.txt_batch_log = TextBox(Location=Point(10, 280), Size=Size(1070, 360), Multiline=True, ReadOnly=True, ScrollBars=ScrollBars.Vertical)
        self.txt_batch_log.Font = Font("Consolas", 9)
        self.txt_batch_log.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        self.txt_batch_log.Parent = t
        self._batch_op_changed(None, None)

    def _batch_op_changed(self, sender, event):
        i = self.cb_batch_op.SelectedIndex
        self.cb_batch_a.Enabled = (i == 0)
        self.txt_batch_y.Enabled = i in (3, 4)
        self.txt_batch_x.Enabled = i in (1, 3, 4)
        self.lbl_batch_x.Text = ["", "Fixed value:", "", "Prefix:", "Find:"][i]
        self.lbl_batch_y.Text = ["", "", "", "Suffix:", "Replace with:"][i]

    def _batch_elements(self, adoc, uidoc, cat_name, scope):
        cat = self._cat_dict.get(cat_name)
        if cat is None:
            raise Exception("Pick a category.")
        want = GetIdVal(cat.Id)
        if scope == 0:
            els = []
            for eid in uidoc.Selection.GetElementIds():
                e = adoc.GetElement(eid)
                if e is not None and e.Category is not None and GetIdVal(e.Category.Id) == want:
                    els.append(e)
            return els
        flt = DB.ElementCategoryFilter(cat.Id)
        if scope == 1:
            col = DB.FilteredElementCollector(adoc, adoc.ActiveView.Id)
        else:
            col = DB.FilteredElementCollector(adoc)
        return list(col.WherePasses(flt).WhereElementIsNotElementType().ToElements())

    def _lookup(self, adoc, el, name, with_type):
        p = el.LookupParameter(name)
        if p is None and with_type:
            try:
                tel = adoc.GetElement(el.GetTypeId())
                if tel is not None:
                    p = tel.LookupParameter(name)
            except Exception:
                p = None
        return p

    def LoadBatchParams(self, sender, event):
        if self.cb_batch_cat.SelectedIndex < 0:
            UI.TaskDialog.Show("Parameter Handler", "Pick a category.")
            return

        def fn(adoc, kw, uidoc):
            els = self._batch_elements(adoc, uidoc, kw['cat'], kw['scope'])
            names = {}
            for e in els[:60]:
                srcs = [e]
                if kw['with_type']:
                    try:
                        tel = adoc.GetElement(e.GetTypeId())
                        if tel is not None:
                            srcs.append(tel)
                    except Exception:
                        pass
                for s in srcs:
                    for p in s.Parameters:
                        try:
                            n = p.Definition.Name
                        except Exception:
                            continue
                        if n not in names:
                            names[n] = (str(p.StorageType), bool(p.IsReadOnly))
            return {'count': len(els), 'names': names}

        def after(result, err):
            if err is not None:
                self.SetStatus("Could not read parameters: {0}".format(err), False)
                return
            self._batch_params = result['names']
            allnames = sorted(result['names'].keys(), key=lambda x: x.lower())
            writable = [n for n in allnames if not result['names'][n][1]]
            self.cb_batch_a.Items.Clear()
            self.cb_batch_b.Items.Clear()
            for n in allnames:
                self.cb_batch_a.Items.Add(n)
            for n in writable:
                self.cb_batch_b.Items.Add(n)
            self.lbl_batch_info.Text = "{0} element(s), {1} parameters".format(result['count'], len(allnames))
            self.SetStatus("Loaded {0} parameter name(s) from {1} element(s).".format(len(allnames), result['count']),
                           True if result['count'] else False)
        self.Run("Reading element parameters", fn, after, write=False, cat=str(self.cb_batch_cat.SelectedItem),
                 scope=self.cb_batch_scope.SelectedIndex, with_type=self.chk_batch_type.Checked)

    def RunBatch(self, preview):
        if self.cb_batch_cat.SelectedIndex < 0:
            UI.TaskDialog.Show("Parameter Handler", "Pick a category.")
            return
        op = self.cb_batch_op.SelectedIndex
        a = self.cb_batch_a.Text.strip()
        b = self.cb_batch_b.Text.strip()
        if b == "":
            UI.TaskDialog.Show("Parameter Handler", "Choose parameter B (the one to change).")
            return
        if op == 0 and a == "":
            UI.TaskDialog.Show("Parameter Handler", "Choose parameter A (the source).")
            return
        if op in (3, 4) and self.txt_batch_x.Text == "" and self.txt_batch_y.Text == "":
            UI.TaskDialog.Show("Parameter Handler", "Fill in the text boxes for this action.")
            return
        if not preview:
            if MessageBox.Show("Change parameter '{0}' on the elements now?\n(You can undo this in Revit with Ctrl+Z.)".format(b),
                               "Confirm", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes:
                return
        kw = {'cat': str(self.cb_batch_cat.SelectedItem), 'scope': self.cb_batch_scope.SelectedIndex, 'op': op, 'a': a, 'b': b,
              'x': self.txt_batch_x.Text, 'y': self.txt_batch_y.Text, 'with_type': self.chk_batch_type.Checked,
              'case': self.chk_batch_case.Checked, 'blank': self.chk_batch_blank.Checked, 'preview': preview}

        def fn(adoc, kw, uidoc):
            els = self._batch_elements(adoc, uidoc, kw['cat'], kw['scope'])
            res = {'total': len(els), 'changed': 0, 'same': 0, 'no_param': 0, 'read_only': 0, 'failed': 0, 'lines': []}
            seen_types = set()
            for e in els:
                try:
                    pb = self._lookup(adoc, e, kw['b'], kw['with_type'])
                    if pb is None:
                        res['no_param'] += 1
                        continue
                    if pb.IsReadOnly:
                        res['read_only'] += 1
                        continue
                    if kw['with_type'] and pb.Element is not None and GetIdVal(pb.Element.Id) != GetIdVal(e.Id):       # a type parameter: do each type once
                        tid = GetIdVal(pb.Element.Id)
                        if tid in seen_types:
                            continue
                        seen_types.add(tid)
                    cur = _param_text(pb)
                    new = None
                    op = kw['op']
                    if op == 0:
                        pa = self._lookup(adoc, e, kw['a'], kw['with_type'])
                        if pa is None:
                            res['no_param'] += 1
                            continue
                        src_text = _param_text(pa)
                        if src_text == "" and not kw['blank']:
                            res['same'] += 1
                            continue
                        new = src_text
                        if pa.StorageType == pb.StorageType and pa.StorageType in (DB.StorageType.Double, DB.StorageType.Integer,
                                                                                    DB.StorageType.ElementId):
                            if kw['preview']:
                                res['changed'] += 1 if src_text != cur else 0
                                res['same'] += 0 if src_text != cur else 1
                                continue
                            if src_text == cur:
                                res['same'] += 1
                                continue
                            if pa.StorageType == DB.StorageType.Double:
                                ok = pb.Set(pa.AsDouble())
                            elif pa.StorageType == DB.StorageType.Integer:
                                ok = pb.Set(pa.AsInteger())
                            else:
                                ok = pb.Set(pa.AsElementId())
                            res['changed' if ok else 'failed'] += 1
                            continue
                    elif op == 1:
                        new = kw['x']
                    elif op == 2:
                        if pb.StorageType != DB.StorageType.String:
                            res['failed'] += 1
                            res['lines'].append("'{0}' is not a text parameter - cannot clear.".format(kw['b']))
                            continue
                        new = ""
                    elif op == 3:
                        if pb.StorageType != DB.StorageType.String:
                            res['failed'] += 1
                            continue
                        new = kw['x'] + cur + kw['y']
                    elif op == 4:
                        if pb.StorageType != DB.StorageType.String:
                            res['failed'] += 1
                            continue
                        if kw['x'] == "":
                            res['same'] += 1
                            continue
                        if kw['case']:
                            new = cur.replace(kw['x'], kw['y'])
                        else:
                            new = re.compile(re.escape(kw['x']), re.IGNORECASE).sub(lambda m: kw['y'], cur)
                    if new == cur:
                        res['same'] += 1
                        continue
                    if kw['preview']:
                        res['changed'] += 1
                        if len(res['lines']) < 15:
                            res['lines'].append("{0} (id {1}):  '{2}'  ->  '{3}'".format(e.Name if hasattr(e, 'Name') else '', GetIdVal(e), cur, new))
                        continue
                    if _set_param_text(pb, new):
                        res['changed'] += 1
                    else:
                        res['failed'] += 1
                        if len(res['lines']) < 15:
                            res['lines'].append("id {0}: Revit would not accept '{1}'".format(GetIdVal(e), new))
                except Exception as ex:
                    res['failed'] += 1
                    if len(res['lines']) < 15:
                        res['lines'].append("id {0}: {1}".format(GetIdVal(e), ex))
            return res

        def after(result, err):
            if err is not None:
                self.SetStatus("Batch failed: {0}".format(err), False)
                self.txt_batch_log.Text = str(err)
                return
            lines = ["{0} of {1} element(s):".format("WOULD change" if preview else "Changed", result['total']), ""]
            lines += ["  {0:<28}{1}".format("changed" if not preview else "to change", result['changed']),
                      "  {0:<28}{1}".format("already the same / skipped", result['same']),
                      "  {0:<28}{1}".format("parameter not found", result['no_param']),
                      "  {0:<28}{1}".format("read-only", result['read_only']),
                      "  {0:<28}{1}".format("failed", result['failed']), ""]
            lines += result['lines']
            self.txt_batch_log.Text = "\r\n".join(lines)
            self.SetStatus(("Preview: {0} element(s) would change." if preview else "Done: {0} element(s) changed.").format(result['changed']),
                           result['failed'] == 0)
        self.Run("Preview" if preview else "Changing values", fn, after, write=not preview, **kw)


# ----------------------------------------------------
# DATA SUMMARY (separate window)
# ----------------------------------------------------
_NUM_START_RE = re.compile(r'^\s*([-+]?\d[\d,]*(?:\.\d+)?|[-+]?\.\d+)(.*)$')

def _parse_number_unit(text):
    """'1,250.5 mm' -> (1250.5, 'mm');  '12' -> (12.0, '');  'Level 2' / '1A2' -> None"""
    if text is None:
        return None
    m = _NUM_START_RE.match(str(text))
    if not m:
        return None
    rest = m.group(2).strip()
    if rest != "":
        core = rest[:-1] if rest[-1] in "23" else rest      # allow units like m2 / ft3 (and m\u00b2 m\u00b3)
        if len(rest) > 6 or any(ch in "0123456789" for ch in core):
            return None
    try:
        return float(m.group(1).replace(",", "")), rest
    except Exception:
        return None

def _fmt_num(x):
    s = ("%.4f" % x).rstrip("0").rstrip(".")
    return "0" if s in ("", "-0") else s

# ----------------------------------------------------
# FORMULA ENGINE  -  Excel-like expressions used by formula columns, the Data Summary and settings.
#   =[Width]*[Height]/1000000      =IF([Level]="L1","Ground","Upper")      =SUM([Area])
#   =COUNTIF([Category],"Walls")   =SUMIFS([Area],[Level],"L1",[Type],"*Brick*")   =[Area]/SUM([Area])*100
# Column references are written [Column Name].  Aggregates (SUM, AVG, COUNT, MIN, MAX, MEDIAN, ...) work over all rows.
# ----------------------------------------------------
class FormulaError(Exception):
    def __init__(self, code, detail=""):
        Exception.__init__(self, code + ((": " + detail) if detail else ""))
        self.code = code
        self.detail = detail

_FTOKEN_RE = re.compile(r'''\s*(?:(\d+\.?\d*(?:[eE][-+]?\d+)?|\.\d+)|("(?:[^"]|"")*")|(\[(?:[^\]]|\]\])*\])|([A-Za-z_][A-Za-z0-9_.]*)|(<>|<=|>=|[-+*/^&=<>(),;]))''')
_FNUM_STRICT = re.compile(r'^\s*([-+]?(?:\d[\d,]*(?:\.\d+)?|\.\d+))(\s*)(\S*)\s*$')
_UNITS_TIGHT = set(["mm", "cm", "km", "m", "in", "ft", "'", '"', "m2", u"m\u00b2", "ft2", u"ft\u00b2", "m3", u"m\u00b3",
                    "ft3", u"ft\u00b3", u"\u00b0", "%"])
_UNITS_SPACED = _UNITS_TIGHT | set(["deg", "kg", "g", "t", "kn", "n", "l", "a", "v", "w", "kw", "hz", "pa", "kpa", "va", "kva"])
_AGG_FUNCS = set(["SUM", "AVERAGE", "AVG", "MIN", "MAX", "COUNT", "COUNTA", "MEDIAN", "STDEV", "COUNTUNIQUE", "PRODUCT"])
_CRIT_FUNCS = set(["COUNTIF", "SUMIF", "AVERAGEIF", "COUNTIFS", "SUMIFS", "AVERAGEIFS"])
_PARSE_CACHE = {}

def _fcoerce(v):
    """Cell text -> number when it clearly is one (optionally with a unit such as mm / m2), else text."""
    if v is None:
        return ""
    if isinstance(v, (bool, int, float)):
        return v
    s = str(v).strip()
    if s == "":
        return ""
    m = _FNUM_STRICT.match(s)
    if m:
        unit = m.group(3)
        ok = (unit == "") or ((m.group(2) == "" and unit.lower() in _UNITS_TIGHT) or (m.group(2) != "" and unit.lower() in _UNITS_SPACED))
        if ok:
            try:
                return float(m.group(1).replace(",", ""))
            except Exception:
                pass
    return s

def _fmt_formula(v):
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, (int, float)):
        if v != v or v in (float("inf"), float("-inf")):
            return "#NUM!"
        if v == int(v) and abs(v) < 1e15:
            return str(int(v))
        return ("%.6f" % v).rstrip("0").rstrip(".")
    return str(v)

def _fnum(x):
    """value -> float (blank -> 0); raises #VALUE! for non-numeric text"""
    if isinstance(x, bool):
        return 1.0 if x else 0.0
    if isinstance(x, (int, float)):
        return float(x)
    if x is None or x == "":
        return 0.0
    c = _fcoerce(x)
    if isinstance(c, (int, float)):
        return float(c)
    raise FormulaError("#VALUE!", "'%s' is not a number" % x)

def _ftext(x):
    if isinstance(x, (bool, int, float)):
        return _fmt_formula(x)
    return "" if x is None else str(x)

def _ftokenize(text):
    pos = 0
    out = []
    n = len(text)
    while pos < n:
        if text[pos:].strip() == "":
            break
        m = _FTOKEN_RE.match(text, pos)
        if not m or m.end() == pos:
            raise FormulaError("#SYNTAX!", "unexpected character near '%s'" % text[pos:pos + 8].strip())
        pos = m.end()
        if m.group(1) is not None:
            out.append(("num", float(m.group(1))))
        elif m.group(2) is not None:
            out.append(("str", m.group(2)[1:-1].replace('""', '"')))
        elif m.group(3) is not None:
            out.append(("ref", m.group(3)[1:-1].replace("]]", "]")))
        elif m.group(4) is not None:
            out.append(("id", m.group(4)))
        else:
            out.append(("op", m.group(5)))
    return out

class _FParser(object):
    def __init__(self, tokens):
        self.t = tokens
        self.i = 0

    def peek(self):
        return self.t[self.i] if self.i < len(self.t) else (None, None)

    def take(self):
        tok = self.peek()
        self.i += 1
        return tok

    def is_op(self, *ops):
        k, v = self.peek()
        return k == "op" and v in ops

    def parse(self):
        node = self.cmp()
        if self.i < len(self.t):
            raise FormulaError("#SYNTAX!", "unexpected '%s'" % (self.peek()[1],))
        return node

    def cmp(self):
        left = self.concat()
        while self.is_op("=", "<>", "<", ">", "<=", ">="):
            op = self.take()[1]
            left = ("bin", op, left, self.concat())
        return left

    def concat(self):
        left = self.add()
        while self.is_op("&"):
            self.take()
            left = ("bin", "&", left, self.add())
        return left

    def add(self):
        left = self.mul()
        while self.is_op("+", "-"):
            op = self.take()[1]
            left = ("bin", op, left, self.mul())
        return left

    def mul(self):
        left = self.power()
        while self.is_op("*", "/"):
            op = self.take()[1]
            left = ("bin", op, left, self.power())
        return left

    def power(self):
        left = self.unary()
        while self.is_op("^"):
            self.take()
            left = ("bin", "^", left, self.unary())
        return left

    def unary(self):
        if self.is_op("-"):
            self.take()
            return ("neg", self.unary())
        if self.is_op("+"):
            self.take()
            return self.unary()
        return self.primary()

    def primary(self):
        k, v = self.take()
        if k == "num":
            return ("num", v)
        if k == "str":
            return ("str", v)
        if k == "ref":
            return ("ref", v)
        if k == "id":
            up = v.upper()
            if self.is_op("("):
                self.take()
                args = []
                if self.is_op(")"):
                    self.take()
                    return ("call", up, args)
                while True:
                    args.append(self.cmp())
                    if self.is_op(",", ";"):
                        self.take()
                        continue
                    if self.is_op(")"):
                        self.take()
                        break
                    raise FormulaError("#SYNTAX!", "expected , or ) in %s(...)" % up)
                return ("call", up, args)
            if up == "TRUE":
                return ("bool", True)
            if up == "FALSE":
                return ("bool", False)
            raise FormulaError("#NAME?", v)
        if k == "op" and v == "(":
            node = self.cmp()
            if not self.is_op(")"):
                raise FormulaError("#SYNTAX!", "missing )")
            self.take()
            return node
        raise FormulaError("#SYNTAX!", "incomplete formula")

def parse_formula(text):
    t = (text or "").strip()
    if t.startswith("="):
        t = t[1:]
    if t.strip() == "":
        raise FormulaError("#SYNTAX!", "empty formula")
    node = _PARSE_CACHE.get(t)
    if node is None:
        node = _FParser(_ftokenize(t)).parse()
        if len(_PARSE_CACHE) > 500:
            _PARSE_CACHE.clear()
        _PARSE_CACHE[t] = node
    return node

def _fwalk(node):
    yield node
    k = node[0]
    if k == "bin":
        for n in _fwalk(node[2]):
            yield n
        for n in _fwalk(node[3]):
            yield n
    elif k == "neg":
        for n in _fwalk(node[1]):
            yield n
    elif k == "call":
        for a in node[2]:
            for n in _fwalk(a):
                yield n

def formula_refs(node):
    seen = []
    for n in _fwalk(node):
        if n[0] == "ref" and n[1] not in seen:
            seen.append(n[1])
    return seen

def formula_has_agg(node):
    for n in _fwalk(node):
        if n[0] == "call" and (n[1] in _AGG_FUNCS or n[1] in _CRIT_FUNCS):
            return True
    return False

def _fhas_ref(node):
    for n in _fwalk(node):
        if n[0] == "ref":
            return True
    return False

def _fcrit_parts(crit):
    """criteria -> (operator, operand) ; operand is float or lower-case text"""
    if isinstance(crit, bool):
        return "=", (1.0 if crit else 0.0)
    if isinstance(crit, (int, float)):
        return "=", float(crit)
    s = "" if crit is None else str(crit)
    m = re.match(r'^(>=|<=|<>|>|<|=)(.*)$', s)
    op, rest = ("=", s) if not m else (m.group(1), m.group(2))
    c = _fcoerce(rest)
    return op, (float(c) if isinstance(c, (int, float)) else rest.strip().lower())

def _fmatch_crit(cell, crit):
    op, operand = _fcrit_parts(crit)
    cv = _fcoerce(cell)
    if isinstance(operand, float):
        if isinstance(cv, (int, float)):
            a, b = float(cv), operand
            return {"=": a == b, "<>": a != b, ">": a > b, "<": a < b, ">=": a >= b, "<=": a <= b}[op]
        return op == "<>"
    txt = ("" if cv is None else _ftext(cv)).strip().lower()
    if op in ("=", "<>"):
        if "*" in operand or "?" in operand:
            pat = "^" + re.escape(operand).replace("\\*", ".*").replace("\\?", ".") + "$"
            hit = re.match(pat, txt) is not None
        else:
            hit = (txt == operand)
        return hit if op == "=" else (not hit)
    if isinstance(cv, (int, float)):
        return False
    return {">": txt > operand, "<": txt < operand, ">=": txt >= operand, "<=": txt <= operand}[op]

def _fkey(v):
    c = _fcoerce(v)
    return ("n", float(c)) if isinstance(c, (int, float)) else ("s", ("" if c is None else str(c)).strip().lower())

def _fround(x, n, mode):
    f = 10.0 ** int(n)
    y = abs(x) * f
    if mode == "up":
        y = math.ceil(y - 1e-12)
    elif mode == "down":
        y = math.floor(y + 1e-12)
    else:
        y = math.floor(y + 0.5 + 1e-12)
    r = y / f
    return -r if x < 0 else r

def _ftextfmt(x, fmt):
    v = _fnum(x)
    fmt = _ftext(fmt)
    dec = len(fmt.split(".")[1].replace("%", "")) if "." in fmt else 0
    s = ("{:,.%df}" % dec).format(v) if "," in fmt else ("%." + str(dec) + "f") % v
    return s + ("%" if fmt.endswith("%") else "")

class FormulaEngine(object):
    """headers/rows = the data set aggregates run over; row = the row a per-row formula is evaluated for."""
    def __init__(self, headers, rows):
        self.headers = list(headers)
        self.rows = rows
        self.idx = {}
        self.idx_ci = {}
        for i, h in enumerate(self.headers):
            self.idx.setdefault(h, i)
            self.idx_ci.setdefault(h.strip().lower(), i)
        self.cache = {}

    def col_index(self, name):
        if name in self.idx:
            return self.idx[name]
        k = name.strip().lower()
        if k in self.idx_ci:
            return self.idx_ci[k]
        raise FormulaError("#REF!", "no column named [%s]" % name)

    def cell(self, row, ci):
        return _fcoerce(row[ci] if ci < len(row) else "")

    def column_values(self, name):
        ci = self.col_index(name)
        return [self.cell(r, ci) for r in self.rows]

    # ---- public ----
    def compute(self, expr_text, row=None):
        """-> (display text, error detail or None)"""
        try:
            node = parse_formula(expr_text)
            v = self._eval(node, row)
            if isinstance(v, list):
                raise FormulaError("#VALUE!", "result is a list - wrap it in SUM / AVG / COUNT ...")
            return _fmt_formula(v), None
        except FormulaError as fe:
            return fe.code, str(fe)
        except ZeroDivisionError:
            return "#DIV/0!", "division by zero"
        except Exception as ex:
            return "#ERR!", str(ex)

    # ---- evaluation ----
    def _eval(self, node, row):
        k = node[0]
        if k == "num" or k == "str" or k == "bool":
            return node[1]
        if k == "ref":
            if row is None:
                raise FormulaError("#VALUE!", "[%s] needs a row - use it inside SUM / AVG / COUNT ..." % node[1])
            return self.cell(row, self.col_index(node[1]))
        if k == "neg":
            return -_fnum(self._eval(node[1], row))
        if k == "bin":
            return self._binary(node[1], self._eval(node[2], row), self._eval(node[3], row))
        if k == "call":
            return self._call(node, row)
        raise FormulaError("#ERR!", "bad node")

    def _binary(self, op, a, b):
        if op == "&":
            return _ftext(a) + _ftext(b)
        if op in ("=", "<>", "<", ">", "<=", ">="):
            if isinstance(a, bool):
                a = 1.0 if a else 0.0
            if isinstance(b, bool):
                b = 1.0 if b else 0.0
            an = isinstance(a, (int, float))
            bn = isinstance(b, (int, float))
            if an and b == "":
                b, bn = 0.0, True
            if bn and a == "":
                a, an = 0.0, True
            if not (an and bn):
                a, b = _ftext(a).strip().lower(), _ftext(b).strip().lower()
            return {"=": a == b, "<>": a != b, "<": a < b, ">": a > b, "<=": a <= b, ">=": a >= b}[op]
        x, y = _fnum(a), _fnum(b)
        if op == "+":
            return x + y
        if op == "-":
            return x - y
        if op == "*":
            return x * y
        if op == "/":
            if y == 0:
                raise FormulaError("#DIV/0!")
            return x / y
        if op == "^":
            try:
                r = x ** y
            except Exception:
                raise FormulaError("#NUM!")
            if isinstance(r, complex):
                raise FormulaError("#NUM!")
            return r
        raise FormulaError("#ERR!", op)

    def _values(self, arg, row):
        """aggregate argument -> list of values over the data set (or a single scalar in a list)"""
        if arg[0] == "ref":
            return self.column_values(arg[1])
        if _fhas_ref(arg):
            return [self._eval(arg, r) for r in self.rows]
        v = self._eval(arg, row)
        return v if isinstance(v, list) else [v]

    def _aggregate(self, name, args, row, node):
        ck = ("agg", id(node))
        if ck in self.cache:
            return self.cache[ck]
        vals = []
        for a in args:
            vals.extend(self._values(a, row))
        nums = [float(v) for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool)]
        if name == "SUM":
            res = sum(nums)
        elif name in ("AVERAGE", "AVG"):
            if not nums:
                raise FormulaError("#DIV/0!", "no numbers to average")
            res = sum(nums) / len(nums)
        elif name == "MIN":
            res = min(nums) if nums else 0.0
        elif name == "MAX":
            res = max(nums) if nums else 0.0
        elif name == "COUNT":
            res = float(len(nums))
        elif name == "COUNTA":
            res = float(len([v for v in vals if not (v == "" or v is None)]))
        elif name == "COUNTUNIQUE":
            res = float(len(set(_fkey(v) for v in vals if not (v == "" or v is None))))
        elif name == "MEDIAN":
            if not nums:
                raise FormulaError("#NUM!", "no numbers")
            s = sorted(nums)
            m = len(s) // 2
            res = s[m] if len(s) % 2 else (s[m - 1] + s[m]) / 2.0
        elif name == "STDEV":
            if len(nums) < 2:
                raise FormulaError("#DIV/0!", "need 2+ numbers")
            mean = sum(nums) / len(nums)
            res = math.sqrt(sum((x - mean) ** 2 for x in nums) / (len(nums) - 1))
        elif name == "PRODUCT":
            res = 1.0
            for x in nums:
                res *= x
        else:
            raise FormulaError("#NAME?", name)
        self.cache[ck] = res
        return res

    def _criteria_func(self, name, args, row, node):
        simple = name in ("COUNTIF", "SUMIF", "AVERAGEIF")
        if name in ("COUNTIF", "COUNTIFS"):
            sum_arg, pairs = None, args
        else:
            if not args:
                raise FormulaError("#SYNTAX!", name + " needs arguments")
            if simple:
                # SUMIF(range, criteria, sum_range)  -> sum_range defaults to range
                sum_arg, pairs = (args[2] if len(args) > 2 else args[0]), args[:2]
            else:
                sum_arg, pairs = args[0], args[1:]
        if len(pairs) < 2 or len(pairs) % 2:
            raise FormulaError("#SYNTAX!", name + " needs range, criteria pairs")
        lk = ("lists", id(node))
        if lk not in self.cache:
            self.cache[lk] = ([self._values(pairs[i], row) for i in range(0, len(pairs), 2)],
                              self._values(sum_arg, row) if sum_arg is not None else None)
        ranges, sums = self.cache[lk]
        crits = [self._eval(pairs[i], row) for i in range(1, len(pairs), 2)]
        n = len(ranges[0])
        if len(pairs) == 2:                       # single criterion: fast equality path
            op, operand = _fcrit_parts(crits[0])
            if op == "=" and not (isinstance(operand, str) and ("*" in operand or "?" in operand)):
                fk = ("fast", id(node))
                if fk not in self.cache:
                    cnt, tot = {}, {}
                    for i in range(n):
                        key = _fkey(ranges[0][i])
                        cnt[key] = cnt.get(key, 0) + 1
                        if sums is not None and isinstance(sums[i], (int, float)) and not isinstance(sums[i], bool):
                            tot[key] = tot.get(key, 0.0) + float(sums[i])
                    self.cache[fk] = (cnt, tot)
                cnt, tot = self.cache[fk]
                key = ("n", operand) if isinstance(operand, float) else ("s", operand)
                c = cnt.get(key, 0)
                if name.startswith("COUNTIF"):
                    return float(c)
                if name.startswith("SUMIF"):
                    return tot.get(key, 0.0)
                if c == 0 or key not in tot:
                    raise FormulaError("#DIV/0!", "no matching numbers")
                return tot[key] / self._numcount(sums, ranges[0], key)
        hit = []
        for i in range(n):
            ok = True
            for r_i in range(len(ranges)):
                if not _fmatch_crit(ranges[r_i][i], crits[r_i]):
                    ok = False
                    break
            if ok:
                hit.append(i)
        if name.startswith("COUNTIF"):
            return float(len(hit))
        nums = [float(sums[i]) for i in hit if isinstance(sums[i], (int, float)) and not isinstance(sums[i], bool)]
        if name.startswith("SUMIF"):
            return sum(nums)
        if not nums:
            raise FormulaError("#DIV/0!", "no matching numbers")
        return sum(nums) / len(nums)

    def _numcount(self, sums, rng, key):
        return float(len([1 for i in range(len(rng)) if _fkey(rng[i]) == key
                          and isinstance(sums[i], (int, float)) and not isinstance(sums[i], bool)])) or 1.0

    def _call(self, node, row):
        name, args = node[1], node[2]
        if name == "IF":
            if len(args) < 2:
                raise FormulaError("#SYNTAX!", "IF(test, then, else)")
            c = self._eval(args[0], row)
            truth = bool(_fnum(c)) if not isinstance(c, str) else (c.strip().lower() in ("true", "1"))
            if truth:
                return self._eval(args[1], row)
            return self._eval(args[2], row) if len(args) > 2 else False
        if name == "IFERROR":
            try:
                v = self._eval(args[0], row)
                if isinstance(v, str) and v.startswith("#"):
                    raise FormulaError(v)
                return v
            except (FormulaError, ZeroDivisionError):
                return self._eval(args[1], row) if len(args) > 1 else ""
        if name in _AGG_FUNCS:
            return self._aggregate(name, args, row, node)
        if name in _CRIT_FUNCS:
            return self._criteria_func(name, args, row, node)
        v = [self._eval(a, row) for a in args]
        return _fscalar(name, v, row, self)

def _fargs(name, v, lo, hi=None):
    hi = lo if hi is None else hi
    if len(v) < lo or len(v) > hi:
        raise FormulaError("#SYNTAX!", "%s expects %s argument(s)" % (name, lo if lo == hi else "%d-%d" % (lo, hi)))

def _fscalar(name, v, row, eng):
    if name == "AND":
        return all(bool(_fnum(x)) if not isinstance(x, str) else x.lower() == "true" for x in v)
    if name == "OR":
        return any(bool(_fnum(x)) if not isinstance(x, str) else x.lower() == "true" for x in v)
    if name == "NOT":
        _fargs(name, v, 1)
        return not bool(_fnum(v[0]))
    if name == "TRUE":
        return True
    if name == "FALSE":
        return False
    if name in ("ROUND", "ROUNDUP", "ROUNDDOWN"):
        _fargs(name, v, 1, 2)
        return _fround(_fnum(v[0]), _fnum(v[1]) if len(v) > 1 else 0, {"ROUND": "n", "ROUNDUP": "up", "ROUNDDOWN": "down"}[name])
    if name == "ABS":
        _fargs(name, v, 1)
        return abs(_fnum(v[0]))
    if name == "SQRT":
        _fargs(name, v, 1)
        x = _fnum(v[0])
        if x < 0:
            raise FormulaError("#NUM!")
        return math.sqrt(x)
    if name == "POWER":
        _fargs(name, v, 2)
        return eng._binary("^", v[0], v[1])
    if name == "MOD":
        _fargs(name, v, 2)
        y = _fnum(v[1])
        if y == 0:
            raise FormulaError("#DIV/0!")
        x = _fnum(v[0])
        return x - y * math.floor(x / y)
    if name == "INT":
        _fargs(name, v, 1)
        return float(math.floor(_fnum(v[0])))
    if name == "LEN":
        _fargs(name, v, 1)
        return float(len(_ftext(v[0])))
    if name == "UPPER":
        _fargs(name, v, 1)
        return _ftext(v[0]).upper()
    if name == "LOWER":
        _fargs(name, v, 1)
        return _ftext(v[0]).lower()
    if name == "PROPER":
        _fargs(name, v, 1)
        return _ftext(v[0]).title()
    if name == "TRIM":
        _fargs(name, v, 1)
        return " ".join(_ftext(v[0]).split())
    if name == "LEFT":
        _fargs(name, v, 1, 2)
        return _ftext(v[0])[:int(_fnum(v[1])) if len(v) > 1 else 1]
    if name == "RIGHT":
        _fargs(name, v, 1, 2)
        n = int(_fnum(v[1])) if len(v) > 1 else 1
        return _ftext(v[0])[-n:] if n > 0 else ""
    if name == "MID":
        _fargs(name, v, 3)
        st = max(1, int(_fnum(v[1])))
        return _ftext(v[0])[st - 1: st - 1 + max(0, int(_fnum(v[2])))]
    if name in ("CONCAT", "CONCATENATE"):
        return "".join(_ftext(x) for x in v)
    if name == "TEXTJOIN":
        if not v:
            raise FormulaError("#SYNTAX!", "TEXTJOIN(separator, a, b, ...)")
        return _ftext(v[0]).join(_ftext(x) for x in v[1:] if _ftext(x) != "")
    if name == "CONTAINS":
        _fargs(name, v, 2)
        return _ftext(v[1]).lower() in _ftext(v[0]).lower()
    if name == "STARTSWITH":
        _fargs(name, v, 2)
        return _ftext(v[0]).lower().startswith(_ftext(v[1]).lower())
    if name == "ENDSWITH":
        _fargs(name, v, 2)
        return _ftext(v[0]).lower().endswith(_ftext(v[1]).lower())
    if name == "SUBSTITUTE":
        _fargs(name, v, 3)
        return _ftext(v[0]).replace(_ftext(v[1]), _ftext(v[2]))
    if name in ("FIND", "SEARCH"):
        _fargs(name, v, 2)
        return float(_ftext(v[1]).lower().find(_ftext(v[0]).lower()) + 1)
    if name == "VALUE":
        _fargs(name, v, 1)
        return _fnum(v[0])
    if name == "ISBLANK":
        _fargs(name, v, 1)
        return v[0] == "" or v[0] is None
    if name == "ISNUMBER":
        _fargs(name, v, 1)
        return isinstance(v[0], (int, float)) and not isinstance(v[0], bool)
    if name == "ISTEXT":
        _fargs(name, v, 1)
        return isinstance(v[0], str) and v[0] != ""
    if name == "TEXT":
        _fargs(name, v, 2)
        return _ftextfmt(v[0], v[1])
    if name == "ROW":
        if row is None:
            raise FormulaError("#VALUE!", "ROW() needs a row")
        c = _fcoerce(row[0] if row else "")
        return c if isinstance(c, (int, float)) else 0.0
    if name in ("MIN", "MAX", "SUM"):
        nums = [_fnum(x) for x in v]
        return (min(nums) if name == "MIN" else max(nums) if name == "MAX" else sum(nums)) if nums else 0.0
    raise FormulaError("#NAME?", name + "()")

FORMULA_FUNCTION_HELP = [
    ("IF(test, then, else)", "=IF([Level]=\"L1\",\"Ground\",\"Upper\")"),
    ("IFERROR(x, fallback)", "=IFERROR([A]/[B],0)"),
    ("AND / OR / NOT", "=IF(AND([A]>5,[B]<3),1,0)"),
    ("SUM / AVG / MIN / MAX / MEDIAN / STDEV", "=SUM([Area])   =AVG([Width])"),
    ("COUNT / COUNTA / COUNTUNIQUE", "=COUNTUNIQUE([Type])"),
    ("COUNTIF(col, crit)", "=COUNTIF([Category],\"Walls\")   crit: \">5\"  \"<>x\"  \"*brick*\""),
    ("SUMIF(col, crit, sum_col)", "=SUMIF([Level],\"L1\",[Area])"),
    ("COUNTIFS / SUMIFS / AVERAGEIFS", "=SUMIFS([Area],[Level],\"L1\",[Type],\"*Brick*\")"),
    ("ROUND(x, n)  ABS  SQRT  POWER  MOD  INT", "=ROUND([Width]/1000,2)"),
    ("LEFT / RIGHT / MID / LEN / TRIM", "=LEFT([Mark],3)"),
    ("UPPER / LOWER / PROPER", "=UPPER([Name])"),
    ("CONCAT / TEXTJOIN(sep, ...)", "=TEXTJOIN(\"-\",[Level],[Mark])"),
    ("CONTAINS / STARTSWITH / ENDSWITH", "=IF(CONTAINS([Type],\"Fire\"),\"FR\",\"\")"),
    ("SUBSTITUTE(text, old, new)  FIND(sub, text)", "=SUBSTITUTE([Mark],\" \",\"\")"),
    ("VALUE / ISBLANK / ISNUMBER / TEXT(x,\"0.00\")", "=TEXT([Area],\"0.00\")"),
    ("&  (join text)   + - * / ^", "=[Level] & \"-\" & [Mark]"),
    ("ROW()", "serial number of the row"),
    ("NOTE", "Inside SUM / AVG / MIN / MAX / COUNT ... a [Column] means the WHOLE column. For a per-row compare use IF([A]>[B],[A],[B])."),
]

# ----------------------------------------------------
# FILTER CONDITIONS (Data Summary)
# ----------------------------------------------------
FILTER_OPERATORS = ["equals", "does not equal", "contains", "does not contain", "begins with", "ends with",
                    "greater than", "greater or equal", "less than", "less or equal", "between",
                    "is blank", "is not blank", "in list (a, b, c)", "matches regex",
                    "is duplicated value", "is unique value"]

def _fnumtext(s):
    pn = _parse_number_unit(s)
    return pn[0] if pn is not None else None

def condition_match(value, op, arg1, arg2="", match_case=False, counts=None):
    """value = cell text. counts = {lower-case value: how often it occurs in the column} (duplicate / unique tests)."""
    v = "" if value is None else str(value).strip()
    a = "" if arg1 is None else str(arg1).strip()
    b = "" if arg2 is None else str(arg2).strip()
    vc, ac, bc = (v, a, b) if match_case else (v.lower(), a.lower(), b.lower())
    if op == "is blank":
        return v == ""
    if op == "is not blank":
        return v != ""
    if op in ("is duplicated value", "is unique value"):
        n = (counts or {}).get(v.lower(), 0) if v != "" else 0
        return (n > 1) if op == "is duplicated value" else (n == 1)
    if op in ("equals", "does not equal"):
        nv, na = _fnumtext(v), _fnumtext(a)
        hit = (nv == na) if (nv is not None and na is not None) else (vc == ac)
        return hit if op == "equals" else not hit
    if op == "contains":
        return ac in vc
    if op == "does not contain":
        return ac not in vc
    if op == "begins with":
        return vc.startswith(ac)
    if op == "ends with":
        return vc.endswith(ac)
    if op in ("greater than", "greater or equal", "less than", "less or equal"):
        nv, na = _fnumtext(v), _fnumtext(a)
        if nv is not None and na is not None:
            x, y = nv, na
        else:
            x, y = vc, ac
        return {"greater than": x > y, "greater or equal": x >= y, "less than": x < y, "less or equal": x <= y}[op]
    if op == "between":
        nv, na, nb = _fnumtext(v), _fnumtext(a), _fnumtext(b)
        if nv is not None and na is not None and nb is not None:
            return min(na, nb) <= nv <= max(na, nb)
        lo, hi = (ac, bc) if ac <= bc else (bc, ac)
        return lo <= vc <= hi
    if op.startswith("in list"):
        items = [t.strip() for t in re.split(r'[,;\n]+', a) if t.strip() != ""]
        return any(((t == v) if match_case else (t.lower() == vc)) for t in items)
    if op == "matches regex":
        try:
            return re.search(a, v, 0 if match_case else re.IGNORECASE) is not None
        except Exception:
            return False
    return False

class FormulaEditorForm(Form):
    """Add / edit one formula. is_main=True -> formula column for the main grid; False -> Data Summary formula."""
    def __init__(self, headers, rows, name="", expr="", is_main=True, mode="column", target="",
                 editable_cols=None, taken_names=None, title="Formula"):
        self.Text = title
        self.Size = Size(800, 700)
        self.StartPosition = FormStartPosition.CenterParent
        self.FormBorderStyle = System.Windows.Forms.FormBorderStyle.Sizable
        self.MinimumSize = Size(700, 620)
        self.headers = list(headers)
        self.rows = rows
        self.is_main = is_main
        self.taken = set(taken_names or [])
        self.result_name = ""
        self.result_expr = ""
        self.result_mode = "column"
        self.result_target = ""

        Label(Text="Name:", Location=Point(15, 15), Size=Size(60, 20)).Parent = self
        self.txt_name = TextBox(Location=Point(80, 12), Size=Size(320, 22), Text=name)
        self.txt_name.Parent = self
        y = 44
        self.rb_col = None
        self.rb_over = None
        self.cb_target = None
        if is_main:
            self.rb_col = RadioButton(Text="New live formula column (recalculates automatically; not pushed to Revit)",
                                       Location=Point(15, y), Size=Size(600, 22), Checked=(mode != "overwrite"))
            self.rb_col.Parent = self
            self.rb_over = RadioButton(Text="Write the results into this existing editable column (can be pushed to Revit):",
                                        Location=Point(15, y + 24), Size=Size(560, 22), Checked=(mode == "overwrite"))
            self.rb_over.Parent = self
            self.cb_target = ComboBox(Location=Point(580, y + 24), Size=Size(190, 24), DropDownStyle=ComboBoxStyle.DropDownList)
            self.cb_target.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
            for c in (editable_cols or []):
                self.cb_target.Items.Add(c)
            if target and target in (editable_cols or []):
                self.cb_target.SelectedItem = target
            self.cb_target.Parent = self
            y += 56
        Label(Text="Formula  (columns are written [Column Name]; start with =):", Location=Point(15, y), Size=Size(500, 20)).Parent = self
        y += 22
        self.txt_expr = TextBox(Location=Point(15, y), Size=Size(755, 90), Multiline=True, ScrollBars=ScrollBars.Vertical)
        self.txt_expr.Font = Font("Consolas", 10)
        self.txt_expr.Text = expr if expr else "="
        self.txt_expr.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        self.txt_expr.Parent = self
        y += 98
        Label(Text="Insert column:", Location=Point(15, y + 4), Size=Size(85, 20)).Parent = self
        self.cb_cols = ComboBox(Location=Point(105, y), Size=Size(300, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        for h in self.headers:
            self.cb_cols.Items.Add(h)
        if self.cb_cols.Items.Count > 0:
            self.cb_cols.SelectedIndex = 0
        self.cb_cols.Parent = self
        btn_ins = Button(Text="Insert [column]", Location=Point(415, y - 1), Size=Size(120, 27))
        btn_ins.Click += self.OnInsertColumn
        btn_ins.Parent = self
        y += 34
        Label(Text="Functions - double-click one to insert its example:", Location=Point(15, y), Size=Size(500, 20)).Parent = self
        y += 22
        self.lst_funcs = ListBox(Location=Point(15, y), Size=Size(755, 150))
        self.lst_funcs.Font = Font("Consolas", 9)
        self.lst_funcs.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        for fname, example in FORMULA_FUNCTION_HELP:
            self.lst_funcs.Items.Add("{0}    {1}".format(fname.ljust(44), example))
        self.lst_funcs.DoubleClick += self.OnInsertFunction
        self.lst_funcs.Parent = self
        y += 158
        btn_test = Button(Text="Test formula", Location=Point(15, y), Size=Size(130, 30), BackColor=Color.LightSkyBlue)
        btn_test.Click += self.RunTest
        btn_test.Parent = self
        self.txt_preview = TextBox(Location=Point(155, y), Size=Size(615, 70), Multiline=True, ReadOnly=True, ScrollBars=ScrollBars.Vertical)
        self.txt_preview.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        self.txt_preview.Parent = self

        self.btn_ok = Button(Text="OK", Location=Point(590, 625), Size=Size(85, 30), BackColor=Color.LightGreen)
        self.btn_ok.Anchor = AnchorStyles.Bottom | AnchorStyles.Right
        self.btn_ok.Click += self.OnOk
        self.btn_ok.Parent = self
        btn_cancel = Button(Text="Cancel", Location=Point(685, 625), Size=Size(85, 30), DialogResult=DialogResult.Cancel)
        btn_cancel.Anchor = AnchorStyles.Bottom | AnchorStyles.Right
        btn_cancel.Parent = self
        self.CancelButton = btn_cancel

    def OnInsertColumn(self, sender, event):
        if self.cb_cols.SelectedIndex >= 0:
            self.txt_expr.SelectedText = "[" + str(self.cb_cols.SelectedItem).replace("]", "]]") + "]"
            self.txt_expr.Focus()

    def OnInsertFunction(self, sender, event):
        i = self.lst_funcs.SelectedIndex
        if i < 0:
            return
        example = FORMULA_FUNCTION_HELP[i][1]
        if example.startswith("="):
            example = example.split("   ")[0]
            cur = self.txt_expr.Text.strip()
            self.txt_expr.Text = example if cur in ("", "=") else cur + " " + example[1:]
        self.txt_expr.Focus()

    def RunTest(self, sender, event):
        expr = self.txt_expr.Text
        try:
            parse_formula(expr)
        except FormulaError as fe:
            self.txt_preview.Text = str(fe)
            return
        eng = FormulaEngine(self.headers, self.rows)
        lines = []
        if self.is_main:
            for r in self.rows[:6]:
                val, err = eng.compute(expr, r)
                lines.append("Row {0}:  {1}{2}".format(r[0] if r else "?", val, ("    (" + err + ")") if err else ""))
            if not lines:
                lines.append("(no data rows loaded yet)")
        else:
            val, err = eng.compute(expr, None)
            lines.append("Result:  {0}{1}".format(val, ("    (" + err + ")") if err else ""))
        self.txt_preview.Text = "\r\n".join(lines)

    def OnOk(self, sender, event):
        name = self.txt_name.Text.strip()
        expr = self.txt_expr.Text.strip()
        if name == "":
            UI.TaskDialog.Show("Formula", "Please give the formula a name.")
            return
        try:
            node = parse_formula(expr)
        except FormulaError as fe:
            UI.TaskDialog.Show("Formula", "The formula cannot be read:\n" + str(fe))
            return
        eng = FormulaEngine(self.headers, [])
        for ref in formula_refs(node):
            try:
                eng.col_index(ref)
            except FormulaError:
                UI.TaskDialog.Show("Formula", "There is no column named [{0}].".format(ref))
                return
        mode, target = "column", ""
        if self.is_main:
            if self.rb_over.Checked:
                mode = "overwrite"
                if self.cb_target.SelectedIndex < 0:
                    UI.TaskDialog.Show("Formula", "Pick the existing column to write into.")
                    return
                target = str(self.cb_target.SelectedItem)
            elif name in self.taken:
                UI.TaskDialog.Show("Formula", "'{0}' is already the name of another column.".format(name))
                return
        self.result_name = name
        self.result_expr = expr if expr.startswith("=") else "=" + expr
        self.result_mode = mode
        self.result_target = target
        self.DialogResult = DialogResult.OK
        self.Close()

class FormulaManagerForm(Form):
    """List / add / edit / reorder the main-grid formulas (fx)."""
    def __init__(self, parent_form):
        self.Text = "Formulas (fx) - calculated columns"
        self.Size = Size(960, 560)
        self.StartPosition = FormStartPosition.CenterParent
        self.FormBorderStyle = System.Windows.Forms.FormBorderStyle.Sizable
        self.MinimumSize = Size(760, 420)
        self.parent_form = parent_form

        Label(Text=("Formulas become extra read-only columns that recalculate by themselves. They are saved with your settings "
                    "(Save Settings) and come back when you load them."),
              Location=Point(12, 8), Size=Size(920, 34)).Parent = self
        self.grid = DataGridView(Location=Point(12, 46), Size=Size(920, 360))
        self.grid.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        self.grid.ReadOnly = True
        self.grid.AllowUserToAddRows = False
        self.grid.RowHeadersVisible = False
        self.grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        self.grid.MultiSelect = False
        self.grid.BackgroundColor = Color.White
        self.grid.ColumnCount = 4
        for i, h in enumerate(["Name", "Formula", "Output", "Status"]):
            self.grid.Columns[i].Name = h
            self.grid.Columns[i].HeaderText = h
        self.grid.Columns[1].Width = 380
        self.grid.Columns[2].Width = 220
        self.grid.Columns[3].Width = 200
        self.grid.DoubleClick += lambda s, e: self.EditSelected()
        self.Controls.Add(self.grid)

        pb = Panel(Location=Point(12, 414), Size=Size(920, 100))
        pb.Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        self.Controls.Add(pb)
        specs = [("Add formula...", 0, 0, 120, Color.LightGreen, self.AddNew), ("Edit...", 128, 0, 80, None, lambda s, e: self.EditSelected()),
                 ("Delete", 216, 0, 80, Color.LightCoral, self.DeleteSelected), ("Move up", 304, 0, 80, None, lambda s, e: self.Move(-1)),
                 ("Move down", 392, 0, 90, None, lambda s, e: self.Move(1)),
                 ("Recalculate now", 490, 0, 130, Color.LightSkyBlue, self.RecalcNow),
                 ("Write selected into its column", 628, 0, 200, Color.Khaki, self.WriteSelected)]
        for text, x, y, w, col, handler in specs:
            b = Button(Text=text, Location=Point(x, y), Size=Size(w, 30))
            if col is not None:
                b.BackColor = col
            b.Click += handler
            b.Parent = pb
        self.chk_auto = CheckBox(Text="Recalculate automatically when I edit a cell", Location=Point(0, 40), Size=Size(380, 22),
                                  Checked=parent_form.formula_auto)
        self.chk_auto.CheckedChanged += lambda s, e: setattr(self.parent_form, 'formula_auto', self.chk_auto.Checked)
        self.chk_auto.Parent = pb
        bc = Button(Text="Close", Location=Point(830, 66), Size=Size(90, 30))
        bc.Click += lambda s, e: self.Close()
        bc.Parent = pb
        self.Reload()

    def Reload(self):
        self.grid.Rows.Clear()
        for d in self.parent_form.formula_defs:
            status = "ok"
            try:
                parse_formula(d.get('expr', ''))
            except FormulaError as fe:
                status = str(fe)
            if d.get('mode', 'column') == 'overwrite':
                out = "writes into [{0}]".format(d.get('target', ''))
            else:
                out = "live column"
            self.grid.Rows.Add(Array[String]([d.get('name', ''), d.get('expr', ''), out, status]))

    def _selected_index(self):
        if self.grid.SelectedRows.Count == 0:
            return -1
        return self.grid.SelectedRows[0].Index

    def _editor(self, d=None, index=-1):
        p = self.parent_form
        taken = [h for h in p.master_headers if h not in p._injected_formula_cols]
        for i, other in enumerate(p.formula_defs):
            if i != index and other.get('mode', 'column') == 'column':
                taken.append(other.get('name', ''))
        editable = [h for h in p.master_headers if not p.IsHeaderReadOnly(h) and h != "Serial No"]
        dlg = FormulaEditorForm(p.master_headers, p.master_rows, name=(d or {}).get('name', ''), expr=(d or {}).get('expr', '='),
                                is_main=True, mode=(d or {}).get('mode', 'column'), target=(d or {}).get('target', ''),
                                editable_cols=editable, taken_names=taken, title="Formula")
        if dlg.ShowDialog() == DialogResult.OK:
            return {'name': dlg.result_name, 'expr': dlg.result_expr, 'mode': dlg.result_mode, 'target': dlg.result_target}
        return None

    def AddNew(self, sender, event):
        if not self.parent_form.master_headers:
            UI.TaskDialog.Show("Formulas", "Extract data to the grid first.")
            return
        d = self._editor()
        if d is not None:
            self.parent_form.AddFormulaDef(d)
            self.Reload()

    def EditSelected(self):
        i = self._selected_index()
        if i < 0:
            return
        d = self._editor(self.parent_form.formula_defs[i], i)
        if d is not None:
            self.parent_form.ReplaceFormulaDef(i, d)
            self.Reload()

    def DeleteSelected(self, sender, event):
        i = self._selected_index()
        if i < 0:
            return
        if MessageBox.Show("Delete this formula?", "Confirm", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes:
            self.parent_form.RemoveFormulaDef(i)
            self.Reload()

    def Move(self, delta):
        i = self._selected_index()
        if i < 0:
            return
        j = self.parent_form.MoveFormulaDef(i, delta)
        self.Reload()
        if 0 <= j < self.grid.Rows.Count:
            self.grid.Rows[j].Selected = True

    def RecalcNow(self, sender, event):
        self.parent_form.RecalculateFormulas()
        self.parent_form.ApplyFormulaValuesToGrid()

    def WriteSelected(self, sender, event):
        i = self._selected_index()
        if i < 0:
            return
        d = self.parent_form.formula_defs[i]
        if d.get('mode', 'column') != 'overwrite':
            UI.TaskDialog.Show("Formulas", "This formula is a live column - it updates by itself.\nOnly formulas set to 'write into an existing column' need this button.")
            return
        self.parent_form.ApplyOverwriteFormula(d)


def _sort_key(text):
    t = "" if text is None else str(text).strip()
    n = _fnumtext(t) if t != "" else None
    return (0, n, "") if n is not None else (1, 0.0, t.lower())

class DataSummaryForm(Form):
    """Separate window: advanced filtering, per-column statistics, value counts (pivot), the matching rows,
    formulas over the data, and Excel-style stats of the selected cells. Every table can be sorted
    (click a header, or use the Sort bar) and highlighted by rules."""
    SCOPES = ["All rows (current main-grid filters)", "Selected rows", "Selected cells"]
    HL_OPS = FILTER_OPERATORS + ["top N (numbers)", "bottom N (numbers)", "above average", "below average"]
    HL_COLORS = [Color.Yellow, Color.LightGreen, Color.LightSalmon, Color.LightSkyBlue, Color.Plum, Color.Orange]
    KEYS = [None, "cols", "counts", "rows", None, "sel"]       # tab index -> table key

    def __init__(self, parent_form):
        self.Text = "Data Summary"
        self.Size = Size(1200, 790)
        self.StartPosition = FormStartPosition.CenterScreen
        self.FormBorderStyle = System.Windows.Forms.FormBorderStyle.Sizable
        self.MinimumSize = Size(900, 600)
        self.parent_form = parent_form
        self._rows = []
        self._base_rows = []
        self._tables = {}
        self._hl_rules = {}
        self._cond_rows = []
        self._filter_active = False
        self._counts_shown = False
        self._hl_color = self.HL_COLORS[0]
        self._row_hl_color = Color.Yellow
        self._loading = True

        pnl = Panel(Location=Point(10, 8), Size=Size(1165, 34))
        pnl.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        self.Controls.Add(pnl)
        Label(Text="Scope:", Location=Point(0, 8), Size=Size(45, 18)).Parent = pnl
        self.cb_scope = ComboBox(Location=Point(48, 4), Size=Size(250, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        for sname in self.SCOPES:
            self.cb_scope.Items.Add(sname)
        self.cb_scope.SelectedIndex = 0
        self.cb_scope.SelectedIndexChanged += lambda s, e: self.RefreshAll()
        self.cb_scope.Parent = pnl
        btn_refresh = Button(Text="Refresh", Location=Point(308, 3), Size=Size(80, 27), BackColor=Color.LightGreen)
        btn_refresh.Click += lambda s, e: self.RefreshAll()
        btn_refresh.Parent = pnl
        self.chk_live = CheckBox(Text="Live (follow my selection)", Location=Point(398, 6), Size=Size(180, 22), Checked=True)
        self.chk_live.Parent = pnl
        self.lbl_overview = Label(Text="", Location=Point(585, 8), Size=Size(580, 20))
        self.lbl_overview.Font = Font(self.lbl_overview.Font, FontStyle.Bold)
        self.lbl_overview.ForeColor = Color.DarkBlue
        self.lbl_overview.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        self.lbl_overview.Parent = pnl

        self.tabs = System.Windows.Forms.TabControl()
        self.tabs.Location = Point(10, 48)
        self.tabs.Size = Size(1165, 540)
        self.tabs.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        self.Controls.Add(self.tabs)
        tab_filter = System.Windows.Forms.TabPage("Filters")
        tab_cols = System.Windows.Forms.TabPage("Columns")
        tab_counts = System.Windows.Forms.TabPage("Value Counts")
        tab_rows = System.Windows.Forms.TabPage("Rows")
        tab_form = System.Windows.Forms.TabPage("Formulas")
        tab_sel = System.Windows.Forms.TabPage("Selected Cells")
        for t in (tab_filter, tab_cols, tab_counts, tab_rows, tab_form, tab_sel):
            self.tabs.TabPages.Add(t)

        self._build_filter_tab(tab_filter)
        self.grid_cols = self._make_grid(tab_cols, Point(0, 0), tab_cols.ClientSize)
        self._wire_sort("cols", self.grid_cols)
        self._build_counts_tab(tab_counts)
        self._build_rows_tab(tab_rows)
        self._build_formula_tab(tab_form)
        self.grid_sel = self._make_grid(tab_sel, Point(0, 0), tab_sel.ClientSize)
        self._wire_sort("sel", self.grid_sel)

        # ---- bottom bars: sort / highlight / export ----
        pb_sort = Panel(Location=Point(10, 592), Size=Size(1165, 32))
        pb_sort.Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        self.Controls.Add(pb_sort)
        Label(Text="Sort this table by:", Location=Point(0, 8), Size=Size(110, 18)).Parent = pb_sort
        self.cb_sort_col = ComboBox(Location=Point(112, 4), Size=Size(220, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        self.cb_sort_col.Parent = pb_sort
        self.cb_sort_dir = ComboBox(Location=Point(340, 4), Size=Size(150, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        self.cb_sort_dir.Items.Add("Ascending (A-Z, 0-9)")
        self.cb_sort_dir.Items.Add("Descending (Z-A, 9-0)")
        self.cb_sort_dir.SelectedIndex = 0
        self.cb_sort_dir.Parent = pb_sort
        btn_sort = Button(Text="Sort", Location=Point(498, 3), Size=Size(70, 27), BackColor=Color.LightSkyBlue)
        btn_sort.Click += self.OnSortClick
        btn_sort.Parent = pb_sort
        Label(Text="(you can also click a column header)", Location=Point(580, 8), Size=Size(300, 18)).Parent = pb_sort

        pb_hl = Panel(Location=Point(10, 626), Size=Size(1165, 32))
        pb_hl.Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        self.Controls.Add(pb_hl)
        Label(Text="Highlight:", Location=Point(0, 8), Size=Size(62, 18)).Parent = pb_hl
        self.cb_hl_col = ComboBox(Location=Point(64, 4), Size=Size(190, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        self.cb_hl_col.Parent = pb_hl
        self.cb_hl_op = ComboBox(Location=Point(260, 4), Size=Size(170, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        for o in self.HL_OPS:
            self.cb_hl_op.Items.Add(o)
        self.cb_hl_op.SelectedIndex = self.HL_OPS.index("greater than")
        self.cb_hl_op.Parent = pb_hl
        self.txt_hl_a = TextBox(Location=Point(436, 5), Size=Size(110, 22))
        self.txt_hl_a.Parent = pb_hl
        self.txt_hl_b = TextBox(Location=Point(552, 5), Size=Size(80, 22))
        self.txt_hl_b.Parent = pb_hl
        self.btn_hl_color = Button(Text="Colour", Location=Point(640, 3), Size=Size(70, 27), BackColor=self._hl_color)
        self.btn_hl_color.Click += self.OnPickHighlightColor
        self.btn_hl_color.Parent = pb_hl
        self.chk_hl_row = CheckBox(Text="whole row", Location=Point(716, 6), Size=Size(85, 22))
        self.chk_hl_row.Parent = pb_hl
        b_add = Button(Text="Add rule", Location=Point(806, 3), Size=Size(75, 27), BackColor=Color.LightGreen)
        b_add.Click += self.OnAddHighlightRule
        b_add.Parent = pb_hl
        b_clr = Button(Text="Clear rules", Location=Point(886, 3), Size=Size(85, 27))
        b_clr.Click += self.OnClearHighlightRules
        b_clr.Parent = pb_hl
        self.lbl_hl_rules = Label(Text="", Location=Point(980, 8), Size=Size(185, 18))
        self.lbl_hl_rules.ForeColor = Color.DimGray
        self.lbl_hl_rules.Parent = pb_hl

        pb_exp = Panel(Location=Point(10, 662), Size=Size(1165, 36))
        pb_exp.Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        self.Controls.Add(pb_exp)
        b1 = Button(Text="Export tab (xlsx / csv)...", Location=Point(0, 3), Size=Size(190, 30))
        b1.Click += self.ExportCurrent
        b1.Parent = pb_exp
        b2 = Button(Text="Copy tab", Location=Point(200, 3), Size=Size(110, 30))
        b2.Click += self.CopyCurrent
        b2.Parent = pb_exp
        b3 = Button(Text="Close", Location=Point(1075, 3), Size=Size(90, 30))
        b3.Anchor = AnchorStyles.Top | AnchorStyles.Right
        b3.Click += lambda s, e: self.Close()
        b3.Parent = pb_exp

        self.tabs.SelectedIndexChanged += self.OnTabChanged
        self.FormClosed += self.OnSummaryClosed
        self._load_saved_filter()
        self._loading = False
        self.RefreshAll()

    # ------------------------------------------------------------------ building blocks
    def _make_grid(self, tab, loc, size):
        g = DataGridView()
        g.Location = loc
        g.Size = size
        g.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        g.ReadOnly = True
        g.AllowUserToAddRows = False
        g.AllowUserToDeleteRows = False
        g.RowHeadersVisible = False
        g.BackgroundColor = Color.White
        tab.Controls.Add(g)
        return g

    def _wire_sort(self, key, grid):
        grid.ColumnHeaderMouseClick += (lambda s, e, k=key: self.OnHeaderClick(k, e.ColumnIndex))

    def _build_counts_tab(self, tab):
        cw = tab.ClientSize.Width
        ch = tab.ClientSize.Height
        pv = Panel(Location=Point(0, 0), Size=Size(cw, 38))
        pv.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        tab.Controls.Add(pv)
        headers = list(self.parent_form.master_headers)
        Label(Text="Count by:", Location=Point(4, 11), Size=Size(60, 18)).Parent = pv
        self.cb_by = ComboBox(Location=Point(66, 7), Size=Size(170, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        Label(Text="then by:", Location=Point(244, 11), Size=Size(50, 18)).Parent = pv
        self.cb_then = ComboBox(Location=Point(296, 7), Size=Size(170, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        Label(Text="Sum of:", Location=Point(474, 11), Size=Size(48, 18)).Parent = pv
        self.cb_sum = ComboBox(Location=Point(524, 7), Size=Size(170, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        Label(Text="Show:", Location=Point(702, 11), Size=Size(40, 18)).Parent = pv
        self.cb_top = ComboBox(Location=Point(744, 7), Size=Size(110, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        for t in ("All", "Top 10", "Top 25", "Top 50", "Top 100"):
            self.cb_top.Items.Add(t)
        self.cb_top.SelectedIndex = 0
        self.cb_then.Items.Add("(none)")
        self.cb_sum.Items.Add("(none)")
        for h in headers:
            self.cb_by.Items.Add(h)
            self.cb_then.Items.Add(h)
            self.cb_sum.Items.Add(h)
        if "Category" in headers:
            self.cb_by.SelectedItem = "Category"
        elif self.cb_by.Items.Count > 0:
            self.cb_by.SelectedIndex = min(2, self.cb_by.Items.Count - 1)
        self.cb_then.SelectedIndex = 0
        self.cb_sum.SelectedIndex = 0
        for c in (self.cb_by, self.cb_then, self.cb_sum, self.cb_top):
            c.Parent = pv
        btn_show = Button(Text="Show", Location=Point(862, 5), Size=Size(80, 27), BackColor=Color.LightSkyBlue)
        btn_show.Click += lambda s, e: self.ShowCounts()
        btn_show.Parent = pv
        self.grid_counts = self._make_grid(tab, Point(0, 42), Size(cw, max(100, ch - 42)))
        self._wire_sort("counts", self.grid_counts)

    def _build_rows_tab(self, tab):
        cw = tab.ClientSize.Width
        ch = tab.ClientSize.Height
        pv = Panel(Location=Point(0, 0), Size=Size(cw, 34))
        pv.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        tab.Controls.Add(pv)
        Label(Text="Show the first:", Location=Point(4, 9), Size=Size(90, 18)).Parent = pv
        self.cb_rows_limit = ComboBox(Location=Point(96, 5), Size=Size(100, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        for t in ("500", "2000", "10000"):
            self.cb_rows_limit.Items.Add(t)
        self.cb_rows_limit.SelectedIndex = 1
        self.cb_rows_limit.SelectedIndexChanged += lambda s, e: self._refill_rows_tab()
        self.cb_rows_limit.Parent = pv
        self.lbl_rows_info = Label(Text="", Location=Point(210, 9), Size=Size(700, 18))
        self.lbl_rows_info.ForeColor = Color.DimGray
        self.lbl_rows_info.Parent = pv
        self.grid_rows = self._make_grid(tab, Point(0, 38), Size(cw, max(100, ch - 38)))
        self._wire_sort("rows", self.grid_rows)

    def _build_formula_tab(self, tab):
        cw = tab.ClientSize.Width
        ch = tab.ClientSize.Height
        pv = Panel(Location=Point(0, 0), Size=Size(cw, 38))
        pv.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        tab.Controls.Add(pv)
        for text, x, w, handler, col in (("Add formula...", 4, 120, self.OnAddSummaryFormula, Color.LightGreen),
                                         ("Edit...", 130, 80, self.OnEditSummaryFormula, None),
                                         ("Delete", 216, 80, self.OnDeleteSummaryFormula, Color.LightCoral),
                                         ("Recalculate", 302, 100, lambda s, e: self.FillFormulas(), Color.LightSkyBlue)):
            b = Button(Text=text, Location=Point(x, 5), Size=Size(w, 27))
            if col is not None:
                b.BackColor = col
            b.Click += handler
            b.Parent = pv
        Label(Text="Formulas run over the rows in the current scope + filter, e.g.  =SUM([Area])   =AVG([Width])   =COUNTIF([Category],\"Walls\")",
              Location=Point(415, 11), Size=Size(740, 18)).Parent = pv
        self.grid_formulas = self._make_grid(tab, Point(0, 42), Size(cw, max(100, ch - 42)))
        self.grid_formulas.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        self.grid_formulas.MultiSelect = False
        self.grid_formulas.DoubleClick += self.OnEditSummaryFormula

    def _build_filter_tab(self, tab):
        cw = tab.ClientSize.Width
        self.rb_all = RadioButton(Text="Match ALL conditions (AND)", Location=Point(10, 10), Size=Size(210, 22), Checked=True)
        self.rb_any = RadioButton(Text="Match ANY condition (OR)", Location=Point(225, 10), Size=Size(200, 22))
        self.chk_case = CheckBox(Text="Match case", Location=Point(430, 10), Size=Size(100, 22))
        Label(Text="Quick text in any column:", Location=Point(545, 13), Size=Size(150, 18)).Parent = tab
        self.txt_quick = TextBox(Location=Point(698, 10), Size=Size(220, 22))
        for c in (self.rb_all, self.rb_any, self.chk_case, self.txt_quick):
            c.Parent = tab
        self.pnl_conds = Panel(Location=Point(8, 42), Size=Size(cw - 20, 220))
        self.pnl_conds.AutoScroll = True
        self.pnl_conds.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle
        self.pnl_conds.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        tab.Controls.Add(self.pnl_conds)
        y = 270
        for text, x, w, handler, col in (("+ Add condition", 8, 130, lambda s, e: self.AddCondRow(), Color.LightGreen),
                                         ("Apply filter", 146, 110, self.OnApplyFilter, Color.LightSkyBlue),
                                         ("Clear filter", 264, 100, self.OnClearFilter, None)):
            b = Button(Text=text, Location=Point(x, y), Size=Size(w, 30))
            if col is not None:
                b.BackColor = col
            b.Click += handler
            b.Parent = tab
        self.lbl_filter_status = Label(Text="No filter applied.", Location=Point(380, y + 6), Size=Size(740, 20))
        self.lbl_filter_status.Font = Font(self.lbl_filter_status.Font, FontStyle.Bold)
        self.lbl_filter_status.ForeColor = Color.DarkGreen
        self.lbl_filter_status.Parent = tab
        grp = GroupBox(Text="Use the matching rows in the main grid", Location=Point(8, 316), Size=Size(cw - 20, 86))
        grp.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        tab.Controls.Add(grp)
        for text, x, w, handler in (("Show only these rows", 12, 160, self.OnMainFilter), ("Remove that filter", 180, 140, self.OnMainFilterOff),
                                    ("Select them", 328, 110, self.OnMainSelect), ("Highlight them", 446, 120, self.OnMainHighlight),
                                    ("Clear highlights", 696, 120, lambda s, e: self.parent_form.ClearRowHighlights())):
            b = Button(Text=text, Location=Point(x, 24), Size=Size(w, 30))
            b.Click += handler
            b.Parent = grp
        self.btn_row_color = Button(Text="Colour...", Location=Point(574, 24), Size=Size(112, 30), BackColor=self._row_hl_color)
        self.btn_row_color.Click += self.OnPickRowColor
        self.btn_row_color.Parent = grp
        Label(Text="Tip: the filter also drives the Columns, Value Counts, Rows and Formulas tabs.", Location=Point(12, 60),
              Size=Size(700, 18)).Parent = grp

    # ------------------------------------------------------------------ filter handling
    def AddCondRow(self, col=None, op=None, a="", b=""):
        headers = ["(any column)"] + list(self.parent_form.master_headers)
        y = len(self._cond_rows) * 30 + 4
        cb_col = ComboBox(Location=Point(4, y), Size=Size(230, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        for h in headers:
            cb_col.Items.Add(h)
        cb_col.SelectedIndex = headers.index(col) if col in headers else 0
        cb_op = ComboBox(Location=Point(242, y), Size=Size(190, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        for o in FILTER_OPERATORS:
            cb_op.Items.Add(o)
        cb_op.SelectedIndex = FILTER_OPERATORS.index(op) if op in FILTER_OPERATORS else 2
        txt_a = TextBox(Location=Point(440, y + 1), Size=Size(230, 22), Text=a)
        txt_b = TextBox(Location=Point(678, y + 1), Size=Size(170, 22), Text=b)
        btn_x = Button(Text="X", Location=Point(856, y - 1), Size=Size(28, 26), BackColor=Color.LightCoral)
        row = {'col': cb_col, 'op': cb_op, 'a': txt_a, 'b': txt_b, 'x': btn_x}
        for c in (cb_col, cb_op, txt_a, txt_b, btn_x):
            c.Parent = self.pnl_conds
        cb_op.SelectedIndexChanged += (lambda s, e, r=row: self._cond_op_changed(r))
        btn_x.Click += (lambda s, e, r=row: self._remove_cond_row(r))
        self._cond_rows.append(row)
        self._cond_op_changed(row)

    def _cond_op_changed(self, row):
        op = str(row['op'].SelectedItem)
        row['b'].Enabled = (op == "between")
        row['a'].Enabled = op not in ("is blank", "is not blank", "is duplicated value", "is unique value")

    def _remove_cond_row(self, row):
        if row in self._cond_rows:
            for c in (row['col'], row['op'], row['a'], row['b'], row['x']):
                self.pnl_conds.Controls.Remove(c)
            self._cond_rows.remove(row)
            for i, r in enumerate(self._cond_rows):
                y = i * 30 + 4
                r['col'].Top = y
                r['op'].Top = y
                r['a'].Top = y + 1
                r['b'].Top = y + 1
                r['x'].Top = y - 1

    def _collect_filter(self):
        conds = []
        for r in self._cond_rows:
            conds.append({'col': str(r['col'].SelectedItem), 'op': str(r['op'].SelectedItem), 'a': r['a'].Text, 'b': r['b'].Text})
        return {'logic': 'ANY' if self.rb_any.Checked else 'ALL', 'match_case': self.chk_case.Checked,
                'text': self.txt_quick.Text, 'conditions': conds}

    def _load_saved_filter(self):
        st = getattr(self.parent_form, 'summary_filter', None) or {}
        try:
            self.rb_any.Checked = (st.get('logic') == 'ANY')
            self.rb_all.Checked = not self.rb_any.Checked
            self.chk_case.Checked = bool(st.get('match_case', False))
            self.txt_quick.Text = st.get('text', '')
            for c in st.get('conditions', []):
                self.AddCondRow(c.get('col'), c.get('op'), c.get('a', ''), c.get('b', ''))
        except Exception:
            pass
        if not self._cond_rows:
            self.AddCondRow()

    def FilterRows(self, rows):
        spec = self._collect_filter()
        headers = self.parent_form.master_headers
        case = spec['match_case']
        quick = spec['text'].strip()
        compiled = []
        for c in spec['conditions']:
            op = c['op']
            if c['a'].strip() == "" and c['b'].strip() == "" and op not in ("is blank", "is not blank", "is duplicated value", "is unique value"):
                continue
            ci = None
            if c['col'] != "(any column)":
                if c['col'] not in headers:
                    continue
                ci = headers.index(c['col'])
            counts = None
            if op in ("is duplicated value", "is unique value"):
                counts = {}
                cols = [ci] if ci is not None else list(range(len(headers)))
                for r in rows:
                    for k in cols:
                        v = str(r[k]).strip().lower() if k < len(r) and r[k] is not None else ""
                        if v != "":
                            counts[v] = counts.get(v, 0) + 1
            compiled.append((ci, op, c['a'], c['b'], counts))
        if not compiled and quick == "":
            return list(rows)
        negative = ("does not equal", "does not contain")
        any_logic = (spec['logic'] == 'ANY')
        ql = quick if case else quick.lower()
        out = []
        for r in rows:
            flags = []
            for ci, op, a, b, counts in compiled:
                if ci is not None:
                    flags.append(condition_match(r[ci] if ci < len(r) else "", op, a, b, case, counts))
                else:
                    hits = [condition_match(v, op, a, b, case, counts) for v in r]
                    flags.append(all(hits) if op in negative else any(hits))
            if flags:
                ok = any(flags) if any_logic else all(flags)
            else:
                ok = True
            if ok and quick != "":
                ok = any(ql in (str(v) if case else str(v).lower()) for v in r if v is not None)
            if ok:
                out.append(r)
        return out

    def OnApplyFilter(self, sender, event):
        self._filter_active = True
        self.parent_form.summary_filter = self._collect_filter()
        self.RefreshAll()

    def OnClearFilter(self, sender, event):
        for r in list(self._cond_rows):
            self._remove_cond_row(r)
        self.AddCondRow()
        self.txt_quick.Text = ""
        self._filter_active = False
        self.parent_form.summary_filter = {}
        self.RefreshAll()

    def _serials_now(self):
        return set(str(r[0]) for r in self._rows if len(r) > 0)

    def OnMainFilter(self, sender, event):
        if not self._filter_active:
            UI.TaskDialog.Show("Data Summary", "Click 'Apply filter' first.")
            return
        self.parent_form.ApplySerialFilter(self._serials_now())

    def OnMainFilterOff(self, sender, event):
        self.parent_form.ClearSerialFilter()

    def OnMainSelect(self, sender, event):
        self.parent_form.SelectRowsBySerial(self._serials_now())

    def OnMainHighlight(self, sender, event):
        self.parent_form.HighlightRowsBySerial(self._serials_now(), self._row_hl_color)

    def OnPickRowColor(self, sender, event):
        dlg = ColorDialog()
        dlg.Color = self._row_hl_color
        if dlg.ShowDialog() == DialogResult.OK:
            self._row_hl_color = dlg.Color
            self.btn_row_color.BackColor = dlg.Color

    # ------------------------------------------------------------------ plumbing
    def OnSummaryClosed(self, sender, event):
        try:
            if self.parent_form._summary_form is self:
                self.parent_form._summary_form = None
        except Exception:
            pass

    def MarkStale(self):
        t = self.lbl_overview.Text
        if t and "click Refresh" not in t:
            self.lbl_overview.Text = t + "   <- data changed, click Refresh"

    def OnParentSelectionChanged(self):
        if not self.chk_live.Checked or self._loading:
            return
        if self.cb_scope.SelectedIndex == 0:
            self.FillSelection()
        else:
            self.RefreshAll()

    def _current_key(self):
        i = self.tabs.SelectedIndex
        return self.KEYS[i] if 0 <= i < len(self.KEYS) else None

    def OnTabChanged(self, sender, event):
        self._sync_bars()

    def _sync_bars(self):
        key = self._current_key()
        t = self._tables.get(key) if key else None
        for cb in (self.cb_sort_col, self.cb_hl_col):
            cb.Items.Clear()
        if t is None:
            return
        for h in t['headers']:
            self.cb_sort_col.Items.Add(h)
            self.cb_hl_col.Items.Add(h)
        if self.cb_sort_col.Items.Count > 0:
            st = t.get('sort')
            self.cb_sort_col.SelectedIndex = st[0] if st and st[0] < self.cb_sort_col.Items.Count else 0
            self.cb_sort_dir.SelectedIndex = 0 if (not st or st[1]) else 1
            self.cb_hl_col.SelectedIndex = 0
        rules = self._hl_rules.get(key, [])
        self.lbl_hl_rules.Text = "{0} rule(s) on this table".format(len(rules)) if rules else ""

    # ------------------------------------------------------------------ tables (fill / sort / highlight)
    def _fill(self, key, grid, headers, rows, pinned=0, limit=None):
        t = self._tables.get(key)
        if t is None:
            t = {}
            self._tables[key] = t
        sort = t.get('sort')
        if sort and sort[0] >= len(headers):
            sort = None
        t.update(grid=grid, headers=list(headers), rows=rows, pinned=pinned, limit=limit, sort=sort)
        self._render(key)

    def _ordered(self, t):
        rows = t['rows']
        st = t.get('sort')
        if not st:
            return rows
        ci, asc = st
        pinned = t['pinned']
        body = rows[:len(rows) - pinned] if pinned else list(rows)
        tail = rows[len(rows) - pinned:] if pinned else []
        blanks = [r for r in body if str(r[ci]).strip() == ""]
        data = [r for r in body if str(r[ci]).strip() != ""]
        data.sort(key=lambda r: _sort_key(r[ci]), reverse=not asc)
        return data + blanks + tail

    def _render(self, key):
        t = self._tables[key]
        grid = t['grid']
        headers = t['headers']
        ordered = self._ordered(t)
        t['ordered'] = ordered
        shown = ordered if not t['limit'] else ordered[:t['limit']]
        t['shown'] = shown
        grid.Columns.Clear()
        grid.Rows.Clear()
        grid.ColumnCount = len(headers)
        st = t.get('sort')
        for i, h in enumerate(headers):
            grid.Columns[i].Name = h
            arrow = ""
            if st and st[0] == i:
                arrow = u"  \u25b2" if st[1] else u"  \u25bc"
            grid.Columns[i].HeaderText = h + arrow
            grid.Columns[i].SortMode = DataGridViewColumnSortMode.NotSortable
        for r in shown:
            grid.Rows.Add(Array[String]([("" if v is None else str(v)) for v in r]))
        try:
            grid.AutoResizeColumns()
        except Exception:
            pass
        self._apply_highlights(key)
        if key == self._current_key():
            self._sync_bars()

    def OnHeaderClick(self, key, ci):
        t = self._tables.get(key)
        if t is None or ci < 0 or ci >= len(t['headers']):
            return
        st = t.get('sort')
        t['sort'] = (ci, (not st[1]) if (st and st[0] == ci) else True)
        self._render(key)

    def OnSortClick(self, sender, event):
        key = self._current_key()
        t = self._tables.get(key) if key else None
        if t is None or self.cb_sort_col.SelectedIndex < 0:
            return
        t['sort'] = (self.cb_sort_col.SelectedIndex, self.cb_sort_dir.SelectedIndex == 0)
        self._render(key)

    def OnPickHighlightColor(self, sender, event):
        dlg = ColorDialog()
        dlg.Color = self._hl_color
        if dlg.ShowDialog() == DialogResult.OK:
            self._hl_color = dlg.Color
            self.btn_hl_color.BackColor = dlg.Color

    def OnAddHighlightRule(self, sender, event):
        key = self._current_key()
        if key is None or self.cb_hl_col.SelectedIndex < 0 or self.cb_hl_op.SelectedIndex < 0:
            return
        rule = {'col': str(self.cb_hl_col.SelectedItem), 'op': str(self.cb_hl_op.SelectedItem), 'a': self.txt_hl_a.Text,
                'b': self.txt_hl_b.Text, 'color': self._hl_color, 'row': self.chk_hl_row.Checked}
        self._hl_rules.setdefault(key, []).append(rule)
        i = len(self._hl_rules[key])
        self._hl_color = self.HL_COLORS[i % len(self.HL_COLORS)]
        self.btn_hl_color.BackColor = self._hl_color
        self._apply_highlights(key)
        self._sync_bars()

    def OnClearHighlightRules(self, sender, event):
        key = self._current_key()
        if key is None:
            return
        self._hl_rules[key] = []
        self._apply_highlights(key)
        self._sync_bars()

    def _rule_hits(self, rule, headers, shown):
        """-> set of row positions (in 'shown') matching the rule"""
        if rule['col'] not in headers:
            return set()
        ci = headers.index(rule['col'])
        vals = [("" if r[ci] is None else str(r[ci])) for r in shown]
        op = rule['op']
        if op in ("top N (numbers)", "bottom N (numbers)", "above average", "below average"):
            nums = [(i, _fnumtext(v)) for i, v in enumerate(vals)]
            nums = [(i, n) for i, n in nums if n is not None]
            if not nums:
                return set()
            if op in ("above average", "below average"):
                mean = sum(n for _, n in nums) / len(nums)
                return set(i for i, n in nums if (n > mean if op == "above average" else n < mean))
            try:
                k = max(1, int(float(rule['a'] or 1)))
            except Exception:
                k = 1
            ordered = sorted(nums, key=lambda x: x[1], reverse=(op == "top N (numbers)"))
            return set(i for i, _ in ordered[:k])
        counts = None
        if op in ("is duplicated value", "is unique value"):
            counts = {}
            for v in vals:
                if v.strip() != "":
                    counts[v.strip().lower()] = counts.get(v.strip().lower(), 0) + 1
        return set(i for i, v in enumerate(vals) if condition_match(v, op, rule['a'], rule['b'], False, counts))

    def _apply_highlights(self, key):
        t = self._tables.get(key)
        if t is None:
            return
        grid = t['grid']
        rules = self._hl_rules.get(key, [])
        if not rules and not t.get('hl_applied'):
            return
        ncols = grid.ColumnCount
        for ri in range(grid.Rows.Count):
            for ci in range(ncols):
                grid.Rows[ri].Cells[ci].Style.BackColor = Color.Empty
        t['hl_applied'] = bool(rules)
        for rule in rules:
            if rule['col'] not in t['headers']:
                continue
            ci = t['headers'].index(rule['col'])
            body = t['shown'][:len(t['shown']) - t['pinned']] if t['pinned'] else t['shown']
            for ri in self._rule_hits(rule, t['headers'], body):
                if ri >= grid.Rows.Count:
                    continue
                if rule.get('row'):
                    for c in range(ncols):
                        grid.Rows[ri].Cells[c].Style.BackColor = rule['color']
                else:
                    grid.Rows[ri].Cells[ci].Style.BackColor = rule['color']

    # ------------------------------------------------------------------ data
    def _row_serial_map(self):
        return dict((str(r[0]), r) for r in self.parent_form.master_rows if len(r) > 0)

    def GetScope(self):
        """-> (rows, col_values or None, label). col_values only set for 'Selected cells'."""
        p = self.parent_form
        mode = self.cb_scope.SelectedIndex
        if mode == 2:
            g = p.grid
            if g.SelectedCells.Count > 300000:
                raise Exception("Too many cells selected for a summary (%d). Select fewer, or use 'All rows'." % g.SelectedCells.Count)
            col_values = {}
            serials = set()
            row_ok = {}
            for c in g.SelectedCells:
                ri = c.RowIndex
                ok = row_ok.get(ri)
                if ok is None:
                    ok = (ri not in p._manual_group_header_rows) and bool(g.Rows[ri].Cells[1].Value)
                    row_ok[ri] = ok
                    if ok:
                        serials.add(str(g.Rows[ri].Cells[0].Value))
                if not ok:
                    continue
                name = g.Columns[c.ColumnIndex].Name.replace(" [Filtered]", "").strip()
                v = c.Value
                col_values.setdefault(name, []).append("" if v is None else str(v))
            sm = self._row_serial_map()
            return [sm[s] for s in serials if s in sm], col_values, "Selected cells"
        if mode == 1:
            sm = self._row_serial_map()
            return [sm[s] for s in p.GetSelectedRowSerials() if s in sm], None, "Selected rows"
        src = p._display_rows if p._display_rows is not None else p.master_rows
        return list(src), None, "All rows (current main-grid filters)"

    def _col_values_from_rows(self, rows):
        headers = self.parent_form.master_headers
        cv = {}
        for i, h in enumerate(headers):
            cv[h] = [("" if (i >= len(r) or r[i] is None) else str(r[i])) for r in rows]
        return cv

    def _numeric_summary(self, values):
        """-> dict(sum,min,max,avg,median,std,unit,n) or None when not numeric / mixed units"""
        non_blank = [v for v in values if v.strip() != ""]
        if not non_blank:
            return None
        parsed = [_parse_number_unit(v) for v in non_blank]
        nums = [x for x in parsed if x is not None]
        if not nums or len(nums) < 0.6 * len(non_blank):
            return None
        units = set(u for _, u in nums if u != "")
        if len(units) > 1:
            return None
        vals = sorted(n for n, _ in nums)
        n = len(vals)
        mean = sum(vals) / n
        med = vals[n // 2] if n % 2 else (vals[n // 2 - 1] + vals[n // 2]) / 2.0
        std = math.sqrt(sum((x - mean) ** 2 for x in vals) / (n - 1)) if n > 1 else 0.0
        return {'sum': sum(vals), 'min': vals[0], 'max': vals[-1], 'avg': mean, 'median': med, 'std': std,
                'unit': (list(units)[0] if units else ""), 'n': n}

    # ------------------------------------------------------------------ refresh
    def RefreshAll(self):
        if self._loading:
            return
        try:
            p = self.parent_form
            rows, col_values, label = self.GetScope()
            total_before = len(rows)
            mode = self.cb_scope.SelectedIndex
            self._base_rows = rows
            filt_note = ""
            if self._filter_active and mode != 2:
                rows = self.FilterRows(rows)
                filt_note = "   |   filter: {0} of {1}".format(len(rows), total_before)
                self.lbl_filter_status.Text = "Filter matches {0} of {1} row(s) in this scope.".format(len(rows), total_before)
            elif not self._filter_active:
                self.lbl_filter_status.Text = "No filter applied."
            else:
                self.lbl_filter_status.Text = "Filters apply to row scopes (not 'Selected cells')."
            self._rows = rows
            if col_values is None:
                col_values = self._col_values_from_rows(rows)

            no_numeric = ("Serial No", "Element ID")
            out = []
            for h in p.master_headers:
                if h not in col_values:
                    continue
                vals = col_values[h]
                non_blank = [v for v in vals if v.strip() != ""]
                counts = {}
                for v in non_blank:
                    counts[v] = counts.get(v, 0) + 1
                top = ""
                if counts:
                    k = max(counts.items(), key=lambda kv: kv[1])
                    top = "%s  (%d)" % (k[0][:40], k[1])
                pct = ("%.1f%%" % (100.0 * len(non_blank) / len(vals))) if vals else ""
                ns = None if h in no_numeric else self._numeric_summary(vals)
                if ns:
                    out.append([h, len(non_blank), len(vals) - len(non_blank), pct, len(counts), top, _fmt_num(ns['sum']),
                                _fmt_num(ns['min']), _fmt_num(ns['max']), _fmt_num(ns['avg']), _fmt_num(ns['median']),
                                _fmt_num(ns['std']), ns['unit']])
                else:
                    out.append([h, len(non_blank), len(vals) - len(non_blank), pct, len(counts), top, "", "", "", "", "", "", ""])
            self._fill("cols", self.grid_cols, ["Column", "Filled", "Blank", "% Filled", "Unique", "Most common (count)",
                                                "Sum", "Min", "Max", "Average", "Median", "Std Dev", "Unit"], out)
            editable = len([h for h in p.master_headers if h in col_values and not p.IsHeaderReadOnly(h)])
            self.lbl_overview.Text = "{0}:  {1} row(s)   |   {2} column(s)   |   editable: {3}{4}".format(
                label, len(rows), len(col_values), editable, filt_note)
            self._refill_rows_tab()
            self.FillSelection()
            self.FillFormulas()
            if self._counts_shown:
                self.ShowCounts()
        except Exception as ex:
            self.lbl_overview.Text = "Summary error: " + str(ex)

    def _refill_rows_tab(self):
        if self._loading:
            return
        try:
            limit = int(str(self.cb_rows_limit.SelectedItem))
        except Exception:
            limit = 2000
        headers = list(self.parent_form.master_headers)
        rows = [[("" if v is None else v) for v in r] for r in self._rows]
        self._fill("rows", self.grid_rows, headers, rows, 0, limit)
        n = len(rows)
        self.lbl_rows_info.Text = ("Showing {0} of {1} row(s) - sort first, then raise the limit if you need more.".format(limit, n)
                                   if n > limit else "{0} row(s).".format(n))

    def ShowCounts(self):
        try:
            p = self.parent_form
            headers = p.master_headers
            if self.cb_by.SelectedIndex < 0:
                return
            ia = headers.index(str(self.cb_by.SelectedItem))
            ib = headers.index(str(self.cb_then.SelectedItem)) if self.cb_then.SelectedIndex > 0 else None
            isum = headers.index(str(self.cb_sum.SelectedItem)) if self.cb_sum.SelectedIndex > 0 else None

            def cell(r, i):
                v = "" if (i >= len(r) or r[i] is None) else str(r[i]).strip()
                return v if v != "" else "(blank)"
            groups = {}
            units = set()
            for r in self._rows:
                key = (cell(r, ia), cell(r, ib) if ib is not None else "")
                g = groups.get(key)
                if g is None:
                    g = [0, []]
                    groups[key] = g
                g[0] += 1
                if isum is not None and isum < len(r):
                    pn = _parse_number_unit(r[isum])
                    if pn is not None:
                        g[1].append(pn[0])
                        units.add(pn[1])
            total = len(self._rows)
            ordered = sorted(groups.items(), key=lambda kv: (-kv[1][0], kv[0]))
            top = {0: None, 1: 10, 2: 25, 3: 50, 4: 100}.get(self.cb_top.SelectedIndex)
            if top:
                ordered = ordered[:top]
            heads = [headers[ia]] + ([headers[ib]] if ib is not None else []) + ["Count", "% of rows"]
            unit_txt = (" (" + list(units)[0] + ")") if len(units) == 1 and list(units)[0] else ""
            if isum is not None:
                nm = headers[isum]
                heads += ["Sum of " + nm + unit_txt, "Average", "Min", "Max"]
            out = []
            gsum = 0.0
            shown_total = 0
            for (a, b), (n, nums) in ordered:
                row = [a] + ([b] if ib is not None else []) + [n, ("%.1f%%" % (100.0 * n / total)) if total else ""]
                if isum is not None:
                    if nums:
                        row += [_fmt_num(sum(nums)), _fmt_num(sum(nums) / len(nums)), _fmt_num(min(nums)), _fmt_num(max(nums))]
                        gsum += sum(nums)
                    else:
                        row += ["", "", "", ""]
                out.append(row)
                shown_total += n
            tot = ["TOTAL"] + ([""] if ib is not None else []) + [shown_total, ("%.1f%%" % (100.0 * shown_total / total)) if total else ""]
            if isum is not None:
                tot += [_fmt_num(gsum), "", "", ""]
            out.append(tot)
            self._fill("counts", self.grid_counts, heads, out, 1)
            self._counts_shown = True
        except Exception as ex:
            UI.TaskDialog.Show("Value Counts", str(ex))

    def FillSelection(self):
        p = self.parent_form
        g = p.grid
        stats = []
        n = g.SelectedCells.Count
        if n == 0:
            stats.append(["Cells selected", "0"])
        elif n > 300000:
            stats.append(["Cells selected", str(n)])
            stats.append(["Note", "Too many cells for detailed stats"])
        else:
            vals = []
            rows = set()
            cols = set()
            row_ok = {}
            for c in g.SelectedCells:
                ri = c.RowIndex
                ok = row_ok.get(ri)
                if ok is None:
                    ok = (ri not in p._manual_group_header_rows) and bool(g.Rows[ri].Cells[1].Value)
                    row_ok[ri] = ok
                if not ok:
                    continue
                v = c.Value
                vals.append("" if v is None else str(v).strip())
                rows.add(ri)
                cols.add(c.ColumnIndex)
            non_blank = [v for v in vals if v != ""]
            stats.append(["Cells selected (data cells)", len(vals)])
            stats.append(["Rows touched", len(rows)])
            names = [g.Columns[ci].Name.replace(" [Filtered]", "").strip() for ci in sorted(cols)]
            stats.append(["Columns touched", "%d  (%s%s)" % (len(cols), ", ".join(names[:8]), " ..." if len(names) > 8 else "")])
            stats.append(["Non-blank", len(non_blank)])
            stats.append(["Blank", len(vals) - len(non_blank)])
            stats.append(["Distinct values", len(set(non_blank))])
            ns = self._numeric_summary(vals)
            if ns:
                u = (" " + ns['unit']) if ns['unit'] else ""
                stats.append(["Numeric cells", ns['n']])
                stats.append(["Sum", _fmt_num(ns['sum']) + u])
                stats.append(["Average", _fmt_num(ns['avg']) + u])
                stats.append(["Median", _fmt_num(ns['median']) + u])
                stats.append(["Min", _fmt_num(ns['min']) + u])
                stats.append(["Max", _fmt_num(ns['max']) + u])
                stats.append(["Std deviation", _fmt_num(ns['std']) + u])
            else:
                stats.append(["Numeric cells", "none (or mixed units)"])
        self._fill("sel", self.grid_sel, ["Statistic", "Value"], stats)

    # ------------------------------------------------------------------ summary formulas
    def FillFormulas(self):
        if self._loading:
            return
        p = self.parent_form
        g = self.grid_formulas
        g.Columns.Clear()
        g.Rows.Clear()
        g.ColumnCount = 3
        for i, h in enumerate(["Name", "Formula", "Result"]):
            g.Columns[i].Name = h
            g.Columns[i].HeaderText = h
            g.Columns[i].SortMode = DataGridViewColumnSortMode.NotSortable
        g.Columns[0].Width = 260
        g.Columns[1].Width = 520
        g.Columns[2].Width = 300
        eng = FormulaEngine(p.master_headers, self._rows)
        for d in p.summary_formulas:
            val, err = eng.compute(d.get('expr', ''), None)
            g.Rows.Add(Array[String]([d.get('name', ''), d.get('expr', ''), val]))

    def _formula_selected_index(self):
        if self.grid_formulas.SelectedRows.Count == 0:
            return -1
        return self.grid_formulas.SelectedRows[0].Index

    def _formula_editor(self, d=None):
        p = self.parent_form
        dlg = FormulaEditorForm(p.master_headers, self._rows, name=(d or {}).get('name', ''), expr=(d or {}).get('expr', '='),
                                is_main=False, title="Summary formula")
        if dlg.ShowDialog() == DialogResult.OK:
            return {'name': dlg.result_name, 'expr': dlg.result_expr}
        return None

    def OnAddSummaryFormula(self, sender, event):
        d = self._formula_editor()
        if d is not None:
            self.parent_form.summary_formulas.append(d)
            self.FillFormulas()

    def OnEditSummaryFormula(self, sender, event):
        i = self._formula_selected_index()
        if i < 0:
            return
        d = self._formula_editor(self.parent_form.summary_formulas[i])
        if d is not None:
            self.parent_form.summary_formulas[i] = d
            self.FillFormulas()

    def OnDeleteSummaryFormula(self, sender, event):
        i = self._formula_selected_index()
        if i >= 0:
            self.parent_form.summary_formulas.pop(i)
            self.FillFormulas()

    # ------------------------------------------------------------------ export / copy
    def _export_table(self):
        key = self._current_key()
        if key is not None and key in self._tables:
            t = self._tables[key]
            heads = list(t['headers'])
            return heads, [[("" if v is None else str(v)) for v in r] for r in t['ordered']]
        grid = self.grid_formulas if self.tabs.SelectedIndex == 4 else None
        if grid is None:
            return [], []
        heads = [grid.Columns[c].HeaderText for c in range(grid.ColumnCount)]
        rows = [[("" if grid.Rows[r].Cells[c].Value is None else str(grid.Rows[r].Cells[c].Value)) for c in range(grid.ColumnCount)]
                for r in range(grid.Rows.Count)]
        return heads, rows

    def ExportCurrent(self, sender, event):
        heads, rows = self._export_table()
        if not heads:
            UI.TaskDialog.Show("Export", "Open one of the result tabs first.")
            return
        dlg = SaveFileDialog()
        dlg.Filter = "Excel Workbook (*.xlsx)|*.xlsx|CSV File (*.csv)|*.csv"
        dlg.FileName = "Data_Summary.xlsx"
        if dlg.ShowDialog() != DialogResult.OK:
            return
        try:
            if dlg.FileName.lower().endswith(".csv"):
                with open(dlg.FileName, 'w' if sys.version_info[0] >= 3 else 'wb') as f:
                    w = csv.writer(f, lineterminator='\n')
                    w.writerow(heads)
                    for r in rows:
                        w.writerow(r)
            else:
                WriteXlsxNoExcel(dlg.FileName, heads, rows)
            UI.TaskDialog.Show("Success", "Saved %d rows to:\n%s" % (len(rows), dlg.FileName))
        except Exception as ex:
            UI.TaskDialog.Show("Export Error", str(ex))

    def CopyCurrent(self, sender, event):
        heads, rows = self._export_table()
        if not heads:
            return
        try:
            Clipboard.SetText("\n".join("\t".join(r) for r in [heads] + rows))
        except Exception as ex:
            UI.TaskDialog.Show("Copy", str(ex))

class FileCompareForm(Form):
    """Loads two Excel/CSV files side by side, matches rows by a key column
    (Element ID by default when present), and reports a cell-level matching
    percentage with per-cell highlighting (green = same, red = differs,
    grey = row only present in one file)."""

    def __init__(self, parent_form):
        self.Text = "Compare 2 Files (Side by Side)"
        self.Size = Size(1500, 820)
        self.StartPosition = FormStartPosition.CenterParent
        self.FormBorderStyle = System.Windows.Forms.FormBorderStyle.Sizable
        self.MinimumSize = Size(1000, 600)
        self.parent_form = parent_form

        self.headers1 = []
        self.rows1 = []
        self.path1 = ""
        self.headers2 = []
        self.rows2 = []
        self.path2 = ""
        self._diff_rows = []
        self._row_index1 = {}
        self._row_index2 = {}

        pnl_top = Panel(Location=Point(10, 10), Size=Size(1470, 64))
        pnl_top.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        self.Controls.Add(pnl_top)

        self.btn_load1 = Button(Text="Load File 1...", Location=Point(0, 0), Size=Size(140, 30), BackColor=Color.LightSkyBlue)
        self.btn_load1.Click += lambda s, e: self.LoadFile(1)
        pnl_top.Controls.Add(self.btn_load1)
        self.lbl_file1 = Label(Text="(no file loaded)", Location=Point(150, 6), Size=Size(560, 20))
        pnl_top.Controls.Add(self.lbl_file1)

        self.btn_load2 = Button(Text="Load File 2...", Location=Point(740, 0), Size=Size(140, 30), BackColor=Color.LightSkyBlue)
        self.btn_load2.Click += lambda s, e: self.LoadFile(2)
        pnl_top.Controls.Add(self.btn_load2)
        self.lbl_file2 = Label(Text="(no file loaded)", Location=Point(890, 6), Size=Size(560, 20))
        pnl_top.Controls.Add(self.lbl_file2)

        Label(Text="Key Column:", Location=Point(0, 36), Size=Size(85, 20)).Parent = pnl_top
        self.cb_key_col = ComboBox(Location=Point(90, 33), Size=Size(220, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        pnl_top.Controls.Add(self.cb_key_col)

        self.btn_compare = Button(Text="Compare Files", Location=Point(325, 31), Size=Size(150, 30), BackColor=Color.LightGreen)
        self.btn_compare.Font = Font(self.btn_compare.Font, FontStyle.Bold)
        self.btn_compare.Click += self.CompareFiles
        pnl_top.Controls.Add(self.btn_compare)

        self.lbl_result = Label(Text="Load both files, pick a key column (Element ID if present), then Compare.",
                                 Location=Point(490, 34), Size=Size(970, 24))
        self.lbl_result.Font = Font(self.lbl_result.Font, FontStyle.Bold)
        self.lbl_result.ForeColor = Color.DarkBlue
        self.lbl_result.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        pnl_top.Controls.Add(self.lbl_result)

        split = SplitContainer()
        split.Location = Point(10, 80)
        split.Size = Size(1470, 650)
        split.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        split.Orientation = System.Windows.Forms.Orientation.Vertical
        split.SplitterDistance = 730
        self.Controls.Add(split)

        self.grid1 = DataGridView()
        self.grid1.Dock = System.Windows.Forms.DockStyle.Fill
        self.grid1.ReadOnly = True
        self.grid1.AllowUserToAddRows = False
        self.grid1.AllowUserToResizeRows = False
        split.Panel1.Controls.Add(self.grid1)

        self.grid2 = DataGridView()
        self.grid2.Dock = System.Windows.Forms.DockStyle.Fill
        self.grid2.ReadOnly = True
        self.grid2.AllowUserToAddRows = False
        self.grid2.AllowUserToResizeRows = False
        split.Panel2.Controls.Add(self.grid2)

        pnl_bottom = Panel(Location=Point(10, 736), Size=Size(1470, 40))
        pnl_bottom.Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        self.Controls.Add(pnl_bottom)

        self.btn_export = Button(Text="Export Differences Report (CSV)...", Location=Point(0, 2), Size=Size(260, 30))
        self.btn_export.Click += self.ExportDiffReport
        pnl_bottom.Controls.Add(self.btn_export)

        lbl_legend = Label(Text="Green = same   Red = differs   Grey = row only in one file",
                            Location=Point(275, 8), Size=Size(420, 20))
        lbl_legend.ForeColor = Color.DimGray
        pnl_bottom.Controls.Add(lbl_legend)

        self.btn_close = Button(Text="Close", Location=Point(1380, 2), Size=Size(90, 30))
        self.btn_close.Anchor = AnchorStyles.Bottom | AnchorStyles.Right
        self.btn_close.Click += lambda s, e: self.Close()
        pnl_bottom.Controls.Add(self.btn_close)

    def ReadTableFile(self, path):
        headers = []
        rows = []
        if path.lower().endswith('.csv'):
            with open(path, 'r' if sys.version_info[0] >= 3 else 'rb') as f:
                reader = csv.reader(f)
                all_lines = [row for row in reader if row]
                if all_lines:
                    headers = [h.strip() for h in all_lines[0]]
                    rows = all_lines[1:]
        else:
            headers, rows = ReadExcelTable(path)
        return headers, rows

    def LoadFile(self, which):
        dlg = OpenFileDialog()
        dlg.Filter = "Supported Data Files (*.xlsx;*.xls;*.csv)|*.xlsx;*.xls;*.csv|CSV File (*.csv)|*.csv|Excel Workbook (*.xlsx;*.xls)|*.xlsx;*.xls"
        if dlg.ShowDialog() != DialogResult.OK:
            return
        try:
            headers, rows = self.ReadTableFile(dlg.FileName)
        except Exception as ex:
            UI.TaskDialog.Show("Error", "Could not read file:\n" + str(ex))
            return
        if not headers:
            UI.TaskDialog.Show("Warning", "The selected file appears to be empty.")
            return
        if which == 1:
            self.headers1, self.rows1, self.path1 = headers, rows, dlg.FileName
            self.lbl_file1.Text = os.path.basename(dlg.FileName) + "  ({0} rows)".format(len(rows))
            self.PopulateFileGrid(self.grid1, headers, rows)
        else:
            self.headers2, self.rows2, self.path2 = headers, rows, dlg.FileName
            self.lbl_file2.Text = os.path.basename(dlg.FileName) + "  ({0} rows)".format(len(rows))
            self.PopulateFileGrid(self.grid2, headers, rows)
        self.UpdateKeyColumnChoices()

    def PopulateFileGrid(self, grid, headers, rows):
        grid.Columns.Clear()
        grid.Rows.Clear()
        grid.ColumnCount = len(headers)
        for i, h in enumerate(headers):
            grid.Columns[i].Name = h
            grid.Columns[i].HeaderText = h
        for row in rows:
            safe = [str(x) if x is not None else "" for x in row]
            while len(safe) < len(headers):
                safe.append("")
            grid.Rows.Add(Array[String](safe[:len(headers)]))

    def UpdateKeyColumnChoices(self):
        self.cb_key_col.Items.Clear()
        if not self.headers1 or not self.headers2:
            return
        common = [h for h in self.headers1 if h in self.headers2]
        preferred = None
        for cand in ["Element ID", "ElementId", "ID", "Serial No"]:
            if cand in common:
                preferred = cand
                break
        for h in common:
            self.cb_key_col.Items.Add(h)
        if preferred and preferred in common:
            self.cb_key_col.SelectedIndex = common.index(preferred)
        elif self.cb_key_col.Items.Count > 0:
            self.cb_key_col.SelectedIndex = 0

    def CompareFiles(self, sender, event):
        if not self.headers1 or not self.headers2:
            UI.TaskDialog.Show("Warning", "Load both File 1 and File 2 first.")
            return
        self._diff_rows = []
        common_cols = [h for h in self.headers1 if h in self.headers2]
        if not common_cols:
            UI.TaskDialog.Show("Warning", "The two files have no column names in common - nothing to compare.")
            return

        use_key = self.cb_key_col.SelectedIndex >= 0
        key_col = str(self.cb_key_col.SelectedItem) if use_key else None

        self._row_index1 = {}
        self._row_index2 = {}

        if use_key:
            k1 = self.headers1.index(key_col)
            k2 = self.headers2.index(key_col)
            map1 = {}
            for i, r in enumerate(self.rows1):
                if k1 < len(r):
                    kk = str(r[k1]).strip()
                    if kk and kk not in map1:
                        map1[kk] = r
                        self._row_index1[kk] = i
            map2 = {}
            for i, r in enumerate(self.rows2):
                if k2 < len(r):
                    kk = str(r[k2]).strip()
                    if kk and kk not in map2:
                        map2[kk] = r
                        self._row_index2[kk] = i
            keys1 = set(map1.keys())
            keys2 = set(map2.keys())
            matched_keys = keys1 & keys2
            only1 = keys1 - keys2
            only2 = keys2 - keys1
        else:
            n = min(len(self.rows1), len(self.rows2))
            matched_keys = list(range(n))
            map1 = {i: self.rows1[i] for i in range(n)}
            map2 = {i: self.rows2[i] for i in range(n)}
            self._row_index1 = {i: i for i in range(len(self.rows1))}
            self._row_index2 = {i: i for i in range(len(self.rows2))}
            only1 = set(range(n, len(self.rows1)))
            only2 = set(range(n, len(self.rows2)))

        for g in (self.grid1, self.grid2):
            for row in g.Rows:
                for cell in row.Cells:
                    cell.Style.BackColor = Color.White

        total_cells = 0
        matching_cells = 0
        diff_count = 0

        for key in matched_keys:
            r1 = map1[key]
            r2 = map2[key]
            gi1 = self._row_index1.get(key)
            gi2 = self._row_index2.get(key)
            for col in common_cols:
                ci1 = self.headers1.index(col)
                ci2 = self.headers2.index(col)
                v1 = str(r1[ci1]).strip() if ci1 < len(r1) else ""
                v2 = str(r2[ci2]).strip() if ci2 < len(r2) else ""
                total_cells += 1
                same = (v1 == v2)
                if same:
                    matching_cells += 1
                else:
                    diff_count += 1
                    self._diff_rows.append({'key': key, 'column': col, 'file1_value': v1, 'file2_value': v2})
                color = Color.LightGreen if same else Color.LightCoral
                if gi1 is not None and gi1 < self.grid1.Rows.Count and ci1 < self.grid1.ColumnCount:
                    self.grid1.Rows[gi1].Cells[ci1].Style.BackColor = color
                if gi2 is not None and gi2 < self.grid2.Rows.Count and ci2 < self.grid2.ColumnCount:
                    self.grid2.Rows[gi2].Cells[ci2].Style.BackColor = color

        for key in only1:
            gi1 = self._row_index1.get(key)
            if gi1 is not None and gi1 < self.grid1.Rows.Count:
                for cell in self.grid1.Rows[gi1].Cells:
                    cell.Style.BackColor = Color.LightGray
        for key in only2:
            gi2 = self._row_index2.get(key)
            if gi2 is not None and gi2 < self.grid2.Rows.Count:
                for cell in self.grid2.Rows[gi2].Cells:
                    cell.Style.BackColor = Color.LightGray

        match_pct = (float(matching_cells) / total_cells * 100.0) if total_cells > 0 else 0.0
        basis = "by key column '{0}'".format(key_col) if use_key else "by row position (no common key column picked)"
        self.lbl_result.Text = (
            "Matched {0}: {1:.1f}% of compared cells match  ({2}/{3})   |   "
            "Rows matched: {4}   |   Only in File 1: {5}   |   Only in File 2: {6}   |   Differing cells: {7}"
        ).format(basis, match_pct, matching_cells, total_cells, len(matched_keys), len(only1), len(only2), diff_count)

    def ExportDiffReport(self, sender, event):
        if not self._diff_rows:
            UI.TaskDialog.Show("Info", "Run Compare first - there are no recorded differences yet.")
            return
        dlg = SaveFileDialog()
        dlg.Filter = "CSV File (*.csv)|*.csv"
        dlg.FileName = "Comparison_Differences.csv"
        if dlg.ShowDialog() == DialogResult.OK:
            with open(dlg.FileName, 'w' if sys.version_info[0] >= 3 else 'wb') as f:
                writer = csv.writer(f, lineterminator='\n')
                writer.writerow(["Key", "Column", "File 1 Value", "File 2 Value"])
                for d in self._diff_rows:
                    writer.writerow([d['key'], d['column'], d['file1_value'], d['file2_value']])
            UI.TaskDialog.Show("Success", "Differences exported.")

class MainReportForm(Form):
    def __init__(self):
        self.Text = 'Revit Bi-Directional Data Manager Pro   [Revit %s]' % REVIT_YEAR
        self.Size = Size(1800, 970)
        self.StartPosition = FormStartPosition.CenterScreen
        self.MinimumSize = Size(1430, 830)

        # Performance optimization: Double Buffering
        self.SetStyle(System.Windows.Forms.ControlStyles.OptimizedDoubleBuffer |
                       System.Windows.Forms.ControlStyles.AllPaintingInWmPaint |
                       System.Windows.Forms.ControlStyles.UserPaint, True)

        self.link_docs = {}
        self.link_instances = {}
        self.category_dict = {}
        self.selected_categories = set()
        self.level_ids = {}
        self.selected_level_names = set()

        self.master_rows = []
        self.master_headers = []
        self.active_host_params = []
        self.type_ids = []

        # Tracking dictionary to save only user-modified parameter values
        self._original_data_cache = {}

        # Undo / Redo Stacks: list of changes [ (r_idx, c_idx, raw_col_name, row_serial, old_val, new_val), ... ]
        self.undo_stack = []
        self.redo_stack = []
        self._is_undo_redo_running = False

        self.bulk_state = {'checked_types': [], 'host_params': [], 'link_params': []}
        self.highlighted_cells = set()
        self.grouping_keys = []
        self.column_rules = {}
        self.grid_colors = {
            "separator": Color.LightSteelBlue,
            "readonly": Color.WhiteSmoke,
            "highlight": Color.Yellow,
            "duplicate": Color.LightCoral,
            "group_header": Color.Khaki,
            "group_member": Color.LemonChiffon
        }

        # Manual (ad-hoc) row grouping: pick any rows, or match them by a rule,
        # and collapse them under a clickable "+ / -" header row.
        self.manual_groups = {}        # group_id(int) -> {'name':str,'serials':set(str),'collapsed':bool}
        self.serial_to_group = {}      # serial(str) -> group_id
        self._manual_group_seq = 1
        self._manual_group_header_rows = {}   # grid row index -> group_id (rebuilt each PopulateGrid)

        # Custom column formatting dictionary: {col_name: {'back': Color, 'fore': Color, 'font': Font}}
        self.custom_column_styles = {}

        # Added: temporary "highlight entire row on selection" toggle state
        self.row_highlight_enabled = False
        self._display_rows = None      # rows left after filters/search (used by Data Summary)
        self._summary_form = None
        self.formula_defs = []          # [{'name','expr','mode':'column'|'overwrite','target'}]
        self.formula_auto = True
        self.summary_formulas = []      # [{'name','expr'}] shown in the Data Summary 'Formulas' tab
        self.summary_filter = {}        # last Data Summary filter (saved with settings)
        self._injected_formula_cols = []
        self.highlighted_rows = {}      # Element ID -> Color (whole-row highlight)
        self._formula_dirty_serials = set()
        self._formula_dirty_all = False
        self._formula_timer = System.Windows.Forms.Timer()
        self._formula_timer.Interval = 300
        self._formula_timer.Tick += self.OnFormulaTimerTick
        self._cmd_timer = System.Windows.Forms.Timer()       # picks up commands sent by the ribbon's quick buttons
        self._cmd_timer.Interval = 300
        self._cmd_timer.Tick += self.OnExternalCommandTick
        self._cmd_timer.Start()

        # Row-match drop list (ON/OFF) state. The popup is a ToolStripDropDown
        # hosting the ListBox (not a plain child control of the grid) - this is
        # the standard WinForms fix for "click in the popup doesn't register"
        # (a raw child ListBox loses the click because the DataGridView ends
        # cell-edit, and steals focus, before the ListBox's own click fires).
        self.row_match_enabled = False
        self._rm_list = None
        self._rm_popup = None
        self._rm_host = None
        self._rm_items = []
        self._rm_offset = 0
        self._rm_row = -1
        self._rm_col = -1
        self._rm_colname = ""
        self._rm_hooked = set()
        self._rm_size_rows = 14   # how many rows the drop list shows before scrolling; user-adjustable
        self._rm_size_extra_w = 0
        self._rm_offset = 0
        self._last_highlighted_row = -1
        self._last_row_original_colors = {}
        self.row_highlight_color = Color.FromArgb(255, 189, 224, 255)

        # Added: window arrangement (Classic panel layout / Compact menu layout) state
        self.layout_mode = "classic"

        self.is_fill_dragging = False
        self.drag_source_bounds = None
        self.drag_current_cell = None
        self.fill_handle_size = 7
        self.last_drag_context = None

        self.action_handler = GenericActionHandler()
        self.action_event = UI.ExternalEvent.Create(self.action_handler)
        self.param_handler = QueuedActionHandler()           # used only by the Parameter Handler window
        self.param_event = UI.ExternalEvent.Create(self.param_handler)
        self.param_handler.event = self.param_event
        self._param_form = None
        self.zoom_handler = ZoomToElementHandler()
        self.zoom_event = UI.ExternalEvent.Create(self.zoom_handler)
        self.select_handler = SelectElementHandler()
        self.select_event = UI.ExternalEvent.Create(self.select_handler)

        # Mirror a Revit-side selection back into the grid (highlight + scroll to it)
        self.sync_selection_enabled = True
        self._last_revit_selection = set()
        self._idling_hooked = False
        try:
            self.app = __revit__          # UIApplication owns the Idling event
        except Exception:
            self.app = None
        if self.app is not None:
            try:
                self.app.Idling += self.OnRevitIdling
                self._idling_hooked = True
            except Exception:
                pass

        self.SetupUI()
        self.PopulateInitialData()
        self.LoadSavedImages()
        self.FormClosed += self.OnMainFormClosed

    # ----------------------------------------------------
    # UNDO & REDO ENGINE
    # ----------------------------------------------------
    def PushUndoAction(self, change_tuples):
        if not change_tuples or self._is_undo_redo_running:
            return
        self.undo_stack.append(change_tuples)
        self.redo_stack = []  # clear redo on new action
        self.UpdateUndoRedoButtons()

    def Undo(self, sender=None, event=None):
        if not self.undo_stack:
            return
        self._is_undo_redo_running = True
        try:
            changes = self.undo_stack.pop()
            redo_changes = []
            for r_idx, c_idx, raw_col_name, row_serial, old_val, new_val in changes:
                redo_changes.append((r_idx, c_idx, raw_col_name, row_serial, new_val, old_val))
                if 0 <= r_idx < self.grid.Rows.Count and 0 <= c_idx < self.grid.ColumnCount:
                    self.grid.Rows[r_idx].Cells[c_idx].Value = old_val

                if raw_col_name in self.master_headers:
                    m_idx = self.master_headers.index(raw_col_name)
                    for m_row in self.master_rows:
                        if str(m_row[0]) == row_serial:
                            m_row[m_idx] = old_val
                            break

            self.redo_stack.append(redo_changes)
        finally:
            self._is_undo_redo_running = False
            self.UpdateUndoRedoButtons()
            self.ScheduleFormulaRecalc(None)

    def Redo(self, sender=None, event=None):
        if not self.redo_stack:
            return
        self._is_undo_redo_running = True
        try:
            changes = self.redo_stack.pop()
            undo_changes = []
            for r_idx, c_idx, raw_col_name, row_serial, old_val, new_val in changes:
                undo_changes.append((r_idx, c_idx, raw_col_name, row_serial, new_val, old_val))
                if 0 <= r_idx < self.grid.Rows.Count and 0 <= c_idx < self.grid.ColumnCount:
                    self.grid.Rows[r_idx].Cells[c_idx].Value = old_val

                if raw_col_name in self.master_headers:
                    m_idx = self.master_headers.index(raw_col_name)
                    for m_row in self.master_rows:
                        if str(m_row[0]) == row_serial:
                            m_row[m_idx] = old_val
                            break

            self.undo_stack.append(undo_changes)
        finally:
            self._is_undo_redo_running = False
            self.UpdateUndoRedoButtons()
            self.ScheduleFormulaRecalc(None)

    def UpdateUndoRedoButtons(self):
        if hasattr(self, 'btn_undo'):
            self.btn_undo.Enabled = len(self.undo_stack) > 0
            self.btn_undo.Text = "Undo ({})".format(len(self.undo_stack))
        if hasattr(self, 'btn_redo'):
            self.btn_redo.Enabled = len(self.redo_stack) > 0
            self.btn_redo.Text = "Redo ({})".format(len(self.redo_stack))

    def OnCellValueChanged(self, sender, e):
        if self._is_undo_redo_running:
            return
        if e.RowIndex < 0 or e.ColumnIndex < 0:
            return

        cell = self.grid.Rows[e.RowIndex].Cells[e.ColumnIndex]
        new_val = str(cell.Value or "")
        raw_col_name = self.grid.Columns[e.ColumnIndex].Name.replace(" [Filtered]", "").strip()
        row_serial = str(self.grid.Rows[e.RowIndex].Cells[0].Value or "")

        old_val = ""
        if raw_col_name in self.master_headers:
            m_idx = self.master_headers.index(raw_col_name)
            for m_row in self.master_rows:
                if str(m_row[0]) == row_serial:
                    old_val = str(m_row[m_idx] or "")
                    m_row[m_idx] = new_val
                    break

        if new_val != old_val:
            self.PushUndoAction([(e.RowIndex, e.ColumnIndex, raw_col_name, row_serial, old_val, new_val)])
            self.ScheduleFormulaRecalc(row_serial)

    def SnapshotOriginalValues(self):
        self._original_data_cache.clear()
        elem_id_col = 1
        for i, h in enumerate(self.master_headers):
            if h == "Element ID":
                elem_id_col = i
                break

        for row in self.master_rows:
            if len(row) > elem_id_col:
                eid = str(row[elem_id_col]).strip()
                if eid:
                    if eid not in self._original_data_cache:
                        self._original_data_cache[eid] = {}
                    for col_idx, col_name in enumerate(self.master_headers):
                        raw_col = col_name.replace(" [Filtered]", "").strip()
                        val = str(row[col_idx] or "").strip() if col_idx < len(row) else ""
                        self._original_data_cache[eid][raw_col] = val

    def IsHeaderReadOnly(self, header_name):
        read_only_cores = ["Serial No", "Element ID", "Category", "Family", "Type", "Room Name", "Room Number", "Level"]
        if header_name in read_only_cores or header_name.startswith("Link: ") or header_name.startswith("(Link)"):
            return True
        if header_name in self._injected_formula_cols:
            return True
        return False

    def SetupUI(self):
        pnl_top = Panel(Location=Point(12, 10), Size=Size(1760, 140))
        pnl_top.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        self.Controls.Add(pnl_top)
        self.pnl_top = pnl_top

        grp_config = GroupBox(Text="1. Project Setup & Selection Scope", Location=Point(0, 0), Size=Size(450, 135))
        Label(Text="Link:", Location=Point(12, 20), Size=Size(40, 20)).Parent = grp_config
        self.cb_link = ComboBox(Location=Point(55, 18), Size=Size(230, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        self.cb_link.Parent = grp_config

        self.btn_select_cat = Button(Text="Categories (0)", Location=Point(292, 16), Size=Size(145, 27), BackColor=Color.AliceBlue)
        self.btn_select_cat.Click += self.OpenCategorySelector
        self.btn_select_cat.Parent = grp_config

        self.rb_scope_entire = RadioButton(Text="Entire Project", Location=Point(12, 52), Size=Size(105, 22), Checked=True)
        self.rb_scope_entire.Parent = grp_config
        self.rb_scope_view = RadioButton(Text="Current View", Location=Point(120, 52), Size=Size(100, 22))
        self.rb_scope_view.Parent = grp_config
        self.rb_scope_selected = RadioButton(Text="Selected Only", Location=Point(225, 52), Size=Size(105, 22))
        self.rb_scope_selected.Parent = grp_config
        self.rb_scope_level = RadioButton(Text="Level:", Location=Point(335, 52), Size=Size(55, 22))
        self.rb_scope_level.Parent = grp_config

        self.btn_choose_levels = Button(Text="Pick...", Location=Point(392, 50), Size=Size(46, 24))
        self.btn_choose_levels.Click += self.OpenLevelSelector
        self.btn_choose_levels.Parent = grp_config

        self.lbl_level_status = Label(Text="Scope: Entire Project (All Levels)", Location=Point(12, 85), Size=Size(425, 20), ForeColor=Color.DarkSlateGray)
        self.lbl_level_status.Parent = grp_config
        pnl_top.Controls.Add(grp_config)

        grp_settings_io = GroupBox(Text="2. Configuration & Profiles", Location=Point(460, 0), Size=Size(310, 135))
        self.btn_save_config = Button(Text="Save Settings", Location=Point(15, 25), Size=Size(135, 30), BackColor=Color.LightSkyBlue)
        self.btn_save_config.Click += self.SaveConfigFile
        self.btn_save_config.Parent = grp_settings_io

        self.btn_load_config = Button(Text="Load Settings", Location=Point(160, 25), Size=Size(135, 30), BackColor=Color.Khaki)
        self.btn_load_config.Click += self.LoadConfigFile
        self.btn_load_config.Parent = grp_settings_io

        self.btn_import_file = Button(Text="Import Excel / CSV", Location=Point(15, 62), Size=Size(135, 30), BackColor=Color.LightYellow)
        self.btn_import_file.Click += self.ImportExcelOrCsv
        self.btn_import_file.Parent = grp_settings_io

        self.btn_clear_bulk = Button(Text="Reset Memory", Location=Point(160, 62), Size=Size(135, 30), BackColor=Color.MistyRose)
        self.btn_clear_bulk.Click += self.ClearBulkState
        self.btn_clear_bulk.Parent = grp_settings_io

        self.lbl_profile_status = Label(Text="Active Profile: Default Settings", Location=Point(15, 102), Size=Size(280, 20), ForeColor=Color.DimGray)
        self.lbl_profile_status.Parent = grp_settings_io
        pnl_top.Controls.Add(grp_settings_io)

        grp_extract = GroupBox(Text="3. Extraction, Filter & Quick Search", Location=Point(780, 0), Size=Size(980, 135))
        grp_extract.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right

        self.btn_bulk = Button(Text="Select Types & Params", Location=Point(15, 22), Size=Size(190, 34), BackColor=Color.LightGreen)
        self.btn_bulk.Font = Font(self.btn_bulk.Font, FontStyle.Bold)
        self.btn_bulk.Click += self.OpenBulkSelection
        self.btn_bulk.Parent = grp_extract

        self.btn_tag_gen = Button(Text="Tag Generator", Location=Point(212, 22), Size=Size(140, 34), BackColor=Color.LightSkyBlue)
        self.btn_tag_gen.Click += self.OpenTagGenerator
        self.btn_tag_gen.Parent = grp_extract

        self.btn_refresh = Button(Text="Sync / Refresh", Location=Point(360, 22), Size=Size(135, 34), BackColor=Color.AliceBlue)
        self.btn_refresh.Click += self.RefreshData
        self.btn_refresh.Parent = grp_extract

        self.btn_reset_filters = Button(Text="Clear Filters", Location=Point(503, 22), Size=Size(140, 34), BackColor=Color.LightGoldenrodYellow)
        self.btn_reset_filters.Click += self.ResetAllColumnFilters
        self.btn_reset_filters.Parent = grp_extract

        Label(Text="Quick Search:", Location=Point(15, 68), Size=Size(90, 20)).Parent = grp_extract
        self.txt_search = TextBox(Location=Point(110, 65), Size=Size(200, 22))
        self.txt_search.TextChanged += lambda s, e: self.PopulateGrid(self.txt_search.Text.lower())
        self.txt_search.Parent = grp_extract

        self.btn_multi_val_filter = Button(Text="Batch Filter...", Location=Point(315, 63), Size=Size(110, 26), BackColor=Color.Khaki)
        self.btn_multi_val_filter.Click += self.OpenMultiValueFilter
        self.btn_multi_val_filter.Parent = grp_extract

        self.lbl_total = Label(Text="Total Elements: 0", Location=Point(435, 68), Size=Size(210, 20))
        self.lbl_total.Font = Font(self.lbl_total.Font, FontStyle.Bold)
        self.lbl_total.ForeColor = Color.DarkBlue
        self.lbl_total.Parent = grp_extract

        self.lbl_selected = Label(Text="Selected: none", Location=Point(650, 68), Size=Size(320, 20))
        self.lbl_selected.Font = Font(self.lbl_selected.Font, FontStyle.Bold)
        self.lbl_selected.ForeColor = Color.DarkGreen
        self.lbl_selected.Parent = grp_extract

        self.btn_param_handler = Button(Text="Parameter Handler...", Location=Point(665, 95), Size=Size(170, 32), BackColor=Color.LightGreen)
        self.btn_param_handler.Font = Font(self.btn_param_handler.Font, FontStyle.Bold)
        self.btn_param_handler.Click += self.OpenParameterHandler
        self.btn_param_handler.Anchor = AnchorStyles.Top | AnchorStyles.Right
        self.btn_param_handler.Parent = grp_extract

        self.btn_help = Button(Text="? Help / Shortcuts (F1)", Location=Point(505, 95), Size=Size(150, 32), BackColor=Color.LightYellow)
        self.btn_help.Font = Font(self.btn_help.Font, FontStyle.Bold)
        self.btn_help.Click += self.OpenShortcutsHelp
        self.btn_help.Anchor = AnchorStyles.Top | AnchorStyles.Right
        self.btn_help.Parent = grp_extract

        pnl_top.Controls.Add(grp_extract)

        # DataGridView (Initialized with Autocomplete & Sorting Protection)
        self.grid = DataGridView(Location=Point(12, 155), Size=Size(1760, 490))
        self.grid.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        self.grid.ScrollBars = ScrollBars.Both
        self.grid.EnableHeadersVisualStyles = False
        self.grid.ColumnHeadersDefaultCellStyle.BackColor = System.Drawing.SystemColors.Control
        self.grid.ColumnHeadersDefaultCellStyle.ForeColor = System.Drawing.SystemColors.ControlText
        self.grid.AllowUserToAddRows = False
        self.grid.ClipboardCopyMode = DataGridViewClipboardCopyMode.EnableWithoutHeaderText
        self.grid.SelectionMode = DataGridViewSelectionMode.RowHeaderSelect
        self.grid.MultiSelect = True
        self.grid.CellEndEdit += self.OnRowMatchCellEndEdit
        self.grid.CellClick += self.OnGridCellClick
        self.grid.CellValueChanged += self.OnCellValueChanged
        self.grid.ColumnHeaderMouseClick += self.OnColumnHeaderMouseClick
        self.grid.Paint += self.OnGridPaint
        self.grid.MouseDown += self.OnGridMouseDown
        self.grid.MouseMove += self.OnGridMouseMove
        self.grid.MouseUp += self.OnGridMouseUp
        self.grid.EditingControlShowing += self.OnEditingControlShowing
        self.grid.SelectionChanged += self.OnGridSelectionChanged
        self.grid.SelectionChanged += self.OnGridSelectionCountChanged
        self.Controls.Add(self.grid)

        # Bottom Panel
        pnl_bottom = Panel(Location=Point(12, 652), Size=Size(1760, 265))
        pnl_bottom.Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        self.Controls.Add(pnl_bottom)
        self.pnl_bottom = pnl_bottom

        grp_props = GroupBox(Text="Element Inspector & Formatting", Location=Point(0, 0), Size=Size(500, 195))
        self.lbl_element_info = Label(Text="Selected Element: None", Location=Point(15, 20), Size=Size(470, 20))
        self.lbl_element_info.ForeColor = Color.DarkBlue
        self.lbl_element_info.Font = Font(self.lbl_element_info.Font, FontStyle.Bold)
        self.lbl_element_info.Parent = grp_props

        Label(Text="Level:", Location=Point(15, 52), Size=Size(45, 20)).Parent = grp_props
        self.cb_level = ComboBox(Location=Point(65, 50), Size=Size(290, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        self.cb_level.Parent = grp_props
        self.btn_apply_level = Button(Text="Apply Level", Location=Point(365, 48), Size=Size(120, 27), BackColor=Color.LightBlue)
        self.btn_apply_level.Click += self.ApplyLevelChanges
        self.btn_apply_level.Parent = grp_props

        Label(Text="Type:", Location=Point(15, 87), Size=Size(45, 20)).Parent = grp_props
        self.cb_type = ComboBox(Location=Point(65, 85), Size=Size(290, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        self.cb_type.Parent = grp_props
        self.btn_apply_type = Button(Text="Apply Type", Location=Point(365, 83), Size=Size(120, 27), BackColor=Color.LightBlue)
        self.btn_apply_type.Click += self.ApplyTypeChanges
        self.btn_apply_type.Parent = grp_props

        self.btn_settings = Button(Text="Colors & Grouping...", Location=Point(15, 125), Size=Size(140, 34))
        self.btn_settings.Click += self.OpenGridSettings
        self.btn_settings.Parent = grp_props

        # TEXT SIZING CONTROLS
        self.btn_font_plus = Button(Text="A+", Location=Point(160, 125), Size=Size(45, 34), BackColor=Color.AliceBlue)
        self.btn_font_plus.Font = Font(self.btn_font_plus.Font, FontStyle.Bold)
        self.btn_font_plus.Click += lambda s, e: self.AdjustGridFontSize(1.0)
        self.btn_font_plus.Parent = grp_props

        self.btn_font_minus = Button(Text="A-", Location=Point(210, 125), Size=Size(45, 34), BackColor=Color.AliceBlue)
        self.btn_font_minus.Font = Font(self.btn_font_minus.Font, FontStyle.Bold)
        self.btn_font_minus.Click += lambda s, e: self.AdjustGridFontSize(-1.0)
        self.btn_font_minus.Parent = grp_props

        self.btn_autofit = Button(Text="Auto-Fit", Location=Point(260, 125), Size=Size(75, 34))
        self.btn_autofit.Click += lambda s, e: self.grid.AutoResizeColumns()
        self.btn_autofit.Parent = grp_props

        # UNDO / REDO BUTTONS
        self.btn_undo = Button(Text="Undo (0)", Location=Point(340, 125), Size=Size(70, 34), Enabled=False)
        self.btn_undo.Click += self.Undo
        self.btn_undo.Parent = grp_props

        self.btn_redo = Button(Text="Redo (0)", Location=Point(415, 125), Size=Size(70, 34), Enabled=False)
        self.btn_redo.Click += self.Redo
        self.btn_redo.Parent = grp_props

        # Added: temporary row highlight on/off toggle
        self.chk_row_highlight = CheckBox(Text="Highlight Row (Temp)", Location=Point(15, 162), Size=Size(150, 24))
        self.chk_row_highlight.CheckedChanged += self.OnRowHighlightToggle
        self.chk_row_highlight.Parent = grp_props

        # ADDED: Row-match drop list ON/OFF (while typing in an editable cell)
        self.chk_row_match = CheckBox(Text="Row Match", Location=Point(170, 162), Size=Size(95, 24))
        self.chk_row_match.CheckedChanged += self.OnRowMatchToggle
        self.chk_row_match.Parent = grp_props
        self.cb_rm_mode = ComboBox(Location=Point(270, 163), Size=Size(140, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        self.cb_rm_mode.Items.Add("Value only")
        self.cb_rm_mode.Items.Add("Parameter = Value")
        self.cb_rm_mode.Items.Add("Grid view (table)")
        self.cb_rm_mode.SelectedIndex = 1
        self.cb_rm_mode.SelectedIndexChanged += self.OnRowMatchModeChanged
        self.cb_rm_mode.Parent = grp_props

        self.cb_rm_size = ComboBox(Location=Point(415, 163), Size=Size(75, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        self.cb_rm_size.Items.Add("Normal")
        self.cb_rm_size.Items.Add("Large")
        self.cb_rm_size.Items.Add("X-Large")
        self.cb_rm_size.SelectedIndex = 0
        self.cb_rm_size.SelectedIndexChanged += self.OnRowMatchSizeChanged
        self.cb_rm_size.Parent = grp_props

        pnl_bottom.Controls.Add(grp_props)

        grp_tools = GroupBox(Text="Data Tools, Formulas, Validation & Processing", Location=Point(510, 0), Size=Size(1250, 195))
        grp_tools.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right

        self.btn_nearest_finder = Button(Text="Nearest Element", Location=Point(15, 22), Size=Size(135, 30), BackColor=Color.LightSkyBlue)
        self.btn_nearest_finder.Click += self.OpenNearestElementFinder
        self.btn_nearest_finder.Parent = grp_tools

        self.btn_multi_extractor = Button(Text="Multi-Col Extract", Location=Point(158, 22), Size=Size(135, 30), BackColor=Color.LightGreen)
        self.btn_multi_extractor.Font = Font(self.btn_multi_extractor.Font, FontStyle.Bold)
        self.btn_multi_extractor.Click += self.OpenMultiColumnExtractor
        self.btn_multi_extractor.Parent = grp_tools

        self.btn_regex_rule = Button(Text="Regex Rules", Location=Point(301, 22), Size=Size(115, 30), BackColor=Color.LightSkyBlue)
        self.btn_regex_rule.Click += self.OpenRegexValidator
        self.btn_regex_rule.Parent = grp_tools

        self.btn_serial_tags = Button(Text="Show Serial Tags", Location=Point(424, 22), Size=Size(130, 30), BackColor=Color.Khaki)
        self.btn_serial_tags.Font = Font(self.btn_serial_tags.Font, FontStyle.Bold)
        self.btn_serial_tags.Click += self.ShowTemporarySerialNumbers
        self.btn_serial_tags.Parent = grp_tools

        Label(Text="Duplicates:", Location=Point(565, 27), Size=Size(65, 20)).Parent = grp_tools
        self.cb_dup = ComboBox(Location=Point(635, 24), Size=Size(185, 24), DropDownStyle=ComboBoxStyle.DropDownList)
        self.cb_dup.Parent = grp_tools

        self.btn_dup = Button(Text="Check", Location=Point(828, 22), Size=Size(88, 30))
        self.btn_dup.Click += self.HighlightDuplicates
        self.btn_dup.Parent = grp_tools

        self.btn_find_replace = Button(Text="Find & Replace...", Location=Point(15, 60), Size=Size(135, 30), BackColor=Color.LightYellow)
        self.btn_find_replace.Click += lambda s, e: self.OpenFindReplace(selection_only=False)
        self.btn_find_replace.Parent = grp_tools

        self.btn_split_editor = Button(Text="Text to Columns", Location=Point(158, 60), Size=Size(135, 30), BackColor=Color.LightSkyBlue)
        self.btn_split_editor.Font = Font(self.btn_split_editor.Font, FontStyle.Bold)
        self.btn_split_editor.Click += self.OpenTextToColumns
        self.btn_split_editor.Parent = grp_tools

        self.btn_add_col = Button(Text="+ Add Column", Location=Point(301, 60), Size=Size(115, 30), BackColor=Color.LightGreen)
        self.btn_add_col.Click += self.AddNewCustomColumn
        self.btn_add_col.Parent = grp_tools

        self.btn_del_col = Button(Text="- Delete Col", Location=Point(424, 60), Size=Size(110, 30), BackColor=Color.LightSalmon)
        self.btn_del_col.Click += self.DeleteSelectedColumn
        self.btn_del_col.Parent = grp_tools

        self.btn_hi = Button(Text="Highlight", Location=Point(542, 60), Size=Size(85, 30))
        self.btn_hi.Click += self.HighlightCell
        self.btn_hi.Parent = grp_tools

        self.btn_clear_hi = Button(Text="Clear Hi", Location=Point(635, 60), Size=Size(85, 30))
        self.btn_clear_hi.Click += self.ClearCellHighlight
        self.btn_clear_hi.Parent = grp_tools

        # ADDED: two zoom commands (regular zoom in current view / pick a view first)
        self.btn_zoom_cur = Button(Text="Zoom", Location=Point(728, 60), Size=Size(90, 30), BackColor=Color.LightSkyBlue)
        self.btn_zoom_cur.Click += self.ZoomToSelectedElementCurrent
        self.btn_zoom_cur.Parent = grp_tools
        self.btn_zoom_pick = Button(Text="Zoom + Pick View", Location=Point(822, 60), Size=Size(112, 30), BackColor=Color.LightSkyBlue)
        self.btn_zoom_pick.Click += self.ZoomToSelectedElement
        self.btn_zoom_pick.Parent = grp_tools

        # ADDED: two image boxes on the right side of this group.
        # Use self.LoadImageIntoBox(self.pic_image1, "path or URL") to fill them.
        lbl_i1 = Label(Text="Image 1", Location=Point(945, 16), Size=Size(140, 16))
        lbl_i1.Anchor = AnchorStyles.Top | AnchorStyles.Right
        lbl_i1.Parent = grp_tools
        self.pic_image1 = PictureBox(Location=Point(945, 34), Size=Size(140, 150))
        self.pic_image1.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle
        self.pic_image1.SizeMode = PictureBoxSizeMode.Zoom
        self.pic_image1.Anchor = AnchorStyles.Top | AnchorStyles.Right
        self.pic_image1.Parent = grp_tools
        lbl_i2 = Label(Text="Image 2", Location=Point(1097, 16), Size=Size(140, 16))
        lbl_i2.Anchor = AnchorStyles.Top | AnchorStyles.Right
        lbl_i2.Parent = grp_tools
        self.pic_image2 = PictureBox(Location=Point(1097, 34), Size=Size(140, 150))
        self.pic_image2.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle
        self.pic_image2.SizeMode = PictureBoxSizeMode.Zoom
        self.pic_image2.Anchor = AnchorStyles.Top | AnchorStyles.Right
        self.pic_image2.Parent = grp_tools

        for _n, _pb in ((1, self.pic_image1), (2, self.pic_image2)):
            _pb.Cursor = Cursors.Hand
            _pb.BackColor = Color.WhiteSmoke
            _pb.Click += (lambda sn, ev, n=_n: self.BrowseImageForBox(n))
            _cm = System.Windows.Forms.ContextMenuStrip()
            _mi_change = System.Windows.Forms.ToolStripMenuItem("Choose / Change Image...")
            _mi_change.Click += (lambda sn, ev, n=_n: self.BrowseImageForBox(n))
            _cm.Items.Add(_mi_change)
            _mi_clear = System.Windows.Forms.ToolStripMenuItem("Clear Image")
            _mi_clear.Click += (lambda sn, ev, n=_n: self.ClearImageBox(n))
            _cm.Items.Add(_mi_clear)
            _pb.ContextMenuStrip = _cm
        self.image_tip = System.Windows.Forms.ToolTip()
        self.image_tip.SetToolTip(self.pic_image1, "Click to browse for Image 1 (right-click for more)")
        self.image_tip.SetToolTip(self.pic_image2, "Click to browse for Image 2 (right-click for more)")

        self.btn_grouping = Button(Text="Row Grouping \u25be", Location=Point(15, 147), Size=Size(150, 34), BackColor=Color.Khaki)
        self.btn_grouping.Click += self.OpenGroupingMenu
        self.btn_grouping.Parent = grp_tools

        self.btn_compare = Button(Text="Compare 2 Files...", Location=Point(175, 147), Size=Size(160, 34), BackColor=Color.LightCyan)
        self.btn_compare.Font = Font(self.btn_compare.Font, FontStyle.Bold)
        self.btn_compare.Click += self.OpenFileCompare
        self.btn_compare.Parent = grp_tools

        self.btn_summary = Button(Text="Data Summary...", Location=Point(345, 147), Size=Size(150, 34), BackColor=Color.LightGoldenrodYellow)
        self.btn_summary.Font = Font(self.btn_summary.Font, FontStyle.Bold)
        self.btn_summary.Click += self.OpenDataSummary
        self.btn_summary.Parent = grp_tools

        self.btn_formulas = Button(Text="Formulas (fx)...", Location=Point(505, 147), Size=Size(150, 34), BackColor=Color.Thistle)
        self.btn_formulas.Font = Font(self.btn_formulas.Font, FontStyle.Bold)
        self.btn_formulas.Click += self.OpenFormulaManager
        self.btn_formulas.Parent = grp_tools

        self.btn_apply = Button(Text="Push Changes to Revit Model", Location=Point(15, 100), Size=Size(380, 42), BackColor=Color.LightGreen)
        self.btn_apply.Font = Font(self.btn_apply.Font, FontStyle.Bold)
        self.btn_apply.Click += self.ApplyToRevit
        self.btn_apply.Parent = grp_tools

        self.btn_csv = Button(Text="Export to Excel / CSV", Location=Point(403, 100), Size=Size(250, 42), BackColor=Color.LightSkyBlue)
        self.btn_csv.Click += self.ExportToExcel
        self.btn_csv.Parent = grp_tools

        self.btn_quit = Button(Text="Close Application", Location=Point(660, 100), Size=Size(256, 42), BackColor=Color.LightCoral)
        self.btn_quit.Click += lambda s, e: self.Close()
        self.btn_quit.Parent = grp_tools
        pnl_bottom.Controls.Add(grp_tools)

        # DESIGNED BY FOOTER LABEL
        self.lbl_designed_by = Label()
        self.lbl_designed_by.Location = Point(5, 202)
        self.lbl_designed_by.Size = Size(1430, 58)
        self.lbl_designed_by.Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        self.lbl_designed_by.Font = Font("Segoe UI", 8.5, FontStyle.Regular)
        self.lbl_designed_by.ForeColor = Color.DarkSlateGray
        self.lbl_designed_by.Text = (
            "DESIGNED BY : THAJUDEEN MUHAMMAD NIZAR | "
            "NO : 49/66, ST LAZARUS RD, DENIYA WATHTHA, NEGOMBO, SRI LANKA | "
            "CONTACT : +94 76 214 2843 | MAIL : TMNIZAR1982@GMAIL.COM"
        )
        pnl_bottom.Controls.Add(self.lbl_designed_by)

        # Enhanced Context Menu with Column/Row Visibility & Freezing & Styling
        self.grid_menu = System.Windows.Forms.ContextMenuStrip()

        menu_sort_asc = System.Windows.Forms.ToolStripMenuItem("Sort Column Ascending")
        menu_sort_asc.Click += lambda s, e: self.SortCurrentColumn(ascending=True)
        self.grid_menu.Items.Add(menu_sort_asc)

        menu_sort_desc = System.Windows.Forms.ToolStripMenuItem("Sort Column Descending")
        menu_sort_desc.Click += lambda s, e: self.SortCurrentColumn(ascending=False)
        self.grid_menu.Items.Add(menu_sort_desc)

        self.grid_menu.Items.Add("-")

        # Column Display Controls
        menu_freeze_col = System.Windows.Forms.ToolStripMenuItem("Freeze Column")
        menu_freeze_col.Click += self.FreezeCurrentColumn
        self.grid_menu.Items.Add(menu_freeze_col)

        menu_unfreeze_cols = System.Windows.Forms.ToolStripMenuItem("Unfreeze All Columns")
        menu_unfreeze_cols.Click += self.UnfreezeAllColumns
        self.grid_menu.Items.Add(menu_unfreeze_cols)

        menu_hide_col = System.Windows.Forms.ToolStripMenuItem("Hide Column")
        menu_hide_col.Click += self.HideCurrentColumn
        self.grid_menu.Items.Add(menu_hide_col)

        menu_show_cols = System.Windows.Forms.ToolStripMenuItem("Show All Hidden Columns")
        menu_show_cols.Click += self.ShowAllColumns
        self.grid_menu.Items.Add(menu_show_cols)

        self.grid_menu.Items.Add("-")

        # Row Display Controls
        menu_freeze_row = System.Windows.Forms.ToolStripMenuItem("Freeze Row")
        menu_freeze_row.Click += self.FreezeCurrentRow
        self.grid_menu.Items.Add(menu_freeze_row)

        menu_unfreeze_rows = System.Windows.Forms.ToolStripMenuItem("Unfreeze All Rows")
        menu_unfreeze_rows.Click += self.UnfreezeAllRows
        self.grid_menu.Items.Add(menu_unfreeze_rows)

        menu_hide_row = System.Windows.Forms.ToolStripMenuItem("Hide Row")
        menu_hide_row.Click += self.HideCurrentRow
        self.grid_menu.Items.Add(menu_hide_row)

        menu_show_rows = System.Windows.Forms.ToolStripMenuItem("Show All Hidden Rows")
        menu_show_rows.Click += self.ShowAllRows
        self.grid_menu.Items.Add(menu_show_rows)

        self.grid_menu.Items.Add("-")

        # Column Color & Text Formatting
        menu_style_col = System.Windows.Forms.ToolStripMenuItem("Format Column (Color & Font)...")
        menu_style_col.Click += self.FormatColumnStyle
        self.grid_menu.Items.Add(menu_style_col)

        menu_reset_style = System.Windows.Forms.ToolStripMenuItem("Reset Column Formatting")
        menu_reset_style.Click += self.ResetColumnStyle
        self.grid_menu.Items.Add(menu_reset_style)

        self.grid_menu.Items.Add("-")

        menu_near = System.Windows.Forms.ToolStripMenuItem("Identify Nearest Element...")
        menu_near.Font = Font(menu_near.Font, FontStyle.Bold)
        menu_near.Click += self.OpenNearestElementFinder
        self.grid_menu.Items.Add(menu_near)

        menu_multi = System.Windows.Forms.ToolStripMenuItem("Extract & Combine Multi-Cols (Formula Builder)...")
        menu_multi.Click += self.OpenMultiColumnExtractor
        self.grid_menu.Items.Add(menu_multi)

        menu_split = System.Windows.Forms.ToolStripMenuItem("Split / Edit Column (Text to Columns)...")
        menu_split.Click += self.OpenTextToColumns
        self.grid_menu.Items.Add(menu_split)

        menu_filter = System.Windows.Forms.ToolStripMenuItem("Excel Filter on this Column")
        menu_filter.Click += self.OpenFilterForCurrentCell
        self.grid_menu.Items.Add(menu_filter)

        menu_regex = System.Windows.Forms.ToolStripMenuItem("Automated Regex Validation Rules...")
        menu_regex.Click += self.OpenRegexValidator
        self.grid_menu.Items.Add(menu_regex)

        menu_add_col = System.Windows.Forms.ToolStripMenuItem("Add New Column...")
        menu_add_col.Click += self.AddNewCustomColumn
        self.grid_menu.Items.Add(menu_add_col)

        menu_group_col = System.Windows.Forms.ToolStripMenuItem("Group Rows By This Column (toggle)")
        menu_group_col.Click += self.ToggleGroupByCurrentColumn
        self.grid_menu.Items.Add(menu_group_col)

        menu_ungroup_all = System.Windows.Forms.ToolStripMenuItem("Clear All Column Grouping")
        menu_ungroup_all.Click += self.ClearAllGrouping
        self.grid_menu.Items.Add(menu_ungroup_all)

        self.grid_menu.Items.Add("-")

        menu_group_sel = System.Windows.Forms.ToolStripMenuItem("Group Selected Rows (collapsible)...")
        menu_group_sel.Font = Font(menu_group_sel.Font, FontStyle.Bold)
        menu_group_sel.Click += self.GroupSelectedRows
        self.grid_menu.Items.Add(menu_group_sel)

        menu_ungroup_this = System.Windows.Forms.ToolStripMenuItem("Ungroup This Group / Selected Rows")
        menu_ungroup_this.Click += self.UngroupSelected
        self.grid_menu.Items.Add(menu_ungroup_this)

        menu_ungroup_all_manual = System.Windows.Forms.ToolStripMenuItem("Ungroup ALL Manual Groups")
        menu_ungroup_all_manual.Click += self.UngroupAll
        self.grid_menu.Items.Add(menu_ungroup_all_manual)

        menu_group_rule = System.Windows.Forms.ToolStripMenuItem("Group By Rule...")
        menu_group_rule.Click += self.OpenGroupByRule
        self.grid_menu.Items.Add(menu_group_rule)

        menu_fx_ctx = System.Windows.Forms.ToolStripMenuItem("Formulas (fx)...")
        menu_fx_ctx.Click += self.OpenFormulaManager
        self.grid_menu.Items.Add(menu_fx_ctx)

        menu_summary_ctx = System.Windows.Forms.ToolStripMenuItem("Data Summary...")
        menu_summary_ctx.Click += self.OpenDataSummary
        self.grid_menu.Items.Add(menu_summary_ctx)

        menu_del_col = System.Windows.Forms.ToolStripMenuItem("Delete This Column")
        menu_del_col.Click += self.DeleteSelectedColumn
        self.grid_menu.Items.Add(menu_del_col)

        self.grid_menu.Items.Add("-")

        menu_add_prefix_suffix = System.Windows.Forms.ToolStripMenuItem("Add Prefix / Suffix to Selection...")
        menu_add_prefix_suffix.Click += self.AddPrefixSuffixToSelection
        self.grid_menu.Items.Add(menu_add_prefix_suffix)

        menu_find_select = System.Windows.Forms.ToolStripMenuItem("Find & Select in Selection...")
        menu_find_select.Click += lambda s, e: self.OpenFindReplace(selection_only=True)
        self.grid_menu.Items.Add(menu_find_select)

        menu_fr_selection = System.Windows.Forms.ToolStripMenuItem("Find and Replace in Selection...")
        menu_fr_selection.Click += lambda s, e: self.OpenFindReplace(selection_only=True)
        self.grid_menu.Items.Add(menu_fr_selection)

        menu_fr = System.Windows.Forms.ToolStripMenuItem("Find and Replace / Select (All)...")
        menu_fr.Click += lambda s, e: self.OpenFindReplace(selection_only=False)
        self.grid_menu.Items.Add(menu_fr)

        self.grid_menu.Items.Add("-")

        menu_undo = System.Windows.Forms.ToolStripMenuItem("Undo (Ctrl+Z)")
        menu_undo.Click += self.Undo
        self.grid_menu.Items.Add(menu_undo)

        menu_redo = System.Windows.Forms.ToolStripMenuItem("Redo (Ctrl+Y)")
        menu_redo.Click += self.Redo
        self.grid_menu.Items.Add(menu_redo)

        self.grid_menu.Items.Add("-")

        menu_zoom = System.Windows.Forms.ToolStripMenuItem("Zoom In To Element (Current View)")
        menu_zoom.Click += self.ZoomToSelectedElementCurrent
        self.grid_menu.Items.Add(menu_zoom)

        menu_zoom_pick = System.Windows.Forms.ToolStripMenuItem("Zoom In To Element (Pick View...)")
        menu_zoom_pick.Click += self.ZoomToSelectedElement
        self.grid_menu.Items.Add(menu_zoom_pick)

        menu_rm_ctx = System.Windows.Forms.ToolStripMenuItem("Toggle Row Match List (ON/OFF)")
        menu_rm_ctx.Click += lambda s, e: self.ToggleRowMatch()
        self.grid_menu.Items.Add(menu_rm_ctx)

        menu_select = System.Windows.Forms.ToolStripMenuItem("Select In Revit")
        menu_select.Click += self.SelectInRevit
        self.grid_menu.Items.Add(menu_select)

        self.grid_menu.Items.Add("-")

        menu_copy = System.Windows.Forms.ToolStripMenuItem("Copy Cell/Row")
        menu_copy.Click += lambda s, e: Clipboard.SetDataObject(self.grid.GetClipboardContent())
        self.grid_menu.Items.Add(menu_copy)

        menu_paste = System.Windows.Forms.ToolStripMenuItem("Paste Text")
        menu_paste.Click += lambda s, e: self.PasteFromClipboard()
        self.grid_menu.Items.Add(menu_paste)

        menu_edit = System.Windows.Forms.ToolStripMenuItem("Edit Cell")
        menu_edit.Click += self.MenuEdit
        self.grid_menu.Items.Add(menu_edit)

        self.grid.ContextMenuStrip = self.grid_menu

        # ======================================================
        # ADDED: Top menu bar (File / Edit / View / Scope / Tools)
        # mirroring the existing buttons (same handlers, no logic
        # changes), plus a switch to choose which arrangement
        # (Classic full-panel layout, or Compact menu layout) is shown.
        # ======================================================
        MENU_OFFSET = 30
        self.pnl_top.Top += MENU_OFFSET
        self.grid.Top += MENU_OFFSET
        self.pnl_bottom.Top += MENU_OFFSET
        self.Height += MENU_OFFSET
        try:
            self.MinimumSize = Size(self.MinimumSize.Width, self.MinimumSize.Height + MENU_OFFSET)
        except Exception:
            pass

        self._classic_grid_top = self.grid.Top
        self._classic_grid_height = self.grid.Height
        self._classic_grid_left = self.grid.Left
        self._classic_grid_width = self.grid.Width

        self.menu_strip = System.Windows.Forms.MenuStrip()
        self.menu_strip.Dock = System.Windows.Forms.DockStyle.Top

        # --- File menu ---
        menu_file = System.Windows.Forms.ToolStripMenuItem("File")
        mi = System.Windows.Forms.ToolStripMenuItem("Select Types / Params (New Extraction)...")
        mi.Click += self.OpenBulkSelection
        menu_file.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Import Excel / CSV...")
        mi.Click += self.ImportExcelOrCsv
        menu_file.DropDownItems.Add(mi)
        menu_file.DropDownItems.Add("-")
        mi = System.Windows.Forms.ToolStripMenuItem("Save Settings...")
        mi.Click += self.SaveConfigFile
        menu_file.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Load Settings...")
        mi.Click += self.LoadConfigFile
        menu_file.DropDownItems.Add(mi)
        menu_file.DropDownItems.Add("-")
        mi = System.Windows.Forms.ToolStripMenuItem("Export to Excel / CSV...")
        mi.Click += self.ExportToExcel
        menu_file.DropDownItems.Add(mi)
        menu_file.DropDownItems.Add("-")
        mi = System.Windows.Forms.ToolStripMenuItem("Reset Memory")
        mi.Click += self.ClearBulkState
        menu_file.DropDownItems.Add(mi)
        menu_file.DropDownItems.Add("-")
        mi = System.Windows.Forms.ToolStripMenuItem("Close Application")
        mi.Click += lambda s, e: self.Close()
        menu_file.DropDownItems.Add(mi)
        self.menu_strip.Items.Add(menu_file)

        # --- Edit menu ---
        menu_edit = System.Windows.Forms.ToolStripMenuItem("Edit")
        mi = System.Windows.Forms.ToolStripMenuItem("Undo")
        mi.Click += self.Undo
        menu_edit.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Redo")
        mi.Click += self.Redo
        menu_edit.DropDownItems.Add(mi)
        menu_edit.DropDownItems.Add("-")
        mi = System.Windows.Forms.ToolStripMenuItem("Find and Replace / Select (All)...")
        mi.Click += lambda s, e: self.OpenFindReplace(selection_only=False)
        menu_edit.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Find and Replace in Selection...")
        mi.Click += lambda s, e: self.OpenFindReplace(selection_only=True)
        menu_edit.DropDownItems.Add(mi)
        menu_edit.DropDownItems.Add("-")
        mi = System.Windows.Forms.ToolStripMenuItem("Add Prefix / Suffix to Selection...")
        mi.Click += self.AddPrefixSuffixToSelection
        menu_edit.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Add New Column...")
        mi.Click += self.AddNewCustomColumn
        menu_edit.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Delete This Column")
        mi.Click += self.DeleteSelectedColumn
        menu_edit.DropDownItems.Add(mi)
        menu_edit.DropDownItems.Add("-")
        mi = System.Windows.Forms.ToolStripMenuItem("Copy Cell/Row")
        mi.Click += lambda s, e: Clipboard.SetDataObject(self.grid.GetClipboardContent())
        menu_edit.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Paste Text")
        mi.Click += lambda s, e: self.PasteFromClipboard()
        menu_edit.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Delete Selected Cells")
        mi.Click += lambda s, e: self.DeleteSelectedCells()
        menu_edit.DropDownItems.Add(mi)
        self.menu_strip.Items.Add(menu_edit)

        # --- View menu ---
        menu_view = System.Windows.Forms.ToolStripMenuItem("View")
        mi = System.Windows.Forms.ToolStripMenuItem("Colors and Grouping...")
        mi.Click += self.OpenGridSettings
        menu_view.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Auto-Fit Columns")
        mi.Click += lambda s, e: self.grid.AutoResizeColumns()
        menu_view.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Increase Font Size (A+)")
        mi.Click += lambda s, e: self.AdjustGridFontSize(1.0)
        menu_view.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Decrease Font Size (A-)")
        mi.Click += lambda s, e: self.AdjustGridFontSize(-1.0)
        menu_view.DropDownItems.Add(mi)
        menu_view.DropDownItems.Add("-")
        mi = System.Windows.Forms.ToolStripMenuItem("Clear All Filters")
        mi.Click += self.ResetAllColumnFilters
        menu_view.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Show All Hidden Columns")
        mi.Click += self.ShowAllColumns
        menu_view.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Show All Hidden Rows")
        mi.Click += self.ShowAllRows
        menu_view.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Unfreeze All Columns")
        mi.Click += self.UnfreezeAllColumns
        menu_view.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Unfreeze All Rows")
        mi.Click += self.UnfreezeAllRows
        menu_view.DropDownItems.Add(mi)
        menu_view.DropDownItems.Add("-")
        self.menu_item_row_highlight = System.Windows.Forms.ToolStripMenuItem("Highlight Selected Row (Temporary)")
        self.menu_item_row_highlight.CheckOnClick = True
        self.menu_item_row_highlight.CheckedChanged += self.OnRowHighlightMenuToggle
        menu_view.DropDownItems.Add(self.menu_item_row_highlight)
        self.menu_item_row_match = System.Windows.Forms.ToolStripMenuItem("Row Match List While Typing (ON/OFF)")
        self.menu_item_row_match.CheckOnClick = True
        self.menu_item_row_match.CheckedChanged += self.OnRowMatchMenuToggle
        menu_view.DropDownItems.Add(self.menu_item_row_match)
        self.menu_item_sync_selection = System.Windows.Forms.ToolStripMenuItem("Highlight Revit Selection In Grid")
        self.menu_item_sync_selection.CheckOnClick = True
        self.menu_item_sync_selection.Checked = True
        self.menu_item_sync_selection.CheckedChanged += self.OnSyncSelectionToggle
        menu_view.DropDownItems.Add(self.menu_item_sync_selection)
        menu_rm_disp = System.Windows.Forms.ToolStripMenuItem("Row Match Display")
        self.menu_rm_modes = []
        for _i, _t in enumerate(["Show Value Only", "Show Parameter Name = Value", "Show Grid View (table)"]):
            _mi = System.Windows.Forms.ToolStripMenuItem(_t)
            _mi.Click += (lambda s, e, n=_i: setattr(self.cb_rm_mode, 'SelectedIndex', n))
            menu_rm_disp.DropDownItems.Add(_mi)
            self.menu_rm_modes.append(_mi)
        menu_view.DropDownItems.Add(menu_rm_disp)
        menu_view.DropDownItems.Add("-")
        menu_layout = System.Windows.Forms.ToolStripMenuItem("Window Arrangement")
        self.menu_item_layout_classic = System.Windows.Forms.ToolStripMenuItem("Full Panel Layout (Classic)")
        self.menu_item_layout_classic.Checked = True
        self.menu_item_layout_classic.Click += lambda s, e: self.SetLayoutMode("classic")
        menu_layout.DropDownItems.Add(self.menu_item_layout_classic)
        self.menu_item_layout_compact = System.Windows.Forms.ToolStripMenuItem("Compact Menu Layout")
        self.menu_item_layout_compact.Click += lambda s, e: self.SetLayoutMode("menu")
        menu_layout.DropDownItems.Add(self.menu_item_layout_compact)
        menu_view.DropDownItems.Add(menu_layout)
        self.menu_strip.Items.Add(menu_view)

        # --- Scope menu ---
        menu_scope = System.Windows.Forms.ToolStripMenuItem("Scope")
        mi = System.Windows.Forms.ToolStripMenuItem("Entire Project")
        mi.Click += lambda s, e: setattr(self.rb_scope_entire, 'Checked', True)
        menu_scope.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Current View")
        mi.Click += lambda s, e: setattr(self.rb_scope_view, 'Checked', True)
        menu_scope.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Selected Only")
        mi.Click += lambda s, e: setattr(self.rb_scope_selected, 'Checked', True)
        menu_scope.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("By Level...")
        mi.Click += self.OpenLevelSelector
        menu_scope.DropDownItems.Add(mi)
        menu_scope.DropDownItems.Add("-")
        mi = System.Windows.Forms.ToolStripMenuItem("Select Categories...")
        mi.Click += self.OpenCategorySelector
        menu_scope.DropDownItems.Add(mi)
        self.menu_strip.Items.Add(menu_scope)

        # --- Tools menu ---
        menu_tools = System.Windows.Forms.ToolStripMenuItem("Tools")
        mi = System.Windows.Forms.ToolStripMenuItem("Tag Generator...")
        mi.Click += self.OpenTagGenerator
        menu_tools.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Nearest Element...")
        mi.Click += self.OpenNearestElementFinder
        menu_tools.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Multi-Column Extract...")
        mi.Click += self.OpenMultiColumnExtractor
        menu_tools.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Regex Validation Rules...")
        mi.Click += self.OpenRegexValidator
        menu_tools.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Batch Filter (Multi-Value)...")
        mi.Click += self.OpenMultiValueFilter
        menu_tools.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Text to Columns...")
        mi.Click += self.OpenTextToColumns
        menu_tools.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Show Serial Tags (Temporary)...")
        mi.Click += self.ShowTemporarySerialNumbers
        menu_tools.DropDownItems.Add(mi)
        menu_tools.DropDownItems.Add("-")
        mi = System.Windows.Forms.ToolStripMenuItem("Zoom To Element (Current View)")
        mi.Click += self.ZoomToSelectedElementCurrent
        menu_tools.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Zoom To Element (Pick View...)")
        mi.Click += self.ZoomToSelectedElement
        menu_tools.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Select In Revit")
        mi.Click += self.SelectInRevit
        menu_tools.DropDownItems.Add(mi)
        menu_tools.DropDownItems.Add("-")
        mi = System.Windows.Forms.ToolStripMenuItem("Check Duplicates")
        mi.Click += self.HighlightDuplicates
        menu_tools.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Sync / Refresh Data")
        mi.Click += self.RefreshData
        menu_tools.DropDownItems.Add(mi)
        menu_tools.DropDownItems.Add("-")
        mi = System.Windows.Forms.ToolStripMenuItem("Push Changes to Revit Model")
        mi.Click += self.ApplyToRevit
        menu_tools.DropDownItems.Add(mi)
        menu_tools.DropDownItems.Add("-")
        mi = System.Windows.Forms.ToolStripMenuItem("Parameter Handler...")
        mi.Font = Font(mi.Font, FontStyle.Bold)
        mi.Click += self.OpenParameterHandler
        menu_tools.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Formulas (fx)...  (Ctrl+Shift+X)")
        mi.Font = Font(mi.Font, FontStyle.Bold)
        mi.Click += self.OpenFormulaManager
        menu_tools.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Data Summary...  (Ctrl+Shift+D)")
        mi.Font = Font(mi.Font, FontStyle.Bold)
        mi.Click += self.OpenDataSummary
        menu_tools.DropDownItems.Add(mi)
        mi = System.Windows.Forms.ToolStripMenuItem("Compare 2 Files...")
        mi.Font = Font(mi.Font, FontStyle.Bold)
        mi.Click += self.OpenFileCompare
        menu_tools.DropDownItems.Add(mi)
        self.menu_strip.Items.Add(menu_tools)

        # --- Added: two always-visible arrangement buttons, right-aligned in the menu bar ---
        self.btn_theme2 = System.Windows.Forms.ToolStripButton("Theme 2 (Full Panels)")
        self.btn_theme2.DisplayStyle = System.Windows.Forms.ToolStripItemDisplayStyle.Text
        self.btn_theme2.Alignment = System.Windows.Forms.ToolStripItemAlignment.Right
        self.btn_theme2.Click += lambda s, e: self.SetLayoutMode("classic")
        self.menu_strip.Items.Add(self.btn_theme2)

        self.btn_theme1 = System.Windows.Forms.ToolStripButton("Theme 1 (Max Grid)")
        self.btn_theme1.DisplayStyle = System.Windows.Forms.ToolStripItemDisplayStyle.Text
        self.btn_theme1.Alignment = System.Windows.Forms.ToolStripItemAlignment.Right
        self.btn_theme1.Click += lambda s, e: self.SetLayoutMode("menu")
        self.menu_strip.Items.Add(self.btn_theme1)

        # --- Help menu ---
        menu_help = System.Windows.Forms.ToolStripMenuItem("Help")
        mi = System.Windows.Forms.ToolStripMenuItem("Shortcuts && Options (F1)")
        mi.Click += self.OpenShortcutsHelp
        menu_help.DropDownItems.Add(mi)
        self.menu_strip.Items.Add(menu_help)

        self.Controls.Add(self.menu_strip)
        self.MainMenuStrip = self.menu_strip

        # Make F1 / F5 and all Ctrl-shortcuts work even when the grid
        # itself does not have input focus.
        # Only F1/F5 are caught at the form level (so they work regardless of
        # which control has focus). All Ctrl+ shortcuts stay on the grid's own
        # KeyDown below, so they don't fire twice when the grid has focus.
        self.KeyPreview = True
        self.KeyDown += self.OnFormKeyDown
        self.Resize += self.OnFormResize

        self.current_elem_id = None
        self.current_row_index = -1

    # ----------------------------------------------------
    # TYPING AUTO-COMPLETE SUGGESTIONS
    # ----------------------------------------------------
    def OnEditingControlShowing(self, sender, e):
        if isinstance(e.Control, TextBox):
            txt = e.Control
            self.AttachRowMatch(txt)
            if self.row_match_enabled:
                txt.AutoCompleteMode = getattr(AutoCompleteMode, "None")
                return
            curr_c = self.grid.CurrentCell.ColumnIndex if self.grid.CurrentCell else -1
            if curr_c >= 0:
                col_name = self.grid.Columns[curr_c].Name.replace(" [Filtered]", "").strip()
                auto_source = AutoCompleteStringCollection()
                if col_name in self.master_headers:
                    m_idx = self.master_headers.index(col_name)
                    unique_vals = set()
                    for r in self.master_rows:
                        if m_idx < len(r) and r[m_idx]:
                            s_val = str(r[m_idx]).strip()
                            if s_val and s_val not in unique_vals:
                                unique_vals.add(s_val)
                                auto_source.Add(s_val)
                txt.AutoCompleteMode = AutoCompleteMode.SuggestAppend
                txt.AutoCompleteSource = AutoCompleteSource.CustomSource
                txt.AutoCompleteCustomSource = auto_source
            else:
                txt.AutoCompleteMode = getattr(AutoCompleteMode, "None")

    # ----------------------------------------------------
    # ROW MATCH DROP LIST (ON/OFF) - proposes existing rows while typing
    # ----------------------------------------------------
    def OnRowMatchToggle(self, sender, event):
        self.row_match_enabled = self.chk_row_match.Checked
        if hasattr(self, 'menu_item_row_match') and self.menu_item_row_match.Checked != self.row_match_enabled:
            self.menu_item_row_match.Checked = self.row_match_enabled
        if not self.row_match_enabled:
            self.RowMatchHide()

    def OnRowMatchMenuToggle(self, sender, event):
        if hasattr(self, 'chk_row_match') and self.chk_row_match.Checked != self.menu_item_row_match.Checked:
            self.chk_row_match.Checked = self.menu_item_row_match.Checked

    def OnRowMatchModeChanged(self, sender, event):
        try:
            for i, mi in enumerate(self.menu_rm_modes):
                mi.Checked = (i == self.cb_rm_mode.SelectedIndex)
        except Exception:
            pass
        self.RowMatchHide()

    def ToggleRowMatch(self):
        self.chk_row_match.Checked = not self.chk_row_match.Checked

    def GetEditableHeaders(self):
        return [h for h in self.master_headers if h != "Serial No" and not self.IsHeaderReadOnly(h)]

    def OnRowMatchSizeChanged(self, sender, event):
        try:
            sel = self.cb_rm_size.SelectedIndex
        except Exception:
            sel = 0
        self._rm_size_rows = [14, 25, 45][sel] if 0 <= sel <= 2 else 14
        self._rm_size_extra_w = [0, 150, 320][sel] if 0 <= sel <= 2 else 0

    def RowMatchHide(self):
        try:
            if self._rm_popup is not None:
                self._rm_popup.Close()
        except Exception:
            pass

    def AttachRowMatch(self, txt):
        try:
            cc = self.grid.CurrentCell
            if cc is None:
                self._rm_row = -1
                return
            self._rm_row = cc.RowIndex
            self._rm_col = cc.ColumnIndex
            self._rm_colname = self.grid.Columns[cc.ColumnIndex].Name.replace(" [Filtered]", "").strip()
            key = id(txt)
            if key not in self._rm_hooked:
                self._rm_hooked.add(key)
                txt.TextChanged += self.OnRowMatchTextChanged
        except Exception:
            pass

    def OnRowMatchCellEndEdit(self, sender, e):
        # The popup is a real ToolStripDropDown now (not a plain child control of
        # the grid), so a click on one of its items is fully processed - including
        # applying the match and closing the popup - before this handler can run.
        # No bounds-check juggling needed any more; it's always safe to just hide.
        self.RowMatchHide()
        self._rm_row = -1

    def EnsureRowMatchPopup(self):
        if self._rm_popup is not None:
            return
        lb = ListBox()
        lb.Font = Font("Segoe UI", 9)
        lb.HorizontalScrollbar = True
        lb.IntegralHeight = False
        lb.BorderStyle = getattr(System.Windows.Forms.BorderStyle, "None")
        lb.Click += self.OnRowMatchListClick
        self._rm_list = lb

        host = System.Windows.Forms.ToolStripControlHost(lb)
        host.AutoSize = False
        host.Margin = System.Windows.Forms.Padding(0)
        host.Padding = System.Windows.Forms.Padding(0)
        self._rm_host = host

        popup = ToolStripDropDown()
        popup.Padding = System.Windows.Forms.Padding(1)
        popup.AutoClose = True
        popup.Items.Add(host)
        self._rm_popup = popup

    def OnRowMatchTextChanged(self, sender, e):
        try:
            if not self.row_match_enabled or self._rm_row < 0 or not self.master_rows:
                return
            if self._rm_row >= self.grid.Rows.Count:
                return
            if not self.grid.Rows[self._rm_row].Cells[1].Value:
                return
            typed = str(sender.Text or "").strip().lower()
            self.EnsureRowMatchPopup()
            lb = self._rm_list
            lb.Items.Clear()
            self._rm_items = []
            if not typed or self._rm_colname not in self.master_headers:
                self.RowMatchHide()
                return
            m_idx = self.master_headers.index(self._rm_colname)
            edit_cols = [(h, self.master_headers.index(h)) for h in self.GetEditableHeaders()]
            cur_serial = str(self.grid.Rows[self._rm_row].Cells[0].Value or "")
            seen = set()
            starts = []
            contains = []
            match_cap = max(80, self._rm_size_rows * 4)
            for r in self.master_rows:
                if str(r[0]) == cur_serial:
                    continue
                val = str(r[m_idx]) if m_idx < len(r) and r[m_idx] is not None else ""
                low = val.lower()
                if typed not in low:
                    continue
                vals = []
                for h, i in edit_cols:
                    v = str(r[i]) if i < len(r) and r[i] is not None else ""
                    vals.append((h, v))
                key = tuple(v for _, v in vals)
                if key in seen:
                    continue
                seen.add(key)
                if low.startswith(typed):
                    starts.append(vals)
                else:
                    contains.append(vals)
                if len(starts) + len(contains) >= match_cap:
                    break
            results = (starts + contains)[:self._rm_size_rows * 3]
            if not results:
                self.RowMatchHide()
                return
            mode = 1
            try:
                mode = self.cb_rm_mode.SelectedIndex
            except Exception:
                pass
            self._rm_offset = 0
            max_chars = 40
            if mode == 2:
                # GRID VIEW: aligned table with header, only columns that have data
                lb.Font = Font("Consolas", 9)
                ncol = len(results[0])
                used = [j for j in range(ncol) if any(v[j][1] != "" for v in results)]
                widths = {}
                for j in used:
                    hname = results[0][j][0]
                    widths[j] = min(24, max([len(hname)] + [len(v[j][1]) for v in results]))
                hdr = " | ".join(results[0][j][0][:widths[j]].ljust(widths[j]) for j in used)
                lb.Items.Add(hdr)
                self._rm_offset = 1
                for vals in results:
                    line = " | ".join(vals[j][1][:widths[j]].ljust(widths[j]) for j in used)
                    lb.Items.Add(line)
                    self._rm_items.append(vals)
                max_chars = len(hdr)
            else:
                lb.Font = Font("Segoe UI", 9)
                for vals in results:
                    if mode == 0:
                        parts = [v for h, v in vals if v != ""]
                    else:
                        parts = ["{0}={1}".format(h, v) for h, v in vals if v != ""]
                    line = "  |  ".join(parts) if parts else "(all editable cells blank)"
                    lb.Items.Add(line)
                    self._rm_items.append(vals)
                    max_chars = max(max_chars, len(line))
            try:
                lb.HorizontalExtent = int(max_chars * 7.5) + 20
            except Exception:
                pass
            rect = self.grid.GetCellDisplayRectangle(self._rm_col, self._rm_row, True)
            row_h = 17
            visible_rows = min(self._rm_size_rows, len(results) + self._rm_offset)
            w = max(460, rect.Width) + getattr(self, "_rm_size_extra_w", 0)
            h = visible_rows * row_h + 8
            lb.SetBounds(0, 0, w, h)
            self._rm_host.Size = Size(w, h)
            screen_pt = self.grid.PointToScreen(Point(rect.Left, rect.Bottom))
            screen = System.Windows.Forms.Screen.FromPoint(screen_pt)
            if screen_pt.X + w > screen.WorkingArea.Right:
                screen_pt.X = max(screen.WorkingArea.Left, screen.WorkingArea.Right - w)
            if screen_pt.Y + h > screen.WorkingArea.Bottom:
                top_pt = self.grid.PointToScreen(Point(rect.Left, rect.Top))
                screen_pt.Y = max(screen.WorkingArea.Top, top_pt.Y - h)
            self._rm_popup.Show(screen_pt)
        except Exception:
            pass

    def OnRowMatchListClick(self, sender, e):
        try:
            idx = sender.SelectedIndex - self._rm_offset
            if idx < 0 or idx >= len(self._rm_items):
                return
            self.ApplyRowMatch(self._rm_items[idx])
        except Exception as ex:
            UI.TaskDialog.Show("Row Match Error", str(ex))

    def ApplyRowMatch(self, vals):
        r_idx = self._rm_row
        self.RowMatchHide()
        if r_idx < 0 or r_idx >= self.grid.Rows.Count:
            return
        try:
            if self.grid.IsCurrentCellInEditMode:
                self.grid.EndEdit()
        except Exception:
            pass
        row_serial = str(self.grid.Rows[r_idx].Cells[0].Value or "")
        undo_batch = []
        self._is_undo_redo_running = True
        try:
            for h, v in vals:
                c_idx = -1
                for c in range(self.grid.ColumnCount):
                    if self.grid.Columns[c].Name.replace(" [Filtered]", "").strip() == h:
                        c_idx = c
                        break
                if c_idx < 0 or self.grid.Columns[c_idx].ReadOnly:
                    continue
                cell = self.grid.Rows[r_idx].Cells[c_idx]
                old = str(cell.Value or "")
                if old == v:
                    continue
                cell.Value = v
                undo_batch.append((r_idx, c_idx, h, row_serial, old, v))
                if h in self.master_headers:
                    m_idx = self.master_headers.index(h)
                    for m_row in self.master_rows:
                        if str(m_row[0]) == row_serial:
                            m_row[m_idx] = v
                            break
        finally:
            self._is_undo_redo_running = False
        if undo_batch:
            self.PushUndoAction(undo_batch)
        self.ScheduleFormulaRecalc(None)

    # ----------------------------------------------------
    # TEXT SIZING
    # ----------------------------------------------------
    def AdjustGridFontSize(self, delta):
        cur_font = self.grid.Font
        new_size = max(6.0, min(24.0, cur_font.Size + delta))
        new_font = Font(cur_font.FontFamily, new_size, cur_font.Style)
        self.grid.Font = new_font
        self.grid.RowTemplate.Height = int(new_size * 2.2)
        for r in self.grid.Rows:
            r.Height = int(new_size * 2.2)

    # ----------------------------------------------------
    # FREEZING, HIDING & STYLING COLUMNS AND ROWS
    # ----------------------------------------------------
    def SortCurrentColumn(self, ascending=True):
        if not self.grid.CurrentCell or not self.master_rows:
            return
        col_idx = self.grid.CurrentCell.ColumnIndex
        col_name = self.grid.Columns[col_idx].Name.replace(" [Filtered]", "").strip()
        if col_name in self.master_headers:
            m_idx = self.master_headers.index(col_name)
            self.master_rows.sort(key=lambda r: str(r[m_idx] if m_idx < len(r) else "").lower(), reverse=not ascending)
            self.PopulateGrid(self.txt_search.Text.lower())

    def FreezeCurrentColumn(self, sender, event):
        if self.grid.CurrentCell:
            col_idx = self.grid.CurrentCell.ColumnIndex
            for c in range(col_idx + 1):
                self.grid.Columns[c].Frozen = True

    def UnfreezeAllColumns(self, sender, event):
        for c in range(self.grid.ColumnCount):
            self.grid.Columns[c].Frozen = False

    def HideCurrentColumn(self, sender, event):
        if self.grid.CurrentCell:
            self.grid.Columns[self.grid.CurrentCell.ColumnIndex].Visible = False

    def ShowAllColumns(self, sender, event):
        for c in range(self.grid.ColumnCount):
            self.grid.Columns[c].Visible = True

    def FreezeCurrentRow(self, sender, event):
        if self.grid.CurrentCell:
            row_idx = self.grid.CurrentCell.RowIndex
            for r in range(row_idx + 1):
                self.grid.Rows[r].Frozen = True

    def UnfreezeAllRows(self, sender, event):
        for r in range(self.grid.RowCount):
            self.grid.Rows[r].Frozen = False

    def HideCurrentRow(self, sender, event):
        if self.grid.CurrentCell:
            self.grid.Rows[self.grid.CurrentCell.RowIndex].Visible = False

    def ShowAllRows(self, sender, event):
        for r in range(self.grid.RowCount):
            self.grid.Rows[r].Visible = True

    def FormatColumnStyle(self, sender, event):
        if not self.grid.CurrentCell:
            return
        col_idx = self.grid.CurrentCell.ColumnIndex
        col_name = self.grid.Columns[col_idx].Name.replace(" [Filtered]", "").strip()

        cdlg = ColorDialog()
        if cdlg.ShowDialog() == DialogResult.OK:
            fdlg = FontDialog()
            fdlg.Font = self.grid.Font
            if fdlg.ShowDialog() == DialogResult.OK:
                style_dict = {'back': cdlg.Color, 'fore': fdlg.Color, 'font': fdlg.Font}
                self.custom_column_styles[col_name] = style_dict
                self.ApplyColumnStyle(col_idx, style_dict)

    def ApplyColumnStyle(self, col_idx, style_dict):
        col = self.grid.Columns[col_idx]
        col.DefaultCellStyle.BackColor = style_dict['back']
        col.DefaultCellStyle.ForeColor = style_dict['fore']
        col.DefaultCellStyle.Font = style_dict['font']
        for r in range(self.grid.RowCount):
            self.grid.Rows[r].Cells[col_idx].Style.BackColor = style_dict['back']
            self.grid.Rows[r].Cells[col_idx].Style.ForeColor = style_dict['fore']
            self.grid.Rows[r].Cells[col_idx].Style.Font = style_dict['font']

    def ResetColumnStyle(self, sender, event):
        if not self.grid.CurrentCell:
            return
        col_idx = self.grid.CurrentCell.ColumnIndex
        col_name = self.grid.Columns[col_idx].Name.replace(" [Filtered]", "").strip()
        self.custom_column_styles.pop(col_name, None)
        col = self.grid.Columns[col_idx]
        col.DefaultCellStyle.BackColor = self.grid_colors["readonly"] if self.IsHeaderReadOnly(col_name) else Color.White
        col.DefaultCellStyle.ForeColor = Color.Black
        col.DefaultCellStyle.Font = self.grid.Font
        self.PopulateGrid(self.txt_search.Text.lower())

    def OpenTagGenerator(self, sender=None, event=None):
        tag_form = TagGeneratorForm(self)
        try:
            revit_hwnd = None
            if hasattr(__revit__, 'MainWindowHandle'):
                revit_hwnd = __revit__.MainWindowHandle
            elif hasattr(uidoc, 'Application') and hasattr(uidoc.Application, 'MainWindowHandle'):
                revit_hwnd = uidoc.Application.MainWindowHandle
            
            if revit_hwnd and isinstance(revit_hwnd, IntPtr):
                tag_form.Show(RevitWindowWrapper(revit_hwnd))
            else:
                tag_form.Show()
        except:
            tag_form.Show()

    def OpenNearestElementFinder(self, sender=None, event=None):
        if not self.master_rows:
            UI.TaskDialog.Show("Info", "Extract data to grid before finding nearest elements.")
            return
        finder_form = NearestElementFinderForm(self)
        finder_form.ShowDialog()

    def OpenMultiColumnExtractor(self, sender=None, event=None):
        if not self.master_rows:
            UI.TaskDialog.Show("Info", "Extract data to grid before using the Multi-Column Builder.")
            return
        extractor_form = MultiColumnExtractorForm(self)
        extractor_form.ShowDialog()

    def OpenTextToColumns(self, sender=None, event=None):
        if not self.master_rows:
            UI.TaskDialog.Show("Info", "Extract data to grid before splitting columns.")
            return

        active_col = None
        if self.grid.CurrentCell:
            active_col = self.grid.Columns[self.grid.CurrentCell.ColumnIndex].Name.replace(" [Filtered]", "").strip()

        if not active_col or self.IsHeaderReadOnly(active_col):
            for h in self.master_headers:
                if not self.IsHeaderReadOnly(h):
                    active_col = h
                    break

        if not active_col:
            UI.TaskDialog.Show("Warning", "Please select an editable column in the grid first.")
            return

        split_form = TextToColumnsForm(self, active_col)
        split_form.ShowDialog()

    def OpenRegexValidator(self, sender=None, event=None):
        if not self.master_rows:
            UI.TaskDialog.Show("Info", "Extract data to grid first.")
            return
        active_col = None
        if self.grid.CurrentCell:
            active_col = self.grid.Columns[self.grid.CurrentCell.ColumnIndex].Name.replace(" [Filtered]", "").strip()
        frm = RegexValidatorForm(self, self.grid, self.master_headers, active_col)
        frm.ShowDialog()

    def OpenMultiValueFilter(self, sender, event):
        if not self.master_rows:
            UI.TaskDialog.Show("Info", "Extract or load data to grid first.")
            return

        active_col = None
        if self.grid.CurrentCell:
            active_col = self.grid.Columns[self.grid.CurrentCell.ColumnIndex].Name.replace(" [Filtered]", "").strip()

        dlg = MultiValueFilterForm(self.master_headers, active_col)
        if dlg.ShowDialog() == DialogResult.OK:
            if not dlg.parsed_values:
                UI.TaskDialog.Show("Warning", "No values entered.")
                return

            target_col = dlg.selected_column
            match_case = dlg.chk_match_case.Checked
            col_idx = self.master_headers.index(target_col)

            matched_unique = set()
            for row in self.master_rows:
                val = str(row[col_idx] or "") if col_idx < len(row) else ""
                check_val = val if match_case else val.lower()
                if check_val in dlg.parsed_values:
                    matched_unique.add(val)

            self.column_rules[target_col] = {
                'begins': '',
                'ends': '',
                'contains': ['', '', ''],
                'logic': 'OR',
                'checked': matched_unique
            }

            self.UpdateHeaderFilterBadges()
            self.PopulateGrid(self.txt_search.Text.lower())
            UI.TaskDialog.Show("Filter Applied", "Filtered column '{}' by {} values.".format(target_col, len(dlg.parsed_values)))

    def ShowTemporarySerialNumbers(self, sender, event):
        if not self.master_rows:
            UI.TaskDialog.Show("Info", "Please extract data to the grid first.")
            return

        format_prompt = TextInputForm("Serial Text Formatting", "Enter display format (use {0} for serial number):", "[#{0}]")
        if format_prompt.ShowDialog() != DialogResult.OK or not format_prompt.result_text:
            return
        user_format = format_prompt.result_text

        font_dlg = FontDialog()
        if font_dlg.ShowDialog() != DialogResult.OK:
            return

        def create_temp_tags_act(active_uidoc, args):
            act_doc = active_uidoc.Document
            t = DB.Transaction(act_doc, "Temporary Serial Number Display")
            t.Start()
            
            created_ids = System.Collections.Generic.List[DB.ElementId]()
            try:
                text_note_type_id = DB.ElementId.InvalidElementId
                text_note_types = DB.FilteredElementCollector(act_doc).OfClass(DB.TextNoteType).ToElements()
                if text_note_types and len(text_note_types) > 0:
                    text_note_type_id = text_note_types[0].Id
                
                for r_idx in range(self.grid.Rows.Count):
                    row = self.grid.Rows[r_idx]
                    serial_no = str(row.Cells[0].Value or "").strip()
                    elem_id_val = str(row.Cells[1].Value or "").strip()
                    
                    if not elem_id_val.isdigit():
                        continue
                        
                    elem = act_doc.GetElement(MakeElementId(int(elem_id_val)))
                    if not elem:
                        continue
                        
                    loc = getattr(elem, 'Location', None)
                    pt = None
                    if isinstance(loc, DB.LocationPoint):
                        pt = loc.Point
                    elif isinstance(loc, DB.LocationCurve):
                        pt = loc.Curve.Evaluate(0.5, True)
                    else:
                        box = elem.get_BoundingBox(act_doc.ActiveView)
                        if box:
                            pt = DB.XYZ((box.Min.X + box.Max.X)*0.5, (box.Min.Y + box.Max.Y)*0.5, (box.Min.Z + box.Max.Z)*0.5)
                            
                    if pt and text_note_type_id != DB.ElementId.InvalidElementId:
                        offset_pt = DB.XYZ(pt.X, pt.Y, pt.Z + 2.0)
                        options = DB.TextNoteOptions()
                        options.TypeId = text_note_type_id
                        options.HorizontalAlignment = DB.HorizontalTextAlignment.Center
                        
                        try:
                            formatted_text = user_format.format(serial_no)
                        except:
                            formatted_text = "[#" + serial_no + "]"

                        try:
                            note = DB.TextNote.Create(act_doc, act_doc.ActiveView.Id, offset_pt, formatted_text, options)
                            created_ids.Add(note.Id)
                        except:
                            pass
                            
                t.Commit()
                
                if UI.TaskDialog.Show("Serial Numbers Visible", "Temporary sequence markers placed.\nClick OK to clear temporary tags.", UI.TaskDialogButtons.Ok) == UI.TaskDialogResult.Ok:
                    t_rollback = DB.Transaction(act_doc, "Clear Temporary Serial Numbers")
                    t_rollback.Start()
                    act_doc.Delete(created_ids)
                    t_rollback.Commit()
                    
            except Exception as ex:
                if t.HasStarted():
                    t.RollBack()
                UI.TaskDialog.Show("Error", "Could not place temporary markers:\n" + str(ex))

        self.action_handler.action = create_temp_tags_act
        self.action_handler.args = {}
        self.action_event.Raise()

    def AddNewCustomColumn(self, sender=None, event=None):
        if not self.master_headers:
            UI.TaskDialog.Show("Info", "Extract or load data into grid before adding columns.")
            return

        prompt = TextInputForm("Add Custom Column", "Enter a name for the new column:", "Custom_Field")
        if prompt.ShowDialog() == DialogResult.OK and prompt.result_text:
            col_name = prompt.result_text.strip()
            if col_name in self.master_headers:
                UI.TaskDialog.Show("Warning", "A column with name '{}' already exists.".format(col_name))
                return

            self.master_headers.append(col_name)
            for row in self.master_rows:
                row.append("")

            new_col_idx = self.grid.Columns.Add(col_name, col_name)
            self.grid.Columns[new_col_idx].ReadOnly = False
            self.grid.Columns[new_col_idx].SortMode = DataGridViewColumnSortMode.NotSortable
            self.grid.Columns[new_col_idx].DefaultCellStyle.BackColor = Color.White
            self.cb_dup.Items.Add(col_name)

            self.PopulateGrid(self.txt_search.Text.lower())
            UI.TaskDialog.Show("Column Added", "Successfully added column '{}'.".format(col_name))

    def ToggleGroupByCurrentColumn(self, sender=None, event=None):
        if not self.grid.CurrentCell:
            UI.TaskDialog.Show("Warning", "Click a cell in the column you want to group by, then try again.")
            return
        col_name = self.grid.Columns[self.grid.CurrentCell.ColumnIndex].Name.replace(" [Filtered]", "").strip()
        if col_name in self.grouping_keys:
            self.grouping_keys.remove(col_name)
            msg = "No longer grouping by '{0}'.".format(col_name)
        else:
            self.grouping_keys.append(col_name)
            msg = "Now grouping rows by '{0}' (added after any existing grouping columns).".format(col_name)
        self.PopulateGrid(self.txt_search.Text.lower())
        UI.TaskDialog.Show("Grouping", msg)

    def ClearAllGrouping(self, sender=None, event=None):
        self.grouping_keys = []
        self.PopulateGrid(self.txt_search.Text.lower())

    def DeleteSelectedColumn(self, sender=None, event=None):
        if not self.master_headers:
            return

        col_to_delete = None
        if self.grid.CurrentCell:
            col_to_delete = self.grid.Columns[self.grid.CurrentCell.ColumnIndex].Name.replace(" [Filtered]", "").strip()

        if not col_to_delete:
            UI.TaskDialog.Show("Warning", "Please click any cell inside the column you want to delete.")
            return

        protected_cols = ["Serial No", "Element ID", "Category", "Family", "Type", "Room Name", "Room Number", "Level"]
        if col_to_delete in protected_cols or col_to_delete.startswith("Link: ") or col_to_delete.startswith("(Link)"):
            UI.TaskDialog.Show("Protected Column", "Column '{}' is a core Revit property and cannot be deleted.".format(col_to_delete))
            return

        msg = "Are you sure you want to permanently delete column '{}'?".format(col_to_delete)
        if MessageBox.Show(msg, "Confirm Column Deletion", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) == DialogResult.Yes:
            col_idx = self.master_headers.index(col_to_delete)
            self.master_headers.pop(col_idx)
            for row in self.master_rows:
                if col_idx < len(row):
                    row.pop(col_idx)

            if col_to_delete.startswith("Host: "):
                p_name = col_to_delete.replace("Host: ", "")
                if p_name in self.active_host_params:
                    self.active_host_params.remove(p_name)
            elif col_to_delete.startswith("(Host) "):
                p_name = col_to_delete.replace("(Host) ", "")
                if p_name in self.active_host_params:
                    self.active_host_params.remove(p_name)

            self.column_rules.pop(col_to_delete, None)

            self.grid.Columns.Clear()
            self.cb_dup.Items.Clear()
            for i, h in enumerate(self.master_headers):
                idx = self.grid.Columns.Add(h, h)
                self.grid.Columns[idx].SortMode = DataGridViewColumnSortMode.NotSortable
                self.cb_dup.Items.Add(h)
                if self.IsHeaderReadOnly(h):
                    self.grid.Columns[idx].ReadOnly = True
                    self.grid.Columns[idx].DefaultCellStyle.BackColor = self.grid_colors["readonly"]
                else:
                    self.grid.Columns[idx].ReadOnly = False

            if self.cb_dup.Items.Count > 0:
                self.cb_dup.SelectedIndex = 0

            self.UpdateHeaderFilterBadges()
            self.PopulateGrid(self.txt_search.Text.lower())
            UI.TaskDialog.Show("Column Deleted", "Successfully removed column '{}'.".format(col_to_delete))

    def AddPrefixSuffixToSelection(self, sender=None, event=None):
        cells = self.GetResolvedSelectedCells()
        if not cells:
            UI.TaskDialog.Show("Warning", "Please select at least one cell or column.")
            return

        dlg = PrefixSuffixForm(len(cells))
        if dlg.ShowDialog() == DialogResult.OK:
            prefix = dlg.prefix_val
            suffix = dlg.suffix_val
            if not prefix and not suffix:
                return

            undo_batch = []
            count = 0
            for cell in cells:
                col_idx = cell.ColumnIndex
                r_idx = cell.RowIndex

                if self.grid.Columns[col_idx].ReadOnly:
                    continue

                curr_val = str(cell.Value or "")
                new_val = "{}{}{}".format(prefix, curr_val, suffix)
                raw_col_name = self.grid.Columns[col_idx].Name.replace(" [Filtered]", "").strip()
                row_serial = str(self.grid.Rows[r_idx].Cells[0].Value or "")

                undo_batch.append((r_idx, col_idx, raw_col_name, row_serial, curr_val, new_val))
                cell.Value = new_val

                if raw_col_name in self.master_headers:
                    m_idx = self.master_headers.index(raw_col_name)
                    for m_row in self.master_rows:
                        if str(m_row[0]) == row_serial:
                            m_row[m_idx] = new_val
                            break
                count += 1

            if undo_batch:
                self.PushUndoAction(undo_batch)

            UI.TaskDialog.Show("Success", "Prefix/Suffix added to {} editable cell(s).".format(count))

    def GetResolvedSelectedCells(self):
        cells = []
        if self.grid.SelectedColumns and self.grid.SelectedColumns.Count > 0:
            for col in self.grid.SelectedColumns:
                for r in range(self.grid.Rows.Count):
                    cells.append(self.grid.Rows[r].Cells[col.Index])
        elif self.grid.SelectedCells and self.grid.SelectedCells.Count > 0:
            for c in self.grid.SelectedCells:
                cells.append(c)
        elif self.grid.CurrentCell:
            cells.append(self.grid.CurrentCell)
        return cells

    def GetSelectionBounds(self):
        if not self.grid.SelectedCells or self.grid.SelectedCells.Count == 0:
            return None
        min_r = min(c.RowIndex for c in self.grid.SelectedCells)
        max_r = max(c.RowIndex for c in self.grid.SelectedCells)
        min_c = min(c.ColumnIndex for c in self.grid.SelectedCells)
        max_c = max(c.ColumnIndex for c in self.grid.SelectedCells)
        return min_r, max_r, min_c, max_c

    def GetFillHandleRectangle(self):
        bounds = self.GetSelectionBounds()
        if not bounds:
            return Rectangle.Empty
        min_r, max_r, min_c, max_c = bounds
        rect = self.grid.GetCellDisplayRectangle(max_c, max_r, True)
        if rect.IsEmpty:
            return Rectangle.Empty
        s = self.fill_handle_size
        return Rectangle(rect.Right - s - 1, rect.Bottom - s - 1, s, s)

    def OnGridPaint(self, sender, e):
        bounds = self.GetSelectionBounds()
        if not bounds:
            return
        handle_rect = self.GetFillHandleRectangle()
        if not handle_rect.IsEmpty:
            e.Graphics.FillRectangle(SolidBrush(Color.Black), handle_rect)

        if self.is_fill_dragging and self.drag_source_bounds and self.drag_current_cell:
            min_r, max_r, min_c, max_c = self.drag_source_bounds
            cur_r, cur_c = self.drag_current_cell
            box_min_r = min(min_r, cur_r)
            box_max_r = max(max_r, cur_r)
            box_min_c = min(min_c, cur_c)
            box_max_c = max(max_c, cur_c)

            top_left = self.grid.GetCellDisplayRectangle(box_min_c, box_min_r, True)
            bottom_right = self.grid.GetCellDisplayRectangle(box_max_c, box_max_r, True)

            if not top_left.IsEmpty and not bottom_right.IsEmpty:
                fill_box = Rectangle(top_left.Left, top_left.Top, bottom_right.Right - top_left.Left, bottom_right.Bottom - top_left.Top)
                pen = Pen(Color.FromArgb(180, Color.DarkGreen), 2)
                pen.DashStyle = System.Drawing.Drawing2D.DashStyle.Dot
                e.Graphics.DrawRectangle(pen, fill_box)
                pen.Dispose()

    def OnGridMouseDown(self, sender, e):
        if e.Button == MouseButtons.Left:
            handle_rect = self.GetFillHandleRectangle()
            if not handle_rect.IsEmpty and handle_rect.Contains(e.Location):
                self.is_fill_dragging = True
                self.drag_source_bounds = self.GetSelectionBounds()
                self.drag_current_cell = (self.drag_source_bounds[1], self.drag_source_bounds[3])
                self.grid.Cursor = Cursors.Cross

    def OnGridMouseMove(self, sender, e):
        if self.is_fill_dragging:
            hit = self.grid.HitTest(e.X, e.Y)
            if hit.RowIndex >= 0 and hit.ColumnIndex >= 0:
                self.drag_current_cell = (hit.RowIndex, hit.ColumnIndex)
                self.grid.Invalidate()
        else:
            handle_rect = self.GetFillHandleRectangle()
            if not handle_rect.IsEmpty and handle_rect.Contains(e.Location):
                self.grid.Cursor = Cursors.Cross
            else:
                self.grid.Cursor = Cursors.Default

    def OnGridMouseUp(self, sender, e):
        if self.is_fill_dragging:
            self.is_fill_dragging = False
            self.grid.Cursor = Cursors.Default
            if self.drag_source_bounds and self.drag_current_cell:
                src = self.drag_source_bounds
                tgt = self.drag_current_cell
                if (tgt[0] < src[0] or tgt[0] > src[1] or tgt[1] < src[2] or tgt[1] > src[3]):
                    self.last_drag_context = (src, tgt)
                    self.ShowFillOptionsPopup(e.Location)
            self.drag_source_bounds = None
            self.drag_current_cell = None
            self.grid.Invalidate()

    def ShowFillOptionsPopup(self, loc):
        menu = ToolStripDropDown()
        btn_copy = ToolStripButton("Copy Cells")
        btn_copy.Click += lambda s, e: self.ExecuteFillAction(mode="copy")
        menu.Items.Add(btn_copy)

        btn_series = ToolStripButton("Fill Series")
        btn_series.Font = Font(btn_series.Font, FontStyle.Bold)
        btn_series.Click += lambda s, e: self.ExecuteFillAction(mode="series")
        menu.Items.Add(btn_series)

        pt = self.grid.PointToScreen(loc)
        menu.Show(pt)

    def ExecuteFillAction(self, mode="series"):
        if not self.last_drag_context:
            return
        source_bounds, target_cell = self.last_drag_context
        min_r, max_r, min_c, max_c = source_bounds
        cur_r, cur_c = target_cell

        target_min_r = min(min_r, cur_r)
        target_max_r = max(max_r, cur_r)
        target_min_c = min(min_c, cur_c)
        target_max_c = max(max_c, cur_c)

        src_height = max_r - min_r + 1
        src_width = max_c - min_c + 1

        undo_batch = []
        for c in range(target_min_c, target_max_c + 1):
            if self.grid.Columns[c].ReadOnly:
                continue

            src_col = min_c + ((c - min_c) % src_width)
            src_vals = [self.grid.Rows[r].Cells[src_col].Value for r in range(min_r, max_r + 1)]
            src_strs = [str(v or "").strip() for v in src_vals]

            num_series_detected = False
            int_vals = []
            prefix = ""
            suffix = ""
            digits_len = 1
            diff = 1

            if mode == "series" and src_strs:
                all_have_digits = True
                extracted_ints = []
                prefixes = []
                suffixes = []
                last_matches = []

                for s in src_strs:
                    m = list(re.finditer(r'\d+', s))
                    if not m:
                        all_have_digits = False
                        break
                    last_m = m[-1]
                    extracted_ints.append(int(last_m.group()))
                    prefixes.append(s[:last_m.start()])
                    suffixes.append(s[last_m.end():])
                    last_matches.append(last_m.group())

                if all_have_digits and len(set(prefixes)) == 1 and len(set(suffixes)) == 1:
                    num_series_detected = True
                    int_vals = extracted_ints
                    prefix = prefixes[0]
                    suffix = suffixes[0]
                    digits_len = len(last_matches[-1]) if last_matches else 1

                    if len(int_vals) >= 2:
                        diff = (int_vals[-1] - int_vals[0]) // (len(int_vals) - 1)
                    else:
                        diff = 1

            for r in range(target_min_r, target_max_r + 1):
                if min_r <= r <= max_r and min_c <= c <= max_c:
                    continue

                old_val = str(self.grid.Rows[r].Cells[c].Value or "")
                if mode == "series" and num_series_detected:
                    if r > max_r:
                        step_idx = r - max_r
                        computed_int = int_vals[-1] + (step_idx * diff)
                    else:
                        step_idx = min_r - r
                        computed_int = int_vals[0] - (step_idx * diff)
                    
                    fill_val = "{0}{1:0{2}d}{3}".format(prefix, computed_int, digits_len, suffix)
                else:
                    src_r = min_r + ((r - min_r) % src_height)
                    fill_val = str(self.grid.Rows[src_r].Cells[src_col].Value or "")

                self.grid.Rows[r].Cells[c].Value = fill_val

                row_serial = str(self.grid.Rows[r].Cells[0].Value or "")
                col_name = self.grid.Columns[c].Name.replace(" [Filtered]", "").strip()
                undo_batch.append((r, c, col_name, row_serial, old_val, fill_val))

                if col_name in self.master_headers:
                    m_idx = self.master_headers.index(col_name)
                    for m_row in self.master_rows:
                        if str(m_row[0]) == row_serial:
                            m_row[m_idx] = str(fill_val) if fill_val is not None else ""
                            break

        if undo_batch:
            self.PushUndoAction(undo_batch)

    def DeleteSelectedCells(self):
        if not self.grid.SelectedCells or self.grid.SelectedCells.Count == 0:
            return

        undo_batch = []
        for cell in self.grid.SelectedCells:
            if not self.grid.Columns[cell.ColumnIndex].ReadOnly:
                r_idx = cell.RowIndex
                c_idx = cell.ColumnIndex
                old_val = str(cell.Value or "")
                cell.Value = ""

                row_serial = str(self.grid.Rows[r_idx].Cells[0].Value or "")
                col_name = self.grid.Columns[c_idx].Name.replace(" [Filtered]", "").strip()
                undo_batch.append((r_idx, c_idx, col_name, row_serial, old_val, ""))

                if col_name in self.master_headers:
                    m_idx = self.master_headers.index(col_name)
                    for m_row in self.master_rows:
                        if str(m_row[0]) == row_serial:
                            m_row[m_idx] = ""
                            break

        if undo_batch:
            self.PushUndoAction(undo_batch)

    def PasteFromClipboard(self):
        try:
            s = Clipboard.GetText()
            if not s:
                return

            lines = [line for line in s.split('\n') if line.strip('\r')]
            if not lines:
                return

            clip_grid = [line.split('\t') for line in lines]
            clip_h = len(clip_grid)
            selected_cells = list(self.grid.SelectedCells)
            if not selected_cells:
                return

            undo_batch = []
            if clip_h == 1 and len(clip_grid[0]) == 1 and len(selected_cells) > 1:
                single_val = clip_grid[0][0].strip('\r')
                for cell in selected_cells:
                    if not self.grid.Columns[cell.ColumnIndex].ReadOnly:
                        r_idx = cell.RowIndex
                        c_idx = cell.ColumnIndex
                        old_val = str(cell.Value or "")
                        cell.Value = single_val
                        row_serial = str(self.grid.Rows[r_idx].Cells[0].Value or "")
                        col_name = self.grid.Columns[c_idx].Name.replace(" [Filtered]", "").strip()

                        undo_batch.append((r_idx, c_idx, col_name, row_serial, old_val, single_val))
                        if col_name in self.master_headers:
                            m_idx = self.master_headers.index(col_name)
                            for m_row in self.master_rows:
                                if str(m_row[0]) == row_serial:
                                    m_row[m_idx] = single_val
                                    break
                if undo_batch:
                    self.PushUndoAction(undo_batch)
                return

            min_r = min(c.RowIndex for c in selected_cells)
            min_c = min(c.ColumnIndex for c in selected_cells)

            for r_offset in range(clip_h):
                for c_offset in range(len(clip_grid[r_offset])):
                    target_r = min_r + r_offset
                    target_c = min_c + c_offset

                    if target_r < self.grid.RowCount and target_c < self.grid.ColumnCount:
                        if not self.grid.Columns[target_c].ReadOnly:
                            val_to_paste = clip_grid[r_offset][c_offset].strip('\r')
                            old_val = str(self.grid.Rows[target_r].Cells[target_c].Value or "")
                            self.grid.Rows[target_r].Cells[target_c].Value = val_to_paste

                            row_serial = str(self.grid.Rows[target_r].Cells[0].Value or "")
                            col_name = self.grid.Columns[target_c].Name.replace(" [Filtered]", "").strip()
                            undo_batch.append((target_r, target_c, col_name, row_serial, old_val, val_to_paste))

                            if col_name in self.master_headers:
                                m_idx = self.master_headers.index(col_name)
                                for m_row in self.master_rows:
                                    if str(m_row[0]) == row_serial:
                                        m_row[m_idx] = val_to_paste
                                        break

            if undo_batch:
                self.PushUndoAction(undo_batch)

        except Exception as ex:
            UI.TaskDialog.Show("Paste Error", str(ex))

    def OpenFindReplace(self, sender=None, event=None, selection_only=False):
        if not self.master_rows:
            UI.TaskDialog.Show("Info", "Extract data to grid before running Find & Replace.")
            return

        active_col = None
        if self.grid.CurrentCell:
            active_col = self.grid.Columns[self.grid.CurrentCell.ColumnIndex].Name.replace(" [Filtered]", "").strip()

        preselected = self.GetResolvedSelectedCells() if selection_only else []
        fr_form = FindReplaceForm(self, active_col=active_col, preselected_cells=preselected)
        if selection_only and preselected:
            fr_form.rb_selected_only.Checked = True
        fr_form.ShowDialog()

    def GetTargetElements(self):
        if self.rb_scope_view.Checked:
            active_view = doc.ActiveView
            if not active_view:
                return []
            return list(DB.FilteredElementCollector(doc, active_view.Id).WhereElementIsNotElementType().ToElements())

        elif self.rb_scope_selected.Checked:
            sel_ids = uidoc.Selection.GetElementIds()
            if not sel_ids or sel_ids.Count == 0:
                return []
            return [doc.GetElement(eid) for eid in sel_ids if doc.GetElement(eid) is not None]

        elif self.rb_scope_level.Checked:
            all_elements = DB.FilteredElementCollector(doc).WhereElementIsNotElementType().ToElements()
            if not self.selected_level_names:
                return list(all_elements)
            target_ids = {GetIdVal(self.level_ids[name]) for name in self.selected_level_names if name in self.level_ids}
            filtered_elems = []
            for elem in all_elements:
                lvl_id = getattr(elem, "LevelId", None)
                if lvl_id and GetIdVal(lvl_id) in target_ids:
                    filtered_elems.append(elem)
                    continue
                for p_name in ["Level", "Reference Level", "Base Constraint"]:
                    p = elem.LookupParameter(p_name)
                    if p and GetIdVal(p.AsElementId()) in target_ids:
                        filtered_elems.append(elem)
                        break
            return filtered_elems

        else:
            return list(DB.FilteredElementCollector(doc).WhereElementIsNotElementType().ToElements())

    def OpenLevelSelector(self, sender, event):
        self.PopulateLevels()
        dlg = LevelSelectorForm(self.level_ids, self.selected_level_names)
        if dlg.ShowDialog() == DialogResult.OK:
            self.selected_level_names = dlg.selected_levels
            self.lbl_level_status.Text = "Scope: {} Selected Levels".format(len(self.selected_level_names))
            self.rb_scope_level.Checked = True

    def OnColumnHeaderMouseClick(self, sender, event):
        # Disable Left-Click sorting to prevent unwanted order changes
        if event.Button == MouseButtons.Right or event.Button == MouseButtons.Left:
            self.ShowColumnFilter(event.ColumnIndex)

    def OpenFilterForCurrentCell(self, sender, event):
        if self.grid.CurrentCell:
            self.ShowColumnFilter(self.grid.CurrentCell.ColumnIndex)

    # ----------------------------------------------------
    # DYNAMIC DEPENDENT COLUMN FILTER LOGIC (Excel Slicer behavior)
    # ----------------------------------------------------
    def ShowColumnFilter(self, col_index):
        if col_index < 0 or col_index >= self.grid.ColumnCount or not self.master_rows:
            return
        col_name = self.grid.Columns[col_index].Name.replace(" [Filtered]", "").strip()

        # Build active subset: gather rows passing ALL OTHER active filters
        unique_vals = set()
        search_query = self.txt_search.Text.lower()
        tokens = [t.strip().lower() for t in re.split(r'[,;|\n\t]+', search_query) if t.strip()]

        for r in self.master_rows:
            passes_other_rules = True
            for other_col_idx, h_name in enumerate(self.master_headers):
                if h_name != col_name and h_name in self.column_rules:
                    rule = self.column_rules[h_name]
                    cell_val = str(r[other_col_idx] or "") if other_col_idx < len(r) else ""
                    if cell_val not in rule.get('checked', set()):
                        passes_other_rules = False
                        break

            if not passes_other_rules:
                continue

            if tokens:
                row_text = " ".join(str(cell or "").lower() for cell in r)
                if not any(token in row_text for token in tokens):
                    continue

            val = r[col_index] if col_index < len(r) else ""
            unique_vals.add(str(val) if val is not None else "")

        current_rule = self.column_rules.get(col_name, None)
        filter_form = ExcelColumnFilterForm(col_name, unique_vals, current_rule)

        header_rect = self.grid.GetCellDisplayRectangle(col_index, -1, True)
        pt = self.grid.PointToScreen(Point(header_rect.Left, header_rect.Bottom))
        filter_form.Location = pt

        if filter_form.ShowDialog() == DialogResult.OK:
            if filter_form.rule is None:
                self.column_rules.pop(col_name, None)
            else:
                self.column_rules[col_name] = filter_form.rule
            self.UpdateHeaderFilterBadges()
            self.PopulateGrid(self.txt_search.Text.lower())

    def UpdateHeaderFilterBadges(self):
        """Filtered columns get an orange, bold header (+ ' [Filtered]' text) so you can
        see at a glance which columns are in filter mode."""
        try:
            self.grid.EnableHeadersVisualStyles = False   # without this Windows ignores header colours
        except Exception:
            pass
        base_font = self.grid.Font
        for i in range(self.grid.ColumnCount):
            col = self.grid.Columns[i]
            col_name = col.Name.replace(" [Filtered]", "").strip()
            st = col.HeaderCell.Style
            if col_name in self.column_rules:
                col.HeaderText = col_name + " [Filtered]"
                st.BackColor = Color.Orange
                st.ForeColor = Color.Black
                st.SelectionBackColor = Color.DarkOrange
                st.SelectionForeColor = Color.Black
                st.Font = Font(base_font, FontStyle.Bold)
            else:
                col.HeaderText = col_name
                st.BackColor = System.Drawing.SystemColors.Control
                st.ForeColor = System.Drawing.SystemColors.ControlText
                st.SelectionBackColor = System.Drawing.SystemColors.Control
                st.SelectionForeColor = System.Drawing.SystemColors.ControlText
                st.Font = base_font
        try:
            self.grid.Invalidate()
        except Exception:
            pass

    def ResetAllColumnFilters(self, sender, event):
        self.column_rules.clear()
        self.UpdateHeaderFilterBadges()
        self.PopulateGrid(self.txt_search.Text.lower())

    def PopulateInitialData(self):
        links = DB.FilteredElementCollector(doc).OfClass(DB.RevitLinkInstance).ToElements()
        self.cb_link.Items.Add("None (Current Document)")
        for link in links:
            l_doc = link.GetLinkDocument()
            if l_doc:
                name_key = "{} (ID: {})".format(link.Name, GetIdVal(link))
                self.link_docs[name_key] = l_doc
                self.link_instances[name_key] = link
                self.cb_link.Items.Add(name_key)
        if self.cb_link.Items.Count > 0:
            self.cb_link.SelectedIndex = 0

        for c in doc.Settings.Categories:
            if c.CategoryType == DB.CategoryType.Model and c.AllowsBoundParameters:
                self.category_dict[c.Name] = c

        self.PopulateLevels()

    def PopulateLevels(self):
        current_sel = self.cb_level.SelectedItem
        self.cb_level.Items.Clear()
        self.level_ids.clear()
        levels = DB.FilteredElementCollector(doc).OfClass(DB.Level).ToElements()
        levels_sorted = sorted(levels, key=lambda x: x.Elevation)
        for level in levels_sorted:
            self.cb_level.Items.Add(level.Name)
            self.level_ids[level.Name] = level.Id
        if current_sel and current_sel in self.cb_level.Items:
            self.cb_level.SelectedItem = current_sel
        elif self.cb_level.Items.Count > 0:
            self.cb_level.SelectedIndex = -1

    def OpenCategorySelector(self, sender, event):
        cat_form = CategorySelectorForm(self.category_dict, self.selected_categories)
        if cat_form.ShowDialog() == DialogResult.OK:
            self.selected_categories = cat_form.checked_cats
            self.btn_select_cat.Text = "Categories ({})".format(len(self.selected_categories))

    def PopulateGrid(self, search_query):
        # Remember where the user was (scroll position + which element/column was
        # current) so repopulating (Sync/Refresh, a filter change, etc.) doesn't
        # snap the view back to the top - we try to land back on the same spot.
        prev_scroll = 0
        prev_elem_id = None
        prev_col = 1
        try:
            prev_scroll = self.grid.FirstDisplayedScrollingRowIndex
            if prev_scroll < 0:
                prev_scroll = 0
        except Exception:
            prev_scroll = 0
        try:
            if self.grid.CurrentCell is not None:
                prev_col = self.grid.CurrentCell.ColumnIndex
                r = self.grid.CurrentCell.RowIndex
                if 0 <= r < self.grid.Rows.Count and self.grid.ColumnCount > 1:
                    v = self.grid.Rows[r].Cells[1].Value
                    if v:
                        prev_elem_id = str(v)
        except Exception:
            pass

        try:
            self.NormalizeMasterRows()
        except Exception:
            pass
        self.grid.SuspendLayout()
        self.grid.Rows.Clear()
        self._manual_group_header_rows = {}
        if not self.master_rows:
            self.grid.ResumeLayout()
            return

        group_indices = [self.master_headers.index(k) for k in self.grouping_keys if k in self.master_headers]
        tokens = [t.strip().lower() for t in re.split(r'[,;|\n\t]+', search_query) if t.strip()]

        filtered_rows = []
        for row in self.master_rows:
            passes_rules = True
            for col_idx, h_name in enumerate(self.master_headers):
                if h_name in self.column_rules:
                    rule = self.column_rules[h_name]
                    cell_val = str(row[col_idx] or "") if col_idx < len(row) else ""
                    if cell_val not in rule.get('checked', set()):
                        passes_rules = False
                        break

            if not passes_rules:
                continue

            if tokens:
                row_text = " ".join(str(cell or "").lower() for cell in row)
                if not any(token in row_text for token in tokens):
                    continue

            filtered_rows.append(row)

        self._display_rows = filtered_rows
        try:
            if self._summary_form is not None:
                self._summary_form.MarkStale()
        except Exception:
            pass

        # ---- Manual / rule-based groups (ad-hoc, independent of column grouping) ----
        # Rows the user explicitly grouped are pulled out and rendered first, each
        # under its own collapsible "+ / -" header. Rows not in any manual group
        # fall through to the normal (optional) column-based grouping below.
        if self.manual_groups:
            by_group = {}
            manual_serials_seen = set()
            remaining_rows = []
            for row in filtered_rows:
                serial = str(row[0])
                gid = self.serial_to_group.get(serial)
                if gid is not None and gid in self.manual_groups:
                    by_group.setdefault(gid, []).append(row)
                    manual_serials_seen.add(serial)
                else:
                    remaining_rows.append(row)

            for gid in sorted(by_group.keys()):
                ginfo = self.manual_groups[gid]
                member_rows = by_group[gid]
                collapsed = ginfo.get('collapsed', False)
                marker = "+" if collapsed else "-"
                label = "[{0}]  {1}   —   {2} element{3}".format(
                    marker, ginfo.get('name', 'Group'), len(member_rows), "" if len(member_rows) == 1 else "s")
                blank_row = [""] * len(self.master_headers)
                blank_row[0] = label
                h_idx = self.grid.Rows.Add(Array[String](blank_row))
                for c in range(self.grid.ColumnCount):
                    self.grid.Rows[h_idx].Cells[c].Style.BackColor = self.grid_colors["group_header"]
                self.grid.Rows[h_idx].Cells[0].Style.Font = Font(self.grid.Font, FontStyle.Bold)
                self.grid.Rows[h_idx].ReadOnly = True
                self._manual_group_header_rows[h_idx] = gid

                if not collapsed:
                    for row in member_rows:
                        safe_row = [str(item) if item is not None else "" for item in row]
                        idx = self.grid.Rows.Add(Array[String](safe_row))
                        elem_id_str = str(row[1])
                        for c in range(self.grid.ColumnCount):
                            col_name = self.grid.Columns[c].Name.replace(" [Filtered]", "").strip()
                            self.grid.Rows[idx].Cells[c].Style.BackColor = self.grid_colors["group_member"]
                            if col_name in self.custom_column_styles:
                                st = self.custom_column_styles[col_name]
                                self.grid.Rows[idx].Cells[c].Style.BackColor = st['back']
                                self.grid.Rows[idx].Cells[c].Style.ForeColor = st['fore']
                                self.grid.Rows[idx].Cells[c].Style.Font = st['font']
                            if (elem_id_str, col_name) in self.highlighted_cells:
                                self.grid.Rows[idx].Cells[c].Style.BackColor = self.grid_colors["highlight"]
                        hrc = self.highlighted_rows.get(elem_id_str)
                        if hrc is not None:
                            for c in range(self.grid.ColumnCount):
                                self.grid.Rows[idx].Cells[c].Style.BackColor = hrc

            filtered_rows = remaining_rows

        if group_indices:
            filtered_rows.sort(key=lambda r: tuple(str(r[i]).lower() for i in group_indices))

        # Pre-count how many rows fall in each group, keyed the same way as the
        # sort/compare key above, so the separator row can show a running total.
        group_counts = {}
        if group_indices:
            for row in filtered_rows:
                key = tuple(str(row[i]).lower() for i in group_indices)
                group_counts[key] = group_counts.get(key, 0) + 1

        def MakeSeparatorRow(group_key, display_vals):
            cnt = group_counts.get(group_key, 0)
            label = "{0} element{1}".format(cnt, "" if cnt == 1 else "s")
            blank_row = [""] * len(self.master_headers)
            blank_row[0] = label
            idx = self.grid.Rows.Add(Array[String](blank_row))
            for c in range(self.grid.ColumnCount):
                self.grid.Rows[idx].Cells[c].Style.BackColor = self.grid_colors["separator"]
            self.grid.Rows[idx].Cells[0].Style.Font = Font(self.grid.Font, FontStyle.Bold)
            self.grid.Rows[idx].ReadOnly = True

        count = 0
        prev_group_vals = None

        for row in filtered_rows:
            if group_indices:
                current_group_vals = tuple(str(row[i]).lower() for i in group_indices)
                display_vals = tuple(str(row[i]) for i in group_indices)
                if current_group_vals != prev_group_vals:
                    MakeSeparatorRow(current_group_vals, display_vals)
                prev_group_vals = current_group_vals

            safe_row = [str(item) if item is not None else "" for item in row]
            idx = self.grid.Rows.Add(Array[String](safe_row))
            elem_id_str = str(row[1])

            for c in range(self.grid.ColumnCount):
                col_name = self.grid.Columns[c].Name.replace(" [Filtered]", "").strip()
                
                # Check for Persistent Custom Style first
                if col_name in self.custom_column_styles:
                    st = self.custom_column_styles[col_name]
                    self.grid.Rows[idx].Cells[c].Style.BackColor = st['back']
                    self.grid.Rows[idx].Cells[c].Style.ForeColor = st['fore']
                    self.grid.Rows[idx].Cells[c].Style.Font = st['font']

                # Check for Persistent Highlighting (Search/Replace/Manual)
                if (elem_id_str, col_name) in self.highlighted_cells:
                    self.grid.Rows[idx].Cells[c].Style.BackColor = self.grid_colors["highlight"]

            hrc = self.highlighted_rows.get(elem_id_str)
            if hrc is not None:
                for c in range(self.grid.ColumnCount):
                    self.grid.Rows[idx].Cells[c].Style.BackColor = hrc

            count += 1

        self.lbl_total.Text = "Total Elements: " + str(count)

        # Restore the view to where the user was, if possible.
        try:
            if self.grid.Rows.Count > 0:
                target_row = -1
                if prev_elem_id:
                    for r in range(self.grid.Rows.Count):
                        v = self.grid.Rows[r].Cells[1].Value
                        if v and str(v) == prev_elem_id:
                            target_row = r
                            break
                scroll_target = min(prev_scroll, self.grid.Rows.Count - 1)
                if scroll_target >= 0:
                    self.grid.FirstDisplayedScrollingRowIndex = scroll_target
                if target_row >= 0:
                    col = prev_col if 0 <= prev_col < self.grid.ColumnCount else 1
                    self.grid.CurrentCell = self.grid.Rows[target_row].Cells[col]
        except Exception:
            pass

        self.grid.ResumeLayout()

    def OpenBulkSelection(self, sender, event):
        if not self.selected_categories:
            UI.TaskDialog.Show("Warning", "Please click 'Categories' and select at least one Revit category.")
            return

        selected_link = self.cb_link.SelectedItem
        link_doc = self.link_docs.get(selected_link)
        link_inst = self.link_instances.get(selected_link)

        config_form = BulkConfigForm(list(self.selected_categories), self.category_dict, str(selected_link), link_doc, link_inst, self.bulk_state, self.action_handler, self.action_event, self.GetTargetElements)

        if config_form.ShowDialog() == DialogResult.OK:
            self.active_host_params = config_form.host_params_list
            self.master_headers = ["Serial No"] + config_form.headers + ["Remarks"]
            self.column_rules.clear()

            self.grid.Columns.Clear()
            self.grid.ColumnCount = len(self.master_headers)
            self.cb_dup.Items.Clear()

            for i, h in enumerate(self.master_headers):
                self.grid.Columns[i].Name = h
                self.grid.Columns[i].SortMode = DataGridViewColumnSortMode.NotSortable
                self.cb_dup.Items.Add(h)
                if self.IsHeaderReadOnly(h):
                    self.grid.Columns[i].ReadOnly = True
                    self.grid.Columns[i].DefaultCellStyle.BackColor = self.grid_colors["readonly"]
                else:
                    self.grid.Columns[i].ReadOnly = False

            if self.cb_dup.Items.Count > 0:
                self.cb_dup.SelectedIndex = 0

            self.master_rows = []
            for idx, row in enumerate(config_form.export_rows):
                new_row = [str(idx + 1)] + row + [""]
                self.master_rows.append(new_row)

            self.InjectFormulaColumns()
            self.SnapshotOriginalValues()
            self.txt_search.Text = ""
            self.PopulateGrid("")
            self.PopulateLevels()

    def RefreshData(self, sender, event):
        if not self.bulk_state.get('checked_types'):
            UI.TaskDialog.Show("Info", "No types configured. Open Type & Parameter Selector first.")
            return

        def refresh_act(active_uidoc, args):
            self.ExtractLoadedDataDirectly(preserve_filters=True)
            self.PopulateLevels()

        self.action_handler.action = refresh_act
        self.action_handler.args = {}
        self.action_event.Raise()

    def ExtractLoadedDataDirectly(self, preserve_filters=False):
        # Remember where the user was looking (by Element ID, not row index,
        # since row order/count can shift slightly on refresh) so Sync/Refresh
        # doesn't snap the grid back to the top.
        _restore_scroll_eid = None
        _restore_current_eid = None
        _restore_current_col = 1
        try:
            if self.grid.RowCount > 0 and self.grid.ColumnCount > 1:
                first_idx = self.grid.FirstDisplayedScrollingRowIndex
                if first_idx is not None and 0 <= first_idx < self.grid.RowCount:
                    v = self.grid.Rows[first_idx].Cells[1].Value
                    if v:
                        _restore_scroll_eid = str(v)
                if self.grid.CurrentCell is not None:
                    r_idx = self.grid.CurrentCell.RowIndex
                    _restore_current_col = self.grid.CurrentCell.ColumnIndex
                    if 0 <= r_idx < self.grid.RowCount:
                        v2 = self.grid.Rows[r_idx].Cells[1].Value
                        if v2:
                            _restore_current_eid = str(v2)
        except Exception:
            pass

        checked_types_set = set()
        for tid in self.bulk_state.get('checked_types', []):
            eid = MakeElementId(tid)
            if eid:
                checked_types_set.add(eid)

        if not checked_types_set:
            return

        host_params = self.bulk_state.get('host_params', [])
        link_params = self.bulk_state.get('link_params', [])

        selected_link = self.cb_link.SelectedItem
        link_doc = self.link_docs.get(selected_link)
        link_inst = self.link_instances.get(selected_link)

        link_transform = DB.Transform.Identity
        if link_doc and link_inst:
            link_transform = link_inst.GetTotalTransform()

        self.active_host_params = host_params
        config_headers = ['Element ID', 'Category', 'Family', 'Type', 'Room Name', 'Room Number', 'Level'] + ["Host: " + p for p in host_params] + ["Link: " + p for p in link_params]
        self.master_headers = ["Serial No"] + config_headers + ["Remarks"]

        if not preserve_filters:
            self.column_rules.clear()

        if self.grid.ColumnCount != len(self.master_headers):
            self.grid.Columns.Clear()
            self.grid.ColumnCount = len(self.master_headers)
            self.cb_dup.Items.Clear()

            for i, h in enumerate(self.master_headers):
                self.grid.Columns[i].Name = h
                self.grid.Columns[i].SortMode = DataGridViewColumnSortMode.NotSortable
                self.cb_dup.Items.Add(h)
                if self.IsHeaderReadOnly(h):
                    self.grid.Columns[i].ReadOnly = True
                    self.grid.Columns[i].DefaultCellStyle.BackColor = self.grid_colors["readonly"]
                else:
                    self.grid.Columns[i].ReadOnly = False

            if self.cb_dup.Items.Count > 0:
                self.cb_dup.SelectedIndex = 0

        export_rows = []
        all_elements = self.GetTargetElements()
        for elem in all_elements:
            t_id = elem.GetTypeId()
            if t_id in checked_types_set:
                elem_type = doc.GetElement(t_id)
                elem_id = str(GetIdVal(elem))
                cat_name = elem.Category.Name if elem.Category else "N/A"
                fam_name, type_name = GetRobustNames(elem_type, elem)

                level_name = "N/A"
                if hasattr(elem, 'LevelId') and elem.LevelId:
                    level = doc.GetElement(elem.LevelId)
                    if level:
                        level_name = level.Name

                room_name = "N/A"
                room_number = "N/A"
                found_room = None
                if link_doc and hasattr(elem, "Location") and elem.Location:
                    loc = elem.Location
                    pt = None
                    if isinstance(loc, DB.LocationPoint):
                        pt = loc.Point
                    elif isinstance(loc, DB.LocationCurve):
                        pt = loc.Curve.Evaluate(0.5, True)
                    if pt:
                        inverted_pt = link_transform.Inverse.OfPoint(pt)
                        found_room = link_doc.GetRoomAtPoint(inverted_pt)
                        if found_room:
                            rn = found_room.get_Parameter(DB.BuiltInParameter.ROOM_NAME)
                            rnum = found_room.get_Parameter(DB.BuiltInParameter.ROOM_NUMBER)
                            room_name = rn.AsString() if rn else "N/A"
                            room_number = rnum.AsString() if rnum else "N/A"

                host_vals = []
                for p_name in host_params:
                    p = elem.LookupParameter(p_name)
                    if not p and elem_type:
                        p = elem_type.LookupParameter(p_name)
                    val_str = ""
                    if p and p.HasValue:
                        if p.StorageType == DB.StorageType.String:
                            val_str = p.AsString() or ""
                        else:
                            try:
                                val_str = p.AsValueString() or ""
                            except:
                                pass
                            if not val_str:
                                if p.StorageType == DB.StorageType.Double:
                                    val_str = str(round(p.AsDouble(), 3))
                                elif p.StorageType == DB.StorageType.Integer:
                                    val_str = str(p.AsInteger())
                    host_vals.append(val_str)

                link_vals = []
                for p_name in link_params:
                    val_str = ""
                    if found_room:
                        p = found_room.LookupParameter(p_name)
                        if p and p.HasValue:
                            if p.StorageType == DB.StorageType.String:
                                val_str = p.AsString() or ""
                            else:
                                try:
                                    val_str = p.AsValueString() or ""
                                except:
                                    pass
                                if not val_str:
                                    if p.StorageType == DB.StorageType.Double:
                                        val_str = str(round(p.AsDouble(), 3))
                                    elif p.StorageType == DB.StorageType.Integer:
                                        val_str = str(p.AsInteger())
                    link_vals.append(val_str)

                export_rows.append([elem_id, cat_name, fam_name, type_name, room_name, room_number, level_name] + host_vals + link_vals)

        self.master_rows = []
        for idx, row in enumerate(export_rows):
            new_row = [str(idx + 1)] + row + [""]
            self.master_rows.append(new_row)

        self.InjectFormulaColumns()
        self.SnapshotOriginalValues()
        self.UpdateHeaderFilterBadges()
        self.PopulateGrid(self.txt_search.Text.lower() if preserve_filters else "")
        self.PopulateLevels()

        # Put the view back where the user had it.
        try:
            if self.grid.RowCount > 0 and self.grid.ColumnCount > 1 and (_restore_scroll_eid or _restore_current_eid):
                target_scroll_row = -1
                target_current_row = -1
                for r in range(self.grid.RowCount):
                    v = self.grid.Rows[r].Cells[1].Value
                    if v is None:
                        continue
                    vs = str(v)
                    if _restore_scroll_eid and vs == _restore_scroll_eid and target_scroll_row == -1:
                        target_scroll_row = r
                    if _restore_current_eid and vs == _restore_current_eid and target_current_row == -1:
                        target_current_row = r
                    if target_scroll_row != -1 and target_current_row != -1:
                        break
                if target_current_row != -1:
                    col = _restore_current_col if 0 <= _restore_current_col < self.grid.ColumnCount else 1
                    self.grid.CurrentCell = self.grid.Rows[target_current_row].Cells[col]
                if target_scroll_row != -1:
                    self.grid.FirstDisplayedScrollingRowIndex = target_scroll_row
        except Exception:
            pass

    def SaveConfigFile(self, sender, event):
        save_dialog = SaveFileDialog()
        save_dialog.Filter = "JSON Config (*.json)|*.json"
        save_dialog.FileName = "Revit_Data_Settings.json"
        if save_dialog.ShowDialog() == DialogResult.OK:
            try:
                raw_types = self.bulk_state.get('checked_types', [])
                typed_ids = [GetIdVal(t) for t in raw_types if GetIdVal(t) != -1]
                data_to_save = {
                    "selected_categories": list(self.selected_categories),
                    "checked_types": typed_ids,
                    "host_params": self.bulk_state.get('host_params', []),
                    "link_params": self.bulk_state.get('link_params', []),
                    "grouping_keys": self.grouping_keys,
                    "grid_colors": {k: v.ToArgb() for k, v in self.grid_colors.items()},
                    "formulas": self.formula_defs,
                    "formula_auto": self.formula_auto,
                    "summary_formulas": self.summary_formulas,
                    "summary_filter": self.summary_filter
                }
                with open(save_dialog.FileName, 'w') as f:
                    json.dump(data_to_save, f, indent=4)
                self.lbl_profile_status.Text = "Active: " + os.path.basename(save_dialog.FileName)
                UI.TaskDialog.Show("Success", "Settings configuration file saved successfully.")
            except Exception as ex:
                UI.TaskDialog.Show("Error", "Could not save config: " + str(ex))

    def LoadConfigFile(self, sender, event):
        open_dialog = OpenFileDialog()
        open_dialog.Filter = "JSON Config (*.json)|*.json"
        if open_dialog.ShowDialog() == DialogResult.OK:
            try:
                with open(open_dialog.FileName, 'r') as f:
                    data = json.load(f)
                self.selected_categories = set(data.get("selected_categories", []))
                self.btn_select_cat.Text = "Categories ({})".format(len(self.selected_categories))
                raw_type_ids = data.get("checked_types", [])
                
                elem_ids = []
                for tid in raw_type_ids:
                    eid = MakeElementId(tid)
                    if eid is not None and eid != DB.ElementId.InvalidElementId:
                        elem_ids.append(eid)

                self.bulk_state = {
                    'checked_types': elem_ids,
                    'host_params': data.get("host_params", []),
                    'link_params': data.get("link_params", [])
                }
                self.grouping_keys = data.get("grouping_keys", [])
                loaded_colors = data.get("grid_colors", {})
                for k, argb_val in loaded_colors.items():
                    self.grid_colors[k] = Color.FromArgb(argb_val)
                # formulas travel with the settings
                def _clean(lst, keys):
                    out = []
                    for d in (lst or []):
                        if isinstance(d, dict) and d.get('name') and d.get('expr'):
                            out.append(dict((k, d.get(k, '')) for k in keys))
                    return out
                self.formula_defs = _clean(data.get("formulas"), ('name', 'expr', 'mode', 'target'))
                for d in self.formula_defs:
                    if d.get('mode') not in ('column', 'overwrite'):
                        d['mode'] = 'column'
                self.formula_auto = bool(data.get("formula_auto", True))
                self.summary_formulas = _clean(data.get("summary_formulas"), ('name', 'expr'))
                sf = data.get("summary_filter", {})
                self.summary_filter = sf if isinstance(sf, dict) else {}
                self.ExtractLoadedDataDirectly(preserve_filters=False)
                if self.master_rows:
                    self.RebuildFormulaColumns()
                self.lbl_profile_status.Text = "Active: " + os.path.basename(open_dialog.FileName)
                UI.TaskDialog.Show("Success", "Settings profile loaded successfully!")
            except Exception as ex:
                UI.TaskDialog.Show("Error", "Failed to load config: " + str(ex))

    def ImportExcelOrCsv(self, sender, event):
        open_dlg = OpenFileDialog()
        open_dlg.Filter = "Supported Data Files (*.xlsx;*.xls;*.csv)|*.xlsx;*.xls;*.csv|CSV File (*.csv)|*.csv|Excel Workbook (*.xlsx;*.xls)|*.xlsx;*.xls"
        open_dlg.Title = "Select Excel or CSV File to Import"
        if open_dlg.ShowDialog() != DialogResult.OK:
            return

        file_path = open_dlg.FileName
        imported_headers = []
        imported_rows = []

        try:
            if file_path.lower().endswith('.csv'):
                with open(file_path, 'r' if sys.version_info[0] >= 3 else 'rb') as f:
                    reader = csv.reader(f)
                    all_lines = [row for row in reader if row]
                    if all_lines:
                        imported_headers = [h.strip() for h in all_lines[0]]
                        imported_rows = all_lines[1:]
            else:
                imported_headers, imported_rows = ReadExcelTable(file_path)

            if not imported_headers or not imported_rows:
                UI.TaskDialog.Show("Import Warning", "The selected file is empty or missing headers.")
                return

            # --- normalise the file: clean header names, make every row exactly as wide as the header ---
            imported_headers = [str(h).replace(" [Filtered]", "").strip() for h in imported_headers]
            n_imp = len(imported_headers)
            norm_rows = []
            for rr in imported_rows:
                rr = [("" if v is None else str(v).strip()) for v in rr]
                if len(rr) < n_imp:
                    rr = rr + [""] * (n_imp - len(rr))
                norm_rows.append(rr[:n_imp])
            imported_rows = norm_rows

            elem_id_candidates = ["Element ID", "ElementId", "ID", "Revit ID"]
            match_col_idx = -1
            for cand in elem_id_candidates:
                if cand in imported_headers:
                    match_col_idx = imported_headers.index(cand)
                    break

            if match_col_idx == -1:
                UI.TaskDialog.Show("Missing Key", "Could not locate an 'Element ID' column in the file.")
                return

            if not self.master_rows:
                self.master_headers = list(imported_headers)
                self.master_rows = [list(r) for r in imported_rows]
                self.grid.Columns.Clear()
                self.grid.ColumnCount = len(self.master_headers)
                self.cb_dup.Items.Clear()
                for i, h in enumerate(self.master_headers):
                    self.grid.Columns[i].Name = h
                    self.grid.Columns[i].SortMode = DataGridViewColumnSortMode.NotSortable
                    self.cb_dup.Items.Add(h)
                    self.grid.Columns[i].ReadOnly = self.IsHeaderReadOnly(h)
                self.SnapshotOriginalValues()
                self.PopulateGrid("")
                UI.TaskDialog.Show("Success", "Loaded {} records directly into grid.".format(len(imported_rows)))
                return

            # make sure every existing row is as wide as the header list (prevents "index out of range")
            self.NormalizeMasterRows()

            grid_elem_id_col = 1
            for i, h in enumerate(self.master_headers):
                if h == "Element ID":
                    grid_elem_id_col = i
                    break

            for imp_h in imported_headers:
                if imp_h == "" or imp_h in elem_id_candidates:
                    continue
                if imp_h not in self.master_headers:
                    self.master_headers.append(imp_h)
                    for r in self.master_rows:
                        r.append("")
                    c_idx = self.grid.Columns.Add(imp_h, imp_h)
                    self.grid.Columns[c_idx].ReadOnly = False
                    self.grid.Columns[c_idx].SortMode = DataGridViewColumnSortMode.NotSortable
                    self.cb_dup.Items.Add(imp_h)

            import_dict = {}
            for imp_r in imported_rows:
                k_id = imp_r[match_col_idx].strip()
                if k_id:
                    import_dict[k_id] = imp_r

            matched_count = 0
            for r in self.master_rows:
                if grid_elem_id_col >= len(r):
                    continue
                row_eid = str(r[grid_elem_id_col]).strip()
                if row_eid in import_dict:
                    matched_count += 1
                    incoming_r = import_dict[row_eid]
                    for imp_col_idx, imp_header_name in enumerate(imported_headers):
                        if imp_header_name == "" or self.IsHeaderReadOnly(imp_header_name):
                            continue
                        if imp_header_name in self.master_headers:
                            t_idx = self.master_headers.index(imp_header_name)
                            if t_idx < len(r) and imp_col_idx < len(incoming_r):
                                r[t_idx] = incoming_r[imp_col_idx]

            self.PopulateGrid(self.txt_search.Text.lower())
            UI.TaskDialog.Show("Import Complete", "Updated {} instances.".format(matched_count))

        except Exception as ex:
            UI.TaskDialog.Show("Import Error", "{0}\n\n{1}".format(str(ex), traceback.format_exc()))

    def NormalizeMasterRows(self):
        """Pad/trim every master row to exactly len(master_headers)."""
        n = len(self.master_headers)
        for i, r in enumerate(self.master_rows):
            if len(r) < n:
                r.extend([""] * (n - len(r)))
            elif len(r) > n:
                del r[n:]

    def HighlightCell(self, sender, event):
        for cell in self.grid.SelectedCells:
            elem_id_str = str(self.grid.Rows[cell.RowIndex].Cells[1].Value)
            col_name = self.grid.Columns[cell.ColumnIndex].Name.replace(" [Filtered]", "").strip()
            if elem_id_str:
                cell.Style.BackColor = self.grid_colors["highlight"]
                self.highlighted_cells.add((elem_id_str, col_name))

    def ClearCellHighlight(self, sender, event):
        self.highlighted_cells.clear()
        for cell in self.grid.SelectedCells:
            col_name = self.grid.Columns[cell.ColumnIndex].Name.replace(" [Filtered]", "").strip()
            if col_name in self.custom_column_styles:
                cell.Style.BackColor = self.custom_column_styles[col_name]['back']
            elif self.grid.Columns[cell.ColumnIndex].ReadOnly:
                cell.Style.BackColor = self.grid_colors["readonly"]
            else:
                cell.Style.BackColor = Color.White
        self.PopulateGrid(self.txt_search.Text.lower())

    def HighlightDuplicates(self, sender, event):
        if self.cb_dup.SelectedIndex == -1 or self.grid.Rows.Count == 0:
            return
        col_name = self.cb_dup.SelectedItem
        col_idx = self.grid.Columns[col_name].Index

        for row in self.grid.Rows:
            if not row.Cells[1].Value:
                continue
            if self.grid.Columns[col_idx].ReadOnly:
                row.Cells[col_idx].Style.BackColor = self.grid_colors["readonly"]
            else:
                row.Cells[col_idx].Style.BackColor = Color.White

        counts = {}
        for row in self.grid.Rows:
            if not row.Cells[1].Value:
                continue
            val = row.Cells[col_idx].Value
            if val:
                s_val = str(val).strip()
                if s_val:
                    counts[s_val] = counts.get(s_val, 0) + 1

        for row in self.grid.Rows:
            if not row.Cells[1].Value:
                continue
            val = row.Cells[col_idx].Value
            if val:
                s_val = str(val).strip()
                if s_val and counts.get(s_val, 0) > 1:
                    row.Cells[col_idx].Style.BackColor = self.grid_colors["duplicate"]

    def ClearBulkState(self, sender, event):
        self.bulk_state = {'checked_types': [], 'host_params': [], 'link_params': []}
        self.master_rows = []
        self._original_data_cache.clear()
        self.undo_stack = []
        self.redo_stack = []
        self.UpdateUndoRedoButtons()
        self.highlighted_cells.clear()
        self.column_rules.clear()
        self.custom_column_styles.clear()
        self.grid.Rows.Clear()
        self.lbl_total.Text = "Total Elements: 0"
        self.cb_dup.Items.Clear()
        self.current_elem_id = None
        self.current_row_index = -1
        self.cb_level.SelectedIndex = -1
        self.cb_type.Items.Clear()
        UI.TaskDialog.Show("Memory Cleared", "Selection memory and grid data reset.")

    # ----------------------------------------------------
    # ADDED: TEMPORARY ROW HIGHLIGHT ON SELECTION (on/off toggle)
    # ----------------------------------------------------
    def OnRowHighlightToggle(self, sender, event):
        self.row_highlight_enabled = self.chk_row_highlight.Checked
        if hasattr(self, 'menu_item_row_highlight') and self.menu_item_row_highlight.Checked != self.row_highlight_enabled:
            self.menu_item_row_highlight.Checked = self.row_highlight_enabled
        if not self.row_highlight_enabled:
            self.RestoreLastHighlightedRow()

    def OnRowHighlightMenuToggle(self, sender, event):
        if hasattr(self, 'chk_row_highlight') and self.chk_row_highlight.Checked != self.menu_item_row_highlight.Checked:
            self.chk_row_highlight.Checked = self.menu_item_row_highlight.Checked

    # ----------------------------------------------------
    # MIRROR A REVIT SELECTION BACK INTO THE GRID
    # ----------------------------------------------------
    def OnSyncSelectionToggle(self, sender, event):
        self.sync_selection_enabled = self.menu_item_sync_selection.Checked

    def OnExternalCommandTick(self, sender, event):
        try:
            cmd = System.AppDomain.CurrentDomain.GetData("DataTagManager.Command")
            if not cmd:
                return
            System.AppDomain.CurrentDomain.SetData("DataTagManager.Command", None)
            cmd = str(cmd)
            if cmd == "param":
                self.OpenParameterHandler()
            elif cmd == "summary":
                self.OpenDataSummary()
            elif cmd == "formulas":
                self.OpenFormulaManager()
            elif cmd == "compare":
                self.OpenFileCompare()
            elif cmd == "help":
                self.OpenShortcutsHelp()
            elif cmd == "focus":
                if self.WindowState == System.Windows.Forms.FormWindowState.Minimized:
                    self.WindowState = System.Windows.Forms.FormWindowState.Normal
                self.Activate()
        except Exception:
            pass

    def OnMainFormClosed(self, sender, event):
        try:
            self._cmd_timer.Stop()
        except Exception:
            pass
        if self._idling_hooked and self.app is not None:
            try:
                self.app.Idling -= self.OnRevitIdling
            except Exception:
                pass
            self._idling_hooked = False

    def OnRevitIdling(self, sender, args):
        if not self.sync_selection_enabled:
            return
        try:
            if self.IsDisposed or not self.Visible:
                return
        except Exception:
            return
        try:
            ui_doc = sender.ActiveUIDocument if (sender is not None and hasattr(sender, "ActiveUIDocument")) else uidoc
            ids = ui_doc.Selection.GetElementIds()
        except Exception:
            return
        cur = set(GetIdVal(x) for x in ids)
        if cur == self._last_revit_selection:
            return
        self._last_revit_selection = cur
        if not cur or not self.master_rows:
            return
        try:
            self.HighlightElementsInGrid(cur)
        except Exception:
            pass

    def HighlightElementsInGrid(self, id_set):
        try:
            self.grid.ClearSelection()
        except Exception:
            pass
        found_rows = []
        elem_col = 1
        for i in range(self.grid.ColumnCount):
            if self.grid.Columns[i].Name.replace(" [Filtered]", "").strip() == "Element ID":
                elem_col = i
                break
        for r in range(self.grid.Rows.Count):
            val = self.grid.Rows[r].Cells[elem_col].Value if elem_col < self.grid.ColumnCount else None
            if val:
                try:
                    if int(str(val)) in id_set:
                        found_rows.append(r)
                except Exception:
                    pass
        if not found_rows:
            self.lbl_element_info.Text = "Selected in Revit: {0} element(s) - not present in current grid data".format(len(id_set))
            return
        for r in found_rows:
            try:
                self.grid.Rows[r].Selected = True
            except Exception:
                pass
        first = found_rows[0]
        try:
            self.grid.FirstDisplayedScrollingRowIndex = first
        except Exception:
            pass
        try:
            self.grid.CurrentCell = self.grid.Rows[first].Cells[elem_col]
        except Exception:
            pass
        self.LoadElementProperties(first)

    def RestoreLastHighlightedRow(self):
        try:
            if self._last_highlighted_row != -1 and self._last_highlighted_row < self.grid.Rows.Count:
                row = self.grid.Rows[self._last_highlighted_row]
                for c_idx, color in self._last_row_original_colors.items():
                    if c_idx < row.Cells.Count:
                        row.Cells[c_idx].Style.BackColor = color
        except Exception:
            pass
        self._last_highlighted_row = -1
        self._last_row_original_colors = {}

    def OnGridSelectionChanged(self, sender, event):
        if not self.row_highlight_enabled:
            return
        try:
            if not self.grid.CurrentCell:
                return
            new_row = self.grid.CurrentCell.RowIndex
            if new_row == self._last_highlighted_row:
                return
            self.RestoreLastHighlightedRow()
            if 0 <= new_row < self.grid.Rows.Count:
                row = self.grid.Rows[new_row]
                colors = {}
                for c in range(self.grid.ColumnCount):
                    colors[c] = row.Cells[c].Style.BackColor
                    row.Cells[c].Style.BackColor = self.row_highlight_color
                self._last_row_original_colors = colors
                self._last_highlighted_row = new_row
        except Exception:
            pass

    # ----------------------------------------------------
    # ADDED: WINDOW ARRANGEMENT SWITCH
    # (Classic full-panel layout <-> Compact menu-driven layout)
    # ----------------------------------------------------
    def ApplyClassicLayout(self):
        """Re-fit grid + panels to the CURRENT client size (fixes Theme 2 shrinking,
        and handles Maximize / Restore)."""
        try:
            if getattr(self, "layout_mode", "classic") != "classic":
                return
            cw = self.ClientSize.Width
            ch = self.ClientSize.Height
            if cw <= 50 or ch <= 50:
                return
            self.SuspendLayout()
            try:
                inner_w = cw - 24
                self.pnl_top.Left = 12
                self.pnl_top.Width = inner_w
                self.pnl_bottom.Left = 12
                self.pnl_bottom.Width = inner_w
                self.pnl_bottom.Top = ch - self.pnl_bottom.Height - 6
                self.grid.Left = 12
                self.grid.Width = inner_w
                self.grid.Top = self.pnl_top.Bottom + 5
                self.grid.Height = max(100, self.pnl_bottom.Top - self.grid.Top - 5)
            finally:
                self.ResumeLayout(True)
        except Exception:
            pass

    def OnFormResize(self, sender, event):
        if getattr(self, "layout_mode", "classic") == "classic":
            self.ApplyClassicLayout()
        self.Invalidate()

    def SetLayoutMode(self, mode):
        self.layout_mode = mode
        self.SuspendLayout()
        try:
            if mode == "menu":
                self.pnl_top.Visible = False
                self.pnl_bottom.Visible = False
                self.grid.Dock = System.Windows.Forms.DockStyle.Fill
            else:
                self.grid.Dock = getattr(System.Windows.Forms.DockStyle, "None")
                self.pnl_top.Visible = True
                self.pnl_bottom.Visible = True
                self.ApplyClassicLayout()
        finally:
            self.ResumeLayout(True)

        if hasattr(self, 'menu_item_layout_classic'):
            self.menu_item_layout_classic.Checked = (mode == "classic")
        if hasattr(self, 'menu_item_layout_compact'):
            self.menu_item_layout_compact.Checked = (mode == "menu")
        if hasattr(self, 'btn_theme1'):
            self.btn_theme1.Font = Font(self.btn_theme1.Font, FontStyle.Bold if mode == "menu" else FontStyle.Regular)
        if hasattr(self, 'btn_theme2'):
            self.btn_theme2.Font = Font(self.btn_theme2.Font, FontStyle.Bold if mode == "classic" else FontStyle.Regular)

    # ---------------- image boxes: browse, fit, remember ----------------
    def _image_config_file(self):
        base = os.environ.get("APPDATA") or os.path.expanduser("~")
        return os.path.join(base, "RevitDataTagManager_images.json")

    def _read_image_config(self):
        try:
            with open(self._image_config_file(), "r") as f:
                return json.load(f)
        except Exception:
            return {}

    def _write_image_config(self, which, path):
        cfg = self._read_image_config()
        cfg["image%d" % which] = path
        try:
            with open(self._image_config_file(), "w") as f:
                json.dump(cfg, f, indent=2)
        except Exception:
            pass

    def _rewrite_path_in_source(self, which, path):
        """Best effort: write the chosen path into the IMAGEn_PATH line of the code file."""
        name = "IMAGE%d_PATH" % which
        safe = path.replace("\\", "/").replace('"', '')
        candidates = []
        try:
            candidates.append(__file__)
        except Exception:
            pass
        try:
            d = os.path.dirname(os.path.abspath(__file__))
            candidates += [os.path.join(d, "rdt_core.py"), os.path.join(d, "rdt_main.py")]
        except Exception:
            pass
        try:
            candidates.append(sys.argv[0])
        except Exception:
            pass
        pat = re.compile(r'^' + name + r'\s*=.*$', re.M)
        for fp in candidates:
            try:
                if not fp or not os.path.isfile(fp) or not fp.lower().endswith(".py"):
                    continue
                with open(fp, "r") as f:
                    txt = f.read()
                if not pat.search(txt):
                    continue
                new_txt = pat.sub(lambda m: '%s = "%s"' % (name, safe), txt, count=1)
                with open(fp, "w") as f:
                    f.write(new_txt)
                return True
            except Exception:
                continue
        return False

    def _show_image(self, picture_box, path):
        """Load a file (no file lock) and show it scaled to fit inside the box."""
        src = System.Drawing.Image.FromFile(path)
        try:
            bmp = System.Drawing.Bitmap(src)
        finally:
            src.Dispose()
        old = picture_box.Image
        picture_box.SizeMode = PictureBoxSizeMode.Zoom      # keeps aspect ratio, fits the box
        picture_box.Image = bmp
        if old is not None:
            try:
                old.Dispose()
            except Exception:
                pass

    def BrowseImageForBox(self, which):
        pb = self.pic_image1 if which == 1 else self.pic_image2
        dlg = OpenFileDialog()
        dlg.Title = "Select image %d" % which
        dlg.Filter = "Images (*.png;*.jpg;*.jpeg;*.bmp;*.gif)|*.png;*.jpg;*.jpeg;*.bmp;*.gif|All files (*.*)|*.*"
        if dlg.ShowDialog() != DialogResult.OK:
            return
        path = dlg.FileName
        try:
            self._show_image(pb, path)
        except Exception as ex:
            UI.TaskDialog.Show("Image Load Error", str(ex))
            return
        self._write_image_config(which, path)
        saved_in_code = self._rewrite_path_in_source(which, path)
        try:
            self.image_tip.SetToolTip(pb, path)
        except Exception:
            pass
        globals()["IMAGE%d_PATH" % which] = path
        if not saved_in_code:
            self.lbl_element_info.Text = "Image %d saved to settings (code file could not be edited)" % which

    def ClearImageBox(self, which):
        pb = self.pic_image1 if which == 1 else self.pic_image2
        pb.Image = None
        self._write_image_config(which, "")
        self._rewrite_path_in_source(which, "")
        globals()["IMAGE%d_PATH" % which] = ""

    def LoadSavedImages(self):
        cfg = self._read_image_config()
        for which, pb in ((1, self.pic_image1), (2, self.pic_image2)):
            path = globals().get("IMAGE%d_PATH" % which, "") or cfg.get("image%d" % which, "")
            if path and os.path.isfile(path):
                try:
                    self._show_image(pb, path)
                    self.image_tip.SetToolTip(pb, path)
                except Exception:
                    pass

    def LoadImageIntoBox(self, picture_box, path_or_url):
        """Put an image (local path or http/https URL) into pic_image1 / pic_image2."""
        try:
            if str(path_or_url).lower().startswith("http"):
                from System.Net import WebClient
                data = WebClient().DownloadData(path_or_url)
                picture_box.Image = System.Drawing.Image.FromStream(System.IO.MemoryStream(data))
            else:
                picture_box.Image = System.Drawing.Image.FromFile(path_or_url)
        except Exception as ex:
            UI.TaskDialog.Show("Image Load Error", str(ex))

    def OpenParameterHandler(self, sender=None, event=None):
        try:
            if self._param_form is not None and not self._param_form.IsDisposed:
                self._param_form.Show()
                self._param_form.BringToFront()
                return
        except Exception:
            self._param_form = None
        frm = ParameterHandlerForm(self)
        self._param_form = frm
        frm.Show()

    def OnGridSelectionCountChanged(self, sender, event):
        """Live 'Selected: ...' counter (rows when whole rows are selected, otherwise cells)."""
        try:
            g = self.grid
            n_cells = g.SelectedCells.Count
            if n_cells == 0:
                text = "Selected: none"
            else:
                n_rows = g.SelectedRows.Count
                if n_rows > 0:
                    real = n_rows
                    if n_rows <= 20000:
                        real = 0
                        for r in g.SelectedRows:
                            if r.Index not in self._manual_group_header_rows and r.Cells[1].Value:
                                real += 1
                    text = "Selected: {0} row{1}  ({2} cells)".format(real, "" if real == 1 else "s", n_cells)
                elif n_cells <= 20000:
                    rows = set()
                    cols = set()
                    for c in g.SelectedCells:
                        rows.add(c.RowIndex)
                        cols.add(c.ColumnIndex)
                    text = "Selected: {0} cell{1}  ({2} row{3} x {4} col{5})".format(
                        n_cells, "" if n_cells == 1 else "s",
                        len(rows), "" if len(rows) == 1 else "s", len(cols), "" if len(cols) == 1 else "s")
                else:
                    text = "Selected: {0} cells".format(n_cells)
            self.lbl_selected.Text = text
            if self._summary_form is not None:
                self._summary_form.OnParentSelectionChanged()
        except Exception:
            pass

    # ----------------------------------------------------
    # FORMULA COLUMNS (fx) - live calculated columns + "write into column" formulas
    # ----------------------------------------------------
    def GetLiveFormulaDefs(self):
        return [d for d in self.formula_defs if d.get('mode', 'column') == 'column']

    def AddFormulaDef(self, d):
        self.formula_defs.append(d)
        self.RebuildFormulaColumns()

    def ReplaceFormulaDef(self, index, d):
        if 0 <= index < len(self.formula_defs):
            self.formula_defs[index] = d
            self.RebuildFormulaColumns()

    def RemoveFormulaDef(self, index):
        if 0 <= index < len(self.formula_defs):
            self.formula_defs.pop(index)
            self.RebuildFormulaColumns()

    def MoveFormulaDef(self, index, delta):
        j = index + delta
        if 0 <= index < len(self.formula_defs) and 0 <= j < len(self.formula_defs):
            self.formula_defs[index], self.formula_defs[j] = self.formula_defs[j], self.formula_defs[index]
            self.RebuildFormulaColumns()
            return j
        return index

    def RebuildGridColumnsFromHeaders(self):
        self.grid.Columns.Clear()
        self.grid.ColumnCount = len(self.master_headers)
        self.cb_dup.Items.Clear()
        for i, h in enumerate(self.master_headers):
            col = self.grid.Columns[i]
            col.Name = h
            col.SortMode = DataGridViewColumnSortMode.NotSortable
            self.cb_dup.Items.Add(h)
            if h in self._injected_formula_cols:
                col.ReadOnly = True
                col.DefaultCellStyle.BackColor = Color.LightCyan
            elif self.IsHeaderReadOnly(h):
                col.ReadOnly = True
                col.DefaultCellStyle.BackColor = self.grid_colors["readonly"]
            else:
                col.ReadOnly = False
        if self.cb_dup.Items.Count > 0:
            self.cb_dup.SelectedIndex = 0
        self.UpdateHeaderFilterBadges()

    def InjectFormulaColumns(self):
        """Append the live formula columns to the (freshly built) master data and rebuild the grid columns."""
        had = bool(self._injected_formula_cols)
        self._injected_formula_cols = []
        self.NormalizeMasterRows()
        for d in self.GetLiveFormulaDefs():
            nm = d.get('name', '')
            if nm == "" or nm in self.master_headers:
                continue
            self.master_headers.append(nm)
            for r in self.master_rows:
                r.append("")
            self._injected_formula_cols.append(nm)
        if self._injected_formula_cols or had:
            self.RebuildGridColumnsFromHeaders()
            self.RecalculateFormulas()

    def RebuildFormulaColumns(self):
        """Definitions changed: strip old formula columns, add the current ones, recalculate, redraw."""
        if not self.master_headers:
            return
        self.NormalizeMasterRows()
        for nm in list(self._injected_formula_cols):
            if nm in self.master_headers:
                idx = self.master_headers.index(nm)
                self.master_headers.pop(idx)
                for r in self.master_rows:
                    if idx < len(r):
                        r.pop(idx)
                self.column_rules.pop(nm, None)
        self._injected_formula_cols = []
        for d in self.GetLiveFormulaDefs():
            nm = d.get('name', '')
            if nm == "" or nm in self.master_headers:
                continue
            self.master_headers.append(nm)
            for r in self.master_rows:
                r.append("")
            self._injected_formula_cols.append(nm)
        self.RebuildGridColumnsFromHeaders()
        self.RecalculateFormulas()
        self.PopulateGrid(self.txt_search.Text.lower())

    def RecalculateFormulas(self, only_serials=None):
        live = []
        for d in self.GetLiveFormulaDefs():
            nm = d.get('name', '')
            if nm in self._injected_formula_cols and nm in self.master_headers:
                live.append((d, self.master_headers.index(nm)))
        if not live:
            return
        self.NormalizeMasterRows()
        eng = FormulaEngine(self.master_headers, self.master_rows)
        if only_serials is None:
            rows = self.master_rows
        else:
            rows = [r for r in self.master_rows if str(r[0]) in only_serials]
        for d, ci in live:
            expr = d.get('expr', '')
            for r in rows:
                val, err = eng.compute(expr, r)
                r[ci] = val
        self.SnapshotFormulaCache()

    def SnapshotFormulaCache(self):
        # keep the "original value" cache in step so formula columns never count as user edits
        try:
            eid_col = self.master_headers.index("Element ID")
        except ValueError:
            return
        for r in self.master_rows:
            if len(r) > eid_col:
                eid = str(r[eid_col]).strip()
                cache = self._original_data_cache.get(eid)
                if cache is not None:
                    for nm in self._injected_formula_cols:
                        if nm in self.master_headers:
                            cache[nm] = str(r[self.master_headers.index(nm)] or "").strip()

    def ApplyFormulaValuesToGrid(self, serials=None):
        cols = [self.master_headers.index(nm) for nm in self._injected_formula_cols if nm in self.master_headers]
        if not cols:
            return
        smap = dict((str(r[0]), r) for r in self.master_rows if len(r) > 0)
        self._is_undo_redo_running = True
        try:
            for gr in range(self.grid.Rows.Count):
                row = self.grid.Rows[gr]
                ser = row.Cells[0].Value
                if not ser:
                    continue
                ser = str(ser)
                if serials is not None and ser not in serials:
                    continue
                mrow = smap.get(ser)
                if mrow is None:
                    continue
                for ci in cols:
                    if ci < self.grid.ColumnCount and ci < len(mrow):
                        row.Cells[ci].Value = mrow[ci]
        finally:
            self._is_undo_redo_running = False

    def ScheduleFormulaRecalc(self, serial=None):
        if not self._injected_formula_cols or not self.formula_auto:
            return
        if serial is None:
            self._formula_dirty_all = True
        else:
            self._formula_dirty_serials.add(str(serial))
        try:
            self._formula_timer.Stop()
            self._formula_timer.Start()
        except Exception:
            pass

    def OnFormulaTimerTick(self, sender, event):
        try:
            self._formula_timer.Stop()
        except Exception:
            pass
        try:
            all_rows = self._formula_dirty_all
            dirty = set(self._formula_dirty_serials)
            self._formula_dirty_all = False
            self._formula_dirty_serials = set()
            any_agg = False
            for d in self.GetLiveFormulaDefs():
                try:
                    if formula_has_agg(parse_formula(d.get('expr', ''))):
                        any_agg = True
                except FormulaError:
                    pass
            if all_rows or any_agg:
                self.RecalculateFormulas()
                self.ApplyFormulaValuesToGrid()
            elif dirty:
                self.RecalculateFormulas(only_serials=dirty)
                self.ApplyFormulaValuesToGrid(serials=dirty)
        except Exception:
            pass

    def ApplyOverwriteFormula(self, d):
        target = d.get('target', '')
        if target not in self.master_headers or self.IsHeaderReadOnly(target) or target == "Serial No":
            UI.TaskDialog.Show("Formulas", "The target column '{0}' is not available or is read-only.".format(target))
            return
        ti = self.master_headers.index(target)
        self.NormalizeMasterRows()
        eng = FormulaEngine(self.master_headers, self.master_rows)
        smap = dict((str(r[0]), r) for r in self.master_rows if len(r) > 0)
        undo_batch = []
        errors = 0
        self._is_undo_redo_running = True
        try:
            for gr in range(self.grid.Rows.Count):
                row = self.grid.Rows[gr]
                ser = row.Cells[0].Value
                if not ser:
                    continue
                mrow = smap.get(str(ser))
                if mrow is None:
                    continue
                val, err = eng.compute(d.get('expr', ''), mrow)
                if err:
                    errors += 1
                    continue
                old = str(mrow[ti] or "")
                if val != old:
                    row.Cells[ti].Value = val
                    mrow[ti] = val
                    undo_batch.append((gr, ti, target, str(ser), old, val))
        finally:
            self._is_undo_redo_running = False
        if undo_batch:
            self.PushUndoAction(undo_batch)
        self.ScheduleFormulaRecalc(None)
        UI.TaskDialog.Show("Formulas", "Wrote {0} value(s) into '{1}' (rows currently shown).{2}\nUse 'Push Changes to Revit Model' to send them to Revit. Ctrl+Z undoes."
                           .format(len(undo_batch), target, ("\n{0} row(s) skipped because the formula returned an error.".format(errors)) if errors else ""))

    def OpenFormulaManager(self, sender=None, event=None):
        if not self.master_headers:
            UI.TaskDialog.Show("Formulas", "Extract data to the grid first.")
            return
        frm = FormulaManagerForm(self)
        frm.ShowDialog()

    # ---- helpers the Data Summary window uses on the main grid ----
    def ApplySerialFilter(self, serials):
        self.column_rules["Serial No"] = {'begins': '', 'ends': '', 'contains': ['', '', ''], 'logic': 'AND', 'checked': set(serials)}
        self.UpdateHeaderFilterBadges()
        self.PopulateGrid(self.txt_search.Text.lower())

    def ClearSerialFilter(self):
        if self.column_rules.pop("Serial No", None) is not None:
            self.UpdateHeaderFilterBadges()
            self.PopulateGrid(self.txt_search.Text.lower())

    def HighlightRowsBySerial(self, serials, color):
        try:
            eid_col = self.master_headers.index("Element ID")
        except ValueError:
            return
        want = set(str(s) for s in serials)
        for r in self.master_rows:
            if str(r[0]) in want and len(r) > eid_col:
                self.highlighted_rows[str(r[eid_col])] = color
        self.PopulateGrid(self.txt_search.Text.lower())

    def ClearRowHighlights(self, sender=None, event=None):
        self.highlighted_rows.clear()
        self.PopulateGrid(self.txt_search.Text.lower())

    def SelectRowsBySerial(self, serials):
        want = set(str(s) for s in serials)
        self.grid.ClearSelection()
        first = -1
        for gr in range(self.grid.Rows.Count):
            v = self.grid.Rows[gr].Cells[0].Value
            if v and str(v) in want:
                self.grid.Rows[gr].Selected = True
                if first < 0:
                    first = gr
        if first >= 0:
            try:
                self.grid.FirstDisplayedScrollingRowIndex = first
            except Exception:
                pass

    def OpenDataSummary(self, sender=None, event=None):
        if not self.master_rows:
            UI.TaskDialog.Show("Info", "Extract data to the grid first.")
            return
        try:
            if self._summary_form is not None and not self._summary_form.IsDisposed:
                self._summary_form.RefreshAll()
                self._summary_form.Show()
                self._summary_form.BringToFront()
                return
        except Exception:
            self._summary_form = None
        frm = DataSummaryForm(self)
        self._summary_form = frm
        frm.Show()

    def OpenFileCompare(self, sender=None, event=None):
        frm = FileCompareForm(self)
        frm.Show()

    def OpenShortcutsHelp(self, sender=None, event=None):
        frm = ShortcutsHelpForm()
        frm.ShowDialog()

    def OpenGridSettings(self, sender, event):
        if not self.master_headers:
            UI.TaskDialog.Show("Info", "Extract data to grid first.")
            return
        frm = GridSettingsForm(self.master_headers, self.grouping_keys, self.grid_colors)
        if frm.ShowDialog() == DialogResult.OK:
            self.grouping_keys = frm.updated_keys
            self.grid_colors = frm.updated_colors
            for i in range(self.grid.Columns.Count):
                if self.grid.Columns[i].ReadOnly:
                    self.grid.Columns[i].DefaultCellStyle.BackColor = self.grid_colors["readonly"]
            self.PopulateGrid(self.txt_search.Text.lower())

    def OnGridCellClick(self, sender, event):
        if event.RowIndex < 0 or event.RowIndex >= self.grid.Rows.Count:
            return
        if event.RowIndex in self._manual_group_header_rows:
            gid = self._manual_group_header_rows[event.RowIndex]
            if gid in self.manual_groups:
                self.manual_groups[gid]['collapsed'] = not self.manual_groups[gid].get('collapsed', False)
                self.PopulateGrid(self.txt_search.Text.lower())
            return
        self.LoadElementProperties(event.RowIndex)

    # ----------------------------------------------------
    # MANUAL / RULE-BASED ROW GROUPING
    # ----------------------------------------------------
    def GetSelectedRowSerials(self):
        serials = set()
        if self.grid.SelectedRows and self.grid.SelectedRows.Count > 0:
            for r in self.grid.SelectedRows:
                if r.Index not in self._manual_group_header_rows and r.Cells[1].Value:
                    serials.add(str(r.Cells[0].Value))
        if not serials and self.grid.SelectedCells and self.grid.SelectedCells.Count > 0:
            for c in self.grid.SelectedCells:
                if c.RowIndex not in self._manual_group_header_rows and self.grid.Rows[c.RowIndex].Cells[1].Value:
                    serials.add(str(self.grid.Rows[c.RowIndex].Cells[0].Value))
        return serials

    def GroupSelectedRows(self, sender=None, event=None):
        serials = self.GetSelectedRowSerials()
        if len(serials) < 2:
            UI.TaskDialog.Show("Group Selected Rows", "Select at least two rows in the grid first (click row headers, or Ctrl/Shift-click cells).")
            return
        prompt = TextInputForm("Group Selected Rows", "Name for this group:", "Group {0}".format(self._manual_group_seq))
        if prompt.ShowDialog() != DialogResult.OK:
            return
        name = prompt.result_text.strip() or "Group {0}".format(self._manual_group_seq)
        gid = self._manual_group_seq
        self._manual_group_seq += 1
        # a row can only belong to one manual group - moving it here removes it from any other
        for s in serials:
            old_gid = self.serial_to_group.get(s)
            if old_gid is not None and old_gid in self.manual_groups:
                self.manual_groups[old_gid]['serials'].discard(s)
        self.manual_groups[gid] = {'name': name, 'serials': set(serials), 'collapsed': True}
        for s in serials:
            self.serial_to_group[s] = gid
        self.PopulateGrid(self.txt_search.Text.lower())

    def UngroupSelected(self, sender=None, event=None):
        gid = None
        if self.grid.CurrentCell and self.grid.CurrentCell.RowIndex in self._manual_group_header_rows:
            gid = self._manual_group_header_rows[self.grid.CurrentCell.RowIndex]
        if gid is None:
            serials = self.GetSelectedRowSerials()
            for s in serials:
                if s in self.serial_to_group:
                    gid = self.serial_to_group[s]
                    break
        if gid is None or gid not in self.manual_groups:
            UI.TaskDialog.Show("Ungroup", "Click a group's header row (or a row inside it), or select grouped rows, then try again.")
            return
        for s in list(self.manual_groups[gid]['serials']):
            self.serial_to_group.pop(s, None)
        del self.manual_groups[gid]
        self.PopulateGrid(self.txt_search.Text.lower())

    def UngroupAll(self, sender=None, event=None):
        self.manual_groups = {}
        self.serial_to_group = {}
        self.PopulateGrid(self.txt_search.Text.lower())

    def RowMatchesGroupRule(self, val_str, rule_type, arg1, arg2):
        v = val_str.lower()
        try:
            if rule_type == "Equals":
                return v == arg1.lower()
            elif rule_type == "Contains":
                return arg1.lower() in v
            elif rule_type == "Begins With":
                return v.startswith(arg1.lower())
            elif rule_type == "Ends With":
                return v.endswith(arg1.lower())
            elif rule_type == "Regex":
                return bool(re.search(arg1, val_str))
            elif rule_type == "Numeric Range":
                num = float(val_str)
                lo = float(arg1) if arg1.strip() != "" else float("-inf")
                hi = float(arg2) if arg2.strip() != "" else float("inf")
                return lo <= num <= hi
        except Exception:
            return False
        return False

    def CreateManualGroupFromRule(self, column_name, rule_type, arg1, arg2, group_name):
        if column_name not in self.master_headers:
            return 0
        col_idx = self.master_headers.index(column_name)
        matched_serials = set()
        for row in self.master_rows:
            val = str(row[col_idx]) if col_idx < len(row) and row[col_idx] is not None else ""
            if self.RowMatchesGroupRule(val, rule_type, arg1, arg2):
                matched_serials.add(str(row[0]))
        if not matched_serials:
            return 0
        gid = self._manual_group_seq
        self._manual_group_seq += 1
        for s in matched_serials:
            old_gid = self.serial_to_group.get(s)
            if old_gid is not None and old_gid in self.manual_groups:
                self.manual_groups[old_gid]['serials'].discard(s)
        self.manual_groups[gid] = {'name': group_name, 'serials': matched_serials, 'collapsed': True}
        for s in matched_serials:
            self.serial_to_group[s] = gid
        self.PopulateGrid(self.txt_search.Text.lower())
        return len(matched_serials)

    def OpenGroupByRule(self, sender=None, event=None):
        if not self.master_rows:
            UI.TaskDialog.Show("Info", "Extract data to grid first.")
            return
        dlg = GroupByRuleForm(self)
        dlg.Show()

    def OpenGroupingMenu(self, sender, event):
        if not self.master_rows:
            UI.TaskDialog.Show("Info", "Extract data to grid first.")
            return
        menu = ToolStripDropDown()

        btn1 = ToolStripButton("Group Selected Rows (collapsible)...")
        btn1.Font = Font(btn1.Font, FontStyle.Bold)
        btn1.Click += lambda s, e: self.GroupSelectedRows()
        menu.Items.Add(btn1)

        btn2 = ToolStripButton("Group By Rule...")
        btn2.Click += lambda s, e: self.OpenGroupByRule()
        menu.Items.Add(btn2)

        menu.Items.Add(ToolStripSeparator())

        btn3 = ToolStripButton("Ungroup This Group / Selected Rows")
        btn3.Click += lambda s, e: self.UngroupSelected()
        menu.Items.Add(btn3)

        btn4 = ToolStripButton("Ungroup ALL Manual Groups")
        btn4.Click += lambda s, e: self.UngroupAll()
        menu.Items.Add(btn4)

        menu.Items.Add(ToolStripSeparator())

        btn5 = ToolStripButton("Group Rows By This Column (toggle)")
        btn5.Click += lambda s, e: self.ToggleGroupByCurrentColumn()
        menu.Items.Add(btn5)

        btn6 = ToolStripButton("Clear All Column Grouping")
        btn6.Click += lambda s, e: self.ClearAllGrouping()
        menu.Items.Add(btn6)

        pt = self.btn_grouping.PointToScreen(Point(0, self.btn_grouping.Height))
        menu.Show(pt)

    def LoadElementProperties(self, row_index):
        try:
            if row_index < 0 or row_index >= self.grid.Rows.Count:
                return
            cell_value = self.grid.Rows[row_index].Cells[1].Value
            if not cell_value:
                self.lbl_element_info.Text = "Selected: Group Separator"
                return

            elem_id = MakeElementId(str(cell_value))
            elem = doc.GetElement(elem_id)
            if not elem:
                return

            self.current_elem_id = elem_id
            self.current_row_index = row_index

            elem_info = "ID: {}".format(GetIdVal(elem_id))
            if elem.Category:
                elem_info += " | Cat: {}".format(elem.Category.Name)
            if hasattr(elem, "FamilyName") and elem.FamilyName:
                elem_info += " | Fam: {}".format(elem.FamilyName)
            if hasattr(elem, "Name") and elem.Name:
                elem_info += " | Type: {}".format(elem.Name)
            self.lbl_element_info.Text = "Selected: " + elem_info

            level_name = "N/A"
            if hasattr(elem, 'LevelId') and elem.LevelId and elem.LevelId != DB.ElementId.InvalidElementId:
                lvl_elem = doc.GetElement(elem.LevelId)
                if lvl_elem:
                    level_name = lvl_elem.Name
            else:
                for p_name in ["Level", "Reference Level", "Base Constraint", "Schedule Level"]:
                    p = elem.LookupParameter(p_name)
                    if p and p.AsElementId() != DB.ElementId.InvalidElementId:
                        lvl_elem = doc.GetElement(p.AsElementId())
                        if lvl_elem:
                            level_name = lvl_elem.Name
                            break

            level_index = -1
            for i in range(self.cb_level.Items.Count):
                if self.cb_level.Items[i] == level_name:
                    level_index = i
                    break
            self.cb_level.SelectedIndex = level_index if level_index >= 0 else -1

            self.PopulateTypesForElement(elem)
            current_type_name = elem.Name if hasattr(elem, "Name") else ""
            type_index = -1
            for i in range(self.cb_type.Items.Count):
                if current_type_name and current_type_name in str(self.cb_type.Items[i]):
                    type_index = i
                    break
            self.cb_type.SelectedIndex = type_index if type_index >= 0 else -1
        except Exception:
            pass

    def PopulateTypesForElement(self, element):
        self.cb_type.Items.Clear()
        self.type_ids = []
        if not element or not element.Category:
            return
        cat_id = element.Category.Id
        collector = DB.FilteredElementCollector(doc).OfCategoryId(cat_id).WhereElementIsElementType()
        type_elements = []
        for type_elem in collector:
            fam_name, type_name = GetRobustNames(type_elem, None)
            type_elements.append((fam_name, type_name, type_elem.Id))

        type_elements.sort(key=lambda x: (x[0], x[1]))
        for fam_name, type_name, type_id in type_elements:
            self.cb_type.Items.Add("{} : {}".format(fam_name, type_name))
            self.type_ids.append(type_id)

    def ApplyLevelChanges(self, sender, event):
        if self.current_elem_id is None or self.cb_level.SelectedIndex < 0:
            UI.TaskDialog.Show("Warning", "Select an element and target level first.")
            return

        level_name = str(self.cb_level.SelectedItem)
        target_level_id = self.level_ids[level_name]
        curr_eid = self.current_elem_id
        curr_row = self.current_row_index

        def set_level_act(active_uidoc, args):
            act_doc = active_uidoc.Document
            t = DB.Transaction(act_doc, "Change Element Level")
            try:
                elem = act_doc.GetElement(MakeElementId(args['elem_id']))
                if not elem:
                    UI.TaskDialog.Show("Error", "Element could not be found.")
                    return

                t.Start()
                level_changed = False
                level_params = []
                for _bip_name in ("FAMILY_LEVEL_PARAM", "INSTANCE_REFERENCE_LEVEL_PARAM",
                                  "FAMILY_BASE_LEVEL_PARAM", "SCHEDULE_LEVEL_PARAM", "WALL_BASE_CONSTRAINT"):
                    _bip = getattr(DB.BuiltInParameter, _bip_name, None)   # a name missing in some Revit versions is skipped
                    if _bip is not None:
                        level_params.append(_bip)
                
                for bip in level_params:
                    p = elem.get_Parameter(bip)
                    if p and not p.IsReadOnly:
                        p.Set(args['target_level_id'])
                        level_changed = True
                        break

                if not level_changed:
                    for p_name in ["Level", "Reference Level", "Base Constraint", "Schedule Level"]:
                        p = elem.LookupParameter(p_name)
                        if p and not p.IsReadOnly:
                            p.Set(args['target_level_id'])
                            level_changed = True
                            break

                if not level_changed and hasattr(elem, 'LevelId'):
                    try:
                        elem.LevelId = args['target_level_id']
                        level_changed = True
                    except:
                        pass

                t.Commit()

                if level_changed:
                    col_idx = -1
                    for c in range(self.grid.ColumnCount):
                        if self.grid.Columns[c].Name.replace(" [Filtered]", "").strip() == "Level":
                            col_idx = c
                            break

                    if col_idx != -1 and 0 <= args['row_idx'] < self.grid.Rows.Count:
                        self.grid.Rows[args['row_idx']].Cells[col_idx].Value = args['level_name']
                        serial_val = str(self.grid.Rows[args['row_idx']].Cells[0].Value or "")
                        if "Level" in self.master_headers:
                            m_idx = self.master_headers.index("Level")
                            for m_row in self.master_rows:
                                if str(m_row[0]) == serial_val:
                                    m_row[m_idx] = args['level_name']
                                    break
                    UI.TaskDialog.Show("Success", "Level changed to: " + args['level_name'])
                else:
                    UI.TaskDialog.Show("Failed", "Level parameter is read-only or element is face/wall hosted.")
            except Exception as ex:
                if t.HasStarted():
                    t.RollBack()
                UI.TaskDialog.Show("Error", str(ex))

        self.action_handler.action = set_level_act
        self.action_handler.args = {'elem_id': curr_eid, 'target_level_id': target_level_id, 'row_idx': curr_row, 'level_name': level_name}
        self.action_event.Raise()

    def ApplyTypeChanges(self, sender, event):
        if self.current_elem_id is None or self.cb_type.SelectedIndex < 0:
            UI.TaskDialog.Show("Warning", "Select an element and target type first.")
            return

        type_id = self.type_ids[self.cb_type.SelectedIndex]
        type_name = str(self.cb_type.SelectedItem).split(" : ")[-1]
        curr_eid = self.current_elem_id
        curr_row = self.current_row_index

        def set_type_act(active_uidoc, args):
            act_doc = active_uidoc.Document
            t = DB.Transaction(act_doc, "Change Element Type")
            try:
                elem = act_doc.GetElement(MakeElementId(args['elem_id']))
                if not elem:
                    UI.TaskDialog.Show("Error", "Element not found.")
                    return

                t.Start()
                symbol = act_doc.GetElement(MakeElementId(args['type_id']))
                if hasattr(symbol, "IsActive") and not symbol.IsActive:
                    symbol.Activate()
                    act_doc.Regenerate()

                elem.ChangeTypeId(MakeElementId(args['type_id']))
                t.Commit()

                col_idx = -1
                for c in range(self.grid.ColumnCount):
                    if self.grid.Columns[c].Name.replace(" [Filtered]", "").strip() == "Type":
                        col_idx = c
                        break

                if col_idx != -1 and 0 <= args['row_idx'] < self.grid.Rows.Count:
                    self.grid.Rows[args['row_idx']].Cells[col_idx].Value = args['type_name']
                    serial_val = str(self.grid.Rows[args['row_idx']].Cells[0].Value or "")
                    if "Type" in self.master_headers:
                        m_idx = self.master_headers.index("Type")
                        for m_row in self.master_rows:
                            if str(m_row[0]) == serial_val:
                                m_row[m_idx] = args['type_name']
                                break

                self.LoadElementProperties(args['row_idx'])
                UI.TaskDialog.Show("Success", "Type changed to: " + args['type_name'])
            except Exception as ex:
                if t.HasStarted():
                    t.RollBack()
                UI.TaskDialog.Show("Error", str(ex))

        self.action_handler.action = set_type_act
        self.action_handler.args = {'elem_id': curr_eid, 'type_id': type_id, 'row_idx': curr_row, 'type_name': type_name}
        self.action_event.Raise()

    def GetSelectedElementIdsFromGrid(self):
        target_ids = []
        seen_ints = set()
        elem_id_col_idx = 1

        for i in range(self.grid.ColumnCount):
            raw_name = self.grid.Columns[i].Name.replace(" [Filtered]", "").strip()
            if raw_name == "Element ID":
                elem_id_col_idx = i
                break

        rows_to_check = set()
        if self.grid.SelectedRows and self.grid.SelectedRows.Count > 0:
            for r in self.grid.SelectedRows:
                rows_to_check.add(r.Index)

        if self.grid.SelectedCells and self.grid.SelectedCells.Count > 0:
            for c in self.grid.SelectedCells:
                rows_to_check.add(c.RowIndex)

        if not rows_to_check and self.grid.CurrentCell:
            rows_to_check.add(self.grid.CurrentCell.RowIndex)

        for r_idx in rows_to_check:
            if 0 <= r_idx < self.grid.RowCount:
                val = self.grid.Rows[r_idx].Cells[elem_id_col_idx].Value
                if val:
                    val_str = str(val).strip()
                    if val_str.isdigit():
                        int_id = int(val_str)
                        if int_id not in seen_ints:
                            seen_ints.add(int_id)
                            target_ids.append(MakeElementId(int_id))

        return target_ids

    def GetOpenableViews(self):
        """Returns {display_name: ElementId} for views a user could reasonably open
        (excludes templates, schedules, sheets, legends, browsers, reports)."""
        view_dict = {}
        bad_names = ["Schedule", "PanelSchedule", "ColumnSchedule", "Legend", "DrawingSheet",
                     "Internal", "ProjectBrowser", "SystemBrowser", "Report", "CostReport",
                     "LoadsReport", "PressureLossReport", "Undefined"]
        bad_types = set()
        for n in bad_names:
            try:
                bad_types.add(getattr(DB.ViewType, n))
            except Exception:
                pass
        views = DB.FilteredElementCollector(doc).OfClass(DB.View).ToElements()
        for v in views:
            try:
                if v.IsTemplate:
                    continue
                if v.ViewType in bad_types:
                    continue
                if isinstance(v, (DB.ViewSchedule, DB.ViewSheet)):
                    continue
                disp_name = "[{0}] {1}".format(str(v.ViewType), v.Name)
                view_dict[disp_name] = v.Id
            except Exception:
                continue
        return view_dict

    def ZoomToSelectedElementCurrent(self, sender=None, event=None):
        """Regular zoom: select + zoom to the element in the CURRENT active view."""
        target_ids = self.GetSelectedElementIdsFromGrid()
        if not target_ids:
            UI.TaskDialog.Show("Warning", "Please select valid element rows or cells in the grid.")
            return
        try:
            self.zoom_handler.target_element_ids = target_ids
            self.zoom_handler.target_view_id = None
            self.zoom_event.Raise()
        except Exception as ex:
            UI.TaskDialog.Show("Zoom Error", str(ex))

    def ZoomToSelectedElement(self, sender=None, event=None):
        target_ids = self.GetSelectedElementIdsFromGrid()
        if not target_ids:
            UI.TaskDialog.Show("Warning", "Please select valid element rows or cells in the grid.")
            return

        view_dict = self.GetOpenableViews()
        current_name = None
        try:
            active_view = doc.ActiveView
            if active_view is not None:
                current_name = "[{0}] {1}".format(str(active_view.ViewType), active_view.Name)
        except Exception:
            pass

        if not view_dict:
            # Fall back to the old behavior if no views could be enumerated
            try:
                self.zoom_handler.target_element_ids = target_ids
                self.zoom_handler.target_view_id = None
                self.zoom_event.Raise()
            except Exception as ex:
                UI.TaskDialog.Show("Zoom Error", str(ex))
            return

        dlg = ViewSelectorForm(view_dict, current_view_name=current_name)
        if dlg.ShowDialog() == DialogResult.OK:
            try:
                self.zoom_handler.target_element_ids = target_ids
                self.zoom_handler.target_view_id = dlg.selected_view_id
                self.zoom_event.Raise()
            except Exception as ex:
                UI.TaskDialog.Show("Zoom Error", str(ex))

    def SelectInRevit(self, sender, event):
        target_ids = self.GetSelectedElementIdsFromGrid()
        if target_ids:
            try:
                self.select_handler.target_element_ids = target_ids
                self.select_event.Raise()
            except Exception as ex:
                UI.TaskDialog.Show("Selection Error", str(ex))
        else:
            UI.TaskDialog.Show("Warning", "Please select valid element rows or cells in the grid.")

    def MenuEdit(self, sender, event):
        if self.grid.CurrentCell and not self.grid.CurrentCell.ReadOnly:
            self.grid.BeginEdit(True)

    def OnFormKeyDown(self, sender, e):
        """All shortcuts are handled here (form KeyPreview) so they work no matter
        which control has focus. Text-editing keys are left alone while typing."""
        try:
            k = e.KeyCode
            ctrl = e.Control
            shift = e.Shift
            alt = e.Alt

            editing = False
            try:
                editing = self.grid.IsCurrentCellInEditMode or isinstance(self.ActiveControl, (TextBox, ComboBox))
            except Exception:
                pass

            def done():
                e.Handled = True
                e.SuppressKeyPress = True

            if k == Keys.F1:
                self.OpenShortcutsHelp(); done(); return
            if k == Keys.F5:
                self.RefreshData(None, None); done(); return
            if not ctrl and k == Keys.Delete:
                if not editing:
                    self.DeleteSelectedCells(); done()
                return
            if not ctrl:
                return

            text_keys = (Keys.Z, Keys.Y, Keys.V, Keys.C, Keys.X, Keys.A)
            if editing and not shift and not alt and k in text_keys:
                return

            if k == Keys.Z and alt:
                self.ZoomToSelectedElement(None, None)
            elif k == Keys.Z and shift:
                self.ZoomToSelectedElementCurrent(None, None)
            elif k == Keys.Z:
                self.Undo()
            elif k == Keys.Y:
                self.Redo()
            elif k == Keys.V and shift:
                self.OpenRegexValidator()
            elif k == Keys.V:
                self.PasteFromClipboard()
            elif k == Keys.F and shift:
                self.ResetAllColumnFilters(None, None)
            elif k == Keys.F or k == Keys.H:
                self.OpenFindReplace(selection_only=False)
            elif k == Keys.E and shift:
                self.ExportToExcel(None, None)
            elif k == Keys.E:
                self.OpenMultiColumnExtractor()
            elif k == Keys.T:
                self.OpenTextToColumns()
            elif k == Keys.G:
                self.OpenTagGenerator()
            elif k == Keys.B:
                self.OpenBulkSelection(None, None)
            elif k == Keys.R:
                self.RefreshData(None, None)
            elif k == Keys.S and shift:
                self.SelectInRevit(None, None)
            elif k == Keys.S:
                self.SaveConfigFile(None, None)
            elif k == Keys.O:
                self.LoadConfigFile(None, None)
            elif k == Keys.I:
                self.ImportExcelOrCsv(None, None)
            elif k == Keys.X and shift:
                self.OpenFormulaManager()
            elif k == Keys.D and shift:
                self.OpenDataSummary()
            elif k == Keys.D:
                self.HighlightDuplicates(None, None)
            elif k == Keys.M:
                self.ToggleRowMatch()
            elif k == Keys.N and shift:
                self.OpenNearestElementFinder()
            elif k == Keys.P:
                self.OpenParameterHandler()
            elif k == Keys.A and shift:
                self.ApplyToRevit(None, None)
            else:
                return
            done()
        except Exception as ex:
            UI.TaskDialog.Show("Shortcut Error", str(ex))

    def OnGridKeyDown(self, sender, e):
        # kept for compatibility; shortcuts are handled in OnFormKeyDown
        pass

    def ApplyToRevit(self, sender, event):
        if self.grid.Rows.Count == 0:
            return

        col_map = {}
        for i in range(self.grid.ColumnCount):
            col_name = self.grid.Columns[i].Name.replace(" [Filtered]", "").strip()
            if col_name.startswith("Host: "):
                col_map[i] = (col_name.replace("Host: ", ""), col_name)
            elif col_name.startswith("(Host) "):
                col_map[i] = (col_name.replace("(Host) ", ""), col_name)
            elif not self.IsHeaderReadOnly(col_name):
                col_map[i] = (col_name, col_name)

        row_payload = []
        for row_idx in range(self.grid.Rows.Count):
            row = self.grid.Rows[row_idx]
            if not row.Cells[1].Value or str(row.Cells[1].Value).strip() == "":
                continue
            eid_str = str(row.Cells[1].Value).strip()
            
            changed_param_vals = {}
            for col_i, (param_name, raw_header_key) in col_map.items():
                cell_val = row.Cells[col_i].Value
                val_str = str(cell_val).strip() if cell_val is not None else ""
                
                orig_val = ""
                if eid_str in self._original_data_cache:
                    orig_val = self._original_data_cache[eid_str].get(raw_header_key, "")
                    if orig_val is None:
                        orig_val = ""
                    else:
                        orig_val = str(orig_val).strip()

                if val_str != orig_val:
                    changed_param_vals[param_name] = (val_str, raw_header_key)

            if changed_param_vals:
                row_payload.append((eid_str, changed_param_vals))

        if not row_payload:
            UI.TaskDialog.Show("Info", "No modified parameter values were detected to push.")
            return

        def custom_push_routine_act(active_uidoc, args):
            act_doc = active_uidoc.Document
            t = DB.Transaction(act_doc, "Smart Parameter Push Routine")
            t.Start()
            updated_count = 0
            skipped_locked_count = 0

            for elem_id_str, p_dict in args['payload']:
                try:
                    elem_id = MakeElementId(elem_id_str)
                    elem = act_doc.GetElement(elem_id)
                    if not elem:
                        continue

                    if hasattr(elem, "Pinned") and elem.Pinned:
                        skipped_locked_count += 1
                        continue

                    elem_type = act_doc.GetElement(elem.GetTypeId()) if elem.GetTypeId() != DB.ElementId.InvalidElementId else None
                    row_updated = False

                    for param_name, (val_to_set, raw_header_key) in p_dict.items():
                        p = elem.LookupParameter(param_name)
                        if not p or p.IsReadOnly:
                            if elem_type:
                                p_type = elem_type.LookupParameter(param_name)
                                if p_type and not p_type.IsReadOnly:
                                    p = p_type

                        if not p or p.IsReadOnly:
                            continue

                        success = False
                        storage_type = p.StorageType

                        if storage_type in [DB.StorageType.Double, DB.StorageType.Integer] and val_to_set != "":
                            try:
                                success = p.SetValueString(val_to_set)
                            except:
                                pass

                        if not success:
                            try:
                                if storage_type == DB.StorageType.String:
                                    p.Set(val_to_set)
                                    success = True
                                elif storage_type == DB.StorageType.Integer:
                                    if val_to_set != "":
                                        int_val = int(float(val_to_set))
                                        p.Set(int_val)
                                        success = True
                                elif storage_type == DB.StorageType.Double:
                                    if val_to_set != "":
                                        dbl_val = float(val_to_set)
                                        p.Set(dbl_val)
                                        success = True
                            except:
                                pass

                        if success:
                            row_updated = True
                            if elem_id_str in self._original_data_cache:
                                self._original_data_cache[elem_id_str][raw_header_key] = val_to_set

                    if row_updated:
                        updated_count += 1

                except Exception:
                    pass

            t.Commit()
            report_msg = "Parameter Push Complete:\n\n- Modified Elements Updated: {}".format(updated_count)
            if skipped_locked_count > 0:
                report_msg += "\n- Elements Skipped (Pinned/Locked): {}".format(skipped_locked_count)
            UI.TaskDialog.Show("Transaction Report", report_msg)

        self.action_handler.action = custom_push_routine_act
        self.action_handler.args = {'payload': row_payload}
        self.action_event.Raise()

    def _grid_as_table(self):
        headers = [self.grid.Columns[c].Name.replace(" [Filtered]", "").strip() for c in range(self.grid.ColumnCount)]
        rows = []
        for r in range(self.grid.Rows.Count):
            rows.append([("" if self.grid.Rows[r].Cells[c].Value is None else str(self.grid.Rows[r].Cells[c].Value))
                         for c in range(self.grid.ColumnCount)])
        return headers, rows

    def ExportToExcel(self, sender, event):
        """Opens the data in Excel when Excel is installed; otherwise (or if Excel fails)
        saves a real .xlsx / .csv file directly - works on any Revit version."""
        if self.grid.Rows.Count == 0:
            return

        excel_error = None
        if EXCEL_AVAILABLE:
            try:
                self.lbl_element_info.Text = "Exporting to Excel... Please wait."
                self.Refresh()

                excel = Excel.ApplicationClass()
                excel.Visible = False
                excel.DisplayAlerts = False
                wb = excel.Workbooks.Add()
                ws = wb.Worksheets(1)

                rows_count = self.grid.Rows.Count
                cols_count = self.grid.ColumnCount
                arr = Array.CreateInstance(Object, rows_count + 1, cols_count)
                for c in range(cols_count):
                    arr[0, c] = self.grid.Columns[c].Name.replace(" [Filtered]", "").strip()

                for r in range(rows_count):
                    for c in range(cols_count):
                        cell_val = self.grid.Rows[r].Cells[c].Value
                        arr[r + 1, c] = str(cell_val) if cell_val is not None else ""

                target_range = ws.Range[ws.Cells[1, 1], ws.Cells[rows_count + 1, cols_count]]
                target_range.Value2 = arr
                header_range = ws.Range[ws.Cells[1, 1], ws.Cells[1, cols_count]]
                header_range.Interior.Color = ColorTranslator.ToOle(Color.LightGray)
                header_range.Font.Bold = True

                target_range.Columns.AutoFit()
                excel.Visible = True
                excel.DisplayAlerts = True
                self.lbl_element_info.Text = "Selected Element: None"
                return
            except Exception as ex:
                excel_error = ex
                self.lbl_element_info.Text = "Selected Element: None"

        # ---- no Excel (or Excel failed): save a file directly ----
        dlg = SaveFileDialog()
        dlg.Filter = "Excel Workbook (*.xlsx)|*.xlsx|CSV File (*.csv)|*.csv"
        dlg.FileName = "Revit_Report_Export.xlsx"
        if dlg.ShowDialog() != DialogResult.OK:
            return
        headers, rows = self._grid_as_table()
        try:
            if dlg.FileName.lower().endswith(".csv"):
                with open(dlg.FileName, 'w' if sys.version_info[0] >= 3 else 'wb') as csvfile:
                    writer = csv.writer(csvfile, lineterminator='\n')
                    writer.writerow(headers)
                    for r in rows:
                        writer.writerow(r)
            else:
                WriteXlsxNoExcel(dlg.FileName, headers, rows)
            note = "" if excel_error is None else "\n\n(Excel could not be used: %s)" % excel_error
            UI.TaskDialog.Show("Success", "Exported %d rows to:\n%s%s" % (len(rows), dlg.FileName, note))
        except Exception as ex:
            UI.TaskDialog.Show("Export Error", "%s\n\n%s" % (ex, traceback.format_exc()))

# ----------------------------------------------------
# 5. EXECUTION & LIFETIME PERSISTENCE
# ----------------------------------------------------
if "__persistent_instances__" not in globals():
    __persistent_instances__ = []

_DTM_FORM_SLOT = "DataTagManager.MainForm"

if __name__ == "__main__" or "__dtm_host__" in globals():
    try:
        # already open?  -> just bring it to the front instead of opening a second copy
        _existing = None
        try:
            _existing = System.AppDomain.CurrentDomain.GetData(_DTM_FORM_SLOT)
        except Exception:
            _existing = None
        _reuse = False
        try:
            if _existing is not None and not _existing.IsDisposed and _existing.Visible:
                if _existing.WindowState == System.Windows.Forms.FormWindowState.Minimized:
                    _existing.WindowState = System.Windows.Forms.FormWindowState.Normal
                _existing.Activate()
                _existing.BringToFront()
                _reuse = True
        except Exception:
            _reuse = False

        if not _reuse:
            main_form = MainReportForm()
            __persistent_instances__.append(main_form)
            __persistent_instances__.append(main_form.action_event)
            __persistent_instances__.append(main_form.param_event)
            __persistent_instances__.append(main_form.zoom_event)
            __persistent_instances__.append(main_form.select_event)
            try:
                System.AppDomain.CurrentDomain.SetData(_DTM_FORM_SLOT, main_form)
            except Exception:
                pass

            def on_form_closed(s, e):
                try:
                    if s in __persistent_instances__:
                        __persistent_instances__.remove(s)
                except:
                    pass
                try:
                    if System.AppDomain.CurrentDomain.GetData(_DTM_FORM_SLOT) is s:
                        System.AppDomain.CurrentDomain.SetData(_DTM_FORM_SLOT, None)
                except:
                    pass

            main_form.FormClosed += on_form_closed

            revit_hwnd = None
            try:
                if hasattr(__revit__, 'MainWindowHandle'):
                    revit_hwnd = __revit__.MainWindowHandle
                elif hasattr(uidoc, 'Application') and hasattr(uidoc.Application, 'MainWindowHandle'):
                    revit_hwnd = uidoc.Application.MainWindowHandle
            except:
                pass

            try:
                int_types = (int, long)
            except NameError:
                int_types = (int,)

            if revit_hwnd and isinstance(revit_hwnd, IntPtr):
                main_form.Show(RevitWindowWrapper(revit_hwnd))
            elif revit_hwnd and isinstance(revit_hwnd, int_types):
                main_form.Show(RevitWindowWrapper(IntPtr(revit_hwnd)))
            else:
                main_form.Show()
    except Exception as e:
        UI.TaskDialog.Show("Python Script Error", traceback.format_exc())

# ----------------------------------------------------
# DESIGNED BY
# 
# THAJUDEEN MUHAMMAD NIZAR
# NO : 49/66, ST LAZARUS RD,
# DENIYA WATHTHA, NEGOMBO
# SRI LANKA
# 
# CONTACT : +94 76 214 2843
# MAIL : TMNIZAR1982@GMAIL.COM
# ----------------------------------------------------
