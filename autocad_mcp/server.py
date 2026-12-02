"""AutoCAD MCP server.

Controls a running AutoCAD (Windows) through its COM/ActiveX automation API.
All COM work runs on one dedicated STA thread, so MCP requests never touch
AutoCAD objects from the wrong apartment.
"""

from __future__ import annotations

import io
import json
import os
import queue
import tempfile
import textwrap
import threading
import time
import traceback
import uuid
from pathlib import Path
from typing import Any, Callable

import pythoncom
import win32com.client
from win32com.client import VARIANT

try:  # mcp >= 2.0
    from mcp.server.mcpserver import Image, MCPServer as _Server
except ImportError:  # mcp 1.x
    from mcp.server.fastmcp import FastMCP as _Server, Image

PROG_IDS = [p for p in os.environ.get("AUTOCAD_PROGID", "").split(",") if p] or [
    "AutoCAD.Application.26",
    "AutoCAD.Application",
]
COM_TIMEOUT = float(os.environ.get("AUTOCAD_MCP_TIMEOUT", "120"))
RPC_E_CALL_REJECTED = -2147418111
RPC_E_SERVERCALL_RETRYLATER = -2147417846

# --------------------------------------------------------------------------- COM worker


class ComWorker:
    """Runs callables on a single COM STA thread that owns the AutoCAD connection."""

    def __init__(self) -> None:
        self._jobs: queue.Queue = queue.Queue()
        self._thread = threading.Thread(target=self._loop, name="AutoCADCom", daemon=True)
        self._thread.start()
        self.app = None

    def _loop(self) -> None:
        pythoncom.CoInitialize()
        while True:
            func, box, done = self._jobs.get()
            try:
                box["result"] = func()
            except BaseException as exc:  # noqa: BLE001
                box["error"] = exc
                box["trace"] = traceback.format_exc()
            finally:
                done.set()

    def call(self, func: Callable[[], Any], timeout: float = COM_TIMEOUT) -> Any:
        box: dict = {}
        done = threading.Event()
        self._jobs.put((func, box, done))
        if not done.wait(timeout):
            raise TimeoutError(f"AutoCAD did not respond within {timeout:.0f}s (is a dialog open?)")
        if "error" in box:
            raise box["error"]
        return box.get("result")

    # Runs on the COM thread only.
    def acad(self):
        if self.app is not None:
            try:
                _ = self.app.Name
                return self.app
            except Exception:
                self.app = None
        last_error = None
        for prog_id in PROG_IDS:
            try:
                self.app = win32com.client.GetActiveObject(prog_id)
                return self.app
            except Exception as exc:  # noqa: BLE001
                last_error = exc
        raise RuntimeError(
            "No running AutoCAD instance found. Start AutoCAD (same Windows user) and try again. "
            f"Last COM error: {last_error}"
        )


worker = ComWorker()


def retry(func: Callable[[], Any], attempts: int = 60, delay: float = 0.25) -> Any:
    """Retry COM calls that AutoCAD rejects while it is busy."""
    for i in range(attempts):
        try:
            return func()
        except pythoncom.com_error as exc:
            if exc.hresult in (RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER) and i < attempts - 1:
                time.sleep(delay)
                continue
            raise


def on_com(func: Callable[[], Any], timeout: float = COM_TIMEOUT) -> Any:
    return worker.call(lambda: retry(func), timeout=timeout)


# --------------------------------------------------------------------------- helpers (COM thread)


def pt(x: float, y: float, z: float = 0.0):
    return VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, (float(x), float(y), float(z)))


def doubles(values):
    return VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, tuple(float(v) for v in values))


def doc():
    app = worker.acad()
    if app.Documents.Count == 0:
        app.Documents.Add()
    return app.ActiveDocument


def wait_idle(timeout: float = 60.0) -> bool:
    app = worker.acad()
    end = time.time() + timeout
    while time.time() < end:
        try:
            if app.GetAcadState().IsQuiescent:
                return True
        except pythoncom.com_error:
            pass
        pythoncom.PumpWaitingMessages()
        time.sleep(0.1)
    return False


def space(name: str = "model"):
    d = doc()
    return d.PaperSpace if name.lower().startswith("paper") else d.ModelSpace


def to_py(value: Any) -> Any:
    if isinstance(value, (list, tuple)):
        return [to_py(v) for v in value]
    if isinstance(value, (str, int, float, bool)) or value is None:
        return value
    try:
        return str(value)
    except Exception:
        return repr(value)


def entity_summary(ent) -> dict:
    info: dict[str, Any] = {}
    for attr in ("Handle", "ObjectName", "Layer", "Color", "Linetype", "Lineweight"):
        try:
            info[attr] = to_py(getattr(ent, attr))
        except Exception:
            pass
    try:
        mn, mx = ent.GetBoundingBox()
        info["BoundingBox"] = [to_py(mn), to_py(mx)]
    except Exception:
        pass
    return info


GEOMETRY_PROPS = (
    "StartPoint", "EndPoint", "Center", "Radius", "Diameter", "StartAngle", "EndAngle", "Length",
    "Area", "Closed", "Coordinates", "InsertionPoint", "TextString", "Height", "Rotation",
    "Name", "EffectiveName", "XScaleFactor", "YScaleFactor", "ZScaleFactor", "Measurement",
    "Normal", "Thickness", "Width", "Elevation", "StyleName", "Visible", "TrueColor",
)


def entity_details(ent) -> dict:
    info = entity_summary(ent)
    for attr in GEOMETRY_PROPS:
        try:
            value = getattr(ent, attr)
        except Exception:
            continue
        if attr == "TrueColor":
            try:
                value = {"r": value.Red, "g": value.Green, "b": value.Blue, "colorIndex": value.ColorIndex}
            except Exception:
                continue
        info[attr] = to_py(value)
    return info


def by_handle(handle: str):
    return doc().HandleToObject(handle)


def finish(ent, layer: str = "", color: int | None = None) -> dict:
    if layer:
        ensure_layer(layer)
        ent.Layer = layer
    if color is not None:
        ent.Color = int(color)
    ent.Update()
    return entity_summary(ent)


def ensure_layer(name: str):
    layers = doc().Layers
    try:
        return layers.Item(name)
    except Exception:
        return layers.Add(name)


def lisp_string(value: str) -> str:
    return '"' + value.replace("\\", "/").replace('"', '\\"') + '"'


def _eval_lisp(expression: str, timeout: float) -> dict:
    d = doc()
    out = Path(tempfile.gettempdir()) / f"acad_mcp_{uuid.uuid4().hex}.txt"
    program = (
        "(progn (setq *mcp-r* (vl-catch-all-apply (function (lambda () " + expression + "))))"
        f"(setq *mcp-f* (open {lisp_string(str(out))} \"w\"))"
        "(if (vl-catch-all-error-p *mcp-r*)"
        " (write-line (strcat \"ERROR: \" (vl-catch-all-error-message *mcp-r*)) *mcp-f*)"
        " (write-line (strcat \"OK: \" (vl-prin1-to-string *mcp-r*)) *mcp-f*))"
        "(close *mcp-f*) (princ))\n"
    )
    d.SendCommand("(vl-load-com)\n" + program)
    end = time.time() + timeout
    while time.time() < end:
        pythoncom.PumpWaitingMessages()
        if out.exists():
            time.sleep(0.05)
            try:
                text = out.read_text(encoding="utf-8", errors="replace").strip()
                out.unlink(missing_ok=True)
                ok = text.startswith("OK: ")
                return {"success": ok, "result" if ok else "error": text[4:] if ok else text[7:]}
            except PermissionError:
                continue
        time.sleep(0.05)
    return {"success": False, "error": "Timed out waiting for AutoLISP (AutoCAD busy, a command is active, or a dialog is open)."}


# --------------------------------------------------------------------------- server

server = _Server(
    "AutoCAD MCP Server",
    instructions=textwrap.dedent(
        """
        Controls the user's running AutoCAD through COM automation.
        Start with autocad_status. Coordinates are drawing units, angles are degrees unless stated.
        Use the typed tools for common work, eval_lisp for AutoLISP/Visual LISP (vla-*, entmake,
        ssget...), run_command for any AutoCAD command line input, and execute_python for anything
        else in the full ActiveX object model. capture_view returns a screenshot to check results.
        """
    ).strip(),
)


def tool(func):
    return server.tool()(func)


@tool
def autocad_status() -> dict:
    """Report AutoCAD version, open documents, the active document and key drawing variables."""

    def run():
        app = worker.acad()
        d = doc()
        sysvars = {}
        for name in ("INSUNITS", "LUNITS", "LUPREC", "CLAYER", "CTAB", "TILEMODE", "EXTMIN", "EXTMAX", "DWGPREFIX"):
            try:
                sysvars[name] = to_py(d.GetVariable(name))
            except Exception:
                pass
        return {
            "application": app.Name,
            "version": app.Version,
            "documents": [app.Documents.Item(i).FullName or app.Documents.Item(i).Name for i in range(app.Documents.Count)],
            "active_document": d.FullName or d.Name,
            "saved": bool(d.Saved),
            "model_space_entities": d.ModelSpace.Count,
            "layers": d.Layers.Count,
            "blocks": d.Blocks.Count,
            "sysvars": sysvars,
        }

    return on_com(run)


@tool
def new_document(template: str = "") -> dict:
    """Create a new drawing, optionally from a .dwt template path, and make it active."""
    return on_com(lambda: {"name": (worker.acad().Documents.Add(template) if template else worker.acad().Documents.Add()).Name})


@tool
def open_document(path: str, read_only: bool = False) -> dict:
    """Open a DWG/DXF file and make it active."""
    return on_com(lambda: {"name": worker.acad().Documents.Open(path, read_only).FullName})


@tool
def activate_document(name: str) -> dict:
    """Activate an open document by its name or full path."""

    def run():
        docs = worker.acad().Documents
        for i in range(docs.Count):
            d = docs.Item(i)
            if name.lower() in (d.Name.lower(), (d.FullName or "").lower()):
                d.Activate()
                return {"active_document": d.Name}
        raise ValueError(f"No open document named {name!r}")

    return on_com(run)


@tool
def save_document(path: str = "", file_format: str = "") -> dict:
    """Save the active drawing. With path it does Save As; file_format can be e.g. 'dxf' or 'dwg'."""

    def run():
        d = doc()
        if not path:
            d.Save()
            return {"saved": d.FullName}
        if file_format.lower() == "dxf" or path.lower().endswith(".dxf"):
            d.SaveAs(path, 61)  # ac2018_dxf
        else:
            d.SaveAs(path)
        return {"saved": d.FullName}

    return on_com(run)


@tool
def close_document(save: bool = False, name: str = "") -> dict:
    """Close the active (or named) document, optionally saving it."""

    def run():
        docs = worker.acad().Documents
        target = doc()
        if name:
            for i in range(docs.Count):
                d = docs.Item(i)
                if name.lower() in (d.Name.lower(), (d.FullName or "").lower()):
                    target = d
        closed = target.Name
        target.Close(save)
        return {"closed": closed}

    return on_com(run)


@tool
def run_command(command: str, wait: bool = True, timeout_seconds: float = 60) -> dict:
    """Send raw input to the AutoCAD command line, exactly as typed.

    Separate prompts with newlines or spaces, e.g. "_.LINE 0,0 100,0 \\n" or "_.ZOOM _E ".
    A trailing newline (Enter) is added when missing. Use '_.' prefixes for language-independent names.
    """

    def run():
        d = doc()
        text = command if command.endswith(("\n", " ")) else command + "\n"
        d.SendCommand(text)
        idle = wait_idle(timeout_seconds) if wait else None
        return {"sent": text, "idle": idle, "active_command": to_py(d.GetVariable("CMDNAMES"))}

    return on_com(run, timeout=timeout_seconds + 30)


@tool
def eval_lisp(expression: str, timeout_seconds: float = 60) -> dict:
    """Evaluate an AutoLISP / Visual LISP expression and return its printed result.

    Example: "(length (vl-remove-if-not 'vlax-curve-getArea (list)))" or "(getvar \\"CLAYER\\")".
    Errors are caught and returned. Visual LISP (vl-load-com) is loaded automatically.
    """
    return on_com(lambda: _eval_lisp(expression, timeout_seconds), timeout=timeout_seconds + 30)


@tool
def execute_python(code: str) -> dict:
    """Run Python against the AutoCAD ActiveX object model (escape hatch for anything).

    Prebound: acad (Application), doc (active Document), msp (ModelSpace), ps (PaperSpace),
    pt(x, y, z=0) -> 3D point VARIANT, doubles(seq) -> double array VARIANT, by_handle(h),
    entity_details(e), wait_idle(), win32com, pythoncom. Assign to `result` to return a value;
    print() output is captured.
    """

    def run():
        import contextlib

        d = doc()
        scope = {
            "acad": worker.acad(), "doc": d, "msp": d.ModelSpace, "ps": d.PaperSpace,
            "pt": pt, "doubles": doubles, "by_handle": by_handle, "entity_details": entity_details,
            "entity_summary": entity_summary, "wait_idle": wait_idle, "ensure_layer": ensure_layer,
            "win32com": win32com, "pythoncom": pythoncom, "result": None,
        }
        buf = io.StringIO()
        try:
            with contextlib.redirect_stdout(buf):
                exec(compile(code, "<execute_python>", "exec"), scope)
        except Exception:
            return {"success": False, "error": traceback.format_exc(), "stdout": buf.getvalue()}
        return {"success": True, "result": to_py(scope.get("result")), "stdout": buf.getvalue()}

    return on_com(run)


# ---- drawing tools


@tool
def draw_line(x1: float, y1: float, x2: float, y2: float, z1: float = 0, z2: float = 0, layer: str = "", color: int | None = None) -> dict:
    """Draw a line. color is an AutoCAD Color Index (1=red ... 7=white, 256=ByLayer)."""
    return on_com(lambda: finish(space().AddLine(pt(x1, y1, z1), pt(x2, y2, z2)), layer, color))


@tool
def draw_polyline(points: list[list[float]], closed: bool = False, layer: str = "", color: int | None = None) -> dict:
    """Draw a 2D lightweight polyline through [[x, y], ...] points."""

    def run():
        flat = [c for p in points for c in (p[0], p[1])]
        pl = space().AddLightWeightPolyline(doubles(flat))
        pl.Closed = closed
        return finish(pl, layer, color)

    return on_com(run)


@tool
def draw_rectangle(x1: float, y1: float, x2: float, y2: float, layer: str = "", color: int | None = None) -> dict:
    """Draw a closed rectangular polyline between two opposite corners."""
    return draw_polyline([[x1, y1], [x2, y1], [x2, y2], [x1, y2]], True, layer, color)


@tool
def draw_circle(cx: float, cy: float, radius: float, cz: float = 0, layer: str = "", color: int | None = None) -> dict:
    """Draw a circle."""
    return on_com(lambda: finish(space().AddCircle(pt(cx, cy, cz), radius), layer, color))


@tool
def draw_arc(cx: float, cy: float, radius: float, start_angle_deg: float, end_angle_deg: float, layer: str = "", color: int | None = None) -> dict:
    """Draw an arc counter-clockwise from start to end angle (degrees)."""
    import math

    return on_com(lambda: finish(space().AddArc(pt(cx, cy), radius, math.radians(start_angle_deg), math.radians(end_angle_deg)), layer, color))


@tool
def draw_text(text: str, x: float, y: float, height: float = 2.5, rotation_deg: float = 0, multiline_width: float = 0, layer: str = "", color: int | None = None) -> dict:
    """Add single-line TEXT, or MTEXT when multiline_width > 0."""
    import math

    def run():
        if multiline_width > 0:
            ent = space().AddMText(pt(x, y), multiline_width, text)
            ent.Height = height
        else:
            ent = space().AddText(text, pt(x, y), height)
        ent.Rotation = math.radians(rotation_deg)
        return finish(ent, layer, color)

    return on_com(run)


@tool
def add_dimension(x1: float, y1: float, x2: float, y2: float, text_x: float, text_y: float, kind: str = "aligned", angle_deg: float = 0, layer: str = "") -> dict:
    """Add an 'aligned' or 'rotated' (linear, at angle_deg) dimension between two points."""
    import math

    def run():
        if kind == "rotated":
            ent = space().AddDimRotated(pt(x1, y1), pt(x2, y2), pt(text_x, text_y), math.radians(angle_deg))
        else:
            ent = space().AddDimAligned(pt(x1, y1), pt(x2, y2), pt(text_x, text_y))
        return finish(ent, layer)

    return on_com(run)


@tool
def insert_block(name: str, x: float, y: float, scale: float = 1.0, rotation_deg: float = 0, layer: str = "") -> dict:
    """Insert a block reference by block name or by .dwg file path."""
    import math

    return on_com(lambda: finish(space().InsertBlock(pt(x, y), name, scale, scale, scale, math.radians(rotation_deg)), layer))


# ---- query / edit tools


@tool
def list_entities(object_type: str = "", layer: str = "", limit: int = 200, space_name: str = "model") -> dict:
    """List entities with handle, type, layer and bounding box. object_type filters by ObjectName (e.g. AcDbLine)."""

    def run():
        sp = space(space_name)
        items, total = [], sp.Count
        for i in range(total):
            ent = sp.Item(i)
            if object_type and object_type.lower() not in ent.ObjectName.lower():
                continue
            if layer and ent.Layer.lower() != layer.lower():
                continue
            items.append(entity_summary(ent))
            if len(items) >= limit:
                break
        return {"total_in_space": total, "returned": len(items), "entities": items}

    return on_com(run)


@tool
def get_entity(handle: str) -> dict:
    """Return detailed properties of one entity by handle."""
    return on_com(lambda: entity_details(by_handle(handle)))


@tool
def set_entity_properties(handle: str, properties: dict) -> dict:
    """Set ActiveX properties on an entity, e.g. {"Layer": "Walls", "Color": 1, "Radius": 5, "TextString": "A"}.

    Point-valued properties accept [x, y, z] lists.
    """

    def run():
        ent = by_handle(handle)
        for key, value in properties.items():
            if isinstance(value, list) and value and all(isinstance(v, (int, float)) for v in value):
                value = pt(*value) if len(value) in (2, 3) else doubles(value)
            if key == "Layer":
                ensure_layer(value)
            setattr(ent, key, value)
        ent.Update()
        return entity_details(ent)

    return on_com(run)


@tool
def transform_entity(handle: str, operation: str, dx: float = 0, dy: float = 0, base_x: float = 0, base_y: float = 0, angle_deg: float = 0, factor: float = 1, copy: bool = False) -> dict:
    """move (dx, dy), rotate (base, angle_deg), scale (base, factor) or mirror (base -> base+dx,dy) an entity.

    With copy=True the operation is applied to a copy and the new handle is returned.
    """
    import math

    def run():
        ent = by_handle(handle)
        if copy:
            ent = ent.Copy()
        if operation == "move":
            ent.Move(pt(0, 0), pt(dx, dy))
        elif operation == "rotate":
            ent.Rotate(pt(base_x, base_y), math.radians(angle_deg))
        elif operation == "scale":
            ent.ScaleEntity(pt(base_x, base_y), factor)
        elif operation == "mirror":
            mirrored = ent.Mirror(pt(base_x, base_y), pt(base_x + dx, base_y + dy))
            if not copy:
                ent.Delete()
            ent = mirrored
        else:
            raise ValueError("operation must be move, rotate, scale or mirror")
        ent.Update()
        return entity_summary(ent)

    return on_com(run)


@tool
def delete_entities(handles: list[str]) -> dict:
    """Delete entities by handle."""

    def run():
        deleted, failed = [], {}
        for h in handles:
            try:
                by_handle(h).Delete()
                deleted.append(h)
            except Exception as exc:  # noqa: BLE001
                failed[h] = str(exc)
        return {"deleted": deleted, "failed": failed}

    return on_com(run)


@tool
def list_layers() -> list[dict]:
    """List layers with color, linetype and on/frozen/locked state."""

    def run():
        out = []
        layers = doc().Layers
        for i in range(layers.Count):
            l = layers.Item(i)
            out.append({"name": l.Name, "color": l.Color, "linetype": l.Linetype, "on": bool(l.LayerOn), "frozen": bool(l.Freeze), "locked": bool(l.Lock)})
        return out

    return on_com(run)


@tool
def set_layer(name: str, color: int | None = None, linetype: str = "", on: bool | None = None, frozen: bool | None = None, locked: bool | None = None, make_current: bool = False) -> dict:
    """Create a layer if needed and set its properties; optionally make it current."""

    def run():
        l = ensure_layer(name)
        if color is not None:
            l.Color = int(color)
        if linetype:
            try:
                doc().Linetypes.Load(linetype, "acad.lin")
            except Exception:
                pass
            l.Linetype = linetype
        if on is not None:
            l.LayerOn = on
        if frozen is not None:
            l.Freeze = frozen
        if locked is not None:
            l.Lock = locked
        if make_current:
            doc().ActiveLayer = l
        return {"name": l.Name, "color": l.Color, "linetype": l.Linetype, "current": doc().ActiveLayer.Name == l.Name}

    return on_com(run)


@tool
def list_blocks(include_anonymous: bool = False) -> list[dict]:
    """List block definitions (excluding model/paper space)."""

    def run():
        out = []
        blocks = doc().Blocks
        for i in range(blocks.Count):
            b = blocks.Item(i)
            if b.IsLayout or (b.Name.startswith("*") and not include_anonymous):
                continue
            out.append({"name": b.Name, "entities": b.Count, "is_xref": bool(b.IsXRef)})
        return out

    return on_com(run)


@tool
def get_variables(names: list[str]) -> dict:
    """Read AutoCAD system variables."""

    def run():
        d, out = doc(), {}
        for n in names:
            try:
                out[n] = to_py(d.GetVariable(n))
            except Exception as exc:  # noqa: BLE001
                out[n] = f"ERROR: {exc}"
        return out

    return on_com(run)


@tool
def set_variables(values: dict) -> dict:
    """Set AutoCAD system variables, e.g. {"OSMODE": 0, "INSUNITS": 4}."""

    def run():
        d, out = doc(), {}
        for n, v in values.items():
            try:
                d.SetVariable(n, v)
                out[n] = to_py(d.GetVariable(n))
            except Exception as exc:  # noqa: BLE001
                out[n] = f"ERROR: {exc}"
        return out

    return on_com(run)


@tool
def zoom(mode: str = "extents", x1: float = 0, y1: float = 0, x2: float = 0, y2: float = 0) -> dict:
    """Zoom the active viewport: 'extents', 'all', or 'window' (x1,y1)-(x2,y2)."""

    def run():
        app = worker.acad()
        if mode == "window":
            app.ZoomWindow(pt(x1, y1), pt(x2, y2))
        elif mode == "all":
            app.ZoomAll()
        else:
            app.ZoomExtents()
        return {"zoom": mode}

    return on_com(run)


@tool
def export_pdf(path: str, layout: str = "") -> dict:
    """Plot the current (or named) layout to PDF with the 'DWG To PDF.pc3' plotter."""

    def run():
        d = doc()
        if layout:
            d.ActiveLayout = d.Layouts.Item(layout)
        d.SetVariable("BACKGROUNDPLOT", 0)
        lay = d.ActiveLayout
        lay.RefreshPlotDeviceInfo()
        lay.ConfigName = "DWG To PDF.pc3"
        lay.PlotType = 1  # acExtents
        lay.StandardScale = 0  # acScaleToFit
        lay.CenterPlot = True
        ok = d.Plot.PlotToFile(path, "DWG To PDF.pc3")
        return {"success": bool(ok), "path": path}

    return on_com(run, timeout=300)


def grab_window(hwnd: int):
    """Capture a window's content with PrintWindow, even when it is covered by other windows."""
    import ctypes

    import win32gui
    import win32ui
    from PIL import Image as PILImage

    try:
        left, top, right, bottom = win32gui.GetWindowRect(hwnd)
        width, height = right - left, bottom - top
        if width <= 0 or height <= 0:
            return None
        hwnd_dc = win32gui.GetWindowDC(hwnd)
        src = win32ui.CreateDCFromHandle(hwnd_dc)
        mem = src.CreateCompatibleDC()
        bmp = win32ui.CreateBitmap()
        bmp.CreateCompatibleBitmap(src, width, height)
        mem.SelectObject(bmp)
        ok = ctypes.windll.user32.PrintWindow(hwnd, mem.GetSafeHdc(), 2)  # PW_RENDERFULLCONTENT
        info = bmp.GetInfo()
        data = bmp.GetBitmapBits(True)
        img = PILImage.frombuffer("RGB", (info["bmWidth"], info["bmHeight"]), data, "raw", "BGRX", 0, 1)
        win32gui.DeleteObject(bmp.GetHandle())
        mem.DeleteDC()
        src.DeleteDC()
        win32gui.ReleaseDC(hwnd, hwnd_dc)
        return img if ok else None
    except Exception:
        return None


@tool
def capture_view(max_width: int = 1600) -> Image:
    """Screenshot of the AutoCAD main window, to visually check the drawing."""
    import win32gui
    from PIL import ImageGrab

    def get_hwnd():
        return int(worker.acad().HWND)

    hwnd = on_com(get_hwnd)
    img = grab_window(hwnd)
    if img is None:
        left, top, right, bottom = win32gui.GetWindowRect(hwnd)
        img = ImageGrab.grab(bbox=(left, top, right, bottom), all_screens=True)
    if img.width > max_width:
        img = img.resize((max_width, int(img.height * max_width / img.width)))
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return Image(data=buf.getvalue(), format="png")


def main() -> None:
    import argparse

    parser = argparse.ArgumentParser(description="AutoCAD MCP server (COM automation)")
    parser.add_argument("--transport", choices=["stdio", "streamable-http", "sse"], default="stdio")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=3001)
    args = parser.parse_args()
    if args.transport == "stdio":
        server.run("stdio")
    else:
        import uvicorn

        app = server.streamable_http_app() if args.transport == "streamable-http" else server.sse_app()
        uvicorn.run(app, host=args.host, port=args.port, log_level="warning")


if __name__ == "__main__":
    main()
