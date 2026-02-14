"""AutoCAD COM Controller — Windows-only, requires AutoCAD installed.

This module provides read and write access to AutoCAD drawings via the COM API.
It will only work on Windows with a running AutoCAD instance.
"""

from __future__ import annotations

import sys
from typing import Any

if sys.platform != "win32":
    raise ImportError("CAD COM controller requires Windows with AutoCAD installed")

import pythoncom  # type: ignore[import-untyped]
import win32com.client  # type: ignore[import-untyped]


class CADComController:
    """AutoCAD COM API controller for reading and writing drawings."""

    def __init__(self) -> None:
        self.app: Any = None
        self.doc: Any = None

    def _connect(self) -> None:
        """Connect to a running AutoCAD instance."""
        if self.app is not None:
            return
        pythoncom.CoInitialize()
        try:
            self.app = win32com.client.GetActiveObject("AutoCAD.Application")
        except Exception:
            self.app = win32com.client.Dispatch("AutoCAD.Application")
            self.app.Visible = True
        self.doc = self.app.ActiveDocument

    def _ensure_doc(self, file_path: str) -> None:
        """Ensure the specified document is open and active."""
        self._connect()
        # Check if file is already open
        current = self.doc.FullName if self.doc else ""
        if current.lower() != file_path.lower():
            self.doc = self.app.Documents.Open(file_path)

    # ── Read Operations ──────────────────────────────────────────────

    def open_drawing(self, file_path: str) -> dict:
        self._ensure_doc(file_path)
        msp = self.doc.ModelSpace
        return {
            "file_path": file_path,
            "format": "DWG",
            "layer_count": self.doc.Layers.Count,
            "entity_count": msp.Count,
        }

    def list_layers(self, file_path: str) -> list[dict]:
        self._ensure_doc(file_path)
        layers: list[dict] = []
        for i in range(self.doc.Layers.Count):
            layer = self.doc.Layers.Item(i)
            layers.append({
                "name": layer.Name,
                "color": layer.Color,
                "is_on": layer.LayerOn,
                "is_locked": layer.Lock,
                "entity_count": 0,  # Counting per layer is expensive via COM
            })
        return layers

    def list_entities(
        self, file_path: str, layer: str | None, offset: int, limit: int
    ) -> list[dict]:
        self._ensure_doc(file_path)
        msp = self.doc.ModelSpace
        entities: list[dict] = []
        idx = 0
        for i in range(msp.Count):
            entity = msp.Item(i)
            if layer and entity.Layer != layer:
                continue
            if idx < offset:
                idx += 1
                continue
            if len(entities) >= limit:
                break
            info: dict[str, Any] = {
                "index": idx,
                "handle": entity.Handle,
                "type": entity.ObjectName,
                "layer": entity.Layer,
            }
            if entity.ObjectName in ("AcDbText", "AcDbMText"):
                info["text"] = entity.TextString
            entities.append(info)
            idx += 1
        return entities

    def get_entity_properties(self, file_path: str, handle: str) -> dict:
        self._ensure_doc(file_path)
        entity = self.doc.HandleToObject(handle)
        info: dict[str, Any] = {
            "handle": entity.Handle,
            "type": entity.ObjectName,
            "layer": entity.Layer,
            "color": entity.Color,
        }
        if entity.ObjectName in ("AcDbText", "AcDbMText"):
            info["text"] = entity.TextString
        return info

    def search_text(self, file_path: str, query: str) -> list[dict]:
        self._ensure_doc(file_path)
        msp = self.doc.ModelSpace
        results: list[dict] = []
        q = query.lower()
        for i in range(msp.Count):
            entity = msp.Item(i)
            if entity.ObjectName in ("AcDbText", "AcDbMText"):
                text = entity.TextString
                if q in text.lower():
                    results.append({
                        "handle": entity.Handle,
                        "type": entity.ObjectName,
                        "layer": entity.Layer,
                        "text": text,
                    })
        return results

    def get_block_references(self, file_path: str) -> list[dict]:
        self._ensure_doc(file_path)
        msp = self.doc.ModelSpace
        refs: list[dict] = []
        for i in range(msp.Count):
            entity = msp.Item(i)
            if entity.ObjectName == "AcDbBlockReference":
                attribs = {}
                if entity.HasAttributes:
                    for attr in entity.GetAttributes():
                        attribs[attr.TagString] = attr.TextString
                refs.append({
                    "handle": entity.Handle,
                    "block_name": entity.Name,
                    "layer": entity.Layer,
                    "attributes": attribs,
                })
        return refs

    def get_drawing_statistics(self, file_path: str) -> dict:
        self._ensure_doc(file_path)
        msp = self.doc.ModelSpace
        type_counts: dict[str, int] = {}
        for i in range(msp.Count):
            t = msp.Item(i).ObjectName
            type_counts[t] = type_counts.get(t, 0) + 1
        return {
            "total_entities": sum(type_counts.values()),
            "layer_count": self.doc.Layers.Count,
            "entity_types": type_counts,
        }

    # ── Write Operations ─────────────────────────────────────────────

    def modify_text(self, file_path: str, handle: str, new_text: str) -> None:
        self._ensure_doc(file_path)
        entity = self.doc.HandleToObject(handle)
        entity.TextString = new_text
        self.doc.Regen(1)

    def add_text(
        self, file_path: str, x: float, y: float, text: str,
        height: float, layer: str | None,
    ) -> str:
        self._ensure_doc(file_path)
        msp = self.doc.ModelSpace
        point = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [x, y, 0.0])
        entity = msp.AddText(text, point, height)
        if layer:
            entity.Layer = layer
        self.doc.Regen(1)
        return entity.Handle

    def modify_entity_layer(self, file_path: str, handle: str, new_layer: str) -> None:
        self._ensure_doc(file_path)
        entity = self.doc.HandleToObject(handle)
        entity.Layer = new_layer

    def modify_entity_color(self, file_path: str, handle: str, color: int) -> None:
        self._ensure_doc(file_path)
        entity = self.doc.HandleToObject(handle)
        entity.Color = color

    def create_layer(
        self, file_path: str, name: str, color: int, is_on: bool
    ) -> None:
        self._ensure_doc(file_path)
        try:
            layer = self.doc.Layers.Add(name)
            layer.Color = color
            layer.LayerOn = is_on
        except Exception:
            pass  # Layer may already exist

    def add_leader_with_text(
        self, file_path: str,
        sx: float, sy: float, ex: float, ey: float,
        text: str, height: float, layer: str | None,
    ) -> None:
        self._ensure_doc(file_path)
        msp = self.doc.ModelSpace
        start = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [sx, sy, 0.0])
        end = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [ex, ey, 0.0])
        line = msp.AddLine(start, end)
        point = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [ex, ey, 0.0])
        txt = msp.AddText(text, point, height)
        if layer:
            line.Layer = layer
            txt.Layer = layer
        self.doc.Regen(1)

    def save_drawing(self, file_path: str, save_as_path: str | None) -> None:
        self._ensure_doc(file_path)
        if save_as_path:
            self.doc.SaveAs(save_as_path)
        else:
            self.doc.Save()

    # ── Export Operations ─────────────────────────────────────────────

    def export_to_pdf(self, file_path: str, output_path: str) -> None:
        self._ensure_doc(file_path)
        layout = self.doc.ActiveLayout
        layout.ConfigName = "DWG To PDF.pc3"
        self.doc.Plot.PlotToFile(output_path)

    def export_to_dxf(self, file_path: str, output_path: str) -> None:
        self._ensure_doc(file_path)
        # acR2018_dxf = 61 (AutoCAD 2018 DXF format)
        self.doc.SaveAs(output_path, 61)

    def zoom_extents(self, file_path: str) -> None:
        self._ensure_doc(file_path)
        self.app.ZoomExtents()

    def zoom_to_entity(self, file_path: str, handle: str) -> None:
        self._ensure_doc(file_path)
        entity = self.doc.HandleToObject(handle)
        bbox = entity.GetBoundingBox()
        if bbox:
            min_pt, max_pt = bbox
            self.app.ZoomWindow(min_pt, max_pt)
