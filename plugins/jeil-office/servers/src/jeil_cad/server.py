"""Jeil CAD MCP Server — 18 tools for AutoCAD/DXF automation.

Dual backend:
  - DXF files → ezdxf (cross-platform, no AutoCAD required)
  - DWG files → pywin32 COM API (Windows + AutoCAD required)
"""

from __future__ import annotations

import sys
from pathlib import Path
from typing import Any

from fastmcp import FastMCP

mcp = FastMCP("Jeil CAD Server")


def _ok(msg: str, **kw: Any) -> dict:
    return {"success": True, "message": msg, **kw}


def _err(e: Exception) -> dict:
    return {"success": False, "message": str(e)}


def _is_dxf(path: str) -> bool:
    return Path(path).suffix.lower() == ".dxf"


def _require_windows() -> dict | None:
    if sys.platform != "win32":
        return _err(RuntimeError("DWG operations require Windows with AutoCAD installed"))
    return None


# ── DXF Backend (cross-platform) ─────────────────────────────────────────

def _dxf_open(path: str) -> dict:
    import ezdxf

    doc = ezdxf.readfile(path)
    msp = doc.modelspace()
    entity_count = len(list(msp))
    layer_count = len(doc.layers)
    return {
        "file_path": path,
        "format": "DXF",
        "version": doc.dxfversion,
        "layer_count": layer_count,
        "entity_count": entity_count,
    }


def _dxf_list_layers(path: str) -> list[dict]:
    import ezdxf

    doc = ezdxf.readfile(path)
    msp = doc.modelspace()
    layer_entities: dict[str, int] = {}
    for e in msp:
        layer_name = e.dxf.layer
        layer_entities[layer_name] = layer_entities.get(layer_name, 0) + 1
    layers = []
    for layer in doc.layers:
        name = layer.dxf.name
        layers.append({
            "name": name,
            "color": layer.dxf.color,
            "is_on": layer.is_on(),
            "is_locked": layer.is_locked(),
            "entity_count": layer_entities.get(name, 0),
        })
    return layers


def _dxf_list_entities(
    path: str, layer: str | None = None, offset: int = 0, limit: int = 100
) -> list[dict]:
    import ezdxf

    doc = ezdxf.readfile(path)
    msp = doc.modelspace()
    entities: list[dict] = []
    idx = 0
    for entity in msp:
        if layer and entity.dxf.layer != layer:
            continue
        if idx < offset:
            idx += 1
            continue
        if len(entities) >= limit:
            break
        info: dict[str, Any] = {
            "index": idx,
            "handle": entity.dxf.handle,
            "type": entity.dxftype(),
            "layer": entity.dxf.layer,
        }
        etype = entity.dxftype()
        if etype == "TEXT":
            info["text"] = entity.dxf.text
            info["insert"] = list(entity.dxf.insert)[:2]
            info["height"] = entity.dxf.height
        elif etype == "MTEXT":
            info["text"] = entity.text
            info["insert"] = list(entity.dxf.insert)[:2]
        elif etype == "LINE":
            info["start"] = list(entity.dxf.start)[:2]
            info["end"] = list(entity.dxf.end)[:2]
        elif etype == "CIRCLE":
            info["center"] = list(entity.dxf.center)[:2]
            info["radius"] = entity.dxf.radius
        elif etype == "ARC":
            info["center"] = list(entity.dxf.center)[:2]
            info["radius"] = entity.dxf.radius
            info["start_angle"] = entity.dxf.start_angle
            info["end_angle"] = entity.dxf.end_angle
        elif etype == "INSERT":
            info["block_name"] = entity.dxf.name
            info["insert"] = list(entity.dxf.insert)[:2]
        entities.append(info)
        idx += 1
    return entities


def _dxf_get_entity(path: str, handle: str) -> dict | None:
    import ezdxf

    doc = ezdxf.readfile(path)
    try:
        entity = doc.entitydb.get(handle)  # type: ignore[union-attr]
        if entity is None:
            return None
        info: dict[str, Any] = {
            "handle": entity.dxf.handle,
            "type": entity.dxftype(),
            "layer": entity.dxf.layer,
        }
        if hasattr(entity.dxf, "color"):
            info["color"] = entity.dxf.color
        if hasattr(entity.dxf, "linetype"):
            info["linetype"] = entity.dxf.linetype
        etype = entity.dxftype()
        if etype == "TEXT":
            info.update(text=entity.dxf.text, insert=list(entity.dxf.insert)[:2],
                        height=entity.dxf.height, rotation=getattr(entity.dxf, "rotation", 0))
        elif etype == "MTEXT":
            info.update(text=entity.text, insert=list(entity.dxf.insert)[:2])
        elif etype == "LINE":
            info.update(start=list(entity.dxf.start)[:2], end=list(entity.dxf.end)[:2])
        elif etype == "CIRCLE":
            info.update(center=list(entity.dxf.center)[:2], radius=entity.dxf.radius)
        elif etype == "INSERT":
            info.update(block_name=entity.dxf.name, insert=list(entity.dxf.insert)[:2])
        return info
    except Exception:
        return None


def _dxf_search_text(path: str, query: str) -> list[dict]:
    import ezdxf

    doc = ezdxf.readfile(path)
    msp = doc.modelspace()
    results: list[dict] = []
    q = query.lower()
    for entity in msp:
        etype = entity.dxftype()
        text = None
        if etype == "TEXT":
            text = entity.dxf.text
        elif etype == "MTEXT":
            text = entity.text
        if text and q in text.lower():
            results.append({
                "handle": entity.dxf.handle,
                "type": etype,
                "layer": entity.dxf.layer,
                "text": text,
                "insert": list(entity.dxf.insert)[:2],
            })
    return results


def _dxf_get_block_references(path: str) -> list[dict]:
    import ezdxf

    doc = ezdxf.readfile(path)
    msp = doc.modelspace()
    refs: list[dict] = []
    for entity in msp:
        if entity.dxftype() == "INSERT":
            attribs = {}
            if hasattr(entity, "attribs"):
                for attrib in entity.attribs:
                    attribs[attrib.dxf.tag] = attrib.dxf.text
            refs.append({
                "handle": entity.dxf.handle,
                "block_name": entity.dxf.name,
                "insert": list(entity.dxf.insert)[:2],
                "layer": entity.dxf.layer,
                "rotation": getattr(entity.dxf, "rotation", 0),
                "attributes": attribs,
            })
    return refs


def _dxf_statistics(path: str) -> dict:
    import ezdxf

    doc = ezdxf.readfile(path)
    msp = doc.modelspace()
    type_counts: dict[str, int] = {}
    for entity in msp:
        t = entity.dxftype()
        type_counts[t] = type_counts.get(t, 0) + 1
    return {
        "total_entities": sum(type_counts.values()),
        "layer_count": len(doc.layers),
        "entity_types": type_counts,
    }


# ── MCP Tool Definitions ────────────────────────────────────────────────

# ── Read Tools (7) ───────────────────────────────────────────────────────

@mcp.tool()
def open_drawing(file_path: str) -> dict:
    """Open a DWG/DXF drawing file and return basic information.

    Args:
        file_path: Path to the drawing file (.dxf or .dwg)
    """
    try:
        if _is_dxf(file_path):
            info = _dxf_open(file_path)
            return _ok("Drawing opened", **info)
        err = _require_windows()
        if err:
            return err
        from .com_controller import CADComController
        ctrl = CADComController()
        info = ctrl.open_drawing(file_path)
        return _ok("Drawing opened", **info)
    except Exception as e:
        return _err(e)


@mcp.tool()
def list_layers(file_path: str) -> dict:
    """List all layers in a drawing with their properties.

    Args:
        file_path: Path to the drawing file (.dxf or .dwg)
    """
    try:
        if _is_dxf(file_path):
            layers = _dxf_list_layers(file_path)
            return _ok(f"Found {len(layers)} layers", layers=layers)
        err = _require_windows()
        if err:
            return err
        from .com_controller import CADComController
        ctrl = CADComController()
        layers = ctrl.list_layers(file_path)
        return _ok(f"Found {len(layers)} layers", layers=layers)
    except Exception as e:
        return _err(e)


@mcp.tool()
def list_entities(
    file_path: str,
    layer: str | None = None,
    offset: int = 0,
    limit: int = 100,
) -> dict:
    """List entities in a drawing with summary info (type, layer, coordinates).

    Args:
        file_path: Path to the drawing file
        layer: Optional layer name to filter by
        offset: Number of entities to skip (for pagination)
        limit: Maximum number of entities to return
    """
    try:
        if _is_dxf(file_path):
            entities = _dxf_list_entities(file_path, layer, offset, limit)
            return _ok(f"Found {len(entities)} entities", entities=entities, count=len(entities))
        err = _require_windows()
        if err:
            return err
        from .com_controller import CADComController
        ctrl = CADComController()
        entities = ctrl.list_entities(file_path, layer, offset, limit)
        return _ok(f"Found {len(entities)} entities", entities=entities, count=len(entities))
    except Exception as e:
        return _err(e)


@mcp.tool()
def get_entity_properties(file_path: str, handle: str) -> dict:
    """Get detailed properties of a specific entity by its handle.

    Args:
        file_path: Path to the drawing file
        handle: Entity handle (hex string from list_entities)
    """
    try:
        if _is_dxf(file_path):
            info = _dxf_get_entity(file_path, handle)
            if info is None:
                return _err(ValueError(f"Entity not found: {handle}"))
            return _ok("Entity properties retrieved", **info)
        err = _require_windows()
        if err:
            return err
        from .com_controller import CADComController
        ctrl = CADComController()
        info = ctrl.get_entity_properties(file_path, handle)
        return _ok("Entity properties retrieved", **info)
    except Exception as e:
        return _err(e)


@mcp.tool()
def search_text(file_path: str, query: str) -> dict:
    """Search for text/mtext entities containing a string.

    Args:
        file_path: Path to the drawing file
        query: Text to search for (case-insensitive)
    """
    try:
        if _is_dxf(file_path):
            results = _dxf_search_text(file_path, query)
            return _ok(f"Found {len(results)} matches", results=results, count=len(results))
        err = _require_windows()
        if err:
            return err
        from .com_controller import CADComController
        ctrl = CADComController()
        results = ctrl.search_text(file_path, query)
        return _ok(f"Found {len(results)} matches", results=results, count=len(results))
    except Exception as e:
        return _err(e)


@mcp.tool()
def get_block_references(file_path: str) -> dict:
    """List all block reference insertions with names, positions, and attributes.

    Args:
        file_path: Path to the drawing file
    """
    try:
        if _is_dxf(file_path):
            refs = _dxf_get_block_references(file_path)
            return _ok(f"Found {len(refs)} block references", blocks=refs, count=len(refs))
        err = _require_windows()
        if err:
            return err
        from .com_controller import CADComController
        ctrl = CADComController()
        refs = ctrl.get_block_references(file_path)
        return _ok(f"Found {len(refs)} block references", blocks=refs, count=len(refs))
    except Exception as e:
        return _err(e)


@mcp.tool()
def get_drawing_statistics(file_path: str) -> dict:
    """Get summary statistics of a drawing (entity counts by type, layer count).

    Args:
        file_path: Path to the drawing file
    """
    try:
        if _is_dxf(file_path):
            stats = _dxf_statistics(file_path)
            return _ok("Statistics retrieved", **stats)
        err = _require_windows()
        if err:
            return err
        from .com_controller import CADComController
        ctrl = CADComController()
        stats = ctrl.get_drawing_statistics(file_path)
        return _ok("Statistics retrieved", **stats)
    except Exception as e:
        return _err(e)


# ── Write Tools (7) — Windows + AutoCAD required ────────────────────────

@mcp.tool()
def modify_text(file_path: str, handle: str, new_text: str) -> dict:
    """Modify the text content of a TEXT or MTEXT entity.

    For DXF files, modifies and saves directly.
    For DWG files, requires Windows + AutoCAD (COM).

    Args:
        file_path: Path to the drawing file
        handle: Entity handle
        new_text: New text content
    """
    try:
        if _is_dxf(file_path):
            import ezdxf
            doc = ezdxf.readfile(file_path)
            entity = doc.entitydb.get(handle)  # type: ignore[union-attr]
            if entity is None:
                return _err(ValueError(f"Entity not found: {handle}"))
            if entity.dxftype() == "TEXT":
                entity.dxf.text = new_text
            elif entity.dxftype() == "MTEXT":
                entity.text = new_text
            else:
                return _err(ValueError(f"Entity {handle} is not TEXT/MTEXT"))
            doc.saveas(file_path)
            return _ok(f"Text modified to '{new_text}'", handle=handle)
        err = _require_windows()
        if err:
            return err
        from .com_controller import CADComController
        ctrl = CADComController()
        ctrl.modify_text(file_path, handle, new_text)
        return _ok(f"Text modified to '{new_text}'", handle=handle)
    except Exception as e:
        return _err(e)


@mcp.tool()
def add_text_annotation(
    file_path: str, x: float, y: float, text: str, height: float = 2.5, layer: str | None = None
) -> dict:
    """Add a text annotation at the specified coordinates.

    Args:
        file_path: Path to the drawing file
        x: X coordinate
        y: Y coordinate
        text: Annotation text
        height: Text height (default 2.5)
        layer: Optional layer name
    """
    try:
        if _is_dxf(file_path):
            import ezdxf
            doc = ezdxf.readfile(file_path)
            msp = doc.modelspace()
            attribs: dict[str, Any] = {"height": height}
            if layer:
                attribs["layer"] = layer
            entity = msp.add_text(text, dxfattribs={"insert": (x, y), **attribs})
            doc.saveas(file_path)
            return _ok(f"Text annotation added at ({x}, {y})", handle=entity.dxf.handle)
        err = _require_windows()
        if err:
            return err
        from .com_controller import CADComController
        ctrl = CADComController()
        handle = ctrl.add_text(file_path, x, y, text, height, layer)
        return _ok(f"Text annotation added at ({x}, {y})", handle=handle)
    except Exception as e:
        return _err(e)


@mcp.tool()
def modify_entity_layer(file_path: str, handle: str, new_layer: str) -> dict:
    """Move an entity to a different layer.

    Args:
        file_path: Path to the drawing file
        handle: Entity handle
        new_layer: Target layer name
    """
    try:
        if _is_dxf(file_path):
            import ezdxf
            doc = ezdxf.readfile(file_path)
            entity = doc.entitydb.get(handle)  # type: ignore[union-attr]
            if entity is None:
                return _err(ValueError(f"Entity not found: {handle}"))
            entity.dxf.layer = new_layer
            doc.saveas(file_path)
            return _ok(f"Entity moved to layer '{new_layer}'", handle=handle)
        err = _require_windows()
        if err:
            return err
        from .com_controller import CADComController
        ctrl = CADComController()
        ctrl.modify_entity_layer(file_path, handle, new_layer)
        return _ok(f"Entity moved to layer '{new_layer}'", handle=handle)
    except Exception as e:
        return _err(e)


@mcp.tool()
def modify_entity_color(file_path: str, handle: str, color: int) -> dict:
    """Change the color of an entity.

    Args:
        file_path: Path to the drawing file
        handle: Entity handle
        color: AutoCAD color index (0=ByBlock, 1=Red, 2=Yellow, 3=Green, 4=Cyan, 5=Blue, 6=Magenta, 7=White, 256=ByLayer)
    """
    try:
        if _is_dxf(file_path):
            import ezdxf
            doc = ezdxf.readfile(file_path)
            entity = doc.entitydb.get(handle)  # type: ignore[union-attr]
            if entity is None:
                return _err(ValueError(f"Entity not found: {handle}"))
            entity.dxf.color = color
            doc.saveas(file_path)
            return _ok(f"Entity color changed to {color}", handle=handle)
        err = _require_windows()
        if err:
            return err
        from .com_controller import CADComController
        ctrl = CADComController()
        ctrl.modify_entity_color(file_path, handle, color)
        return _ok(f"Entity color changed to {color}", handle=handle)
    except Exception as e:
        return _err(e)


@mcp.tool()
def create_layer(
    file_path: str, layer_name: str, color: int = 7, is_on: bool = True
) -> dict:
    """Create a new layer in the drawing.

    Args:
        file_path: Path to the drawing file
        layer_name: Name for the new layer
        color: AutoCAD color index (default 7=White)
        is_on: Whether the layer is visible (default True)
    """
    try:
        if _is_dxf(file_path):
            import ezdxf
            doc = ezdxf.readfile(file_path)
            if layer_name not in doc.layers:
                doc.layers.add(layer_name, color=color)
            layer = doc.layers.get(layer_name)
            if layer:
                layer.on = is_on
            doc.saveas(file_path)
            return _ok(f"Layer '{layer_name}' created", layer_name=layer_name)
        err = _require_windows()
        if err:
            return err
        from .com_controller import CADComController
        ctrl = CADComController()
        ctrl.create_layer(file_path, layer_name, color, is_on)
        return _ok(f"Layer '{layer_name}' created", layer_name=layer_name)
    except Exception as e:
        return _err(e)


@mcp.tool()
def add_leader_with_text(
    file_path: str,
    start_x: float,
    start_y: float,
    end_x: float,
    end_y: float,
    text: str,
    height: float = 2.5,
    layer: str | None = None,
) -> dict:
    """Add a leader line with text annotation (for markups/redlines).

    Draws a line from (start_x, start_y) to (end_x, end_y) and places text at the end.

    Args:
        file_path: Path to the drawing file
        start_x: Leader start X
        start_y: Leader start Y
        end_x: Leader end X (text placement)
        end_y: Leader end Y (text placement)
        text: Annotation text
        height: Text height (default 2.5)
        layer: Optional layer name
    """
    try:
        if _is_dxf(file_path):
            import ezdxf
            doc = ezdxf.readfile(file_path)
            msp = doc.modelspace()
            attribs: dict[str, Any] = {}
            if layer:
                attribs["layer"] = layer
            msp.add_line((start_x, start_y), (end_x, end_y), dxfattribs=attribs)
            msp.add_text(
                text,
                dxfattribs={"insert": (end_x, end_y), "height": height, **attribs},
            )
            doc.saveas(file_path)
            return _ok(f"Leader with text '{text}' added")
        err = _require_windows()
        if err:
            return err
        from .com_controller import CADComController
        ctrl = CADComController()
        ctrl.add_leader_with_text(file_path, start_x, start_y, end_x, end_y, text, height, layer)
        return _ok(f"Leader with text '{text}' added")
    except Exception as e:
        return _err(e)


@mcp.tool()
def save_drawing(file_path: str, save_as_path: str | None = None) -> dict:
    """Save the current drawing, optionally to a new path.

    Args:
        file_path: Path to the drawing file
        save_as_path: Optional new path to save to
    """
    try:
        if _is_dxf(file_path):
            import ezdxf
            doc = ezdxf.readfile(file_path)
            target = save_as_path or file_path
            doc.saveas(target)
            return _ok(f"Drawing saved to {target}", file_path=target)
        err = _require_windows()
        if err:
            return err
        from .com_controller import CADComController
        ctrl = CADComController()
        ctrl.save_drawing(file_path, save_as_path)
        return _ok(f"Drawing saved to {save_as_path or file_path}")
    except Exception as e:
        return _err(e)


# ── Export Tools (4) ─────────────────────────────────────────────────────

@mcp.tool()
def export_to_pdf(file_path: str, output_path: str) -> dict:
    """Export a drawing to PDF. Requires Windows + AutoCAD for DWG files.

    Args:
        file_path: Path to the drawing file
        output_path: Path for the output PDF
    """
    try:
        err = _require_windows()
        if err:
            return err
        from .com_controller import CADComController
        ctrl = CADComController()
        ctrl.export_to_pdf(file_path, output_path)
        return _ok(f"PDF exported to {output_path}", output_path=output_path)
    except Exception as e:
        return _err(e)


@mcp.tool()
def export_to_dxf(file_path: str, output_path: str) -> dict:
    """Export/convert a DWG drawing to DXF format. Requires Windows + AutoCAD.

    Args:
        file_path: Path to the DWG file
        output_path: Path for the output DXF file
    """
    try:
        err = _require_windows()
        if err:
            return err
        from .com_controller import CADComController
        ctrl = CADComController()
        ctrl.export_to_dxf(file_path, output_path)
        return _ok(f"DXF exported to {output_path}", output_path=output_path)
    except Exception as e:
        return _err(e)


@mcp.tool()
def zoom_extents(file_path: str) -> dict:
    """Zoom to show all entities in the drawing. Requires Windows + AutoCAD.

    Args:
        file_path: Path to the drawing file
    """
    try:
        err = _require_windows()
        if err:
            return err
        from .com_controller import CADComController
        ctrl = CADComController()
        ctrl.zoom_extents(file_path)
        return _ok("Zoomed to extents")
    except Exception as e:
        return _err(e)


@mcp.tool()
def zoom_to_entity(file_path: str, handle: str) -> dict:
    """Zoom and pan to a specific entity. Requires Windows + AutoCAD.

    Args:
        file_path: Path to the drawing file
        handle: Entity handle to zoom to
    """
    try:
        err = _require_windows()
        if err:
            return err
        from .com_controller import CADComController
        ctrl = CADComController()
        ctrl.zoom_to_entity(file_path, handle)
        return _ok(f"Zoomed to entity {handle}")
    except Exception as e:
        return _err(e)


# ── Entry Point ──────────────────────────────────────────────────────────

if __name__ == "__main__":
    mcp.run()
