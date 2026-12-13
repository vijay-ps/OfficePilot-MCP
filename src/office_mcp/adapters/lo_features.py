"""Additional UNO operations; imported by the standalone LibreOffice worker."""

from pathlib import Path
from uuid import uuid4

if __package__:
    from .lo_identity import slide_id as get_slide_id, shape_id as get_shape_id, find_slide, find_shape
else:
    from lo_identity import slide_id as get_slide_id, shape_id as get_shape_id, find_slide, find_shape


def _invalid(message):
    return {"ok": False, "error_code": "INVALID_RANGE", "message": message}


def _props(**values):
    from com.sun.star.beans import PropertyValue

    return tuple(PropertyValue(Name=k, Value=v) for k, v in values.items())


def _service(req, name):
    import uno

    local = uno.getComponentContext()
    resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
    context = resolver.resolve(f"uno:socket,host={req.get('host', '127.0.0.1')},port={req.get('port', 2002)};urp;StarOffice.ComponentContext")
    return context.ServiceManager.createInstanceWithContext(name, context)


def calc_comments(doc, req):
    sheets = doc.getSheets()
    sheet = sheets.getByName(req["sheet"]) if req.get("sheet") else sheets.getByIndex(0)
    operation = req["operation"]
    if operation == "toggle_track_changes":
        enabled = req.get("track_changes_enabled")
        if enabled is None:
            return _invalid("track_changes_enabled is required.")
        if doc.IsRecordChangesProtected:
            return {"ok": False, "error_code": "USER_ACTION_REQUIRED",
                    "message": "Calc change recording is protected; remove protection manually before changing it."}
        doc.RecordChanges = bool(enabled)
        if bool(doc.RecordChanges) != bool(enabled):
            return {"ok": False, "error_code": "USER_ACTION_REQUIRED", "message": "Calc did not change recording state."}
        return {"ok": True, "track_changes_enabled": bool(doc.RecordChanges), "verified": True}
    annotations = sheet.getAnnotations()
    if operation == "list":
        comments = []
        for i in range(annotations.getCount()):
            annotation = annotations.getByIndex(i)
            pos = annotation.getPosition()
            cell = sheet.getCellByPosition(pos.Column, pos.Row)
            address = cell.AbsoluteName.rsplit(".", 1)[-1].replace("$", "")
            comments.append({"cell": address, "author": annotation.getAuthor(),
                             "text": annotation.getString()})
        return {"ok": True, "sheet": sheet.Name, "comments": comments}
    if operation != "add" or not req.get("cell") or not req.get("text"):
        return _invalid("Both cell and text are required to add a Calc comment.")
    cell = sheet.getCellRangeByName(req["cell"])
    address = cell.getRangeAddress()
    if address.StartColumn != address.EndColumn or address.StartRow != address.EndRow:
        return _invalid("Comments require a single cell.")
    target = cell.getCellByPosition(0, 0)
    annotation = target.getAnnotation()
    if annotation.getString():
        annotation.setString(req["text"])
    else:
        annotations.insertNew(target.getCellAddress(), req["text"])
    return {"ok": True, "sheet": sheet.Name, "cell": req["cell"], "verified": True}


def calc_conditional_format(doc, req):
    import uno

    rule = req["rule_type"]
    if rule not in ("color_scale", "data_bar"):
        if req.get("value1") is None or (rule == "between" and req.get("value2") is None):
            return _invalid("value1 is required; between also requires value2.")
    sheet = doc.getSheets().getByName(req["sheet"])
    cells = sheet.getCellRangeByName(req["a1_range"])
    if rule in ("color_scale", "data_bar"):
        ranges = doc.createInstance("com.sun.star.sheet.SheetCellRanges")
        ranges.addRangeAddress(cells.getRangeAddress(), False)
        formats = sheet.ConditionalFormats
        key = formats.createByRange(ranges)
        try:
            cf = next(f for f in formats.getConditionalFormats() if f.ID == key)
            entry_type = "COLORSCALE3" if rule == "color_scale" else "DATABAR"
            cf.createEntry(uno.getConstantByName("com.sun.star.sheet.ConditionEntryType." + entry_type), 0)
            entry = cf.getByIndex(0)
            if rule == "data_bar":
                entry.Color = int((req.get("fill_hex") or "#638EC6").lstrip("#"), 16)
                entry.ShowValue = True
                limits = entry.DataBarEntries
                limits[0].setType(1)  # DATABAR_MIN
                limits[1].setType(2)  # DATABAR_MAX
                entry.DataBarEntries = limits
            else:
                limits = entry.ColorScaleEntries
                for limit, kind, color, formula in zip(limits, (0, 2, 1), (0xF8696B, 0xFFEB84, 0x63BE7B), ("0", "50", "0")):
                    limit.setType(kind)
                    limit.setColor(color)
                    limit.setFormula(formula)
        except Exception:
            formats.removeByID(key)
            raise
    else:
        styles = doc.getStyleFamilies().getByName("CellStyles")
        name = "OfficeMCP_" + uuid4().hex
        style = doc.createInstance("com.sun.star.style.CellStyle")
        styles.insertByName(name, style)
        try:
            if req.get("fill_hex"):
                style.CellBackColor = int(req["fill_hex"].lstrip("#"), 16)
            if req.get("font_color_hex"):
                style.CharColor = int(req["font_color_hex"].lstrip("#"), 16)
            conditions = cells.ConditionalFormat
            operators = {"greater_than": "GREATER", "less_than": "LESS", "between": "BETWEEN"}
            conditions.addNew(_props(
                Operator=uno.Enum("com.sun.star.sheet.ConditionOperator", operators[rule]),
                Formula1=req["value1"], Formula2=req.get("value2") or "",
                StyleName=name, SourcePosition=cells.getCellByPosition(0, 0).getCellAddress()))
            cells.ConditionalFormat = conditions
        except Exception:
            styles.removeByName(name)
            raise
    return {"ok": True, "sheet": sheet.Name, "range": req["a1_range"],
            "rule_type": rule, "verified": True}


def calc_pivot(doc, req):
    if getattr(doc, "RecordChanges", False):
        return {
            "ok": False,
            "error_code": "USER_ACTION_REQUIRED",
            "message": "LibreOffice Calc cannot create a PivotTable while Change Recording is active; disable track changes first.",
        }
    import uno
    sheets = doc.getSheets()
    source = sheets.getByName(req["source_sheet"]).getCellRangeByName(req["source_range"])
    dest = sheets.getByName(req["dest_sheet"])
    target = dest.getCellRangeByName(req["dest_cell"])
    address = target.getRangeAddress()
    if address.StartColumn != address.EndColumn or address.StartRow != address.EndRow:
        return _invalid("dest_cell must be a single cell.")
    tables = dest.getDataPilotTables()
    if tables.hasByName(req["table_name"]):
        return _invalid("A pivot table with this name already exists.")
    descriptor = tables.createDataPilotDescriptor()
    descriptor.setSourceRange(source.getRangeAddress())
    fields = descriptor.getDataPilotFields()
    names = list(req["row_fields"]) + [req["data_field"]]
    if len(set(names)) != len(names) or any(not fields.hasByName(n) for n in names):
        return _invalid("Pivot fields must be distinct existing source headers.")
    for name in req["row_fields"]:
        fields.getByName(name).Orientation = uno.Enum("com.sun.star.sheet.DataPilotFieldOrientation", "ROW")
    data = fields.getByName(req["data_field"])
    data.Orientation = uno.Enum("com.sun.star.sheet.DataPilotFieldOrientation", "DATA")
    data.Function = uno.Enum("com.sun.star.sheet.GeneralFunction", req["agg_func"].upper())
    tables.insertNewByName(req["table_name"], target.getCellByPosition(0, 0).getCellAddress(), descriptor)
    return {"ok": True, "table_name": req["table_name"],
            "dest": f"{req['dest_sheet']}!{req['dest_cell']}", "verified": tables.hasByName(req["table_name"])}


def impress_effects(doc, req):
    import uno

    pages = doc.getDrawPages()
    sid = req["slide_id"]
    try:
        page = find_slide(doc, sid)
    except ValueError as exc:
        return _invalid(str(exc))
    animation = req.get("entrance_animation")
    shape = None
    if animation is not None:
        shape_id = req.get("shape_id")
        if shape_id is None:
            return _invalid("A valid shape_id is required for entrance_animation.")
        try:
            shape = find_shape(doc, page, shape_id)
        except ValueError as exc:
            return _invalid(str(exc))
    transition = req.get("transition")
    if transition is not None:
        transitions = {"none": (0, 0), "fade": (37, 100), "push": (35, 97), "wipe": (1, 1)}
        page.TransitionType, page.TransitionSubtype = transitions[transition]
        page.TransitionDuration = float(req["duration_sec"])
    if shape is not None:
        if animation == "fade":
            node = _service(req, "com.sun.star.animations.Animate")
            node.Target = shape
            node.AttributeName = "opacity"
            node.From = "0"
            node.To = "1"
            node.Duration = float(req["duration_sec"])
            node.Begin = 0.0
            node.Fill = 2  # AnimationFill.HOLD
            page.getAnimationNode().appendChild(node)
        else:
            effects = {"appear": "APPEAR", "fly_in": "MOVE_FROM_LEFT"}
            shape.Effect = uno.Enum("com.sun.star.presentation.AnimationEffect", effects[animation])
    return {"ok": True, "slide_id": sid, "transition": transition,
            "entrance_animation": animation, "verified": True}


def impress_render(doc, req):
    import uno

    pages = doc.getDrawPages()
    sid = req.get("slide_id")
    selected = find_slide(doc, sid) if sid is not None else None
    output = Path(req["output_dir"])
    output.mkdir(parents=True, exist_ok=True)
    findings = []
    for index in range(pages.getCount()):
        page = pages.getByIndex(index)
        if selected is not None and page != selected:
            continue
        page_id = get_slide_id(doc, page)
        path = output / f"slide_{page_id}.png"
        exporter = _service(req, "com.sun.star.drawing.GraphicExportFilter")
        exporter.setSourceDocument(page)
        width, height = 960, max(1, round(960 * page.Height / page.Width))
        if not exporter.filter(_props(URL=uno.systemPathToFileUrl(str(path)), MediaType="image/png",
                                      FilterData=uno.Any("[]com.sun.star.beans.PropertyValue",
                                                          _props(PixelWidth=width, PixelHeight=height)))):
            raise RuntimeError("Impress PNG export failed.")
        PT_TO_HMM = 35.2777778
        shapes_meta = []
        for j in range(page.getCount()):
            shape = page.getByIndex(j)
            identifier = get_shape_id(doc, shape)
            pos, size = shape.getPosition(), shape.getSize()
            shapes_meta.append({
                "shape_id": identifier,
                "name": getattr(shape, "Name", f"Shape {identifier}"),
                "left_pt": round(float(pos.X) / PT_TO_HMM, 1),
                "top_pt": round(float(pos.Y) / PT_TO_HMM, 1),
                "width_pt": round(float(size.Width) / PT_TO_HMM, 1),
                "height_pt": round(float(size.Height) / PT_TO_HMM, 1),
            })
        findings.append({
            "slide_id": page_id,
            "position": index + 1,
            "rendered_png": str(path),
            "slide_width_pt": round(float(page.Width) / PT_TO_HMM, 1),
            "slide_height_pt": round(float(page.Height) / PT_TO_HMM, 1),
            "shapes": shapes_meta,
        })
    return {"ok": True, "audited_count": len(findings), "slides": findings}


OPERATIONS = {"calc_comments": calc_comments, "calc_conditional_format": calc_conditional_format,
              "calc_pivot": calc_pivot, "impress_effects": impress_effects, "impress_render": impress_render}
