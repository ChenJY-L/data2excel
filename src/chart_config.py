import copy
import json
import sys
from pathlib import Path


BOUNDS_KEYS = ("left", "top", "width", "height")
DEFAULT_EXP_LABEL_SOURCES = ("Diff45", "Diff1050", "Diff1550")

LEGEND_POSITIONS = {
    "bottom": -4107,
    "top": -4160,
    "left": -4131,
    "right": -4152,
    "corner": 2,
}

ANNOTATION_ALIGNMENTS = {
    "left": 1,
    "center": 2,
    "right": 3,
}

ANNOTATION_KEY_DEFAULTS = {
    "title_box": ("title", "all", "#FFFF00", "left"),
    "duplicate_title_box": ("title", "all", "#FFFF00", "left"),
    "remark_box": ("remark", "default", None, "center"),
    "classic_remark_box": ("remark", "classic", None, "center"),
}

DEFAULT_STYLE = {
    "font_name": "Calibri",
    "title_font_size": 28,
    "axis_font_size": 18,
    "axis_title_font_size": 18,
    "legend_font_size": 17,
    "label_font_size": 28,
    "line_weight": 1.5,
    "marker_style": 8,
    "marker_size": 5,
    "border_color": "#D9D9D9",
    "grid_color": "#D9D9D9",
    "grid_weight": 0.75,
    "axis_weight": 1.5,
    "x_padding_ratio": 0.05,
    "x_number_format": "h:mm;@",
    "legend": {
        "show": True,
        "position": "bottom",
    },
    "annotation_line_weight": 2.5,
    "annotation_box_ratio": 0.15,
    "annotation_colors": [
        "#60966d",
        "#5b3660",
        "#018abe",
        "#e90f44",
        "#63adee",
        "#924c63",
        "#7c8fa3",
    ],
}

DEFAULT_SECONDARY_AXIS_PRESETS = [
    {"match": "TC1实际温度", "min": 28, "max_floor": 30, "max_pad": 1},
    {"match": "功率", "min": 0, "max": 1},
    {"match": "Default", "min": 20, "max_floor": 25, "max_pad": 1},
]


def default_config_path():
    """
    默认配置路径。

    打包成 onefile 后 __file__ 指向临时解包目录，配置文件可能随发布包放在
    exe 同级，因此按 源码同级 → exe同级src → exe同级 的顺序查找。
    """
    exe_dir = Path(sys.executable).parent
    candidates = (
        Path(__file__).with_name("chart_config.json"),
        exe_dir / "src" / "chart_config.json",
        exe_dir / "chart_config.json",
    )
    for candidate in candidates:
        if candidate.is_file():
            return candidate
    return candidates[0]


def load_chart_config(config_path=None):
    path = Path(config_path) if config_path else default_config_path()
    with path.open("r", encoding="utf-8") as fp:
        config = json.load(fp)
    validate_chart_config(config)
    return config


def validate_chart_config(config):
    charts = config.get("charts")
    if not isinstance(charts, list) or not charts:
        raise ValueError("chart_config.json 必须包含非空 charts 列表")

    _validate_chart_list(charts, "charts")

    classic_charts = config.get("classic_charts")
    if classic_charts is not None:
        if not isinstance(classic_charts, list):
            raise ValueError("classic_charts 必须是列表")
        _validate_chart_list(classic_charts, "classic_charts")

    annotations = config.get("annotations")
    if annotations is not None:
        if not isinstance(annotations, dict):
            raise ValueError("annotations 必须是对象")
        for key, item in annotations.items():
            if not isinstance(item, dict):
                raise ValueError(f"annotations.{key} 必须是对象")
            bounds = item.get("bounds") if "bounds" in item else item
            _validate_bounds(bounds, f"annotations.{key}.bounds")

    presets = config.get("secondary_axis_presets")
    if presets is not None:
        if not isinstance(presets, list):
            raise ValueError("secondary_axis_presets 必须是列表")
        for index, preset in enumerate(presets):
            if not isinstance(preset, dict) or not str(preset.get("match", "")).strip():
                raise ValueError(f"secondary_axis_presets[{index}] 缺少 match")
            parsed = {
                k: _parse_optional_float(preset.get(k), f"secondary_axis_presets[{index}].{k}")
                for k in ("min", "max", "max_floor", "max_pad")
            }
            if parsed["min"] is not None and parsed["max"] is not None and parsed["min"] >= parsed["max"]:
                raise ValueError(f"secondary_axis_presets[{index}]: min 必须小于 max")


def get_chart_defaults(config):
    merged = copy.deepcopy(DEFAULT_STYLE)
    raw_defaults = (config or {}).get("defaults")
    if not isinstance(raw_defaults, dict):
        return merged

    for key, value in raw_defaults.items():
        if key == "legend" and isinstance(value, dict):
            merged["legend"].update(value)
        elif key == "annotation_colors" and isinstance(value, list) and value:
            merged["annotation_colors"] = [str(color) for color in value]
        elif value is not None:
            merged[key] = copy.deepcopy(value)
    return merged


def get_secondary_axis_presets(config):
    if isinstance(config, dict) and "secondary_axis_presets" in config:
        raw_presets = config.get("secondary_axis_presets") or []
    else:
        raw_presets = DEFAULT_SECONDARY_AXIS_PRESETS

    presets = []
    for item in raw_presets:
        if not isinstance(item, dict):
            continue
        match = str(item.get("match", "")).strip()
        if not match:
            continue
        preset = {"match": match}
        for num_key in ("min", "max", "max_floor", "max_pad"):
            val = _optional_float(item.get(num_key))
            if val is not None:
                preset[num_key] = val
        presets.append(preset)
    return presets


def get_annotations(config, classic=False):
    raw_annotations = (config or {}).get("annotations")
    if not isinstance(raw_annotations, dict):
        return []

    target_mode = "classic" if classic else "default"
    items = []
    for key, raw in raw_annotations.items():
        if not isinstance(raw, dict):
            continue
        normalized = _normalize_annotation(key, raw)
        mode = normalized["mode"]
        if mode != "all" and mode != target_mode:
            continue
        items.append(normalized)
    return items


def build_chart_plan(
    config,
    classic,
    temp_enabled,
    ogtt=False,
    temp_correlation=False,
    rng_lcol=0,
    info_default=False,
):
    """
    解析图表配置并生成最终绘制计划。

    JSON 配置为最高优先级：
    - 不再执行 temp_correlation 自动替换/追加，也不再由 ogtt 覆写 Diff1550-Diff1050；
    - 单图明确配置的 info 优先于 GUI 的 info_default；
    - 仅当无温度数据时（temp_enabled=False）安全关闭 temperature 类型副轴。
    """
    del ogtt, temp_correlation, rng_lcol

    defaults = get_chart_defaults(config)
    source_charts = config.get("classic_charts") if classic else None
    if not source_charts:
        source_charts = config.get("charts", [])

    expanded = _expand_duplicate_charts(source_charts)
    plan = []
    for chart in expanded:
        normalized = _normalize_chart(chart, defaults=defaults, info_default=info_default)
        if not normalized["enabled"]:
            continue
        if not temp_enabled and normalized["secondary_axis"].get("source") == "temperature":
            normalized["temp"] = "0"
            normalized["secondary_axis"] = _disabled_secondary_axis()
        plan.append(normalized)

    return plan


def get_bounds(item):
    bounds = item.get("bounds", {})
    return tuple(float(bounds[key]) for key in BOUNDS_KEYS)


def get_annotation_bounds(config, key):
    annotations = (config or {}).get("annotations", {})
    raw = annotations.get(key)
    if not isinstance(raw, dict):
        return None
    bounds = raw.get("bounds") if isinstance(raw.get("bounds"), dict) else raw
    if not all(name in bounds for name in BOUNDS_KEYS):
        return None
    return tuple(float(bounds[name]) for name in BOUNDS_KEYS)


def resolve_header_column(headers, header_name, fallback_column=None):
    target = _normalize_header(header_name)
    if target == "":
        return int(fallback_column) if fallback_column is not None else None

    for index, header in enumerate(headers or [], start=1):
        if _normalize_header(header) == target:
            return index

    return int(fallback_column) if fallback_column is not None else None


def resolve_secondary_axis_value(secondary_axis, headers, rng_lcol):
    if not isinstance(secondary_axis, dict) or not secondary_axis.get("enabled"):
        return "0"

    source = str(secondary_axis.get("source", "none")).strip().lower()
    if source in ("", "none"):
        return "0"

    if source == "glucose":
        return str(rng_lcol + 2)

    if source == "spectral":
        return [str(item) for item in secondary_axis.get("series", [])]

    if source in ("temperature", "temp"):
        match = secondary_axis.get("match", {})
        match_type = str(match.get("type", "column")).strip().lower()
        if match_type == "header":
            column = resolve_header_column(
                headers,
                match.get("value", ""),
                match.get("fallback_column"),
            )
            return str(column) if column is not None else "0"
        return str(int(match.get("value", 0)))

    return "0"


def resolve_axis_scale(scale_cfg, series_name=None, values=None, presets=None):
    """
    将坐标轴 scale 配置解析为具体的 {"min": float|None, "max": float|None}。

    - mode == "auto": 返回 None/None（使用 Excel 自动缩放）
    - mode == "fixed": 返回配置的 min/max（允许只固定一端）
    - mode == "preset": 按 presets 匹配 series_name，未命中则回落为自动
    """
    if not isinstance(scale_cfg, dict):
        return {"min": None, "max": None}

    mode = str(scale_cfg.get("mode", "auto")).strip().lower()
    if mode == "auto":
        return {"min": None, "max": None}

    if mode == "fixed":
        return {
            "min": _optional_float(scale_cfg.get("min")),
            "max": _optional_float(scale_cfg.get("max")),
        }

    if mode == "preset":
        name_text = str(series_name or "")
        for preset in presets or []:
            match = str(preset.get("match", "")).strip()
            if not match or match not in name_text:
                continue

            min_val = _optional_float(preset.get("min"))
            max_val = _optional_float(preset.get("max"))
            max_floor = _optional_float(preset.get("max_floor"))
            max_pad = _optional_float(preset.get("max_pad"))
            if max_val is None and max_floor is not None:
                finite_values = [n for n in (_optional_float(v) for v in (values or ())) if n is not None]
                if finite_values:
                    pad = max_pad if max_pad is not None else 0.0
                    upper = max(max(finite_values) + pad, max_floor)
                    max_val = float(int(-(-upper // 1)))  # ceil without math import
            return {"min": min_val, "max": max_val}

    return {"min": None, "max": None}


def resolve_legend_position(position):
    if isinstance(position, int):
        return position
    key = str(position or "bottom").strip().lower()
    return LEGEND_POSITIONS.get(key, LEGEND_POSITIONS["bottom"])


def _validate_chart_list(charts, list_name):
    for index, chart in enumerate(charts):
        path = f"{list_name}[{index}]"
        if not isinstance(chart, dict):
            raise ValueError(f"{path} 必须是对象")
        if not chart.get("source"):
            raise ValueError(f"{path} 缺少 source")
        if not chart.get("title"):
            raise ValueError(f"{path} 缺少 title")
        _validate_bounds(chart.get("bounds"), f"{path}.bounds")

        duplicate = chart.get("duplicate")
        if isinstance(duplicate, dict) and duplicate.get("enabled"):
            _validate_bounds(duplicate.get("bounds"), f"{path}.duplicate.bounds")

        for axis_key in ("x_axis", "y_axis"):
            axis_cfg = chart.get(axis_key)
            if axis_cfg is not None:
                _validate_axis_config(axis_cfg, f"{path}.{axis_key}", allow_preset=False)

        secondary_axis = chart.get("secondary_axis")
        if secondary_axis is not None:
            _validate_axis_config(secondary_axis, f"{path}.secondary_axis", allow_preset=True)


def _validate_axis_config(axis_cfg, path, allow_preset):
    if not isinstance(axis_cfg, dict):
        raise ValueError(f"{path} 必须是对象")

    scale = axis_cfg.get("scale")
    if scale is not None:
        if not isinstance(scale, dict):
            raise ValueError(f"{path}.scale 必须是对象")
        allowed_modes = ("auto", "fixed", "preset") if allow_preset else ("auto", "fixed")
        mode = str(scale.get("mode", "preset" if allow_preset else "auto")).strip().lower()
        if mode not in allowed_modes:
            raise ValueError(f"{path}.scale.mode 必须是 {', '.join(allowed_modes)}")
        min_val = _parse_optional_float(scale.get("min"), f"{path}.scale.min")
        max_val = _parse_optional_float(scale.get("max"), f"{path}.scale.max")
        if mode == "fixed" and min_val is not None and max_val is not None and min_val >= max_val:
            raise ValueError(f"{path}.scale: min 必须小于 max")

    for unit_key in ("major_unit", "minor_unit"):
        unit_val = _parse_optional_float(axis_cfg.get(unit_key), f"{path}.{unit_key}")
        if unit_val is not None and unit_val <= 0:
            raise ValueError(f"{path}.{unit_key} 必须大于 0")


def _validate_bounds(bounds, path):
    if not isinstance(bounds, dict):
        raise ValueError(f"{path} 必须是对象")
    for key in BOUNDS_KEYS:
        if key not in bounds:
            raise ValueError(f"{path} 缺少 {key}")
        float(bounds[key])


def _normalize_annotation(key, raw):
    bounds_src = raw["bounds"] if isinstance(raw.get("bounds"), dict) else raw
    bounds = {name: float(bounds_src[name]) for name in BOUNDS_KEYS}

    key_str = str(key)
    default_kind, default_mode, default_fill, default_align = ANNOTATION_KEY_DEFAULTS.get(
        key_str, ("text", "all", None, "center")
    )

    kind = str(raw.get("kind") or default_kind).strip().lower()
    mode = str(raw.get("mode") or default_mode).strip().lower()
    if mode not in ("all", "default", "classic"):
        mode = default_mode

    fill_color = raw.get("fill_color") if "fill_color" in raw else default_fill
    if isinstance(fill_color, str) and not fill_color.strip():
        fill_color = None

    return {
        "key": key_str,
        "kind": kind,
        "mode": mode,
        "text": str(raw.get("text", "")),
        "bounds": bounds,
        "fill_color": fill_color,
        "font_name": str(raw.get("font_name") or "Times New Roman"),
        "font_size": float(raw.get("font_size") or 40),
        "alignment": str(raw.get("alignment") or default_align).strip().lower(),
    }


def _normalize_chart(chart, defaults=None, info_default=False):
    defaults = defaults or DEFAULT_STYLE
    normalized = copy.deepcopy(chart)
    normalized.pop("temp_correlation", None)

    normalized["key"] = str(normalized.get("key") or normalized["source"])
    normalized["enabled"] = bool(normalized.get("enabled", True))
    normalized["source"] = str(normalized["source"])
    normalized["title"] = str(normalized["title"])
    normalized["temp"] = _normalize_temp(normalized.get("temp", "0"))
    normalized["secondary_axis"] = _normalize_secondary_axis(
        normalized.get("secondary_axis"),
        normalized["temp"],
    )
    info_val = normalized["info"] if "info" in normalized else normalized.get("show_exp_info", info_default)
    normalized["info"] = bool(info_val)
    normalized["show_exp_labels"] = bool(
        normalized.get("show_exp_labels", normalized["source"] in DEFAULT_EXP_LABEL_SOURCES)
    )
    normalized["x_axis"] = _normalize_x_axis(normalized.get("x_axis"), defaults)
    normalized["y_axis"] = _normalize_y_axis(normalized.get("y_axis"))
    normalized["legend"] = _normalize_legend(normalized.get("legend"), defaults)
    normalized["style"] = _normalize_chart_style(normalized.get("style"), defaults)
    return normalized


def _normalize_x_axis(axis, defaults):
    axis = axis if isinstance(axis, dict) else {}
    padding = axis.get("padding_ratio")
    return {
        "title": str(axis.get("title") or "").strip(),
        "padding_ratio": float(defaults["x_padding_ratio"]) if padding is None else float(padding),
        "number_format": str(axis.get("number_format") or defaults["x_number_format"]),
        "scale": _normalize_scale(axis.get("scale"), default_mode="auto"),
    }


def _normalize_y_axis(axis):
    axis = axis if isinstance(axis, dict) else {}
    return {
        "title": str(axis.get("title") or "").strip(),
        "scale": _normalize_scale(axis.get("scale"), default_mode="auto"),
        "major_unit": _optional_float(axis.get("major_unit")),
        "minor_unit": _optional_float(axis.get("minor_unit")),
        "reverse": bool(axis.get("reverse", False)),
        "number_format": str(axis.get("number_format") or "").strip(),
    }


def _normalize_legend(legend, defaults):
    base = copy.deepcopy(defaults.get("legend") or DEFAULT_STYLE["legend"])
    if isinstance(legend, dict):
        if "show" in legend:
            base["show"] = bool(legend["show"])
        if legend.get("position") is not None:
            base["position"] = str(legend["position"]).strip().lower()
    return base


def _normalize_chart_style(style, defaults):
    merged = copy.deepcopy(defaults)
    if isinstance(style, dict):
        for key, value in style.items():
            if value is not None:
                merged[key] = copy.deepcopy(value)
    return merged


def _normalize_scale(scale, default_mode="auto"):
    if not isinstance(scale, dict):
        return {"mode": default_mode, "min": None, "max": None}

    mode = str(scale.get("mode", default_mode)).strip().lower() or default_mode
    return {
        "mode": mode,
        "min": _optional_float(scale.get("min")),
        "max": _optional_float(scale.get("max")),
    }


def _expand_duplicate_charts(charts):
    expanded = []
    for chart in charts:
        duplicate = chart.get("duplicate")
        if not (isinstance(duplicate, dict) and duplicate.get("enabled")):
            item = copy.deepcopy(chart)
            item.pop("duplicate", None)
            expanded.append(item)
            continue

        if not duplicate.get("delete_original"):
            original_chart = copy.deepcopy(chart)
            original_chart.pop("duplicate", None)
            expanded.append(original_chart)

        duplicate_chart = copy.deepcopy(chart)
        duplicate_chart.pop("duplicate", None)
        duplicate_chart["bounds"] = copy.deepcopy(duplicate.get("bounds", duplicate_chart.get("bounds", {})))
        if "ignore_series" in duplicate:
            duplicate_chart["ignore_series"] = list(duplicate.get("ignore_series") or [])
        if "extra_series" in duplicate:
            duplicate_chart["extra_series"] = copy.deepcopy(duplicate.get("extra_series") or [])
        expanded.append(duplicate_chart)
    return expanded


def _normalize_temp(value):
    if isinstance(value, list):
        return [str(item) for item in value]
    if value is None:
        return "0"
    return str(value)


def _normalize_secondary_axis(axis, legacy_temp):
    if isinstance(axis, dict):
        if not axis.get("enabled", True):
            return _disabled_secondary_axis()

        source = str(axis.get("source", "temperature")).strip().lower()
        if source in ("", "none"):
            return _disabled_secondary_axis()

        extras = _secondary_axis_display_fields(axis, source)

        if source in ("temperature", "temp"):
            match = axis.get("match") or {}
            if str(match.get("type", "column")).strip().lower() == "header":
                normalized_match = {"type": "header", "value": str(match.get("value", "")).strip()}
                if match.get("fallback_column") is not None:
                    normalized_match["fallback_column"] = int(match["fallback_column"])
            else:
                column = match.get("value", axis.get("column", legacy_temp))
                normalized_match = {"type": "column", "value": int(column)}
            return {"enabled": True, "source": "temperature", "match": normalized_match, **extras}

        if source == "glucose":
            return {"enabled": True, "source": "glucose", **extras}

        if source == "spectral":
            series = axis.get("series", legacy_temp if isinstance(legacy_temp, list) else [])
            return {
                "enabled": True,
                "source": "spectral",
                "series": [str(item) for item in series],
                **extras,
            }

    if isinstance(legacy_temp, list):
        return {
            "enabled": True,
            "source": "spectral",
            "series": [str(item) for item in legacy_temp],
            **_secondary_axis_display_fields({}, "spectral"),
        }

    try:
        column = int(legacy_temp)
    except (TypeError, ValueError):
        column = 0

    if column <= 0:
        return _disabled_secondary_axis()

    return {
        "enabled": True,
        "source": "temperature",
        "match": {"type": "column", "value": column},
        "_legacy_temp": True,
        **_secondary_axis_display_fields({}, "temperature"),
    }


def _secondary_axis_display_fields(axis, source):
    default_reverse = source == "glucose"
    default_color = "#FF0000" if source == "glucose" else ""
    reverse = bool(axis["reverse"]) if "reverse" in axis and axis["reverse"] is not None else default_reverse
    raw_color = axis.get("color")
    color = str(raw_color).strip() if raw_color else default_color

    return {
        "title": str(axis.get("title") or "").strip(),
        "scale": _normalize_scale(axis.get("scale"), default_mode="preset"),
        "major_unit": _optional_float(axis.get("major_unit")),
        "minor_unit": _optional_float(axis.get("minor_unit")),
        "reverse": reverse,
        "color": color,
        "number_format": str(axis.get("number_format") or "").strip(),
    }


def _disabled_secondary_axis():
    return {"enabled": False, "source": "none"}


def _normalize_header(value):
    if value is None:
        return ""
    return "".join(str(value).split()).casefold()


def _optional_float(value):
    if value is None or (isinstance(value, str) and value.strip() == ""):
        return None
    try:
        result = float(value)
    except (TypeError, ValueError):
        return None
    return result if (result == result and abs(result) != float("inf")) else None


def _parse_optional_float(value, path):
    if value is None or (isinstance(value, str) and value.strip() == ""):
        return None
    result = _optional_float(value)
    if result is None:
        raise ValueError(f"{path} 必须是有限数字")
    return result
