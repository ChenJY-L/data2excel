import sys
import unittest
from pathlib import Path


SRC_DIR = Path(__file__).resolve().parents[1] / "src"
sys.path.insert(0, str(SRC_DIR))

from chart_config import (  # noqa: E402
    build_chart_plan,
    get_annotation_bounds,
    get_annotations,
    get_bounds,
    get_chart_defaults,
    get_secondary_axis_presets,
    load_chart_config,
    resolve_axis_scale,
    resolve_header_column,
    resolve_legend_position,
    resolve_secondary_axis_value,
    validate_chart_config,
)


class ChartConfigTests(unittest.TestCase):
    def test_build_chart_plan_uses_classic_list_and_disables_only_temperature_axis(self):
        bounds = {"left": 1, "top": 2, "width": 3, "height": 4}
        config = {
            "charts": [
                {"source": "Default", "title": "Default", "temp": 4, "info": False, "bounds": bounds},
            ],
            "classic_charts": [
                {
                    "source": "Classic",
                    "title": "Classic",
                    "temp": 5,
                    "info": True,
                    "bounds": bounds,
                    "duplicate": {
                        "enabled": True,
                        "bounds": {"left": 10, "top": 20, "width": 30, "height": 40},
                    },
                },
                {
                    "source": "Diff1550-Diff1050",
                    "title": "Diff1550-Diff1050",
                    "bounds": bounds,
                    "secondary_axis": {"enabled": True, "source": "glucose"},
                },
                {
                    "source": "Diff1050",
                    "title": "Diff1050",
                    "bounds": bounds,
                    "secondary_axis": {"enabled": True, "source": "spectral", "series": ["Diff1219"]},
                },
            ],
        }

        plan = build_chart_plan(
            config,
            classic=True,
            temp_enabled=False,
            ogtt=False,
            temp_correlation=False,
            rng_lcol=30,
        )

        self.assertEqual([chart["source"] for chart in plan], ["Classic", "Classic", "Diff1550-Diff1050", "Diff1050"])
        self.assertEqual(plan[0]["temp"], "0")
        self.assertEqual(plan[0]["secondary_axis"], {"enabled": False, "source": "none"})
        self.assertTrue(plan[0]["info"])
        self.assertEqual(plan[1]["temp"], "0")
        self.assertEqual(plan[1]["secondary_axis"], {"enabled": False, "source": "none"})
        self.assertNotIn("duplicate", plan[1])
        self.assertEqual(get_bounds(plan[1]), (10.0, 20.0, 30.0, 40.0))
        # 关闭温度开关时，不应误关血糖或光谱副轴
        self.assertEqual(plan[2]["secondary_axis"]["source"], "glucose")
        self.assertEqual(plan[3]["secondary_axis"]["source"], "spectral")

    def test_build_chart_plan_expands_duplicate_configs_into_chart_objects(self):
        config = {
            "charts": [
                {
                    "source": "A",
                    "title": "A",
                    "bounds": {"left": 1, "top": 2, "width": 3, "height": 4},
                    "duplicate": {
                        "enabled": True,
                        "delete_original": False,
                        "ignore_series": [2],
                        "bounds": {"left": 10, "top": 20, "width": 30, "height": 40},
                        "extra_series": [{"enabled": True, "target_id": "Diff35"}],
                    },
                },
                {
                    "source": "B",
                    "title": "B",
                    "bounds": {"left": 5, "top": 6, "width": 7, "height": 8},
                    "duplicate": {
                        "enabled": True,
                        "delete_original": True,
                        "ignore_series": [1, 3],
                        "bounds": {"left": 50, "top": 60, "width": 70, "height": 80},
                    },
                },
            ]
        }

        plan = build_chart_plan(
            config,
            classic=False,
            temp_enabled=True,
        )

        self.assertEqual([chart["source"] for chart in plan], ["A", "A", "B"])
        self.assertEqual(get_bounds(plan[0]), (1.0, 2.0, 3.0, 4.0))
        self.assertEqual(get_bounds(plan[1]), (10.0, 20.0, 30.0, 40.0))
        self.assertEqual(plan[1]["ignore_series"], [2])
        self.assertEqual(plan[1]["extra_series"], [{"enabled": True, "target_id": "Diff35"}])
        self.assertNotIn("duplicate", plan[1])
        self.assertEqual(get_bounds(plan[2]), (50.0, 60.0, 70.0, 80.0))
        self.assertEqual(plan[2]["ignore_series"], [1, 3])
        self.assertNotIn("duplicate", plan[2])

    def test_json_has_highest_priority_without_ogtt_or_temp_correlation_overrides(self):
        config = {
            "charts": [
                {
                    "source": "Diff1550-Diff1050",
                    "title": "Diff1550-Diff1050",
                    "info": False,
                    "bounds": {"left": 1, "top": 2, "width": 3, "height": 4},
                    "secondary_axis": {"enabled": False, "source": "none"},
                },
                {
                    "source": "1609",
                    "title": "1609nm单环吸光度",
                    "bounds": {"left": 5, "top": 6, "width": 7, "height": 8},
                    "temp_correlation": {
                        "corrected": {
                            "source": "Diff1550-Diff1050-temp",
                            "title": "温度校正后的波长差分",
                            "bounds": {"left": 2500, "top": 1200, "width": 700, "height": 400},
                        },
                        "original": {
                            "bounds": {"left": 2500, "top": 1200, "width": 700, "height": 400},
                        },
                    },
                },
                {
                    "source": "Diff1550-Diff1050-temp",
                    "title": "显式配置的温度校正图",
                    "bounds": {"left": 100, "top": 200, "width": 300, "height": 400},
                },
                {
                    "source": "1314",
                    "title": "已禁用图表",
                    "enabled": False,
                    "bounds": {"left": 10, "top": 20, "width": 30, "height": 40},
                },
            ],
        }

        plan = build_chart_plan(
            config,
            classic=False,
            temp_enabled=True,
            ogtt=True,
            temp_correlation=True,
            rng_lcol=30,
            info_default=True,
        )

        # 不替换 1609、不追加末尾图、不篡改 Diff1550-Diff1050、过滤 enabled=False
        self.assertEqual([c["source"] for c in plan], ["Diff1550-Diff1050", "1609", "Diff1550-Diff1050-temp"])
        self.assertEqual(plan[0]["title"], "Diff1550-Diff1050")
        self.assertEqual(plan[0]["secondary_axis"], {"enabled": False, "source": "none"})
        # JSON 明确 info=False 优先于 info_default=True；未写 info 的才回落 info_default
        self.assertFalse(plan[0]["info"])
        self.assertTrue(plan[1]["info"])
        # 1609 保持原位，不被旧 temp_correlation 坐标覆盖
        self.assertEqual(get_bounds(plan[1]), (5.0, 6.0, 7.0, 8.0))
        self.assertNotIn("temp_correlation", plan[1])
        # 显式配置的温度校正图按自身 bounds 渲染
        self.assertEqual(get_bounds(plan[2]), (100.0, 200.0, 300.0, 400.0))

    def test_axis_titles_scales_presets_and_styles(self):
        config = {
            "defaults": {
                "title_font_size": 24,
                "x_padding_ratio": 0.08,
                "legend": {"show": False, "position": "top"},
            },
            "secondary_axis_presets": [
                {"match": "TC1实际温度", "min": 28, "max_floor": 30, "max_pad": 1},
                {"match": "功率", "min": 0, "max": 1},
            ],
            "charts": [
                {
                    "source": "Diff45",
                    "title": "自定义轴图",
                    "show_exp_labels": False,
                    "bounds": {"left": 1, "top": 2, "width": 3, "height": 4},
                    "x_axis": {"title": "时间", "number_format": "hh:mm:ss"},
                    "y_axis": {
                        "title": "自定义主Y",
                        "scale": {"mode": "fixed", "min": -0.05, "max": 0.05},
                        "minor_unit": 0.005,
                        "reverse": True,
                    },
                    "secondary_axis": {
                        "enabled": True,
                        "source": "temperature",
                        "match": {"type": "column", "value": 12},
                        "title": "自定义副Y",
                        "scale": {"mode": "fixed", "min": 25},
                        "major_unit": 2,
                        "reverse": True,
                        "color": "#112233",
                    },
                }
            ],
        }

        validate_chart_config(config)
        defaults = get_chart_defaults(config)
        self.assertEqual(defaults["title_font_size"], 24)
        self.assertEqual(defaults["x_padding_ratio"], 0.08)
        self.assertFalse(defaults["legend"]["show"])
        self.assertEqual(resolve_legend_position(defaults["legend"]["position"]), -4160)

        plan = build_chart_plan(config, classic=False, temp_enabled=True)
        chart = plan[0]
        self.assertFalse(chart["show_exp_labels"])
        self.assertEqual(chart["x_axis"]["title"], "时间")
        self.assertEqual(chart["x_axis"]["padding_ratio"], 0.08)
        self.assertEqual(chart["y_axis"]["title"], "自定义主Y")
        self.assertEqual(chart["y_axis"]["scale"], {"mode": "fixed", "min": -0.05, "max": 0.05})
        self.assertEqual(chart["y_axis"]["minor_unit"], 0.005)
        self.assertTrue(chart["y_axis"]["reverse"])
        self.assertEqual(chart["secondary_axis"]["title"], "自定义副Y")
        self.assertEqual(chart["secondary_axis"]["scale"], {"mode": "fixed", "min": 25.0, "max": None})
        self.assertEqual(chart["secondary_axis"]["major_unit"], 2.0)
        self.assertTrue(chart["secondary_axis"]["reverse"])
        self.assertEqual(chart["secondary_axis"]["color"], "#112233")
        self.assertFalse(chart["legend"]["show"])

        presets = get_secondary_axis_presets(config)
        # preset 动态计算
        self.assertEqual(
            resolve_axis_scale({"mode": "preset"}, series_name="TC1实际温度", values=[29.2, 31.4], presets=presets),
            {"min": 28.0, "max": 33.0},
        )
        # preset 低于下界时使用 max_floor
        self.assertEqual(
            resolve_axis_scale({"mode": "preset"}, series_name="TC1实际温度", values=[28.1], presets=presets),
            {"min": 28.0, "max": 30.0},
        )
        # preset 固定上下界
        self.assertEqual(
            resolve_axis_scale({"mode": "preset"}, series_name="加热功率", values=[0.5], presets=presets),
            {"min": 0.0, "max": 1.0},
        )
        # auto 显式跳过 preset
        self.assertEqual(
            resolve_axis_scale({"mode": "auto"}, series_name="加热功率", values=[0.5], presets=presets),
            {"min": None, "max": None},
        )
        # fixed 支持只固定一端
        self.assertEqual(
            resolve_axis_scale({"mode": "fixed", "min": 25.0, "max": None}, series_name="加热功率", presets=presets),
            {"min": 25.0, "max": None},
        )

    def test_annotations_support_legacy_and_structured_formats_and_modes(self):
        config = {
            "annotations": {
                "title_box": {"left": 10, "top": 20, "width": 300, "height": 50},
                "remark_box": {"left": 40, "top": 50, "width": 200, "height": 100},
                "classic_remark_box": {"left": 60, "top": 70, "width": 200, "height": 100},
                "custom_note": {
                    "kind": "text",
                    "mode": "all",
                    "text": "实验批次A",
                    "bounds": {"left": 100, "top": 200, "width": 300, "height": 80},
                    "fill_color": "#EEF2FF",
                    "font_size": 22,
                },
            },
            "charts": [
                {"source": "A", "title": "A", "bounds": {"left": 1, "top": 2, "width": 3, "height": 4}}
            ],
        }

        validate_chart_config(config)
        self.assertEqual(get_annotation_bounds(config, "title_box"), (10.0, 20.0, 300.0, 50.0))
        self.assertEqual(get_annotation_bounds(config, "custom_note"), (100.0, 200.0, 300.0, 80.0))

        default_anns = get_annotations(config, classic=False)
        self.assertEqual([item["key"] for item in default_anns], ["title_box", "remark_box", "custom_note"])
        self.assertEqual(default_anns[0]["kind"], "title")
        self.assertEqual(default_anns[0]["fill_color"], "#FFFF00")
        self.assertEqual(default_anns[2]["text"], "实验批次A")
        self.assertEqual(default_anns[2]["font_size"], 22.0)

        classic_anns = get_annotations(config, classic=True)
        self.assertEqual([item["key"] for item in classic_anns], ["title_box", "classic_remark_box", "custom_note"])

    def test_validate_requires_absolute_bounds_and_valid_scales(self):
        bounds = {"left": 1, "top": 2, "width": 3, "height": 4}
        valid_chart = {"source": "A", "title": "A", "bounds": bounds}
        validate_chart_config({
            "charts": [{
                **valid_chart,
                "duplicate": {"enabled": True, "bounds": {"left": 5, "top": 6, "width": 7, "height": 8}},
            }]
        })

        invalid_configs = [
            {"charts": [{"source": "A", "title": "A"}]},
            {"charts": [{**valid_chart, "duplicate": {"enabled": True}}]},
            {
                "charts": [{
                    **valid_chart,
                    "secondary_axis": {
                        "enabled": True,
                        "source": "temperature",
                        "match": {"type": "column", "value": 4},
                        "scale": {"mode": "fixed", "min": 10, "max": 5},
                    },
                }]
            },
            {"charts": [{**valid_chart, "y_axis": {"minor_unit": 0}}]},
            {"charts": [valid_chart], "secondary_axis_presets": [{"match": " ", "min": 0, "max": 1}]},
            {"charts": [valid_chart], "secondary_axis_presets": [{"match": "温度", "min": 30, "max": 20}]},
        ]
        for invalid in invalid_configs:
            with self.assertRaises(ValueError):
                validate_chart_config(invalid)

    def test_default_config_file_loads_without_temp_correlation_override(self):
        config = load_chart_config()
        self.assertEqual(config["version"], 1)
        self.assertIn("defaults", config)
        self.assertIn("secondary_axis_presets", config)
        for classic, key in ((False, "charts"), (True, "classic_charts")):
            for chart in config[key]:
                self.assertNotIn("temp_correlation", chart)
            plan = build_chart_plan(config, classic, True, True, True, 30)
            self.assertEqual(
                [chart["source"] for chart in plan],
                [chart["source"] for chart in config[key]],
            )
            glucose_charts = [c for c in plan if c["secondary_axis"].get("source") == "glucose"]
            self.assertTrue(glucose_charts)
            self.assertTrue(all(c["secondary_axis"]["reverse"] and c["secondary_axis"]["color"] == "#FF0000" for c in glucose_charts))
        self.assertEqual([a["key"] for a in get_annotations(config, classic=False)], ["title_box", "duplicate_title_box", "remark_box"])

    def test_secondary_axis_config_is_normalized_and_prefers_new_format(self):
        config = {
            "charts": [
                {
                    "source": "Diff45",
                    "title": "Diff45",
                    "temp": 33,
                    "bounds": {"left": 1, "top": 2, "width": 3, "height": 4},
                    "secondary_axis": {
                        "enabled": True,
                        "source": "temperature",
                        "match": {
                            "type": "header",
                            "value": "测头相对扶手高度(cm)",
                            "fallback_column": 33,
                        },
                    },
                },
                {
                    "source": "Diff1050",
                    "title": "Diff1050",
                    "temp": ["Diff1050", "Diff1219"],
                    "bounds": {"left": 1, "top": 2, "width": 3, "height": 4},
                },
            ]
        }

        plan = build_chart_plan(
            config,
            classic=False,
            temp_enabled=True,
        )

        self.assertEqual(plan[0]["secondary_axis"]["source"], "temperature")
        self.assertEqual(plan[0]["secondary_axis"]["match"]["type"], "header")
        self.assertEqual(plan[0]["secondary_axis"]["match"]["fallback_column"], 33)
        self.assertEqual(plan[1]["secondary_axis"]["source"], "spectral")
        self.assertEqual(plan[1]["secondary_axis"]["series"], ["Diff1050", "Diff1219"])

    def test_resolve_header_column_matches_header_name_and_uses_fallback(self):
        headers = ["时间", "TC1实际温度", "测头相对扶手高度(cm)"]

        self.assertEqual(resolve_header_column(headers, " tc1实际温度 ", None), 2)
        self.assertEqual(resolve_header_column(headers, "missing", 33), 33)
        self.assertIsNone(resolve_header_column(headers, "missing", None))

    def test_resolve_secondary_axis_value_for_runtime_charting(self):
        headers = ["时间", "TC1实际温度", "测头相对扶手高度(cm)"]

        self.assertEqual(
            resolve_secondary_axis_value(
                {
                    "enabled": True,
                    "source": "temperature",
                    "match": {"type": "header", "value": "TC1实际温度", "fallback_column": 12},
                },
                headers,
                rng_lcol=30,
            ),
            "2",
        )
        self.assertEqual(
            resolve_secondary_axis_value(
                {
                    "enabled": True,
                    "source": "temperature",
                    "match": {"type": "header", "value": "missing", "fallback_column": 12},
                },
                headers,
                rng_lcol=30,
            ),
            "12",
        )
        self.assertEqual(
            resolve_secondary_axis_value({"enabled": True, "source": "glucose"}, headers, rng_lcol=30),
            "32",
        )
        self.assertEqual(
            resolve_secondary_axis_value(
                {"enabled": True, "source": "spectral", "series": ["Diff1050", "Diff1219"]},
                headers,
                rng_lcol=30,
            ),
            ["Diff1050", "Diff1219"],
        )
        self.assertEqual(
            resolve_secondary_axis_value({"enabled": False, "source": "none"}, headers, rng_lcol=30),
            "0",
        )


if __name__ == "__main__":
    unittest.main()
