import ast
import re
import sys
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock


ROOT_DIR = Path(__file__).resolve().parents[1]
SRC_DIR = ROOT_DIR / "src"
DATA2EXCEL_PATH = SRC_DIR / "data2excel.py"
sys.path.insert(0, str(SRC_DIR))

from chart_config import (  # noqa: E402
    ANNOTATION_ALIGNMENTS,
    DEFAULT_STYLE,
    build_chart_plan,
    get_annotations,
    resolve_axis_scale,
)


def load_gui_methods(*names):
    module = ast.parse(DATA2EXCEL_PATH.read_text(encoding="utf-8"))
    dialog = next(node for node in module.body if isinstance(node, ast.ClassDef) and node.name == "GUI_Dialog")
    methods = [node for node in dialog.body if isinstance(node, ast.FunctionDef) and node.name in names]
    fake_xw = SimpleNamespace(
        constants=SimpleNamespace(Constants=SimpleNamespace(xlCross=4, xlInside=2), Placement=SimpleNamespace(xlFreeFloating=3)),
        utils=SimpleNamespace(
            hex_to_rgb=lambda h: tuple(int(h.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)),
            rgb_to_int=lambda rgb: rgb[0] + rgb[1] * 256 + rgb[2] * 65536,
        ),
    )
    namespace = {
        "xw": fake_xw,
        "DEFAULT_STYLE": DEFAULT_STYLE,
        "ANNOTATION_ALIGNMENTS": ANNOTATION_ALIGNMENTS,
        "get_annotations": get_annotations,
        "resolve_axis_scale": resolve_axis_scale,
    }
    exec(compile(ast.Module(body=methods, type_ignores=[]), str(DATA2EXCEL_PATH), "exec"), namespace)
    return namespace


class Data2ExcelStaticTests(unittest.TestCase):
    def test_chart_rendering_does_not_duplicate_excel_chart_objects(self):
        source = DATA2EXCEL_PATH.read_text(encoding="utf-8")

        self.assertNotIn("chartApi.Parent.Duplicate()", source)
        self.assertNotIn("duplicated_chart", source)
        self.assertNotIn("duplicateCheckBox", source)

    def test_chart_rendering_supports_ring_source_charts(self):
        source = DATA2EXCEL_PATH.read_text(encoding="utf-8")

        self.assertIn("ring_source_match", source)
        self.assertIn(r"^Ring-?(\d+)$", source)
        self.assertIn("4 + 7 * (ring_num - 1)", source)

    def test_chart_config_json_can_be_selected_from_ui(self):
        source = DATA2EXCEL_PATH.read_text(encoding="utf-8")

        self.assertIn("self.ChartConfigSelect.clicked.connect(self.ChartConfigSelectF)", source)
        self.assertIn("self.chart_config_path", source)
        self.assertIn("load_chart_config(self.chart_config_path)", source)

    def test_json_priority_and_hardcoded_cleanup(self):
        source = DATA2EXCEL_PATH.read_text(encoding="utf-8")

        self.assertIn("self.tempCorrelationCheckBox.setChecked(False)", source)
        self.assertNotIn("ogtt=self.OGTTCheckBox.isChecked()", source)
        self.assertNotIn("temp_correlation=self.tempCorrelationCheckBox.isChecked()", source)
        self.assertIn("if is_glucose_axis:", source)
        self.assertNotIn("and Ch == 5:", source)
        self.assertNotIn("self.expInfoCheckBox.isChecked() or infoindex[p]", source)
        self.assertIn("if show_exp_labels:", source)

    def test_excel_cleanup_falls_back_to_kill_when_quit_fails(self):
        source = DATA2EXCEL_PATH.read_text(encoding="utf-8")
        cleanup = source.split("# 清理Excel应用程序", 1)[1]

        self.assertRegex(
            cleanup,
            re.compile(
                r"try:\s+form\.xwapp\.quit\(\)\s+"
                r"except Exception:\s+try:\s+form\.xwapp\.kill\(\)\s+"
                r"except Exception:\s+pass"
            ),
        )

    def test_configure_chart_appearance_applies_json_axes_and_hides_legend_safely(self):
        methods = load_gui_methods("hexColor2Int", "_safe_hex_to_int", "_apply_axis_scale", "_configure_chart_appearance")
        form = SimpleNamespace(
            TITLE_FONT_SIZE=28,
            AXIS_FONT_SIZE=18,
            AXIS_TITLE_FONT_SIZE=18,
            LEGEND_FONT_SIZE=18,
            LINE_WEIGHT=1.5,
            AXIS_WEIGHT=1.5,
            GRID_WEIGHT=0.75,
            CHART_BORDER_COLOR=14277081,
            GRID_COLOR=14277081,
        )
        form.hexColor2Int = lambda color: methods["hexColor2Int"](form, color)
        form._safe_hex_to_int = lambda color, fallback=None: methods["_safe_hex_to_int"](form, color, fallback)
        form._apply_axis_scale = lambda *args, **kwargs: methods["_apply_axis_scale"](form, *args, **kwargs)

        axes = {
            (1,): MagicMock(),
            (2,): MagicMock(),
            (2, 1): MagicMock(),
            (2, 2): MagicMock(),
        }
        chart_api = MagicMock()
        chart_api.Axes.side_effect = lambda *args: axes[args]
        chart_api.SeriesCollection.return_value.Count = 2

        config = {
            "defaults": {"axis_weight": 2.25},
            "charts": [
                {
                    "source": "Diff45",
                    "title": "测试图",
                    "bounds": {"left": 0, "top": 0, "width": 700, "height": 400},
                    "x_axis": {"title": "实验时间", "number_format": "hh:mm:ss"},
                    "y_axis": {
                        "title": "自定义主轴",
                        "scale": {"mode": "fixed", "min": -0.1, "max": 0.2},
                        "minor_unit": 0.005,
                    },
                    "secondary_axis": {
                        "enabled": True,
                        "source": "temperature",
                        "match": {"type": "column", "value": 12},
                        "title": "自定义副轴",
                    },
                    "legend": {"show": False, "position": "top"},
                }
            ]
        }
        chart_cfg = build_chart_plan(config, classic=False, temp_enabled=True)[0]
        wb = MagicMock()

        methods["_configure_chart_appearance"](
            form,
            chart_api,
            "测试图",
            "自定义主轴",
            12,
            wb,
            ["s0", "s1", "s2", "s3", "s4", "s5", "s6", "温度数据"],
            30,
            chart_cfg=chart_cfg,
            default_ytitle="ΔAd",
        )

        self.assertEqual(axes[(1,)].AxisTitle.Characters.Text, "实验时间")
        self.assertEqual(axes[(1,)].AxisTitle.Format.TextFrame2.TextRange.Font.Bold, 1)
        self.assertEqual(axes[(1,)].TickLabels.NumberFormatLocal, "hh:mm:ss")
        self.assertEqual(axes[(2, 1)].AxisTitle.Characters.Text, "自定义主轴")
        self.assertEqual(axes[(2, 1)].MinimumScale, -0.1)
        self.assertEqual(axes[(2, 1)].MaximumScale, 0.2)
        self.assertEqual(axes[(2, 1)].MinorUnit, 0.005)
        self.assertEqual(axes[(2, 2)].AxisTitle.Characters.Text, "自定义副轴")
        self.assertEqual(axes[(2, 2)].AxisTitle.Format.TextFrame2.TextRange.Font.Name, "Calibri")
        for group in (1, 2):
            line = axes[(2, group)].Format.Line
            self.assertEqual(line.Visible, -1)
            self.assertEqual(line.ForeColor.RGB, 0)
            self.assertEqual(line.Weight, 2.25)
        # 隐藏图例时不应访问 Legend 字体设置
        chart_api.Legend.Format.TextFrame2.TextRange.Font.assert_not_called()

    def test_add_chart_annotations_renders_custom_text_annotation_from_json(self):
        methods = load_gui_methods("hexColor2Int", "_safe_hex_to_int", "_add_chart_annotations")
        form = SimpleNamespace(
            CHART_LEFT=400,
            CHART_TOP=400,
            CHART_WIDTH=700,
            CHART_HEIGHT=400,
            MAIN_TITLE_FONT_SIZE=40,
            ANNOTATION_FONT_SIZE=40,
            Status=MagicMock(),
            classicCheckBox=SimpleNamespace(isChecked=lambda: False),
            GuiRefresh=lambda *args: None,
        )
        form.hexColor2Int = lambda color: methods["hexColor2Int"](form, color)
        form._safe_hex_to_int = lambda color, fallback=None: methods["_safe_hex_to_int"](form, color, fallback)

        created_boxes = []

        def fake_add_textbox(**kwargs):
            box = MagicMock()
            box.init_kwargs = kwargs
            created_boxes.append(box)
            return box

        sheet = MagicMock()
        sheet.shapes.api.AddTextbox.side_effect = fake_add_textbox
        wb = SimpleNamespace(sheets={"差分吸光度": sheet})
        sheetnames = ["0", "1", "2", "3", "差分吸光度", "5", "6", "7"]
        chart_config = {
            "annotations": {
                "title_box": {
                    "kind": "title",
                    "mode": "all",
                    "bounds": {"left": 10, "top": 20, "width": 300, "height": 50},
                    "fill_color": "#FFFF00",
                    "font_size": 36,
                },
                "custom_note": {
                    "kind": "text",
                    "mode": "all",
                    "text": "自定义说明",
                    "bounds": {"left": 100, "top": 200, "width": 400, "height": 80},
                    "font_size": 24,
                },
            }
        }

        methods["_add_chart_annotations"](
            form, wb, sheetnames, expInfo=None, Chpath=r"C:\data\Exp01\file.dat", chart_config=chart_config
        )

        self.assertEqual(len(created_boxes), 2)
        self.assertEqual(created_boxes[0].TextFrame2.TextRange.Characters.Text, "Exp01")
        self.assertEqual(created_boxes[0].TextFrame2.TextRange.Characters.Font.Size, 36.0)
        self.assertEqual(created_boxes[1].TextFrame2.TextRange.Characters.Text, "自定义说明")
        self.assertEqual(created_boxes[1].init_kwargs, {"Orientation": 1, "Left": 100.0, "Top": 200.0, "Width": 400.0, "Height": 80.0})


if __name__ == "__main__":
    unittest.main()
