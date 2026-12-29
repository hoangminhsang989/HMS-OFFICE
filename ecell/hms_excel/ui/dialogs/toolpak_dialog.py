"""Office16-styled Excel Analysis ToolPak (Data Analysis) Dialog."""

from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from hms_excel.bridge import WorkbookBridge, a1_to_coord
from hms_excel.data_tools.analysis_toolpak import (
    anova_single_factor,
    correlation_matrix,
    covariance_matrix,
    descriptive_statistics,
    exponential_smoothing,
    histogram,
    moving_average,
    read_numeric_columns,
    regression_ols,
    ttest_two_sample,
    write_toolpak_report,
)
from hms_excel.ui.localize import CHOICES
from hms_excel.ui.theme import (
    CELL_TEXT_COLOR,
    EXCEL_GREEN,
    EXCEL_GREEN_DARK,
    GRID_BG_COLOR,
    GRID_LINE_COLOR,
    HEADER_BG_COLOR,
    SUBTLE_TEXT_COLOR,
    UI_FONT_FAMILY,
    UI_FONT_PT,
)


class DataAnalysisDialog(QDialog):
    """Data Analysis ToolPak runner writing statistical tables onto workbook sheets."""

    TOOLS = (
        ("Anova: Single Factor", "anova_single"),
        ("Correlation", "correlation"),
        ("Covariance", "covariance"),
        ("Descriptive Statistics", "descriptive"),
        ("Exponential Smoothing", "exp_smooth"),
        ("Histogram", "histogram"),
        ("Moving Average", "moving_avg"),
        ("Regression", "regression"),
        ("t-Test: Two-Sample", "ttest"),
    )

    def __init__(self, bridge: WorkbookBridge, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self.last_output: dict | None = None
        self.last_sheet: str = ""

        self.setWindowTitle("Data Analysis")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(460, 440)
        self.setStyleSheet(
            f"QDialog {{ background-color: {GRID_BG_COLOR}; color: {CELL_TEXT_COLOR}; }}"
            f"QLineEdit, QComboBox, QListWidget {{ border: 1px solid {GRID_LINE_COLOR}; padding: 3px 6px; background: #FFFFFF; border-radius: 2px; }}"
            f"QPushButton {{ padding: 4px 12px; border: 1px solid {GRID_LINE_COLOR}; border-radius: 3px; background: {HEADER_BG_COLOR}; }}"
            f"QPushButton#primaryBtn {{ background: {EXCEL_GREEN}; color: #FFFFFF; border-color: {EXCEL_GREEN_DARK}; font-weight: 600; }}"
        )

        root = QVBoxLayout(self)
        root.setContentsMargins(12, 10, 12, 10)
        root.setSpacing(8)

        root.addWidget(QLabel("Analysis Tools:", self))
        self.tool_list = QListWidget(self)
        self.tool_list.setProperty(CHOICES, True)
        for label, key in self.TOOLS:
            item = QListWidgetItem(label, self.tool_list)
            item.setData(Qt.ItemDataRole.UserRole, key)
        self.tool_list.setCurrentRow(3)  # Descriptive Statistics default
        root.addWidget(self.tool_list, 1)

        form = QFormLayout()
        form.setSpacing(6)
        self.range1_edit = QLineEdit("A1:A10", self)
        self.range2_edit = QLineEdit("", self)
        self.range2_edit.setPlaceholderText("Optional X range / Bins / Sample 2")
        self.labels_chk = QCheckBox("Labels in first row", self)
        self.labels_chk.setChecked(True)
        self.param_edit = QLineEdit("0.05", self)
        self.param_edit.setPlaceholderText("Alpha (e.g. 0.05 -> 95% CI) / Interval / Damping")
        self.submode_combo = QComboBox(self)
        self.submode_combo.addItem("Two-Sample Unequal Variance", "unequal")
        self.submode_combo.addItem("Two-Sample Equal Variance", "equal")
        self.submode_combo.addItem("Paired Two Sample", "paired")
        self.out_sheet_edit = QLineEdit("Analysis_Output", self)
        self.out_cell_edit = QLineEdit("A1", self)

        form.addRow("Input Range (Y / Data):", self.range1_edit)
        form.addRow("Second Range (X / Bins / Sample 2):", self.range2_edit)
        form.addRow("Parameter (Alpha/Int/Damp):", self.param_edit)
        form.addRow("t-Test Mode:", self.submode_combo)
        form.addRow("", self.labels_chk)
        out_row = QHBoxLayout()
        out_row.addWidget(self.out_sheet_edit, 2)
        out_row.addWidget(QLabel("Cell:", self))
        out_row.addWidget(self.out_cell_edit, 1)
        form.addRow("Output Sheet:", out_row)
        root.addLayout(form)

        self.status_lbl = QLabel("", self)
        self.status_lbl.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR}; font-size: 8.5pt;")
        self.status_lbl.setWordWrap(True)
        root.addWidget(self.status_lbl)

        btns = QHBoxLayout()
        btns.addStretch(1)
        ok_btn = QPushButton("OK", self)
        ok_btn.setObjectName("primaryBtn")
        ok_btn.clicked.connect(self.accept)
        cancel_btn = QPushButton("Cancel", self)
        cancel_btn.clicked.connect(self.reject)
        btns.addWidget(ok_btn)
        btns.addWidget(cancel_btn)
        root.addLayout(btns)

    def select_tool(self, key: str) -> None:
        for i in range(self.tool_list.count()):
            it = self.tool_list.item(i)
            if it is not None and it.data(Qt.ItemDataRole.UserRole) == key:
                self.tool_list.setCurrentRow(i)
                return

    def run_analysis(self) -> dict | None:
        item = self.tool_list.currentItem()
        if item is None:
            return None
        key = str(item.data(Qt.ItemDataRole.UserRole))
        has_lbl = self.labels_chk.isChecked()
        r1 = self.range1_edit.text().strip()
        r2 = self.range2_edit.text().strip()
        pval = float(self.param_edit.text().strip() or "0.05")
        out_sheet = self.out_sheet_edit.text().strip() or "Analysis_Output"
        sr, sc = a1_to_coord(self.out_cell_edit.text().strip() or "A1")

        try:
            labels1, cols1 = read_numeric_columns(self._bridge, r1, has_labels=has_lbl)
            rows_out: list[list[object]] = []
            payload: dict = {}

            if key == "descriptive":
                rows_out.append(["Metric"] + labels1)
                stats_list = [descriptive_statistics(c, confidence_level=max(0.01, min(0.999, 1.0 - pval))) for c in cols1]
                payload = {"columns": labels1, "stats": stats_list}
                keys = [
                    ("Mean", "mean"),
                    ("Standard Error", "standard_error"),
                    ("Median", "median"),
                    ("Mode", "mode"),
                    ("Standard Deviation", "standard_deviation"),
                    ("Sample Variance", "sample_variance"),
                    ("Kurtosis", "kurtosis"),
                    ("Skewness", "skewness"),
                    ("Range", "range"),
                    ("Minimum", "minimum"),
                    ("Maximum", "maximum"),
                    ("Sum", "sum"),
                    ("Count", "count"),
                    ("Confidence Level", "confidence_level"),
                ]
                for lbl, kname in keys:
                    rows_out.append([lbl] + [st[kname] for st in stats_list])

            elif key in ("correlation", "covariance"):
                payload = (
                    correlation_matrix(cols1, labels1)
                    if key == "correlation"
                    else covariance_matrix(cols1, labels1)
                )
                rows_out.append([""] + payload["labels"])
                for lbl, rvals in zip(payload["labels"], payload["matrix"]):
                    rows_out.append([lbl] + rvals)

            elif key == "regression":
                if r2:
                    x_lbls, cols_x = read_numeric_columns(self._bridge, r2, has_labels=has_lbl)
                else:
                    x_lbls, cols_x = labels1[1:], cols1[1:]
                payload = regression_ols(cols1[0], cols_x, x_labels=x_lbls, alpha=pval)
                an = payload["anova"]
                rows_out = [
                    ["Regression Statistics", ""],
                    ["Multiple R", payload["multiple_r"]],
                    ["R Square", payload["r_square"]],
                    ["Adjusted R Square", payload["adjusted_r_square"]],
                    ["Standard Error", payload["standard_error"]],
                    ["Observations", payload["observations"]],
                    ["", ""],
                    ["ANOVA", "df", "SS", "MS", "F", "Significance F"],
                    ["Regression", an["df_regression"], an["ss_regression"], an["ms_regression"], an["f_stat"], an["significance_f"]],
                    ["Residual", an["df_residual"], an["ss_residual"], an["ms_residual"], "", ""],
                    ["Total", an["df_total"], an["ss_total"], "", "", ""],
                    ["", ""],
                    ["Term", "Coefficients", "Standard Error", "t Stat", "P-value", "Lower", "Upper"],
                ]
                for cr in payload["coefficients"]:
                    rows_out.append([cr["name"], cr["coefficient"], cr["std_error"], cr["t_stat"], cr["p_value"], cr["lower"], cr["upper"]])

            elif key == "histogram":
                bins = read_numeric_columns(self._bridge, r2, has_labels=has_lbl)[1][0] if r2 else None
                payload = histogram(cols1[0], bins=bins)
                rows_out = [["Bin", "Frequency", "Cumulative %"]]
                for hr in payload["rows"]:
                    rows_out.append([hr["label"], hr["frequency"], hr["cumulative_pct"]])

            elif key == "anova_single":
                payload = anova_single_factor(cols1, labels=labels1, alpha=pval)
                rows_out = [["Group", "Count", "Sum", "Average", "Variance"]]
                for sr_row in payload["summary"]:
                    rows_out.append([sr_row["group"], sr_row["count"], sr_row["sum"], sr_row["average"], sr_row["variance"]])
                rows_out.extend(
                    [
                        ["", ""],
                        ["Source of Variation", "SS", "df", "MS", "F", "P-value", "F crit"],
                        ["Between Groups", payload["ss_between"], payload["df_between"], payload["ms_between"], payload["f_stat"], payload["p_value"], payload["f_crit"]],
                        ["Within Groups", payload["ss_within"], payload["df_within"], payload["ms_within"], "", "", ""],
                        ["Total", payload["ss_total"], payload["df_total"], "", "", "", ""],
                    ]
                )

            elif key == "ttest":
                col2 = read_numeric_columns(self._bridge, r2, has_labels=has_lbl)[1][0] if r2 else cols1[1]
                payload = ttest_two_sample(cols1[0], col2, mode=str(self.submode_combo.currentData()), alpha=pval)
                rows_out = [
                    ["t-Test", "Variable 1", "Variable 2"],
                    ["Mean", payload["mean_1"], payload["mean_2"]],
                    ["Variance", payload["variance_1"], payload["variance_2"]],
                    ["Observations", payload["n_1"], payload["n_2"]],
                    ["df", payload["df"], ""],
                    ["t Stat", payload["t_stat"], ""],
                    ["P(T<=t) one-tail", payload["p_one_tail"], ""],
                    ["t Critical one-tail", payload["t_crit_one_tail"], ""],
                    ["P(T<=t) two-tail", payload["p_two_tail"], ""],
                    ["t Critical two-tail", payload["t_crit_two_tail"], ""],
                ]

            elif key == "moving_avg":
                vals = moving_average(cols1[0], interval=max(1, int(round(pval if pval >= 1 else 3))))
                payload = {"values": vals}
                rows_out = [[labels1[0], "Moving Average"]] + [[x, y] for x, y in zip(cols1[0], vals)]

            elif key == "exp_smooth":
                vals = exponential_smoothing(cols1[0], damping_factor=pval if 0 <= pval <= 1 else 0.3)
                payload = {"values": vals}
                rows_out = [[labels1[0], "Exponential Smoothing"]] + [[x, y] for x, y in zip(cols1[0], vals)]

            write_toolpak_report(self._bridge, out_sheet, rows_out, start_row=sr, start_col=sc, title=f"Data Analysis: {key}")
            self.last_output = payload
            self.last_sheet = out_sheet
            self.status_lbl.setText(f"Wrote {key} output to {out_sheet}!{self.out_cell_edit.text().strip() or 'A1'}.")
            return payload
        except Exception as exc:  # noqa: BLE001
            self.status_lbl.setText(f"Analysis error: {exc}")
            return None

    def accept(self) -> None:
        if self.run_analysis() is not None:
            super().accept()
