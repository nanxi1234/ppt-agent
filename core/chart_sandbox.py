"""Deterministic publication-quality chart rendering from validated JSON specs."""

from __future__ import annotations

import os
from pathlib import Path
from typing import Annotated, Literal

os.environ.setdefault("MPLCONFIGDIR", str(Path.home() / ".cache" / "matplotlib-ppt-agent"))

from PIL import Image, ImageDraw, ImageFont
from pydantic import BaseModel, ConfigDict, Field, PositiveFloat, model_validator
from pptx.chart.data import CategoryChartData

try:
    import matplotlib

    matplotlib.use("Agg")
    from matplotlib import font_manager, pyplot as plt
    from matplotlib.ticker import MaxNLocator

    _MATPLOTLIB_AVAILABLE = True
except ImportError:
    matplotlib = None
    font_manager = None
    plt = None
    MaxNLocator = None
    _MATPLOTLIB_AVAILABLE = False


ChartKind = Literal["grouped_bar", "horizontal_bar_delta", "ablation_waterfall", "multi_line_trend"]
Color = Annotated[str, Field(pattern=r"^#[0-9A-Fa-f]{6}$")]


class ChartSeries(BaseModel):
    model_config = ConfigDict(extra="forbid", allow_inf_nan=False)

    name: str = Field(min_length=1)
    values: list[float] = Field(min_length=1)
    color: Color | None = None


class ChartSpec(BaseModel):
    model_config = ConfigDict(extra="forbid", allow_inf_nan=False)

    kind: ChartKind
    title: str = ""
    categories: list[str] = Field(min_length=1)
    series: list[ChartSeries] = Field(min_length=1, max_length=6)
    unit: str = ""
    y_label: str = ""
    width_in: PositiveFloat = 6.4
    height_in: PositiveFloat = 3.6
    palette: list[Color] = Field(
        default_factory=lambda: ["#2855A3", "#4F8EF7", "#91B8EE", "#9AA7B8", "#C9D4E4"]
    )
    baseline: float | None = None
    annotations: list[str] = Field(default_factory=list, max_length=8)

    @model_validator(mode="after")
    def validate_series_lengths(self):
        expected = len(self.categories)
        for series in self.series:
            if len(series.values) != expected:
                raise ValueError(f"系列 {series.name!r} 的数据点数与类别数不一致")
        return self


def _font_path() -> str | None:
    candidates = [
        Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts" / "msyh.ttc",
        Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts" / "msyhbd.ttc",
        Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts" / "simhei.ttf",
        Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"),
        Path("/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc"),
        Path("/System/Library/Fonts/PingFang.ttc"),
    ]
    return next((str(path) for path in candidates if path.is_file()), None)


def _configure_font() -> str:
    if not _MATPLOTLIB_AVAILABLE:
        return "Pillow"
    path = _font_path()
    if path:
        font_manager.fontManager.addfont(path)
        return font_manager.FontProperties(fname=path).get_name()
    return "DejaVu Sans"


class ChartSandboxEngine:
    """Render only the four supported chart archetypes; arbitrary code is never accepted."""

    def __init__(self, dpi: int = 300):
        self.dpi = dpi
        self.font_family = _configure_font()

    def normalize(self, spec: ChartSpec) -> ChartSpec:
        if (
            spec.kind == "grouped_bar"
            and (len(spec.categories) > 4 or any(len(label) > 12 for label in spec.categories))
        ):
            return spec.model_copy(update={"kind": "horizontal_bar_delta"})
        return spec

    def _style_axes(self, ax, spec: ChartSpec) -> None:
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
        ax.spines["left"].set_color("#AEB8C6")
        ax.spines["bottom"].set_color("#AEB8C6")
        ax.tick_params(colors="#40516A", labelsize=8)
        ax.grid(axis="y", color="#DCE4EF", linewidth=0.7, alpha=0.75)
        ax.set_axisbelow(True)
        if spec.y_label:
            ax.set_ylabel(spec.y_label, color="#40516A", fontsize=9)
        if spec.title:
            ax.set_title(spec.title, color="#17233B", fontsize=12, fontweight="bold", pad=12)

    def _colors(self, spec: ChartSpec) -> list[str]:
        result = []
        for index, series in enumerate(spec.series):
            result.append(series.color or spec.palette[index % len(spec.palette)])
        return result

    def _grouped_bar(self, ax, spec: ChartSpec) -> None:
        count = len(spec.series)
        width = min(0.72 / max(1, count), 0.34)
        positions = list(range(len(spec.categories)))
        for index, (series, color) in enumerate(zip(spec.series, self._colors(spec))):
            offset = (index - (count - 1) / 2) * width
            bars = ax.bar(
                [position + offset for position in positions],
                series.values,
                width=width,
                label=series.name,
                color=color,
                edgecolor="white",
                linewidth=0.6,
            )
            if index == 0:
                ax.bar_label(bars, fmt="%.1f", fontsize=7, color="#253653", padding=3)
        ax.set_xticks(positions, spec.categories)
        if len(spec.series) > 1:
            first, second = spec.series[0].values, spec.series[1].values
            for idx, (left, right) in enumerate(zip(first, second)):
                delta = left - right
                if abs(delta) > 0:
                    ax.annotate(
                        f"{delta:+.1f}{spec.unit}",
                        (idx, max(left, right)),
                        xytext=(0, 12),
                        textcoords="offset points",
                        ha="center",
                        fontsize=7,
                        color="#1F4F9A",
                        fontweight="bold",
                    )
        ax.legend(frameon=False, fontsize=8, ncol=min(3, len(spec.series)), loc="upper left")
        ax.yaxis.set_major_locator(MaxNLocator(nbins=5))
        self._style_axes(ax, spec)

    def _horizontal_bar_delta(self, ax, spec: ChartSpec) -> None:
        values = spec.series[0].values
        if len(spec.series) > 1:
            values = [first - second for first, second in zip(spec.series[0].values, spec.series[1].values)]
            legend = f"{spec.series[0].name} - {spec.series[1].name}"
        else:
            legend = spec.series[0].name
        order = sorted(range(len(values)), key=lambda index: values[index])
        labels = [spec.categories[index] for index in order]
        ordered = [values[index] for index in order]
        colors = [
            spec.palette[0] if value == max(ordered) else spec.palette[2]
            for value in ordered
        ]
        bars = ax.barh(labels, ordered, color=colors, edgecolor="white", linewidth=0.5)
        for bar, value in zip(bars, ordered):
            label = f"{value:+.2f}{spec.unit}" if len(spec.series) > 1 else f"{value:.2f}{spec.unit}"
            ax.annotate(
                label,
                (bar.get_width(), bar.get_y() + bar.get_height() / 2),
                xytext=(6 if value >= 0 else -6, 0),
                textcoords="offset points",
                va="center",
                ha="left" if value >= 0 else "right",
                fontsize=8,
                color="#253653",
            )
        limit = max(map(abs, ordered), default=1)
        ax.set_xlim(
            min(0, min(ordered, default=0)) - limit * 0.18,
            max(0, max(ordered, default=0)) + limit * 0.28,
        )
        ax.grid(axis="x", color="#DCE4EF", linewidth=0.7, alpha=0.75)
        ax.grid(axis="y", visible=False)
        ax.set_xlabel(f"{legend}（{spec.unit}）" if spec.unit else legend, color="#40516A", fontsize=9)
        self._style_axes(ax, spec.model_copy(update={"y_label": ""}))

    def _ablation_waterfall(self, ax, spec: ChartSpec) -> None:
        deltas = spec.series[0].values
        baseline = spec.baseline if spec.baseline is not None else 100.0
        cumulative = [baseline]
        for value in deltas[:-1]:
            cumulative.append(cumulative[-1] + value)
        labels = spec.categories
        colors = [
            spec.palette[0] if index == len(deltas) - 1 else spec.palette[3] if value < 0 else spec.palette[2]
            for index, value in enumerate(deltas)
        ]
        for index, value in enumerate(deltas):
            if index == len(deltas) - 1:
                start = baseline
                height = cumulative[-1]
            else:
                start = cumulative[index]
                height = value
            ax.bar(index, height, bottom=start if index < len(deltas) - 1 else 0, color=colors[index], width=0.62)
            display = cumulative[-1] if index == len(deltas) - 1 else value
            anchor = (start + height) if index < len(deltas) - 1 else display
            ax.annotate(
                f"{display:+.1f}{spec.unit}",
                (index, anchor),
                xytext=(0, 5),
                textcoords="offset points",
                ha="center",
                fontsize=8,
                color="#9B2C2C" if display < 0 else "#253653",
                fontweight="bold",
            )
        ax.axhline(baseline, color="#72819A", linestyle="--", linewidth=1)
        ax.set_xticks(range(len(labels)), labels)
        ax.set_ylabel(spec.y_label or "性能指标", color="#40516A", fontsize=9)
        self._style_axes(ax, spec.model_copy(update={"y_label": ""}))

    def _multi_line_trend(self, ax, spec: ChartSpec) -> None:
        x = list(range(len(spec.categories)))
        for series, color in zip(spec.series, self._colors(spec)):
            baseline = any(term in series.name.lower() for term in ("human", "人类", "baseline", "基线"))
            ax.plot(
                x,
                series.values,
                label=series.name,
                color=color,
                linewidth=2.0,
                linestyle="--" if baseline else "-",
                marker="o" if len(x) <= 12 else None,
                markersize=3.5,
            )
            ax.fill_between(x, series.values, min(series.values), color=color, alpha=0.05)
        if spec.annotations:
            y = spec.series[0].values
            peak = max(range(len(y)), key=lambda idx: y[idx])
            ax.annotate(
                spec.annotations[0],
                (peak, y[peak]),
                xytext=(8, 10),
                textcoords="offset points",
                fontsize=7,
                color="#1F4F9A",
                bbox={"boxstyle": "round,pad=0.25", "fc": "white", "ec": "#BDD1F3", "lw": 0.6},
            )
        ax.set_xticks(x, spec.categories)
        ax.legend(frameon=False, fontsize=8, ncol=min(3, len(spec.series)), loc="best")
        ax.yaxis.set_major_locator(MaxNLocator(nbins=5))
        self._style_axes(ax, spec)

    @staticmethod
    def _pil_font(size: int):
        path = _font_path()
        if path:
            return ImageFont.truetype(path, size=max(10, size))
        return ImageFont.load_default(size=max(10, size))

    @staticmethod
    def _text_width(draw, text: str, font) -> float:
        box = draw.textbbox((0, 0), text, font=font)
        return box[2] - box[0]

    def _render_pillow(self, spec: ChartSpec, output_path: Path) -> Path:
        """Portable 300 DPI renderer used when matplotlib has no wheel for the runtime."""
        width = max(900, round(spec.width_in * self.dpi))
        height = max(600, round(spec.height_in * self.dpi))
        image = Image.new("RGB", (width, height), "white")
        draw = ImageDraw.Draw(image)
        title_font = self._pil_font(max(24, round(height * 0.038)))
        label_font = self._pil_font(max(16, round(height * 0.021)))
        small_font = self._pil_font(max(13, round(height * 0.017)))
        axis_color = _hex_color("#AEB8C6")
        grid_color = _hex_color("#DCE4EF")
        text_color = _hex_color("#253653")
        plot = (round(width * 0.12), round(height * 0.2), round(width * 0.95), round(height * 0.81))
        if spec.title:
            title_width = self._text_width(draw, spec.title, title_font)
            draw.text(((width - title_width) / 2, height * 0.07), spec.title, fill=text_color, font=title_font)
        colors = [series.color or spec.palette[index % len(spec.palette)]
                  for index, series in enumerate(spec.series)]

        if spec.kind == "horizontal_bar_delta":
            values = spec.series[0].values
            if len(spec.series) > 1:
                values = [first - second for first, second in zip(spec.series[0].values, spec.series[1].values)]
            ordered = sorted(range(len(values)), key=lambda index: values[index])
            low, high = min(0, min(values)), max(0, max(values))
            span = max(high - low, 1)
            zero_x = plot[0] + (0 - low) / span * (plot[2] - plot[0])
            draw.line((zero_x, plot[1], zero_x, plot[3]), fill=axis_color, width=3)
            row_height = (plot[3] - plot[1]) / max(1, len(values))
            for row, index in enumerate(ordered):
                center_y = plot[1] + (row + 0.5) * row_height
                bar_right = plot[0] + (values[index] - low) / span * (plot[2] - plot[0])
                bar_color = _hex_color(colors[0] if values[index] == max(values) else spec.palette[2])
                draw.rounded_rectangle(
                    (min(zero_x, bar_right), center_y - row_height * 0.27,
                     max(zero_x, bar_right), center_y + row_height * 0.27),
                    radius=max(3, round(row_height * 0.08)),
                    fill=bar_color,
                )
                draw.text((plot[0] - 12 - self._text_width(draw, spec.categories[index], label_font), center_y - 13),
                          spec.categories[index], fill=text_color, font=label_font)
                label = f"{values[index]:+.2f}{spec.unit}" if len(spec.series) > 1 else f"{values[index]:.2f}{spec.unit}"
                label_x = bar_right + 12 if values[index] >= 0 else bar_right - 12 - self._text_width(draw, label, small_font)
                draw.text((label_x, center_y - 11), label, fill=text_color, font=small_font)
        elif spec.kind == "multi_line_trend":
            all_values = [value for series in spec.series for value in series.values]
            low, high = min(all_values), max(all_values)
            span = max(high - low, 1)
            for line in range(5):
                y = plot[1] + line * (plot[3] - plot[1]) / 4
                draw.line((plot[0], y, plot[2], y), fill=grid_color, width=2)
            count = len(spec.categories)
            x_values = [
                plot[0] + index * (plot[2] - plot[0]) / max(1, count - 1)
                for index in range(count)
            ]
            for series, color in zip(spec.series, colors):
                points = [
                    (x, plot[3] - (value - low) / span * (plot[3] - plot[1]))
                    for x, value in zip(x_values, series.values)
                ]
                draw.line(points, fill=_hex_color(color), width=max(4, self.dpi // 50), joint="curve")
                for x, y in points:
                    radius = max(4, self.dpi // 65)
                    draw.ellipse((x - radius, y - radius, x + radius, y + radius), fill=_hex_color(color))
            for x, label in zip(x_values, spec.categories):
                draw.text((x - self._text_width(draw, label, small_font) / 2, plot[3] + 15),
                          label, fill=text_color, font=small_font)
        else:
            baseline = spec.baseline if spec.baseline is not None else 100.0
            if spec.kind == "ablation_waterfall":
                values = spec.series[0].values
                cumulative = [baseline]
                for value in values[:-1]:
                    cumulative.append(cumulative[-1] + value)
                top = max([baseline, *cumulative]) * 1.12
            else:
                values = [value for series in spec.series for value in series.values]
                top = max(max(values), 0) * 1.15 or 1
            for line in range(5):
                y = plot[1] + line * (plot[3] - plot[1]) / 4
                draw.line((plot[0], y, plot[2], y), fill=grid_color, width=2)
            position_count = len(spec.categories)
            slot_width = (plot[2] - plot[0]) / max(1, position_count)
            if spec.kind == "ablation_waterfall":
                final_value = cumulative[-1]
                for index, value in enumerate(values):
                    if index == len(values) - 1:
                        start, end = 0, final_value
                    else:
                        start, end = cumulative[index], cumulative[index] + value
                    x0 = plot[0] + index * slot_width + slot_width * 0.22
                    x1 = plot[0] + (index + 1) * slot_width - slot_width * 0.22
                    y0 = plot[3] - start / top * (plot[3] - plot[1])
                    y1 = plot[3] - end / top * (plot[3] - plot[1])
                    color = spec.palette[0] if index == len(values) - 1 else spec.palette[2]
                    draw.rounded_rectangle((x0, min(y0, y1), x1, max(y0, y1)), radius=5,
                                           fill=_hex_color(color))
                baseline_y = plot[3] - baseline / top * (plot[3] - plot[1])
                draw.line((plot[0], baseline_y, plot[2], baseline_y), fill=axis_color, width=3)
            else:
                count = len(spec.series)
                width_each = slot_width * 0.72 / max(1, count)
                for series_index, (series, color) in enumerate(zip(spec.series, colors)):
                    for index, value in enumerate(series.values):
                        center = plot[0] + (index + 0.5) * slot_width + (series_index - (count - 1) / 2) * width_each
                        y = plot[3] - max(0, value) / top * (plot[3] - plot[1])
                        draw.rounded_rectangle(
                            (center - width_each * 0.42, y, center + width_each * 0.42, plot[3]),
                            radius=4, fill=_hex_color(color),
                        )
                        label = f"{value:.1f}"
                        if series_index == 0:
                            draw.text((center - self._text_width(draw, label, small_font) / 2, y - 22),
                                      label, fill=text_color, font=small_font)
            for index, label in enumerate(spec.categories):
                center = plot[0] + (index + 0.5) * slot_width
                draw.text((center - self._text_width(draw, label, small_font) / 2, plot[3] + 15),
                          label, fill=text_color, font=small_font)
        draw.line((plot[0], plot[1], plot[0], plot[3]), fill=axis_color, width=3)
        draw.line((plot[0], plot[3], plot[2], plot[3]), fill=axis_color, width=3)
        legend_x = plot[0]
        legend_y = height * 0.13
        for series, color in list(zip(spec.series, colors))[:4]:
            draw.rounded_rectangle((legend_x, legend_y, legend_x + 24, legend_y + 12), radius=3,
                                   fill=_hex_color(color))
            draw.text((legend_x + 34, legend_y - 6), series.name, fill=text_color, font=small_font)
            legend_x += 48 + self._text_width(draw, series.name, small_font)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        image.save(output_path, "PNG", dpi=(self.dpi, self.dpi), optimize=True)
        return output_path

    def render(self, spec: ChartSpec, output_path: Path) -> Path:
        spec = self.normalize(spec)
        output_path = Path(output_path)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        if not _MATPLOTLIB_AVAILABLE:
            return self._render_pillow(spec, output_path)
        plt.rcParams.update({
            "font.family": self.font_family,
            "axes.unicode_minus": False,
            "figure.facecolor": "white",
            "axes.facecolor": "white",
        })
        fig, ax = plt.subplots(figsize=(spec.width_in, spec.height_in), dpi=self.dpi)
        if spec.kind == "grouped_bar":
            self._grouped_bar(ax, spec)
        elif spec.kind == "horizontal_bar_delta":
            self._horizontal_bar_delta(ax, spec)
        elif spec.kind == "ablation_waterfall":
            self._ablation_waterfall(ax, spec)
        else:
            self._multi_line_trend(ax, spec)
        fig.tight_layout(pad=1.1)
        fig.savefig(output_path, dpi=self.dpi, bbox_inches=None, facecolor="white")
        plt.close(fig)
        return output_path


def _hex_color(value: str) -> tuple[int, int, int]:
    cleaned = value.lstrip("#")
    return tuple(int(cleaned[index:index + 2], 16) for index in (0, 2, 4))  # type: ignore[return-value]


def update_native_chart(shape, categories: list[str], series_name: str, values: list[float]) -> None:
    """Replace a native PowerPoint chart data cache while preserving its formatting."""
    if not shape.has_chart:
        raise ValueError("目标形状不是原生图表")
    data = CategoryChartData()
    data.categories = categories
    data.add_series(series_name, values)
    shape.chart.replace_data(data)

