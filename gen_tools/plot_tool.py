import io
import base64
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np


COLORS = ["#2E86C1", "#E74C3C", "#27AE60", "#F39C12", "#8E44AD", "#1ABC9C", "#D35400", "#34495E"]


def create_plot(params: dict) -> dict:
    try:
        filename = params.get("filename", "chart.png")
        fmt = params.get("format", "png").lower()
        chart_type = params.get("type", "bar").lower()
        title = params.get("title", "Chart")
        x_label = params.get("x_label", "")
        y_label = params.get("y_label", "")
        color = params.get("color", COLORS[0])
        colors_list = params.get("colors", None)
        figure_size = params.get("figure_size", (10, 6))
        dpi = params.get("dpi", 100)
        grid = params.get("grid", False)
        legend = params.get("legend", False)

        fig, ax = plt.subplots(figsize=figure_size, dpi=dpi)
        datasets = params.get("datasets", None)

        if datasets:
            for idx, ds in enumerate(datasets):
                ds_type = ds.get("type", chart_type)
                ds_color = ds.get("color", colors_list[idx] if colors_list and idx < len(colors_list) else COLORS[idx % len(COLORS)])
                ds_label = ds.get("label", f"Series {idx + 1}")
                labels = ds.get("labels", params.get("x_labels", []))
                values = ds.get("values", params.get("y_values", []))
                ds_bins = ds.get("bins", params.get("bins", 10))
                _render_chart(ax, ds_type, labels, values, ds_color, ds_label, ds_bins)
        else:
            x_labels = params.get("x_labels", ["A", "B", "C"])
            y_values = params.get("y_values", [10, 20, 15])
            bins = params.get("bins", 10)
            _render_chart(ax, chart_type, x_labels, y_values, color, None, bins)

        ax.set_title(title, fontsize=16, fontweight="bold")
        if x_label: ax.set_xlabel(x_label)
        if y_label: ax.set_ylabel(y_label)
        if grid: ax.grid(True, alpha=0.3)
        if legend: ax.legend()
        fig.tight_layout()

        if fmt == "svg":
            buf = io.BytesIO()
            fig.savefig(buf, format="svg")
            plt.close(fig)
            svg_str = buf.getvalue().decode("utf-8")
            with open(filename, "w", encoding="utf-8") as f:
                f.write(svg_str)
            b64 = base64.b64encode(svg_str.encode()).decode()
            return {
                "success": True,
                "path": filename,
                "format": "svg",
                "svg_content": svg_str,
                "svg_data_uri": f"data:image/svg+xml;base64,{b64}",
            }
        else:
            fig.savefig(filename, dpi=dpi)
            plt.close(fig)
            return {"success": True, "path": filename, "format": "png"}

    except Exception as e:
        return {"success": False, "error": str(e)}


def _render_chart(ax, chart_type, labels, values, color, label, bins=10):
    if chart_type == "line":
        ax.plot(labels, values, marker="o", color=color, linewidth=2, label=label)
    elif chart_type == "pie":
        ax.pie(values, labels=labels, autopct="%1.1f%%", startangle=120, colors=None)
    elif chart_type == "scatter":
        x = np.arange(len(labels))
        ax.scatter(x, values, color=color, label=label)
        ax.set_xticks(x)
        ax.set_xticklabels(labels)
    elif chart_type == "histogram":
        ax.hist(values, bins=bins, color=color, alpha=0.7, label=label)
    elif chart_type in ("horizontal_bar", "barh"):
        ax.barh(labels, values, color=color, label=label)
    elif chart_type == "area":
        ax.fill_between(range(len(labels)), values, color=color, alpha=0.5, label=label)
        ax.set_xticks(range(len(labels)))
        ax.set_xticklabels(labels)
    else:
        ax.bar(labels, values, color=color, label=label)
