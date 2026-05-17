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

        # Multi-panel subplots
        subplots_conf = params.get("subplots")
        if subplots_conf:
            return _create_multiplot(params, subplots_conf)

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

        # Annotations
        for ann in params.get("annotations", []):
            _add_annotation(ax, ann)

        # Secondary y-axis (twinx)
        twinx_conf = params.get("twinx")
        if twinx_conf:
            ax2 = ax.twinx()
            ax2.set_ylabel(twinx_conf.get("ylabel", ""))
            twin_data = twinx_conf.get("dataset", {})
            _render_chart(ax2, twin_data.get("type", "line"), twin_data.get("labels", params.get("x_labels", [])),
                          twin_data.get("values", []), twin_data.get("color", COLORS[1]),
                          twin_data.get("label"), twin_data.get("bins", 10))
            if twinx_conf.get("grid"):
                ax2.grid(True, alpha=0.3)
            if legend:
                lines1, labels1 = ax.get_legend_handles_labels()
                lines2, labels2 = ax2.get_legend_handles_labels()
                ax.legend(lines1 + lines2, labels1 + labels2)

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


def _create_multiplot(params: dict, subplots_conf: dict) -> dict:
    """Create a multi-panel figure with subplots."""
    nrows = subplots_conf.get("rows", 2)
    ncols = subplots_conf.get("cols", 2)
    figure_size = params.get("figure_size", (12, 10))
    dpi = params.get("dpi", 100)

    fig, axes = plt.subplots(nrows, ncols, figsize=figure_size, dpi=dpi)
    axes_flat = axes.flatten() if hasattr(axes, "flatten") else [axes]

    title = params.get("title", "")
    if title:
        fig.suptitle(title, fontsize=16, fontweight="bold")

    panels = subplots_conf.get("panels", [])
    for idx, panel in enumerate(panels):
        if idx >= len(axes_flat):
            break
        ax = axes_flat[idx]
        chart_type = panel.get("type", "bar")
        color = panel.get("color", COLORS[idx % len(COLORS)])
        x_labels = panel.get("labels", params.get("x_labels", ["A", "B", "C"]))
        y_values = panel.get("values", params.get("y_values", [10, 20, 15]))
        label = panel.get("label")
        bins = panel.get("bins", 10)

        dsets = panel.get("datasets")
        if dsets:
            for di, ds in enumerate(dsets):
                c = ds.get("color", COLORS[(idx + di) % len(COLORS)])
                _render_chart(ax, ds.get("type", chart_type), ds.get("labels", x_labels),
                              ds.get("values", y_values), c, ds.get("label"), ds.get("bins", bins))
        else:
            _render_chart(ax, chart_type, x_labels, y_values, color, label, bins)

        ax.set_title(panel.get("title", f"Panel {idx + 1}"))
        if panel.get("x_label"): ax.set_xlabel(panel["x_label"])
        if panel.get("y_label"): ax.set_ylabel(panel["y_label"])
        if panel.get("grid") or params.get("grid"): ax.grid(True, alpha=0.3)
        if panel.get("legend"): ax.legend()

        # Per-panel annotations
        for ann in panel.get("annotations", []):
            _add_annotation(ax, ann)

    # Hide unused subplots
    for idx in range(len(panels), len(axes_flat)):
        axes_flat[idx].set_visible(False)

    fig.tight_layout()
    filename = params.get("filename", "multiplot.png")
    fig.savefig(filename, dpi=dpi)
    plt.close(fig)
    return {"success": True, "path": filename, "format": "png"}


def _add_annotation(ax, ann: dict):
    """Add a text annotation to an axis."""
    x = ann.get("x", 0)
    y = ann.get("y", 0)
    text = ann.get("text", "")
    if not text:
        return
    props = {}
    if ann.get("fontsize"): props["fontsize"] = ann["fontsize"]
    if ann.get("color"): props["color"] = ann["color"]
    if ann.get("ha"): props["ha"] = ann["ha"]
    if ann.get("va"): props["va"] = ann["va"]
    if ann.get("bbox"):
        props["bbox"] = ann["bbox"]
    if ann.get("arrowprops"):
        ax.annotate(text, xy=(x, y), xytext=ann.get("xytext", (x, y)),
                    arrowprops=ann["arrowprops"], **props)
    else:
        ax.annotate(text, xy=(x, y), **props)


def _render_chart(ax, chart_type, labels, values, color, label, bins=10):
    if chart_type == "line":
        marker = label if label else "o"
        ax.plot(labels, values, marker="o" if marker else None, color=color, linewidth=2, label=label)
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
    elif chart_type == "box":
        ax.boxplot(values if isinstance(values, list) and isinstance(values[0], (list, np.ndarray)) else [values],
                   labels=[label] if label else ["Data"], patch_artist=True,
                   boxprops={"facecolor": color, "alpha": 0.6})
    elif chart_type == "violin":
        parts = ax.violinplot(values if isinstance(values, list) and isinstance(values[0], (list, np.ndarray)) else [values],
                              showmeans=True, showmedians=True)
        for pc in parts.get("bodies", []):
            pc.set_facecolor(color)
            pc.set_alpha(0.6)
        if label:
            ax.set_xticks([1])
            ax.set_xticklabels([label])
    elif chart_type == "heatmap":
        import matplotlib.colors as mcolors
        data = np.array(values) if isinstance(values, list) else values
        if data.ndim == 1:
            data = data.reshape(-1, 1)
        im = ax.imshow(data, cmap=mcolors.LinearSegmentedColormap.from_list("hm", ["#ffffff", color]), aspect="auto")
        plt.colorbar(im, ax=ax)
        if labels and len(labels) == data.shape[0]:
            ax.set_yticks(range(data.shape[0]))
            ax.set_yticklabels(labels)
        ax.set_xlabel(label or "Value")
    elif chart_type in ("stacked_bar", "stacked"):
        _render_stacked_bar(ax, labels, values, colors=None)
    else:
        ax.bar(labels, values, color=color, label=label)


def _render_stacked_bar(ax, labels, values, colors=None):
    """Render stacked bar chart from a list of series datasets."""
    if not isinstance(values, list) or not values:
        return
    if isinstance(values[0], (list, np.ndarray)):
        # Multi-series: each entry is a list of values per category
        n_cats = len(values[0]) if values else 0
        n_series = len(values)
        x = np.arange(n_cats)
        bottom = np.zeros(n_cats)
        for si in range(n_series):
            c = colors[si % len(colors)] if colors else COLORS[si % len(COLORS)]
            ax.bar(x, values[si], bottom=bottom, color=c, label=f"Series {si + 1}")
            bottom += np.array(values[si])
        ax.set_xticks(x)
        ax.set_xticklabels(labels if labels else [f"Cat {i + 1}" for i in range(n_cats)])
        ax.legend()
    elif isinstance(values, dict):
        # {label: [values_per_category], ...}
        keys = list(values.keys())
        n_cats = len(values[keys[0]]) if values else 0
        x = np.arange(n_cats)
        bottom = np.zeros(n_cats)
        for si, key in enumerate(keys):
            c = colors[si % len(colors)] if colors else COLORS[si % len(COLORS)]
            ax.bar(x, values[key], bottom=bottom, color=c, label=key)
            bottom += np.array(values[key])
        ax.set_xticks(x)
        ax.set_xticklabels(labels if labels else [f"Cat {i + 1}" for i in range(n_cats)])
        ax.legend()
