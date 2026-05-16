def create_markdown(params: dict) -> dict:
    try:
        filename = params.get('filename', 'document.md')
        title = params.get('title')
        content = params.get('content', [])

        lines = []
        if title:
            lines.append(f"# {title}")
            lines.append("")

        for item in content:
            item_type = item.get('type', 'paragraph')

            if item_type == 'heading':
                level = item.get('level', 1)
                lines.append(f"{'#' * level} {item.get('text', '')}")
                lines.append("")

            elif item_type == 'paragraph':
                lines.append(item.get('text', ''))
                lines.append("")

            elif item_type == 'bold':
                lines.append(f"**{item.get('text', '')}**")
                lines.append("")

            elif item_type == 'italic':
                lines.append(f"*{item.get('text', '')}*")
                lines.append("")

            elif item_type == 'code':
                lang = item.get('language', '')
                lines.append(f"```{lang}")
                lines.append(item.get('text', ''))
                lines.append("```")
                lines.append("")

            elif item_type == 'blockquote':
                text = item.get('text', '')
                for line in text.split('\n'):
                    lines.append(f"> {line}")
                lines.append("")

            elif item_type == 'bullet_list':
                for text in item.get('items', []):
                    lines.append(f"- {text}")
                lines.append("")

            elif item_type == 'numbered_list':
                for i, text in enumerate(item.get('items', []), start=1):
                    lines.append(f"{i}. {text}")
                lines.append("")

            elif item_type == 'table':
                headers = item.get('headers', [])
                rows = item.get('rows', [])
                sep = "| " + " | ".join(["---"] * len(headers)) + " |"
                hdr = "| " + " | ".join(headers) + " |"
                lines.append(hdr)
                lines.append(sep)
                for row in rows:
                    lines.append("| " + " | ".join(str(c) for c in row) + " |")
                lines.append("")

            elif item_type == 'horizontal_rule':
                lines.append("---")
                lines.append("")

            elif item_type == 'image':
                alt = item.get('alt', '')
                url = item.get('url', '')
                lines.append(f"![{alt}]({url})")
                lines.append("")

            elif item_type == 'link':
                text = item.get('text', '')
                url = item.get('url', '')
                lines.append(f"[{text}]({url})")
                lines.append("")

            elif item_type == 'raw':
                lines.append(item.get('text', ''))
                lines.append("")

        with open(filename, 'w', encoding='utf-8') as f:
            f.write("\n".join(lines).strip() + "\n")

        return {"success": True, "path": filename}
    except Exception as e:
        return {"success": False, "error": str(e)}
