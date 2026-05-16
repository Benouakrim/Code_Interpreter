import html as html_mod


def _esc(text):
    return html_mod.escape(str(text))


def create_html(params: dict) -> dict:
    try:
        filename = params.get('filename', 'page.html')
        title = params.get('title', 'Document')
        content = params.get('content', [])
        css = params.get('css', '')
        lang = params.get('lang', 'en')

        parts = []
        parts.append("<!DOCTYPE html>")
        parts.append(f'<html lang="{lang}">')
        parts.append("<head>")
        parts.append(f"<meta charset=\"utf-8\">")
        parts.append(f"<title>{_esc(title)}</title>")
        if css:
            parts.append(f"<style>{css}</style>")
        parts.append("</head>")
        parts.append("<body>")

        for item in content:
            item_type = item.get('type', 'paragraph')

            if item_type == 'heading':
                level = min(item.get('level', 1), 6)
                parts.append(f"<h{level}>{_esc(item.get('text', ''))}</h{level}>")

            elif item_type == 'paragraph':
                text = _esc(item.get('text', ''))
                parts.append(f"<p>{text}</p>")

            elif item_type == 'div':
                attrs = item.get('attributes', {})
                attr_str = " ".join(f'{k}="{_esc(v)}"' for k, v in attrs.items())
                inner = item.get('text', '')
                parts.append(f"<div {attr_str}>{inner}</div>")

            elif item_type == 'image':
                src = item.get('src', '')
                alt = _esc(item.get('alt', ''))
                width = item.get('width', '')
                w_attr = f' width="{width}"' if width else ''
                parts.append(f'<img src="{src}" alt="{alt}"{w_attr}>')

            elif item_type == 'link':
                href = item.get('href', '#')
                text = _esc(item.get('text', ''))
                parts.append(f'<a href="{href}">{text}</a>')

            elif item_type == 'table':
                headers = item.get('headers', [])
                rows = item.get('rows', [])
                parts.append("<table>")
                if headers:
                    parts.append("<thead><tr>" + "".join(f"<th>{_esc(h)}</th>" for h in headers) + "</tr></thead>")
                if rows:
                    parts.append("<tbody>")
                    for row in rows:
                        parts.append("<tr>" + "".join(f"<td>{_esc(str(c))}</td>" for c in row) + "</tr>")
                    parts.append("</tbody>")
                parts.append("</table>")

            elif item_type == 'list':
                is_ordered = item.get('ordered', False)
                tag = 'ol' if is_ordered else 'ul'
                parts.append(f"<{tag}>")
                for li in item.get('items', []):
                    parts.append(f"<li>{_esc(li)}</li>")
                parts.append(f"</{tag}>")

            elif item_type == 'code':
                text = item.get('text', '')
                language = item.get('language', '')
                cls = f' class="language-{language}"' if language else ''
                parts.append(f"<pre><code{cls}>{_esc(text)}</code></pre>")

            elif item_type == 'blockquote':
                text = _esc(item.get('text', ''))
                parts.append(f"<blockquote><p>{text}</p></blockquote>")

            elif item_type == 'horizontal_rule':
                parts.append("<hr>")

            elif item_type == 'raw':
                parts.append(item.get('text', ''))

            elif item_type == 'script':
                parts.append(f"<script>{item.get('text', '')}</script>")

        parts.append("</body>")
        parts.append("</html>")

        with open(filename, 'w', encoding='utf-8') as f:
            f.write("\n".join(parts))

        return {"success": True, "path": filename}
    except Exception as e:
        return {"success": False, "error": str(e)}
