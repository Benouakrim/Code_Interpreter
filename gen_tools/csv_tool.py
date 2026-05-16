import csv
import os


def create_csv(params: dict) -> dict:
    try:
        filename = params.get('filename', 'data.csv')
        headers = params.get('headers', [])
        rows = params.get('rows', [])
        delimiter = params.get('delimiter', ',')
        encoding = params.get('encoding', 'utf-8')

        with open(filename, 'w', newline='', encoding=encoding) as csvfile:
            writer = csv.writer(csvfile, delimiter=delimiter)
            if headers:
                writer.writerow(headers)
            if rows:
                writer.writerows(rows)

        return {"success": True, "path": filename}
    except Exception as e:
        return {"success": False, "error": str(e)}


def read_csv(params: dict) -> dict:
    try:
        filename = params.get('filename')
        if not filename:
            return {"success": False, "error": "Filename parameter is required."}
        if not os.path.exists(filename):
            return {"success": False, "error": f"File not found: {filename}"}

        delimiter = params.get('delimiter', ',')
        encoding = params.get('encoding', 'utf-8')
        has_headers = params.get('has_headers', True)
        max_rows = params.get('max_rows', 0)

        with open(filename, 'r', encoding=encoding) as csvfile:
            reader = csv.reader(csvfile, delimiter=delimiter)
            rows = []
            for i, row in enumerate(reader):
                if max_rows > 0 and i >= max_rows + (1 if has_headers else 0):
                    break
                rows.append(row)

        headers = rows[0] if has_headers and rows else []
        data_rows = rows[1:] if has_headers and len(rows) > 1 else rows
        if not has_headers:
            data_rows = rows

        stat = os.stat(filename)
        return {
            "success": True,
            "filename": filename,
            "headers": headers,
            "rows": data_rows,
            "total_rows": sum(1 for _ in open(filename, 'r', encoding=encoding)) - (1 if has_headers else 0),
            "returned_rows": len(data_rows),
            "delimiter": delimiter,
            "size_bytes": stat.st_size,
        }
    except Exception as e:
        return {"success": False, "error": str(e)}
