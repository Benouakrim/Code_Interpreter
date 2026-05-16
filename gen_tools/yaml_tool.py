import os

import yaml


def create_yaml(params: dict) -> dict:
    try:
        filename = params.get('filename', 'data.yaml')
        data = params.get('data', {})
        sort_keys = params.get('sort_keys', False)

        with open(filename, 'w', encoding='utf-8') as yamlfile:
            yaml.dump(data, yamlfile, sort_keys=sort_keys, default_flow_style=False)

        return {"success": True, "path": filename}
    except Exception as e:
        return {"success": False, "error": str(e)}


def read_yaml(params: dict) -> dict:
    try:
        filename = params.get('filename')
        if not filename:
            return {"success": False, "error": "Filename parameter is required."}
        if not os.path.exists(filename):
            return {"success": False, "error": f"File not found: {filename}"}

        with open(filename, 'r', encoding='utf-8') as f:
            data = yaml.safe_load(f)

        stat = os.stat(filename)
        data_type = type(data).__name__
        data_size = len(data) if isinstance(data, (list, dict)) else None

        return {
            "success": True,
            "filename": filename,
            "data": data,
            "data_type": data_type,
            "data_length": data_size,
            "size_bytes": stat.st_size,
        }
    except Exception as e:
        return {"success": False, "error": str(e)}
