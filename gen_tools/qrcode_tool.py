# gen_tools/qrcode_tool.py
"""
This module contains the logic for creating QR codes.
"""
import qrcode

def create_qrcode(params: dict) -> dict:
    """
    Generates a QR code image.
    Args:
        params: A dictionary containing the QR code details.
            - filename (str): The name of the output image file.
            - data (str): The data to encode in the QR code.
    Returns:
        A dictionary reporting the success and the path of the created file.
    """
    try:
        filename = params.get('filename', 'qrcode.png')
        data = params.get('data', 'https://github.com/features/copilot')

        img = qrcode.make(data)
        img.save(filename)
        
        return {"success": True, "path": filename}
    except Exception as e:
        return {"success": False, "error": str(e)}
