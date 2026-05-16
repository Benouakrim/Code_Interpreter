# gen_tools/image_tool.py
"""
This module contains the logic for creating basic raster images using Pillow.
"""
from PIL import Image

def create_image(params: dict) -> dict:
    """
    Generates a simple, single-color raster image.
    Args:
        params: A dictionary containing the image details.
            - filename (str): The name of the output image file (e.g., 'image.png').
            - size (tuple): A tuple of (width, height) in pixels.
            - color (str or tuple): The color of the image (e.g., 'red', (255, 0, 0)).
    Returns:
        A dictionary reporting the success and the path of the created file.
    """
    try:
        filename = params.get('filename', 'image.png')
        size = tuple(params.get('size', (256, 256)))
        color = params.get('color', 'blue')

        img = Image.new('RGB', size, color)
        img.save(filename)
        
        return {"success": True, "path": filename}
    except Exception as e:
        return {"success": False, "error": str(e)}
