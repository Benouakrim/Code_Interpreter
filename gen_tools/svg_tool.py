# gen_tools/svg_tool.py
"""
This module contains the logic for creating SVG vector images using svgwrite.
"""
import svgwrite

def create_svg(params: dict) -> dict:
    """
    Generates a simple SVG image.
    Args:
        params: A dictionary containing the SVG details.
            - filename (str): The name of the output SVG file.
            - size (tuple): A tuple of (width, height) as strings (e.g., ('200px', '200px')).
            - elements (list): A list of dictionaries, each defining a shape.
    Returns:
        A dictionary reporting the success and the path of the created file.
    """
    try:
        filename = params.get('filename', 'drawing.svg')
        size = tuple(params.get('size', ('200px', '200px')))
        dwg = svgwrite.Drawing(filename, size=size, profile='tiny')

        for element in params.get('elements', []):
            shape_type = element.get('type')
            if shape_type == 'line':
                dwg.add(dwg.line(start=tuple(element.get('start')), end=tuple(element.get('end')), stroke=svgwrite.rgb(10, 10, 16, '%')))
            elif shape_type == 'rect':
                dwg.add(dwg.rect(insert=tuple(element.get('insert')), size=tuple(element.get('size')), fill=element.get('fill', 'blue')))
            elif shape_type == 'circle':
                dwg.add(dwg.circle(center=tuple(element.get('center')), r=element.get('r'), fill=element.get('fill', 'red')))
        
        dwg.save()
        return {"success": True, "path": filename}
    except Exception as e:
        return {"success": False, "error": str(e)}
