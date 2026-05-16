# gen_tools/xml_tool.py
"""
This module contains the logic for creating XML files.
"""
import xml.dom.minidom

def create_xml(params: dict) -> dict:
    """
    Generates a formatted XML file from a raw XML string.
    Args:
        params: A dictionary containing the XML details.
            - filename (str): The name of the output XML file.
            - content (str): A raw string containing the XML structure.
    Returns:
        A dictionary reporting the success and the path of the created file.
    """
    try:
        filename = params.get('filename', 'data.xml')
        raw_content = params.get('content', '<root/>')

        # Use minidom to parse and pretty-print the XML
        dom = xml.dom.minidom.parseString(raw_content)
        pretty_xml = dom.toprettyxml()

        with open(filename, 'w', encoding='utf-8') as xmlfile:
            xmlfile.write(pretty_xml)
        
        return {"success": True, "path": filename}
    except Exception as e:
        return {"success": False, "error": str(e)}
