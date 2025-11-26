"""
XML utility functions for Word Document Server.
Provides helpers for parsing and manipulating Open XML content.
"""
import zipfile
import os
from typing import Dict, List, Optional, Any, Tuple
from lxml import etree

# OpenXML namespaces used in Word documents
WORD_NAMESPACES = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'w14': 'http://schemas.microsoft.com/office/word/2010/wordml',
    'w15': 'http://schemas.microsoft.com/office/word/2012/wordml',
    'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
    'ct': 'http://schemas.openxmlformats.org/package/2006/content-types',
    'cp': 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
    'dc': 'http://purl.org/dc/elements/1.1/',
    'dcterms': 'http://purl.org/dc/terms/',
}


def get_qualified_name(ns_prefix: str, local_name: str) -> str:
    """Get fully qualified XML name with namespace."""
    if ns_prefix in WORD_NAMESPACES:
        return '{%s}%s' % (WORD_NAMESPACES[ns_prefix], local_name)
    return local_name


def qn(tag: str) -> str:
    """
    Shorthand for get_qualified_name with 'w' namespace.
    Example: qn('sdt') returns '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}sdt'
    """
    if ':' in tag:
        prefix, local = tag.split(':', 1)
        return get_qualified_name(prefix, local)
    return get_qualified_name('w', tag)


def read_docx_xml(doc_path: str, xml_file: str = 'word/document.xml') -> Optional[etree._Element]:
    """
    Read and parse an XML file from within a docx archive.

    Args:
        doc_path: Path to the .docx file
        xml_file: Path to the XML file within the archive (default: word/document.xml)

    Returns:
        Parsed XML element tree root, or None if file not found
    """
    if not os.path.exists(doc_path):
        return None

    try:
        with zipfile.ZipFile(doc_path, 'r') as z:
            if xml_file in z.namelist():
                xml_content = z.read(xml_file)
                return etree.fromstring(xml_content)
    except Exception:
        pass

    return None


def write_docx_xml(doc_path: str, xml_file: str, root: etree._Element) -> bool:
    """
    Write an XML element tree back to a docx archive.

    Args:
        doc_path: Path to the .docx file
        xml_file: Path to the XML file within the archive
        root: The XML element tree root to write

    Returns:
        True if successful, False otherwise
    """
    if not os.path.exists(doc_path):
        return False

    try:
        # Read the entire docx into memory
        with zipfile.ZipFile(doc_path, 'r') as z:
            file_contents = {name: z.read(name) for name in z.namelist()}

        # Update the XML content
        xml_bytes = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
        file_contents[xml_file] = xml_bytes

        # Write back to the docx
        with zipfile.ZipFile(doc_path, 'w', zipfile.ZIP_DEFLATED) as z:
            for name, content in file_contents.items():
                z.writestr(name, content)

        return True
    except Exception:
        return False


def list_docx_contents(doc_path: str) -> List[str]:
    """
    List all files within a docx archive.

    Args:
        doc_path: Path to the .docx file

    Returns:
        List of file paths within the archive
    """
    if not os.path.exists(doc_path):
        return []

    try:
        with zipfile.ZipFile(doc_path, 'r') as z:
            return z.namelist()
    except Exception:
        return []


def get_custom_xml_parts(doc_path: str) -> Dict[str, etree._Element]:
    """
    Extract all custom XML parts from a docx file.

    Args:
        doc_path: Path to the .docx file

    Returns:
        Dictionary mapping custom XML file names to their parsed content
    """
    custom_parts = {}

    if not os.path.exists(doc_path):
        return custom_parts

    try:
        with zipfile.ZipFile(doc_path, 'r') as z:
            for name in z.namelist():
                if name.startswith('customXml/') and name.endswith('.xml'):
                    try:
                        xml_content = z.read(name)
                        custom_parts[name] = etree.fromstring(xml_content)
                    except Exception:
                        pass
    except Exception:
        pass

    return custom_parts


def get_element_text(element: etree._Element) -> str:
    """
    Extract all text content from an XML element and its descendants.
    Specifically looks for w:t (text) elements.

    Args:
        element: The XML element to extract text from

    Returns:
        Concatenated text content
    """
    text_parts = []

    # Find all text elements (w:t)
    for t_elem in element.iter(qn('t')):
        if t_elem.text:
            text_parts.append(t_elem.text)

    return ''.join(text_parts)


def set_element_text(element: etree._Element, new_text: str) -> bool:
    """
    Set the text content of an XML element.
    Finds the first w:t element and sets its text.

    Args:
        element: The XML element to modify
        new_text: The new text content

    Returns:
        True if text was set, False if no text element found
    """
    # Find the first text element (w:t)
    t_elem = element.find('.//' + qn('t'))
    if t_elem is not None:
        t_elem.text = new_text
        return True

    return False


def get_attribute(element: etree._Element, attr_name: str, ns_prefix: str = 'w') -> Optional[str]:
    """
    Get an attribute value from an element with proper namespace handling.

    Args:
        element: The XML element
        attr_name: The attribute name (without namespace)
        ns_prefix: The namespace prefix (default: 'w')

    Returns:
        The attribute value or None if not found
    """
    full_attr = get_qualified_name(ns_prefix, attr_name)
    return element.get(full_attr)


def find_elements_by_xpath(root: etree._Element, xpath: str) -> List[etree._Element]:
    """
    Find elements using XPath expression with Word namespaces.

    Args:
        root: The root element to search from
        xpath: XPath expression (can use namespace prefixes like 'w:')

    Returns:
        List of matching elements
    """
    try:
        return root.xpath(xpath, namespaces=WORD_NAMESPACES)
    except Exception:
        return []
