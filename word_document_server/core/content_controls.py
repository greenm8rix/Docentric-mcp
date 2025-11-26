"""
Content Controls (SDT) handling for Word Document Server.
Provides functions to parse, read, and manipulate Structured Document Tags (SDT)
which are used by Docentric Designer for template tagging elements.
"""
import os
import json
import zipfile
from typing import Dict, List, Optional, Any, Tuple
from lxml import etree

from word_document_server.utils.xml_utils import (
    WORD_NAMESPACES,
    qn,
    read_docx_xml,
    write_docx_xml,
    get_element_text,
    set_element_text,
    get_attribute,
    find_elements_by_xpath,
    get_custom_xml_parts,
)


class ContentControl:
    """Represents a Content Control (SDT) element from a Word document."""

    def __init__(self, sdt_element: etree._Element):
        self.element = sdt_element
        self._parse_properties()

    def _parse_properties(self):
        """Parse SDT properties from the element."""
        # Find sdtPr (properties) element
        self.properties_element = self.element.find(qn('sdtPr'))

        # Extract common properties
        self.tag = self._get_property_value('tag')
        self.alias = self._get_property_value('alias')
        self.id = self._get_property_value('id')

        # Extract data binding if present
        self.data_binding = self._get_data_binding()

        # Determine content control type
        self.control_type = self._determine_type()

        # Get the content
        self.content_element = self.element.find(qn('sdtContent'))

    def _get_property_value(self, prop_name: str) -> Optional[str]:
        """Get a property value from sdtPr."""
        if self.properties_element is None:
            return None

        prop_elem = self.properties_element.find(qn(prop_name))
        if prop_elem is not None:
            # Value is usually in w:val attribute
            val = prop_elem.get(qn('val'))
            if val is None:
                # Try without namespace
                val = prop_elem.get('val')
            return val
        return None

    def _get_data_binding(self) -> Optional[Dict[str, str]]:
        """Extract data binding information if present."""
        if self.properties_element is None:
            return None

        binding_elem = self.properties_element.find(qn('dataBinding'))
        if binding_elem is not None:
            return {
                'xpath': binding_elem.get(qn('xpath')) or binding_elem.get('xpath'),
                'storeItemID': binding_elem.get(qn('storeItemID')) or binding_elem.get('storeItemID'),
                'prefixMappings': binding_elem.get(qn('prefixMappings')) or binding_elem.get('prefixMappings'),
            }
        return None

    def _determine_type(self) -> str:
        """Determine the type of content control."""
        if self.properties_element is None:
            return 'unknown'

        # Check for specific type indicators
        type_elements = [
            ('text', 'text'),
            ('richText', 'richText'),
            ('picture', 'picture'),
            ('docPartObj', 'docPartObj'),
            ('comboBox', 'comboBox'),
            ('dropDownList', 'dropDownList'),
            ('date', 'date'),
            ('checkbox', 'checkbox'),
            ('repeatingSection', 'repeatingSection'),
            ('repeatingSectionItem', 'repeatingSectionItem'),
        ]

        for elem_name, type_name in type_elements:
            if self.properties_element.find(qn(elem_name)) is not None:
                return type_name

        # Check for w14 namespace types
        for elem_name, type_name in type_elements:
            w14_elem = self.properties_element.find('{%s}%s' % (WORD_NAMESPACES.get('w14', ''), elem_name))
            if w14_elem is not None:
                return type_name

        return 'text'  # Default to text type

    def get_text(self) -> str:
        """Get the text content of the control."""
        if self.content_element is not None:
            return get_element_text(self.content_element)
        return ''

    def set_text(self, new_text: str) -> bool:
        """Set the text content of the control."""
        if self.content_element is not None:
            return set_element_text(self.content_element, new_text)
        return False

    def to_dict(self) -> Dict[str, Any]:
        """Convert to dictionary representation."""
        return {
            'tag': self.tag,
            'alias': self.alias,
            'id': self.id,
            'type': self.control_type,
            'data_binding': self.data_binding,
            'content': self.get_text(),
        }


def get_all_content_controls(doc_path: str) -> List[ContentControl]:
    """
    Extract all Content Controls (SDT elements) from a Word document.

    Args:
        doc_path: Path to the .docx file

    Returns:
        List of ContentControl objects
    """
    controls = []

    root = read_docx_xml(doc_path)
    if root is None:
        return controls

    # Find all SDT elements at any depth
    sdt_elements = find_elements_by_xpath(root, '//w:sdt')

    for sdt in sdt_elements:
        controls.append(ContentControl(sdt))

    return controls


def get_content_controls_as_dict(doc_path: str) -> List[Dict[str, Any]]:
    """
    Get all content controls as a list of dictionaries.

    Args:
        doc_path: Path to the .docx file

    Returns:
        List of dictionaries with content control information
    """
    controls = get_all_content_controls(doc_path)
    return [cc.to_dict() for cc in controls]


def get_content_control_by_tag(doc_path: str, tag: str) -> Optional[Dict[str, Any]]:
    """
    Find a specific content control by its tag name.

    Args:
        doc_path: Path to the .docx file
        tag: The tag name to search for

    Returns:
        Dictionary with content control information, or None if not found
    """
    controls = get_all_content_controls(doc_path)

    for cc in controls:
        if cc.tag == tag:
            return cc.to_dict()

    return None


def get_content_control_by_alias(doc_path: str, alias: str) -> Optional[Dict[str, Any]]:
    """
    Find a specific content control by its alias (title).

    Args:
        doc_path: Path to the .docx file
        alias: The alias/title to search for

    Returns:
        Dictionary with content control information, or None if not found
    """
    controls = get_all_content_controls(doc_path)

    for cc in controls:
        if cc.alias == alias:
            return cc.to_dict()

    return None


def update_content_control_value(doc_path: str, tag: str, new_value: str) -> Tuple[bool, str]:
    """
    Update the value of a content control by its tag.

    Args:
        doc_path: Path to the .docx file
        tag: The tag name of the content control to update
        new_value: The new text value

    Returns:
        Tuple of (success, message)
    """
    if not os.path.exists(doc_path):
        return False, f"Document {doc_path} does not exist"

    root = read_docx_xml(doc_path)
    if root is None:
        return False, "Failed to read document XML"

    # Find all SDT elements
    sdt_elements = find_elements_by_xpath(root, '//w:sdt')

    for sdt in sdt_elements:
        cc = ContentControl(sdt)
        if cc.tag == tag:
            # Found the control, update its value
            if cc.set_text(new_value):
                # Write back to document
                if write_docx_xml(doc_path, 'word/document.xml', root):
                    return True, f"Updated content control '{tag}' with new value"
                else:
                    return False, "Failed to write changes to document"
            else:
                return False, f"Failed to set text for content control '{tag}'"

    return False, f"Content control with tag '{tag}' not found"


def get_content_controls_with_bindings(doc_path: str) -> List[Dict[str, Any]]:
    """
    Get all content controls that have data bindings.

    Args:
        doc_path: Path to the .docx file

    Returns:
        List of content controls with their binding information
    """
    controls = get_all_content_controls(doc_path)
    bound_controls = []

    for cc in controls:
        if cc.data_binding is not None:
            bound_controls.append(cc.to_dict())

    return bound_controls


def get_all_bindings(doc_path: str) -> List[Dict[str, str]]:
    """
    Extract all data binding XPath expressions from content controls.

    Args:
        doc_path: Path to the .docx file

    Returns:
        List of binding information with xpath, tag, and alias
    """
    controls = get_all_content_controls(doc_path)
    bindings = []

    for cc in controls:
        if cc.data_binding is not None and cc.data_binding.get('xpath'):
            bindings.append({
                'tag': cc.tag,
                'alias': cc.alias,
                'xpath': cc.data_binding['xpath'],
                'storeItemID': cc.data_binding.get('storeItemID'),
            })

    return bindings


def is_docentric_element(cc: ContentControl) -> bool:
    """
    Check if a content control appears to be a Docentric tagging element.

    Docentric elements typically have specific tag naming patterns or
    custom properties that identify them.

    Args:
        cc: ContentControl object to check

    Returns:
        True if this appears to be a Docentric element
    """
    # Check for common Docentric tag prefixes
    docentric_prefixes = ['DD_', 'DC_', 'Docentric', 'Field', 'List', 'Group', 'If', 'Image', 'Var', 'Context']

    if cc.tag:
        for prefix in docentric_prefixes:
            if cc.tag.startswith(prefix) or prefix.lower() in cc.tag.lower():
                return True

    if cc.alias:
        for prefix in docentric_prefixes:
            if cc.alias.startswith(prefix) or prefix.lower() in cc.alias.lower():
                return True

    # Check if it has data binding (Docentric elements often have bindings)
    if cc.data_binding is not None:
        return True

    return False


def get_docentric_elements(doc_path: str) -> List[Dict[str, Any]]:
    """
    Get all content controls that appear to be Docentric tagging elements.

    Args:
        doc_path: Path to the .docx file

    Returns:
        List of Docentric tagging elements
    """
    controls = get_all_content_controls(doc_path)
    docentric_elements = []

    for cc in controls:
        if is_docentric_element(cc):
            elem_dict = cc.to_dict()
            elem_dict['docentric_type'] = _infer_docentric_type(cc)
            docentric_elements.append(elem_dict)

    return docentric_elements


def _infer_docentric_type(cc: ContentControl) -> str:
    """
    Infer the Docentric element type from the content control.

    Args:
        cc: ContentControl object

    Returns:
        Inferred Docentric element type
    """
    tag_lower = (cc.tag or '').lower()
    alias_lower = (cc.alias or '').lower()

    type_keywords = {
        'field': 'Field',
        'list': 'List',
        'group': 'Group',
        'if': 'If',
        'image': 'Image',
        'var': 'Var',
        'variable': 'Var',
        'context': 'Context',
        'subdoc': 'SubDocument',
        'sub_doc': 'SubDocument',
    }

    for keyword, dtype in type_keywords.items():
        if keyword in tag_lower or keyword in alias_lower:
            return dtype

    # Check control type for hints
    if cc.control_type == 'picture':
        return 'Image'
    elif cc.control_type == 'repeatingSection':
        return 'List'

    return 'Field'  # Default to Field


def fill_content_controls_from_data(doc_path: str, data: Dict[str, str]) -> Tuple[int, List[str]]:
    """
    Fill multiple content controls with data from a dictionary.
    Keys should match content control tags.

    Args:
        doc_path: Path to the .docx file
        data: Dictionary mapping tag names to values

    Returns:
        Tuple of (count of updated controls, list of error messages)
    """
    if not os.path.exists(doc_path):
        return 0, [f"Document {doc_path} does not exist"]

    root = read_docx_xml(doc_path)
    if root is None:
        return 0, ["Failed to read document XML"]

    updated_count = 0
    errors = []

    # Find all SDT elements
    sdt_elements = find_elements_by_xpath(root, '//w:sdt')

    for sdt in sdt_elements:
        cc = ContentControl(sdt)
        if cc.tag and cc.tag in data:
            new_value = data[cc.tag]
            if cc.set_text(str(new_value)):
                updated_count += 1
            else:
                errors.append(f"Failed to set value for control '{cc.tag}'")

    # Write changes if any were made
    if updated_count > 0:
        if not write_docx_xml(doc_path, 'word/document.xml', root):
            return 0, ["Failed to write changes to document"]

    return updated_count, errors


def validate_template_structure(doc_path: str) -> Dict[str, Any]:
    """
    Validate the structure of a Docentric template.

    Args:
        doc_path: Path to the .docx file

    Returns:
        Dictionary with validation results
    """
    result = {
        'valid': True,
        'warnings': [],
        'errors': [],
        'statistics': {
            'total_controls': 0,
            'docentric_elements': 0,
            'bound_controls': 0,
            'unbound_controls': 0,
        }
    }

    if not os.path.exists(doc_path):
        result['valid'] = False
        result['errors'].append(f"Document {doc_path} does not exist")
        return result

    controls = get_all_content_controls(doc_path)
    result['statistics']['total_controls'] = len(controls)

    docentric_count = 0
    bound_count = 0

    for cc in controls:
        if is_docentric_element(cc):
            docentric_count += 1

        if cc.data_binding is not None:
            bound_count += 1
        else:
            # Content controls without tags might be problematic
            if not cc.tag and not cc.alias:
                result['warnings'].append(
                    f"Found content control without tag or alias (type: {cc.control_type})"
                )

    result['statistics']['docentric_elements'] = docentric_count
    result['statistics']['bound_controls'] = bound_count
    result['statistics']['unbound_controls'] = len(controls) - bound_count

    # Check for custom XML parts (used by Docentric for data sources)
    custom_xml = get_custom_xml_parts(doc_path)
    if custom_xml:
        result['statistics']['custom_xml_parts'] = len(custom_xml)

    return result
