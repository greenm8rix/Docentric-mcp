"""
Docentric Tools for Word Document Server.

These tools provide functionality for working with Docentric Designer templates,
including reading tagging elements, extracting bindings, updating values,
and filling templates with data.
"""
import os
import json
from typing import List, Optional, Dict, Any

from word_document_server.utils.file_utils import ensure_docx_extension, check_file_writeable
from word_document_server.core.content_controls import (
    get_all_content_controls,
    get_content_controls_as_dict,
    get_content_control_by_tag,
    get_content_control_by_alias,
    update_content_control_value,
    get_content_controls_with_bindings,
    get_all_bindings,
    get_docentric_elements,
    fill_content_controls_from_data,
    validate_template_structure,
)


async def list_content_controls(filename: str) -> str:
    """
    List all content controls (SDT elements) in a Word document.

    Args:
        filename: Path to the Word document

    Returns:
        JSON string with list of content controls
    """
    filename = ensure_docx_extension(filename)

    if not os.path.exists(filename):
        return f"Document {filename} does not exist"

    try:
        controls = get_content_controls_as_dict(filename)

        if not controls:
            return "No content controls found in the document"

        return json.dumps({
            'count': len(controls),
            'content_controls': controls
        }, indent=2)
    except Exception as e:
        return f"Failed to list content controls: {str(e)}"


async def list_docentric_elements(filename: str) -> str:
    """
    List all Docentric tagging elements in a Word document template.

    This tool identifies content controls that appear to be Docentric Designer
    tagging elements (Field, List, Group, If, Image, Var, Context, SubDocument).

    Args:
        filename: Path to the Word document template

    Returns:
        JSON string with list of Docentric elements
    """
    filename = ensure_docx_extension(filename)

    if not os.path.exists(filename):
        return f"Document {filename} does not exist"

    try:
        elements = get_docentric_elements(filename)

        if not elements:
            return "No Docentric tagging elements found in the document. This may not be a Docentric template, or it may use a different tagging convention."

        # Group by type for better readability
        by_type = {}
        for elem in elements:
            dtype = elem.get('docentric_type', 'Unknown')
            if dtype not in by_type:
                by_type[dtype] = []
            by_type[dtype].append(elem)

        return json.dumps({
            'total_count': len(elements),
            'by_type': {k: len(v) for k, v in by_type.items()},
            'elements': elements
        }, indent=2)
    except Exception as e:
        return f"Failed to list Docentric elements: {str(e)}"


async def get_docentric_element_properties(filename: str, tag: str = None, alias: str = None) -> str:
    """
    Get detailed properties of a specific Docentric element.

    Args:
        filename: Path to the Word document template
        tag: The tag name of the element to find (optional)
        alias: The alias/title of the element to find (optional)

    Returns:
        JSON string with element properties
    """
    filename = ensure_docx_extension(filename)

    if not os.path.exists(filename):
        return f"Document {filename} does not exist"

    if not tag and not alias:
        return "Please provide either a tag or alias to search for"

    try:
        element = None
        if tag:
            element = get_content_control_by_tag(filename, tag)
        elif alias:
            element = get_content_control_by_alias(filename, alias)

        if element is None:
            search_term = tag if tag else alias
            return f"No element found with {'tag' if tag else 'alias'} '{search_term}'"

        return json.dumps(element, indent=2)
    except Exception as e:
        return f"Failed to get element properties: {str(e)}"


async def get_docentric_bindings(filename: str) -> str:
    """
    Extract all data binding XPath expressions from a Docentric template.

    This tool lists all content controls that have data bindings, showing
    their XPath expressions that would be used to fill values from a data source.

    Args:
        filename: Path to the Word document template

    Returns:
        JSON string with binding information
    """
    filename = ensure_docx_extension(filename)

    if not os.path.exists(filename):
        return f"Document {filename} does not exist"

    try:
        bindings = get_all_bindings(filename)

        if not bindings:
            return "No data bindings found in the document. This template may use unbound fields."

        return json.dumps({
            'count': len(bindings),
            'bindings': bindings
        }, indent=2)
    except Exception as e:
        return f"Failed to get bindings: {str(e)}"


async def update_docentric_field(filename: str, tag: str, value: str) -> str:
    """
    Update the value of a Docentric Field element by its tag.

    This allows you to programmatically fill in a value for a specific
    field in a Docentric template.

    Args:
        filename: Path to the Word document template
        tag: The tag name of the field to update
        value: The new value to set

    Returns:
        Success or error message
    """
    filename = ensure_docx_extension(filename)

    if not os.path.exists(filename):
        return f"Document {filename} does not exist"

    is_writeable, error_message = check_file_writeable(filename)
    if not is_writeable:
        return f"Cannot modify document: {error_message}"

    try:
        success, message = update_content_control_value(filename, tag, value)
        return message
    except Exception as e:
        return f"Failed to update field: {str(e)}"


async def fill_docentric_template(filename: str, data: dict) -> str:
    """
    Fill multiple fields in a Docentric template with data.

    The data dictionary should map field tags to their values.
    Example: {"CustomerName": "John Doe", "InvoiceDate": "2024-01-15"}

    Args:
        filename: Path to the Word document template
        data: Dictionary mapping field tags to values

    Returns:
        Summary of updated fields
    """
    filename = ensure_docx_extension(filename)

    if not os.path.exists(filename):
        return f"Document {filename} does not exist"

    is_writeable, error_message = check_file_writeable(filename)
    if not is_writeable:
        return f"Cannot modify document: {error_message}"

    if not data or not isinstance(data, dict):
        return "Please provide a dictionary of field tags and values"

    try:
        updated_count, errors = fill_content_controls_from_data(filename, data)

        result = f"Updated {updated_count} field(s) in the template."
        if errors:
            result += f"\nErrors: {'; '.join(errors)}"

        # List which fields were requested but not found
        controls = get_content_controls_as_dict(filename)
        existing_tags = {cc.get('tag') for cc in controls if cc.get('tag')}
        not_found = [tag for tag in data.keys() if tag not in existing_tags]
        if not_found:
            result += f"\nFields not found in template: {', '.join(not_found)}"

        return result
    except Exception as e:
        return f"Failed to fill template: {str(e)}"


async def validate_docentric_template(filename: str) -> str:
    """
    Validate the structure of a Docentric template.

    This tool checks the template for:
    - Total number of content controls
    - Docentric-specific tagging elements
    - Data bindings
    - Potential issues (missing tags/aliases)

    Args:
        filename: Path to the Word document template

    Returns:
        JSON string with validation results
    """
    filename = ensure_docx_extension(filename)

    if not os.path.exists(filename):
        return f"Document {filename} does not exist"

    try:
        result = validate_template_structure(filename)
        return json.dumps(result, indent=2)
    except Exception as e:
        return f"Failed to validate template: {str(e)}"


async def get_bound_controls(filename: str) -> str:
    """
    Get all content controls that have data bindings.

    These are controls that are bound to external data sources and will
    be populated when the template is processed with data.

    Args:
        filename: Path to the Word document template

    Returns:
        JSON string with bound controls
    """
    filename = ensure_docx_extension(filename)

    if not os.path.exists(filename):
        return f"Document {filename} does not exist"

    try:
        controls = get_content_controls_with_bindings(filename)

        if not controls:
            return "No bound content controls found in the document"

        return json.dumps({
            'count': len(controls),
            'bound_controls': controls
        }, indent=2)
    except Exception as e:
        return f"Failed to get bound controls: {str(e)}"


async def extract_template_schema(filename: str) -> str:
    """
    Extract a schema-like representation of all fillable fields in a Docentric template.

    This creates a JSON structure showing all the fields that can be filled,
    which can be used as a guide for preparing data to fill the template.

    Args:
        filename: Path to the Word document template

    Returns:
        JSON string with template schema
    """
    filename = ensure_docx_extension(filename)

    if not os.path.exists(filename):
        return f"Document {filename} does not exist"

    try:
        elements = get_docentric_elements(filename)

        if not elements:
            # Fall back to all content controls
            elements = get_content_controls_as_dict(filename)

        if not elements:
            return "No fillable fields found in the document"

        schema = {
            'template': filename,
            'fields': []
        }

        for elem in elements:
            field_info = {
                'tag': elem.get('tag'),
                'alias': elem.get('alias'),
                'type': elem.get('docentric_type') or elem.get('type'),
                'current_value': elem.get('content'),
            }

            if elem.get('data_binding'):
                field_info['binding'] = elem['data_binding']

            # Only include fields with tags (that can be filled)
            if field_info['tag']:
                schema['fields'].append(field_info)

        # Create a sample data structure
        sample_data = {}
        for field in schema['fields']:
            tag = field['tag']
            sample_data[tag] = f"<{field.get('alias') or tag}>"

        schema['sample_data_structure'] = sample_data

        return json.dumps(schema, indent=2)
    except Exception as e:
        return f"Failed to extract template schema: {str(e)}"
