"""
VBA and VBE Constants
======================
Shared constants and regex patterns used across the xlvbatools.vba packages.
"""

import re

# VBA component type constants (from VBE type enum)
TYPE_STD_MODULE = 1
TYPE_CLASS_MODULE = 2
TYPE_USERFORM = 3
TYPE_ACTIVEX_DESIGNER = 11
TYPE_DOCUMENT = 100

# Canonical mapping of component type details
VB_COMP_TYPES = {
    TYPE_STD_MODULE: {"name": "standard_module", "dir": "modules", "ext": ".bas"},
    TYPE_CLASS_MODULE: {"name": "class_module", "dir": "classes", "ext": ".cls"},
    TYPE_USERFORM: {"name": "userform", "dir": "forms", "ext": ".frm"},
    TYPE_ACTIVEX_DESIGNER: {"name": "activex_designer", "dir": "designers", "ext": ".dsr"},
    TYPE_DOCUMENT: {"name": "document_module", "dir": "sheets", "ext": ".bas"},
}

# VBE does not expose exported Attribute statements through CodeModule.Lines.
VBE_ATTRIBUTE_RE = re.compile(r"^\s*Attribute\s+\w+(?:\.\w+)*\s*=", re.IGNORECASE)


def designer_preamble_length(lines: list[str]) -> int:
    """Count leading exported designer lines without consuming executable VBA."""
    first_content = next(
        (index for index, line in enumerate(lines) if line.strip()), None
    )
    if first_content is None or not re.match(
        r"^VERSION\s+\d", lines[first_content].strip(), re.IGNORECASE
    ):
        return 0

    end = first_content
    designer_depth = 0
    for index in range(first_content, len(lines)):
        stripped = lines[index].strip()
        lowered = stripped.lower()

        is_designer_start = bool(re.match(r"^begin(?:property)?\b", stripped, re.IGNORECASE))
        is_designer_end = bool(re.match(r"^end(?:property)?$", stripped, re.IGNORECASE))
        if designer_depth:
            if is_designer_start:
                designer_depth += 1
            elif is_designer_end:
                designer_depth -= 1
        elif is_designer_start:
            designer_depth = 1
        elif (
            index == first_content
            or not stripped
            or lowered.startswith("object =")
            or lowered.startswith("attribute vb_")
        ):
            pass
        else:
            break

        end = index + 1
    return end
