"""Ensure XForm built-in translations are present for CommCare/JavaRosa.

Important: CommCare may attempt to fetch a localized validation/UI message from
FormDef.getLocalizer(). Forms using only inline <label> tags can have a null
localizer. We synthesize an English <itext> translation to ensure the localizer
exists. This routine is safe for ordinary static text, but it is not meant to
translate forms in other languages; callers must review localized content.
"""
from __future__ import annotations
from xml.etree import ElementTree as ET
import re

XFORMS = "http://www.w3.org/2002/xforms"
XHTML = "http://www.w3.org/1999/xhtml"
JR = "http://openrosa.org/javarosa"
for prefix, uri in (("", XFORMS), ("h", XHTML), ("jr", JR),
                    ("odk", "http://www.opendatakit.org/xforms"),
                    ("ev", "http://www.w3.org/2001/xml-events"),
                    ("orx", "http://openrosa.org/xforms"),
                    ("xsd", "http://www.w3.org/2001/XMLSchema")):
    ET.register_namespace(prefix, uri)


def name(elem):
    return elem.tag.split("}", 1)[-1] if isinstance(elem.tag, str) else ""


def ensure_form_localizer(xml: bytes | str) -> bytes:
    """Create a default en localizer and convert body literal text to itext.

    A form with existing translations is preserved (we add English only if it
    doesn't have any). If an untranslated form has complex nested markup inside
    labels/hints, reject it rather than silently losing user-visible text.
    """
    root = ET.fromstring(xml)
    model = next((node for node in root.iter() if name(node) == "model"), None)
    body = next((node for node in root if name(node) == "body"), None)
    if model is None or body is None:
        raise ValueError("An XForms model and HTML body are required")

    itext = next((node for node in model if name(node) == "itext"), None)
    if itext is None:
        itext = ET.Element(f"{{{XFORMS}}}itext")
        # After data instances but before bind declarations.
        insert_at = next((i for i, child in enumerate(model) if name(child) == "bind"), len(model))
        model.insert(insert_at, itext)
    translations = [node for node in itext if name(node) == "translation"]
    if translations:
        default = next((node for node in translations if node.get("default") is not None), translations[0])
        # Existing language information may be intentional; preserve it.
    else:
        default = ET.SubElement(itext, f"{{{XFORMS}}}translation", {"lang": "en", "default": "true()"})

    existing = {node.get('id') for tr in translations + [default] for node in tr if name(node)=='text'}
    idx = 0
    for element in body.iter():
        if name(element) not in ('label', 'hint'):
            continue
        if element.get('ref'):
            continue
        literal = element.text or ''
        if not literal.strip():
            # An empty label is not a meaningful translation.
            continue
        if list(element):
            raise ValueError('Complex content inside label/hint needs manual localization')
        idx += 1
        key = f'dfm_auto_{idx:04d}'
        while key in existing:
            idx += 1
            key = f'dfm_auto_{idx:04d}'
        existing.add(key)
        text_node = ET.SubElement(default, f"{{{XFORMS}}}text", {'id':key})
        ET.SubElement(text_node, f"{{{XFORMS}}}value").text = literal
        element.text = None
        element.set('ref', f"jr:itext('{key}')")

    for bind in model:
        if name(bind) == 'bind' and bind.get('constraint') and f"{{{JR}}}constraintMsg" not in bind.attrib:
            bind.set(f"{{{JR}}}constraintMsg", 'Please check this answer.')

    return ET.tostring(root, encoding='utf-8', xml_declaration=True)
