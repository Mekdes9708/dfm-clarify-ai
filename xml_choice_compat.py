"""Normalize inline *static* XLSForm choices for CommCare's XForm importer.

Some pyxform versions generate secondary internal instances and XForms
<itemset> for select_one lists even when all choices are fixed. CommCare HQ's
form builder may interpret those as lookup-table-backed choices. This module
converts ONLY the app's known `choices_...` internal instances to standard
XForms <item><label>..</label><value>..</value></item> children.

Unknown/dynamic itemsets are deliberately rejected: the app has no support
for paid lookup tables or live choice feeds. This does not handle filtered
choices; they need separate explicit design and testing.
"""
from __future__ import annotations

import re
from xml.etree import ElementTree as ET

XFORMS = "http://www.w3.org/2002/xforms"
XHTML = "http://www.w3.org/1999/xhtml"

for prefix, uri in (
    ("", XFORMS),
    ("h", XHTML),
    ("jr", "http://openrosa.org/javarosa"),
    ("odk", "http://www.opendatakit.org/xforms"),
    ("ev", "http://www.w3.org/2001/xml-events"),
    ("orx", "http://openrosa.org/xforms"),
    ("xsd", "http://www.w3.org/2001/XMLSchema"),
):
    ET.register_namespace(prefix, uri)


def local_name(tag):
    return tag.split("}", 1)[-1] if isinstance(tag, str) else ""


def child_named(parent, name):
    return next((child for child in parent if local_name(child.tag) == name), None)


def text_of(parent, name):
    node = child_named(parent, name)
    return "" if node is None or node.text is None else node.text.strip()


def normalize_static_choices(xml: bytes | str) -> bytes:
    """Replace local `choices_` instance-backed itemsets with fixed XForm items.

    Fail closed on dynamic itemsets, missing lists, malformed labels/codes, or
    any other unrecognized choice representation.
    """
    root = ET.fromstring(xml)
    model = next((e for e in root.iter() if local_name(e.tag) == "model"), None)
    if model is None:
        raise ValueError("XML is missing its XForms model.")

    instances = {
        inst.get("id"): inst
        for inst in list(model)
        if local_name(inst.tag) == "instance" and inst.get("id")
    }
    converted_ids = set()
    match_path = re.compile(r"^\s*instance\(['\"]([^'\"]+)['\"]\)/root/item\s*$")

    for select in root.iter():
        if local_name(select.tag) not in ("select", "select1"):
            continue
        for index, selection in list(enumerate(list(select))):
            if local_name(selection.tag) != "itemset":
                continue
            nodeset = selection.get("nodeset", "")
            match = match_path.fullmatch(nodeset)
            if not match:
                raise ValueError(f"Unsupported dynamic choice path: {nodeset!r}")
            instance_id = match.group(1)
            if not instance_id.startswith("choices_"):
                raise ValueError(f"Unrecognized lookup-backed choice set: {instance_id!r}")
            instance = instances.get(instance_id)
            if instance is None:
                raise ValueError(f"Fixed-choice instance not found: {instance_id!r}")
            data_root = child_named(instance, "root")
            if data_root is None:
                raise ValueError(f"Fixed-choice instance is missing its root: {instance_id!r}")
            if any(local_name(ch.tag) not in ("label", "value") for ch in selection):
                raise ValueError(f"Unexpected itemset structure in {instance_id!r}")
            item_nodes = [n for n in data_root if local_name(n.tag) == "item"]
            if len(item_nodes) < 2:
                raise ValueError(f"Expected at least two choices in {instance_id!r}")
            emitted = []
            names = set()
            for node in item_nodes:
                name, label = text_of(node, "name"), text_of(node, "label")
                if not name or not label or name in names:
                    raise ValueError(f"Missing or duplicated value/label in {instance_id!r}")
                names.add(name)
                item = ET.Element(f"{{{XFORMS}}}item")
                ET.SubElement(item, f"{{{XFORMS}}}label").text = label
                ET.SubElement(item, f"{{{XFORMS}}}value").text = name
                emitted.append(item)
            select.remove(selection)
            for offset, node in enumerate(emitted):
                select.insert(index + offset, node)
            if emitted:
                emitted[-1].tail = selection.tail
            converted_ids.add(instance_id)

    # Any itemset left means the form relies on dynamic choices we do not
    # support. Better to block rather than silently ship paid-plan dependencies.
    for element in root.iter():
        if local_name(element.tag) == "itemset":
            raise ValueError("Dynamic choice list remains after normalization.")

    for instance_id in converted_ids:
        model.remove(instances[instance_id])

    return ET.tostring(root, encoding="utf-8", xml_declaration=True)
