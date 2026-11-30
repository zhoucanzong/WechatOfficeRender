"""SVG elements used by the layout engine."""
from xml.etree import ElementTree as ET


def element(parent, tag, **attrs):
    return ET.SubElement(parent, tag, {k.replace('_', '-'): str(v) for k, v in attrs.items()})


def page_svg(width, height):
    root = ET.Element('svg', xmlns='http://www.w3.org/2000/svg', viewBox=f'0 0 {width} {height}',
                      width=str(width), height=str(height))
    element(root, 'rect', width='100%', height='100%', fill='white')
    return root


def text_node(parent, char, x, y, family, size, color, bold=False, italic=False):
    if not char.isprintable() and char != ' ':
        return
    node = element(parent, 'text', x=f'{x:.4f}', y=f'{y:.4f}', fill=color,
                   font_family=family, font_size=f'{size:.4f}',
                   font_weight='bold' if bold else 'normal', font_style='italic' if italic else 'normal')
    node.text = char


def save_svg(root, dest):
    ET.ElementTree(root).write(dest, encoding='utf-8', xml_declaration=True)
