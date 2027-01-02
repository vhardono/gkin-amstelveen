"""Editable bulletin settings: Jaarthema and Vakantieplanning predikanten.

Stored as JSON on the persistent volume (/data on Fly.io) so edits
from the mededelingen editor survive deploys. When no settings file
exists yet, defaults are parsed from the Word template, and the
generator keeps the template as-is until Vega saves something.
"""

import copy
import json
import os
import re

from docx import Document


def settings_path():
    env = os.getenv('BULLETIN_SETTINGS_PATH')
    if env:
        return env
    if os.path.isdir('/data'):
        return '/data/bulletin_settings.json'
    return os.path.join(os.path.dirname(os.path.abspath(__file__)),
                        'instance', 'bulletin_settings.json')


def _template_path():
    try:
        from config import Config
        path = os.path.join(Config.TEMPLATE_DIR, 'mededelingen_template.docx')
        if os.path.exists(path):
            return path
    except Exception:
        pass
    return os.path.join(os.path.dirname(os.path.abspath(__file__)),
                        'doc_templates', 'mededelingen_template.docx')


def _find_jaarthema(doc):
    """Return (heading_para, [nl_para, id_para]) or (None, [])."""
    paras = doc.paragraphs
    for i, p in enumerate(paras):
        if 'jaarthema' in p.text.lower():
            following = [q for q in paras[i + 1:] if q.text.strip()][:2]
            return p, following
    return None, []


def _find_vakantie(doc):
    """Return (heading_para, table) for Vakantieplanning predikanten."""
    heading = None
    for p in doc.paragraphs:
        if 'vakantieplanning' in p.text.lower():
            heading = p
            break
    table = None
    for t in doc.tables:
        if t.rows and all(c.text.strip().lower().startswith('ds.')
                          for c in t.rows[0].cells if c.text.strip()):
            table = t
            break
    return heading, table


def defaults_from_template(template_path=None):
    doc = Document(template_path or _template_path())
    settings = {
        'jaarthema': {'year': '', 'nl': '', 'id': ''},
        'vakantieplanning': {'year': '', 'predikanten': []},
    }
    heading, lines = _find_jaarthema(doc)
    if heading is not None:
        m = re.search(r'20\d\d', heading.text)
        # Generator auto-rewrites the Jaarthema year to the current
        # year, so show that as the default instead of the template's.
        from datetime import datetime
        template_year = int(m.group(0)) if m else 0
        settings['jaarthema']['year'] = str(max(template_year, datetime.now().year))
        if len(lines) > 0:
            settings['jaarthema']['nl'] = lines[0].text.strip().strip('“”"').rstrip('/').strip()
        if len(lines) > 1:
            settings['jaarthema']['id'] = lines[1].text.strip().strip('“”"').strip()
    v_heading, table = _find_vakantie(doc)
    if v_heading is not None:
        m = re.search(r'20\d\d', v_heading.text)
        settings['vakantieplanning']['year'] = m.group(0) if m else ''
    if table is not None:
        for col in range(len(table.columns)):
            name = table.rows[0].cells[col].text.strip()
            periods = [table.rows[r].cells[col].text.strip()
                       for r in range(1, len(table.rows))]
            settings['vakantieplanning']['predikanten'].append(
                {'name': name, 'periods': periods})
    return settings


def load_settings():
    path = settings_path()
    if os.path.exists(path):
        try:
            with open(path, 'r', encoding='utf-8') as f:
                data = json.load(f)
            if isinstance(data, dict) and 'jaarthema' in data:
                return data, True
        except Exception as e:
            print(f'[BulletinSettings] Could not read {path}: {e}')
    return defaults_from_template(), False


def save_settings(data):
    """Validate and persist settings from the editor. Returns cleaned dict."""
    jaarthema = data.get('jaarthema') or {}
    vakantie = data.get('vakantieplanning') or {}
    predikanten = []
    for p in vakantie.get('predikanten') or []:
        name = str(p.get('name', '')).strip()
        if not name:
            continue
        if p.get('dates') is not None:
            # Single-field editing: split comma-separated dates into
            # 3 balanced rows for the Word table layout.
            items = [x.strip() for x in str(p.get('dates')).split(',') if x.strip()]
            periods = ['', '', '']
            if items:
                per_row = -(-len(items) // 3)
                for r in range(3):
                    periods[r] = ', '.join(items[r * per_row:(r + 1) * per_row])
        else:
            periods = [str(x).strip() for x in (p.get('periods') or [])][:3]
            while len(periods) < 3:
                periods.append('')
        predikanten.append({'name': name, 'periods': periods})
    if not predikanten:
        raise ValueError('Minimaal één predikant is verplicht.')
    cleaned = {
        'jaarthema': {
            'year': str(jaarthema.get('year', '')).strip(),
            'nl': str(jaarthema.get('nl', '')).strip(),
            'id': str(jaarthema.get('id', '')).strip(),
        },
        'vakantieplanning': {
            'year': str(vakantie.get('year', '')).strip(),
            'predikanten': predikanten,
        },
    }
    path = settings_path()
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(cleaned, f, ensure_ascii=False, indent=2)
    return cleaned


def _set_paragraph_text(paragraph, text):
    if paragraph.runs:
        paragraph.runs[0].text = text
        for run in paragraph.runs[1:]:
            run.text = ''
    else:
        paragraph.add_run(text)


def _set_cell_text(cell, text):
    if cell.paragraphs:
        _set_paragraph_text(cell.paragraphs[0], text)
        for p in cell.paragraphs[1:]:
            _set_paragraph_text(p, '')
    else:
        cell.text = text


def _resize_table_columns(table, wanted):
    """Add/remove table columns, copying cell formatting from the last column."""
    tbl = table._tbl
    grid = tbl.tblGrid
    while len(table.columns) < wanted:
        # grid column
        grid.append(copy.deepcopy(grid.gridCol_lst[-1]))
        for row in table.rows:
            row._tr.append(copy.deepcopy(row.cells[-1]._tc))
    while len(table.columns) > wanted and len(table.columns) > 1:
        grid.remove(grid.gridCol_lst[-1])
        for row in table.rows:
            row._tr.remove(row.cells[-1]._tc)


def apply_settings(doc, settings):
    """Apply Jaarthema + Vakantieplanning settings to a bulletin doc."""
    jaarthema = settings.get('jaarthema') or {}
    heading, lines = _find_jaarthema(doc)
    if heading is not None and jaarthema.get('year'):
        _set_paragraph_text(heading, f"Jaarthema GKIN {jaarthema['year']}:")
    if len(lines) > 0 and jaarthema.get('nl'):
        _set_paragraph_text(lines[0], f"“{jaarthema['nl']}/")
    if len(lines) > 1 and jaarthema.get('id'):
        _set_paragraph_text(lines[1], f"{jaarthema['id']}”")

    vakantie = settings.get('vakantieplanning') or {}
    predikanten = vakantie.get('predikanten') or []
    v_heading, table = _find_vakantie(doc)
    if v_heading is not None and vakantie.get('year'):
        _set_paragraph_text(
            v_heading, f"Vakantieplanning predikanten {vakantie['year']}")
    if table is not None and predikanten:
        _resize_table_columns(table, len(predikanten))
        for col, predikant in enumerate(predikanten):
            _set_cell_text(table.rows[0].cells[col], predikant.get('name', ''))
            periods = predikant.get('periods') or []
            for r in range(1, len(table.rows)):
                text = periods[r - 1] if r - 1 < len(periods) else ''
                _set_cell_text(table.rows[r].cells[col], text)
    return doc
