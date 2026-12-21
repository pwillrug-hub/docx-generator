import io
import os
import re
import traceback
from docxtpl import DocxTemplate
from docx import Document
from flask import Flask, jsonify, request, send_file

app = Flask(__name__)


def clean_val(val):
  """Bereinigt Werte, damit Steuerzeichen und kaputte Umbrüche Word/XML nicht beschädigen."""
  if val is None:
    return ''
  val_str = str(val).replace('\r\n', '\n').replace('\r', '\n')
  val_str = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', val_str)
  return val_str


def norm_key(key):
  """Normalisiert Schlüsselnamen (ignoriert Rand- und doppelte Leerzeichen)."""
  return re.sub(r'\s+', ' ', str(key).strip())


def pick_field(data, *candidates):
  """Sucht den ersten nicht-leeren Wert aus den Kandidaten."""
  if not isinstance(data, dict):
    return ''
  normalized = {norm_key(k): v for k, v in data.items()}
  for key in candidates:
    val = normalized.get(norm_key(key))
    if val is not None and str(val).strip() != '':
      return clean_val(val)
  return ''


def iter_all_paragraphs(container):
  for p in container.paragraphs:
    yield p
  for t in container.tables:
    for row in t.rows:
      for cell in row.cells:
        for p in iter_all_paragraphs(cell):
          yield p


@app.route('/', methods=['GET'])
def index():
  return 'DOCX Generator is running. Use POST /generate with JSON data.'


@app.route('/generate', methods=['POST'])
def generate():
  try:
    incoming = request.get_json(silent=True)
    if isinstance(incoming, list) and len(incoming) > 0:
      incoming = incoming[0]
    if isinstance(incoming, dict) and isinstance(incoming.get('body'), dict):
      data = incoming['body']
    elif isinstance(incoming, dict):
      data = incoming
    elif request.form:
      data = request.form.to_dict()
    else:
      data = {}

    template_path = 'vorlage.docx'
    if not os.path.exists(template_path):
      return jsonify({'error': f'Template {template_path} not found'}), 500

    pool_raw = pick_field(data, 'Poolbetreuung:', 'Poolbetreuung').strip().lower()

    context = {
        # Stammdaten
        'NameTHA': pick_field(
            data,
            'Trage bitte deinen Namen ein',
            'Name der Teilhabeassistenz',
        ),
        'Datum': pick_field(
            data,
            'ERstellungsdatum des Berichts',
            'Erstellungsdatum des Berichts',
            'Datum',
            'Datum der Berichterstellung',
        ),
        'TL': pick_field(
            data,
            'Deine Teamleitung ist:',
            'Name der Teamleitung',
        ),
        'datum_start': pick_field(data, 'Berichtszeitraum von'),
        'Datum_ende': pick_field(data, 'Berichtszeitraum bis'),
        'BerichtZeit': pick_field(
            data,
            (
                'Angaben des Zuständigkeitszeitraums (nur bei Einsatz mehrerer'
                ' THA’s innerhalb eines Berichtszeitraums) von… bis…:'
            ),
            'Berichtszeitraum',
        ),
        'StartMa': pick_field(data, 'Beginn der Maßnahme'),
        'std': pick_field(
            data,
            'Bewilligter Stundenumfang der Teilhabeassistenz:',
            'Bewilligter Stundenumfang',
        ),
        # Poolbetreuung (Checkboxen)
        'Pool_ja': '☑' if pool_raw == 'ja' else '☐',
        'Pool_nein': '☑' if pool_raw == 'nein' else '☐',
        # Betreuungszeiten
        'Mo': pick_field(data, 'Montag', 'Betreuungsstunden Montag'),
        'Di': pick_field(data, 'Dienstag', 'Betreuungsstunden Dienstag'),
        'Mi': pick_field(data, 'Mittwoch', 'Betreuungsstunden Mittwoch'),
        'Do': pick_field(data, 'Donnerstag', 'Betreuungsstunden Donnerstag'),
        'Fr': pick_field(data, 'Freitag', 'Betreuungsstunden Freitag'),
        # Personalien
        'NameKi': pick_field(
            data,
            'Name, Vorname:',
            'Name, Vorname des Kindes',
        ),
        'Kl': pick_field(data, 'Klassenstufe:', 'Klassenstufe'),
        'SJ': pick_field(data, 'Schulbesuchsjahr:', 'Schulbesuchsjahr'),
        'NameS': pick_field(data, 'Name der Schule:', 'Name der Schule'),
        'NameKl': pick_field(data, 'Name der Lehrkraft:', 'Name der Lehrkraft'),
        'PoolQ': pick_field(
            data,
            (
                'Gibt es bereits eine Schülerin/ einen Schüler mit einer'
                ' Teilhabeassistenz in der Klasse (auch anderer Kostenträger),'
                ' wie ist der Stundenumfang? Ist eine Poollösung möglich?'
            ),
            'Poollösung möglich / andere Kostenträger',
        ),
        # Freitextblöcke 4 & 5
        '4': pick_field(
            data,
            (
                'Ereignisse (besondere Vorkommnisse, Auffälligkeiten,'
                ' Ausfallzeiten, Praktika etc.) der Schülerin / des Schülers im'
                ' Berichtszeitraum'
            ),
            'Ereignisse / Vorkommnisse',
        ),
        '5': pick_field(
            data,
            'Entwicklung, Fortschritte, Unterstützungsbedarf',
            'Entwicklung / Fortschritte / Unterstützungsbedarf (allg.)',
        ),
        # Bereich A - Lernen
        'aa': pick_field(
            data,
            'a) Entwicklung (Fortschritte, ggf. Rückschritte) (a):',
            'Lernbereich - Entwicklung',
        ),
        'ab': pick_field(
            data,
            'b) aktueller (noch vorhandener) Unterstützungsbedarf (a):',
            'Lernbereich - Unterstützungsbedarf',
        ),
        'ac': pick_field(
            data,
            'c) Vorschläge zur Verbesserung/ Optimierung (a):',
            'Lernbereich - Verbesserungsvorschläge',
        ),
        # Bereich B - Sozial-emotional
        'ba': pick_field(
            data,
            'a) Entwicklung (Fortschritte, ggf. Rückschritte) (b):',
            'Sozial-emotional - Entwicklung',
        ),
        'bb': pick_field(
            data,
            'b) aktueller (noch vorhandener) Unterstützungsbedarf (b):',
            'Sozial-emotional - Unterstützungsbedarf',
        ),
        'bc': pick_field(
            data,
            'c) Vorschläge zur Verbesserung/ Optimierung (b) :',
            'Sozial-emotional - Verbesserungsvorschläge',
        ),
        # Bereich C - Kommunikation
        'ca': pick_field(
            data,
            'a) Entwicklung (Fortschritte, ggf. Rückschritte) (c) :',
            'Kommunikation - Entwicklung',
        ),
        'cb': pick_field(
            data,
            'b) aktueller (noch vorhandener) Unterstützungsbedarf (c):',
            'Kommunikation - Unterstützungsbedarf',
        ),
        'cc': pick_field(
            data,
            'c) Vorschläge zur Verbesserung/ Optimierung (c):',
            'Kommunikation - Verbesserungsvorschläge',
        ),
        # Bereich D - Motorik
        'da': pick_field(
            data,
            'a) Entwicklung (Fortschritte, ggf. Rückschritte) (d):',
            'Motorik - Entwicklung',
        ),
        'db': pick_field(
            data,
            'b) aktueller (noch vorhandener) Unterstützungsbedarf (d):',
            'Motorik - Unterstützungsbedarf',
        ),
        'dc': pick_field(
            data,
            'c) Vorschläge zur Verbesserung/ Optimierung (d):',
            'Motorik - Verbesserungsvorschläge',
        ),
        # Bereich E - Lebenspraxis
        'ea': pick_field(
            data,
            'a) Entwicklung (Fortschritte, ggf. Rückschritte) (e):',
            'Lebenspraxis - Entwicklung',
        ),
        'eb': pick_field(
            data,
            'b) aktueller (noch vorhandener) Unterstützungsbedarf (e):',
            'Lebenspraxis - Unterstützungsbedarf',
        ),
        'ec': pick_field(
            data,
            'c) Vorschläge zur Verbesserung/ Optimierung (e):',
            'Lebenspraxis - Verbesserungsvorschläge',
        ),
        # Abschluss 6 & 7
        '6': pick_field(
            data,
            (
                'Wie gestaltet sich die Zusammenarbeit zwischen den Beteiligten'
                ' (Schüler/in, Lehrkraft, Eltern)'
            ),
            'Zusammenarbeit Beteiligte',
        ),
        '7': pick_field(
            data,
            (
                'Was könnte perspektivisch zur Beendigung der Maßnahme oder'
                ' Stundenreduzierung führen?'
            ),
            'Perspektive / Beendigung / Stundenreduzierung',
        ),
    }

    print(
        'DEBUG 4-7:',
        repr(context['4'][:60]),
        repr(context['5'][:60]),
        repr(context['6'][:60]),
        repr(context['7'][:60]),
    )

    doc = DocxTemplate(template_path)
    doc.render(context)

    out = io.BytesIO()
    doc.save(out)
    out.seek(0)

    # Nachbesserung direkt im fertigen DOCX-Stream
    check_doc = Document(io.BytesIO(out.getvalue()))
    paras = list(iter_all_paragraphs(check_doc))

    placeholders = {
        '{{4}}': context['4'],
        '{{5}}': context['5'],
        '{{6}}': context['6'],
        '{{7}}': context['7'],
    }
    prefixes = (
        ('4.', '4', context['4']),
        ('5.', '5', context['5']),
        ('6.', '6', context['6']),
        ('7.', '7', context['7']),
    )

    changed = False
    active_digit = None
    saw_text_in_block = False

    for i, p in enumerate(paras):
      txt = p.text.strip()

      for ph, val in placeholders.items():
        if ph in p.text and val:
          p.text = p.text.replace(ph, val)
          changed = True

      matched_prefix = next(
          (digit for prefix, digit, _ in prefixes if txt.startswith(prefix)),
          None,
      )
      if matched_prefix:
        active_digit = matched_prefix
        saw_text_in_block = False
        continue

      if active_digit:
        if txt == active_digit and saw_text_in_block:
          print(f'CLEANUP REMOVE stray digit {active_digit!r}')
          parent = p._element.getparent()
          if parent is not None:
            parent.remove(p._element)
            changed = True
          active_digit = None
          continue

        if txt and txt != active_digit:
          saw_text_in_block = True

    if changed:
      out = io.BytesIO()
      check_doc.save(out)
      out.seek(0)

    return send_file(
        out,
        mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        as_attachment=True,
        download_name='Bericht.docx',
    )

  except Exception as e:
    return jsonify({'error': str(e), 'traceback': traceback.format_exc()}), 500


if __name__ == '__main__':
  port = int(os.environ.get('PORT', 10000))
  app.run(host='0.0.0.0', port=port)
