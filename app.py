import io
import os
import re
import traceback
from docxtpl import DocxTemplate
from flask import Flask, jsonify, request, send_file

app = Flask(__name__)


def clean_val(val):
  """Bereinigt Werte, damit Steuerzeichen und kaputte Umbrüche Word/XML nicht beschädigen."""
  if val is None:
    return ''
  val_str = str(val).replace('\r\n', '\n').replace('\r', '\n')
  val_str = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', val_str)
  return val_str


def pick_field(data, *candidates):
  """Sucht den ersten nicht-leeren Wert aus den Kandidaten (ignoriert Rand-Leerzeichen)."""
  if not isinstance(data, dict):
    return ''
  normalized = {str(k).strip(): v for k, v in data.items()}
  for key in candidates:
    val = normalized.get(str(key).strip())
    if val is not None and str(val).strip() != '':
      return clean_val(val)
  return ''


@app.route('/', methods=['GET'])
def index():
  return 'DOCX Generator is running. Use POST /generate with JSON data.'


@app.route('/generate', methods=['POST'])
def generate():
  try:
    incoming = request.get_json(silent=True)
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
            'NameTHA',
        ),
        'Datum': pick_field(
            data,
            'Datum',
            'Datum der Berichterstellung',
            'Datum',
        ),
        'TL': pick_field(
            data,
            'Deine Teamleitung ist:',
            'Name der Teamleitung',
            'TL',
        ),
        'datum_start': pick_field(data, 'Berichtszeitraum von', 'datum_start'),
        'Datum_ende': pick_field(data, 'Berichtszeitraum bis', 'Datum_ende'),
        'BerichtZeit': pick_field(
            data,
            (
                'Angaben des Zuständigkeitszeitraums (nur bei Einsatz mehrerer'
                ' THA’s innerhalb eines Berichtszeitraums) von… bis…:'
            ),
            'Berichtszeitraum',
            'BerichtZeit',
        ),
        'StartMa': pick_field(data, 'Beginn der Maßnahme', 'StartMa'),
        'std': pick_field(
            data,
            'Bewilligter Stundenumfang der Teilhabeassistenz:',
            'Bewilligter Stundenumfang',
            'std',
        ),
        # Poolbetreuung (Checkboxen)
        'Pool_ja': '☑' if pool_raw == 'ja' else '☐',
        'Pool_nein': '☑' if pool_raw == 'nein' else '☐',
        # Betreuungszeiten
        'Mo': pick_field(data, 'Montag', 'Betreuungsstunden Montag', 'Mo'),
        'Di': pick_field(data, 'Dienstag', 'Betreuungsstunden Dienstag', 'Di'),
        'Mi': pick_field(data, 'Mittwoch', 'Betreuungsstunden Mittwoch', 'Mi'),
        'Do': pick_field(
            data, 'Donnerstag', 'Betreuungsstunden Donnerstag', 'Do'
        ),
        'Fr': pick_field(data, 'Freitag', 'Betreuungsstunden Freitag', 'Fr'),
        # Personalien
        'NameKi': pick_field(
            data,
            'Name, Vorname:',
            'Name, Vorname des Kindes',
            'NameKi',
        ),
        'Kl': pick_field(data, 'Klassenstufe:', 'Klassenstufe', 'Kl'),
        'SJ': pick_field(
            data, 'Schulbesuchsjahr:', 'Schulbesuchsjahr', 'SJ'
        ),
        'NameS': pick_field(
            data, 'Name der Schule:', 'Name der Schule', 'NameS'
        ),
        'NameKl': pick_field(
            data, 'Name der Lehrkraft:', 'Name der Lehrkraft', 'NameKl'
        ),
        'PoolQ': pick_field(
            data,
            (
                'Gibt es bereits eine Schülerin/ einen Schüler mit einer'
                ' Teilhabeassistenz in der Klasse (auch anderer Kostenträger),'
                ' wie ist der Stundenumfang? Ist eine Poollösung möglich?'
            ),
            'Poollösung möglich / andere Kostenträger',
            'PoolQ',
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
            '4',
        ),
        '5': pick_field(
            data,
            'Entwicklung, Fortschritte, Unterstützungsbedarf',
            (
                'Entwicklung / Fortschritte / Unterstützungsbedarf (allg.)'
            ),
            '5',
        ),
        # Bereich A - Lernen
        'aa': pick_field(
            data,
            'a) Entwicklung (Fortschritte, ggf. Rückschritte) (a):',
            'Lernbereich - Entwicklung',
            'aa',
        ),
        'ab': pick_field(
            data,
            'b) aktueller (noch vorhandener) Unterstützungsbedarf (a):',
            'Lernbereich - Unterstützungsbedarf',
            'ab',
        ),
        'ac': pick_field(
            data,
            'c) Vorschläge zur Verbesserung/ Optimierung (a):',
            'Lernbereich - Verbesserungsvorschläge',
            'ac',
        ),
        # Bereich B - Sozial-emotional
        'ba': pick_field(
            data,
            'a) Entwicklung (Fortschritte, ggf. Rückschritte) (b):',
            'Sozial-emotional - Entwicklung',
            'ba',
        ),
        'bb': pick_field(
            data,
            'b) aktueller (noch vorhandener) Unterstützungsbedarf (b):',
            'Sozial-emotional - Unterstützungsbedarf',
            'bb',
        ),
        'bc': pick_field(
            data,
            'c) Vorschläge zur Verbesserung/ Optimierung (b) :',
            'Sozial-emotional - Verbesserungsvorschläge',
            'bc',
        ),
        # Bereich C - Kommunikation
        'ca': pick_field(
            data,
            'a) Entwicklung (Fortschritte, ggf. Rückschritte) (c) :',
            'Kommunikation - Entwicklung',
            'ca',
        ),
        'cb': pick_field(
            data,
            'b) aktueller (noch vorhandener) Unterstützungsbedarf (c):',
            'Kommunikation - Unterstützungsbedarf',
            'cb',
        ),
        'cc': pick_field(
            data,
            'c) Vorschläge zur Verbesserung/ Optimierung (c):',
            'Kommunikation - Verbesserungsvorschläge',
            'cc',
        ),
        # Bereich D - Motorik
        'da': pick_field(
            data,
            'a) Entwicklung (Fortschritte, ggf. Rückschritte) (d):',
            'Motorik - Entwicklung',
            'da',
        ),
        'db': pick_field(
            data,
            'b) aktueller (noch vorhandener) Unterstützungsbedarf (d):',
            'Motorik - Unterstützungsbedarf',
            'db',
        ),
        'dc': pick_field(
            data,
            'c) Vorschläge zur Verbesserung/ Optimierung (d):',
            'Motorik - Verbesserungsvorschläge',
            'dc',
        ),
        # Bereich E - Lebenspraxis
        'ea': pick_field(
            data,
            'a) Entwicklung (Fortschritte, ggf. Rückschritte) (e):',
            'Lebenspraxis - Entwicklung',
            'ea',
        ),
        'eb': pick_field(
            data,
            'b) aktueller (noch vorhandener) Unterstützungsbedarf (e):',
            'Lebenspraxis - Unterstützungsbedarf',
            'eb',
        ),
        'ec': pick_field(
            data,
            'c) Vorschläge zur Verbesserung/ Optimierung (e):',
            'Lebenspraxis - Verbesserungsvorschläge',
            'ec',
        ),
        # Abschluss 6 & 7
        '6': pick_field(
            data,
            (
                'Wie gestaltet sich die Zusammenarbeit zwischen den Beteiligten'
                ' (Schüler/in, Lehrkraft, Eltern)'
            ),
            'Zusammenarbeit Beteiligte',
            '6',
        ),
        '7': pick_field(
            data,
            (
                'Was könnte perspektivisch zur Beendigung der Maßnahme oder'
                ' Stundenreduzierung führen?'
            ),
            'Perspektive / Beendigung / Stundenreduzierung',
            '7',
        ),
    }

    doc = DocxTemplate(template_path)
    doc.render(context)

    out = io.BytesIO()
    doc.save(out)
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
