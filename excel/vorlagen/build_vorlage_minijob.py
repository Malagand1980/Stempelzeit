"""Baut die LEERE Minijob-Vorlage zum Weitergeben (ohne Namen, Firma, Logo und Einträge).

Aufruf: python build_vorlage_minijob.py "Minijob Zeiterfassung (Vorlage).xlsx"
Monate Januar 2026 bis Dezember 2027. Stundenlohn und Minijob-Grenze sind NICHT vorbelegt:
jeder trägt im ersten Monat seine eigenen Werte ein, alle späteren Monate übernehmen sie.
"""
import sys, re, datetime as dt
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image as XLImage

ARGS = [a for a in sys.argv[1:] if not a.startswith('--')]
OUT = ARGS[0]
GOOGLE = '--google' in sys.argv   # Variante für Google Sheets (Import per Apps Script statt VBA-Makro)
APP = '--app' in sys.argv   # Variante für app/ (die App legt die Google-Tabelle selbst an und füllt sie)
FIRMA = None   # trägt jeder selbst auf dem Blatt „Info“ ein
LOGO = None
if LOGO:
    from PIL import Image as _P
    LOGO_W, LOGO_H = _P.open(LOGO).size

MN = ['Januar','Februar','März','April','Mai','Juni','Juli','August','September','Oktober','November','Dezember']
FIRST, LAST = 8, 47
NAVY = '273645'; STRIPE = 'EEF1F5'; F = 'Calibri'
def font(sz=11, b=False, col='000000', i=False): return Font(name=F, size=sz, bold=b, color=col, italic=i)
BLUE = '0000FF'; GREEN = '00B050'; CARRY = '008000'
thin = Side(style='thin', color='C9CED6')
box = Border(left=thin, right=thin, top=thin, bottom=thin)
EUR = '#,##0.00 "€";[Red]-#,##0.00 "€"'
EUR0 = '#,##0.00 "€";[Red]-#,##0.00 "€";""'
HRS = '#,##0.00;[Red]-#,##0.00'
HRS0 = '#,##0.00;[Red]-#,##0.00;""'

# ---------------------------------------------------------------- Monate
months = []
for y in (2026, 2027):
    for mo in range(1, 13):
        months.append(dict(date=dt.datetime(y, mo, 1), name=f'{MN[mo-1]} {y}', lohn=None, grenze=None,
                           soll='=IFERROR(ROUND(D4/C4,2),0)', bezahlt='=E4',
                           exp_old='=IF(F4<=0,(D6*C4),IF(G4>=D4,D4,(C6*C4)+(F4)))',
                           akt_old='=C6*C4', rows=[]))

def translate(f, m):
    return f   # Formeln sind schon im neuen Aufbau

# ---------------------------------------------------------------- neue Mappe
wb = Workbook()
info = wb.active; info.title = 'Info'
ueb = wb.create_sheet('Übersicht')

def month_sheet(m, prev):
    ws = wb.create_sheet(m['name'])
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = 'A8'
    widths = {'A':2.7,'B':24,'C':12,'D':12,'E':12,'F':14,'G':14,'H':16,'I':44,'J':4}
    for k, v in widths.items(): ws.column_dimensions[k].width = v
    ws.row_dimensions[1].height = 34
    ws['B1'] = 'Arbeitszeittabelle'; ws['B1'].font = font(24, col=NAVY)
    ws['B2'] = '="Minijob"&IF(Firma="",""," "&Firma)&IF(Name="","",", "&Name)'; ws['B2'].font = font(12, col='595959')
    ws['B4'] = m['date']; ws['B4'].number_format = 'mmmm yyyy'; ws['B4'].font = font(16, True, NAVY)
    ws['B4'].alignment = Alignment(horizontal='left')

    # Zeile 3/4: Einstellungen und Verdienst
    lab = {'C3':'Stundenlohn','D3':'Minijob-Grenze','E3':'Sollstunden','F3':'Vormonat (zu viel verdient)',
           'G3':'Tatsächlicher Verdienst','H3':'Zu erwartender Verdienst'}
    for c, t in lab.items():
        ws[c] = t; ws[c].font = font(10, col='595959'); ws[c].alignment = Alignment(horizontal='center', vertical='bottom', wrap_text=True)
    ws.row_dimensions[3].height = 30
    for c, key, fmt in (('C4','lohn',EUR), ('D4','grenze',EUR), ('E4','soll',HRS)):
        cell = ws[c]
        if prev is not None:                                   # alle Monate nach dem ersten übernehmen vom Vormonat
            cell.value = f"='{prev['name']}'!{c}"; cell.font = font(14, col=CARRY)
        else:
            cell.value = m[key]; cell.font = font(14, col=BLUE)
            if prev is None: cell.fill = PatternFill('solid', fgColor='FFFF99')
        cell.number_format = fmt; cell.alignment = Alignment(horizontal='center')
    ws['C4'].comment = Comment('Grün = vom Vormonat übernommen, blau = in diesem Monat eingetippt. '
                               'Bei einer Änderung (Lohnerhöhung, neue Minijob-Grenze) einfach den neuen Wert '
                               'eintippen; alle folgenden Monate übernehmen ihn.', 'Claude')
    ws['F4'] = f"=MAX(0,'{prev['name']}'!H6)" if prev else 0
    ws['F4'].comment = Comment('Was im Vormonat über der Minijob-Grenze verdient wurde, wird in diesen Monat übernommen.', 'Claude')
    ws['G4'] = '=F4+C6*C4'
    ws['H4'] = translate(m['exp_old'], m)
    for c in ('F4','G4'):
        ws[c].number_format = EUR; ws[c].font = font(14, col=NAVY); ws[c].alignment = Alignment(horizontal='center')
    ws['F4'].font = font(14, col='7030A0')
    ws['H4'].number_format = EUR; ws['H4'].font = font(18, True, GREEN); ws['H4'].alignment = Alignment(horizontal='center')
    ws.row_dimensions[4].height = 30
    if LOGO:
        img = XLImage(LOGO); img.height = 125; img.width = round(125*LOGO_W/LOGO_H)
        img.anchor = 'I1'; ws.add_image(img)

    # Zeile 5/6: Kennzahlen
    lab = {'C5':'Arbeitsstd. gesamt','D5':'Bezahlte Stunden','F5':'Verdienst aktueller Monat',
           'G5':'Noch zu verdienen','H5':'Zu viel verdient (→ nächster Monat)'}
    for c, t in lab.items(): ws[c] = t
    ws['E5'] = '=IF(E6<0,"fehlende Stunden","Überstunden")'
    for c in ('C5','D5','E5','F5','G5','H5'):
        ws[c].font = font(10, col='595959'); ws[c].alignment = Alignment(horizontal='center', vertical='bottom', wrap_text=True)
    ws.row_dimensions[5].height = 30
    ws['C6'] = f'=SUM(G{FIRST}:G{LAST})'
    ws['D6'] = m['bezahlt']
    ws['E6'] = '=C6-D6'
    ws['F6'] = translate(m['akt_old'], m)
    ws['G6'] = '=MAX(0,D4-G4)'
    ws['H6'] = '=MAX(0,G4-D4)'
    for c, fmt in {'C6':HRS,'D6':HRS,'E6':HRS,'F6':EUR,'G6':EUR,'H6':EUR}.items():
        ws[c].number_format = fmt; ws[c].font = font(16, col=NAVY); ws[c].alignment = Alignment(horizontal='center')
    ws['E6'].font = font(16, col='43A3E5')
    ws['G6'].font = font(16, col='C65911'); ws['H6'].font = font(16, col='7030A0')
    ws['G6'].comment = Comment('So viel fehlt noch bis zur Minijob-Grenze (tatsächlicher Verdienst inkl. Vormonat).', 'Claude')
    ws['H6'].comment = Comment('Über der Minijob-Grenze verdient. Dieser Betrag erscheint im nächsten Monat unter „Vormonat“.', 'Claude')

    # Tabellenkopf
    heads = ['Datum','Kommen','Gehen','Pause (Min.)','Anwesenheit (Std.)','Arbeitsstunden','Verdienst','Tätigkeit']
    for i, h in enumerate(heads):
        c = ws.cell(7, 2+i, h); c.font = font(11, True, 'FFFFFF'); c.fill = PatternFill('solid', fgColor=NAVY)
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True); c.border = box
    ws.row_dimensions[7].height = 32
    ws['J7'] = 'App-ID'; ws['J7'].font = font(9, col='808080')

    for i, r in enumerate(range(FIRST, LAST+1)):
        ws[f'F{r}'] = f'=IF(OR(B{r}="",COUNT(C{r}:D{r})<2),0,(D{r}-C{r}+IF(D{r}<C{r},1,0))*24)'
        ws[f'G{r}'] = f'=MAX(0,F{r}-N(E{r})/60)'
        ws[f'H{r}'] = f'=G{r}*$C$4'
        fill = PatternFill('solid', fgColor=STRIPE if r % 2 == 0 else 'FFFFFF')
        for col in 'BCDEFGHI':
            c = ws[f'{col}{r}']; c.fill = fill; c.border = box; c.font = font(12)
            c.alignment = Alignment(horizontal='left' if col in 'BI' else 'center', vertical='center')
        for col in 'BCDEI': ws[f'{col}{r}'].font = font(12, col=BLUE)
        ws[f'B{r}'].number_format = 'ddd, dd.mm.yyyy'
        ws[f'C{r}'].number_format = 'hh:mm'; ws[f'D{r}'].number_format = 'hh:mm'
        ws[f'E{r}'].number_format = '0;-0;""'
        ws[f'F{r}'].number_format = HRS0; ws[f'G{r}'].number_format = HRS0
        ws[f'H{r}'].number_format = EUR0
        ws[f'I{r}'].alignment = Alignment(horizontal='left', vertical='center', shrink_to_fit=True)
        if i < len(m['rows']):
            e = m['rows'][i]
            ws[f'B{r}'] = e['d']; ws[f'C{r}'] = e['c']; ws[f'D{r}'] = e['g']; ws[f'I{r}'] = e['t']
    ws.column_dimensions['J'].hidden = True

    dv_t = DataValidation(type='time', operator='between', formula1='0', formula2='0.999305555555556',
                          showErrorMessage=True, errorTitle='Uhrzeit', error='Bitte eine Uhrzeit wie 13:30 eingeben.')
    dv_t.add(f'C{FIRST}:D{LAST}')
    dv_p = DataValidation(type='whole', operator='between', formula1='0', formula2='600', allow_blank=True,
                          showErrorMessage=True, errorTitle='Pause', error='Pause in ganzen Minuten eingeben (z. B. 30).')
    dv_p.add(f'E{FIRST}:E{LAST}')
    dv_d = DataValidation(type='date', operator='between', formula1='$B$4', formula2='EOMONTH($B$4,0)',
                          showErrorMessage=True, errorTitle='Datum', error='Das Datum muss in diesem Monat liegen.')
    dv_d.add(f'B{FIRST}:B{LAST}')
    for d in (dv_t, dv_p, dv_d): ws.add_data_validation(d)
    ws.conditional_formatting.add(f'B{FIRST}:B{LAST}', FormulaRule(formula=[f'AND($B{FIRST}<>"",WEEKDAY($B{FIRST},2)>5)'],
        font=Font(color='C00000')))

    ws.page_setup.orientation = 'landscape'; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = f'A1:I{LAST}'
    return ws

prev = None
for m in months:
    month_sheet(m, prev); prev = m

# ---------------------------------------------------------------- Übersicht
Y0, Y1 = months[0]['date'].year, 2035
LIST0 = 4 + (Y1 - Y0 + 1) + 4       # erste Monatszeile (das Import-Makro hängt neue Monate unten an)
ueb.sheet_view.showGridLines = False
ueb['B1'] = 'Jahresübersicht Minijob'; ueb['B1'].font = font(24, col=NAVY)
ueb.row_dimensions[1].height = 34
cols = ['Arbeitsstunden','Verdienst aktueller Monat','Zu erwartender Verdienst','Noch zu verdienen','Zu viel verdient']
fmts = [HRS, EUR, EUR, EUR, EUR]
def head(row, first):
    for i, h in enumerate([first, 'Jahr'] + cols):
        c = ueb.cell(row, 2+i, h); c.font = font(11, True, 'FFFFFF'); c.fill = PatternFill('solid', fgColor=NAVY)
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True); c.border = box
    ueb.row_dimensions[row].height = 32
head(3, 'Jahr'); ueb['C3'] = ''
for i, y in enumerate(range(Y0, Y1+1)):
    r = 4 + i
    ueb.cell(r, 2, y).font = font(11, True); ueb.cell(r, 2).alignment = Alignment(horizontal='left')
    for j, f in enumerate(fmts[:3]):
        col = 'DEF'[j]
        c = ueb[f'{col}{r}']; c.value = f'=SUMIFS({col}${LIST0}:{col}$2000,$C${LIST0}:$C$2000,$B{r})'
        c.number_format = f; c.font = font(11, True)
    for col in 'BCDEFGH': ueb[f'{col}{r}'].border = box
ueb[f'B{LIST0-2}'] = 'Monate'; ueb[f'B{LIST0-2}'].font = font(13, True, NAVY)
head(LIST0-1, 'Monat')
ueb.column_dimensions['A'].width = 2.7; ueb.column_dimensions['B'].width = 18; ueb.column_dimensions['C'].width = 8
for col in 'DEFGH': ueb.column_dimensions[col].width = 16
r = LIST0
for m in months:
    n = m['name']
    ueb.cell(r, 2, n).font = font(11)
    ueb.cell(r, 3, f"=YEAR('{n}'!B4)").font = font(11, col=CARRY)
    for col, src, fmt in (('D','C6',HRS),('E','F6',EUR),('F','H4',EUR),('G','G6',EUR),('H','H6',EUR)):
        c = ueb[f'{col}{r}']; c.value = f"='{n}'!{src}"; c.number_format = fmt; c.font = font(11, col=CARRY)
    for col in 'BCDEFGH': ueb[f'{col}{r}'].border = box
    r += 1
ueb.freeze_panes = f'A{LIST0}'
ueb.page_setup.fitToWidth = 1; ueb.page_setup.fitToHeight = 0
ueb.sheet_properties.pageSetUpPr.fitToPage = True

# ---------------------------------------------------------------- Info
info.sheet_view.showGridLines = False
info.column_dimensions['A'].width = 2.7; info.column_dimensions['B'].width = 110
lines = [
 ('Arbeitszeittabelle Minijob – so funktioniert sie', font(20, col=NAVY)),
 ('', None),
 ('Eintragen', font(13, True, NAVY)),
 ('• Pro Monat ein Blatt („Januar 2026“ …), gleich aufgebaut wie die Hauptjob-Tabelle.', None),
 ('• Blau = Eingabe: Datum, Kommen, Gehen, Pause (Minuten, meist leer) und Tätigkeit. Alles andere rechnet von selbst.', None),
 ('• Gehen vor Kommen = über Mitternacht, Gehen zählt als nächster Tag.', None),
 ('• Zuerst im Blatt „Januar 2026“ (bzw. im ersten Monat, den du nutzt) die gelben Felder ausfüllen: deinen Stundenlohn und deine Minijob-Grenze (den Betrag, den du im Monat höchstens verdienen willst bzw. darfst). Die Sollstunden rechnen sich daraus (Grenze ÷ Stundenlohn), du kannst sie aber überschreiben. Unten auf diesem Blatt Name und Firma eintragen.', None),
 ('• Grüne Werte oben (Stundenlohn, Minijob-Grenze, Sollstunden) kommen vom Vormonat. Bei einer Änderung im betreffenden Monat überschreiben.', None),
 ('', None),
 ('Verdienst', font(13, True, NAVY)),
 ('• Verdienst aktueller Monat = Arbeitsstunden × Stundenlohn.', None),
 ('• Vormonat = was im Vormonat über der Minijob-Grenze verdient wurde (Feld „Zu viel verdient“ des Vormonats).', None),
 ('• Tatsächlicher Verdienst = Vormonat + Verdienst aktueller Monat.', None),
 ('• Zu erwartender Verdienst: ohne Übertrag aus dem Vormonat Sollstunden × Stundenlohn, mit Übertrag höchstens die Minijob-Grenze.', None),
 ('• Noch zu verdienen = Minijob-Grenze − tatsächlicher Verdienst (wenn darunter).', None),
 ('• Zu viel verdient = tatsächlicher Verdienst − Minijob-Grenze (wenn darüber). Der Betrag wandert automatisch in den nächsten Monat.', None),
 ('', None),
 ('Import aus der Stempelzeit-App', font(13, True, NAVY)),
 ('• Die App speichert über „Nach Excel exportieren“ (Minijob) eine Datei Minijob_….csv. Lege sie in denselben Ordner wie diese Excel-Datei (oder in einen Unterordner „Minijob“ daneben).', None),
 ('• Beim Öffnen dieser Mappe übernimmt das Makro „MinijobImportieren“ alle Einträge und verschiebt die Dateien nach „importiert“.', None),
 ('• Jeder Eintrag hat eine App-ID (versteckte Spalte J). Dadurch kommt nichts doppelt; geänderte Zeiten werden aktualisiert.', None),
 ('• Die Pause, die die App für den Minijob abzieht (wenn Hauptjob und Minijob am selben Tag zusammen über 6 Std. gehen), steht in der Spalte „Pause (Min.)“.', None),
 ('• Fehlt ein Monatsblatt, legt das Makro es automatisch an (Kopie des letzten Monats) und ergänzt die Übersicht.', None),
 ('• Einmalig einrichten: Alt+F11 → Datei → Datei importieren → modMinijobImport.bas wählen. Dann die Mappe als „Excel-Arbeitsmappe mit Makros (*.xlsm)“ speichern.', None),
]
if GOOGLE:
    k = [t for t, _ in lines].index('Import aus der Stempelzeit-App')
    ende = next((j for j in range(k+1, len(lines)) if lines[j][0] == ''), len(lines))
    lines[k+1:ende] = [
     ('• Die App speichert über „Nach Excel exportieren“ (Minijob) eine Datei Minijob_….csv.', None),
     ('• Hier in Google Sheets oben im Menü „Zeiten importieren“ → „CSV-Datei importieren …“ wählen und die Datei aussuchen (oder ihren Inhalt einfügen).', None),
     ('• Jeder Eintrag hat eine App-ID (versteckte Spalte). Dadurch kommt nichts doppelt; geänderte Zeiten werden aktualisiert.', None),
     ('• Fehlt ein Monatsblatt, legt das Skript es automatisch an (Kopie des letzten Monats) und ergänzt die Übersicht.', None),
     ('• Einmalig einrichten: Erweiterungen → Apps Script → den Inhalt von Stempelzeit.gs einfügen und speichern. Anleitung: google-sheets/ANLEITUNG-GOOGLE-SHEETS.md im Stempelzeit-Projekt.', None),
    ]
if APP:
    k = [t for t, _ in lines].index('Import aus der Stempelzeit-App')
    ende = next((j for j in range(k+1, len(lines)) if lines[j][0] == ''), len(lines))
    lines[k:ende] = [
     ('Übertragung aus der Stempelzeit-App', font(13, True, NAVY)),
     ('• Die App trägt deine Zeiten selbst ein. Ändere und lösche sie am besten in der App, dann passt beides zusammen.', None),
     ('• Jeder Eintrag aus der App hat eine App-ID (versteckte Spalte). Dadurch kommt nichts doppelt.', None),
     ('• Fehlt ein Monatsblatt, legt die App es an (Kopie des letzten Monats) und ergänzt die Übersicht.', None),
     ('• Bitte die Monatsblätter nicht umbenennen und keine Spalten oder Zeilen einfügen, sonst findet die App ihre Felder nicht mehr.', None),
    ]
    k = next(j for j, (t, _) in enumerate(lines) if t.startswith('• Zuerst im Blatt'))
    lines[k] = ('• Den Stundenlohn trägt die App ein. Deine Minijob-Grenze (den Betrag, den du im Monat höchstens verdienen willst bzw. darfst) trägst du einmal im Blatt „Januar 2026“ in das gelbe Feld ein. Die Sollstunden rechnet die Tabelle daraus.', None)
    k = next(j for j, (t, _) in enumerate(lines) if t.startswith('• Grüne Werte oben'))
    lines[k] = ('• Grüne Werte oben kommen vom Vormonat. Lohn und Zuschläge änderst du in der App, sie trägt den neuen Wert im laufenden Monat ein.', None)
for i, (t, f) in enumerate(lines, start=1):
    c = info.cell(i, 2, t); c.font = f or font(11); c.alignment = Alignment(wrap_text=True, vertical='top')
i += 2
info.cell(i, 2, 'Dein Name (erscheint oben auf jedem Monatsblatt):').font = font(13, True, NAVY)
nc = info.cell(i+1, 2, None); nc.font = font(12, col=BLUE); nc.fill = PatternFill('solid', fgColor='FFFF99')
wb.defined_names['Name'] = DefinedName('Name', attr_text=f'Info!$B${i+1}')
i += 3
info.cell(i, 2, 'Firmenname (erscheint oben auf jedem Monatsblatt):').font = font(13, True, NAVY)
fc = info.cell(i+1, 2, FIRMA); fc.font = font(12, col=BLUE); fc.fill = PatternFill('solid', fgColor='FFFF99')
wb.defined_names['Firma'] = DefinedName('Firma', attr_text=f'Info!$B${i+1}')
info.row_dimensions[1].height = 30

aktiv = 'Info'
wb.active = wb.sheetnames.index(aktiv)
for ws in wb.worksheets: ws.sheet_view.tabSelected = (ws.title == aktiv)
wb.save(OUT)
print('ok', len(months), 'Monate')
