"""Baut die LEERE Hauptjob-Vorlage zum Weitergeben (ohne Namen, Firma, Logo und Einträge).

Aufruf: python build_vorlage_hauptjob.py "Hauptjob Zeiterfassung (Vorlage).xlsx"
Name und Firma trägt jeder selbst auf dem Blatt „Info“ ein.
"""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.comments import Comment

ARGS = [a for a in sys.argv[1:] if not a.startswith('--')]
OUT = ARGS[0]
GOOGLE = '--google' in sys.argv   # Variante für Google Sheets (Import per Apps Script statt VBA-Makro)
APP = '--app' in sys.argv   # Variante für app/ (die App legt die Google-Tabelle selbst an und füllt sie)
FIRMA = None   # trägt jeder selbst auf dem Blatt „Info“ ein
LOGO = None
from openpyxl.drawing.image import Image as XLImage
if LOGO:
    from PIL import Image as _P
    LOGO_W, LOGO_H = _P.open(LOGO).size
MN = ['Januar','Februar','März','April','Mai','Juni','Juli','August','September','Oktober','November','Dezember']
MONTHS = [(y, m) for y in (2026, 2027) for m in range(1, 13)]
FIRST, LAST = 8, 47          # Tabellenzeilen

NAVY = '273645'; LIGHT = 'F6F1F1'; STRIPE = 'EEF1F5'
F = 'Calibri'
def font(sz=11, b=False, col='000000', i=False): return Font(name=F, size=sz, bold=b, color=col, italic=i)
BLUE = '0000FF'; GREEN = '00B050'
thin = Side(style='thin', color='C9CED6')
box = Border(left=thin, right=thin, top=thin, bottom=thin)
EUR = '#,##0.00 "€";[Red]-#,##0.00 "€"'
EUR0 = '#,##0.00 "€";[Red]-#,##0.00 "€";""'
HRS = '#,##0.00;[Red]-#,##0.00'
HRS0 = '#,##0.00;[Red]-#,##0.00;""'
PCT = '0%'

def easter(y):
    a=y%19;b=y//100;c=y%100;d=b//4;e=b%4;f=(b+8)//25;g=(b-f+1)//3
    h=(19*a+b-d-g+15)%30;i=c//4;k=c%4;l=(32+2*e+2*i-h-k)%7;m=(a+11*h+22*l)//451
    mo=(h+l-7*m+114)//31;da=(h+l-7*m+114)%31+1
    return dt.date(y,mo,da)
def feiertage(y):
    o=easter(y); D=dt.timedelta
    t=[(dt.date(y,1,1),'Neujahr'),(dt.date(y,1,6),'Heilige Drei Könige'),(o-D(2),'Karfreitag'),(o+D(1),'Ostermontag'),
       (dt.date(y,5,1),'Tag der Arbeit'),(o+D(39),'Christi Himmelfahrt'),(o+D(50),'Pfingstmontag'),(o+D(60),'Fronleichnam'),
       (dt.date(y,10,3),'Tag der Deutschen Einheit'),(dt.date(y,11,1),'Allerheiligen'),(dt.date(y,12,25),'1. Weihnachtstag'),(dt.date(y,12,26),'2. Weihnachtstag')]
    return sorted(t)

wb = Workbook()
info = wb.active; info.title = 'Info'
ueb = wb.create_sheet('Übersicht')

def pf(x):  # Pause in Minuten für Anwesenheit x (Minuten)
    return f'IF({x}>540,45,IF({x}>360,30,0))'

def month_sheet(y, m, prev):
    ws = wb.create_sheet(f'{MN[m-1]} {y}')
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = 'A8'
    widths = {'A':2.7,'B':24,'C':12,'D':12,'E':11,'F':14,'G':10,'H':15,'I':15,'J':15,'K':34,'L':4}
    for k,v in widths.items(): ws.column_dimensions[k].width = v
    ws.row_dimensions[1].height = 34
    ws['B1'] = 'Arbeitszeittabelle'; ws['B1'].font = font(24, col=NAVY)
    ws['B2'] = '="Hauptjob"&IF(Firma="",""," "&Firma)&IF(Name="","",", "&Name)'; ws['B2'].font = font(12, col='595959')
    ws['B4'] = dt.datetime(y, m, 1); ws['B4'].number_format = 'mmmm yyyy'; ws['B4'].font = font(16, True, NAVY)
    ws['B4'].alignment = Alignment(horizontal='left')

    # Einstellungen Zeile 3/4
    lab = {'C3':'Stundenlohn','D3':'Überstd.-Zuschlag','E3':'Vertrag Std./Tag','F3':'Urlaubszuschlag','G3':'Feiertage (Mo–Fr)','H3':'Feiertags-vergütung','J3':'Brutto Monat'}
    for c,t in lab.items():
        ws[c] = t; ws[c].font = font(10, col='595959'); ws[c].alignment = Alignment(horizontal='center', wrap_text=True)
    vals = {'C4':(None,EUR),'D4':(0.25,PCT),'E4':(7.5,HRS),'F4':(0.30,PCT)}
    for c,(v,fmt) in vals.items():
        cell = ws[c]
        if prev is None:
            cell.value = v; cell.font = font(14, col=BLUE)
            cell.fill = PatternFill('solid', fgColor='FFFF99')
        else:
            cell.value = f"='{prev}'!{c}"; cell.font = font(14, col='008000')
        cell.number_format = fmt; cell.alignment = Alignment(horizontal='center')
    if prev is None:
        ws['C4'].comment = Comment('Gelb = hier deine eigenen Werte eintragen: Stundenlohn, Überstundenzuschlag, Vertragsstunden pro Tag und Urlaubszuschlag. '
                                   'Spätere Monate übernehmen diese Werte automatisch vom Vormonat.', 'Claude')
    else:
        ws['C4'].comment = Comment('Grün = vom Vormonat übernommen. Bei einer Lohnerhöhung hier einfach den neuen Wert eintippen; '
                                   'alle folgenden Monate übernehmen ihn.', 'Claude')
    ws['G4'] = '=NETWORKDAYS(B4,EOMONTH(B4,0))-NETWORKDAYS(B4,EOMONTH(B4,0),Feiertage)'
    ws['G4'].number_format = '0'; ws['G4'].font = font(14, col='C65911'); ws['G4'].alignment = Alignment(horizontal='center')
    ws['H4'] = '=G4*E4*C4'; ws['H4'].number_format = EUR; ws['H4'].font = font(14, col='C65911'); ws['H4'].alignment = Alignment(horizontal='center')
    ws['H4'].comment = Comment('Jeder Feiertag Mo–Fr in diesem Monat wird automatisch mit Vertragsstunden × Stundenlohn bezahlt .', 'Claude')
    if LOGO:
        img = XLImage(LOGO); img.height = 125; img.width = round(125*LOGO_W/LOGO_H)
        img.anchor = 'K1'; ws.add_image(img)
    ws['J4'] = f'=SUM(J{FIRST}:J{LAST})+H4'; ws['J4'].number_format = EUR; ws['J4'].font = font(18, True, GREEN)
    ws['J4'].alignment = Alignment(horizontal='center')
    ws.row_dimensions[4].height = 30

    # Kennzahlen Zeile 5/6
    lab = {'C5':'Arbeitsstd. gesamt','D5':'Sollstunden','F5':'Arbeitstage (Mo–Fr ohne Feiertage)',
           'G5':'Urlaubstage','H5':'Überstunden mit Zuschlag','I5':'Krankheitstage','J5':'davon Urlaub'}
    for c,t in lab.items():
        ws[c] = t
    ws['E5'] = '=IF(E6<0,"fehlende Stunden","Mehrstunden")'
    for c in ('C5','D5','E5','F5','G5','H5','I5','J5'):
        ws[c].font = font(10, col='595959'); ws[c].alignment = Alignment(horizontal='center', vertical='bottom', wrap_text=True)
    ws.row_dimensions[5].height = 30
    ws['C6'] = f'=SUM(H{FIRST}:H{LAST})'
    ws['F6'] = '=NETWORKDAYS(B4,EOMONTH(B4,0),Feiertage)'
    ws['G6'] = f'=COUNTIF(E{FIRST}:E{LAST},"Urlaub")'
    ws['I6'] = f'=COUNTIF(E{FIRST}:E{LAST},"Krank")'
    ws['D6'] = '=(F6-G6-I6)*E4'
    ws['E6'] = '=C6-D6'
    ws['H6'] = f'=SUM(I{FIRST}:I{LAST})'
    ws['J6'] = f'=SUMIFS(J{FIRST}:J{LAST},E{FIRST}:E{LAST},"Urlaub")'
    for c,fmt in {'C6':HRS,'D6':HRS,'E6':HRS,'F6':'0','G6':'0','I6':'0','H6':HRS,'J6':EUR}.items():
        ws[c].number_format = fmt; ws[c].font = font(16, col=NAVY); ws[c].alignment = Alignment(horizontal='center')
    ws['E6'].font = font(16, col='43A3E5')
    ws['J6'].font = font(14, col='7030A0')

    # Tabellenkopf
    heads = ['Datum','Kommen','Gehen','Art','Anwesenheit (Std.)','Pause (Std.)','Arbeitsstunden','davon Überstunden','Verdienst','Bemerkung']
    for i,h in enumerate(heads):
        c = ws.cell(7, 2+i, h); c.font = font(11, True, 'FFFFFF'); c.fill = PatternFill('solid', fgColor=NAVY)
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True); c.border = box
    ws.row_dimensions[7].height = 32
    ws['L7'] = 'App-ID'; ws['L7'].font = font(9, col='808080')
    for col, t in zip('MO', ['Anw. Min.','Pause Min.']):
        ws[f'{col}7'] = t; ws[f'{col}7'].font = font(9, col='808080')

    if APP: ws['N7'] = 'Pause App'; ws['N7'].font = font(9, col='808080')

    for r in range(FIRST, LAST+1):
        C, D = f'C{r}', f'D{r}'
        kM = f'ROUND({C}*1440,0)'; gM = f'ROUND({D}*1440,0)'
        kR = f'({kM}-MOD({kM},15)+IF(MOD({kM},15)>=5,15,0))'
        gR = f'({gM}+IF({D}<{C},1440,0)-MOD({gM},15)+IF(MOD({gM},15)>=11,15,0))'
        ws[f'M{r}'] = f'=IF(OR(E{r}="Urlaub",E{r}="Krank",B{r}="",COUNT({C}:{D})<2),0,MAX(0,{gR}-{kR}))'
        ws[f'O{r}'] = f'=MIN(M{r},{pf(f"M{r}")})'
        if APP:   # Spalte N = Pause aus der App. Dann sind die Zeiten schon gerundet (oder bewusst minutengenau).
            roh = f'{gM}+IF({D}<{C},1440,0)-{kM}'
            ws[f'M{r}'] = f'=IF(OR(E{r}="Urlaub",E{r}="Krank",B{r}="",COUNT({C}:{D})<2),0,IF(N{r}<>"",{roh},MAX(0,{gR}-{kR})))'
            ws[f'O{r}'] = f'=MIN(M{r},IF(N{r}<>"",N{r},{pf(f"M{r}")}))'
        ws[f'F{r}'] = f'=M{r}/60'
        ws[f'G{r}'] = f'=O{r}/60'
        ws[f'H{r}'] = f'=(M{r}-O{r})/60'
        ws[f'I{r}'] = f'=MAX(0,M{r}-O{r}-$E$4*60)/60'
        ws[f'J{r}'] = f'=IF(B{r}="",0,IF(E{r}="Krank",$E$4*$C$4,IF(E{r}="Urlaub",$E$4*$C$4*(1+$F$4),(H{r}-I{r})*$C$4+I{r}*$C$4*(1+$D$4))))'
        fill = PatternFill('solid', fgColor=STRIPE if r % 2 == 0 else 'FFFFFF')
        for col in 'BCDEFGHIJK':
            c = ws[f'{col}{r}']; c.fill = fill; c.border = box; c.font = font(12)
            c.alignment = Alignment(horizontal='left' if col in 'BK' else 'center')
        for col in 'BCDEK': ws[f'{col}{r}'].font = font(12, col=BLUE)
        ws[f'B{r}'].number_format = 'ddd, dd.mm.yyyy'
        ws[f'C{r}'].number_format = 'hh:mm'; ws[f'D{r}'].number_format = 'hh:mm'
        for col in 'FGHI': ws[f'{col}{r}'].number_format = HRS0
        ws[f'J{r}'].number_format = EUR0
        for col in 'MNO': ws[f'{col}{r}'].font = font(9, col='808080')

    for col in 'LMNO': ws.column_dimensions[col].hidden = True

    # Eingabeprüfung
    dv_t = DataValidation(type='time', operator='between', formula1='0', formula2='0.999305555555556',
                          showErrorMessage=True, errorTitle='Uhrzeit', error='Bitte eine Uhrzeit wie 06:00 eingeben.')
    dv_t.add(f'C{FIRST}:D{LAST}')
    dv_a = DataValidation(type='list', formula1='"Arbeit,Urlaub,Krank"', allow_blank=True, showErrorMessage=True,
                          errorTitle='Art', error='Bitte „Arbeit“, „Urlaub“ oder „Krank“ wählen (leer = Arbeit).')
    dv_a.add(f'E{FIRST}:E{LAST}')
    dv_d = DataValidation(type='date', operator='between', formula1='$B$4', formula2='EOMONTH($B$4,0)',
                          showErrorMessage=True, errorTitle='Datum', error='Das Datum muss in diesem Monat liegen.')
    dv_d.add(f'B{FIRST}:B{LAST}')
    for d in (dv_t, dv_a, dv_d): ws.add_data_validation(d)

    rng = f'B{FIRST}:K{LAST}'
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'$E{FIRST}="Krank"'],
        fill=PatternFill('solid', fgColor='FFE4CC', bgColor='FFE4CC'), font=Font(color='9A3412')))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'$E{FIRST}="Urlaub"'],
        fill=PatternFill('solid', fgColor='E9D5FF', bgColor='E9D5FF'), font=Font(color='5B21B6')))
    ws.conditional_formatting.add(f'B{FIRST}:B{LAST}', FormulaRule(formula=[f'AND($B{FIRST}<>"",COUNTIF(Feiertage,$B{FIRST})>0)'],
        fill=PatternFill('solid', fgColor='FCE4D6', bgColor='FCE4D6'), font=Font(color='C65911', bold=True)))
    ws.conditional_formatting.add(f'B{FIRST}:B{LAST}', FormulaRule(formula=[f'AND($B{FIRST}<>"",WEEKDAY($B{FIRST},2)>5)'],
        font=Font(color='C00000')))

    ws.page_setup.orientation = 'landscape'; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = f'A1:K{LAST}'
    return ws.title

prev = None; names = []
for (y, m) in MONTHS:
    prev = month_sheet(y, m, prev); names.append(prev)

# Feiertage
fs = wb.create_sheet('Feiertage')
fs['A1'] = 'Datum'; fs['B1'] = 'Feiertag (Baden-Württemberg)'
for c in ('A1','B1'):
    fs[c].font = font(11, True, 'FFFFFF'); fs[c].fill = PatternFill('solid', fgColor=NAVY)
r = 2
for y in range(2026, 2031):
    for d, n in feiertage(y):
        fs.cell(r, 1, d).number_format = 'ddd, dd.mm.yyyy'; fs.cell(r, 2, n)
        fs.cell(r, 1).font = font(11); fs.cell(r, 2).font = font(11); r += 1
fs.column_dimensions['A'].width = 18; fs.column_dimensions['B'].width = 32
fs['D1'] = 'Gesetzliche Feiertage BW, berechnet wie in der Stempelzeit-App (Ostersonntag nach Gauß). Für weitere Jahre unten anfügen und den Namen „Feiertage“ erweitern.'
fs['D1'].font = font(10, col='595959', i=True)
wb.defined_names['Feiertage'] = DefinedName('Feiertage', attr_text=f'Feiertage!$A$2:$A${200 if APP else r-1}')
if APP:
    fs['D1'] = 'Gesetzliche Feiertage. Die App füllt dieses Blatt passend zum Bundesland, das du dort auswählst.'
    for i in range(r, 201):
        fs.cell(i, 1).number_format = 'ddd, dd.mm.yyyy'; fs.cell(i, 1).font = font(11); fs.cell(i, 2).font = font(11)

# Übersicht
LIST0 = 17   # erste Monatszeile (das Import-Makro hängt neue Monate unten an)
ueb.sheet_view.showGridLines = False
ueb['B1'] = 'Jahresübersicht Hauptjob'; ueb['B1'].font = font(24, col=NAVY)
ueb.row_dimensions[1].height = 34
cols = ['Arbeitsstunden','Sollstunden','Mehr-/Fehlstunden','Überstunden mit Zuschlag','Urlaubstage','Brutto']
fmts = [HRS,HRS,HRS,HRS,'0',EUR]
def head(row, first):
    for i,h in enumerate([first,'Jahr']+cols):
        c = ueb.cell(row, 2+i, h); c.font = font(11, True, 'FFFFFF'); c.fill = PatternFill('solid', fgColor=NAVY)
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True); c.border = box
    ueb.row_dimensions[row].height = 32
head(3, 'Jahr')
ueb['C3'] = ''
for i,y in enumerate(range(2026, 2036)):
    r = 4 + i
    ueb.cell(r, 2, y).font = font(11, True); ueb.cell(r, 2).alignment = Alignment(horizontal='left')
    for j,f in enumerate(fmts):
        col = 'DEFGHI'[j]
        c = ueb[f'{col}{r}']; c.value = f'=SUMIFS({col}${LIST0}:{col}$600,$C${LIST0}:$C$600,$B{r})'
        c.number_format = f.replace(';[Red]', ';[Red]') + ('' if f == '0' else ''); c.font = font(11, True)
    for col in 'BCDEFGHI': ueb[f'{col}{r}'].border = box
ueb['B15'] = 'Monate'; ueb['B15'].font = font(13, True, NAVY)
head(16, 'Monat')
ueb.column_dimensions['A'].width = 2.7; ueb.column_dimensions['B'].width = 18; ueb.column_dimensions['C'].width = 8
for col in 'DEFGHI': ueb.column_dimensions[col].width = 15
r = LIST0
for (y, m) in MONTHS:
    n = f'{MN[m-1]} {y}'
    ueb.cell(r, 2, n).font = font(11)
    ueb.cell(r, 3, f"=YEAR('{n}'!B4)").font = font(11, col='008000')
    for col, src, fmt in (('D','C6',HRS),('E','D6',HRS),('F','E6',HRS),('G','H6',HRS),('H','G6','0'),('I','J4',EUR)):
        c = ueb[f'{col}{r}']; c.value = f"='{n}'!{src}"; c.number_format = fmt; c.font = font(11, col='008000')
    for col in 'BCDEFGHI':
        ueb[f'{col}{r}'].border = box
    r += 1
ueb.freeze_panes = None

# Info
info.sheet_view.showGridLines = False
info.column_dimensions['A'].width = 2.7; info.column_dimensions['B'].width = 110
lines = [
 ('Arbeitszeittabelle Hauptjob – so funktioniert sie', font(20, col=NAVY)),
 ('', None),
 ('Eintragen', font(13, True, NAVY)),
 ('• Pro Monat ein Blatt („Januar 2026“ …), gleich benannt wie in der Minijob-Tabelle.', None),
 ('• Blau = Eingabe: Datum, Kommen, Gehen, Art (leer oder „Arbeit“ / „Urlaub“ / „Krank“), Bemerkung. Alles andere rechnet von selbst.', None),
 ('• Kommen und Gehen dürfen die echten Stempelzeiten sein (z. B. 05:13). Gerechnet wird mit den gerundeten Zeiten.', None),
 ('• Urlaub: Datum eintragen, Art „Urlaub“, Kommen/Gehen leer lassen. Krankheitstag genauso mit Art „Krank“.', None),
 ('• Zuerst im Blatt „Januar 2026“ die gelben Felder oben mit deinen Werten füllen (Stundenlohn, Überstd.-Zuschlag, Vertrag Std./Tag, Urlaubszuschlag) und unten auf diesem Blatt Name und Firma eintragen.', None),
 ('• Grüne Werte oben (Lohn, Zuschlag, Vertrag, Urlaubszuschlag) kommen vom Vormonat. Bei einer Änderung im betreffenden Monat überschreiben.', None),
 ('', None),
 ('Regeln (wie in der Stempelzeit-App)', font(13, True, NAVY)),
 ('• Rundung Kommen: bis 4 Min. nach der Viertelstunde ab-, ab der 5. Minute aufrunden (05:04 → 05:00, 05:05 → 05:15).', None),
 ('• Rundung Gehen: ab 4 Min. vor der nächsten Viertelstunde auf-, sonst abrunden (13:56 → 14:00, 13:55 → 13:45).', None),
 ('• Gehen vor Kommen = Nachtschicht, Gehen zählt als nächster Tag.', None),
 ('• Pause nach gerundeter Anwesenheit: bis 6 Std. keine, über 6 bis 9 Std. 30 Min., über 9 Std. 45 Min. Jeder Eintrag wird für sich gerechnet (wie in der App).', None),
 ('• Lohn: bis zu den Vertragsstunden (z. B. 7,5 Std.) netto pro Eintrag Stundenlohn, darüber Überstunden mit Zuschlag.', None),
 ('• Urlaubstag: Vertragsstunden × Stundenlohn × (1 + Urlaubszuschlag). Urlaub zählt zum Brutto, nicht zu den Arbeitsstunden.', None),
 ('• Krankheitstag: Vertragsstunden × Stundenlohn, ohne Zuschlag. Zählt zum Brutto, nicht zu den Arbeitsstunden.', None),
 ('• Feiertage (Baden-Württemberg, Mo–Fr) werden automatisch mit Vertragsstunden × Stundenlohn bezahlt (oben „Feiertagsvergütung“) und zählen wie Urlaub nicht zu den Arbeitsstunden. Anderes Bundesland: Blatt „Feiertage“ anpassen.', None),
 ('• Sollstunden = (Werktage Mo–Fr ohne Feiertage − Urlaubstage − Krankheitstage) × Vertragsstunden.', None),
 ('• Die Rundungs- und Pausenregeln sind auf eine bestimmte Firma zugeschnitten. Wenn bei dir andere gelten, rechnen App und Tabelle anders als deine Lohnabrechnung.', None),
 ('• Farben: Urlaub violett, Krank hellorange, Feiertag orange, Wochenende rotes Datum.', None),
 ('', None),
 ('Import aus der Stempelzeit-App', font(13, True, NAVY)),
 ('• Die App speichert über „Nach Excel exportieren“ eine Datei Hauptjob_….csv. Lege sie in denselben Ordner wie diese Excel-Datei (oder in einen Unterordner „Hauptjob“ daneben).', None),
 ('• Beim Öffnen dieser Mappe übernimmt das Makro „HauptjobImportieren“ alle Einträge und verschiebt die Dateien nach „importiert“.', None),
 ('• Fehlt ein Monatsblatt, legt das Makro es automatisch an (Kopie des letzten Monats) und ergänzt die Übersicht.', None),
 ('• Einmalig einrichten: Alt+F11 → Datei → Datei importieren → modHauptjobImport.bas wählen. Dann die Mappe als „Excel-Arbeitsmappe mit Makros (*.xlsm)“ speichern.', None),
 ('', None),
 ('Geprüftes Beispiel', font(13, True, NAVY)),
 ('• Mit 25 € Stundenlohn, 25 % Zuschlag, 7,5 Std. Vertrag: Kommen 05:15, Gehen 17:00 → Anwesenheit 11,75 Std., Pause 0,75 Std., netto 11,00 Std. → 7,5 × 25 € + 3,5 × 31,25 € = 296,88 €.', None),
]
if GOOGLE:
    k = [t for t, _ in lines].index('Import aus der Stempelzeit-App')
    ende = next((j for j in range(k+1, len(lines)) if lines[j][0] == ''), len(lines))
    lines[k+1:ende] = [
     ('• Die App speichert über „Nach Excel exportieren“ eine Datei Hauptjob_….csv.', None),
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
    def ersetze(anfang, neu):
        lines[next(j for j, (t, _) in enumerate(lines) if t.startswith(anfang))] = (neu, None)
    ersetze('• Feiertage (Baden-W', '• Feiertage (Mo–Fr, nach dem Bundesland aus der App) werden mit Vertragsstunden × Stundenlohn bezahlt (oben „Feiertagsvergütung“) und zählen wie Urlaub nicht zu den Arbeitsstunden.')
    ersetze('• Die Rundungs- und Pausenregeln', '• Rundung und Pause von Einträgen aus der App richten sich nach deinen Einstellungen dort. Die Regeln oben gelten für Zeilen, die du von Hand einträgst.')
    ersetze('• Kommen und Gehen dürfen', '• Trägst du Zeiten von Hand ein, dürfen es die echten Stempelzeiten sein (z. B. 05:13). Gerechnet wird dann mit den gerundeten Zeiten.')
    k = next(j for j, (t, _) in enumerate(lines) if t.startswith('• Zuerst im Blatt'))
    lines[k] = ('• Name und Firma kannst du unten auf diesem Blatt eintragen. Die gelben Felder im Blatt „Januar 2026“ (Stundenlohn, Zuschläge, Vertrag) füllt die App mit deinen Einstellungen.', None)
    k = next(j for j, (t, _) in enumerate(lines) if t.startswith('• Grüne Werte oben'))
    lines[k] = ('• Grüne Werte oben kommen vom Vormonat. Lohn und Zuschläge änderst du in der App, sie trägt den neuen Wert im laufenden Monat ein.', None)
for i,(t,f) in enumerate(lines, start=1):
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
if APP:   # Überschriften so umbrechen, dass sie auch in Google Sheets in die Zellen passen
    for y, m in MONTHS:
        ws = wb[f'{MN[m-1]} {y}']
        ws['D3'] = 'Überstd.-\nZuschlag'; ws['H3'] = 'Feiertags-\nvergütung'; ws['F5'] = 'Arbeitstage\n(ohne Feiert.)'
        ws.column_dimensions['F'].width = 15; ws.column_dimensions['G'].width = 13
        ws.row_dimensions[3].height = 30; ws.row_dimensions[5].height = 32
    ueb['F3'] = ueb['F16'] = 'Mehr-/Fehl-\nstunden'

# Vorlage öffnet auf dem Info-Blatt
wb.active = 0
for ws in wb.worksheets: ws.sheet_view.tabSelected = (ws.title == 'Info')
wb.save(OUT)
print('ok', len(wb.sheetnames))
