# -*- coding: utf-8 -*-
"""
Rakentaa Excel-pohjan lapsen elatustarpeen ja elatusvastuiden arviointiin.
Kaikki oletukset ovat Oletukset-välilehdellä ja kaavat viittaavat niihin,
jotta malli on läpinäkyvä ja helposti muokattava.
"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, NamedStyle
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, BarChart, Reference, Series
from datetime import date

wb = Workbook()

# ---------------------------------------------------------------------------
# Tyylit
# ---------------------------------------------------------------------------
NAVY   = "1F3864"
BLUE   = "2E5496"
LIGHT  = "D9E1F2"
LIGHT2 = "EAF0FB"
INPUT  = "FFF2CC"   # keltainen = täytettävä / muokattava kenttä
CALC   = "E2EFDA"   # vihreä = laskennallinen (kaava)
GREY   = "F2F2F2"
WARN   = "FCE4D6"

thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)

def style_title(cell):
    cell.font = Font(bold=True, size=15, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor=NAVY)
    cell.alignment = Alignment(vertical="center")

def style_header(cell):
    cell.font = Font(bold=True, color="FFFFFF", size=10)
    cell.fill = PatternFill("solid", fgColor=BLUE)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = border

def style_section(cell):
    cell.font = Font(bold=True, size=11, color=NAVY)
    cell.fill = PatternFill("solid", fgColor=LIGHT)

def fill(cell, color):
    cell.fill = PatternFill("solid", fgColor=color)

EUR = u'#,##0.00\\ "€"'
EUR0 = u'#,##0\\ "€"'
PCT = '0.0%'

def set_widths(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

# ===========================================================================
# Välilehti 1: OLETUKSET
# ===========================================================================
ws = wb.active
ws.title = "1. Oletukset"
ws.sheet_view.showGridLines = False
set_widths(ws, {"A": 2, "B": 42, "C": 18, "D": 50})

ws.merge_cells("B2:D2")
ws["B2"] = "OLETUKSET JA LÄHTÖARVOT"
style_title(ws["B2"])
ws.row_dimensions[2].height = 26

ws.merge_cells("B3:D3")
ws["B3"] = ("Tämä on keskustelu- ja analyysityökalu juristin kanssa käytäviä neuvotteluja varten. "
            "Ei juridisia johtopäätöksiä. Keltaiset solut = muokattavat oletukset, vihreät = laskennalliset.")
ws["B3"].font = Font(italic=True, size=9, color="833C00")
fill(ws["B3"], WARN)
ws["B3"].alignment = Alignment(wrap_text=True, vertical="center")
ws.row_dimensions[3].height = 40

# Nimettyjä parametreja. Tallennetaan rivinumerot, jotta voidaan viitata C-sarakkeeseen.
P = {}  # nimi -> "Oletukset"!$C$rivi
r = 5

def section(title):
    global r
    ws.merge_cells(f"B{r}:D{r}")
    ws[f"B{r}"] = title
    style_section(ws[f"B{r}"])
    r += 1

def param(label, value, key, note="", fmt=None, is_input=True):
    global r
    ws[f"B{r}"] = label
    ws[f"B{r}"].font = Font(size=10)
    c = ws[f"C{r}"]
    c.value = value
    c.border = border
    fill(c, INPUT if is_input else CALC)
    if fmt:
        c.number_format = fmt
    ws[f"D{r}"] = note
    ws[f"D{r}"].font = Font(italic=True, size=9, color="595959")
    ws[f"D{r}"].alignment = Alignment(wrap_text=True, vertical="center")
    P[key] = f"'1. Oletukset'!$C${r}"
    r += 1

section("Perustiedot")
param("Lapsen syntymäaika", date(2024, 1, 1), "syntyma", "Arvio – muokkaa todellisella päivämäärällä. Lapsi ~1v alussa 2025.", "dd.mm.yyyy")
param("Tarkastelujakson alku", date(2025, 1, 1), "alku", "Mallinnus alkaa tästä kuukaudesta.", "mm/yyyy")
param("Historian loppu / nykyhetki", date(2026, 6, 1), "nyt", "Toteutuneen/historian raja. Tämän jälkeen ennustetta.", "mm/yyyy")
param("Ennusteen loppu", date(2028, 12, 1), "loppu", "Kuinka pitkälle malli ennustaa.", "mm/yyyy")
r += 1

section("Elatustarpeen kehitys iän mukaan (perustuntuma)")
param("Lähtötaso, alkuvuosi 2025", 300, "tarve_alku", "Alustava arvio €/kk (n. 1-vuotias). Ei lopullinen luku.", EUR0)
param("Tavoitetaso myöhemmin", 400, "tarve_loppu", "Taso, jolle kustannus vähitellen nousee.", EUR0)
param("Nousu täyteen tasoon (kk)", 24, "tarve_ramppi", "Montako kk lähtötasolta tavoitetasolle (lineaarinen nousu).", "0")
r += 1

section("Talous- ja indeksioletukset")
param("Inflaatio-oletus (vuosi)", 0.02, "inflaatio", "Yleinen hintojen nousu. Käytetään ennusteessa.", PCT)
param("Elatusapuindeksi (vuosi)", 0.02, "indeksi", "Vuotuinen indeksikorotus (lakisääteinen elatusapuindeksi). Muokattavissa.", PCT)
param("Tulokehitysoletus (vuosi)", 0.02, "tulokasvu", "Vanhempien tulojen oletettu vuosikasvu ennustejaksolla.", PCT)
r += 1

section("Ennusteskenaariot (kerroin elatustarpeeseen)")
param("Konservatiivinen skenaario", 0.90, "sken_kons", "Matalampi kustannustaso.", PCT)
param("Perusskenaario", 1.00, "sken_perus", "Oletusarvio.", PCT)
param("Korkeampi kustannustaso", 1.15, "sken_korkea", "Korkeampi kustannustaso.", PCT)
r += 1

section("Etuuksien oletustasot (täytä todellisilla)")
param("Lapsilisä €/kk (1. lapsi)", 94.88, "lapsilisa", "Esimerkkitaso – tarkista voimassa oleva määrä.", EUR)
param("Kelan elatustuki €/kk", 199.59, "elatustuki", "Esimerkkitaso – tarkista voimassa oleva määrä.", EUR)

oletukset_last = r

# ===========================================================================
# Yhteinen kuukausiakseli
# ===========================================================================
# Rivit kuukausille. Käytetään välilehdillä 2,4,5. Lasketaan kk-määrä:
# 01/2025 ... 12/2028 = 48 kk. Tehdään 48 riviä.
N_MONTHS = 48
HEADER_ROW = 6
FIRST_DATA = HEADER_ROW + 1
LAST_DATA = FIRST_DATA + N_MONTHS - 1

def month_sheet_intro(ws, title, subtitle):
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A2:H2")
    ws["A2"] = title
    style_title(ws["A2"])
    ws.row_dimensions[2].height = 24
    ws.merge_cells("A3:H3")
    ws["A3"] = subtitle
    ws["A3"].font = Font(italic=True, size=9, color="595959")
    ws["A3"].alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[3].height = 28

# ===========================================================================
# Välilehti 2: KUUKAUSIKOHTAINEN ELATUSTARVE
# ===========================================================================
ws2 = wb.create_sheet("2. Elatustarve kk")
month_sheet_intro(ws2, "KUUKAUSIKOHTAINEN ELATUSTARVE",
    "Lapsen kohtuullinen kuukausittainen kustannustaso. Ei huomioida yksittäisiä poikkeuksellisen kalliita hankintoja. "
    "Pohja-arvio kasvaa iän myötä Oletukset-välilehden mukaan; korjauskertoimella voit hienosäätää.")
set_widths(ws2, {"A": 12, "B": 12, "C": 18, "D": 40, "E": 14, "F": 18})

headers2 = ["Kuukausi", "Lapsen ikä (v)", "Arvioitu kohtuullinen elatustarve €/kk",
            "Selite / oletus", "Korjauskerroin", "Lopullinen arvioitu elatustarve €/kk"]
for i, h in enumerate(headers2):
    c = ws2.cell(row=HEADER_ROW, column=i+1, value=h)
    style_header(c)
ws2.row_dimensions[HEADER_ROW].height = 42

for i in range(N_MONTHS):
    row = FIRST_DATA + i
    # A: kuukausi
    if i == 0:
        ws2.cell(row=row, column=1, value=f"={P['alku']}")
    else:
        ws2.cell(row=row, column=1, value=f"=EDATE(A{row-1},1)")
    a = ws2.cell(row=row, column=1)
    a.number_format = "mm/yyyy"
    a.border = border
    # B: ikä vuosina
    b = ws2.cell(row=row, column=2, value=f"=YEARFRAC({P['syntyma']},A{row})")
    b.number_format = "0.0"
    b.border = border
    # C: pohja-arvio = lähtötaso + nousu kohti tavoitetasoa rampin mukaan
    months_since = f"DATEDIF({P['alku']},A{row},\"m\")"
    c = ws2.cell(row=row, column=3,
        value=(f"={P['tarve_alku']}+({P['tarve_loppu']}-{P['tarve_alku']})*"
               f"MIN(1,{months_since}/{P['tarve_ramppi']})"))
    c.number_format = EUR
    c.border = border
    fill(c, CALC)
    # D: selite (täytettävä)
    d = ws2.cell(row=row, column=4, value="")
    d.border = border
    fill(d, INPUT)
    # E: korjauskerroin (oletus 1.0, muokattava)
    e = ws2.cell(row=row, column=5, value=1.0)
    e.number_format = "0.00"
    e.border = border
    fill(e, INPUT)
    # F: lopullinen = C * E
    f = ws2.cell(row=row, column=6, value=f"=C{row}*E{row}")
    f.number_format = EUR
    f.border = border
    fill(f, CALC)

# Yhteenvetorivi
sumrow = LAST_DATA + 2
ws2.cell(row=sumrow, column=2, value="Keskiarvo €/kk:").font = Font(bold=True)
m = ws2.cell(row=sumrow, column=6, value=f"=AVERAGE(F{FIRST_DATA}:F{LAST_DATA})")
m.number_format = EUR; m.font = Font(bold=True)
ws2.cell(row=sumrow+1, column=2, value="Yhteensä koko jakso €:").font = Font(bold=True)
t = ws2.cell(row=sumrow+1, column=6, value=f"=SUM(F{FIRST_DATA}:F{LAST_DATA})")
t.number_format = EUR; t.font = Font(bold=True)

# Nimet viittauksiin myöhemmin
ELATUS_FINAL = f"'2. Elatustarve kk'!$F${FIRST_DATA}:$F${LAST_DATA}"
MONTH_COL = f"'2. Elatustarve kk'!$A${FIRST_DATA}:$A${LAST_DATA}"

# ===========================================================================
# Välilehti 3: KOHTUULLISET KULULUOKAT
# ===========================================================================
ws3 = wb.create_sheet("3. Kululuokat")
ws3.sheet_view.showGridLines = False
ws3.merge_cells("A2:G2")
ws3["A2"] = "KOHTUULLISET KULULUOKAT"
style_title(ws3["A2"]); ws3.row_dimensions[2].height = 24
ws3.merge_cells("A3:G3")
ws3["A3"] = ("Arvioi lapsen kohtuullinen kulurakenne kategorioittain. Erottele TOTEUTUNUT kulu ja KOHTUULLISEKSI ARVIOITU kulu. "
             "Kaikkia toteutuneita menoja ei hyväksytä automaattisesti – esim. yksittäiset poikkeuksellisen kalliit hankinnat eivät määritä elatustarvetta.")
ws3["A3"].font = Font(italic=True, size=9, color="595959")
ws3["A3"].alignment = Alignment(wrap_text=True, vertical="center")
ws3.row_dimensions[3].height = 40
set_widths(ws3, {"A": 26, "B": 20, "C": 22, "D": 16, "E": 22, "F": 38})

hr = 5
headers3 = ["Kululuokka", "Toteutunut €/kk\n(jos tiedossa)", "Kohtuulliseksi arvioitu €/kk",
            "Kasvukerroin iän myötä", "Kohtuullinen, korjattu €/kk", "Huomiot / mikä on kohtuullista"]
for i, h in enumerate(headers3):
    style_header(ws3.cell(row=hr, column=i+1, value=h))
ws3.row_dimensions[hr].height = 44

categories = [
    ("Ruoka", 70), ("Vaatteet", 30), ("Päivittäistarvikkeet", 20), ("Hygienia", 20),
    ("Lelut ja virikkeet", 15), ("Harrastukset", 10), ("Terveydenhuolto", 15),
    ("Päivähoito", 40), ("Asumisen osuus", 120), ("Liikkuminen", 20), ("Muut tavanomaiset kulut", 20),
]
cat_first = hr + 1
for i, (name, est) in enumerate(categories):
    row = cat_first + i
    ws3.cell(row=row, column=1, value=name).border = border
    b = ws3.cell(row=row, column=2, value=None); b.border = border; fill(b, INPUT); b.number_format = EUR
    c = ws3.cell(row=row, column=3, value=est); c.border = border; fill(c, INPUT); c.number_format = EUR
    d = ws3.cell(row=row, column=4, value=1.0); d.border = border; fill(d, INPUT); d.number_format = "0.00"
    e = ws3.cell(row=row, column=5, value=f"=C{row}*D{row}"); e.border = border; fill(e, CALC); e.number_format = EUR
    f = ws3.cell(row=row, column=6, value=""); f.border = border; fill(f, INPUT)
cat_last = cat_first + len(categories) - 1

totrow = cat_last + 1
ws3.cell(row=totrow, column=1, value="YHTEENSÄ €/kk").font = Font(bold=True)
fill(ws3.cell(row=totrow, column=1), LIGHT)
for col in (2, 3, 5):
    cell = ws3.cell(row=totrow, column=col,
        value=f"=SUM({get_column_letter(col)}{cat_first}:{get_column_letter(col)}{cat_last})")
    cell.number_format = EUR; cell.font = Font(bold=True); cell.border = border; fill(cell, LIGHT)

note = totrow + 2
ws3.cell(row=note, column=1,
    value="Huom: Tämän välilehden 'Kohtuullinen, korjattu €/kk' (sarake E) tarjoaa vaihtoehtoisen, alhaalta-ylös rakennetun "
          "arvion. Voit verrata sitä välilehden 2 perustuntuma-arvioon.").font = Font(italic=True, size=9, color="595959")
ws3.merge_cells(f"A{note}:F{note}")
ws3[f"A{note}"].alignment = Alignment(wrap_text=True)
ws3.row_dimensions[note].height = 28
KULU_TOTAL = f"'3. Kululuokat'!$E${totrow}"

# ===========================================================================
# Välilehti 4: VANHEMPIEN TULOT
# ===========================================================================
ws4 = wb.create_sheet("4. Vanhempien tulot")
month_sheet_intro(ws4, "VANHEMPIEN TULOT (NETTO) KUUKAUSITTAIN",
    "Täytä todellisilla nettotuloilla. Älä oleta tarkkoja lukuja. Taustahuomiot: ennen kesää 2025 molempien tulot matalat; "
    "kesästä 2025 isän tulot pysyivät melko matalina, äidin tulot suhteellisen hyvät.")
set_widths(ws4, {"A": 12, "B": 18, "C": 18, "D": 18, "E": 16, "F": 38})
headers4 = ["Kuukausi", "Isän nettotulot €/kk", "Äidin nettotulot €/kk",
            "Muut säännölliset tulot €/kk", "Yhteensä €/kk", "Huomiot"]
for i, h in enumerate(headers4):
    style_header(ws4.cell(row=HEADER_ROW, column=i+1, value=h))
ws4.row_dimensions[HEADER_ROW].height = 30

for i in range(N_MONTHS):
    row = FIRST_DATA + i
    a = ws4.cell(row=row, column=1, value=f"='2. Elatustarve kk'!A{row}")
    a.number_format = "mm/yyyy"; a.border = border
    for col in (2, 3, 4):
        cc = ws4.cell(row=row, column=col, value=None)
        cc.border = border; fill(cc, INPUT); cc.number_format = EUR
    e = ws4.cell(row=row, column=5, value=f"=SUM(B{row}:D{row})")
    e.border = border; fill(e, CALC); e.number_format = EUR
    h = ws4.cell(row=row, column=6, value=""); h.border = border; fill(h, INPUT)

isa_avg = f"'4. Vanhempien tulot'!$B${FIRST_DATA}:$B${LAST_DATA}"
aiti_avg = f"'4. Vanhempien tulot'!$C${FIRST_DATA}:$C${LAST_DATA}"
ISA_RANGE = f"'4. Vanhempien tulot'!$B${FIRST_DATA}:$B${LAST_DATA}"
AITI_RANGE = f"'4. Vanhempien tulot'!$C${FIRST_DATA}:$C${LAST_DATA}"

srow = LAST_DATA + 2
ws4.cell(row=srow, column=1, value="Keskiarvo €/kk").font = Font(bold=True)
for col in (2, 3, 4, 5):
    L = get_column_letter(col)
    cell = ws4.cell(row=srow, column=col, value=f"=AVERAGE({L}{FIRST_DATA}:{L}{LAST_DATA})")
    cell.number_format = EUR; cell.font = Font(bold=True)

# ===========================================================================
# Välilehti 5: ETUUDET
# ===========================================================================
ws5 = wb.create_sheet("5. Etuudet")
month_sheet_intro(ws5, "SAADUT ETUUDET KUUKAUSITTAIN",
    "Äiti on saanut lapsilisän koko jakson ajan ja Kelan elatustukea ainakin osan jaksosta. "
    "Oletustasot Oletukset-välilehdeltä esitäytetty – korvaa todellisilla maksuilla.")
set_widths(ws5, {"A": 12, "B": 16, "C": 20, "D": 18, "E": 16, "F": 38})
headers5 = ["Kuukausi", "Lapsilisä €/kk", "Kelan elatustuki €/kk", "Muut etuudet €/kk", "Yhteensä €/kk", "Huomiot"]
for i, h in enumerate(headers5):
    style_header(ws5.cell(row=HEADER_ROW, column=i+1, value=h))
ws5.row_dimensions[HEADER_ROW].height = 30

for i in range(N_MONTHS):
    row = FIRST_DATA + i
    a = ws5.cell(row=row, column=1, value=f"='2. Elatustarve kk'!A{row}")
    a.number_format = "mm/yyyy"; a.border = border
    b = ws5.cell(row=row, column=2, value=f"={P['lapsilisa']}")
    b.border = border; fill(b, INPUT); b.number_format = EUR
    c = ws5.cell(row=row, column=3, value=f"={P['elatustuki']}")
    c.border = border; fill(c, INPUT); c.number_format = EUR
    d = ws5.cell(row=row, column=4, value=0)
    d.border = border; fill(d, INPUT); d.number_format = EUR
    e = ws5.cell(row=row, column=5, value=f"=SUM(B{row}:D{row})")
    e.border = border; fill(e, CALC); e.number_format = EUR
    h = ws5.cell(row=row, column=6, value=""); h.border = border; fill(h, INPUT)

srow5 = LAST_DATA + 2
ws5.cell(row=srow5, column=1, value="Yhteensä koko jakso €").font = Font(bold=True)
tot5 = ws5.cell(row=srow5, column=5, value=f"=SUM(E{FIRST_DATA}:E{LAST_DATA})")
tot5.number_format = EUR; tot5.font = Font(bold=True)
ETUUS_TOTAL = f"'5. Etuudet'!$E${srow5}"
ETUUS_RANGE = f"'5. Etuudet'!$E${FIRST_DATA}:$E${LAST_DATA}"

# ===========================================================================
# Välilehti 6: ELATUSVASTUUN LASKENTA
# ===========================================================================
ws6 = wb.create_sheet("6. Elatusvastuu")
ws6.sheet_view.showGridLines = False
ws6.merge_cells("A2:F2")
ws6["A2"] = "ELATUSVASTUUN LASKENTA – VAIHTOEHTOISET MALLIT"
style_title(ws6["A2"]); ws6.row_dimensions[2].height = 24
ws6.merge_cells("A3:F3")
ws6["A3"] = ("Joustava laskentakehikko. EI juridisia johtopäätöksiä – juristi määrittelee lopulliset kaavat. "
             "Tässä esitetään useita vaihtoehtoisia tapoja jakaa elatusvastuu vanhempien kesken.")
ws6["A3"].font = Font(italic=True, size=9, color="595959")
ws6["A3"].alignment = Alignment(wrap_text=True, vertical="center")
ws6.row_dimensions[3].height = 30
set_widths(ws6, {"A": 40, "B": 18, "C": 18, "D": 18, "E": 4, "F": 4})

# Lähtöarvot (keskiarvoina koko jaksolta, viittaa muihin välilehtiin)
r6 = 5
ws6.merge_cells(f"A{r6}:C{r6}"); ws6[f"A{r6}"] = "Lähtöarvot (keskiarvot koko tarkastelujaksolta)"
style_section(ws6[f"A{r6}"]); r6 += 1

def kv6(label, formula, fmt=EUR, inp=False):
    global r6
    ws6.cell(row=r6, column=1, value=label).font = Font(size=10)
    c = ws6.cell(row=r6, column=2, value=formula)
    c.number_format = fmt; c.border = border
    fill(c, INPUT if inp else CALC)
    ref = f"'6. Elatusvastuu'!$B${r6}"
    r6 += 1
    return ref

REF_tarve = kv6("Lapsen kohtuullinen elatustarve €/kk (ka)", f"=AVERAGE({ELATUS_FINAL})")
REF_isa  = kv6("Isän nettotulot €/kk (ka)", f"=AVERAGE({ISA_RANGE})")
REF_aiti = kv6("Äidin nettotulot €/kk (ka)", f"=AVERAGE({AITI_RANGE})")
REF_etuus= kv6("Etuudet yhteensä €/kk (ka)", f"=AVERAGE({ETUUS_RANGE})")
REF_omavar = kv6("Vanhemman omavastuu / elinkustannusvähennys €/kk", 700, fmt=EUR, inp=True)
r6 += 1

# Malli A: Tulo-osuuksiin perustuva jako
ws6.merge_cells(f"A{r6}:C{r6}"); ws6[f"A{r6}"] = "Malli A – Tulo-osuuksiin perustuva jako"
style_section(ws6[f"A{r6}"]); r6 += 1
hA = r6
for i, h in enumerate(["Erä", "Isä", "Äiti"]):
    style_header(ws6.cell(row=hA, column=i+1, value=h))
r6 += 1
ws6.cell(row=r6, column=1, value="Tulo-osuus %")
ws6.cell(row=r6, column=2, value=f"={REF_isa}/({REF_isa}+{REF_aiti})").number_format = PCT
ws6.cell(row=r6, column=3, value=f"={REF_aiti}/({REF_isa}+{REF_aiti})").number_format = PCT
for col in (2,3): fill(ws6.cell(row=r6, column=col), CALC); ws6.cell(row=r6,column=col).border=border
shareA = r6; r6 += 1
ws6.cell(row=r6, column=1, value="Osuus elatustarpeesta €/kk")
ws6.cell(row=r6, column=2, value=f"=B{shareA}*{REF_tarve}").number_format = EUR
ws6.cell(row=r6, column=3, value=f"=C{shareA}*{REF_tarve}").number_format = EUR
for col in (2,3): fill(ws6.cell(row=r6, column=col), CALC); ws6.cell(row=r6,column=col).border=border
r6 += 2

# Malli B: Maksukyvyn huomioiva jako (tulot - omavastuu)
ws6.merge_cells(f"A{r6}:C{r6}"); ws6[f"A{r6}"] = "Malli B – Maksukyvyn huomioiva jako (tulot − omavastuu)"
style_section(ws6[f"A{r6}"]); r6 += 1
hB = r6
for i, h in enumerate(["Erä", "Isä", "Äiti"]):
    style_header(ws6.cell(row=hB, column=i+1, value=h))
r6 += 1
ws6.cell(row=r6, column=1, value="Maksukyky = tulot − omavastuu €/kk")
ws6.cell(row=r6, column=2, value=f"=MAX(0,{REF_isa}-{REF_omavar})").number_format = EUR
ws6.cell(row=r6, column=3, value=f"=MAX(0,{REF_aiti}-{REF_omavar})").number_format = EUR
for col in (2,3): fill(ws6.cell(row=r6, column=col), CALC); ws6.cell(row=r6,column=col).border=border
capB = r6; r6 += 1
ws6.cell(row=r6, column=1, value="Maksukyvyn osuus %")
ws6.cell(row=r6, column=2, value=f"=IF((B{capB}+C{capB})=0,0,B{capB}/(B{capB}+C{capB}))").number_format = PCT
ws6.cell(row=r6, column=3, value=f"=IF((B{capB}+C{capB})=0,0,C{capB}/(B{capB}+C{capB}))").number_format = PCT
for col in (2,3): fill(ws6.cell(row=r6, column=col), CALC); ws6.cell(row=r6,column=col).border=border
shareB = r6; r6 += 1
ws6.cell(row=r6, column=1, value="Osuus elatustarpeesta €/kk")
ws6.cell(row=r6, column=2, value=f"=B{shareB}*{REF_tarve}").number_format = EUR
ws6.cell(row=r6, column=3, value=f"=C{shareB}*{REF_tarve}").number_format = EUR
for col in (2,3): fill(ws6.cell(row=r6, column=col), CALC); ws6.cell(row=r6,column=col).border=border
r6 += 2

# Malli C: Etuuksien huomioiva jako (vähennetään etuudet ensin)
ws6.merge_cells(f"A{r6}:C{r6}"); ws6[f"A{r6}"] = "Malli C – Etuuksien huomioiva jako (etuudet kattavat osan tarpeesta)"
style_section(ws6[f"A{r6}"]); r6 += 1
hC = r6
for i, h in enumerate(["Erä", "Isä", "Äiti"]):
    style_header(ws6.cell(row=hC, column=i+1, value=h))
r6 += 1
ws6.cell(row=r6, column=1, value="Nettotarve etuuksien jälkeen €/kk")
ws6.merge_cells(f"B{r6}:C{r6}")
ws6.cell(row=r6, column=2, value=f"=MAX(0,{REF_tarve}-{REF_etuus})").number_format = EUR
fill(ws6.cell(row=r6, column=2), CALC); ws6.cell(row=r6,column=2).border=border
netC = r6; r6 += 1
ws6.cell(row=r6, column=1, value="Jako tulo-osuuksilla €/kk")
ws6.cell(row=r6, column=2, value=f"=B{shareA}*B{netC}").number_format = EUR
ws6.cell(row=r6, column=3, value=f"=C{shareA}*B{netC}").number_format = EUR
for col in (2,3): fill(ws6.cell(row=r6, column=col), CALC); ws6.cell(row=r6,column=col).border=border
r6 += 2

# Malli D: Juristin oma kaava (vapaa)
ws6.merge_cells(f"A{r6}:C{r6}"); ws6[f"A{r6}"] = "Malli D – Juristin myöhemmin määrittelemä kaava (vapaa)"
style_section(ws6[f"A{r6}"]); r6 += 1
ws6.cell(row=r6, column=1, value="Isän elatusvastuu €/kk (täytä/kaava)")
d1 = ws6.cell(row=r6, column=2, value=None); d1.number_format=EUR; d1.border=border; fill(d1, INPUT); r6+=1
ws6.cell(row=r6, column=1, value="Äidin elatusvastuu €/kk (täytä/kaava)")
d2 = ws6.cell(row=r6, column=2, value=None); d2.number_format=EUR; d2.border=border; fill(d2, INPUT); r6+=1
ws6.cell(row=r6, column=1, value="Perustelu / kaavan kuvaus")
dn = ws6.cell(row=r6, column=2, value=""); dn.border=border; fill(dn, INPUT)
ws6.merge_cells(f"B{r6}:C{r6}")

# tallenna mallien isän osuus -solut yhteenvetoa varten
ISA_A = f"'6. Elatusvastuu'!$B${shareA+1}"
ISA_B = f"'6. Elatusvastuu'!$B${shareB+1}"
ISA_C = f"'6. Elatusvastuu'!$B${netC+1}"

# ===========================================================================
# Välilehti 7: YHTEENVETO
# ===========================================================================
ws7 = wb.create_sheet("7. Yhteenveto")
ws7.sheet_view.showGridLines = False
ws7.merge_cells("A2:F2")
ws7["A2"] = "YHTEENVETO"
style_title(ws7["A2"]); ws7.row_dimensions[2].height = 24
ws7.merge_cells("A3:F3")
ws7["A3"] = "Keskeiset luvut neuvottelujen tueksi. Kaikki arvoja päivittyvät automaattisesti muiden välilehtien mukaan."
ws7["A3"].font = Font(italic=True, size=9, color="595959")
set_widths(ws7, {"A": 44, "B": 20, "C": 4, "D": 22, "E": 22, "F": 22})

r7 = 5
ws7.merge_cells(f"A{r7}:B{r7}"); ws7[f"A{r7}"] = "Elatustarve"; style_section(ws7[f"A{r7}"]); r7+=1
def kv7(label, formula, fmt=EUR):
    global r7
    ws7.cell(row=r7, column=1, value=label).font = Font(size=10)
    c = ws7.cell(row=r7, column=2, value=formula)
    c.number_format = fmt; c.border = border; fill(c, CALC); c.font = Font(bold=True)
    r7 += 1
kv7("Keskimääräinen arvioitu elatustarve €/kk", f"=AVERAGE({ELATUS_FINAL})")
kv7("Kokonaiselatustarve tarkastelujaksolla €", f"=SUM({ELATUS_FINAL})")
kv7("Alhaalta-ylös kululaskelma €/kk (vrt. väl. 3)", f"={KULU_TOTAL}")
r7 += 1
ws7.merge_cells(f"A{r7}:B{r7}"); ws7[f"A{r7}"] = "Vanhempien tulovertailu (ka €/kk)"; style_section(ws7[f"A{r7}"]); r7+=1
kv7("Isän nettotulot €/kk (ka)", f"=AVERAGE({ISA_RANGE})")
kv7("Äidin nettotulot €/kk (ka)", f"=AVERAGE({AITI_RANGE})")
kv7("Isän tulo-osuus %", f"=AVERAGE({ISA_RANGE})/(AVERAGE({ISA_RANGE})+AVERAGE({AITI_RANGE}))", fmt=PCT)
kv7("Äidin tulo-osuus %", f"=AVERAGE({AITI_RANGE})/(AVERAGE({ISA_RANGE})+AVERAGE({AITI_RANGE}))", fmt=PCT)
r7 += 1
ws7.merge_cells(f"A{r7}:B{r7}"); ws7[f"A{r7}"] = "Etuudet"; style_section(ws7[f"A{r7}"]); r7+=1
kv7("Saadut etuudet yhteensä koko jakso €", f"={ETUUS_TOTAL}")
kv7("Etuudet €/kk (ka)", f"=AVERAGE({ETUUS_RANGE})")
r7 += 1
ws7.merge_cells(f"A{r7}:B{r7}"); ws7[f"A{r7}"] = "Vaihtoehtoiset laskentaskenaariot – Isän elatusvastuu €/kk"; style_section(ws7[f"A{r7}"]); r7+=1
kv7("Malli A – tulo-osuudet", f"={ISA_A}")
kv7("Malli B – maksukyky", f"={ISA_B}")
kv7("Malli C – etuudet huomioiden", f"={ISA_C}")

# Kaavio: kuukausittainen elatustarve (viittaa väl. 2)
chart = LineChart()
chart.title = "Arvioitu elatustarve €/kk"
chart.style = 12
chart.y_axis.title = "€/kk"
chart.x_axis.title = "Kuukausi"
data = Reference(ws2, min_col=6, min_row=HEADER_ROW, max_row=LAST_DATA)
cats = Reference(ws2, min_col=1, min_row=FIRST_DATA, max_row=LAST_DATA)
chart.add_data(data, titles_from_data=True)
chart.set_categories(cats)
chart.height = 8; chart.width = 18
ws7.add_chart(chart, "D5")

# Kaavio: tulovertailu (palkki, malli-isän osuudet)
bar = BarChart()
bar.title = "Isän elatusvastuu malleittain €/kk"
bar.type = "col"; bar.style = 10
bar.y_axis.title = "€/kk"
# rakennetaan apualue
helper_row = r7 + 2
ws7.cell(row=helper_row, column=4, value="Malli A")
ws7.cell(row=helper_row, column=5, value="Malli B")
ws7.cell(row=helper_row, column=6, value="Malli C")
ws7.cell(row=helper_row+1, column=4, value=f"={ISA_A}").number_format = EUR
ws7.cell(row=helper_row+1, column=5, value=f"={ISA_B}").number_format = EUR
ws7.cell(row=helper_row+1, column=6, value=f"={ISA_C}").number_format = EUR
bdata = Reference(ws7, min_col=4, max_col=6, min_row=helper_row, max_row=helper_row+1)
bcats = Reference(ws7, min_col=4, max_col=6, min_row=helper_row, max_row=helper_row)
bar.add_data(bdata, titles_from_data=True, from_rows=True)
bar.height = 8; bar.width = 18
ws7.add_chart(bar, "D20")

# ===========================================================================
# Välilehti 8: ENNUSTE 2026–2028
# ===========================================================================
ws8 = wb.create_sheet("8. Ennuste 2026-2028")
month_sheet_intro(ws8, "ENNUSTE 2026–2028",
    "Jatkoennuste tuleville kuukausille. Perustana välilehden 2 elatustarve, johon lisätään elatusapuindeksi/inflaatio. "
    "Kolme skenaariota (kertoimet Oletukset-välilehdeltä): konservatiivinen, perus, korkeampi kustannustaso.")
set_widths(ws8, {"A": 12, "B": 12, "C": 20, "D": 20, "E": 20, "F": 22, "G": 22})
headers8 = ["Kuukausi", "Lapsen ikä (v)", "Perus elatustarve €/kk\n(indeksoitu)",
            "Konservatiivinen €/kk", "Perusskenaario €/kk", "Korkeampi €/kk", "Tulokehitys-oletus (info)"]
for i, h in enumerate(headers8):
    style_header(ws8.cell(row=HEADER_ROW, column=i+1, value=h))
ws8.row_dimensions[HEADER_ROW].height = 44

# Ennustejakso: nyt+1 ... loppu, kuukausittain. Lasketaan max 48 riviä.
for i in range(N_MONTHS):
    row = FIRST_DATA + i
    if i == 0:
        ws8.cell(row=row, column=1, value=f"=EDATE({P['nyt']},1)")
    else:
        ws8.cell(row=row, column=1, value=f"=EDATE(A{row-1},1)")
    a = ws8.cell(row=row, column=1); a.number_format="mm/yyyy"; a.border=border
    b = ws8.cell(row=row, column=2, value=f"=YEARFRAC({P['syntyma']},A{row})")
    b.number_format="0.0"; b.border=border
    # perus elatustarve: lähtötaso-ramppi (sama kaava kuin väl.2) * (1+indeksi)^(vuosia alusta)
    months_since = f"DATEDIF({P['alku']},A{row},\"m\")"
    base = (f"({P['tarve_alku']}+({P['tarve_loppu']}-{P['tarve_alku']})*MIN(1,{months_since}/{P['tarve_ramppi']}))")
    years_since = f"(DATEDIF({P['alku']},A{row},\"m\")/12)"
    indexed = f"={base}*(1+{P['indeksi']})^{years_since}"
    c = ws8.cell(row=row, column=3, value=indexed); c.number_format=EUR; c.border=border; fill(c, CALC)
    # skenaariot
    d = ws8.cell(row=row, column=4, value=f"=C{row}*{P['sken_kons']}"); d.number_format=EUR; d.border=border; fill(d, CALC)
    e = ws8.cell(row=row, column=5, value=f"=C{row}*{P['sken_perus']}"); e.number_format=EUR; e.border=border; fill(e, CALC)
    f = ws8.cell(row=row, column=6, value=f"=C{row}*{P['sken_korkea']}"); f.number_format=EUR; f.border=border; fill(f, CALC)
    g = ws8.cell(row=row, column=7, value="" if i>0 else "Tulot kasvavat oletuksella, ks. Oletukset"); g.border=border; fill(g, INPUT)

# rajataan ennuste päättymään 'loppu' jälkeen tyhjäksi: lisätään huomautus
ws8.cell(row=LAST_DATA+2, column=1,
    value="Huom: rivit jatkuvat 48 kk eteenpäin nykyhetkestä. Ohita rivit, jotka menevät 'Ennusteen loppu' -päivämäärän yli.").font = Font(italic=True, size=9, color="595959")
ws8.merge_cells(f"A{LAST_DATA+2}:G{LAST_DATA+2}")

# ennustekaavio
chart8 = LineChart()
chart8.title = "Ennuste 2026–2028: skenaariot €/kk"
chart8.style = 12; chart8.y_axis.title="€/kk"; chart8.x_axis.title="Kuukausi"
d8 = Reference(ws8, min_col=4, max_col=6, min_row=HEADER_ROW, max_row=FIRST_DATA+35)
c8 = Reference(ws8, min_col=1, min_row=FIRST_DATA, max_row=FIRST_DATA+35)
chart8.add_data(d8, titles_from_data=True)
chart8.set_categories(c8)
chart8.height=9; chart8.width=20
ws8.add_chart(chart8, "I6")

# ---------------------------------------------------------------------------
# Selite-laatikko Oletukset-välilehdelle (värikoodit)
# ---------------------------------------------------------------------------
lr = oletukset_last + 2
ws.merge_cells(f"B{lr}:D{lr}"); ws[f"B{lr}"]="Värikoodit"; style_section(ws[f"B{lr}"]); lr+=1
fill(ws[f"B{lr}"], INPUT); ws[f"B{lr}"].border=border
ws[f"C{lr}"]="Keltainen = täytettävä / muokattava oletus"; ws[f"C{lr}"].font=Font(size=9); lr+=1
fill(ws[f"B{lr}"], CALC); ws[f"B{lr}"].border=border
ws[f"C{lr}"]="Vihreä = laskennallinen (kaava, älä muokkaa käsin)"; ws[f"C{lr}"].font=Font(size=9)

# ---------------------------------------------------------------------------
out = "/home/user/alpo-p/Lapsen_elatustarve_malli.xlsx"
wb.save(out)
print("Saved:", out)
