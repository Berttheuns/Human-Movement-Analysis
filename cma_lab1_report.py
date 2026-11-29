"""
Maakt het Word-verslag CMA_Lab1_verslag_v2.docx.
Eerst wordt cma_lab1_analysis.py uitgevoerd (import), daarna worden de
figuren en getallen in het verslag gezet.
"""

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt

import cma_lab1_analysis as ana

t = ana.tabel          # resultaten per stap
OUT = ana.OUT


def g(x, d=1):
    """Getal met komma als decimaalteken."""
    return f"{x:.{d}f}".replace(".", ",").replace("-", "−")


def gem(kolom, d=1):
    """Gemiddelde ± standaardafwijking over alle stappen."""
    return f"{g(t[kolom].mean(), d)} ± {g(t[kolom].std(), d)}"


doc = Document()
doc.styles["Normal"].font.name = "Calibri"
doc.styles["Normal"].font.size = Pt(11)
for s in doc.sections:
    s.left_margin = s.right_margin = Cm(2.2)


def tekst(*alineas):
    for a in alineas:
        p = doc.add_paragraph(a)
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY


def opsomming(*punten):
    for p in punten:
        doc.add_paragraph(p, style="List Bullet")


def figuur(bestand, onderschrift):
    doc.add_picture(str(OUT / bestand), width=Cm(16))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(onderschrift)
    r.italic = True
    r.font.size = Pt(9)


def tabel(koppen, rijen, onderschrift):
    p = doc.add_paragraph()
    r = p.add_run(onderschrift)
    r.italic = True
    r.font.size = Pt(9)
    tb = doc.add_table(rows=1, cols=len(koppen))
    tb.style = "Light Grid Accent 1"
    for i, k in enumerate(koppen):
        tb.rows[0].cells[i].text = k
    for rij in rijen:
        cellen = tb.add_row().cells
        for i, waarde in enumerate(rij):
            cellen[i].text = str(waarde)
    for rij in tb.rows:
        for c in rij.cells:
            for run in c.paragraphs[0].runs:
                run.font.size = Pt(9)
    doc.add_paragraph()


# ======================================================================
titel = doc.add_paragraph()
titel.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = titel.add_run("CMA Lab 1 – 2D-analyse van voet en enkel tijdens het wandelen")
r.bold = True
r.font.size = Pt(16)
p = doc.add_paragraph("Groep L1G1 – Namen: ……………………………………")
p.alignment = WD_ALIGN_PARAGRAPH.CENTER

# ----------------------------------------------------------------------
doc.add_heading("1. Meting en verwerking van de data", level=1)
tekst(
    "Op het rechterbeen werden vier markers geplaatst: RKNE op de laterale femurcondyl "
    "(geschatte flexie-extensie-as van de knie), RANK op de laterale malleolus, RHEE op "
    "de achterkant van de calcaneus (ongeveer 1,5 cm boven de grond) en RTOE op de "
    "voetrug ter hoogte van het midden van metatarsaal 2. Eerst werd een statische trial "
    "opgenomen waarin de proefpersoon rechtop stond (L1G1A02), daarna drie looptrials "
    "(L1G1A03, L1G1A04 en L1G1A05) waarin de proefpersoon in de richting van de "
    "positieve Y-as wandelde.",

    "Omdat de opdracht om een 2D-analyse in het sagittale vlak vraagt, gebruiken we "
    "alleen de Y-coördinaat (voor-achter, de looprichting) en de Z-coördinaat "
    "(verticaal). De X-coördinaat (links-rechts) wordt niet gebruikt. Alle "
    "berekeningen gebeuren dus alsof we de proefpersoon van opzij filmen.",

    "Markerdata bevatten altijd wat meetruis. Omdat we later snelheden en "
    "versnellingen berekenen (afgeleiden), wordt die ruis versterkt. Daarom filteren we "
    "eerst alle coördinaten met een laagdoorlaatfilter (Butterworth, 4e orde, 6 Hz). "
    "Wandelbewegingen bevatten vrijwel geen informatie boven 6 Hz, dus de echte "
    "beweging blijft behouden. Het filter wordt voor- en achterwaarts toegepast, zodat "
    "de curves niet in de tijd verschuiven.",

    "De samplefrequentie staat niet in het Excelbestand. We gingen uit van 100 Hz. "
    f"Daarmee vinden we een stridetijd van {gem('stride_s', 2)} s en een stridelengte "
    f"van {gem('stridelengte_m', 2)} m, wat een loopsnelheid van ongeveer "
    f"{g(t['stridelengte_m'].mean() / t['stride_s'].mean(), 2)} m/s geeft. Dat is een "
    "normale comfortabele wandelsnelheid, wat de aanname ondersteunt.",

    "Elke looptrial bevat niet één, maar vier à vijf stappen van het rechterbeen. We "
    "analyseren alle stappen waarvan zowel het begin (IC) als het einde (FC) van de "
    f"stancefase in de opname valt. Dat zijn er {len(t)} in totaal.",
)

# ----------------------------------------------------------------------
doc.add_heading("2. Oefening 1 – Initial en final contact", level=1)
doc.add_heading("Methode", level=2)
tekst(
    "Initial contact (IC) is het moment waarop de voet de grond raakt; bij normaal "
    "wandelen is dat met de hiel. Final contact (FC) is het moment waarop de voet de "
    "grond verlaat, met de tenen. Tussen IC en FC staat de voet op de grond "
    "(stancefase), daarna volgt de zwaaifase (swing).",

    "IC: op het einde van de swing beweegt de hiel snel naar beneden. Zodra de hiel de "
    "grond raakt, kan hij niet verder zakken. Het laagste punt van de hielmarker (RHEE) "
    "nemen we daarom als IC. Om te vermijden dat kleine dipjes tijdens de stance ook als "
    "IC worden gezien, tellen we een minimum enkel mee als de hiel in de 20 frames "
    "ervoor minstens 1 cm hoger zat, dus echt aan het landen was.",

    "FC: hiervoor kunnen we niet gewoon wachten tot de teenmarker omhoog gaat. RTOE zit "
    "op de voetrug en niet op de teentop. Wanneer de hiel loskomt, kantelt de voet rond "
    "de metatarsaalkoppen en gaat de marker al omhoog terwijl de tenen nog op de grond "
    "staan. Een eerste poging met een drempel op de hoogte van RTOE (1 cm boven de "
    "stand) gaf daardoor een te korte stancefase van ongeveer 54 %. We gebruikten daarom "
    "de voorwaartse versnelling van de teenmarker: zolang de tenen de grond raken, wordt "
    "de voet tegengehouden. Zodra ze loskomen, schiet de voet naar voren de swing in. "
    "Het frame met de grootste voorwaartse versnelling (gezocht tussen 40 en 80 frames "
    "na IC) nemen we als FC. Deze methode komt uit Hreljac & Marshall (2000).",
)
doc.add_heading("Resultaten", level=2)
figuur("fig_oef1_contacten.png",
       "Figuur 1 – Hoogte van de hielmarker (RHEE) en teenmarker (RTOE) in de drie "
       "looptrials. Zwarte stippellijn = initial contact, groene stippellijn = final contact.")
tekst(
    "In figuur 1 zie je het typische patroon van de markers. Tijdens de stance liggen "
    "beide markers laag en ongeveer constant. Op het einde van de stance komt eerst de "
    "hiel los: de blauwe curve stijgt al vóór FC, terwijl de tenen nog op de grond staan. "
    "Bij FC begint ook de teenmarker snel te stijgen. In de swing gaat de hiel tot "
    "ongeveer 25 cm omhoog, de teenmarker tot ongeveer 14 cm. Het kleine bultje in de "
    "teencurve vlak voor IC komt doordat de tenen omhoog gaan om de hiel eerst te laten "
    "landen. De IC-lijnen vallen telkens samen met het laagste punt van de hiel.",
)
rijen = [[r.trial, r.stap, g(r.IC_s, 2), g(r.FC_s, 2), f"{r.IC_frame} / {r.FC_frame}",
          g(r.stance_s, 2), "–" if r.stride_s != r.stride_s else g(r.stride_s, 2),
          "–" if r.stance_pct != r.stance_pct else g(r.stance_pct)]
         for r in t.itertuples()]
tabel(["Trial", "Stap", "IC (s)", "FC (s)", "Frame IC / FC", "Stance (s)",
       "Stride (s)", "Stance (%)"], rijen,
      "Tabel 1 – IC en FC per stap. Tijd gemeten vanaf het begin van de trial. "
      "Stride = tijd tot de volgende IC van hetzelfde been.")
tekst(
    f"Over alle stappen duurt de stancefase {gem('stance_s', 2)} s en een volledige "
    f"gangcyclus (stride) {gem('stride_s', 2)} s. De voet staat dus "
    f"{gem('stance_pct')} % van de gangcyclus op de grond en is de rest van de tijd "
    "in de swing. In de literatuur wordt voor normaal wandelen ongeveer 60 % stance en "
    "40 % swing opgegeven, dus onze waarden zijn realistisch. De verschillen tussen de "
    "drie trials zijn klein; in L1G1A04 is de stancefase iets langer "
    f"({g(t[t.trial == 'L1G1A04'].stance_pct.mean())} %), mogelijk omdat de proefpersoon "
    "daar iets trager wandelde.",
)

# ----------------------------------------------------------------------
doc.add_heading("3. Oefening 2 – Voet-vloerhoek", level=1)
doc.add_heading("Methode", level=2)
tekst(
    "We stellen de voet voor als een rechte lijn van de hielmarker (RHEE) naar de "
    "teenmarker (RTOE). De hoek van die lijn met de vloer volgt uit de verschillen in "
    "hoogte en in voorwaartse positie tussen de twee markers:",
)
p = doc.add_paragraph("hoek = atan2( Z_TOE − Z_HEE ,  Y_TOE − Y_HEE )")
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
tekst(
    "Staan de tenen hoger dan de hiel (zoals bij hielcontact), dan is het "
    "hoogteverschil positief en dus ook de hoek. Staat de hiel hoger (zoals bij de "
    "push-off), dan wordt de hoek negatief. Zo krijgen we meteen het gevraagde teken.",

    "De lijn tussen de twee markers is echter niet hetzelfde als de zool. RHEE zit "
    "ongeveer 1,5 cm boven de grond, maar RTOE zit op de voetrug en dus een stuk hoger. "
    "Daardoor maakt de markerlijn zelfs bij een platte voet al een positieve hoek met de "
    f"vloer. In de statische trial is dat {g(ana.VOET_OFFSET)}°. We nemen aan dat de "
    "voet tijdens het stilstaan plat op de grond staat, dus dat de echte hoek tussen zool "
    "en vloer daar 0° is. Die 11,6° is dus een vaste fout door de markerplaatsing, en "
    "die trekken we bij alle looptrials af:",
)
p = doc.add_paragraph("voet-vloerhoek = hoek − hoek in stand")
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
doc.add_heading("Resultaten", level=2)
figuur("fig_oef2_voet_vloer.png",
       "Figuur 2 – Voet-vloerhoek in de drie looptrials (positief = tenen omhoog, "
       "negatief = hiel omhoog). Zwarte stippellijn = IC, groene stippellijn = FC. "
       "De gekleurde vlakken zijn de drie rockers (zie oefening 4).")
tekst(
    "Het verloop van de voet-vloerhoek is in elke stap hetzelfde en laat zich in "
    "vier delen beschrijven:",
)
opsomming(
    f"Bij IC staan de tenen omhoog: de voet-vloerhoek is {gem('voetvloer_IC')}°. "
    "De hiel raakt dus eerst de grond.",
    "Kort na IC zakt de voorvoet naar de grond en daalt de hoek snel naar 0°.",
    "Daarna blijft de hoek een tijd rond 0°: de voet staat plat op de grond terwijl "
    "het lichaam erover naar voren beweegt. De hoek is hier niet exact 0° maar ongeveer "
    "1°, wat binnen de nauwkeurigheid van de methode valt.",
    "Vervolgens komt de hiel los en wordt de hoek steeds negatiever, tot "
    f"{gem('voetvloer_FC')}° bij FC. De voet staat dan bijna 60° schuin, met enkel de "
    "tenen nog op de grond.",
)
tekst(
    "Na FC, in de swing, draait de voet terug: de hoek gaat van sterk negatief naar "
    "ongeveer +18° vlak voor de volgende IC. De drie trials geven bijna dezelfde "
    "curves, wat aantoont dat het looppatroon van de proefpersoon heel consistent is.",
)

# ----------------------------------------------------------------------
doc.add_heading("4. Oefening 3 – Enkelhoek", level=1)
doc.add_heading("Methode", level=2)
tekst(
    "Voor de enkelhoek hebben we naast de voet ook het onderbeen nodig. De tibia "
    "stellen we voor als de lijn van de enkelmarker (RANK) naar de kniemarker (RKNE). "
    "De hoek van die lijn met de vloer berekenen we op dezelfde manier als bij de voet. "
    "De hoek tussen tibia en zool is dan het verschil tussen de tibiahoek en de "
    "voet-vloerhoek.",

    "Volgens de opdracht moet de enkel 0° zijn als de zool loodrecht (90°) op de tibia "
    "staat. Dorsiflexie (tenen richting scheenbeen) is positief en plantairflexie "
    "(tenen naar beneden) is negatief. Bij dorsiflexie wordt de hoek tussen tibia en "
    "zool kleiner dan 90°, bij plantairflexie groter. Daarom nemen we:",
)
p = doc.add_paragraph("enkelhoek = (hoek tibia-zool in neutrale stand) − (hoek tibia-zool)")
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
doc.add_heading("Hoe bepalen we de neutrale stand?", level=2)
tekst(
    "De eenvoudigste keuze zou zijn om voor de neutrale stand gewoon 90° te nemen. Dat "
    "werkt hier niet goed, omdat de lijn RANK–RKNE niet precies de lange as van de "
    "tibia is. De laterale malleolus hoort bij de fibula en ligt achter het midden van "
    "de enkel, en de kniemarker is maar een schatting van de knie-as. In de statische "
    f"trial maakt de markerlijn van de tibia een hoek van {g(ana.TIBIA_STAND)}° met de "
    f"vloer, dus {g(90 - ana.TIBIA_STAND)}° voorovergekanteld. Met 90° als referentie "
    f"zou de proefpersoon tijdens het rechtop staan al {g(90 - ana.TIBIA_STAND)}° "
    "dorsiflexie hebben, wat niet realistisch is.",

    "Daarom gebruiken we de statische trial als referentie. We nemen aan dat de "
    "proefpersoon daar met de voet plat en de enkel in neutrale stand stond, dus met de "
    "zool loodrecht op de echte tibia-as. De hoek tussen de markerlijnen in stand "
    f"({g(ana.TIBIA_STAND)}°) stelt dan de ‘90°’ voor en krijgt de waarde 0°. Het nadeel van deze keuze "
    "is dat de neutrale stand afhangt van hoe de proefpersoon stond: leunde die een "
    "beetje naar voren of achteren, dan verschuift de hele enkelcurve met die paar graden.",
)
doc.add_heading("Resultaten", level=2)
figuur("fig_oef3_enkel.png",
       "Figuur 3 – Enkelhoek in de drie looptrials (dorsiflexie +, plantairflexie −). "
       "Zwarte stippellijn = IC, groene stippellijn = FC, gekleurde vlakken = rockers.")
tekst("Ook de enkelhoek volgt in elke stap hetzelfde patroon:")
opsomming(
    f"Bij IC staat de enkel in lichte plantairflexie ({gem('enkel_IC')}°).",
    "Direct na IC gaat de enkel verder in plantairflexie tot "
    f"{gem('enkel_min_rocker1')}°. Dat is de voet die naar de grond zakt.",
    "Zodra de voet plat staat, beweegt het onderbeen naar voren over de voet. De "
    "enkel gaat daardoor geleidelijk in dorsiflexie, tot een maximum van "
    f"{gem('enkel_max_DF')}° rond het moment dat de hiel loskomt.",
    "Daarna volgt de push-off: de enkel strekt snel tot een plantairflexie van "
    f"{gem('enkel_max_PF')}° rond FC.",
    "In de swing gaat de enkel terug naar ongeveer −3° zodat de tenen niet over de "
    "grond slepen.",
)
tekst(
    "De vorm van deze curve komt goed overeen met het normale enkelpatroon uit de "
    "literatuur. De waarden liggen wel enkele graden lager: normaal is de enkel bij IC "
    "ongeveer neutraal en bereikt hij zo’n 10° dorsiflexie. Waarschijnlijk komt dat "
    "door de neutrale referentie: als de proefpersoon in stand een paar graden in "
    "dorsiflexie stond, schuift de hele curve evenveel naar beneden. De totale "
    "bewegingsuitslag tijdens de stance, van maximale dorsiflexie tot maximale "
    f"plantairflexie (ongeveer {g((t.enkel_max_DF - t.enkel_max_PF).mean(), 0)}°), "
    "hangt niet af van die keuze en is wel vergelijkbaar met de literatuur.",
)

# ----------------------------------------------------------------------
doc.add_heading("5. Oefening 4 – De drie rockers", level=1)
tekst(
    "Tijdens de stancefase rolt de voet af over drie draaipunten na elkaar: eerst de "
    "hiel, dan de enkel en tenslotte de voorvoet. Dat noemen we de drie rockers. Ze "
    "zorgen ervoor dat het lichaam vloeiend over de voet naar voren kan bewegen.",

    "Omdat de voet-vloerhoek rechtstreeks toont of de voet op de hiel staat, plat ligt "
    "of op de voorvoet staat, gebruiken we die om de grenzen te bepalen. We gebruiken "
    "een marge van 2° om de kleine restafwijking (de voet is nooit exact 0°) op te "
    "vangen:",
)
opsomming(
    "1e rocker (heel rocker): van IC tot het moment dat de voet-vloerhoek onder +2° "
    "zakt (foot flat). De voet draait rond de hiel naar de grond. In de enkelcurve zie "
    "je hier de plantairflexie direct na IC. De tibialis anterior remt deze beweging "
    "af (excentrische contractie), zodat de voet niet op de grond klapt.",
    "2e rocker (ankle rocker): van foot flat tot de voet-vloerhoek onder −2° zakt "
    "(heel off). De voet ligt plat en het onderbeen draait over de enkel naar voren. "
    "In de enkelcurve stijgt de dorsiflexie. Soleus en gastrocnemius remmen het "
    "onderbeen af (excentrisch), zodat het lichaam niet te snel naar voren valt.",
    "3e rocker (forefoot rocker): van heel off tot FC. De hiel komt los en de voet "
    "draait rond de metatarsaalkoppen. De enkel gaat snel in plantairflexie: de kuitspieren "
    "duwen het lichaam af en naar voren (push-off).",
)
rijen = []
for trial, d in t.groupby("trial"):
    rijen.append([trial] + [f"{g(d[k].mean())} ± {g(d[k].std())}"
                            for k in ["rocker1_pct", "rocker2_pct", "rocker3_pct"]])
rijen.append(["Alle stappen", gem("rocker1_pct"), gem("rocker2_pct"), gem("rocker3_pct")])
tabel(["Trial", "1e rocker (% stance)", "2e rocker (% stance)", "3e rocker (% stance)"],
      rijen, "Tabel 2 – Duur van elke rocker als percentage van de stancefase "
             "(gemiddelde ± standaardafwijking).")
tekst(
    f"De 1e rocker is kort: ongeveer {g(t.rocker1_pct.mean(), 0)} % van de stance, of "
    f"zo’n {g(t.rocker1_pct.mean() / 100 * t.stance_s.mean() * 1000, 0)} ms. De 2e en 3e "
    "rocker duren elk ongeveer 40 %. In figuur 3 valt op dat de maximale dorsiflexie "
    "niet exact op de grens tussen de 2e en 3e rocker ligt, maar net erna. De hiel komt "
    "dus al los terwijl het onderbeen nog even verder naar voren kantelt. Dat is ook "
    "zo bij normaal wandelen: de hiel komt los in terminal stance, en pas daarna begint "
    "de eigenlijke push-off.",
)

# ----------------------------------------------------------------------
doc.add_heading("6. Aannames van het model", level=1)
opsomming(
    "2D in plaats van 3D: we projecteren alles op het Y-Z-vlak. Als de voet naar buiten "
    "gedraaid staat of de proefpersoon niet perfect langs de Y-as wandelt, kloppen de "
    "hoeken niet helemaal.",
    "De voet is één star segment. In werkelijkheid buigen de tenen in de MTP-gewrichten "
    "tijdens de 3e rocker. Die buiging wordt hier gezien als beweging van de hele voet.",
    "De markers stellen de botten voor. RHEE–RTOE is een benadering van de zool en "
    "RANK–RKNE van de tibia-as. Kleine verschillen in plaatsing en het verschuiven van "
    "de huid over het bot geven fouten van enkele graden.",
    "In de statische trial staat de voet plat en is de enkel neutraal. Daarop zijn "
    "zowel de voet-vloerhoek als de enkelhoek gebaseerd.",
    "IC en FC zijn geschat uit de markerbewegingen. Met een krachtplaat zouden ze "
    "nauwkeuriger zijn; de afwijking is waarschijnlijk enkele frames.",
    "De samplefrequentie is 100 Hz. Als die anders is, veranderen de tijden in "
    "seconden, maar niet de hoeken en de percentages.",
)

# ----------------------------------------------------------------------
doc.add_heading("7. Link met klinische metingen", level=1)
tekst(
    "Enkelhoek en spierlengte van de kuit. In workstation 1 werd de passieve dorsiflexie "
    "gemeten met gestrekte knie (lengte van de gastrocnemius) en met gebogen knie "
    "(lengte van de soleus). Die metingen hangen rechtstreeks samen met de 2e rocker. "
    "Op het einde van de 2e rocker staat de knie bijna gestrekt en heeft de enkel zijn "
    "maximale dorsiflexie nodig. De gastrocnemius loopt over de knie én de enkel, dus "
    "als die te kort is, wordt de dorsiflexie vooral in deze fase beperkt. Een korte "
    "soleus beperkt de dorsiflexie ongeacht de kniestand. Bij een verkorte kuit zie je "
    "in de enkelcurve minder dorsiflexie, komt de hiel te vroeg los, en in ernstige "
    "gevallen landt de patiënt op de voorvoet (teenlopen of equinus).",

    "Voet-vloerhoek en hielcontact. De voet-vloerhoek bij IC toont of de 1e rocker "
    "aanwezig is. Bij een gezond gangpatroon is die duidelijk positief (hier ongeveer "
    "16°). Bij equinus of spasticiteit is de hoek bij IC rond 0° of negatief, omdat de "
    "voet plat of met de voorvoet neerkomt. Bij een zwakke tibialis anterior (bv. "
    "drop foot) klapt de voet na IC te snel op de grond en hangen de tenen in de swing "
    "te laag.",

    "Hamstrings en heup. Korte hamstrings (een grote popliteale hoek) zorgen ervoor dat "
    "de knie op het einde van de swing niet volledig kan strekken. De voet komt dan "
    "minder ver naar voren en de hoek bij hielcontact is kleiner. De passieve "
    "heuprotaties bepalen mee hoeveel de voet naar binnen of buiten draait tijdens het "
    "wandelen. Dat is belangrijk voor dit 2D-model: hoe meer de voet uit het sagittale "
    "vlak draait, hoe minder betrouwbaar de berekende hoeken zijn.",
)

doc.add_heading("Referentie", level=2)
tekst("Hreljac, A., & Marshall, R. N. (2000). Algorithms to determine event timing during "
      "normal walking using kinematic data. Journal of Biomechanics, 33(6), 783–786.")

doc.core_properties.author = ""
doc.save(ana.ROOT / "CMA_Lab1_verslag_v2.docx")
print("Verslag opgeslagen:", ana.ROOT / "CMA_Lab1_verslag_v2.docx")
