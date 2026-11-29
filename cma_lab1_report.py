"""
Builds the Word report CMA_Lab1_report.docx (English).
cma_lab1_analysis.py is run first (import); its figures and numbers are used here.
"""

from xml.sax.saxutils import escape

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.shared import Cm, Pt

import cma_lab1_analysis as ana

t = ana.tabel          # results per step
OUT = ana.OUT


def g(x, d=1):
    return f"{x:.{d}f}".replace("-", "−")


def avg(column, d=1):
    """Mean ± standard deviation over all steps."""
    return f"{g(t[column].mean(), d)} ± {g(t[column].std(), d)}"


# ---------------------------------------------------------------- equations
# Small helpers that write Word equations (OMML), so the formulas appear in
# Word's own equation boxes.
M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'


def r(text, upright=False):
    sty = '<m:rPr><m:sty m:val="p"/></m:rPr>' if upright else ""
    return f'<m:r>{sty}<m:t xml:space="preserve">{escape(text)}</m:t></m:r>'


def sub(base, index):
    return f"<m:sSub><m:e>{r(base)}</m:e><m:sub>{r(index, True)}</m:sub></m:sSub>"


def atan2(a, b):
    return ('<m:func><m:fName>' + r("atan2", True) + '</m:fName><m:e>'
            '<m:d><m:dPr><m:sepChr m:val=","/></m:dPr>'
            f'<m:e>{a}</m:e><m:e>{b}</m:e></m:d></m:e></m:func>')


def frac(num, den):
    return f"<m:f><m:num>{num}</m:num><m:den>{den}</m:den></m:f>"


def equation(content):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p._p.append(parse_xml(f"<m:oMathPara {M}><m:oMath>{content}</m:oMath></m:oMathPara>"))


# ---------------------------------------------------------------- layout helpers
doc = Document()
doc.styles["Normal"].font.name = "Calibri"
doc.styles["Normal"].font.size = Pt(11)
for s in doc.sections:
    s.left_margin = s.right_margin = Cm(2.2)


def text(*paragraphs):
    for a in paragraphs:
        doc.add_paragraph(a).alignment = WD_ALIGN_PARAGRAPH.JUSTIFY


def bullets(*items):
    for i in items:
        doc.add_paragraph(i, style="List Bullet")


def figure(file, caption):
    doc.add_picture(str(OUT / file), width=Cm(16))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(caption)
    run.italic = True
    run.font.size = Pt(9)


def table(headers, rows, caption):
    p = doc.add_paragraph()
    run = p.add_run(caption)
    run.italic = True
    run.font.size = Pt(9)
    tb = doc.add_table(rows=1, cols=len(headers))
    tb.style = "Light Grid Accent 1"
    for i, h in enumerate(headers):
        tb.rows[0].cells[i].text = h
    for row in rows:
        cells = tb.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = str(v)
    for row in tb.rows:
        for c in row.cells:
            for run in c.paragraphs[0].runs:
                run.font.size = Pt(9)
    doc.add_paragraph()


# ======================================================================
title = doc.add_paragraph()
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = title.add_run("CMA Lab 1 – 2D analysis of the foot and ankle during walking")
run.bold = True
run.font.size = Pt(16)
p = doc.add_paragraph("Group L1G1 – Names: ……………………………………")
p.alignment = WD_ALIGN_PARAGRAPH.CENTER

# ----------------------------------------------------------------------
doc.add_heading("1. Measurement and data processing", level=1)
text(
    "Four markers were placed on the right leg: RKNE on the lateral condyle of the knee "
    "(estimated flexion/extension axis), RANK on the tip of the lateral malleolus, RHEE "
    "on the most posterior mid-point of the calcaneus (about 1.5 cm above the floor) and "
    "RTOE on the dorsum of the forefoot, midway along the 2nd metatarsal. First a static "
    "trial was recorded with the subject standing upright (L1G1A02), followed by three "
    "walking trials (L1G1A03, L1G1A04 and L1G1A05) in which the subject walked in the "
    "positive Y direction.",

    "Since the assignment asks for a 2D analysis in the sagittal plane, only the "
    "Y coordinate (anterior-posterior, walking direction) and the Z coordinate "
    "(vertical) are used.",

    "Marker data always contain some measurement noise. Because velocities and "
    "accelerations (derivatives) are calculated later, this noise is amplified. All "
    "coordinates were therefore first filtered with a low-pass filter (4th-order "
    "Butterworth, 6 Hz). Walking contains almost no information above 6 Hz, so the real "
    "movement is preserved. The filter is applied forwards and backwards, so the curves "
    "are not shifted in time. This filter setting was suggested by an AI assistant "
    "(Anthropic) and checked against common practice in gait analysis.",
)
speeds = []
rows = []
for sheet, (d, _) in ana.resultaten.items():
    duration = d["tijd"].iloc[-1]
    distance = (d["KNE_Y"].iloc[-1] - d["KNE_Y"].iloc[0]) / 1000
    speeds.append(distance / duration)
    rows.append([sheet, g(duration, 2), g(distance, 2), g(distance / duration, 2)])
text(
    "The sampling frequency is not given in the Excel file; we assumed 100 Hz. With "
    "this value we calculated, for each trial, the total recording time and the "
    "distance travelled in the Y direction (displacement of the knee marker). This "
    f"gives an average walking speed of {g(sum(speeds) / 3, 2)} m/s, which is a normal "
    "comfortable walking speed and supports the assumption.",
)
table(["Trial", "Recording time (s)", "Distance in Y (m)", "Walking speed (m/s)"], rows,
      "Table 1 – Recording time and distance travelled per trial (assuming 100 Hz).")
text(
    "Each walking trial contains not one but four to five steps of the right leg. All "
    "steps for which both the start (IC) and the end (FC) of the stance phase lie "
    f"within the recording were analysed, {len(t)} steps in total.",
)

# ----------------------------------------------------------------------
doc.add_heading("2. Exercise 1 – Initial and final contact", level=1)
doc.add_heading("Method", level=2)
text(
    "Initial contact (IC) is the moment the foot touches the ground; in normal walking "
    "this happens with the heel. Final contact (FC) is the moment the foot leaves the "
    "ground with the toes. Between IC and FC the foot is on the ground (stance phase), "
    "after which the swing phase follows.",

    "IC: at the end of swing the heel moves down quickly. Once the heel touches the "
    "ground it cannot go any lower, so the lowest point of the heel marker (RHEE) is "
    "taken as IC. To prevent small dips during stance from being detected as IC, a "
    "minimum only counts if the heel was at least 1 cm higher in the 20 frames before, "
    "i.e. when the foot was really landing.",

    "FC: here we cannot simply wait until the toe marker rises. RTOE is placed on the "
    "dorsum of the foot, not on the tip of the toes. When the heel comes off the ground, "
    "the foot rotates around the metatarsal heads and the marker already rises while the "
    "toes are still on the floor. A first attempt with a height threshold on RTOE (1 cm "
    "above standing height) gave poor results. We therefore used the forward "
    "acceleration of the toe marker: as long as the toes touch the ground, the foot is "
    "held back; as soon as they leave the ground, the foot accelerates forward into the "
    "swing. The frame with the largest forward acceleration (searched between 40 and 80 "
    "frames after IC) is taken as FC. This approach was suggested by an AI assistant "
    "(Anthropic) and is based on the kinematic event-detection algorithms of Hreljac and "
    "Marshall (2000), who determined toe-off from the horizontal acceleration of a toe "
    "marker.",
)
doc.add_heading("Results", level=2)
figure("fig_oef1_contacten.png",
       "Figure 1 – Height of the heel marker (RHEE) and toe marker (RTOE) in the three "
       "walking trials. Black dashed line = initial contact, green dotted line = final contact.")
text(
    "During stance both markers stay low and almost constant. At the end of stance "
    "the heel lifts first, while the toes are still on the ground; at FC the toe marker "
    "also starts to rise quickly. The IC lines coincide with the lowest point of the heel.",

    "These events are an approximation based on marker kinematics only. Our FC point "
    "may lie slightly too late, i.e. already a little into the swing, but without a "
    "force plate this is difficult to verify.",
)
rows = [[r_.trial, r_.stap, g(r_.IC_s, 2), g(r_.FC_s, 2)] for r_ in t.itertuples()]
table(["Trial", "Step", "IC (s)", "FC (s)"], rows,
      "Table 2 – IC and FC per step, time measured from the start of the trial.")
text(
    f"Over all steps the stance phase lasts {avg('stance_s', 2)} s and a full gait "
    f"cycle (stride) {avg('stride_s', 2)} s. The stance phase is calculated as:",
)
equation(r("stance (%) = ", True) + frac(sub("t", "FC") + r(" − ") + sub("t", "IC"),
                                   sub("t", "IC,next") + r(" − ") + sub("t", "IC"))
         + r(" × 100"))
text(
    f"The foot is on the ground for {avg('stance_pct')} % of the gait cycle. In the "
    "literature about 60 % stance and 40 % swing is reported for normal walking, so our "
    "values are realistic. Differences between the three trials are small; in L1G1A04 "
    f"stance is slightly longer ({g(t[t.trial == 'L1G1A04'].stance_pct.mean())} %), "
    "possibly because the subject walked a little slower in this trial.",
)

# ----------------------------------------------------------------------
doc.add_heading("3. Exercise 2 – Foot-floor angle", level=1)
doc.add_heading("Method", level=2)
text(
    "The foot is represented by a straight line from the heel marker (RHEE) to the toe "
    "marker (RTOE). The angle of this line with the floor follows from the difference "
    "in height and in forward position between the two markers:",
)
equation(sub("θ", "foot") + r(" = ")
         + atan2(sub("Z", "TOE") + r(" − ") + sub("Z", "HEE"),
                 sub("Y", "TOE") + r(" − ") + sub("Y", "HEE")))
text(
    "When the toes are higher than the heel (as at heel contact), the height difference "
    "and therefore the angle are positive. When the heel is higher (as at push-off), the "
    "angle becomes negative. This directly gives the required sign convention.",

    "However, the line between the two markers is not the same as the sole. RHEE is "
    "about 1.5 cm above the floor, but RTOE sits on the dorsum of the foot and is "
    "therefore higher. Because of this, the marker line already makes a positive angle "
    "with the floor when the foot is flat: in the static trial this is "
    f"{g(ana.VOET_OFFSET)}°. We assume that the foot is flat on the floor while "
    "standing, so that the real angle between sole and floor is 0° there. These "
    f"{g(ana.VOET_OFFSET)}° are thus a constant error caused by marker placement and are "
    "subtracted in all walking trials:",
)
equation(sub("θ", "foot-floor") + r(" = ") + sub("θ", "foot") + r(" − ")
         + sub("θ", "foot,static"))
doc.add_heading("Results", level=2)
figure("fig_oef2_voet_vloer.png",
       "Figure 2 – Foot-floor angle in the three walking trials (positive = toes up, "
       "negative = heel up). Black dashed line = IC, green dotted line = FC. The coloured "
       "areas are the three rockers (see exercise 4).")
text("The foot-floor angle follows the same pattern in every step:")
bullets(
    f"At IC the toes are up: the foot-floor angle is {avg('voetvloer_IC')}°, so the "
    "heel touches the ground first. This is the start of the first rocker.",
    "Shortly after IC the forefoot is lowered to the ground and the angle drops quickly "
    "to 0°. This corresponds to the first rocker.",
    "The angle then stays around 0° for a while: the foot is flat on the ground while "
    "the body moves forward over it. This corresponds to the second rocker.",
    "Next the heel lifts and the angle becomes increasingly negative, down to "
    f"{avg('voetvloer_FC')}° at FC. The foot is then tilted almost 60°, with only the "
    "toes still on the ground. This corresponds to the third rocker.",
)
text(
    "After FC, during swing, the foot rotates back: the angle goes from strongly "
    "negative to about +18° just before the next IC. The three trials give almost "
    "identical curves, which shows that the walking pattern of the subject is very "
    "consistent.",
)

# ----------------------------------------------------------------------
doc.add_heading("4. Exercise 3 – Ankle angle", level=1)
doc.add_heading("Method", level=2)
text(
    "For the ankle angle the shank is needed as well as the foot. The tibia is "
    "represented by the line from the ankle marker (RANK) to the knee marker (RKNE), and "
    "its angle with the floor is calculated in the same way as for the foot:",
)
equation(sub("θ", "tibia") + r(" = ")
         + atan2(sub("Z", "KNE") + r(" − ") + sub("Z", "ANK"),
                 sub("Y", "KNE") + r(" − ") + sub("Y", "ANK")))
text(
    "The angle between tibia and sole is then the difference between the tibia angle "
    "and the foot-floor angle. According to the assignment the ankle is neutral (0°) "
    "when the sole is perpendicular (90°) to the tibia, with dorsiflexion (toes towards "
    "the shin) positive and plantarflexion negative. In dorsiflexion the angle between "
    "tibia and sole becomes smaller than 90°, in plantarflexion larger. Therefore:",
)
equation(sub("θ", "ankle") + r(" = 90° − (") + sub("θ", "tibia") + r(" − ")
         + sub("θ", "foot-floor") + r(")"))
text(
    "For example, an angle of 80° between tibia and sole gives 90 − 80 = +10°, i.e. "
    "10° of dorsiflexion.",
)
doc.add_heading("Remark on the neutral reference", level=2)
text(
    "The line RANK–RKNE is only an approximation of the long axis of the tibia: the "
    "lateral malleolus lies posterior to the centre of the ankle and the knee marker is "
    "an estimate of the knee axis. As a result, the model already gives "
    f"{g(90 - ana.TIBIA_STAND)}° of dorsiflexion in the static trial. Most of this is "
    "probably a marker-placement error, which means the absolute ankle angles below are "
    "shifted upwards by roughly this amount. Using the static trial as 0° would remove "
    "this offset, but assumes the subject stood perfectly neutral, and is not what the "
    "assignment asks for.",
)
doc.add_heading("Results", level=2)
figure("fig_oef3_enkel.png",
       "Figure 3 – Ankle angle in the three walking trials (dorsiflexion +, "
       "plantarflexion −). Black dashed line = IC, green dotted line = FC, coloured "
       "areas = rockers.")
text("The ankle angle also shows the same pattern in every step:")
bullets(
    f"At IC the ankle angle is {avg('enkel_IC')}°.",
    "Directly after IC the ankle moves towards plantarflexion, down to "
    f"{avg('enkel_min_rocker1')}°, as the foot is lowered to the ground.",
    "Once the foot is flat, the shank moves forward over the foot and the ankle "
    f"gradually dorsiflexes to a maximum of {avg('enkel_max_DF')}° around heel-off.",
    "Then push-off follows: the ankle plantarflexes quickly to "
    f"{avg('enkel_max_PF')}° around FC.",
    "In swing the ankle returns to dorsiflexion (about +9°), so the toes clear the "
    "ground and the foot is ready for the next heel contact.",
)
text(
    "The shape of the curve agrees well with the normal ankle pattern described in the "
    "literature. The absolute values are about 13° higher than typical literature values "
    "(around 0° at IC, about 10° maximal dorsiflexion and 15–20° plantarflexion at "
    "toe-off), which matches the offset seen in the static trial. The range of motion "
    "during stance, from maximal dorsiflexion to maximal plantarflexion (about "
    f"{g((t.enkel_max_DF - t.enkel_max_PF).mean(), 0)}°), does not depend on the "
    "reference and is comparable with the literature.",
)

# ----------------------------------------------------------------------
doc.add_heading("5. Exercise 4 – The three ankle rockers", level=1)
text(
    "During stance the foot rolls over three pivot points in turn: first the heel, then "
    "the ankle and finally the forefoot. These are the three rockers. The foot-floor "
    "angle directly shows whether the foot is on its heel, flat or on its forefoot, so "
    "we used it to determine the boundaries, with a margin of 2° to absorb the small "
    "residual offset (the flat foot is never exactly 0°). The rockers are shown as "
    "coloured areas in figures 2 and 3.",
)
bullets(
    "1st rocker (heel rocker): from IC until the foot-floor angle drops below +2° "
    "(foot flat). The foot rotates around the heel towards the ground and the ankle "
    "plantarflexes. Tibialis anterior controls this movement eccentrically so the foot "
    "does not slap onto the floor.",
    "2nd rocker (ankle rocker): from foot flat until the foot-floor angle drops below "
    "−2° (heel-off). The foot is flat and the shank rotates forward over the ankle, so "
    "dorsiflexion increases. Soleus and gastrocnemius control the forward movement of "
    "the tibia eccentrically.",
    "3rd rocker (forefoot rocker): from heel-off to FC. The heel lifts and the foot "
    "rotates around the metatarsal heads. The ankle plantarflexes quickly as the calf "
    "muscles push the body forward (push-off).",
)

# ----------------------------------------------------------------------
doc.add_heading("6. Model assumptions", level=1)
bullets(
    "2D instead of 3D: everything is projected onto the Y-Z plane. If the foot is "
    "turned outwards or the subject does not walk exactly along the Y axis, the angles "
    "are not completely correct.",
    "The foot is treated as one rigid segment.",
    "The markers represent the bones: RHEE–RTOE approximates the sole and RANK–RKNE the "
    "tibial axis. Small differences in placement and skin movement over the bone cause "
    "errors of a few degrees.",
    "In the static trial the foot is flat on the floor; the foot-floor correction is "
    "based on this. For the ankle the line RANK–RKNE is used as tibial axis, which makes "
    "the absolute ankle angle roughly 13° too high (see exercise 3).",
    "The sampling frequency is 100 Hz. If it is different, the times in seconds change, "
    "but not the angles.",
)

# ----------------------------------------------------------------------
doc.add_heading("7. Link with clinical measurements", level=1)
text(
    "Ankle angle and calf muscle length. In workstation 1 passive dorsiflexion was "
    "measured with the knee straight (length of gastrocnemius) and with the knee flexed "
    "(length of soleus). These measurements are directly related to the second rocker. "
    "At the end of the second rocker the knee is almost straight and the ankle needs its "
    "maximal dorsiflexion. Gastrocnemius crosses both the knee and the ankle, so if it "
    "is short, dorsiflexion is limited mainly in this phase. A short soleus limits "
    "dorsiflexion regardless of knee position. With a shortened calf, the ankle curve "
    "shows less dorsiflexion, the heel lifts too early and, in severe cases, the patient "
    "lands on the forefoot (toe walking or equinus).",

    "Foot-floor angle and heel contact. The foot-floor angle at IC shows whether the "
    "first rocker is present. In a healthy gait pattern it is clearly positive (here "
    "about 16°). In equinus or spasticity the angle at IC is around 0° or negative, "
    "because the foot lands flat or on the forefoot. With a weak tibialis anterior (e.g. "
    "drop foot) the foot slaps onto the ground after IC and the toes hang too low during "
    "swing.",

    "Hamstrings and hip. Short hamstrings (a large popliteal angle) prevent the knee "
    "from extending fully at the end of swing. The foot then reaches less far forward "
    "and the angle at heel contact is smaller. The passive hip rotations partly determine "
    "how much the foot points inwards or outwards during walking. This matters for this "
    "2D model: the more the foot rotates out of the sagittal plane, the less reliable the "
    "calculated angles become.",
)

# ----------------------------------------------------------------------
doc.add_heading("Use of AI tools", level=2)
text(
    "An AI assistant (Claude, Anthropic) was used as a support tool during this "
    "assignment. It helped with writing and debugging the Python code for the signal "
    "processing (filtering and event detection), with rewriting and translating parts "
    "of the text, and occasionally with interpreting results when we were unsure. The "
    "measurements, the choice of methods, the interpretation and the final content of "
    "the report were decided and checked by the group.",
)

doc.add_heading("Reference", level=2)
text("Hreljac, A., & Marshall, R. N. (2000). Algorithms to determine event timing during "
     "normal walking using kinematic data. Journal of Biomechanics, 33(6), 783–786.")

doc.core_properties.author = ""

# save; if the file is open in Word, save under a new name
path = ana.ROOT / "CMA_Lab1_report.docx"
nr = 2
while True:
    try:
        doc.save(path)
        break
    except PermissionError:
        path = ana.ROOT / f"CMA_Lab1_report_v{nr}.docx"
        nr += 1
print("Report saved:", path)
