"""
Generator prezentacji PowerPoint dla Case 2 - APAC/Tajlandia
Deutsche Bank Polska S.A. - Corporate Banking
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

# ========== KOLORY DEUTSCHE BANK ==========
DB_BLUE = RGBColor(0x00, 0x18, 0xA8)         # główny granat DB
DB_LIGHT_BLUE = RGBColor(0x4A, 0x90, 0xE2)   # akcent jasnoniebieski
DB_GREY = RGBColor(0x59, 0x59, 0x59)         # tekst pomocniczy
DB_LIGHT_GREY = RGBColor(0xF2, 0xF2, 0xF2)   # tła
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BLACK = RGBColor(0x1A, 0x1A, 0x1A)
GREEN = RGBColor(0x2E, 0x8B, 0x57)
ORANGE = RGBColor(0xE6, 0x9B, 0x00)
RED = RGBColor(0xC0, 0x1A, 0x1A)

# ========== USTAWIENIA PREZENTACJI ==========
prs = Presentation()
prs.slide_width = Inches(13.333)   # 16:9
prs.slide_height = Inches(7.5)

SLIDE_W = prs.slide_width
SLIDE_H = prs.slide_height

BLANK_LAYOUT = prs.slide_layouts[6]  # blank


# ========== HELPERY ==========
def add_rect(slide, left, top, width, height, fill_color, line_color=None):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if line_color is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = line_color
    shape.shadow.inherit = False
    return shape


def add_text(slide, left, top, width, height, text, font_size=14,
             bold=False, color=BLACK, align=PP_ALIGN.LEFT,
             anchor=MSO_ANCHOR.TOP, font_name="Calibri"):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Emu(50000)
    tf.margin_right = Emu(50000)
    tf.margin_top = Emu(20000)
    tf.margin_bottom = Emu(20000)

    lines = text.split("\n")
    for i, line in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.alignment = align
        run = p.add_run()
        run.text = line
        run.font.name = font_name
        run.font.size = Pt(font_size)
        run.font.bold = bold
        run.font.color.rgb = color
    return box


def add_header_bar(slide, title, subtitle=None):
    """Górny pasek z tytułem na każdym slajdzie."""
    add_rect(slide, 0, 0, SLIDE_W, Inches(0.85), DB_BLUE)
    add_text(
        slide, Inches(0.4), Inches(0.10), Inches(12.5), Inches(0.45),
        title, font_size=22, bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE
    )
    if subtitle:
        add_text(
            slide, Inches(0.4), Inches(0.50), Inches(12.5), Inches(0.30),
            subtitle, font_size=11, color=WHITE, anchor=MSO_ANCHOR.MIDDLE
        )


def add_footer(slide, source_text=None, page_num=None, total=None):
    """Stopka ze źródłem i numerem strony."""
    add_rect(slide, 0, Inches(7.15), SLIDE_W, Inches(0.35), DB_LIGHT_GREY)
    if source_text:
        add_text(
            slide, Inches(0.4), Inches(7.18), Inches(10.5), Inches(0.30),
            source_text, font_size=8, color=DB_GREY, anchor=MSO_ANCHOR.MIDDLE
        )
    add_text(
        slide, Inches(11.5), Inches(7.18), Inches(1.5), Inches(0.30),
        "Deutsche Bank Polska S.A.", font_size=8,
        color=DB_GREY, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE
    )
    if page_num and total:
        add_text(
            slide, Inches(12.7), Inches(7.18), Inches(0.6), Inches(0.30),
            f"{page_num}/{total}", font_size=8, bold=True,
            color=DB_BLUE, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE
        )


def add_bullet_list(slide, left, top, width, height, items,
                    font_size=12, color=BLACK, bullet="•"):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = Emu(50000)
    tf.margin_right = Emu(50000)

    for i, item in enumerate(items):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(4)
        run = p.add_run()
        run.text = f"{bullet}  {item}"
        run.font.name = "Calibri"
        run.font.size = Pt(font_size)
        run.font.color.rgb = color
    return box


TOTAL = 9


# =====================================================================
# SLAJD 1 - STRONA TYTUŁOWA
# =====================================================================
s = prs.slides.add_slide(BLANK_LAYOUT)
add_rect(s, 0, 0, SLIDE_W, SLIDE_H, DB_BLUE)
# pasek akcent
add_rect(s, 0, Inches(3.0), SLIDE_W, Inches(0.05), DB_LIGHT_BLUE)

# Logo placeholder DB
add_text(s, Inches(0.5), Inches(0.4), Inches(4), Inches(0.5),
         "Deutsche Bank", font_size=20, bold=True, color=WHITE)
add_text(s, Inches(0.5), Inches(0.85), Inches(4), Inches(0.3),
         "Corporate Banking | Polska", font_size=11, color=WHITE)

# Tytuł
add_text(s, Inches(0.5), Inches(3.3), Inches(12.3), Inches(1.2),
         "Analiza rynków APAC", font_size=44, bold=True, color=WHITE)
add_text(s, Inches(0.5), Inches(4.3), Inches(12.3), Inches(0.8),
         "Tajlandia jako kierunek eksportowo-inwestycyjny",
         font_size=24, color=WHITE)
add_text(s, Inches(0.5), Inches(5.0), Inches(12.3), Inches(0.5),
         "Rekomendacja strategiczna dla klienta z sektora motoryzacyjnego",
         font_size=14, color=DB_LIGHT_BLUE)

# Stopka tytułowa
add_text(s, Inches(0.5), Inches(6.6), Inches(8), Inches(0.4),
         "Przygotował: [Imię Nazwisko], Stażysta – Corporate Banking",
         font_size=11, color=WHITE)
add_text(s, Inches(0.5), Inches(6.9), Inches(8), Inches(0.4),
         "Nadzór: [Global Relationship Manager]   |   Maj 2026",
         font_size=11, color=WHITE)
add_text(s, Inches(9.5), Inches(6.9), Inches(3.5), Inches(0.4),
         "POUFNE – do dyskusji wewnętrznej",
         font_size=10, bold=True, color=DB_LIGHT_BLUE, align=PP_ALIGN.RIGHT)


# =====================================================================
# SLAJD 2 - STRESZCZENIE ZARZĄDCZE
# =====================================================================
s = prs.slides.add_slide(BLANK_LAYOUT)
add_header_bar(s, "Rekomendacja w 60 sekund", "Streszczenie zarządcze")

# Trzy kafelki
def reco_tile(left, color, light_color, label, recommendation, detail):
    add_rect(s, left, Inches(1.3), Inches(4.1), Inches(3.4), light_color)
    add_rect(s, left, Inches(1.3), Inches(4.1), Inches(0.55), color)
    add_text(s, left + Inches(0.15), Inches(1.32), Inches(3.8), Inches(0.5),
             label, font_size=12, bold=True, color=WHITE,
             anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, left + Inches(0.2), Inches(2.0), Inches(3.7), Inches(0.6),
             recommendation, font_size=22, bold=True, color=color)
    add_text(s, left + Inches(0.2), Inches(2.7), Inches(3.7), Inches(1.9),
             detail, font_size=11, color=BLACK)

reco_tile(Inches(0.4), GREEN, RGBColor(0xE5, 0xF4, 0xE9),
          "EKSPORT DO APAC",
          "TAK",
          "Otwarcie kanału eksportowego ze szczególnym naciskiem na komponenty EV i baterie litowo-jonowe.\n\n"
          "Polska jest 6. eksporterem baterii na świecie – idealne dopasowanie do popytu w ASEAN.")

reco_tile(Inches(4.6), ORANGE, RGBColor(0xFD, 0xF4, 0xE3),
          "INWESTYCJA W TAJLANDII",
          "TAK warunkowe",
          "Joint venture z lokalnym partnerem, lokalizacja w EEC, "
          "podejście fazowe.\n\n"
          "Krytyczny punkt decyzyjny: Q4 2027 (sukcesor pakietu EV 3.5).")

reco_tile(Inches(8.8), DB_BLUE, RGBColor(0xE5, 0xE9, 0xF7),
          "STRATEGIA GEOGRAFICZNA",
          "Thailand+1",
          "Tajlandia jako baza regionalna ASEAN. Wietnam lub Indonezja "
          "jako zabezpieczenie i druga fala ekspansji w 3-5 letnim horyzoncie.")

# Konkluzja
add_rect(s, Inches(0.4), Inches(5.1), Inches(12.5), Inches(1.4), DB_BLUE)
add_text(s, Inches(0.6), Inches(5.2), Inches(12.1), Inches(0.5),
         "GŁÓWNA KONKLUZJA",
         font_size=11, bold=True, color=DB_LIGHT_BLUE)
add_text(s, Inches(0.6), Inches(5.55), Inches(12.1), Inches(0.95),
         "Tajlandia oferuje najbardziej dojrzały ekosystem motoryzacyjny w ASEAN, "
         "ale inwestycja musi być zaprojektowana wokół wygaśnięcia "
         "pakietu BOI EV 3.5 pod koniec 2027 r.",
         font_size=15, bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)

add_footer(s, "Źródło: analiza własna na podstawie IMF, World Bank, BOI Thailand, Reuters (maj 2026)",
           page_num=2, total=TOTAL)


# =====================================================================
# SLAJD 3 - APAC MAKRO
# =====================================================================
s = prs.slides.add_slide(BLANK_LAYOUT)
add_header_bar(s, "APAC pozostaje globalnym motorem wzrostu",
               "Sytuacja makroekonomiczna w 2026 r.")

# 4 KPI
def kpi_tile(left, top, value, label, color):
    add_rect(s, left, top, Inches(2.95), Inches(1.8), DB_LIGHT_GREY)
    add_rect(s, left, top, Inches(0.12), Inches(1.8), color)
    add_text(s, left + Inches(0.25), top + Inches(0.15),
             Inches(2.6), Inches(0.85),
             value, font_size=36, bold=True, color=color)
    add_text(s, left + Inches(0.25), top + Inches(1.0),
             Inches(2.6), Inches(0.7),
             label, font_size=10, color=DB_GREY)

kpi_tile(Inches(0.4), Inches(1.2), "4,4%", "Wzrost PKB Azji 2026 (IMF)\nvs. 5,0% w 2025 r.", DB_BLUE)
kpi_tile(Inches(3.5), Inches(1.2), "4,2%", "Wzrost East Asia & Pacific\n(Bank Światowy)", DB_BLUE)
kpi_tile(Inches(6.6), Inches(1.2), "60%", "Udział APAC w globalnym\nwzroście PKB", GREEN)
kpi_tile(Inches(9.7), Inches(1.2), "3,1%", "Wzrost globalny 2026\nAPAC powyżej średniej", DB_LIGHT_BLUE)

# Lewa: pozytywy
add_text(s, Inches(0.4), Inches(3.3), Inches(6), Inches(0.4),
         "POZYTYWNE CZYNNIKI WZROSTU", font_size=12, bold=True, color=GREEN)
add_bullet_list(s, Inches(0.4), Inches(3.7), Inches(6), Inches(2.8), [
    "Inwestycje w AI i półprzewodniki (Tajwan, Korea, Japonia)",
    "Boom EV: rynek ASEAN 7,9 → 14,9 mld USD do 2034 (CAGR 7,2%)",
    "Rosnąca klasa średnia (>2 mld konsumentów)",
    "Strategia 'China+1' zachodnich OEM-ow",
    "Negocjacje FTA UE-ASEAN (cel 2027) - Tajlandia, Filipiny, Malezja",
], font_size=11)

# Prawa: ryzyka
add_text(s, Inches(6.8), Inches(3.3), Inches(6), Inches(0.4),
         "GŁÓWNE CZYNNIKI RYZYKA", font_size=12, bold=True, color=RED)
add_bullet_list(s, Inches(6.8), Inches(3.7), Inches(6), Inches(2.8), [
    "Szok energetyczny – konflikt Bliski Wschód (Iran/Izrael/USA)",
    "Niepewność taryfowa USA – administracja Trumpa",
    "Spowolnienie Chin i nadwyżka mocy w EV/bateriach",
    "Wzrost inflacji i ryzyko walutowe (THB, IDR, VND)",
    "Niepewność polityczna w Tajlandii i regionie",
], font_size=11)

add_footer(s, "Źródła: IMF World Economic Outlook (kwiecień 2026); World Bank East Asia & Pacific Update (kwiecień 2026); "
              "Moody's APAC Outlook (maj 2026)",
           page_num=3, total=TOTAL)


# =====================================================================
# SLAJD 4 - TAJLANDIA - PROFIL
# =====================================================================
s = prs.slides.add_slide(BLANK_LAYOUT)
add_header_bar(s, "Tajlandia – dojrzały hub motoryzacyjny",
               "Mieszane perspektywy krótkoterminowe, silne fundamenty branżowe")

# Lewa kolumna - Makro
add_rect(s, Inches(0.4), Inches(1.1), Inches(6.1), Inches(5.8), DB_LIGHT_GREY)
add_rect(s, Inches(0.4), Inches(1.1), Inches(6.1), Inches(0.5), DB_BLUE)
add_text(s, Inches(0.55), Inches(1.13), Inches(5.9), Inches(0.45),
         "MAKROEKONOMIA", font_size=13, bold=True, color=WHITE,
         anchor=MSO_ANCHOR.MIDDLE)

makro_items = [
    ("PKB Q1 2026 (r/r):", "+2,8% – najwyżej od 11 lat", GREEN),
    ("Prognoza 2026 (Min. Finansów):", "1,6%–2,0%", BLACK),
    ("Prognoza JSCCIB (rewizja w dół):", "1,2%–1,6%", ORANGE),
    ("Inflacja:", "Rośnie – presja oil-shock", RED),
    ("Turystyka 2026 (cel):", "35,5 mln (vs 40 mln w 2019)", ORANGE),
    ("Baht (THB):", "Słabnie – największa ekspozycja na ropę w Azji", RED),
    ("Polityka:", "Koalicja Bhumjaithai – umiarkowana stabilność", ORANGE),
]
top_y = Inches(1.8)
for i, (label, value, color) in enumerate(makro_items):
    y = top_y + Inches(i * 0.65)
    add_text(s, Inches(0.6), y, Inches(3.2), Inches(0.35),
             label, font_size=10, bold=True, color=DB_GREY)
    add_text(s, Inches(0.6), y + Inches(0.30), Inches(5.7), Inches(0.35),
             value, font_size=11, bold=True, color=color)

# Prawa kolumna - Sektor motoryzacyjny
add_rect(s, Inches(6.7), Inches(1.1), Inches(6.2), Inches(5.8), DB_LIGHT_GREY)
add_rect(s, Inches(6.7), Inches(1.1), Inches(6.2), Inches(0.5), DB_BLUE)
add_text(s, Inches(6.85), Inches(1.13), Inches(6), Inches(0.45),
         "SEKTOR MOTORYZACYJNY ('DETROIT OF ASIA')",
         font_size=13, bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)

auto_items = [
    ("Produkcja 2025:", "1,455 mln pojazdów (-0,9% r/r)", BLACK),
    ("Prognoza produkcji 2026:", "+3% r/r", GREEN),
    ("Eksport:", "60% produkcji – ok. 50 mld USD wartości", GREEN),
    ("Sprzedaż Q1 2026 (r/r):", "+17,4% – najszybszy wzrost w ASEAN", GREEN),
    ("Inwestycje w EV:", "5,5+ mld USD w cały ekosystem", GREEN),
    ("US Section 232 – zwolnienie cłowe:", "~12% wartości eksportu części", GREEN),
    ("Q1 2026 wnioski BOI:", "31,8 mld USD w 600+ projektów", GREEN),
]
for i, (label, value, color) in enumerate(auto_items):
    y = top_y + Inches(i * 0.65)
    add_text(s, Inches(6.9), y, Inches(3.2), Inches(0.35),
             label, font_size=10, bold=True, color=DB_GREY)
    add_text(s, Inches(6.9), y + Inches(0.30), Inches(5.8), Inches(0.35),
             value, font_size=11, bold=True, color=color)

add_footer(s, "Źródła: NESDC Thailand (Q1 2026); BOI Thailand; Reuters (28.01.2026, 14.05.2026); "
              "Business Times (18.05.2026); Nation Thailand; Bank of Thailand",
           page_num=4, total=TOTAL)


# =====================================================================
# SLAJD 5 - SWOT
# =====================================================================
s = prs.slides.add_slide(BLANK_LAYOUT)
add_header_bar(s, "Analiza SWOT – wejście na rynek Tajlandii",
               "Silne fundamenty, ryzyka warunkowe wokół roku 2027")

quadrant_w = Inches(6.2)
quadrant_h = Inches(2.55)
left1 = Inches(0.4)
left2 = Inches(6.7)
top1 = Inches(1.1)
top2 = Inches(3.75)

def swot_quad(left, top, title, color, items):
    add_rect(s, left, top, quadrant_w, quadrant_h, RGBColor(0xFA, 0xFA, 0xFA),
             line_color=color)
    add_rect(s, left, top, quadrant_w, Inches(0.4), color)
    add_text(s, left + Inches(0.15), top, quadrant_w - Inches(0.3), Inches(0.4),
             title, font_size=12, bold=True, color=WHITE,
             anchor=MSO_ANCHOR.MIDDLE)
    add_bullet_list(s, left + Inches(0.15), top + Inches(0.5),
                    quadrant_w - Inches(0.25), quadrant_h - Inches(0.5),
                    items, font_size=10)

swot_quad(left1, top1, "MOCNE STRONY (Strengths)", GREEN, [
    "Dojrzała baza dostawców (>2 200 firm Tier 1/2)",
    "Hub eksportowy ASEAN (RCEP, AFTA – 0% cła wewnętrzne)",
    "Pakiet BOI EV 3.5 + nowe zachęty 2026–27 dla JV",
    "Strefa EEC z infrastrukturą i klastrem motoryzacyjnym",
    "US Section 232 – zwolnienie celne (~12% części)",
    "Wykwalifikowana kadra inżynierska, konkurencyjne koszty",
])

swot_quad(left2, top1, "SŁABE STRONY (Weaknesses)", ORANGE, [
    "Wysokie zadłużenie gospodarstw → słaby popyt krajowy",
    "Konkurencja chińskich producentów EV (BYD, GWM, MG)",
    "Wysoka zależność od importu energii (najbardziej w Azji)",
    "Spadek produkcji ICE (samochody spalinowe)",
    "Foreign Business Act – ograniczenie do 49% w wielu sektorach",
    "Starzejące się społeczeństwo, niska produktywność",
])

swot_quad(left1, top2, "SZANSE (Opportunities)", DB_LIGHT_BLUE, [
    "Rynek EV ASEAN: 7,9 → 14,9 mld USD do 2034 (CAGR 7,2%)",
    "Negocjacje FTA UE-Tajlandia (cel zakończenia: 2027)",
    "Wymagania local content w EV 3.5 → popyt na komponenty",
    "Strategia 'China+1' zachodnich OEM-ow",
    "Niska obecność europejskich Tier-1 = okno dla Polski",
    "Polska – 6. eksporter baterii na świecie (idealne dopasowanie)",
])

swot_quad(left2, top2, "ZAGROŻENIA (Threats)", RED, [
    "KLIF 2027 – wygaśnięcie EV 3.5 bez sukcesora",
    "Szok naftowy i zmienność THB (najbardziej narażony w Azji)",
    "Niepewność polityczna i wyzwania sądowe rządu",
    "Nieprzewidywalna polityka taryfowa USA (Trump)",
    "Ryzyko AML – ostatnie zajęcia aktywów obcych firm",
    "Konkurencja chińskich producentów subsydiowanych",
])

# Główny komunikat
add_rect(s, Inches(0.4), Inches(6.4), Inches(12.5), Inches(0.55), RED)
add_text(s, Inches(0.55), Inches(6.4), Inches(12.2), Inches(0.55),
         "KRYTYCZNY PUNKT DECYZYJNY: Q4 2027 – ogłoszenie sukcesora pakietu BOI EV 3.5",
         font_size=12, bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)

add_footer(s, "Źródła: BOI Thailand; ASEAN Briefing; Tilleke & Gibbins; EY Tax Alert; "
              "Reuters (14.05.2026); Alvarez & Marsal (15.01.2026)",
           page_num=5, total=TOTAL)


# =====================================================================
# SLAJD 6 - REKOMENDACJA STRATEGICZNA
# =====================================================================
s = prs.slides.add_slide(BLANK_LAYOUT)
add_header_bar(s, "Rekomendacja: strategia dwutorowa",
               "Równoległy kanał eksportowy + fazowa inwestycja bezpośrednia")

# ŚCIEŻKA 1
add_rect(s, Inches(0.4), Inches(1.1), Inches(12.5), Inches(2.7),
         RGBColor(0xE5, 0xF4, 0xE9))
add_rect(s, Inches(0.4), Inches(1.1), Inches(0.15), Inches(2.7), GREEN)
add_text(s, Inches(0.7), Inches(1.2), Inches(8), Inches(0.4),
         "ŚCIEŻKA 1: EKSPORT (horyzont 6–18 miesięcy)",
         font_size=14, bold=True, color=GREEN)
add_text(s, Inches(0.7), Inches(1.6), Inches(8), Inches(0.35),
         "Quick wins – natychmiastowa wartość dla klienta",
         font_size=10, color=DB_GREY)

add_bullet_list(s, Inches(0.8), Inches(2.0), Inches(6), Inches(1.7), [
    "Otwarcie kanału eksportowego: komponenty EV, ogniwa i moduły Li-ion",
    "Bangkok jako hub dystrybucyjny ASEAN (preferencje RCEP, AFTA)",
    "Hedging walutowy: forwardy THB/EUR (6–12M), opcje walutowe",
    "Współpraca z PAIH Bangkok i Thailand BOI (kontakty Deutsche Bank)",
], font_size=11)

# Box z czasem
add_rect(s, Inches(7.0), Inches(2.0), Inches(5.7), Inches(1.7),
         RGBColor(0xFF, 0xFF, 0xFF), line_color=GREEN)
add_text(s, Inches(7.15), Inches(2.05), Inches(5.5), Inches(0.4),
         "Pierwsze rezultaty: Q3-Q4 2026", font_size=11, bold=True, color=GREEN)
add_text(s, Inches(7.15), Inches(2.4), Inches(5.5), Inches(1.3),
         "Cel: 5–10 mln EUR przychodów eksportowych w pierwszym roku.\n\n"
         "Niskie ryzyko, wysokie prawdopodobieństwo realizacji, walidacja rynku przed inwestycją.",
         font_size=10, color=BLACK)

# ŚCIEŻKA 2
add_rect(s, Inches(0.4), Inches(3.95), Inches(12.5), Inches(3.0),
         RGBColor(0xFD, 0xF4, 0xE3))
add_rect(s, Inches(0.4), Inches(3.95), Inches(0.15), Inches(3.0), ORANGE)
add_text(s, Inches(0.7), Inches(4.05), Inches(8), Inches(0.4),
         "ŚCIEŻKA 2: INWESTYCJA BEZPOŚREDNIA (horyzont 18–36 miesięcy)",
         font_size=14, bold=True, color=ORANGE)
add_text(s, Inches(0.7), Inches(4.45), Inches(8), Inches(0.35),
         "Fazowe wejście z gate-decision w Q4 2027",
         font_size=10, color=DB_GREY)

# Trzy fazy w timeline
def phase_box(left, color_fill, color_border, phase_label, title, items):
    add_rect(s, left, Inches(4.95), Inches(4), Inches(1.85), color_fill,
             line_color=color_border)
    add_text(s, left + Inches(0.12), Inches(5.0), Inches(3.8), Inches(0.3),
             phase_label, font_size=9, bold=True, color=color_border)
    add_text(s, left + Inches(0.12), Inches(5.25), Inches(3.8), Inches(0.35),
             title, font_size=11, bold=True, color=BLACK)
    text = "\n".join(f"• {it}" for it in items)
    add_text(s, left + Inches(0.12), Inches(5.6), Inches(3.8), Inches(1.25),
             text, font_size=9, color=BLACK)

phase_box(Inches(0.6), RGBColor(0xFF, 0xFF, 0xFF), ORANGE,
          "FAZA 1 (2026 – Q3 2027)",
          "Pilot: JV w EEC",
          ["JV 49/51 z tajskim partnerem",
           "Capex ≤20 mln EUR",
           "Montaż na małą skalę",
           "Kwalifikacja na BOI EV 3.5"])

phase_box(Inches(4.75), RGBColor(0xFF, 0xFF, 0xFF), RED,
          "PUNKT DECYZYJNY (Q4 2027)",
          "Gate review – polityka EV",
          ["Ogłoszenie sukcesora EV 3.5",
           "Decyzja: skalować / wstrzymać",
           "Stress test scenariuszy",
           "Plan B: Wietnam fallback"])

phase_box(Inches(8.9), RGBColor(0xFF, 0xFF, 0xFF), GREEN,
          "FAZA 2 (2028+)",
          "Rozbudowa po potwierdzeniu",
          ["Skalowanie produkcji",
           "Rozszerzenie portfolio",
           "Eksport regionalny ASEAN",
           "Capex 50–100 mln EUR"])

add_footer(s, "Rekomendacja własna na podstawie analizy SWOT, BOI Thailand, ASEAN Briefing oraz danych Reuters/Bloomberg",
           page_num=6, total=TOTAL)


# =====================================================================
# SLAJD 7 - DEUTSCHE BANK + NEXT STEPS
# =====================================================================
s = prs.slides.add_slide(BLANK_LAYOUT)
add_header_bar(s, "Rola Deutsche Bank + następne kroki",
               "Wsparcie pełnego cyklu inwestycyjnego klienta")

# Lewa - produkty DB
add_rect(s, Inches(0.4), Inches(1.1), Inches(6.2), Inches(5.8), DB_BLUE)
add_text(s, Inches(0.6), Inches(1.25), Inches(6), Inches(0.5),
         "JAK WSPIERAMY KLIENTA", font_size=14, bold=True, color=WHITE)

products = [
    ("Trade Finance",
     "Akredytywy, forfaiting, finansowanie łańcucha dostaw"),
    ("Cash Management",
     "Rachunki wielowalutowe THB / SGD / EUR / USD"),
    ("FX & Risk Management",
     "Hedging programowy: forwardy, opcje, swapy"),
    ("Doradztwo M&A",
     "Strukturyzacja JV, due diligence partnera"),
    ("Sieć regionalna",
     "Bangkok (od 1978), Singapur (HQ APAC), Hongkong, Tokio"),
    ("ESG & Sustainability",
     "Green financing dla projektów EV / battery"),
]
for i, (name, desc) in enumerate(products):
    y = Inches(1.85 + i * 0.78)
    add_rect(s, Inches(0.6), y, Inches(5.8), Inches(0.65),
             RGBColor(0xFF, 0xFF, 0xFF))
    add_rect(s, Inches(0.6), y, Inches(0.08), Inches(0.65), DB_LIGHT_BLUE)
    add_text(s, Inches(0.8), y + Inches(0.02), Inches(5.5), Inches(0.3),
             name, font_size=11, bold=True, color=DB_BLUE)
    add_text(s, Inches(0.8), y + Inches(0.32), Inches(5.5), Inches(0.32),
             desc, font_size=9, color=BLACK)

# Prawa - Next steps
add_rect(s, Inches(6.8), Inches(1.1), Inches(6.1), Inches(5.8), DB_LIGHT_GREY)
add_text(s, Inches(7.0), Inches(1.25), Inches(5.7), Inches(0.5),
         "PROPONOWANE NASTĘPNE KROKI", font_size=14, bold=True, color=DB_BLUE)

steps = [
    ("Tydzień 1", "Wewnętrzne ustalenia z klientem – definicja zakresu"),
    ("Tydzień 4", "Site visit: Bangkok + Eastern Economic Corridor"),
    ("Tydzień 6", "Spotkanie z Thailand BOI + PAIH Bangkok"),
    ("Tydzień 8", "Modelowanie finansowe + strategia FX"),
    ("Tydzień 12", "Shortlista potencjalnych partnerów JV"),
    ("Tydzień 16", "Letter of Intent z wybranym partnerem"),
]
for i, (when, what) in enumerate(steps):
    y = Inches(1.85 + i * 0.78)
    add_rect(s, Inches(7.0), y, Inches(1.4), Inches(0.65), DB_BLUE)
    add_text(s, Inches(7.05), y, Inches(1.3), Inches(0.65),
             when, font_size=11, bold=True, color=WHITE,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_rect(s, Inches(8.45), y, Inches(4.25), Inches(0.65),
             RGBColor(0xFF, 0xFF, 0xFF))
    add_text(s, Inches(8.6), y, Inches(4.05), Inches(0.65),
             what, font_size=10, color=BLACK, anchor=MSO_ANCHOR.MIDDLE)

add_footer(s, "Kontakt: [Imię Nazwisko, GRM] | Deutsche Bank Polska S.A. | Corporate Banking",
           page_num=7, total=TOTAL)


# =====================================================================
# SLAJD 8 - POTENCJALNI PARTNERZY JV
# =====================================================================
s = prs.slides.add_slide(BLANK_LAYOUT)
add_header_bar(s, "Potencjalni partnerzy joint venture w Tajlandii",
               "Wstępna lista lokalnych Tier-1 / Tier-2 do due diligence")

partners = [
    {
        "name": "Thai Summit Group",
        "type": "Największy tajski producent komponentów",
        "specialty": "Tłoczone części metalowe, ramy, podwozia",
        "match": "Wysokie",
        "match_color": GREEN,
        "note": "Prywatna firma rodzinna; relacje z Toyotą, Hondą, Isuzu; ekspansja w EV chassis",
    },
    {
        "name": "AAPICO Hitech PCL",
        "type": "Notowany na SET (SET:AH)",
        "specialty": "Komponenty body, podzespoły, dealerships",
        "match": "Wysokie",
        "match_color": GREEN,
        "note": "Doświadczenie w JV z partnerami zagranicznymi; obecność w 8 krajach",
    },
    {
        "name": "Somboon Advance Technology",
        "type": "Notowany na SET (SET:SAT)",
        "specialty": "Sprężyny zawieszenia, części pickupów, komponenty EV",
        "match": "Średnio-wysokie",
        "match_color": DB_LIGHT_BLUE,
        "note": "Aktywna transformacja w stronę EV; ostatnie inwestycje w R&D",
    },
    {
        "name": "Sammitr Motors Manufacturing",
        "type": "Prywatny, regionalna obecność",
        "specialty": "Konwersje pojazdów, body & paint, akcesoria",
        "match": "Średnie",
        "match_color": ORANGE,
        "note": "Mniejsza skala, ale elastyczność; potencjał dla niszowych komponentów",
    },
    {
        "name": "Energy Absolute (EA) / Mine Mobility",
        "type": "Notowany na SET (SET:EA)",
        "specialty": "Baterie EV, autobusy elektryczne, ładowarki",
        "match": "Bardzo wysokie",
        "match_color": GREEN,
        "note": "Lokalny gigant w bateriach; idealny pod polskie know-how Li-ion",
    },
    {
        "name": "PTT OR / Arun Plus",
        "type": "Spółka córka PTT (Skarb Państwa)",
        "specialty": "EV ecosystem: ładowarki, integracja, joint ventures",
        "match": "Wysokie (strategiczne)",
        "match_color": GREEN,
        "note": "JV z Foxconn (Horizon Plus); silne backing państwowe",
    },
]

# Tabela partnerów
table_top = Inches(1.15)
row_h = Inches(0.95)
header_h = Inches(0.45)

# header
header_y = table_top
add_rect(s, Inches(0.4), header_y, Inches(2.3), header_h, DB_BLUE)
add_rect(s, Inches(2.7), header_y, Inches(2.3), header_h, DB_BLUE)
add_rect(s, Inches(5.0), header_y, Inches(3.0), header_h, DB_BLUE)
add_rect(s, Inches(8.0), header_y, Inches(1.5), header_h, DB_BLUE)
add_rect(s, Inches(9.5), header_y, Inches(3.4), header_h, DB_BLUE)

headers = [
    (Inches(0.4), Inches(2.3), "Partner"),
    (Inches(2.7), Inches(2.3), "Typ / notowanie"),
    (Inches(5.0), Inches(3.0), "Specjalizacja"),
    (Inches(8.0), Inches(1.5), "Dopasowanie"),
    (Inches(9.5), Inches(3.4), "Komentarz"),
]
for left, w, txt in headers:
    add_text(s, left + Inches(0.1), header_y, w - Inches(0.2), header_h,
             txt, font_size=10, bold=True, color=WHITE,
             anchor=MSO_ANCHOR.MIDDLE)

for i, p in enumerate(partners):
    y = table_top + header_h + Inches(i * 0.86)
    bg = RGBColor(0xFF, 0xFF, 0xFF) if i % 2 == 0 else RGBColor(0xF5, 0xF7, 0xFB)
    add_rect(s, Inches(0.4), y, Inches(12.5), Inches(0.86), bg)

    add_text(s, Inches(0.5), y, Inches(2.2), Inches(0.86),
             p["name"], font_size=10, bold=True, color=DB_BLUE,
             anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, Inches(2.8), y, Inches(2.2), Inches(0.86),
             p["type"], font_size=9, color=BLACK, anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, Inches(5.1), y, Inches(2.9), Inches(0.86),
             p["specialty"], font_size=9, color=BLACK, anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, Inches(8.1), y, Inches(1.4), Inches(0.86),
             p["match"], font_size=9, bold=True, color=p["match_color"],
             anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, Inches(9.6), y, Inches(3.3), Inches(0.86),
             p["note"], font_size=8, color=DB_GREY, anchor=MSO_ANCHOR.MIDDLE)

# Komentarz
add_rect(s, Inches(0.4), Inches(6.5), Inches(12.5), Inches(0.55),
         RGBColor(0xE5, 0xE9, 0xF7))
add_text(s, Inches(0.55), Inches(6.5), Inches(12.2), Inches(0.55),
         "Top 2 priorytety do due diligence: Energy Absolute (synergia bateryjna) "
         "+ AAPICO Hitech (skala i doświadczenie w JV)",
         font_size=11, bold=True, color=DB_BLUE, anchor=MSO_ANCHOR.MIDDLE)

add_footer(s, "Źródła: SET (Stock Exchange of Thailand) listings; Bloomberg company profiles; "
              "Thai Auto-Parts Manufacturers Association (TAPMA); Federation of Thai Industries (FTI)",
           page_num=8, total=TOTAL)


# =====================================================================
# SLAJD 9 - ŹRÓDŁA
# =====================================================================
s = prs.slides.add_slide(BLANK_LAYOUT)
add_header_bar(s, "Źródła informacji wykorzystane w analizie",
               "Wszystkie dane pochodzą z publicznie dostępnych raportów instytucji finansowych i branżowych")

# Trzy kolumny źródeł
def source_col(left, top, title, color, sources):
    add_rect(s, left, top, Inches(4.1), Inches(5.5),
             RGBColor(0xFA, 0xFA, 0xFA))
    add_rect(s, left, top, Inches(4.1), Inches(0.45), color)
    add_text(s, left + Inches(0.15), top, Inches(3.9), Inches(0.45),
             title, font_size=11, bold=True, color=WHITE,
             anchor=MSO_ANCHOR.MIDDLE)
    text_box = s.shapes.add_textbox(left + Inches(0.15), top + Inches(0.55),
                                     Inches(3.85), Inches(4.85))
    tf = text_box.text_frame
    tf.word_wrap = True
    for i, (name, ref) in enumerate(sources):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.space_after = Pt(6)
        run1 = p.add_run()
        run1.text = name
        run1.font.size = Pt(9)
        run1.font.bold = True
        run1.font.color.rgb = DB_BLUE
        run1.font.name = "Calibri"
        run2 = p.add_run()
        run2.text = "\n" + ref
        run2.font.size = Pt(8)
        run2.font.color.rgb = DB_GREY
        run2.font.name = "Calibri"

# Instytucje międzynarodowe
source_col(Inches(0.4), Inches(1.1),
           "INSTYTUCJE MIĘDZYNARODOWE", DB_BLUE, [
    ("IMF – World Economic Outlook (kwiecień 2026)",
     "imf.org/en/publications/weo/issues/2026/04"),
    ("IMF – Asia's Economic Resilience Tested by Energy Shock (16.04.2026)",
     "imf.org/en/blogs"),
    ("World Bank – East Asia & Pacific Economic Update (kwiecień 2026)",
     "worldbank.org/en/news/press-release/2026/04/08"),
    ("UNCTAD – Investment Policy Monitor: Thailand",
     "investmentpolicy.unctad.org"),
    ("Moody's APAC Outlook (maj 2026)",
     "Economic Times raport, 17.05.2026"),
    ("OECD Economic Outlook – ASEAN section",
     "oecd.org/economic-outlook"),
])

# Instytucje krajowe / branżowe
source_col(Inches(4.6), Inches(1.1),
           "ŹRÓDŁA TAJLANDIA / ASEAN", GREEN, [
    ("Thailand BOI – EV 3.5 Package & 2026 Renewals (15.01.2026)",
     "boi.go.th"),
    ("NESDC Thailand – Q1 2026 GDP Release (18.05.2026)",
     "nesdc.go.th"),
    ("Bank of Thailand – Monetary Policy Reports",
     "bot.or.th"),
    ("Federation of Thai Industries (FTI) – Auto Production Data",
     "fti.or.th"),
    ("Thai Auto-Parts Manufacturers Association (TAPMA)",
     "thaiautoparts.or.th"),
    ("Stock Exchange of Thailand – partner listings (SET)",
     "set.or.th"),
    ("ASEAN Briefing – BOI EV 3.5 Policy Analysis",
     "aseanbriefing.com"),
])

# Branżowe i finansowe
source_col(Inches(8.8), Inches(1.1),
           "MEDIA BRANŻOWE I FINANSOWE", ORANGE, [
    ("Reuters – Thai auto sector & EV policy (14.05.2026)",
     "reuters.com/world/asia-pacific"),
    ("Reuters – Thailand car production (28.01.2026)",
     "reuters.com/world/asia-pacific"),
    ("Business Times Singapore – Thai Q1 GDP (18.05.2026)",
     "businesstimes.com.sg"),
    ("Bloomberg / The Economist – Thailand & ASEAN coverage",
     "bloomberg.com / economist.com"),
    ("EY Tax Alert – Thailand BEV incentives",
     "ey.com/en_gl/technical/tax-alerts"),
    ("Tilleke & Gibbins – BOI JV Auto Parts incentives",
     "tilleke.com/insights"),
    ("Alvarez & Marsal – Thailand BOI Renewed Incentives 2026–27",
     "alvarezandmarsal.com"),
    ("Polish Investment & Trade Agency (PAIH) – Bangkok Office",
     "trade.gov.pl"),
])

# Footer notka
add_rect(s, Inches(0.4), Inches(6.7), Inches(12.5), Inches(0.4),
         DB_LIGHT_GREY)
add_text(s, Inches(0.55), Inches(6.7), Inches(12.2), Inches(0.4),
         "Dane na maj 2026. Wszystkie źródła ogólnodostępne. "
         "Treści sparafrazowane na potrzeby analizy zgodnie z licencjami publikacji.",
         font_size=8, color=DB_GREY, anchor=MSO_ANCHOR.MIDDLE)

add_footer(s, "Materiał przygotowany przez stażystę Corporate Banking, Deutsche Bank Polska S.A.",
           page_num=9, total=TOTAL)


# ========== ZAPIS ==========
out = "Case2_APAC_Thailand_Presentation.pptx"
prs.save(out)
print(f"OK – zapisano {out} ({TOTAL} slajdów)")
