from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import pptx.oxml.ns as nsmap
from lxml import etree


# Dubai color palette
GOLD = RGBColor(0xC8, 0xA4, 0x45)
DARK_BLUE = RGBColor(0x0A, 0x1F, 0x44)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GOLD = RGBColor(0xF5, 0xE6, 0xC8)
SAND = RGBColor(0xE8, 0xD5, 0xA3)
DARK_GOLD = RGBColor(0xA0, 0x7C, 0x2A)


def set_background(slide, color: RGBColor):
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_textbox(slide, text, left, top, width, height,
                font_size=18, bold=False, color=WHITE,
                align=PP_ALIGN.LEFT, italic=False):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return txBox


def add_rect(slide, left, top, width, height, fill_color, line_color=None):
    shape = slide.shapes.add_shape(
        pptx.enum.shapes.MSO_SHAPE_TYPE.AUTO_SHAPE if False else 1,
        left, top, width, height
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if line_color:
        shape.line.color.rgb = line_color
    else:
        shape.line.fill.background()
    return shape


def add_gold_line(slide, top, width=None):
    left = Inches(0.5)
    w = width or Inches(9)
    line = slide.shapes.add_shape(1, left, top, w, Pt(3))
    line.fill.solid()
    line.fill.fore_color.rgb = GOLD
    line.line.fill.background()


def create_title_slide(prs):
    slide_layout = prs.slide_layouts[6]  # blank
    slide = prs.slides.add_slide(slide_layout)
    set_background(slide, DARK_BLUE)

    # Top gold accent bar
    add_rect(slide, 0, 0, Inches(10), Inches(0.15), GOLD)

    # Bottom gold accent bar
    add_rect(slide, 0, Inches(7.35), Inches(10), Inches(0.15), GOLD)

    # Gold decorative rectangle left
    add_rect(slide, Inches(0.4), Inches(1.5), Inches(0.08), Inches(4), GOLD)

    # Main title
    add_textbox(slide, "DUBAI", Inches(0.7), Inches(1.5), Inches(8.5), Inches(1.8),
                font_size=72, bold=True, color=GOLD, align=PP_ALIGN.LEFT)

    # Subtitle
    add_textbox(slide, "Die Stadt der Zukunft", Inches(0.7), Inches(3.1), Inches(8), Inches(0.8),
                font_size=28, bold=False, color=WHITE, align=PP_ALIGN.LEFT)

    # Gold line
    add_gold_line(slide, Inches(4.1), Inches(4))

    # Description
    add_textbox(slide, "Zwischen Tradition und Moderne · VAE · Arabische Halbinsel",
                Inches(0.7), Inches(4.3), Inches(8.5), Inches(0.6),
                font_size=14, italic=True, color=LIGHT_GOLD, align=PP_ALIGN.LEFT)

    # Emoji skyline representation
    add_textbox(slide, "🏙️  🌅  🕌  ✈️  🏖️",
                Inches(0.7), Inches(5.2), Inches(8.5), Inches(0.8),
                font_size=28, color=SAND, align=PP_ALIGN.LEFT)


def create_overview_slide(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide, DARK_BLUE)
    add_rect(slide, 0, 0, Inches(10), Inches(0.15), GOLD)
    add_rect(slide, 0, Inches(7.35), Inches(10), Inches(0.15), GOLD)

    add_textbox(slide, "ÜBERBLICK", Inches(0.5), Inches(0.3), Inches(9), Inches(0.7),
                font_size=36, bold=True, color=GOLD, align=PP_ALIGN.LEFT)
    add_gold_line(slide, Inches(1.1))

    facts = [
        ("📍", "Lage", "Dubai liegt im Nordosten der Vereinigten Arabischen Emirate\nam Persischen Golf."),
        ("👥", "Bevölkerung", "ca. 3,5 Millionen Einwohner (2024)\n~92 % Expatriates aus aller Welt"),
        ("🌡️", "Klima", "Wüstenklima · Sommer bis 50°C\nMilde Winter (20–30°C)"),
        ("💰", "Währung", "Dirham (AED) · 1 EUR ≈ 4 AED"),
        ("🗣️", "Sprache", "Arabisch (offiziell) · Englisch weit verbreitet"),
        ("✈️", "Flughafen", "Dubai International Airport – einer der meistfrequentierten\nder Welt"),
    ]

    cols = [Inches(0.5), Inches(5.1)]
    rows = [Inches(1.4), Inches(2.8), Inches(4.2)]

    for i, (emoji, label, desc) in enumerate(facts):
        col = cols[i % 2]
        row = rows[i // 2]

        add_rect(slide, col, row, Inches(4.3), Inches(1.1), RGBColor(0x10, 0x2A, 0x5E))
        add_textbox(slide, f"{emoji}  {label}", col + Inches(0.15), row + Inches(0.05),
                    Inches(4), Inches(0.4), font_size=14, bold=True, color=GOLD)
        add_textbox(slide, desc, col + Inches(0.15), row + Inches(0.42),
                    Inches(4), Inches(0.65), font_size=10, color=WHITE)


def create_history_slide(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide, DARK_BLUE)
    add_rect(slide, 0, 0, Inches(10), Inches(0.15), GOLD)
    add_rect(slide, 0, Inches(7.35), Inches(10), Inches(0.15), GOLD)

    add_textbox(slide, "GESCHICHTE", Inches(0.5), Inches(0.3), Inches(9), Inches(0.7),
                font_size=36, bold=True, color=GOLD)
    add_gold_line(slide, Inches(1.1))

    timeline = [
        ("1833", "Gründung", "Al Maktoum-Familie übernimmt die Herrschaft über Dubai als unabhängiges Fischereidorf."),
        ("1966", "Ölentdeckung", "Ölfunde verändern die Wirtschaft grundlegend und finanzieren den Aufbau moderner Infrastruktur."),
        ("1971", "Staatsgründung", "Dubai wird Teil der Vereinigten Arabischen Emirate nach dem Abzug Großbritanniens."),
        ("1990–2000", "Diversifizierung", "Dubai setzt auf Tourismus, Handel und Finanzen statt auf Öl als Haupteinnahmequelle."),
        ("2010", "Burj Khalifa", "Eröffnung des höchsten Gebäudes der Welt (828 m) – Symbol des modernen Dubais."),
        ("2020", "Expo 2020", "Dubai richtet die Weltausstellung aus – Thema: \"Connecting Minds, Creating the Future\"."),
    ]

    for i, (year, title, desc) in enumerate(timeline):
        y = Inches(1.3) + i * Inches(1.0)
        add_rect(slide, Inches(0.5), y + Inches(0.1), Inches(1.1), Inches(0.5), DARK_GOLD)
        add_textbox(slide, year, Inches(0.5), y + Inches(0.05), Inches(1.1), Inches(0.55),
                    font_size=11, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        add_textbox(slide, f"{title}:", Inches(1.75), y, Inches(1.5), Inches(0.4),
                    font_size=12, bold=True, color=GOLD)
        add_textbox(slide, desc, Inches(3.3), y, Inches(6.2), Inches(0.5),
                    font_size=10, color=WHITE)


def create_attractions_slide(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide, DARK_BLUE)
    add_rect(slide, 0, 0, Inches(10), Inches(0.15), GOLD)
    add_rect(slide, 0, Inches(7.35), Inches(10), Inches(0.15), GOLD)

    add_textbox(slide, "SEHENSWÜRDIGKEITEN", Inches(0.5), Inches(0.3), Inches(9), Inches(0.7),
                font_size=36, bold=True, color=GOLD)
    add_gold_line(slide, Inches(1.1))

    attractions = [
        ("🏗️", "Burj Khalifa", "828 m hohes Wolkenkratzer-Wahrzeichen\nAussichtsplattform \"At the Top\" auf Etage 124/148"),
        ("🌴", "Palm Jumeirah", "Künstliche Palmeninsel im Persischen Golf\nLuxushotels, Villen & Atlantis Resort"),
        ("🛍️", "Dubai Mall", "Größtes Einkaufszentrum der Welt\nEisbahn, Aquarium & 1.200 Geschäfte"),
        ("🕌", "Al Fahidi Viertel", "Historisches Viertel mit Windturm-Architektur\nMuseen & traditionelle Souks"),
        ("🎢", "Dubai Frame", "150 m hohes Bilderrahmen-Bauwerk\nVerbindet altes und neues Dubai"),
        ("🌊", "Dubai Creek", "Historischer Meeresarm – Herz des alten Dubais\nDhow-Fahrten & Goldmarkt"),
    ]

    for i, (emoji, name, desc) in enumerate(attractions):
        col = Inches(0.5) if i % 3 != 2 else Inches(6.65)
        if i % 3 == 0:
            col = Inches(0.5)
        elif i % 3 == 1:
            col = Inches(3.55)
        else:
            col = Inches(6.65)
        row = Inches(1.4) if i < 3 else Inches(4.2)

        add_rect(slide, col, row, Inches(2.8), Inches(2.5), RGBColor(0x10, 0x2A, 0x5E))
        add_textbox(slide, emoji, col + Inches(0.1), row + Inches(0.1),
                    Inches(0.5), Inches(0.5), font_size=22)
        add_textbox(slide, name, col + Inches(0.1), row + Inches(0.6),
                    Inches(2.6), Inches(0.4), font_size=12, bold=True, color=GOLD)
        add_gold_line(slide, row + Inches(1.05))
        add_textbox(slide, desc, col + Inches(0.1), row + Inches(1.15),
                    Inches(2.6), Inches(1.2), font_size=9, color=WHITE)


def create_economy_slide(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide, DARK_BLUE)
    add_rect(slide, 0, 0, Inches(10), Inches(0.15), GOLD)
    add_rect(slide, 0, Inches(7.35), Inches(10), Inches(0.15), GOLD)

    add_textbox(slide, "WIRTSCHAFT & INNOVATION", Inches(0.5), Inches(0.3), Inches(9), Inches(0.7),
                font_size=36, bold=True, color=GOLD)
    add_gold_line(slide, Inches(1.1))

    # Left column - stats
    add_textbox(slide, "Wirtschaftsdaten", Inches(0.5), Inches(1.3), Inches(4.3), Inches(0.4),
                font_size=16, bold=True, color=GOLD)

    stats = [
        ("📊", "BIP (2023)", "~110 Mrd. USD"),
        ("🏦", "Ölanteil am BIP", "Unter 2 % (Diversifizierung!)"),
        ("✈️", "Tourismus", "17 Mio. Besucher / Jahr"),
        ("🚢", "Hafen Jebel Ali", "Größter Hafen im Nahen Osten"),
        ("💼", "Freizonen", "Über 30 Wirtschaftsfreizonen (0 % Steuer)"),
    ]

    for i, (emoji, label, value) in enumerate(stats):
        y = Inches(1.85) + i * Inches(0.85)
        add_rect(slide, Inches(0.5), y, Inches(4.3), Inches(0.72), RGBColor(0x10, 0x2A, 0x5E))
        add_textbox(slide, f"{emoji}  {label}", Inches(0.65), y + Inches(0.05),
                    Inches(2.5), Inches(0.35), font_size=10, bold=True, color=SAND)
        add_textbox(slide, value, Inches(0.65), y + Inches(0.35),
                    Inches(4), Inches(0.35), font_size=11, color=WHITE)

    # Right column - innovation
    add_textbox(slide, "Innovation & Vision 2040", Inches(5.1), Inches(1.3), Inches(4.4), Inches(0.4),
                font_size=16, bold=True, color=GOLD)

    innovations = [
        "🤖  Autonome Fahrzeuge & KI-Polizei",
        "☀️  Weltgrößte Solaranlage (MBR Solar Park)",
        "🚀  Dubai Future Foundation",
        "💻  Smart City – 1.000+ digitale Services",
        "🌿  Netto-Null-Emissionen bis 2050",
        "🛸  Hyperloop-Projekt nach Abu Dhabi",
    ]

    for i, item in enumerate(innovations):
        y = Inches(1.85) + i * Inches(0.85)
        add_rect(slide, Inches(5.1), y, Inches(4.4), Inches(0.72), RGBColor(0x10, 0x2A, 0x5E))
        add_textbox(slide, item, Inches(5.25), y + Inches(0.15),
                    Inches(4.1), Inches(0.55), font_size=10, color=WHITE)


def create_culture_slide(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide, DARK_BLUE)
    add_rect(slide, 0, 0, Inches(10), Inches(0.15), GOLD)
    add_rect(slide, 0, Inches(7.35), Inches(10), Inches(0.15), GOLD)

    add_textbox(slide, "KULTUR & GESELLSCHAFT", Inches(0.5), Inches(0.3), Inches(9), Inches(0.7),
                font_size=36, bold=True, color=GOLD)
    add_gold_line(slide, Inches(1.1))

    sections = [
        ("🕌", "Religion & Tradition",
         "• Islam ist Staatsreligion\n• Ramadan: besondere Regeln für Besucher\n• Freitag & Samstag = Wochenende\n• Respektvolle Kleidung in der Öffentlichkeit"),
        ("🍽️", "Kulinarik",
         "• Internationale Küche aus 200+ Ländern\n• Traditionell: Hummus, Shawarma, Machboos\n• Zahlreiche Michelin-Sterne-Restaurants\n• Alkohol nur in lizenzierten Hotels & Bars"),
        ("🎭", "Kunst & Unterhaltung",
         "• Dubai Opera (2016 eröffnet)\n• Dubai Art Season & Design Week\n• Global Village – Kulturfestival\n• Formel 1 nahe: Abu Dhabi Grand Prix"),
        ("🌍", "Multikulturalität",
         "• Über 200 Nationalitäten\n• Sprachen: Arabisch, Hindi, Englisch, Urdu\n• Toleranzpolitik der Regierung\n• Koexistenz von Moscheen, Kirchen & Tempeln"),
    ]

    positions = [
        (Inches(0.5), Inches(1.3)),
        (Inches(5.1), Inches(1.3)),
        (Inches(0.5), Inches(4.1)),
        (Inches(5.1), Inches(4.1)),
    ]

    for (emoji, title, content), (col, row) in zip(sections, positions):
        add_rect(slide, col, row, Inches(4.3), Inches(2.6), RGBColor(0x10, 0x2A, 0x5E))
        add_textbox(slide, f"{emoji}  {title}", col + Inches(0.15), row + Inches(0.1),
                    Inches(4), Inches(0.45), font_size=14, bold=True, color=GOLD)
        add_gold_line(slide, row + Inches(0.6))
        add_textbox(slide, content, col + Inches(0.15), row + Inches(0.75),
                    Inches(4), Inches(1.8), font_size=10, color=WHITE)


def create_summary_slide(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide, DARK_BLUE)
    add_rect(slide, 0, 0, Inches(10), Inches(0.15), GOLD)
    add_rect(slide, 0, Inches(7.35), Inches(10), Inches(0.15), GOLD)

    add_textbox(slide, "FAZIT", Inches(0.5), Inches(0.3), Inches(9), Inches(0.7),
                font_size=36, bold=True, color=GOLD)
    add_gold_line(slide, Inches(1.1))

    add_textbox(slide,
                "Dubai – eine Stadt, die Grenzen sprengt",
                Inches(0.5), Inches(1.3), Inches(9), Inches(0.7),
                font_size=24, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    points = [
        ("🚀", "Rekordhalter", "Höchstes Gebäude · größte Einkaufsmetropole · meistbesuchter Flughafen"),
        ("🌐", "Weltstadt", "Treffpunkt von 200+ Nationen – multikulturell, tolerant, kosmopolitisch"),
        ("💡", "Pionier", "Smart City, KI, erneuerbare Energien – Dubai gestaltet die Zukunft aktiv"),
        ("⚖️", "Balance", "Zwischen islamischer Tradition und globalem Modernismus"),
        ("📈", "Vorbild", "Wirtschaftliche Transformation: Von Fischerdorf zur Weltmetropole in 60 Jahren"),
    ]

    for i, (emoji, label, desc) in enumerate(points):
        y = Inches(2.2) + i * Inches(0.95)
        add_rect(slide, Inches(0.5), y, Inches(9), Inches(0.8), RGBColor(0x10, 0x2A, 0x5E))
        add_textbox(slide, emoji, Inches(0.6), y + Inches(0.15), Inches(0.5), Inches(0.5), font_size=18)
        add_textbox(slide, label, Inches(1.2), y + Inches(0.05), Inches(1.5), Inches(0.4),
                    font_size=13, bold=True, color=GOLD)
        add_textbox(slide, desc, Inches(2.8), y + Inches(0.15), Inches(6.5), Inches(0.55),
                    font_size=11, color=WHITE)

    add_textbox(slide, "\"The sky is not the limit – it's just the beginning.\"",
                Inches(0.5), Inches(7.0), Inches(9), Inches(0.4),
                font_size=11, italic=True, color=SAND, align=PP_ALIGN.CENTER)


def main():
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)

    create_title_slide(prs)
    create_overview_slide(prs)
    create_history_slide(prs)
    create_attractions_slide(prs)
    create_economy_slide(prs)
    create_culture_slide(prs)
    create_summary_slide(prs)

    output_path = "/home/user/Ticket-Bot/Dubai_Praesentation.pptx"
    prs.save(output_path)
    print(f"Präsentation gespeichert: {output_path}")
    print(f"Folien: {len(prs.slides)}")


if __name__ == "__main__":
    main()
