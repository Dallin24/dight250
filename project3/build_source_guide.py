"""Build the editable Word source guide for the Pixel / Signal exhibit."""

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


OUT = "sources.docx"
ACCENT = "A6DB52"
INK = "17202C"
MUTED = "566274"
PALE = "EEF3E8"
LIGHT = "F3F5F8"


eras = [
    {
        "title": "01 · Arcade origins",
        "range": "1971–1979",
        "web_page": "arcade-origins.html",
        "milestones": [
            {
                "date": "1971",
                "event": "Computer Space",
                "context": "Nolan Bushnell and Ted Dabney adapted the university-computer game Spacewar! into a cabinet for Nutting Associates. It placed a video game in an amusement setting, where a player could pay for a turn without needing access to a research computer.",
                "impact": "It tested the coin-op model and showed that a screen-based game could join arcades alongside pinball and other attractions.",
                "sources": "A1",
            },
            {
                "date": "1972",
                "event": "Magnavox Odyssey & Pong",
                "context": "Magnavox brought Ralph Baer’s television-game system to consumers as the Odyssey, often identified as the first home video game console. That same year, Atari released the arcade hit Pong, a table-tennis game inspired by the Odyssey’s tennis game.",
                "impact": "Games could be both a public social attraction and a new kind of living-room entertainment.",
                "sources": "A1, A2, A3",
            },
            {
                "date": "1977",
                "event": "Atari VCS / 2600",
                "context": "Atari’s Video Computer System launched with game cartridges that owners could swap instead of buying a separate console for every game. The cartridge model made the machine a platform whose library could grow over time; the system was later renamed the Atari 2600.",
                "impact": "Replaceable software helped establish the console-and-game-library model that still shapes the industry.",
                "sources": "A5",
            },
            {
                "date": "1978",
                "event": "Space Invaders",
                "context": "Taito’s fixed-screen shooter turned waves of descending aliens into a tense test of timing and score. Its escalating pace and memorable pixel silhouettes helped make arcade games a fixture of popular culture and set a template for the shooter genre.",
                "impact": "A recognizable game could draw players back for another attempt—and make a cabinet a destination, not just a novelty.",
                "sources": "A4",
            },
        ],
    },
    {
        "title": "02 · Play moves home",
        "range": "1980–1993",
        "web_page": "console-revolution.html",
        "milestones": [
            {
                "date": "1980",
                "event": "Pac-Man",
                "context": "Namco’s maze game asked players to collect dots while avoiding four ghosts. Its friendly lead character, distinct personalities, and approachable rules helped gaming cross into merchandise, television, and everyday pop culture.",
                "impact": "It broadened the image of who games were for and showed that a game character could live beyond the screen.",
                "sources": "B1",
            },
            {
                "date": "1983",
                "event": "North American video game crash",
                "context": "After rapid growth, the North American home-console market contracted sharply. Crowded shelves, an oversupply of consoles and games, changing competition from home computers, and consumer skepticism all contributed; no single game or company explains the downturn.",
                "impact": "The crash exposed how fragile a fast-growing market could be and raised the value of quality control, clear branding, and consumer trust.",
                "sources": "B2",
            },
            {
                "date": "1985–86",
                "event": "Nintendo Entertainment System",
                "context": "Nintendo reintroduced its Famicom console to North America as the NES, starting with a limited New York test in 1985 before broader distribution in 1986. The system’s recognizable games and curated platform helped rebuild confidence in dedicated consoles after the market crash.",
                "impact": "The NES helped restore the console business in North America and established Nintendo as a defining platform holder.",
                "sources": "B2, B3",
            },
            {
                "date": "1989",
                "event": "Game Boy & Tetris",
                "context": "Nintendo’s Game Boy put interchangeable games on a compact, battery-powered handheld. In North America, the portable system launched alongside Tetris, a puzzle game that worked in short sessions and appealed well beyond action-game fans.",
                "impact": "Portable hardware made gaming fit commutes, travel, and spare moments—not only a television and a fixed place to play.",
                "sources": "B4, B5",
            },
            {
                "date": "1993",
                "event": "Doom",
                "context": "id Software released Doom for MS-DOS in an episodic shareware format: players could try the first episode and pay for the rest. Its fast first-person action, multiplayer deathmatches, and mod-friendly files spread through bulletin boards, networks, and player communities.",
                "impact": "It helped popularize PC shooters, player-made content, and the idea that multiplayer could become part of a game’s identity.",
                "sources": "B6",
            },
        ],
    },
    {
        "title": "03 · 3D & connected worlds",
        "range": "1994–2006",
        "web_page": "3d-networked.html",
        "milestones": [
            {
                "date": "1994–95",
                "event": "PlayStation & CD-ROM",
                "context": "Sony’s PlayStation launched in Japan in 1994 and reached North America and Europe in 1995. CD-ROM offered more storage than the cartridges used by several rivals, supporting richer audio, video, and 3D game content while changing how publishers produced and distributed games.",
                "impact": "Disc-based games made expansive worlds and cinematic presentation practical for a mass-market console.",
                "sources": "C1, C2",
            },
            {
                "date": "1996",
                "event": "Super Mario 64",
                "context": "Launching with the Nintendo 64, Super Mario 64 translated a familiar platform series into open 3D levels. Its analog stick let players vary movement speed and direction, while the camera became part of the challenge of reading a three-dimensional space.",
                "impact": "It offered a widely influential model for camera control and movement in 3D platform games.",
                "sources": "C3",
            },
            {
                "date": "1999",
                "event": "EverQuest",
                "context": "Verant Interactive’s online role-playing game placed thousands of subscribers in a persistent fantasy world. Players formed groups, guilds, and routines that continued whether any one person was logged in or not.",
                "impact": "Persistent worlds made other players part of the game’s ongoing story and helped establish the modern MMORPG model.",
                "sources": "C4",
            },
            {
                "date": "2002",
                "event": "Xbox Live",
                "context": "Microsoft launched Xbox Live as a unified online service for the original Xbox. A shared identity, friends list, matchmaking, voice communication, and downloadable content made online play a more consistent part of console gaming.",
                "impact": "The service helped make online accounts and networked multiplayer expected features for later consoles.",
                "sources": "C5",
            },
            {
                "date": "2004",
                "event": "World of Warcraft",
                "context": "Blizzard’s subscription-based MMORPG opened in North America in 2004 and in Europe in 2005. It combined quests, cooperative dungeons, guilds, and a persistent world in a form that brought a huge audience into online role-playing.",
                "impact": "It showed how an online game could become a long-running social space, supported by regular updates and a subscription service.",
                "sources": "C6",
            },
        ],
    },
    {
        "title": "04 · Always on",
        "range": "2007–now",
        "web_page": "streaming-esports.html",
        "milestones": [
            {
                "date": "2008",
                "event": "The App Store",
                "context": "Apple opened the iPhone App Store in July 2008 with hundreds of applications available to download. Touchscreens, motion sensors, and a centralized marketplace gave developers a new route to players and helped make mobile gaming an everyday option for people who did not own a dedicated game system.",
                "impact": "A phone could become a game platform through software updates, widening access and changing how games were discovered and sold.",
                "sources": "D1, D2",
            },
            {
                "date": "2011",
                "event": "Twitch launches",
                "context": "Twitch began as a live video platform focused on games, growing out of Justin.tv. It gave players a public channel to stream their own play and gave esports organizers a scalable way to reach viewers beyond an in-person venue or television schedule.",
                "impact": "Watching games became a regular part of gaming culture—and spectators could chat, react, and build communities around broadcasts.",
                "sources": "D3",
            },
            {
                "date": "2011",
                "event": "League of Legends World Championship",
                "context": "Riot Games held the first League of Legends World Championship at DreamHack Summer in Sweden. The event brought eight teams from several regions together for a US$100,000 prize pool, creating a recurring championship around a game that was still building its competitive scene.",
                "impact": "A publisher-backed world final gave players a clear competitive destination and fans a story to follow each season.",
                "sources": "D4",
            },
            {
                "date": "2011",
                "event": "The International",
                "context": "Valve introduced its Dota 2 championship at Gamescom in 2011 with a US$1.6 million prize pool. The tournament drew global attention to competitive PC gaming and helped establish the model of a developer-backed annual championship.",
                "impact": "Large publisher-funded events turned elite play into a major live production and accelerated investment in professional teams.",
                "sources": "D5",
            },
            {
                "date": "2024–25",
                "event": "Olympic Esports Games: a plan in motion",
                "context": "In 2024, the International Olympic Committee approved creating Olympic Esports Games and announced a Saudi partnership. In October 2025, the IOC and its partners said they would end that cooperation; the IOC said it would develop a new approach and seek a new partnership model. The milestone is institutional recognition, while the event’s format and timing remain unsettled.",
                "impact": "Esports’ path into established sporting structures became visible—and showed how game selection, values, and governance can shape that path.",
                "sources": "D6, D7",
            },
        ],
    },
]


sources = [
    ("A1", "Video Game History", "Smithsonian Institution", "https://www.si.edu/spotlight/the-father-of-the-video-game-the-ralph-baer-prototypes-and-electronic-games/video-game-history", "Computer Space; Odyssey and Pong context."),
    ("A2", "Magnavox Odyssey", "Wikipedia", "https://en.wikipedia.org/wiki/Magnavox_Odyssey", "Odyssey release and its place as a first home console."),
    ("A3", "Pong", "Wikipedia", "https://en.wikipedia.org/wiki/Pong", "Pong release and relationship to the Odyssey tennis game."),
    ("A4", "Space Invaders", "Wikipedia", "https://en.wikipedia.org/wiki/Space_Invaders", "Release, gameplay, genre, and cultural impact."),
    ("A5", "Atari 2600", "Wikipedia", "https://en.wikipedia.org/wiki/Atari_2600", "Atari VCS release and cartridge model."),
    ("B1", "Pac-Man", "Wikipedia", "https://en.wikipedia.org/wiki/Pac-Man", "Game design, release, and cultural reach."),
    ("B2", "Video Game History", "HISTORY", "https://www.history.com/articles/history-of-video-games", "North American crash and recovery context."),
    ("B3", "Nintendo Entertainment System", "Wikipedia", "https://en.wikipedia.org/wiki/Nintendo_Entertainment_System", "NES North American launch and market context."),
    ("B4", "Game Boy", "Wikipedia", "https://en.wikipedia.org/wiki/Game_Boy", "Handheld system and launch context."),
    ("B5", "Tetris (Game Boy video game)", "Wikipedia", "https://en.wikipedia.org/wiki/Tetris_(Game_Boy_video_game)", "Game Boy edition and release context."),
    ("B6", "Doom (1993 video game)", "Wikipedia", "https://en.wikipedia.org/wiki/Doom_(1993_video_game)", "Shareware release, multiplayer, and modding."),
    ("C1", "PlayStation (console)", "Wikipedia", "https://en.wikipedia.org/wiki/PlayStation_(console)", "Launch chronology and CD-ROM platform context."),
    ("C2", "PlayStation 1994", "PlayStation history", "https://www.playstation.com/en-us/playstation-history/1994-ps-one/", "Official launch history and disc capacity context."),
    ("C3", "Super Mario 64", "Wikipedia", "https://en.wikipedia.org/wiki/Super_Mario_64", "Release, 3D play, and control context."),
    ("C4", "EverQuest", "Wikipedia", "https://en.wikipedia.org/wiki/EverQuest", "Release and persistent multiplayer world context."),
    ("C5", "Xbox Live", "Wikipedia", "https://en.wikipedia.org/wiki/Xbox_Live", "Launch and online console service features."),
    ("C6", "World of Warcraft", "Wikipedia", "https://en.wikipedia.org/wiki/World_of_Warcraft", "Launch chronology and subscription MMORPG context."),
    ("D1", "iPhone App Store Downloads Top 10 Million in First Weekend", "Apple Newsroom", "https://www.apple.com/newsroom/2008/07/14iPhone-App-Store-Downloads-Top-10-Million-in-First-Weekend/", "App Store launch date, size, and mobile capabilities."),
    ("D2", "App Store (Apple)", "Wikipedia", "https://en.wikipedia.org/wiki/App_Store_(Apple)", "App Store launch and distribution context."),
    ("D3", "Twitch (service)", "Wikipedia", "https://en.wikipedia.org/wiki/Twitch_(service)", "Twitch launch, game streaming, and esports broadcasts."),
    ("D4", "League of Legends World Championship", "Wikipedia", "https://en.wikipedia.org/wiki/League_of_Legends_World_Championship", "First championship, date, teams, and prize pool."),
    ("D5", "The International (esports)", "Wikipedia", "https://en.wikipedia.org/wiki/The_International_(esports)", "First tournament and launch-era prize pool."),
    ("D6", "IOC enters a new era with the creation of Olympic Esports Games", "International Olympic Committee", "https://www.olympics.com/ioc/news/ioc-enters-a-new-era-with-the-creation-of-olympic-esports-games-first-games-in-2025-in-saudi-arabia", "2024 approval and original partnership announcement."),
    ("D7", "IOC statement on the Olympic Esports Games", "International Olympic Committee", "https://www.olympics.com/ioc/news/ioc-statement-on-the-olympic-esports-games", "2025 end of cooperation and new-model statement."),
]


def shade(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=85, start=95, bottom=85, end=95):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for edge, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{edge}"))
        if node is None:
            node = OxmlElement(f"w:{edge}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def set_repeat_table_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def prevent_row_split(row):
    tr_pr = row._tr.get_or_add_trPr()
    tr_pr.append(OxmlElement("w:cantSplit"))


def set_cell_text(cell, text, *, bold=False, color=INK, size=8.4, font="Aptos"):
    cell.text = ""
    paragraph = cell.paragraphs[0]
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.line_spacing = 1.08
    run = paragraph.add_run(text)
    run.bold = bold
    run.font.name = font
    run.font.size = Pt(size)
    run.font.color.rgb = RGBColor.from_string(color)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    set_cell_margins(cell)


def add_hyperlink(paragraph, text, url, *, color="176C77", underline=True, size=8.2):
    part = paragraph.part
    relationship_id = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), relationship_id)
    run = OxmlElement("w:r")
    run_properties = OxmlElement("w:rPr")
    color_element = OxmlElement("w:color")
    color_element.set(qn("w:val"), color)
    run_properties.append(color_element)
    size_element = OxmlElement("w:sz")
    size_element.set(qn("w:val"), str(round(size * 2)))
    run_properties.append(size_element)
    if underline:
        underline_element = OxmlElement("w:u")
        underline_element.set(qn("w:val"), "single")
        run_properties.append(underline_element)
    run.append(run_properties)
    text_element = OxmlElement("w:t")
    text_element.text = text
    run.append(text_element)
    hyperlink.append(run)
    paragraph._p.append(hyperlink)
    return hyperlink


def add_page_number(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = paragraph.add_run("PIXEL / SIGNAL    •    ")
    run.font.name = "Aptos"
    run.font.size = Pt(8)
    run.font.color.rgb = RGBColor.from_string(MUTED)
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), "PAGE")
    paragraph._p.append(field)


doc = Document()
section = doc.sections[0]
section.orientation = WD_ORIENT.LANDSCAPE
section.page_width = Inches(11)
section.page_height = Inches(8.5)
section.top_margin = Inches(0.55)
section.bottom_margin = Inches(0.55)
section.left_margin = Inches(0.55)
section.right_margin = Inches(0.55)
section.header_distance = Inches(0.25)
section.footer_distance = Inches(0.25)

normal = doc.styles["Normal"]
normal.font.name = "Aptos"
normal.font.size = Pt(9)
normal.font.color.rgb = RGBColor.from_string(INK)
normal.paragraph_format.space_after = Pt(5)

for style_name, font_size, color in (("Title", 29, INK), ("Heading 1", 19, INK), ("Heading 2", 12, INK)):
    style = doc.styles[style_name]
    style.font.name = "Aptos Display" if style_name == "Title" else "Aptos"
    style.font.size = Pt(font_size)
    style.font.bold = True
    style.font.color.rgb = RGBColor.from_string(color)

header = section.header.paragraphs[0]
header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
header_run = header.add_run("EDITORIAL REFERENCE  /  CONTENT & SOURCES")
header_run.font.name = "Aptos"
header_run.font.size = Pt(8)
header_run.font.bold = True
header_run.font.color.rgb = RGBColor.from_string(MUTED)
add_page_number(section.footer.paragraphs[0])

cover_tag = doc.add_paragraph()
cover_tag.paragraph_format.space_before = Pt(38)
cover_tag.paragraph_format.space_after = Pt(5)
tag_run = cover_tag.add_run("PIXEL  /  SIGNAL     •     PROJECT 3")
tag_run.font.name = "Aptos"
tag_run.font.size = Pt(9)
tag_run.font.bold = True
tag_run.font.color.rgb = RGBColor.from_string("5D7F28")

title = doc.add_paragraph(style="Title")
title.paragraph_format.space_after = Pt(4)
title.add_run("A playable history of video games")

subtitle = doc.add_paragraph()
subtitle.paragraph_format.space_after = Pt(20)
subtitle_run = subtitle.add_run("Exhibit content tables & source register")
subtitle_run.font.name = "Aptos"
subtitle_run.font.size = Pt(17)
subtitle_run.font.color.rgb = RGBColor.from_string(MUTED)

intro = doc.add_paragraph()
intro.paragraph_format.space_after = Pt(12)
intro.add_run("This companion document records the milestones, context, stated impact, and references used across the four web timeline pages. Source IDs use the page letter plus each reference’s order in that page’s numbered footnotes. The web pages link from the milestone superscript to the reference list and back again.")

info = doc.add_table(rows=1, cols=3)
info.alignment = WD_TABLE_ALIGNMENT.LEFT
info.autofit = False
for cell, label, value in zip(info.rows[0].cells, ("SCOPE", "REVIEWED", "VISUAL ASSETS"), ("1971–2025 milestones", "30 November 2026", "CSS-built; no external images")):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    label_run = p.add_run(label + "\n")
    label_run.bold = True
    label_run.font.name = "Aptos"
    label_run.font.size = Pt(8)
    label_run.font.color.rgb = RGBColor.from_string("5D7F28")
    value_run = p.add_run(value)
    value_run.font.name = "Aptos"
    value_run.font.size = Pt(10)
    value_run.font.color.rgb = RGBColor.from_string(INK)
    shade(cell, PALE)
    set_cell_margins(cell, top=150, start=160, bottom=150, end=160)

doc.add_paragraph()
note = doc.add_paragraph()
note.paragraph_format.space_after = Pt(0)
note_run = note.add_run("Update note: the last timeline page includes the IOC’s 2024 Olympic Esports Games announcement and its October 2025 statement ending the original partnership. It describes the initiative as evolving rather than presenting the original schedule as current.")
note_run.italic = True
note_run.font.size = Pt(9)
note_run.font.color.rgb = RGBColor.from_string(MUTED)


def add_milestone_table(era):
    widths = [1.55, 4.03, 3.63, 0.64]
    table = doc.add_table(rows=1, cols=4)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    table.style = "Table Grid"
    headers = ("Date / milestone", "Context", "Impact", "Source ID")
    header_row = table.rows[0]
    set_repeat_table_header(header_row)
    prevent_row_split(header_row)
    for idx, (cell, text) in enumerate(zip(header_row.cells, headers)):
        cell.width = Inches(widths[idx])
        set_cell_text(cell, text, bold=True, color="FFFFFF", size=8.2)
        shade(cell, "263341")
    for item in era["milestones"]:
        row = table.add_row()
        prevent_row_split(row)
        row_data = [f"{item['date']}\n{item['event']}", item["context"], item["impact"], item["sources"]]
        for idx, (cell, text) in enumerate(zip(row.cells, row_data)):
            cell.width = Inches(widths[idx])
            is_emphasis = idx in (0, 3)
            set_cell_text(cell, text, bold=is_emphasis, color=("45631F" if idx == 0 else INK), size=(8.1 if idx != 3 else 7.7))
            shade(cell, "F7F9F4" if len(table.rows) % 2 == 0 else "FFFFFF")
    return table


for era in eras:
    doc.add_page_break()
    heading = doc.add_paragraph(style="Heading 1")
    heading.paragraph_format.space_after = Pt(2)
    heading.add_run(era["title"])
    sub = doc.add_paragraph()
    sub.paragraph_format.space_after = Pt(12)
    range_run = sub.add_run(f"{era['range']}   ·   Web page: ")
    range_run.font.size = Pt(9)
    range_run.font.color.rgb = RGBColor.from_string(MUTED)
    add_hyperlink(sub, era["web_page"], era["web_page"], size=8.6)
    add_milestone_table(era)

doc.add_page_break()
heading = doc.add_paragraph(style="Heading 1")
heading.paragraph_format.space_after = Pt(3)
heading.add_run("Source register")
intro = doc.add_paragraph("The IDs below are the editorial key used in the milestone tables. The web pages show these sources as numbered footnotes; this register groups each reference by era and states what it supports.")
intro.paragraph_format.space_after = Pt(9)

source_to_era = {"A": "01 · Arcade origins", "B": "02 · Play moves home", "C": "03 · 3D & connected worlds", "D": "04 · Always on"}
source_table = doc.add_table(rows=1, cols=5)
source_table.alignment = WD_TABLE_ALIGNMENT.CENTER
source_table.autofit = False
source_table.style = "Table Grid"
source_widths = [0.52, 1.88, 1.55, 3.85, 1.95]
source_headers = ("ID", "Era", "Reference", "Source URL", "Supports")
set_repeat_table_header(source_table.rows[0])
prevent_row_split(source_table.rows[0])
for idx, (cell, text) in enumerate(zip(source_table.rows[0].cells, source_headers)):
    cell.width = Inches(source_widths[idx])
    set_cell_text(cell, text, bold=True, color="FFFFFF", size=8)
    shade(cell, "263341")

for row_index, (source_id, title, publisher, url, supports) in enumerate(sources):
    row = source_table.add_row()
    prevent_row_split(row)
    era_name = source_to_era[source_id[0]]
    cells = row.cells
    for idx, cell in enumerate(cells):
        cell.width = Inches(source_widths[idx])
        shade(cell, "F7F9F4" if row_index % 2 == 0 else "FFFFFF")
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        set_cell_margins(cell, top=70, start=85, bottom=70, end=85)
    set_cell_text(cells[0], source_id, bold=True, color="45631F", size=7.8)
    set_cell_text(cells[1], era_name, color=INK, size=7.4)
    cells[2].text = ""
    p = cells[2].paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    add_hyperlink(p, title, url, size=7.5)
    publisher_run = p.add_run(f"\n{publisher}")
    publisher_run.font.name = "Aptos"
    publisher_run.font.size = Pt(7.1)
    publisher_run.font.color.rgb = RGBColor.from_string(MUTED)
    cells[3].text = ""
    p = cells[3].paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    url_run = p.add_run(url)
    url_run.font.name = "Aptos"
    url_run.font.size = Pt(6.7)
    url_run.font.color.rgb = RGBColor.from_string(MUTED)
    set_cell_text(cells[4], supports, color=INK, size=7.2)

endnote = doc.add_paragraph()
endnote.paragraph_format.space_before = Pt(9)
endnote.paragraph_format.space_after = Pt(0)
endnote_run = endnote.add_run("Source mix: Wikipedia is used for many game and platform summaries; institutional and first-party references supplement the Smithsonian-origin material, App Store context, PlayStation history, and IOC announcements. For major revisions, confirm dates and current organizational plans against primary sources.")
endnote_run.italic = True
endnote_run.font.name = "Aptos"
endnote_run.font.size = Pt(8)
endnote_run.font.color.rgb = RGBColor.from_string(MUTED)

doc.core_properties.title = "Pixel / Signal — A playable history of video games"
doc.core_properties.subject = "Exhibit milestone tables and linked source register"
doc.core_properties.author = "Project 3"
doc.core_properties.keywords = "video games, history, exhibit, source guide, esports"
doc.save(OUT)
print(f"Created {OUT} with {sum(len(era['milestones']) for era in eras)} milestones and {len(sources)} source records.")
