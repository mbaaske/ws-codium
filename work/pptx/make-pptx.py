from pptx import Presentation
from pptx.util import Inches, Pt

# 1. Präsentation initialisieren
prs = Presentation()

# --- FOLIE 1: Titelfolie ---
# Layout 0 ist typischerweise das Titel-Layout
slide_layout_title = prs.slide_layouts[0]
slide1 = prs.slides.add_slide(slide_layout_title)

# Titel und Untertitel befüllen
title = slide1.shapes.title
subtitle = slide1.placeholders[1]

title.text = "Automatisierte Präsentation"
subtitle.text = "Erstellt mit python-pptx in VSCodium"

# --- FOLIE 2: Inhalt & Aufzählung ---
# Layout 1 ist typischerweise "Titel und Inhalt"
slide_layout_content = prs.slide_layouts[1]
slide2 = prs.slides.add_slide(slide_layout_content)

# Titel der zweiten Folie
slide2.shapes.title.text = "Ihre Vorteile mit Python"

# Inhalt als Aufzählungspunkte hinzufügen
content_placeholder = slide2.placeholders[1]
text_frame = content_placeholder.text_frame
text_frame.text = "Warum python-pptx nutzen?"

# Weitere Stichpunkte anhängen
p1 = text_frame.add_paragraph()
p1.text = "• Zeitersparnis durch Automatisierung"
p1.level = 0

p2 = text_frame.add_paragraph()
p2.text = "• Perfekt integrierbar in Quarto-Workflows"
p2.level = 0

# 3. Präsentation speichern
output_path = "meine_praesentation.pptx"
prs.save(output_path)
print(f"Erfolgreich gespeichert unter: {output_path}")
