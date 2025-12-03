from pptx import Presentation
from pptx.util import Inches

# Create a new presentation
prs = Presentation()

def add_slide(title, content):
    slide_layout = prs.slide_layouts[1]
    slide = prs.slides.add_slide(slide_layout)
    slide.shapes.title.text = title
    content_box = slide.placeholders[1]
    content_box.text = content

# Slide 1 – Title Slide
slide_layout = prs.slide_layouts[0]
slide = prs.slides.add_slide(slide_layout)
slide.shapes.title.text = "Electrical Chimney in Home"
slide.placeholders[1].text = "Prepared by: Revanshi Pateriya\nB.Tech CSE – 1st Year\nLovely Professional University"

# Slide 2 – Introduction
add_slide("Introduction",
    "An electrical chimney is a kitchen appliance designed to remove smoke, odors, and oil particles generated during cooking. "
    "It improves indoor air quality and maintains cleanliness by filtering and expelling the unwanted fumes.\n\n"
    "Electrical chimneys are essential in modern homes for maintaining a hygienic and odor-free cooking environment."
)

# Slide 3 – Working Principle
add_slide("Working Principle",
    "Electrical chimneys operate using a suction motor that draws in air filled with smoke, grease, and odors. "
    "The air passes through filters (baffle, mesh, or carbon) that trap oil and particles. "
    "Clean air is then expelled outside through a duct or recirculated after purification.\n\n"
    "Key Components:\n• Motor and Fan\n• Filters\n• Duct or Exhaust Pipe\n• Control Panel"
)

# Slide 4 – Types and Features
add_slide("Types and Features",
    "Common Types:\n• Wall-mounted Chimney\n• Island Chimney\n• Built-in Chimney\n\n"
    "Modern Features:\n• Auto-clean technology\n• LED lighting\n• Touch control panels\n• Adjustable suction power\n• Low noise operation"
)

# Slide 5 – Advantages and References
add_slide("Advantages and References",
    "Advantages:\n• Keeps kitchen air clean and odor-free\n• Prevents grease accumulation\n• Enhances hygiene and comfort\n• Improves aesthetics of modern kitchens\n\n"
    "References:\n1. Hindware Appliances – www.hindwareappliances.com\n2. Faber India – www.faberindia.com\n3. Elica India – www.elicaindia.com"
)

# Save the file
prs.save("Electrical_Chimney_in_Home_Revanshi_Pateriya.pptx")
print("✅ PowerPoint saved as 'Electrical_Chimney_in_Home_Revanshi_Pateriya.pptx'")
