from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

# Create presentation
prs = Presentation()

# Define title layout
title_slide_layout = prs.slide_layouts[0]

# 1. Cover Slide
slide = prs.slides.add_slide(title_slide_layout)
title = slide.shapes.title
subtitle = slide.placeholders[1]
title.text = "TechCorp IAM Implementation Plan"
subtitle.text = "Enhancing Security • Streamlining Access • Driving Efficiency"

# 2. Agenda
slide_layout = prs.slide_layouts[1]
slide = prs.slides.add_slide(slide_layout)
shapes = slide.shapes
shapes.title.text = "Agenda"
content = slide.placeholders[1].text = (
    "1. IAM High-Level Architecture\n"
    "2. User Lifecycle Management\n"
    "3. Implementation Roadmap\n"
    "4. Access Control Model\n"
    "5. Integration Challenges\n"
    "6. Key Benefits\n"
    "7. Next Steps"
)

# 3. IAM High-Level Architecture
slide = prs.slides.add_slide(prs.slide_layouts[5])
shapes = slide.shapes
shapes.title.text = "IAM High-Level Architecture"
txBox = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(3))
tf = txBox.text_frame
tf.text = "Users → IAM Platform → Applications / Cloud / Data\n\nCore: Authentication, Authorization, Audit, SSO"

# 4. User Lifecycle Flow
slide = prs.slides.add_slide(prs.slide_layouts[5])
slide.shapes.title.text = "User Lifecycle Management"
txBox = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(3))
tf = txBox.text_frame
tf.text = "Joiner → Mover → Leaver\nAutomated provisioning, role updates, de-provisioning"

# 5. Implementation Roadmap
slide = prs.slides.add_slide(prs.slide_layouts[5])
slide.shapes.title.text = "Implementation Roadmap"
txBox = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(3))
tf = txBox.text_frame
tf.text = (
    "Phase 1: Planning & Assessment\n"
    "Phase 2: Pilot Deployment\n"
    "Phase 3: Enterprise Rollout\n"
    "Phase 4: Optimization & Monitoring"
)

# 6. Access Control Model
slide = prs.slides.add_slide(prs.slide_layouts[5])
slide.shapes.title.text = "Access Control Model"
txBox = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(3))
tf = txBox.text_frame
tf.text = "Zero Trust Approach:\n - Identity Verification\n - Device Trust\n - Least Privilege\n - Continuous Monitoring"

# 7. Integration Challenges
slide = prs.slides.add_slide(prs.slide_layouts[5])
slide.shapes.title.text = "Integration Challenges & Solutions"
txBox = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(3))
tf = txBox.text_frame
tf.text = (
    "Legacy Systems → Use connectors/APIs\n"
    "Cloud Apps → SAML/OAuth integration\n"
    "Third-Party Apps → Federation & provisioning\n"
    "Security → Encryption, MFA, Logging"
)

# 8. Key Benefits
slide = prs.slides.add_slide(prs.slide_layouts[5])
slide.shapes.title.text = "Key Benefits for TechCorp"
txBox = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(3))
tf = txBox.text_frame
tf.text = (
    "• Enhanced Security & Compliance\n"
    "• Automated User Management\n"
    "• Improved Productivity & UX\n"
    "• Scalable & Future-Ready"
)

# 9. Next Steps
slide = prs.slides.add_slide(prs.slide_layouts[5])
slide.shapes.title.text = "Closing & Next Steps"
txBox = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(3))
tf = txBox.text_frame
tf.text = "✓ Approve implementation roadmap\n✓ Assign project team\n✓ Begin Phase 1 – Planning"

# Save presentation
prs.save("TechCorp_IAM_Implementation_Plan.pptx")
print("Presentation created successfully!")
