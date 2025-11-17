#!/usr/bin/env python3
"""
Professional Cybersecurity PowerPoint Template Generator
Creates a comprehensive, visually appealing presentation on cybersecurity topics
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor

def add_title_slide(prs):
    """Add professional title slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank layout
    
    # Background color - Dark blue
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(13, 27, 62)
    
    # Main title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(2.5), Inches(9), Inches(1.5))
    title_frame = title_box.text_frame
    title_frame.text = "CYBERSECURITY"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(66)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)
    title_para.alignment = PP_ALIGN.CENTER
    
    # Subtitle
    subtitle_box = slide.shapes.add_textbox(Inches(0.5), Inches(4.2), Inches(9), Inches(0.8))
    subtitle_frame = subtitle_box.text_frame
    subtitle_frame.text = "Protecting Your Digital Assets in the Modern Era"
    subtitle_para = subtitle_frame.paragraphs[0]
    subtitle_para.font.size = Pt(24)
    subtitle_para.font.color.rgb = RGBColor(100, 181, 246)
    subtitle_para.alignment = PP_ALIGN.CENTER
    
    # Accent line
    line = slide.shapes.add_shape(1, Inches(3), Inches(5.2), Inches(4), Inches(0))
    line.line.color.rgb = RGBColor(0, 188, 212)
    line.line.width = Pt(3)

def add_agenda_slide(prs):
    """Add agenda/table of contents slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Background
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(250, 250, 250)
    
    # Title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "Agenda"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(13, 27, 62)
    
    # Accent bar
    accent = slide.shapes.add_shape(1, Inches(0.5), Inches(1.4), Inches(9), Inches(0))
    accent.line.color.rgb = RGBColor(0, 188, 212)
    accent.line.width = Pt(4)
    
    # Agenda items
    agenda_items = [
        "1. Introduction to Cybersecurity",
        "2. Common Threats & Vulnerabilities",
        "3. Security Best Practices",
        "4. Incident Response & Recovery",
        "5. Future Trends & Emerging Technologies",
        "6. Q&A and Discussion"
    ]
    
    content_box = slide.shapes.add_textbox(Inches(1.5), Inches(2.2), Inches(7), Inches(4))
    text_frame = content_box.text_frame
    text_frame.word_wrap = True
    
    for i, item in enumerate(agenda_items):
        if i > 0:
            text_frame.add_paragraph()
        p = text_frame.paragraphs[i]
        p.text = item
        p.font.size = Pt(22)
        p.font.color.rgb = RGBColor(33, 33, 33)
        p.space_before = Pt(12)
        p.level = 0

def add_content_slide(prs, title, content_points, accent_color=RGBColor(0, 188, 212)):
    """Add a content slide with bullet points"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Background
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(255, 255, 255)
    
    # Title section with colored background
    title_shape = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(10), Inches(1.2))
    title_shape.fill.solid()
    title_shape.fill.fore_color.rgb = RGBColor(13, 27, 62)
    title_shape.line.fill.background()
    
    # Title text
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(0.7))
    title_frame = title_box.text_frame
    title_frame.text = title
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(36)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)
    
    # Accent line
    accent = slide.shapes.add_shape(1, Inches(0.5), Inches(1.05), Inches(2), Inches(0))
    accent.line.color.rgb = accent_color
    accent.line.width = Pt(4)
    
    # Content
    content_box = slide.shapes.add_textbox(Inches(0.8), Inches(1.8), Inches(8.4), Inches(5))
    text_frame = content_box.text_frame
    text_frame.word_wrap = True
    
    for i, point in enumerate(content_points):
        if i > 0:
            text_frame.add_paragraph()
        p = text_frame.paragraphs[i]
        p.text = point
        p.font.size = Pt(18)
        p.font.color.rgb = RGBColor(33, 33, 33)
        p.space_before = Pt(14)
        p.level = 0
        
        # Add bullet
        p.level = 0

def add_two_column_slide(prs, title, left_title, left_points, right_title, right_points):
    """Add a two-column comparison slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Background
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(255, 255, 255)
    
    # Title section
    title_shape = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(10), Inches(1.2))
    title_shape.fill.solid()
    title_shape.fill.fore_color.rgb = RGBColor(13, 27, 62)
    title_shape.line.fill.background()
    
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(0.7))
    title_frame = title_box.text_frame
    title_frame.text = title
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(36)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)
    
    # Left column
    left_header = slide.shapes.add_textbox(Inches(0.5), Inches(1.6), Inches(4.2), Inches(0.5))
    left_header_frame = left_header.text_frame
    left_header_frame.text = left_title
    left_header_para = left_header_frame.paragraphs[0]
    left_header_para.font.size = Pt(24)
    left_header_para.font.bold = True
    left_header_para.font.color.rgb = RGBColor(0, 188, 212)
    
    left_content = slide.shapes.add_textbox(Inches(0.5), Inches(2.3), Inches(4.2), Inches(4.2))
    left_frame = left_content.text_frame
    left_frame.word_wrap = True
    
    for i, point in enumerate(left_points):
        if i > 0:
            left_frame.add_paragraph()
        p = left_frame.paragraphs[i]
        p.text = point
        p.font.size = Pt(16)
        p.font.color.rgb = RGBColor(33, 33, 33)
        p.space_before = Pt(10)
    
    # Right column
    right_header = slide.shapes.add_textbox(Inches(5.3), Inches(1.6), Inches(4.2), Inches(0.5))
    right_header_frame = right_header.text_frame
    right_header_frame.text = right_title
    right_header_para = right_header_frame.paragraphs[0]
    right_header_para.font.size = Pt(24)
    right_header_para.font.bold = True
    right_header_para.font.color.rgb = RGBColor(255, 87, 34)
    
    right_content = slide.shapes.add_textbox(Inches(5.3), Inches(2.3), Inches(4.2), Inches(4.2))
    right_frame = right_content.text_frame
    right_frame.word_wrap = True
    
    for i, point in enumerate(right_points):
        if i > 0:
            right_frame.add_paragraph()
        p = right_frame.paragraphs[i]
        p.text = point
        p.font.size = Pt(16)
        p.font.color.rgb = RGBColor(33, 33, 33)
        p.space_before = Pt(10)
    
    # Divider line
    divider = slide.shapes.add_shape(1, Inches(4.95), Inches(1.6), Inches(0), Inches(4.9))
    divider.line.color.rgb = RGBColor(200, 200, 200)
    divider.line.width = Pt(2)

def add_closing_slide(prs):
    """Add professional closing slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Background gradient effect with solid color
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(13, 27, 62)
    
    # Main message
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(2.5), Inches(9), Inches(1.5))
    title_frame = title_box.text_frame
    title_frame.text = "THANK YOU"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(60)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)
    title_para.alignment = PP_ALIGN.CENTER
    
    # Subtitle
    subtitle_box = slide.shapes.add_textbox(Inches(0.5), Inches(4.2), Inches(9), Inches(0.8))
    subtitle_frame = subtitle_box.text_frame
    subtitle_frame.text = "Questions & Discussion"
    subtitle_para = subtitle_frame.paragraphs[0]
    subtitle_para.font.size = Pt(28)
    subtitle_para.font.color.rgb = RGBColor(100, 181, 246)
    subtitle_para.alignment = PP_ALIGN.CENTER
    
    # Contact info
    contact_box = slide.shapes.add_textbox(Inches(0.5), Inches(5.5), Inches(9), Inches(0.8))
    contact_frame = contact_box.text_frame
    contact_frame.text = "Stay Secure | Stay Vigilant | Stay Protected"
    contact_para = contact_frame.paragraphs[0]
    contact_para.font.size = Pt(18)
    contact_para.font.color.rgb = RGBColor(200, 200, 200)
    contact_para.alignment = PP_ALIGN.CENTER

def create_cybersecurity_presentation():
    """Main function to create the presentation"""
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # Slide 1: Title
    add_title_slide(prs)
    
    # Slide 2: Agenda
    add_agenda_slide(prs)
    
    # Slide 3: Introduction to Cybersecurity
    add_content_slide(
        prs,
        "What is Cybersecurity?",
        [
            "• Protection of internet-connected systems from cyber threats",
            "• Encompasses hardware, software, and data security",
            "• Critical for individuals, businesses, and governments",
            "• Involves people, processes, and technology working together",
            "• Constantly evolving to address new and emerging threats"
        ],
        RGBColor(0, 188, 212)
    )
    
    # Slide 4: Common Threats
    add_content_slide(
        prs,
        "Common Cyber Threats",
        [
            "• Malware: Viruses, trojans, ransomware, and spyware",
            "• Phishing: Fraudulent emails and websites to steal credentials",
            "• Social Engineering: Manipulation tactics to gain unauthorized access",
            "• DDoS Attacks: Overwhelming systems with traffic to cause disruption",
            "• Zero-Day Exploits: Attacks on unknown vulnerabilities",
            "• Insider Threats: Risks from within the organization"
        ],
        RGBColor(244, 67, 54)
    )
    
    # Slide 5: Vulnerabilities
    add_content_slide(
        prs,
        "Common Vulnerabilities",
        [
            "• Weak or default passwords and authentication mechanisms",
            "• Unpatched software and outdated systems",
            "• Misconfigured security settings and permissions",
            "• Lack of encryption for sensitive data",
            "• Insufficient employee security awareness training",
            "• Poor network segmentation and access controls"
        ],
        RGBColor(255, 152, 0)
    )
    
    # Slide 6: Security Best Practices
    add_content_slide(
        prs,
        "Security Best Practices",
        [
            "• Implement strong, unique passwords and multi-factor authentication",
            "• Keep all software and systems updated with latest patches",
            "• Use encryption for data at rest and in transit",
            "• Regular security audits and vulnerability assessments",
            "• Employee training and security awareness programs",
            "• Implement principle of least privilege access",
            "• Regular backups and disaster recovery planning"
        ],
        RGBColor(76, 175, 80)
    )
    
    # Slide 7: Defense Strategies (Two Column)
    add_two_column_slide(
        prs,
        "Defense Strategies: Prevention vs. Detection",
        "Prevention",
        [
            "• Firewalls and network security",
            "• Access control systems",
            "• Security policies and procedures",
            "• Employee training programs",
            "• Secure software development",
            "• Regular security updates"
        ],
        "Detection & Response",
        [
            "• Intrusion detection systems (IDS)",
            "• Security information and event management (SIEM)",
            "• Continuous monitoring",
            "• Incident response plans",
            "• Forensic analysis capabilities",
            "• Threat intelligence feeds"
        ]
    )
    
    # Slide 8: Incident Response
    add_content_slide(
        prs,
        "Incident Response Framework",
        [
            "• Preparation: Develop policies, procedures, and response team",
            "• Identification: Detect and determine scope of security incident",
            "• Containment: Limit damage and prevent further compromise",
            "• Eradication: Remove threat and vulnerabilities from environment",
            "• Recovery: Restore systems and services to normal operations",
            "• Lessons Learned: Document and improve response procedures"
        ],
        RGBColor(156, 39, 176)
    )
    
    # Slide 9: Compliance & Regulations
    add_content_slide(
        prs,
        "Compliance & Regulatory Frameworks",
        [
            "• GDPR: General Data Protection Regulation (EU)",
            "• HIPAA: Health Insurance Portability and Accountability Act",
            "• PCI DSS: Payment Card Industry Data Security Standard",
            "• SOC 2: Service Organization Control 2",
            "• ISO 27001: Information Security Management System",
            "• NIST Cybersecurity Framework: Risk management guidelines"
        ],
        RGBColor(63, 81, 181)
    )
    
    # Slide 10: Future Trends
    add_content_slide(
        prs,
        "Emerging Trends & Technologies",
        [
            "• AI and Machine Learning for threat detection and response",
            "• Zero Trust Architecture: Never trust, always verify",
            "• Cloud Security and secure multi-cloud environments",
            "• IoT Security: Protecting connected devices",
            "• Quantum Computing: Both threat and opportunity",
            "• Blockchain for enhanced security and transparency",
            "• Extended Detection and Response (XDR) platforms"
        ],
        RGBColor(0, 150, 136)
    )
    
    # Slide 11: Key Takeaways
    add_content_slide(
        prs,
        "Key Takeaways",
        [
            "• Cybersecurity is everyone's responsibility",
            "• Adopt a proactive, layered defense approach",
            "• Stay informed about evolving threats and technologies",
            "• Regular training and awareness are essential",
            "• Incident response planning is critical for resilience",
            "• Compliance helps establish security baselines",
            "• Continuous improvement and adaptation are necessary"
        ],
        RGBColor(0, 188, 212)
    )
    
    # Slide 12: Closing
    add_closing_slide(prs)
    
    # Save presentation
    prs.save('Cybersecurity_Professional_Template.pptx')
    print("✓ Professional Cybersecurity PowerPoint template created successfully!")
    print("✓ File: Cybersecurity_Professional_Template.pptx")
    print("✓ Total slides: 12")

if __name__ == "__main__":
    create_cybersecurity_presentation()
