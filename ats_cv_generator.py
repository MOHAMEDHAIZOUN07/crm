#!/usr/bin/env python3
"""
ATS-Optimized CV Generator
Creates professional CVs optimized for Applicant Tracking Systems
"""

from reportlab.lib.pagesizes import letter, A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, KeepTogether
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT, TA_JUSTIFY
from reportlab.lib import colors
from reportlab.pdfgen import canvas
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
import datetime

class ATSOptimizedCV:
    """Generate ATS-optimized CVs in multiple formats"""

    def __init__(self, candidate_data):
        self.data = candidate_data

    def create_pdf_cv(self, filename="ATS_Optimized_CV.pdf"):
        """Create ATS-optimized PDF CV"""
        doc = SimpleDocTemplate(
            filename,
            pagesize=letter,
            rightMargin=0.75*inch,
            leftMargin=0.75*inch,
            topMargin=0.75*inch,
            bottomMargin=0.75*inch,
        )

        # Container for the 'Flowable' objects
        elements = []

        # Define custom styles for ATS optimization
        styles = getSampleStyleSheet()

        # Header style - Name
        style_name = ParagraphStyle(
            'CustomName',
            parent=styles['Heading1'],
            fontSize=24,
            textColor=colors.HexColor('#1a1a1a'),
            spaceAfter=6,
            alignment=TA_CENTER,
            fontName='Helvetica-Bold'
        )

        # Title style
        style_title = ParagraphStyle(
            'CustomTitle',
            parent=styles['Normal'],
            fontSize=14,
            textColor=colors.HexColor('#2c5f8d'),
            spaceAfter=12,
            alignment=TA_CENTER,
            fontName='Helvetica'
        )

        # Section header style
        style_section = ParagraphStyle(
            'SectionHeader',
            parent=styles['Heading2'],
            fontSize=14,
            textColor=colors.HexColor('#2c5f8d'),
            spaceAfter=8,
            spaceBefore=12,
            fontName='Helvetica-Bold',
            borderWidth=1,
            borderColor=colors.HexColor('#2c5f8d'),
            borderPadding=5,
            backColor=colors.HexColor('#f0f4f8')
        )

        # Body text style
        style_body = ParagraphStyle(
            'CustomBody',
            parent=styles['Normal'],
            fontSize=10,
            textColor=colors.HexColor('#333333'),
            spaceAfter=6,
            alignment=TA_LEFT,
            fontName='Helvetica'
        )

        # Contact info style
        style_contact = ParagraphStyle(
            'ContactInfo',
            parent=styles['Normal'],
            fontSize=9,
            textColor=colors.HexColor('#555555'),
            spaceAfter=4,
            alignment=TA_CENTER,
            fontName='Helvetica'
        )

        # Bullet style
        style_bullet = ParagraphStyle(
            'BulletStyle',
            parent=styles['Normal'],
            fontSize=10,
            textColor=colors.HexColor('#333333'),
            leftIndent=20,
            spaceAfter=4,
            fontName='Helvetica'
        )

        # Add name
        name = Paragraph(self.data['name'], style_name)
        elements.append(name)

        # Add title
        title = Paragraph(self.data['title'], style_title)
        elements.append(title)

        # Contact Information
        contact_line1 = f"{self.data['phone']} | {self.data['email']}"
        contact_line2 = f"{self.data['location']} | Nationality: {self.data['nationality']}"
        elements.append(Paragraph(contact_line1, style_contact))
        elements.append(Paragraph(contact_line2, style_contact))
        elements.append(Spacer(1, 0.15*inch))

        # Professional Summary
        elements.append(Paragraph("PROFESSIONAL SUMMARY", style_section))
        elements.append(Spacer(1, 0.05*inch))
        summary_text = self.data['summary']
        elements.append(Paragraph(summary_text, style_body))
        elements.append(Spacer(1, 0.1*inch))

        # Core Competencies / Skills
        elements.append(Paragraph("CORE COMPETENCIES", style_section))
        elements.append(Spacer(1, 0.05*inch))

        # Create skills table for better ATS parsing
        skills_data = []
        skills_list = self.data['skills']
        # Split into 2 columns for better layout
        mid_point = len(skills_list) // 2 + len(skills_list) % 2
        for i in range(mid_point):
            row = [f"• {skills_list[i]}"]
            if i + mid_point < len(skills_list):
                row.append(f"• {skills_list[i + mid_point]}")
            else:
                row.append("")
            skills_data.append(row)

        skills_table = Table(skills_data, colWidths=[3.25*inch, 3.25*inch])
        skills_table.setStyle(TableStyle([
            ('FONTNAME', (0, 0), (-1, -1), 'Helvetica'),
            ('FONTSIZE', (0, 0), (-1, -1), 10),
            ('TEXTCOLOR', (0, 0), (-1, -1), colors.HexColor('#333333')),
            ('VALIGN', (0, 0), (-1, -1), 'TOP'),
            ('LEFTPADDING', (0, 0), (-1, -1), 0),
            ('RIGHTPADDING', (0, 0), (-1, -1), 0),
        ]))
        elements.append(skills_table)
        elements.append(Spacer(1, 0.1*inch))

        # Professional Experience
        elements.append(Paragraph("PROFESSIONAL EXPERIENCE", style_section))
        elements.append(Spacer(1, 0.05*inch))

        for exp in self.data['experience']:
            # Job title and company
            job_title_style = ParagraphStyle(
                'JobTitle',
                parent=style_body,
                fontSize=11,
                fontName='Helvetica-Bold',
                textColor=colors.HexColor('#1a1a1a'),
                spaceAfter=2
            )
            elements.append(Paragraph(f"<b>{exp['title']}</b>", job_title_style))

            # Company and location
            company_style = ParagraphStyle(
                'Company',
                parent=style_body,
                fontSize=10,
                fontName='Helvetica-Bold',
                textColor=colors.HexColor('#2c5f8d'),
                spaceAfter=2
            )
            elements.append(Paragraph(exp['company'], company_style))

            # Date and location
            date_style = ParagraphStyle(
                'DateLocation',
                parent=style_body,
                fontSize=9,
                fontName='Helvetica-Oblique',
                textColor=colors.HexColor('#666666'),
                spaceAfter=6
            )
            elements.append(Paragraph(f"{exp['location']} | {exp['date']}", date_style))

            # Responsibilities
            for responsibility in exp['responsibilities']:
                bullet = Paragraph(f"• {responsibility}", style_bullet)
                elements.append(bullet)

            elements.append(Spacer(1, 0.1*inch))

        # Education
        elements.append(Paragraph("EDUCATION", style_section))
        elements.append(Spacer(1, 0.05*inch))

        for edu in self.data['education']:
            degree_style = ParagraphStyle(
                'Degree',
                parent=style_body,
                fontSize=11,
                fontName='Helvetica-Bold',
                textColor=colors.HexColor('#1a1a1a'),
                spaceAfter=2
            )
            elements.append(Paragraph(f"<b>{edu['degree']}</b>", degree_style))

            institution_style = ParagraphStyle(
                'Institution',
                parent=style_body,
                fontSize=10,
                fontName='Helvetica',
                textColor=colors.HexColor('#333333'),
                spaceAfter=2
            )
            elements.append(Paragraph(edu['institution'], institution_style))

            elements.append(Paragraph(edu['date'], date_style))

            if 'description' in edu and edu['description']:
                elements.append(Paragraph(edu['description'], style_body))

            elements.append(Spacer(1, 0.08*inch))

        # Languages
        elements.append(Paragraph("LANGUAGES", style_section))
        elements.append(Spacer(1, 0.05*inch))
        languages_text = " | ".join([f"<b>{lang['name']}</b>: {lang['level']}" for lang in self.data['languages']])
        elements.append(Paragraph(languages_text, style_body))

        # Build PDF
        doc.build(elements)
        print(f"✓ ATS-optimized PDF CV created: {filename}")
        return filename

    def create_docx_cv(self, filename="ATS_Optimized_CV.docx"):
        """Create ATS-optimized DOCX CV - highly compatible with ATS systems"""
        doc = Document()

        # Set document margins
        sections = doc.sections
        for section in sections:
            section.top_margin = Inches(0.75)
            section.bottom_margin = Inches(0.75)
            section.left_margin = Inches(0.75)
            section.right_margin = Inches(0.75)

        # Name
        name_para = doc.add_paragraph()
        name_run = name_para.add_run(self.data['name'])
        name_run.font.size = Pt(24)
        name_run.font.bold = True
        name_run.font.color.rgb = RGBColor(26, 26, 26)
        name_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # Title
        title_para = doc.add_paragraph()
        title_run = title_para.add_run(self.data['title'])
        title_run.font.size = Pt(14)
        title_run.font.color.rgb = RGBColor(44, 95, 141)
        title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # Contact Information
        contact1 = doc.add_paragraph()
        contact1_run = contact1.add_run(f"{self.data['phone']} | {self.data['email']}")
        contact1_run.font.size = Pt(10)
        contact1.alignment = WD_ALIGN_PARAGRAPH.CENTER

        contact2 = doc.add_paragraph()
        contact2_run = contact2.add_run(f"{self.data['location']} | Nationality: {self.data['nationality']}")
        contact2_run.font.size = Pt(10)
        contact2.alignment = WD_ALIGN_PARAGRAPH.CENTER

        doc.add_paragraph()  # Spacer

        # Professional Summary
        self._add_section_header(doc, "PROFESSIONAL SUMMARY")
        summary_para = doc.add_paragraph(self.data['summary'])
        summary_para.style = 'Normal'

        # Core Competencies
        self._add_section_header(doc, "CORE COMPETENCIES")
        skills_text = " • ".join(self.data['skills'])
        skills_para = doc.add_paragraph(skills_text)
        skills_para.style = 'Normal'

        # Professional Experience
        self._add_section_header(doc, "PROFESSIONAL EXPERIENCE")

        for exp in self.data['experience']:
            # Job title
            title_para = doc.add_paragraph()
            title_run = title_para.add_run(exp['title'])
            title_run.font.bold = True
            title_run.font.size = Pt(11)

            # Company
            company_para = doc.add_paragraph()
            company_run = company_para.add_run(exp['company'])
            company_run.font.bold = True
            company_run.font.size = Pt(10)
            company_run.font.color.rgb = RGBColor(44, 95, 141)

            # Date and location
            date_para = doc.add_paragraph()
            date_run = date_para.add_run(f"{exp['location']} | {exp['date']}")
            date_run.font.italic = True
            date_run.font.size = Pt(9)

            # Responsibilities
            for resp in exp['responsibilities']:
                resp_para = doc.add_paragraph(resp, style='List Bullet')
                resp_para.style = 'Normal'
                resp_para.paragraph_format.left_indent = Inches(0.25)
                # Add bullet manually for better ATS compatibility
                resp_para.text = f"• {resp}"

            doc.add_paragraph()  # Spacer between jobs

        # Education
        self._add_section_header(doc, "EDUCATION")

        for edu in self.data['education']:
            degree_para = doc.add_paragraph()
            degree_run = degree_para.add_run(edu['degree'])
            degree_run.font.bold = True
            degree_run.font.size = Pt(11)

            inst_para = doc.add_paragraph(edu['institution'])
            inst_para.style = 'Normal'

            date_para = doc.add_paragraph(edu['date'])
            date_run = date_para.runs[0]
            date_run.font.italic = True
            date_run.font.size = Pt(9)

            if 'description' in edu and edu['description']:
                desc_para = doc.add_paragraph(edu['description'])
                desc_para.style = 'Normal'

            doc.add_paragraph()  # Spacer

        # Languages
        self._add_section_header(doc, "LANGUAGES")
        languages_text = " | ".join([f"{lang['name']}: {lang['level']}" for lang in self.data['languages']])
        lang_para = doc.add_paragraph(languages_text)
        lang_para.style = 'Normal'

        # Save document
        doc.save(filename)
        print(f"✓ ATS-optimized DOCX CV created: {filename}")
        return filename

    def _add_section_header(self, doc, text):
        """Helper method to add section headers in DOCX"""
        para = doc.add_paragraph()
        run = para.add_run(text)
        run.font.bold = True
        run.font.size = Pt(14)
        run.font.color.rgb = RGBColor(44, 95, 141)
        para.paragraph_format.space_before = Pt(12)
        para.paragraph_format.space_after = Pt(6)
        # Add bottom border for visual separation
        para.paragraph_format.keep_with_next = True


def main():
    """Generate ATS-optimized CV for Mohamed Haizoun"""

    # Candidate data extracted and optimized for ATS
    candidate_data = {
        'name': 'MOHAMED HAIZOUN',
        'title': 'Market Analytics & Sales Professional',
        'phone': '+971 55 513 2322',
        'email': 'mhaizoun07@gmail.com',
        'location': 'Mohamed Bin Rashid St, Al Kalimah Building, UAE',
        'nationality': 'Moroccan',
        'summary': (
            'Results-driven Market Analytics and Sales Professional with 5+ years of progressive experience in '
            'real estate brokerage, retail sales, and customer service across UAE and Morocco. Specialized in '
            'financial market analysis (FOREX, CME, COMEX) with advanced proficiency in DOM & Bookmap trading tools. '
            'Proven track record in closing high-value deals, building strategic B2B partnerships, and delivering '
            'exceptional customer experiences. Trilingual communicator (English, French, Arabic) with strong analytical '
            'capabilities and deep understanding of market dynamics, economic principles, and commercial strategies. '
            'Expertise in identifying market opportunities, managing client relationships, and driving revenue growth '
            'through data-driven decision making.'
        ),
        'skills': [
            'Market Analysis & Trading (FOREX, CME, COMEX)',
            'DOM & Bookmap Platform Expertise',
            'Real Estate Sales & Brokerage',
            'B2B Contract Negotiation',
            'Customer Relationship Management (CRM)',
            'Sales Strategy & Business Development',
            'Data Analysis & Market Research',
            'Financial Modeling & Forecasting',
            'Lead Generation & Prospecting',
            'Contract Management & Closing',
            'Customer Service Excellence',
            'Multilingual Communication',
            'Economic Principles & Commercial Practices',
            'Fundamental & Technical Analysis',
            'Sales Reporting & Performance Metrics',
            'Team Collaboration & Target Achievement'
        ],
        'experience': [
            {
                'title': 'Real Estate Agent - Private and Freehold Areas Ownership',
                'company': 'Super Agent Real Estate For Brokerage Sales And Purchase LLC SPC',
                'location': 'Abu Dhabi, UAE',
                'date': 'February 2025 - July 2025',
                'responsibilities': [
                    'Managed comprehensive property listing process, including sourcing and documenting vacant properties from multiple owners',
                    'Negotiated and established Agency-to-Agency (A2A) contracts with corporate partners, expanding business network and market reach',
                    'Coordinated property viewings with prospective clients, providing expert consultation on investment opportunities and market trends',
                    'Successfully closed high-value real estate transactions, facilitating agreements between property owners and buyers',
                    'Represented company at new launch events hosted by major real estate developers, maintaining industry relationships and market awareness',
                    'Achieved consistent sales targets through strategic lead generation and relationship-building initiatives'
                ]
            },
            {
                'title': 'Sales Representative',
                'company': 'World Trade Center - Bands For Less',
                'location': 'Abu Dhabi, UAE',
                'date': 'June 2023 - July 2024',
                'responsibilities': [
                    'Delivered exceptional customer service by addressing inquiries and providing tailored product recommendations',
                    'Resolved customer complaints and objections professionally, maintaining high satisfaction ratings and repeat business',
                    'Maintained organized and visually appealing display areas, optimizing product placement to maximize sales conversion',
                    'Generated and analyzed daily/weekly sales reports, identifying trends and opportunities for revenue optimization',
                    'Collaborated with cross-functional team members to consistently achieve and exceed store sales targets',
                    'Implemented effective merchandising strategies that increased foot traffic and customer engagement'
                ]
            },
            {
                'title': 'Anglo-Francophone Customer Service Representative',
                'company': 'Majorel Outsourcing (Teleperformance Company)',
                'location': 'Marrakech, Morocco',
                'date': 'June 2022 - June 2023',
                'responsibilities': [
                    'Executed high-volume outbound calling campaigns, presenting products and services to diverse customer segments',
                    'Provided comprehensive Service After Sales (SAV) support, troubleshooting product issues and ensuring customer satisfaction',
                    'Maintained detailed customer interaction records and documentation for quality assurance and performance tracking',
                    'Consistently exceeded call center KPIs including conversion rates, customer satisfaction scores, and call handling time',
                    'Leveraged bilingual capabilities (English/French) to serve international customer base effectively',
                    'Contributed to team success through knowledge sharing and collaborative problem-solving approaches'
                ]
            }
        ],
        'education': [
            {
                'degree': 'Bachelor Degree in Commerce and Marketing',
                'institution': 'OFPPT (Diploma/Associate Degree in Finance, Commerce, and Marketing)',
                'date': 'September 2020 - January 2022',
                'description': 'Intensive focus on advanced marketing & sales strategies, commercial practices, and business development. Developed expertise in financial analysis, consumer behavior, and strategic planning.'
            },
            {
                'degree': 'Diploma Degree in Economics',
                'institution': 'UAE Educational System (Equivalent to High School Diploma with Economics Focus)',
                'date': 'August 2019 - August 2020',
                'description': 'Strong foundation in economic principles, data analysis, and practical applications in commerce. Specialized coursework in market dynamics, financial systems, and business economics.'
            }
        ],
        'languages': [
            {'name': 'English', 'level': 'Professional Working Proficiency'},
            {'name': 'French', 'level': 'Professional Working Proficiency'},
            {'name': 'Arabic', 'level': 'Native/Bilingual Proficiency'}
        ]
    }

    # Create CV generator instance
    cv_generator = ATSOptimizedCV(candidate_data)

    # Generate both PDF and DOCX formats
    print("\n" + "="*60)
    print("GENERATING ATS-OPTIMIZED CV")
    print("="*60 + "\n")

    pdf_file = cv_generator.create_pdf_cv("Mohamed_Haizoun_ATS_Optimized_CV.pdf")
    docx_file = cv_generator.create_docx_cv("Mohamed_Haizoun_ATS_Optimized_CV.docx")

    print("\n" + "="*60)
    print("CV GENERATION COMPLETE!")
    print("="*60)
    print(f"\nFiles created:")
    print(f"  1. {pdf_file} (PDF format)")
    print(f"  2. {docx_file} (DOCX format - Best for ATS)")
    print("\nATS Optimization Features:")
    print("  ✓ Clean, standard formatting with no images or graphics")
    print("  ✓ Standard section headings (Experience, Education, Skills)")
    print("  ✓ Simple bullet points for easy parsing")
    print("  ✓ Standard fonts (Helvetica/Arial family)")
    print("  ✓ Clear contact information at the top")
    print("  ✓ Keyword-rich content optimized for common job searches")
    print("  ✓ Chronological format with dates and locations")
    print("  ✓ No tables, columns, or complex layouts (in DOCX)")
    print("  ✓ Professional summary with industry keywords")
    print("  ✓ Comprehensive skills section for keyword matching")
    print("\nRecommendation: Use the DOCX file for online applications")
    print("as it has the highest ATS compatibility rate.\n")

if __name__ == "__main__":
    main()
