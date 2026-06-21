#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
AF Ablation Konferensiyasiga Tayyorgarlik Rejasi
21-iyun — 8-oktyabr 2026
"""

from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

def add_heading_style(paragraph, text, level=1):
    """Sarlavha stilini qo'shish"""
    paragraph.text = text
    paragraph.style = f'Heading {level}'
    if level == 1:
        paragraph.runs[0].font.size = Pt(18)
        paragraph.runs[0].font.bold = True
        paragraph.runs[0].font.color.rgb = RGBColor(31, 78, 120)
    elif level == 2:
        paragraph.runs[0].font.size = Pt(16)
        paragraph.runs[0].font.bold = True
        paragraph.runs[0].font.color.rgb = RGBColor(68, 114, 196)
    elif level == 3:
        paragraph.runs[0].font.size = Pt(14)
        paragraph.runs[0].font.bold = True

def create_table_row(table, cells_data, bold=False):
    """Jadval qatorini yaratish"""
    row = table.add_row()
    for i, cell_data in enumerate(cells_data):
        row.cells[i].text = str(cell_data)
        if bold:
            for paragraph in row.cells[i].paragraphs:
                for run in paragraph.runs:
                    run.font.bold = True
                    run.font.size = Pt(11)
        else:
            for paragraph in row.cells[i].paragraphs:
                for run in paragraph.runs:
                    run.font.size = Pt(10)

def main():
    doc = Document()
    
    # Sahifa sozlamalari
    section = doc.sections[0]
    section.page_height = Inches(11.69)  # A4
    section.page_width = Inches(8.27)
    section.left_margin = Inches(1)

    section.right_margin = Inches(1)
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    
    # Sarlavha
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run('AF ABLATION KONFERENSIYASIGA\nTAYYORGARLIK REJASI')
    run.font.size = Pt(20)
    run.font.bold = True
    run.font.color.rgb = RGBColor(31, 78, 120)
    
    # Sana
    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = subtitle.add_run('21-iyun — 8-oktyabr 2026\n15 haftalik intensiv dastur')
    run.font.size = Pt(14)
    run.font.italic = True
    run.font.color.rgb = RGBColor(68, 114, 196)
    
    doc.add_paragraph()  # Bo'sh qator
    
    # Kirish
    intro = doc.add_paragraph()
    intro.add_run('Ushbu reja sizni 8-10 oktyabr kunlari bo\'ladigan '
                  'AF (Atrial Fibrillation) ablation konferensiyasiga '
                  'puxta tayyorgarlik ko\'rishga yordam beradi. Reja 5 fazaga '
                  'bo\'lingan bo\'lib, har bir faza ma\'lum mavzular va '
                  'ko\'nikmalarni o\'zlashtirishga qaratilgan.').font.size = Pt(11)
    
    doc.add_paragraph()
    
    # FAZA 1
    doc.add_heading('FAZA 1: ASOSIY BILIMLARNI MUSTAHKAMLASH', level=1)
    doc.add_paragraph('1-4 hafta: 21-iyun — 18-iyul', style='Intense Quote')
    
    p = doc.add_paragraph()
    p.add_run('Maqsad: ').bold = True
    p.add_run('AF, anatomiya, elektrofiziologiya asoslari va ablasiya '
              'texnikalarini tushunish')
    
    # 1-hafta
    doc.add_heading('1-hafta (21-27 iyun): Atrial Fibrillation nazariyasi', level=2)
    
    topics = [
        'AF patogenezi, turlari (paroxysmal, persistent, permanent)',
        'Risk faktorlari: CHA₂DS₂-VASc, HAS-BLED skorlari',

        'AF diagnostikasi: EKG belgilari, Holter monitoring',
        'ESC/AHA guidelines on AF management (2020-2024)'
    ]
    for topic in topics:
        doc.add_paragraph(topic, style='List Bullet')
    
    # 2-hafta
    doc.add_heading('2-hafta (28-iyun — 4-iyul): Yurak anatomiyasi (EP nuqtai nazaridan)', level=2)
    
    topics = [
        'Left atrium (LA), pulmonary veins (PV), right atrium (RA) anatomiyasi',
        'Conduction system: SA node, AV node, His-Purkinje',
        'Atrial myopathy tushunchasi',
        '📍 Konferensiya mavzusi: "Anatomy: what the EP needs to know"'
    ]
    for topic in topics:
        doc.add_paragraph(topic, style='List Bullet')
    
    # 3-hafta
    doc.add_heading('3-hafta (5-11 iyul): Pulmonary Vein Isolation (PVI) asoslari', level=2)
    
    topics = [
        'PVI prinsipi va maqsadi',
        'Ablasiya texnikalari: radiofrequency (RF), cryoablation, pulsed field ablation (PFA)',
        'Procedural endpoints: isolation criteria',
        '📚 Manbalar: 2024-2026 yilgi top AF ablation articles'
    ]
    for topic in topics:
        doc.add_paragraph(topic, style='List Bullet')
    
    # 4-hafta
    doc.add_heading('4-hafta (12-18 iyul): Antikoagulyatsiya va stroke prevention', level=2)
    
    topics = [
        'NOACs (novel oral anticoagulants) va warfarin',
        'TEE (transesophageal echocardiography) va thrombus detection',
        'Left atrial appendage occlusion (LAAO) indikatsiyalari',
        '📍 Konferensiya mavzusi: "Do we need TEE to rule out thrombi?"'
    ]
    for topic in topics:
        doc.add_paragraph(topic, style='List Bullet')

    
    doc.add_page_break()
    
    # FAZA 2
    doc.add_heading('FAZA 2: ILGARILANGAN MAVZULAR', level=1)
    doc.add_paragraph('5-8 hafta: 19-iyul — 15-avgust', style='Intense Quote')
    
    p = doc.add_paragraph()
    p.add_run('Maqsad: ').bold = True
    p.add_run('Murakkab holatlar, redo procedures, complications')
    
    # 5-hafta
    doc.add_heading('5-hafta (19-25 iyul): Atypical flutters va mapping', level=2)
    
    topics = [
        'CTI-dependent va non-CTI dependent flutters',
        '3D mapping (CARTO, EnSite) asoslari',
        'Activation mapping va entrainment',
        '📍 Konferensiya: "Atypical flutters - topology & mapping"'
    ]
    for topic in topics:
        doc.add_paragraph(topic, style='List Bullet')
    
    # 6-hafta
    doc.add_heading('6-hafta (26-iyul — 1-avgust): Redo ablation strategiyalari', level=2)
    
    topics = [
        'Re-PVI indikatsiyalari',
        'Low voltage areas, rotors, posterior wall isolation',
        'Vein of Marshall (VOM) ethanol ablation',
        '📍 Konferensiya sessiyasi: "How I perform my Redo procedures"'
    ]
    for topic in topics:
        doc.add_paragraph(topic, style='List Bullet')
    
    # 7-hafta
    doc.add_heading('7-hafta (2-8 avgust): Maxsus bemorlar va Same Day Discharge', level=2)
    
    topics = [
        'Early-onset AF',
        'Right atrial myopathy',
        'SDD candidates: selection criteria va ehtiyot choralari',
        '📍 Konferensiya sessiyasi: "Unusual PVI patients"'
    ]
    for topic in topics:
        doc.add_paragraph(topic, style='List Bullet')

    
    # 8-hafta
    doc.add_heading('8-hafta (9-15 avgust): Pulsed Field Ablation (PFA)', level=2)
    
    topics = [
        'PFA texnologiyasi va RF/cryo bilan farqlari',
        'Advantages: safety, shorter procedure time',
        'Limitations va complications',
        '📍 Konferensiya: "PFA Chat Corner" va "How to select the best ablation tool"'
    ]
    for topic in topics:
        doc.add_paragraph(topic, style='List Bullet')
    
    doc.add_page_break()
    
    # FAZA 3
    doc.add_heading('FAZA 3: KLINIK QARORLAR VA ASORATLAR', level=1)
    doc.add_paragraph('9-11 hafta: 16-avgust — 5-sentyabr', style='Intense Quote')
    
    p = doc.add_paragraph()
    p.add_run('Maqsad: ').bold = True
    p.add_run('Real clinical scenarios, complications management')
    
    # 9-hafta
    doc.add_heading('9-hafta (16-22 avgust): Antikoagulyatsiya va LAAO', level=2)
    
    topics = [
        'LAAO vs NOACs: debate',
        'Post-ablation anticoagulation duration',
        'LAA isolation: indications and risks',
        '📍 Konferensiya: "Clinical decisions: anticoagulation and appendage closure"'
    ]
    for topic in topics:
        doc.add_paragraph(topic, style='List Bullet')
    
    # 10-hafta
    doc.add_heading('10-hafta (23-29 avgust): Asoratlar (Complications)', level=2)
    
    topics = [
        'PV stenosis, atrio-esophageal fistula (AEF), stroke',
        'Tamponade, vascular complications',
        'Phrenic nerve injury, esophageal injury prevention',
        '📍 Konferensiya: "The big 3: PV stenosis, AEF and stroke"'
    ]
    for topic in topics:
        doc.add_paragraph(topic, style='List Bullet')

    
    # 11-hafta
    doc.add_heading('11-hafta (30-avgust — 5-sentyabr): Transseptal puncture', level=2)
    
    topics = [
        'Transseptal puncture technique',
        'ICE (intracardiac echo) guidance',
        'Vascular access complications prevention',
        '📍 Konferensiya: "How to avoid complications from punctures?"'
    ]
    for topic in topics:
        doc.add_paragraph(topic, style='List Bullet')
    
    doc.add_page_break()
    
    # FAZA 4
    doc.add_heading('FAZA 4: YANGI GUIDELINES VA RESEARCH', level=1)
    doc.add_paragraph('12-13 hafta: 6-26 sentyabr', style='Intense Quote')
    
    p = doc.add_paragraph()
    p.add_run('Maqsad: ').bold = True
    p.add_run('2024-2026 AF guidelines, top papers, clinical trials')
    
    # 12-hafta
    doc.add_heading('12-hafta (6-12 sentyabr): AF guidelines 2024-2026', level=2)
    
    topics = [
        'ESC 2024 AF guidelines: major changes',
        'Early rhythm control (EAST-AFNET 4 trial)',
        'Ablation indications: first-line therapy?',
        '📍 Konferensiya: "Major changes for the next AF guidelines"'
    ]
    for topic in topics:
        doc.add_paragraph(topic, style='List Bullet')
    
    # 13-hafta
    doc.add_heading('13-hafta (13-19 sentyabr): Top 3 AF ablation papers (2026)', level=2)
    
    topics = [
        '2026 yilgi eng muhim tadqiqotlar',
        'CABANA, CASTLE-AF, EARLY-AF trial natijalari',
        'PFA vs RF/cryo: latest evidence',
        '📍 Konferensiya: "My top 3 AF ablation papers in 2026"'
    ]
    for topic in topics:
        doc.add_paragraph(topic, style='List Bullet')

    
    # 14-hafta (qo'shimcha)
    doc.add_heading('14-hafta (20-26 sentyabr): Klinik tadqiqotlar dizayni', level=2)
    
    topics = [
        'RCT (randomized controlled trial) dizayni AF ablation uchun',
        'Future trial ideas',
        '📍 Konferensiya: "How to design a RCT in AF ablation?"'
    ]
    for topic in topics:
        doc.add_paragraph(topic, style='List Bullet')
    
    doc.add_page_break()
    
    # FAZA 5
    doc.add_heading('FAZA 5: TAKRORLASH VA CASE DISCUSSIONS', level=1)
    doc.add_paragraph('15-16 hafta: 27-sentyabr — 7-oktyabr', style='Intense Quote')
    
    p = doc.add_paragraph()
    p.add_run('Maqsad: ').bold = True
    p.add_run('Bilimlarni mustahkamlash, challenging cases tahlil')
    
    # 15-hafta
    doc.add_heading('15-hafta (27-sentyabr — 3-oktyabr): Takrorlash va case review', level=2)
    
    topics = [
        'Barcha asosiy mavzularni takrorlash',
        'Challenging cases (audience cases) uchun tayyorgarlik',
        '"My worst nightmare" sessiyasi uchun case study',
        'Panel discussion savollariga tayyorlanish'
    ]
    for topic in topics:
        doc.add_paragraph(topic, style='List Bullet')
    
    # 16-hafta
    doc.add_heading('16-hafta (4-7 oktyabr): Final review', level=2)
    
    topics = [
        'Konferensiya dasturini boshdan oxirigacha ko\'rib chiqish',
        'Har bir sessiya uchun asosiy savollarni tayyorlash',
        'Expert presentation stylelarini o\'rganish (Sommer, Scherr, Sultan, etc.)'
    ]
    for topic in topics:
        doc.add_paragraph(topic, style='List Bullet')
    
    doc.add_page_break()

    
    # KUNDALIK O'RGANISH REJASI
    doc.add_heading('KUNDALIK O\'RGANISH REJASI', level=1)
    
    # Jadval
    table = doc.add_table(rows=1, cols=2)
    table.style = 'Light Grid Accent 1'
    
    # Sarlavha qatori
    header_cells = table.rows[0].cells
    header_cells[0].text = 'Kun'
    header_cells[1].text = 'Faoliyat'
    
    for cell in header_cells:
        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.font.bold = True
                run.font.size = Pt(11)
                run.font.color.rgb = RGBColor(255, 255, 255)
        shading_elm = OxmlElement('w:shd')
        shading_elm.set(qn('w:fill'), '4472C4')
        cell._element.get_or_add_tcPr().append(shading_elm)
    
    # Jadval ma'lumotlari
    schedule_data = [
        ('Dushanba-Juma', '• 1.5-2 soat nazariy o\'rganish (articles, guidelines, textbook)\n'
                          '• 30-45 daqiqa video lectures (ESC, HRS, YouTube cases)\n'
                          '• 30 daqiqa notes/flashcards tayyorlash'),
        ('Shanba', '• 3 soat: haftalik takrorlash\n'
                   '• Case-based learning: real cases tahlil'),
        ('Yakshanba', '• 2 soat: keyingi hafta uchun rejalashtirish va preview')
    ]
    
    for day, activity in schedule_data:
        row_cells = table.add_row().cells
        row_cells[0].text = day
        row_cells[1].text = activity
        
        # Formatlash
        for cell in row_cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.font.size = Pt(10)
    
    doc.add_paragraph()
    
    # Eslatma
    note = doc.add_paragraph()
    run = note.add_run('💡 MUHIM: ')
    run.bold = True
    run.font.size = Pt(11)
    run = note.add_run('Har kuni kamida 2-2.5 soat ajrating. Doimiylik — '
                       'muvaffaqiyat kalitidir!')
    run.font.size = Pt(11)

    
    doc.add_page_break()
    
    # FOYDALI MANBALAR
    doc.add_heading('FOYDALI MANBALAR', level=1)
    
    doc.add_heading('1. Guidelines va Konsensus Hujjatlari', level=2)
    resources = [
        'ESC 2024 AF Guidelines',
        'HRS/EHRA/ECAS Expert Consensus on Catheter Ablation',
        'AHA/ACC/HRS Guideline on AF Management'
    ]
    for resource in resources:
        doc.add_paragraph(resource, style='List Bullet')
    
    doc.add_heading('2. Jurnallar va Maqolalar', level=2)
    resources = [
        'Europace (official journal of the European Heart Rhythm Association)',
        'Heart Rhythm (official journal of the Heart Rhythm Society)',
        'JACC: Clinical Electrophysiology',
        'Circulation: Arrhythmia and Electrophysiology',
        '2024-2026 top AF ablation papers'
    ]
    for resource in resources:
        doc.add_paragraph(resource, style='List Bullet')
    
    doc.add_heading('3. Video va Webinars', level=2)
    resources = [
        'ESC Congress sessions (AF/ablation tracks)',
        'EP Europace YouTube channel',
        'HRX (Heart Rhythm Society) lectures',
        'EHRA educational videos',
        'Boston Scientific EP Academy',
        'Medtronic EP education'
    ]
    for resource in resources:
        doc.add_paragraph(resource, style='List Bullet')
    
    doc.add_heading('4. Kitoblar', level=2)
    resources = [
        'Catheter Ablation of Cardiac Arrhythmias (Huang & Miller) - 4th Edition',
        'Clinical Cardiac Electrophysiology (Josephson) - 5th Edition',
        'Cardiac Electrophysiology: From Cell to Bedside (Zipes & Jalife)',
        'Practical Handbook of Advanced Interventional Cardiology'
    ]
    for resource in resources:
        doc.add_paragraph(resource, style='List Bullet')

    
    doc.add_page_break()
    
    # KONFERENSIYA DASTURI (qisqacha)
    doc.add_heading('KONFERENSIYA DASTURI (8-10 oktyabr 2026)', level=1)
    
    doc.add_heading('Payshanba, 8-oktyabr', level=2)
    
    sessions = [
        ('13:30-15:00', 'Let\'s set the stage', [
            'Anatomy: what the EP needs to know (Maxim Didenko)',
            'My top 3 AF ablation papers in 2026 (Daniel Scherr)',
            'Major changes for the next AF guidelines (Arian Sultan)'
        ]),
        ('15:30-17:00', 'PFA Chat Corner', [
            'Experts: Philipp Sommer, Marco Bergonti',
            'Questions from the audience'
        ])
    ]
    
    for time, title, topics in sessions:
        p = doc.add_paragraph()
        p.add_run(f'{time}: ').bold = True
        p.add_run(title).italic = True
        for topic in topics:
            doc.add_paragraph(f'• {topic}', style='List Bullet 2')
    
    doc.add_heading('Juma, 9-oktyabr', level=2)
    
    sessions = [
        ('08:45-10:30', 'Unusual PVI patients', [
            'Early Onset AF, is burning the PV all you need to do?',
            'Which patients are candidates for SDD',
            'Right atrial myopathy',
            'When not to propose another redo'
        ]),
        ('11:00-12:30', 'How I perform my Redo procedures', [
            'It\'s all about Re-PVI! (Arian Sultan)',
            'Patient-Tailored Approaches: Low Voltage, rotors',
            'Alcohol helps - the VOM approach',
            'Posterior wall isolation'
        ]),
        ('13:30-15:00', 'Tricky scenarios during AF ablation', [
            'Atypical flutters - topology and mapping',
            'Isolation of LAA: good or bad?',
            'How to select the best ablation tool'
        ]),
        ('15:45-17:30', 'Clinical decisions: anticoagulation and appendage closure', [
            'Do we need TEE to rule out thrombi?',
            'Debate: LAAO vs NOACs for PFA patients',
            'Rethinking life-long anticoagulation'
        ])
    ]

    
    for time, title, topics in sessions:
        p = doc.add_paragraph()
        p.add_run(f'{time}: ').bold = True
        p.add_run(title).italic = True
        for topic in topics:
            doc.add_paragraph(f'• {topic}', style='List Bullet 2')
    
    doc.add_heading('Shanba, 10-oktyabr', level=2)
    
    sessions = [
        ('09:00-11:00', 'Complications and Personal Nightmares', [
            'The big 3: PV stenosis, AEF and stroke',
            'How to avoid complications from punctures?',
            'My worst nightmare in a PVI case',
            'Panel: will PFA solve all our safety issues?'
        ]),
        ('11:00-12:30', 'How to perform trials in AF ablation', [
            'What I would have loved to know about trials 20 years ago',
            'How to design a RCT in AF ablation?',
            'The field needs these 3 future RCTs',
            'Course summary and Farewell'
        ])
    ]
    
    for time, title, topics in sessions:
        p = doc.add_paragraph()
        p.add_run(f'{time}: ').bold = True
        p.add_run(title).italic = True
        for topic in topics:
            doc.add_paragraph(f'• {topic}', style='List Bullet 2')
    
    doc.add_page_break()
    
    # HAFTALIK TRACKING TABLE
    doc.add_heading('HAFTALIK O\'RGANISH TRACKING', level=1)
    
    p = doc.add_paragraph()
    p.add_run('Quyidagi jadvalni har hafta oxirida to\'ldiring va '
              'o\'z taraqqiyotingizni kuzatib boring.').font.size = Pt(11)
    
    doc.add_paragraph()
    
    # Tracking jadvali
    tracking_table = doc.add_table(rows=1, cols=5)
    tracking_table.style = 'Light Grid Accent 1'

    
    # Sarlavha qatori
    header_row = tracking_table.rows[0].cells
    headers = ['Hafta', 'Sana', 'Mavzu', 'Soatlar', 'Holat']
    for i, header in enumerate(headers):
        header_row[i].text = header
        for paragraph in header_row[i].paragraphs:
            for run in paragraph.runs:
                run.font.bold = True
                run.font.size = Pt(10)
                run.font.color.rgb = RGBColor(255, 255, 255)
        shading_elm = OxmlElement('w:shd')
        shading_elm.set(qn('w:fill'), '4472C4')
        header_row[i]._element.get_or_add_tcPr().append(shading_elm)
    
    # Haftalik ma'lumotlar
    weeks_data = [
        ('1', '21-27 iyun', 'AF nazariyasi'),
        ('2', '28 iyun - 4 iyul', 'Yurak anatomiyasi'),
        ('3', '5-11 iyul', 'PVI asoslari'),
        ('4', '12-18 iyul', 'Antikoagulyatsiya'),
        ('5', '19-25 iyul', 'Atypical flutters'),
        ('6', '26 iyul - 1 avg', 'Redo ablation'),
        ('7', '2-8 avgust', 'Maxsus bemorlar'),
        ('8', '9-15 avgust', 'PFA'),
        ('9', '16-22 avgust', 'Antikoagulyatsiya/LAAO'),
        ('10', '23-29 avgust', 'Asoratlar'),
        ('11', '30 avg - 5 sen', 'Transseptal puncture'),
        ('12', '6-12 sentyabr', 'AF guidelines 2024-2026'),
        ('13', '13-19 sentyabr', 'Top papers 2026'),
        ('14', '20-26 sentyabr', 'RCT dizayni'),
        ('15', '27 sen - 3 okt', 'Takrorlash'),
        ('16', '4-7 oktyabr', 'Final review')
    ]
    
    for week, date, topic in weeks_data:
        row = tracking_table.add_row()
        row.cells[0].text = week
        row.cells[1].text = date
        row.cells[2].text = topic
        row.cells[3].text = ''  # To'ldirilishi kerak
        row.cells[4].text = ''  # To'ldirilishi kerak
        
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.font.size = Pt(9)

    
    doc.add_paragraph()
    
    note = doc.add_paragraph()
    run = note.add_run('📝 ESLATMA: ')
    run.bold = True
    note.add_run('"Soatlar" ustuniga o\'rganishga sarflangan vaqtni, '
                 '"Holat" ustuniga esa ✅ (tugallandi), 🔄 (jarayonda) '
                 'yoki ❌ (qoldirildi) belgilarini yozing.')
    
    doc.add_page_break()
    
    # YAKUNIY MASLAHATLAR
    doc.add_heading('YAKUNIY MASLAHATLAR', level=1)
    
    tips = [
        ('Doimiylik muhim', 'Har kuni kamida 2 soat ajrating. Bir necha kunlik tanaffus '
         'bilimlarni "buzadi".'),
        
        ('Faol o\'rganish', 'Faqat o\'qimang - yozib oling, xaritalar chizing, '
         'case studylarni tahlil qiling.'),
        
        ('Video materiallar', 'Nazariy bilimlarni videodan ko\'rish orqali '
         'mustahkamlang. YouTube, ESC, HRS platformalarida ko\'plab bepul '
         'materiallar mavjud.'),
        
        ('Savol-javob tayyorlang', 'Har bir mavzuga oid 3-5 ta savol tayyorlab qo\'ying. '
         'Konferensiyada ekspertlarga berish uchun.'),
        
        ('Networking', 'Konferensiyada boshqa ishtirokchilar va ekspertlar bilan '
         'tanishing. Bu bilimingizni boyitadi va kelajak uchun aloqalar yaratadi.'),
        
        ('Notes va Flashcards', 'Muhim faktlar, raqamlar, trial nomlarini flashcardlarga '
         'yozing. Takrorlash osonlashadi.'),
        
        ('Mock presentations', 'Oxirgi haftalarda o\'zingizni audio/video yozib oling. '
         'Bu savol berish va javob olishda ishonchni oshiradi.'),
        
        ('Sog\'lom turmush tarzi', 'Yaxshi uxlash, to\'g\'ri ovqatlanish, jismoniy '
         'faollik - bularning barchasi yodlash va diqqatni yaxshilaydi.')
    ]
    
    for title, description in tips:
        p = doc.add_paragraph()
        run = p.add_run(f'✓ {title}: ')
        run.bold = True
        run.font.size = Pt(11)
        run = p.add_run(description)
        run.font.size = Pt(11)

    
    doc.add_paragraph()
    doc.add_paragraph()
    
    # Oxirgi xabar
    final_message = doc.add_paragraph()
    final_message.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = final_message.add_run('🎯 OMAD VA MUVAFFAQIYATLAR! 🎯')
    run.font.size = Pt(16)
    run.font.bold = True
    run.font.color.rgb = RGBColor(0, 128, 0)
    
    doc.add_paragraph()
    
    closing = doc.add_paragraph()
    closing.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = closing.add_run('Ushbu reja sizga AF ablation sohasida chuqur bilim va '
                          'konferensiyada faol ishtirok etish imkoniyatini beradi.\n'
                          'Doimiylik va izchillik bilan ishlang!\n\n'
                          'Tayyorlandi: 21-iyun 2026')
    run.font.size = Pt(11)
    run.font.italic = True
    
    # Faylni saqlash
    filename = '/projects/sandbox/Uzim-uchun/AF_Ablation_Tayyorgarlik_Rejasi.docx'
    doc.save(filename)
    print(f'✅ Word hujjat muvaffaqiyatli yaratildi: {filename}')
    print(f'📄 Hujjatda quyidagilar mavjud:')
    print('   • 5 fazali batafsil o\'rganish rejasi')
    print('   • Har bir hafta uchun aniq mavzular')
    print('   • Kundalik o\'rganish jadvali')
    print('   • Foydali manbalar ro\'yxati')
    print('   • Konferensiya dasturi')
    print('   • Haftalik tracking jadvali')
    print('   • Yakuniy maslahatlar')

if __name__ == '__main__':
    main()
