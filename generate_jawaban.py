from docx import Document
from docx.shared import Pt, Cm, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
import copy

doc = Document()

# Set default font
style = doc.styles['Normal']
font = style.font
font.name = 'Times New Roman'
font.size = Pt(12)

# Set margins
for section in doc.sections:
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(3)
    section.right_margin = Cm(2.54)

def set_cell_shading(cell, color):
    shading_elm = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color}"/>')
    cell._tc.get_or_add_tcPr().append(shading_elm)

def add_heading_styled(doc, text, level=1):
    heading = doc.add_heading(text, level=level)
    for run in heading.runs:
        run.font.name = 'Times New Roman'
        run.font.color.rgb = RGBColor(0, 0, 0)
    return heading

def add_bold_paragraph(doc, text):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = True
    run.font.name = 'Times New Roman'
    run.font.size = Pt(12)
    return p

def add_normal_paragraph(doc, text, indent=False):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.5
    if indent:
        p.paragraph_format.first_line_indent = Cm(1.27)
    run = p.add_run(text)
    run.font.name = 'Times New Roman'
    run.font.size = Pt(12)
    return p


# ============ COVER PAGE ============
title_para = doc.add_paragraph()
title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
title_para.paragraph_format.space_after = Pt(6)
run = title_para.add_run('UJIAN TENGAH SEMESTER GENAP TA 2025/2026')
run.bold = True
run.font.name = 'Times New Roman'
run.font.size = Pt(14)

subtitle = doc.add_paragraph()
subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
subtitle.paragraph_format.space_after = Pt(6)
run = subtitle.add_run('FAKULTAS KEGURUAN DAN ILMU PENDIDIKAN')
run.bold = True
run.font.name = 'Times New Roman'
run.font.size = Pt(13)

mk = doc.add_paragraph()
mk.alignment = WD_ALIGN_PARAGRAPH.CENTER
mk.paragraph_format.space_after = Pt(24)
run = mk.add_run('Mata Kuliah: Perilaku Organisasi dan Kepemimpinan')
run.bold = True
run.font.name = 'Times New Roman'
run.font.size = Pt(12)

info_items = [
    ('Program Studi', 'S2 - Magister Manajemen Pendidikan'),
    ('Dosen Pengampu', 'Dr. Muhammad Zuhaery, MA.'),
    ('Kelas/Semester', '2 (Genap)'),
    ('Sifat Ujian', 'Take Home'),
]

for label, value in info_items:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(3)
    run = p.add_run(f'{label}: {value}')
    run.font.name = 'Times New Roman'
    run.font.size = Pt(12)

doc.add_paragraph()
doc.add_page_break()


# ============ SOAL 1 ============
add_heading_styled(doc, 'Soal 1 (Skor Maksimal 20%)', level=2)
add_bold_paragraph(doc, 'Jelaskan apa yang anda ketahui tentang organisasi dan bagaimana hubungan antara organisasi dengan manusia dan manajemen?')
doc.add_paragraph()
add_heading_styled(doc, 'Jawaban:', level=3)

add_normal_paragraph(doc, 'A. Definisi Organisasi', indent=False).runs[0].bold = True

add_normal_paragraph(doc,
    'Organisasi merupakan suatu sistem yang terdiri dari sekelompok individu yang bekerja sama '
    'secara terstruktur untuk mencapai tujuan bersama. Menurut Robbins dan Judge (2019), organisasi '
    'adalah sebuah unit sosial yang dikoordinasikan secara sadar, terdiri dari dua orang atau lebih, '
    'yang berfungsi atas dasar yang relatif terus-menerus untuk mencapai suatu tujuan atau serangkaian '
    'tujuan bersama. Senada dengan hal tersebut, Daft (2016) mendefinisikan organisasi sebagai entitas '
    'sosial yang diarahkan oleh tujuan, dirancang sebagai sistem aktivitas yang terstruktur dan '
    'terkoordinasi secara sengaja, serta terhubung dengan lingkungan eksternalnya.',
    indent=True)

add_normal_paragraph(doc,
    'Dalam konteks pendidikan, organisasi dapat dipahami sebagai lembaga pendidikan yang memiliki '
    'struktur, budaya, visi, misi, dan tujuan yang jelas. Bush (2011) menegaskan bahwa organisasi '
    'pendidikan memiliki karakteristik unik karena bergerak dalam bidang pengembangan sumber daya '
    'manusia yang memerlukan pendekatan manajerial yang berbeda dari organisasi bisnis.',
    indent=True)


add_normal_paragraph(doc, 'B. Hubungan Organisasi dengan Manusia', indent=False).runs[0].bold = True

add_normal_paragraph(doc,
    'Manusia merupakan elemen sentral dalam organisasi. Tanpa manusia, organisasi tidak akan '
    'dapat berfungsi karena manusialah yang menjalankan seluruh aktivitas organisasi. Luthans (2011) '
    'menyatakan bahwa perilaku organisasi pada hakikatnya adalah studi tentang apa yang dilakukan '
    'orang-orang dalam organisasi dan bagaimana perilaku mereka memengaruhi kinerja organisasi. '
    'Hubungan antara organisasi dan manusia bersifat timbal balik (reciprocal); organisasi menyediakan '
    'wadah bagi manusia untuk memenuhi kebutuhannya, sementara manusia memberikan kontribusi berupa '
    'tenaga, pikiran, dan keahlian untuk pencapaian tujuan organisasi (McShane & Von Glinow, 2018).',
    indent=True)

add_normal_paragraph(doc,
    'Dalam perspektif humanistik, Maslow (dalam Robbins & Judge, 2019) menjelaskan bahwa manusia '
    'memiliki hierarki kebutuhan mulai dari kebutuhan fisiologis hingga aktualisasi diri. Organisasi '
    'yang baik adalah organisasi yang mampu mengakomodasi kebutuhan-kebutuhan tersebut sehingga '
    'anggotanya dapat berkontribusi secara optimal.',
    indent=True)

add_normal_paragraph(doc, 'C. Hubungan Organisasi dengan Manajemen', indent=False).runs[0].bold = True

add_normal_paragraph(doc,
    'Manajemen merupakan proses perencanaan, pengorganisasian, pengarahan, dan pengendalian sumber '
    'daya organisasi untuk mencapai tujuan secara efektif dan efisien (Robbins & Coulter, 2018). '
    'Hubungan antara organisasi dan manajemen tidak dapat dipisahkan; manajemen adalah mekanisme '
    'yang menggerakkan organisasi menuju pencapaian tujuannya. Tanpa manajemen yang baik, organisasi '
    'akan kehilangan arah dan tidak mampu berfungsi secara optimal.',
    indent=True)

add_normal_paragraph(doc,
    'Mintzberg (2009) menegaskan bahwa manajemen adalah praktik yang menggabungkan seni, ilmu, '
    'dan keahlian (craft). Dalam konteks organisasi pendidikan, manajemen berperan sebagai pengatur '
    'dan pengelola seluruh sumber daya—baik manusia, finansial, maupun sarana prasarana—agar proses '
    'pendidikan berjalan secara efektif.',
    indent=True)


# Table for Soal 1
add_normal_paragraph(doc, '')
p_table_title = doc.add_paragraph()
p_table_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p_table_title.add_run('Tabel 1. Hubungan Organisasi, Manusia, dan Manajemen')
run.bold = True
run.font.name = 'Times New Roman'
run.font.size = Pt(11)

table1 = doc.add_table(rows=4, cols=3)
table1.style = 'Table Grid'
table1.alignment = WD_TABLE_ALIGNMENT.CENTER

headers1 = ['Aspek', 'Hubungan dengan Organisasi', 'Sumber Rujukan']
data1 = [
    ['Manusia sebagai pelaku', 'Menjalankan aktivitas, memberikan kontribusi tenaga dan pikiran', 'Luthans (2011)'],
    ['Manajemen sebagai proses', 'Menggerakkan organisasi melalui perencanaan, pengorganisasian, pengarahan, pengendalian', 'Robbins & Coulter (2018)'],
    ['Interaksi ketiganya', 'Manajemen mengelola manusia dalam organisasi untuk mencapai tujuan bersama secara efektif dan efisien', 'McShane & Von Glinow (2018)'],
]

for i, h in enumerate(headers1):
    cell = table1.rows[0].cells[i]
    cell.text = h
    cell.paragraphs[0].runs[0].bold = True
    cell.paragraphs[0].runs[0].font.name = 'Times New Roman'
    cell.paragraphs[0].runs[0].font.size = Pt(11)
    set_cell_shading(cell, 'D9E2F3')

for row_idx, row_data in enumerate(data1, start=1):
    for col_idx, text in enumerate(row_data):
        cell = table1.rows[row_idx].cells[col_idx]
        cell.text = text
        cell.paragraphs[0].runs[0].font.name = 'Times New Roman'
        cell.paragraphs[0].runs[0].font.size = Pt(11)

doc.add_paragraph()
doc.add_page_break()


# ============ SOAL 2 ============
add_heading_styled(doc, 'Soal 2 (Skor Maksimal 20%)', level=2)
add_bold_paragraph(doc, 'Dalam hubungannya dengan pengelolaan organisasi, mengapa seorang manajer, terlepas dari level manajerialnya, harus memiliki kemampuan hubungan antar manusia?')
doc.add_paragraph()
add_heading_styled(doc, 'Jawaban:', level=3)

add_normal_paragraph(doc,
    'Kemampuan hubungan antar manusia (human relation skills/interpersonal skills) merupakan '
    'kompetensi fundamental yang harus dimiliki oleh setiap manajer pada semua level manajerial. '
    'Katz (1955, dalam Robbins & Judge, 2019) mengidentifikasi tiga keterampilan manajerial esensial, '
    'yaitu: keterampilan teknis (technical skills), keterampilan hubungan manusia (human skills), dan '
    'keterampilan konseptual (conceptual skills). Di antara ketiganya, human skills merupakan '
    'keterampilan yang paling dibutuhkan secara konsisten di semua level manajemen.',
    indent=True)

add_normal_paragraph(doc, 'Berikut adalah alasan mengapa kemampuan hubungan antar manusia sangat penting bagi manajer:', indent=False)

reasons = [
    ('1. Organisasi Berjalan Melalui Manusia',
     'Setiap aktivitas organisasi dijalankan oleh manusia. Drucker (2008) menyatakan bahwa '
     'tugas utama manajemen adalah membuat orang-orang mampu menghasilkan kinerja bersama melalui '
     'pemberian tujuan bersama, nilai-nilai bersama, struktur yang tepat, serta pelatihan dan '
     'pengembangan yang dibutuhkan. Tanpa kemampuan membangun hubungan yang baik dengan bawahan, '
     'rekan sejawat, dan atasan, seorang manajer tidak akan mampu menjalankan fungsinya secara efektif.'),
    ('2. Membangun Motivasi dan Komitmen',
     'Manajer yang memiliki interpersonal skills yang baik mampu memotivasi bawahannya. '
     'Menurut teori dua faktor Herzberg (dalam Luthans, 2011), pengakuan, hubungan interpersonal '
     'yang positif, dan kepemimpinan yang suportif merupakan faktor-faktor yang dapat meningkatkan '
     'kepuasan kerja dan komitmen organisasi anggota.'),
    ('3. Mengelola Konflik Secara Konstruktif',
     'Dalam setiap organisasi, konflik merupakan hal yang tidak terhindarkan. Rahim (2023) '
     'menyatakan bahwa manajer yang kompeten dalam human relations mampu mengelola konflik secara '
     'konstruktif sehingga konflik tidak merusak solidaritas tim tetapi justru menjadi motor penggerak inovasi.'),
    ('4. Menciptakan Iklim Organisasi yang Kondusif',
     'Manajer dengan kemampuan hubungan manusia yang baik dapat menciptakan iklim kerja yang '
     'positif. Menurut Colquitt et al. (2021), iklim organisasi yang kondusif berkorelasi positif '
     'dengan produktivitas, kepuasan kerja, dan retensi karyawan.'),
    ('5. Efektivitas Komunikasi Organisasi',
     'Komunikasi merupakan nadi organisasi. Manajer harus mampu berkomunikasi secara efektif '
     'baik secara vertikal maupun horizontal. Gibson et al. (2012) menegaskan bahwa kegagalan '
     'komunikasi merupakan salah satu penyebab utama kegagalan organisasi dalam mencapai tujuannya.'),
]

for title, content in reasons:
    add_normal_paragraph(doc, title, indent=False).runs[0].bold = True
    add_normal_paragraph(doc, content, indent=True)


# Table for Soal 2
add_normal_paragraph(doc, '')
p_table_title2 = doc.add_paragraph()
p_table_title2.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p_table_title2.add_run('Tabel 2. Keterampilan Manajerial Menurut Robert L. Katz')
run.bold = True
run.font.name = 'Times New Roman'
run.font.size = Pt(11)

table2 = doc.add_table(rows=4, cols=4)
table2.style = 'Table Grid'
table2.alignment = WD_TABLE_ALIGNMENT.CENTER

headers2 = ['Level Manajemen', 'Technical Skills', 'Human Skills', 'Conceptual Skills']
data2 = [
    ['Top Management', 'Rendah', 'Tinggi', 'Sangat Tinggi'],
    ['Middle Management', 'Sedang', 'Tinggi', 'Tinggi'],
    ['Lower Management', 'Sangat Tinggi', 'Tinggi', 'Rendah'],
]

for i, h in enumerate(headers2):
    cell = table2.rows[0].cells[i]
    cell.text = h
    cell.paragraphs[0].runs[0].bold = True
    cell.paragraphs[0].runs[0].font.name = 'Times New Roman'
    cell.paragraphs[0].runs[0].font.size = Pt(11)
    set_cell_shading(cell, 'D9E2F3')

for row_idx, row_data in enumerate(data2, start=1):
    for col_idx, text in enumerate(row_data):
        cell = table2.rows[row_idx].cells[col_idx]
        cell.text = text
        cell.paragraphs[0].runs[0].font.name = 'Times New Roman'
        cell.paragraphs[0].runs[0].font.size = Pt(11)

p_note = doc.add_paragraph()
p_note.paragraph_format.space_before = Pt(6)
run = p_note.add_run('Sumber: Diadaptasi dari Katz (1955, dalam Robbins & Judge, 2019)')
run.italic = True
run.font.name = 'Times New Roman'
run.font.size = Pt(10)

add_normal_paragraph(doc,
    'Berdasarkan tabel di atas, terlihat jelas bahwa human skills (keterampilan hubungan antar '
    'manusia) merupakan satu-satunya keterampilan yang dibutuhkan pada tingkat tinggi di seluruh '
    'level manajemen. Hal ini mengonfirmasi bahwa kemampuan membangun hubungan interpersonal yang '
    'efektif merupakan kompetensi inti yang tidak dapat diabaikan oleh manajer manapun.',
    indent=True)

doc.add_page_break()


# ============ SOAL 3 ============
add_heading_styled(doc, 'Soal 3 (Skor Maksimal 20%)', level=2)
add_bold_paragraph(doc, 'Bagaimana konsep Motivasi dalam perilaku organisasi diterapkan pada dunia pendidikan? Jelaskan.')
doc.add_paragraph()
add_heading_styled(doc, 'Jawaban:', level=3)

add_normal_paragraph(doc,
    'Motivasi merupakan salah satu konsep sentral dalam perilaku organisasi yang memiliki peran '
    'krusial dalam dunia pendidikan. Robbins dan Judge (2019) mendefinisikan motivasi sebagai proses '
    'yang menjelaskan intensitas, arah, dan ketekunan usaha seseorang untuk mencapai suatu tujuan. '
    'Dalam konteks pendidikan, motivasi berkaitan dengan dorongan yang menggerakkan pendidik dan '
    'tenaga kependidikan untuk menjalankan tugas profesionalnya secara optimal.',
    indent=True)

add_normal_paragraph(doc, 'A. Teori-Teori Motivasi yang Relevan dalam Pendidikan', indent=False).runs[0].bold = True

theories = [
    ('1. Teori Hierarki Kebutuhan Maslow',
     'Maslow (dalam Robbins & Judge, 2019) mengemukakan bahwa manusia memiliki lima tingkatan '
     'kebutuhan: fisiologis, rasa aman, sosial, penghargaan, dan aktualisasi diri. Dalam konteks '
     'pendidikan, guru yang kebutuhan dasarnya terpenuhi (gaji layak, jaminan kerja) akan terdorong '
     'untuk mengaktualisasikan diri melalui inovasi pembelajaran dan pengembangan profesional.'),
    ('2. Teori Dua Faktor Herzberg',
     'Herzberg (dalam Luthans, 2011) membedakan faktor motivator (pencapaian, pengakuan, '
     'tanggung jawab, peluang berkembang) dan faktor hygiene (gaji, kondisi kerja, kebijakan). '
     'Dalam pendidikan, kepala sekolah perlu memastikan faktor hygiene terpenuhi sekaligus '
     'memberikan penghargaan, otonomi mengajar, dan peluang pengembangan karir sebagai motivator.'),
    ('3. Teori Ekspektansi Vroom',
     'Vroom (dalam McShane & Von Glinow, 2018) menyatakan bahwa motivasi ditentukan oleh '
     'ekspektansi (keyakinan bahwa usaha menghasilkan kinerja), instrumentalitas (keyakinan bahwa '
     'kinerja menghasilkan imbalan), dan valensi (nilai yang diberikan pada imbalan). Guru akan '
     'termotivasi jika mereka percaya bahwa usaha mengajar yang baik akan dihargai melalui sistem '
     'reward yang jelas dan adil.'),
    ('4. Teori Self-Determination (SDT)',
     'Deci dan Ryan (2000) menyatakan bahwa motivasi intrinsik dipengaruhi oleh pemenuhan tiga '
     'kebutuhan psikologis dasar: otonomi, kompetensi, dan keterkaitan (relatedness). Dalam '
     'pendidikan, guru yang diberikan otonomi dalam merancang pembelajaran, mendapat dukungan untuk '
     'meningkatkan kompetensi, dan merasa terhubung dengan komunitas sekolah akan memiliki motivasi '
     'intrinsik yang tinggi.'),
]

for title, content in theories:
    add_normal_paragraph(doc, title, indent=False).runs[0].bold = True
    add_normal_paragraph(doc, content, indent=True)


add_normal_paragraph(doc, 'B. Penerapan Konsep Motivasi dalam Organisasi Pendidikan', indent=False).runs[0].bold = True

applications = [
    'Pemberian insentif dan tunjangan profesi guru sebagai pemenuhan kebutuhan dasar (Maslow).',
    'Sistem penghargaan guru berprestasi (teacher award) sebagai pengakuan dan motivator (Herzberg).',
    'Program pengembangan profesional berkelanjutan (CPD) sebagai pemenuhan kebutuhan aktualisasi diri.',
    'Pemberian otonomi dalam pengembangan kurikulum dan metode mengajar (Self-Determination Theory).',
    'Sistem kenaikan pangkat/jabatan fungsional guru yang transparan dan meritokratis (Teori Ekspektansi).',
    'Membangun komunitas belajar profesional (Professional Learning Community) untuk memenuhi kebutuhan keterkaitan sosial.',
]

for app in applications:
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.line_spacing = 1.5
    run = p.add_run(app)
    run.font.name = 'Times New Roman'
    run.font.size = Pt(12)

# Table for Soal 3
add_normal_paragraph(doc, '')
p_table_title3 = doc.add_paragraph()
p_table_title3.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p_table_title3.add_run('Tabel 3. Penerapan Teori Motivasi dalam Dunia Pendidikan')
run.bold = True
run.font.name = 'Times New Roman'
run.font.size = Pt(11)

table3 = doc.add_table(rows=5, cols=3)
table3.style = 'Table Grid'
table3.alignment = WD_TABLE_ALIGNMENT.CENTER

headers3 = ['Teori Motivasi', 'Penerapan di Pendidikan', 'Contoh Konkret']
data3 = [
    ['Hierarki Maslow', 'Pemenuhan kebutuhan dasar guru dan siswa', 'Gaji layak, fasilitas sekolah memadai'],
    ['Dua Faktor Herzberg', 'Pemberian motivator dan pemenuhan hygiene factor', 'Penghargaan guru berprestasi, lingkungan kerja nyaman'],
    ['Ekspektansi Vroom', 'Kejelasan hubungan usaha-kinerja-imbalan', 'Sistem penilaian kinerja yang transparan'],
    ['Self-Determination', 'Pemenuhan otonomi, kompetensi, keterkaitan', 'Kebebasan memilih metode mengajar, pelatihan, kolaborasi tim'],
]

for i, h in enumerate(headers3):
    cell = table3.rows[0].cells[i]
    cell.text = h
    cell.paragraphs[0].runs[0].bold = True
    cell.paragraphs[0].runs[0].font.name = 'Times New Roman'
    cell.paragraphs[0].runs[0].font.size = Pt(11)
    set_cell_shading(cell, 'D9E2F3')

for row_idx, row_data in enumerate(data3, start=1):
    for col_idx, text in enumerate(row_data):
        cell = table3.rows[row_idx].cells[col_idx]
        cell.text = text
        cell.paragraphs[0].runs[0].font.name = 'Times New Roman'
        cell.paragraphs[0].runs[0].font.size = Pt(11)

doc.add_paragraph()
doc.add_page_break()


# ============ SOAL 4 ============
add_heading_styled(doc, 'Soal 4 (Skor Maksimal 20%)', level=2)
add_bold_paragraph(doc, 'Perubahan dan tantangan dalam organisasi pendidikan adalah hal yang tidak terhindarkan. Aspek apa saja yang berubah serta tantangan yang bagaimana pada organisasi pendidikan anda?')
doc.add_paragraph()
add_heading_styled(doc, 'Jawaban:', level=3)

add_normal_paragraph(doc,
    'Organisasi pendidikan saat ini menghadapi dinamika perubahan yang sangat cepat dan kompleks. '
    'Menurut Fullan (2020), perubahan dalam pendidikan bukan lagi sebuah pilihan, melainkan sebuah '
    'keniscayaan yang harus dikelola secara sistematis agar tidak menimbulkan resistensi dan '
    'disfungsi organisasi. Burke (2018) menyatakan bahwa perubahan organisasi mencakup perubahan '
    'dalam struktur, teknologi, proses, dan budaya organisasi.',
    indent=True)

add_normal_paragraph(doc, 'A. Aspek-Aspek yang Mengalami Perubahan', indent=False).runs[0].bold = True

changes = [
    ('1. Aspek Teknologi dan Digitalisasi',
     'Revolusi industri 4.0 dan era Society 5.0 telah mengubah fundamental cara organisasi '
     'pendidikan beroperasi. Schwab (2016) menyebutkan bahwa teknologi digital telah mendisrupsi '
     'hampir seluruh sektor kehidupan, termasuk pendidikan. Perubahan ini mencakup: penggunaan '
     'Learning Management System (LMS), pembelajaran berbasis teknologi (e-learning dan blended '
     'learning), administrasi digital, serta pemanfaatan kecerdasan buatan (AI) dalam asesmen.'),
    ('2. Aspek Kurikulum dan Pedagogi',
     'Kurikulum terus mengalami perubahan untuk menyesuaikan dengan kebutuhan abad 21. '
     'Di Indonesia, perubahan dari Kurikulum 2013 menuju Kurikulum Merdeka menuntut pergeseran '
     'paradigma dari teacher-centered menjadi student-centered learning (Kemdikbudristek, 2022). '
     'Pendekatan diferensiasi, project-based learning, dan asesmen autentik menjadi tuntutan baru.'),
    ('3. Aspek Manajemen dan Tata Kelola',
     'Sistem manajemen organisasi pendidikan bergeser dari model birokratis-hierarkis menuju '
     'model yang lebih fleksibel dan kolaboratif. Senge (2006) memperkenalkan konsep learning '
     'organization yang menekankan pentingnya organisasi pendidikan menjadi organisasi pembelajar '
     'yang adaptif terhadap perubahan lingkungan.'),
    ('4. Aspek Sumber Daya Manusia',
     'Tuntutan kompetensi pendidik dan tenaga kependidikan semakin kompleks. Tidak cukup hanya '
     'menguasai materi ajar, guru dituntut memiliki literasi digital, kemampuan berpikir kritis, '
     'kreativitas, dan keterampilan kolaborasi (Partnership for 21st Century Learning, 2019).'),
    ('5. Aspek Budaya Organisasi',
     'Budaya organisasi pendidikan juga mengalami transformasi dari budaya yang cenderung '
     'konservatif dan resisten terhadap perubahan menuju budaya yang lebih terbuka, inovatif, '
     'dan adaptif. Schein (2017) menekankan bahwa perubahan budaya organisasi merupakan aspek '
     'paling menantang karena menyangkut nilai-nilai dan asumsi dasar yang telah mengakar.'),
]

for title, content in changes:
    add_normal_paragraph(doc, title, indent=False).runs[0].bold = True
    add_normal_paragraph(doc, content, indent=True)


add_normal_paragraph(doc, 'B. Tantangan yang Dihadapi Organisasi Pendidikan', indent=False).runs[0].bold = True

challenges = [
    ('1. Resistensi terhadap Perubahan',
     'Lewin (dalam Burke, 2018) mengidentifikasi bahwa setiap perubahan organisasi akan '
     'menghadapi kekuatan penolakan (restraining forces). Dalam konteks pendidikan, resistensi '
     'sering muncul dari guru-guru senior yang telah merasa nyaman dengan cara kerja lama serta '
     'kurangnya pemahaman tentang urgensi perubahan.'),
    ('2. Kesenjangan Kompetensi Digital',
     'Tidak semua tenaga pendidik memiliki kesiapan yang sama dalam menghadapi tuntutan '
     'digitalisasi. Terdapat kesenjangan digital (digital divide) antara guru generasi muda dan '
     'senior yang memerlukan strategi bridging yang tepat (UNESCO, 2021).'),
    ('3. Keterbatasan Sumber Daya',
     'Implementasi perubahan memerlukan sumber daya yang memadai, baik finansial, infrastruktur '
     'teknologi, maupun sumber daya manusia yang kompeten. Banyak sekolah, terutama di daerah, '
     'menghadapi keterbatasan dalam hal ini (Supriadi, 2020).'),
    ('4. Menjaga Keseimbangan Tradisi dan Inovasi',
     'Organisasi pendidikan memiliki tantangan unik dalam menyeimbangkan antara mempertahankan '
     'nilai-nilai tradisional yang baik dengan mengadopsi inovasi baru. Hargreaves dan Shirley '
     '(2012) menyebutnya sebagai "the fourth way" yang mengintegrasikan profesionalisme, '
     'komunitas, dan tanggung jawab bersama.'),
]

for title, content in challenges:
    add_normal_paragraph(doc, title, indent=False).runs[0].bold = True
    add_normal_paragraph(doc, content, indent=True)

# Table for Soal 4
add_normal_paragraph(doc, '')
p_table_title4 = doc.add_paragraph()
p_table_title4.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p_table_title4.add_run('Tabel 4. Aspek Perubahan dan Tantangan dalam Organisasi Pendidikan')
run.bold = True
run.font.name = 'Times New Roman'
run.font.size = Pt(11)

table4 = doc.add_table(rows=6, cols=3)
table4.style = 'Table Grid'
table4.alignment = WD_TABLE_ALIGNMENT.CENTER

headers4 = ['Aspek Perubahan', 'Bentuk Perubahan', 'Tantangan']
data4 = [
    ['Teknologi', 'Digitalisasi administrasi, e-learning, AI', 'Kesenjangan digital, infrastruktur terbatas'],
    ['Kurikulum', 'Kurikulum Merdeka, student-centered', 'Kesiapan guru, adaptasi metode baru'],
    ['Manajemen', 'Dari birokratis ke learning organization', 'Resistensi, mindset konvensional'],
    ['SDM', 'Tuntutan kompetensi abad 21', 'Pelatihan berkelanjutan, motivasi belajar'],
    ['Budaya Organisasi', 'Dari konservatif ke inovatif', 'Perubahan nilai dan asumsi dasar'],
]

for i, h in enumerate(headers4):
    cell = table4.rows[0].cells[i]
    cell.text = h
    cell.paragraphs[0].runs[0].bold = True
    cell.paragraphs[0].runs[0].font.name = 'Times New Roman'
    cell.paragraphs[0].runs[0].font.size = Pt(11)
    set_cell_shading(cell, 'D9E2F3')

for row_idx, row_data in enumerate(data4, start=1):
    for col_idx, text in enumerate(row_data):
        cell = table4.rows[row_idx].cells[col_idx]
        cell.text = text
        cell.paragraphs[0].runs[0].font.name = 'Times New Roman'
        cell.paragraphs[0].runs[0].font.size = Pt(11)

doc.add_paragraph()
doc.add_page_break()


# ============ SOAL 5 ============
add_heading_styled(doc, 'Soal 5 (Skor Maksimal 20%)', level=2)
add_bold_paragraph(doc,
    'Kepala Sekolah "X" menerapkan kebijakan baru yang mewajibkan seluruh guru bimbingan konseling (BK) '
    'menguasai aplikasi administrasi digital dalam waktu satu bulan. Hal ini memicu penolakan dari guru-guru '
    'senior yang merasa kesulitan dan terbebani, sehingga terjadi penurunan kinerja pelayanan siswa. '
    'Sebagai ahli perilaku organisasi, strategi penyelesaian konflik (manajemen konflik) apa yang paling '
    'tepat diterapkan oleh kepala sekolah tersebut? Jelaskan tahapan langkah konkretnya!')
doc.add_paragraph()
add_heading_styled(doc, 'Jawaban:', level=3)

add_normal_paragraph(doc, 'A. Analisis Situasi Konflik', indent=False).runs[0].bold = True

add_normal_paragraph(doc,
    'Kasus di atas merupakan contoh konflik organisasional yang dipicu oleh perubahan kebijakan '
    'yang tidak dikelola secara partisipatif. Menurut Robbins dan Judge (2019), konflik organisasi '
    'adalah proses yang dimulai ketika satu pihak mempersepsikan bahwa pihak lain telah memengaruhi '
    'secara negatif, atau akan memengaruhi secara negatif, sesuatu yang menjadi kepedulian pihak '
    'pertama. Dalam kasus ini, konflik muncul karena:',
    indent=True)

conflict_causes = [
    'Kebijakan yang bersifat top-down tanpa melibatkan partisipasi guru.',
    'Tekanan waktu yang tidak realistis (satu bulan) untuk penguasaan teknologi baru.',
    'Tidak mempertimbangkan perbedaan kapasitas dan kesiapan individu.',
    'Kurangnya dukungan dan pendampingan dalam proses transisi.',
]

for cause in conflict_causes:
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.line_spacing = 1.5
    run = p.add_run(cause)
    run.font.name = 'Times New Roman'
    run.font.size = Pt(12)

add_normal_paragraph(doc, 'B. Strategi Manajemen Konflik yang Tepat', indent=False).runs[0].bold = True

add_normal_paragraph(doc,
    'Berdasarkan model manajemen konflik Thomas-Kilmann (dalam Rahim, 2023), terdapat lima '
    'gaya penanganan konflik: competing, accommodating, avoiding, compromising, dan collaborating. '
    'Untuk kasus ini, strategi yang paling tepat adalah COLLABORATING (kolaborasi) yang '
    'dikombinasikan dengan COMPROMISING (kompromi). Strategi kolaborasi dipilih karena:',
    indent=True)

collab_reasons = [
    'Kedua pihak memiliki kepentingan yang valid (kepala sekolah: modernisasi; guru senior: kenyamanan dan kapasitas).',
    'Diperlukan solusi win-win yang mempertahankan hubungan jangka panjang.',
    'Masalah bersifat kompleks dan memerlukan input dari berbagai perspektif.',
    'Komitmen semua pihak diperlukan untuk keberhasilan implementasi.',
]

for reason in collab_reasons:
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.line_spacing = 1.5
    run = p.add_run(reason)
    run.font.name = 'Times New Roman'
    run.font.size = Pt(12)


add_normal_paragraph(doc, 'C. Tahapan Langkah Konkret Penyelesaian Konflik', indent=False).runs[0].bold = True

steps = [
    ('Tahap 1: Identifikasi dan Pengakuan Konflik',
     'Kepala sekolah perlu mengakui adanya konflik dan memahami akar masalahnya. Langkah konkret: '
     '(a) melakukan observasi terhadap penurunan kinerja pelayanan siswa, (b) mengidentifikasi '
     'pihak-pihak yang terlibat dan keluhan mereka, (c) melakukan refleksi diri atas kebijakan '
     'yang telah dikeluarkan. Menurut Certo dan Certo (2019), langkah pertama dalam resolusi '
     'konflik adalah diagnosis yang akurat terhadap sumber konflik.'),
    ('Tahap 2: Komunikasi Terbuka dan Empati (Dialog)',
     'Kepala sekolah mengadakan pertemuan dengan seluruh guru BK untuk mendengarkan aspirasi '
     'dan keluhan mereka. Langkah konkret: (a) mengadakan forum dialog terbuka, (b) mendengarkan '
     'secara aktif tanpa menghakimi, (c) menunjukkan empati terhadap kesulitan yang dihadapi '
     'guru senior, (d) menyampaikan alasan dan urgensi kebijakan digitalisasi. Covey (2020) '
     'menekankan prinsip "seek first to understand, then to be understood" sebagai kunci '
     'komunikasi efektif dalam resolusi konflik.'),
    ('Tahap 3: Negosiasi dan Kompromi',
     'Berdasarkan dialog, kepala sekolah merevisi kebijakan dengan pendekatan yang lebih '
     'manusiawi. Langkah konkret: (a) memperpanjang tenggat waktu dari satu bulan menjadi '
     'satu semester, (b) menyusun timeline bertahap (gradual implementation), (c) memberikan '
     'pilihan level penguasaan sesuai kapasitas masing-masing guru, (d) menyediakan mekanisme '
     'pendampingan (mentoring dan coaching). Fisher et al. (2011) menyarankan pendekatan '
     '"principled negotiation" yang berfokus pada kepentingan, bukan posisi.'),
    ('Tahap 4: Fasilitasi dan Dukungan',
     'Kepala sekolah menyediakan sumber daya dan dukungan yang diperlukan. Langkah konkret: '
     '(a) menyelenggarakan pelatihan bertahap dengan pendekatan andragogi, (b) membentuk '
     'sistem buddy/mentor di mana guru muda mendampingi guru senior, (c) menyediakan manual '
     'dan tutorial yang mudah dipahami, (d) mengalokasikan anggaran untuk pelatihan dan '
     'infrastruktur. Kotter (2012) menekankan bahwa perubahan yang berhasil memerlukan '
     '"enabling action" yaitu menghilangkan hambatan dan menyediakan sumber daya.'),
    ('Tahap 5: Monitoring, Evaluasi, dan Apresiasi',
     'Kepala sekolah memantau progress dan memberikan penghargaan. Langkah konkret: '
     '(a) melakukan monitoring berkala terhadap kemajuan setiap guru, (b) memberikan feedback '
     'konstruktif, (c) mengapresiasi setiap pencapaian sekecil apapun, (d) melakukan evaluasi '
     'formatif untuk penyesuaian strategi jika diperlukan. Blanchard dan Johnson (2015) '
     'menekankan pentingnya "catching people doing something right" sebagai strategi motivasi.'),
]

for title, content in steps:
    add_normal_paragraph(doc, title, indent=False).runs[0].bold = True
    add_normal_paragraph(doc, content, indent=True)


# Table for Soal 5
add_normal_paragraph(doc, '')
p_table_title5 = doc.add_paragraph()
p_table_title5.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p_table_title5.add_run('Tabel 5. Tahapan Manajemen Konflik dalam Kasus Kepala Sekolah "X"')
run.bold = True
run.font.name = 'Times New Roman'
run.font.size = Pt(11)

table5 = doc.add_table(rows=6, cols=4)
table5.style = 'Table Grid'
table5.alignment = WD_TABLE_ALIGNMENT.CENTER

headers5 = ['Tahap', 'Kegiatan', 'Output', 'Landasan Teori']
data5 = [
    ['1. Identifikasi', 'Observasi, diagnosis akar masalah', 'Pemetaan konflik yang jelas', 'Certo & Certo (2019)'],
    ['2. Dialog', 'Forum terbuka, active listening', 'Pemahaman perspektif semua pihak', 'Covey (2020)'],
    ['3. Negosiasi', 'Revisi kebijakan, timeline bertahap', 'Kesepakatan bersama (win-win)', 'Fisher et al. (2011)'],
    ['4. Fasilitasi', 'Pelatihan, mentoring, penyediaan resources', 'Peningkatan kapasitas guru', 'Kotter (2012)'],
    ['5. Evaluasi', 'Monitoring, feedback, apresiasi', 'Perbaikan berkelanjutan', 'Blanchard & Johnson (2015)'],
]

for i, h in enumerate(headers5):
    cell = table5.rows[0].cells[i]
    cell.text = h
    cell.paragraphs[0].runs[0].bold = True
    cell.paragraphs[0].runs[0].font.name = 'Times New Roman'
    cell.paragraphs[0].runs[0].font.size = Pt(11)
    set_cell_shading(cell, 'D9E2F3')

for row_idx, row_data in enumerate(data5, start=1):
    for col_idx, text in enumerate(row_data):
        cell = table5.rows[row_idx].cells[col_idx]
        cell.text = text
        cell.paragraphs[0].runs[0].font.name = 'Times New Roman'
        cell.paragraphs[0].runs[0].font.size = Pt(11)

add_normal_paragraph(doc,
    'Dengan pendekatan kolaboratif dan bertahap ini, konflik dapat diselesaikan secara konstruktif. '
    'Tujuan digitalisasi tetap tercapai, namun dengan cara yang menghormati kapasitas dan kondisi '
    'guru senior. Hal ini sejalan dengan prinsip kepemimpinan transformasional Bass dan Riggio (2006) '
    'yang menekankan intellectual stimulation dan individualized consideration.',
    indent=True)

doc.add_page_break()


# ============ DAFTAR PUSTAKA ============
add_heading_styled(doc, 'DAFTAR PUSTAKA', level=1)

references = [
    'Bass, B. M., & Riggio, R. E. (2006). Transformational leadership (2nd ed.). Lawrence Erlbaum Associates.',
    'Blanchard, K., & Johnson, S. (2015). The new one minute manager. William Morrow.',
    'Burke, W. W. (2018). Organization change: Theory and practice (5th ed.). Sage Publications.',
    'Bush, T. (2011). Theories of educational leadership and management (4th ed.). Sage Publications.',
    'Certo, S. C., & Certo, S. T. (2019). Modern management: Concepts and skills (15th ed.). Pearson.',
    'Colquitt, J. A., LePine, J. A., & Wesson, M. J. (2021). Organizational behavior: Improving performance and commitment in the workplace (7th ed.). McGraw-Hill.',
    'Covey, S. R. (2020). The 7 habits of highly effective people (30th anniversary ed.). Simon & Schuster.',
    'Daft, R. L. (2016). Organization theory and design (12th ed.). Cengage Learning.',
    'Deci, E. L., & Ryan, R. M. (2000). The "what" and "why" of goal pursuits: Human needs and the self-determination of behavior. Psychological Inquiry, 11(4), 227-268. https://doi.org/10.1207/S15327965PLI1104_01',
    'Drucker, P. F. (2008). Management (Rev. ed.). HarperCollins.',
    'Fisher, R., Ury, W., & Patton, B. (2011). Getting to yes: Negotiating agreement without giving in (3rd ed.). Penguin Books.',
    'Fullan, M. (2020). Leading in a culture of change (2nd ed.). Jossey-Bass.',
    'Gibson, J. L., Ivancevich, J. M., Donnelly, J. H., & Konopaske, R. (2012). Organizations: Behavior, structure, processes (14th ed.). McGraw-Hill.',
    'Hargreaves, A., & Shirley, D. (2012). The global fourth way: The quest for educational excellence. Corwin Press.',
    'Kemdikbudristek. (2022). Panduan pengembangan Kurikulum Merdeka. Kementerian Pendidikan, Kebudayaan, Riset, dan Teknologi Republik Indonesia.',
    'Kotter, J. P. (2012). Leading change. Harvard Business Review Press.',
    'Luthans, F. (2011). Organizational behavior: An evidence-based approach (12th ed.). McGraw-Hill.',
    'McShane, S. L., & Von Glinow, M. A. (2018). Organizational behavior: Emerging knowledge, global reality (8th ed.). McGraw-Hill.',
    'Mintzberg, H. (2009). Managing. Berrett-Koehler Publishers.',
    'Partnership for 21st Century Learning. (2019). Framework for 21st century learning. Battelle for Kids.',
    'Rahim, M. A. (2023). Managing conflict in organizations (5th ed.). Routledge.',
    'Robbins, S. P., & Coulter, M. (2018). Management (14th ed.). Pearson.',
    'Robbins, S. P., & Judge, T. A. (2019). Organizational behavior (18th ed.). Pearson.',
    'Schein, E. H. (2017). Organizational culture and leadership (5th ed.). Jossey-Bass.',
    'Schwab, K. (2016). The fourth industrial revolution. Crown Business.',
    'Senge, P. M. (2006). The fifth discipline: The art and practice of the learning organization (Rev. ed.). Doubleday.',
    'Supriadi, D. (2020). Manajemen pendidikan: Peranan, tantangan, dan solusi di era digital. Alfabeta.',
    'UNESCO. (2021). Reimagining our futures together: A new social contract for education. UNESCO Publishing.',
]

for ref in references:
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.left_indent = Cm(1.27)
    p.paragraph_format.first_line_indent = Cm(-1.27)
    run = p.add_run(ref)
    run.font.name = 'Times New Roman'
    run.font.size = Pt(12)

# Save document
doc.save('/projects/sandbox/utspok/JAWABAN_UTS_POK_Genap_2025_2026.docx')
print("Document saved successfully!")
