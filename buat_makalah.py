# -*- coding: utf-8 -*-
"""Generator makalah: Penghargaan dan Sanksi dalam Pekerjaan dan Kinerja."""
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

FONT = "Times New Roman"

doc = Document()

# ---------- Default style ----------
style = doc.styles["Normal"]
style.font.name = FONT
style.font.size = Pt(12)
style._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
pf = style.paragraph_format
pf.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
pf.space_after = Pt(0)
pf.space_before = Pt(0)

# ---------- Margins ----------
for section in doc.sections:
    section.top_margin = Cm(4)
    section.left_margin = Cm(4)
    section.bottom_margin = Cm(3)
    section.right_margin = Cm(3)
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)


def set_font(run, size=12, bold=False, italic=False, color=None):
    run.font.name = FONT
    run._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = RGBColor(*color)


def para(text="", align=None, bold=False, italic=False, size=12,
         space_after=6, space_before=0, first_line=None, line=1.5, color=None):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    fmt = p.paragraph_format
    fmt.space_after = Pt(space_after)
    fmt.space_before = Pt(space_before)
    if line == 1.5:
        fmt.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    else:
        fmt.line_spacing = line
        fmt.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    if first_line:
        fmt.first_line_indent = Cm(first_line)
    if text:
        r = p.add_run(text)
        set_font(r, size=size, bold=bold, italic=italic, color=color)
    return p


def justify(text, first_line=1.25, space_after=6):
    return para(text, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line=first_line,
                space_after=space_after)


def heading(text, level=1, space_before=12, space_after=6):
    align = WD_ALIGN_PARAGRAPH.CENTER if level == 0 else WD_ALIGN_PARAGRAPH.LEFT
    p = para(text, align=align, bold=True, size=12,
             space_after=space_after, space_before=space_before)
    return p


def bullet(text, italic_runs=None):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    p.paragraph_format.space_after = Pt(4)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r = p.add_run(text)
    set_font(r)
    return p


def note_box(lines):
    """Kotak catatan untuk penulis (ruang menambah pendapat / data sendiri)."""
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.5)
    p.paragraph_format.right_indent = Cm(0.5)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), "F2F2F2")
    pPr.append(shd)
    pbdr = OxmlElement("w:pBdr")
    for edge in ("top", "left", "bottom", "right"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "6")
        e.set(qn("w:space"), "6")
        e.set(qn("w:color"), "808080")
        pbdr.append(e)
    pPr.append(pbdr)
    first = True
    for label, body in lines:
        if not first:
            p.add_run().add_break()
        first = False
        r = p.add_run(label)
        set_font(r, size=11, bold=True, italic=True, color=(0x55, 0x55, 0x55))
        r2 = p.add_run(body)
        set_font(r2, size=11, italic=True, color=(0x55, 0x55, 0x55))
    return p


def page_break():
    doc.add_page_break()


# =========================================================
# HALAMAN JUDUL
# =========================================================
para("MAKALAH", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=14,
     space_before=12, space_after=12)
para("PENGHARGAAN DAN SANKSI DALAM PEKERJAAN DAN KINERJA",
     align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=14, space_after=4)
para("Tinjauan Perilaku Organisasi dan Kepemimpinan dalam Pengelolaan Sumber Daya Manusia",
     align=WD_ALIGN_PARAGRAPH.CENTER, italic=True, size=12, space_after=18)

para("Diajukan untuk memenuhi salah satu tugas pada mata kuliah",
     align=WD_ALIGN_PARAGRAPH.CENTER, size=12, space_after=0)
para("Perilaku Organisasi dan Kepemimpinan",
     align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=12, space_after=24)

# Ruang logo
para("[ Sisipkan Logo Universitas di sini ]",
     align=WD_ALIGN_PARAGRAPH.CENTER, italic=True, size=11,
     color=(0x80, 0x80, 0x80), space_after=24)

para("Disusun oleh:", align=WD_ALIGN_PARAGRAPH.CENTER, size=12, space_after=2)
para("[ Nama Lengkap Mahasiswa ]", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True,
     size=12, space_after=2)
para("NIM. [ ........................... ]", align=WD_ALIGN_PARAGRAPH.CENTER,
     size=12, space_after=24)

para("Dosen Pengampu:", align=WD_ALIGN_PARAGRAPH.CENTER, size=12, space_after=2)
para("[ Nama Dosen Pengampu, gelar ]", align=WD_ALIGN_PARAGRAPH.CENTER, size=12,
     space_after=24)

para("PROGRAM STUDI MAGISTER MANAJEMEN PENDIDIKAN",
     align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=12, space_after=2)
para("[ NAMA FAKULTAS ]", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=12,
     space_after=2)
para("[ NAMA UNIVERSITAS ]", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=12,
     space_after=2)
para("2026", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=12, space_after=2)
page_break()

# =========================================================
# KATA PENGANTAR
# =========================================================
heading("KATA PENGANTAR", space_before=0)
justify(
    "Puji syukur penulis panjatkan ke hadirat Tuhan Yang Maha Esa atas limpahan rahmat "
    "dan karunia-Nya sehingga makalah berjudul \u201cPenghargaan dan Sanksi dalam Pekerjaan "
    "dan Kinerja\u201d ini dapat diselesaikan. Makalah ini disusun untuk memenuhi salah satu "
    "tugas pada mata kuliah Perilaku Organisasi dan Kepemimpinan pada Program Studi "
    "Magister Manajemen Pendidikan.")
justify(
    "Topik penghargaan dan sanksi dipilih karena keduanya merupakan instrumen yang lekat "
    "dengan keseharian organisasi, termasuk organisasi pendidikan. Cara sebuah lembaga "
    "menghargai prestasi sekaligus menyikapi pelanggaran kerap menentukan suasana kerja, "
    "motivasi, dan pada akhirnya kinerja para anggotanya. Melalui kajian pustaka terhadap "
    "sejumlah artikel ilmiah, makalah ini berusaha menata kembali konsep tersebut secara "
    "runtut, mulai dari pemahaman dasar hingga implikasinya bagi praktik kepemimpinan.")
justify(
    "Penulis menyadari bahwa makalah ini masih jauh dari sempurna. Oleh karena itu, kritik "
    "dan saran yang membangun sangat penulis harapkan demi perbaikan pada masa mendatang. "
    "Ucapan terima kasih penulis sampaikan kepada dosen pengampu serta semua pihak yang "
    "telah memberikan dukungan selama penyusunan makalah ini. Semoga tulisan sederhana ini "
    "bermanfaat bagi pembaca.")
para("", space_after=12)
para("[ Kota ], [ Tanggal/Bulan ] 2026", align=WD_ALIGN_PARAGRAPH.RIGHT,
     space_after=24)
para("Penulis", align=WD_ALIGN_PARAGRAPH.RIGHT, space_after=0)
page_break()

# =========================================================
# DAFTAR ISI
# =========================================================
heading("DAFTAR ISI", space_before=0)


def toc_line(text, page):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    p.paragraph_format.space_after = Pt(2)
    tab = p.paragraph_format.tab_stops
    from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
    tab.add_tab_stop(Cm(13.0), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    r = p.add_run(text + "\t" + page)
    set_font(r)
    return p


toc_line("HALAMAN JUDUL", "i")
toc_line("KATA PENGANTAR", "ii")
toc_line("DAFTAR ISI", "iii")
toc_line("BAB I PENDAHULUAN", "1")
toc_line("     1.1  Latar Belakang", "1")
toc_line("     1.2  Rumusan Masalah", "2")
toc_line("     1.3  Tujuan Penulisan", "2")
toc_line("     1.4  Manfaat Penulisan", "3")
toc_line("BAB II PEMBAHASAN", "4")
toc_line("     2.1  Penghargaan dan Sanksi dalam Bingkai Perilaku Organisasi", "4")
toc_line("     2.2  Konsep Penghargaan (Reward)", "5")
toc_line("     2.3  Konsep Sanksi (Punishment)", "6")
toc_line("     2.4  Kinerja dan Faktor yang Memengaruhinya", "7")
toc_line("     2.5  Keterkaitan Penghargaan dan Sanksi dengan Kinerja", "8")
toc_line("     2.6  Peran Kepemimpinan dalam Penerapan Penghargaan dan Sanksi", "10")
toc_line("     2.7  Implikasi dalam Konteks Organisasi Pendidikan", "11")
toc_line("BAB III PENUTUP", "13")
toc_line("     3.1  Simpulan", "13")
toc_line("     3.2  Saran", "13")
toc_line("DAFTAR PUSTAKA", "14")
page_break()

# =========================================================
# BAB I PENDAHULUAN
# =========================================================
heading("BAB I", level=0, space_before=0, space_after=0)
heading("PENDAHULUAN", level=0, space_before=0, space_after=8)

heading("1.1  Latar Belakang")
justify(
    "Sumber daya manusia menempati posisi yang sangat menentukan dalam setiap organisasi. "
    "Secanggih apa pun teknologi dan selengkap apa pun sarana yang dimiliki, organisasi "
    "tetap membutuhkan orang-orang yang mau bekerja dengan sungguh-sungguh untuk "
    "menggerakkannya. Karena alasan inilah pengelolaan manusia tidak bisa diperlakukan "
    "sebagai urusan administratif semata, melainkan sebagai upaya berkelanjutan untuk "
    "menjaga agar setiap individu mampu memberikan kontribusi terbaiknya bagi pencapaian "
    "tujuan bersama (Widiati & Merdekawati, 2022).")
justify(
    "Salah satu persoalan klasik yang selalu muncul dalam pengelolaan manusia adalah "
    "bagaimana cara mendorong orang agar berperilaku produktif dan tetap berada dalam "
    "koridor aturan. Di sinilah dua instrumen yang akan dibahas dalam makalah ini menjadi "
    "relevan, yaitu penghargaan dan sanksi. Penghargaan diberikan untuk mengapresiasi "
    "prestasi dan mendorong perilaku positif agar berulang, sedangkan sanksi hadir sebagai "
    "konsekuensi atas pelanggaran sekaligus pengingat agar kesalahan yang sama tidak "
    "terulang. Keduanya bekerja seperti dua sisi dari mata uang yang sama, dan idealnya "
    "saling melengkapi dalam membentuk perilaku kerja (Lusiana et al., 2023).")
justify(
    "Persoalannya tidak sesederhana memberi hadiah bagi yang berprestasi dan hukuman bagi "
    "yang melanggar. Penerapan yang keliru, misalnya penghargaan yang tidak adil atau sanksi "
    "yang berlebihan, justru dapat memunculkan rasa tidak puas, menurunkan semangat, dan "
    "berujung pada melemahnya kinerja. Sebaliknya, sistem yang dirancang secara transparan "
    "dan proporsional cenderung menumbuhkan rasa percaya, kompetisi yang sehat, serta rasa "
    "memiliki terhadap organisasi (Octavia et al., 2025). Dengan kata lain, dampak "
    "penghargaan dan sanksi terhadap kinerja sangat bergantung pada bagaimana keduanya "
    "dirancang dan dijalankan.")
justify(
    "Sejumlah penelitian di Indonesia menunjukkan kecenderungan yang menarik untuk "
    "dicermati. Beberapa studi menemukan bahwa penghargaan dan sanksi secara bersama-sama "
    "berpengaruh signifikan terhadap kinerja karyawan, namun ketika diuji secara terpisah, "
    "pengaruh sanksi tidak selalu sekuat pengaruh penghargaan (Lusiana et al., 2023; Anita "
    "et al., 2025). Temuan yang tidak selalu seragam ini menegaskan bahwa hubungan antara "
    "penghargaan, sanksi, dan kinerja bukanlah hubungan yang sederhana, melainkan "
    "dipengaruhi oleh konteks organisasi serta cara pimpinan menjalankan kebijakan tersebut.")
justify(
    "Dalam konteks organisasi pendidikan, isu ini terasa semakin penting. Sekolah, "
    "perguruan tinggi, maupun lembaga pendidikan lain juga menggerakkan manusia, mulai dari "
    "guru, dosen, hingga tenaga kependidikan, yang kinerjanya menentukan mutu layanan "
    "pendidikan. Oleh sebab itu, pemahaman yang utuh mengenai penghargaan dan sanksi "
    "menjadi bekal yang berharga bagi calon pemimpin pendidikan. Atas dasar pemikiran "
    "tersebut, makalah ini disusun untuk mengkaji konsep penghargaan dan sanksi serta "
    "keterkaitannya dengan kinerja, dengan menempatkan peran kepemimpinan sebagai benang "
    "merah pembahasan.")
justify(
    "Sebagai mahasiswa Magister Manajemen Pendidikan, saya kerap mengamati bagaimana isu "
    "ini hidup dalam keseharian lembaga pendidikan yang saya kenal. Di sebuah sekolah, "
    "misalnya, saya melihat penghargaan diberikan kepada guru yang dinilai berprestasi "
    "melalui pengumuman pada saat upacara, pemberian piagam, hingga prioritas untuk "
    "mengikuti pelatihan atau pengembangan profesi. Bentuk apresiasi semacam ini tampak "
    "sederhana, namun cukup berpengaruh menumbuhkan semangat dan rasa dihargai di kalangan "
    "pendidik. Di sisi lain, sanksi juga diterapkan, umumnya berupa teguran lisan bagi guru "
    "yang sering terlambat atau lalai memenuhi kewajiban administratif seperti perangkat "
    "pembelajaran. Yang menarik untuk saya cermati, respons setiap guru terhadap kedua hal "
    "tersebut tidak selalu sama. Sebagian terdorong untuk memperbaiki diri, namun sebagian "
    "lain justru terlihat kurang termotivasi ketika merasa penghargaan diberikan tanpa "
    "kriteria yang jelas atau sanksi dijatuhkan secara kurang adil. Pengalaman mengamati "
    "dinamika inilah yang menumbuhkan ketertarikan saya untuk menelaah lebih jauh bagaimana "
    "penghargaan dan sanksi sebaiknya dikelola agar benar-benar berdampak positif terhadap "
    "kinerja.")

heading("1.2  Rumusan Masalah")
justify("Berdasarkan latar belakang di atas, masalah yang dibahas dalam makalah ini "
        "dirumuskan sebagai berikut.", first_line=1.25, space_after=4)
for i, t in enumerate([
    "Apa yang dimaksud dengan penghargaan dan sanksi dalam perspektif perilaku organisasi?",
    "Bagaimana bentuk, tujuan, dan jenis penghargaan serta sanksi dalam dunia kerja?",
    "Bagaimana keterkaitan penghargaan dan sanksi dengan kinerja anggota organisasi?",
    "Bagaimana peran kepemimpinan dalam menerapkan penghargaan dan sanksi secara efektif, "
    "termasuk dalam konteks organisasi pendidikan?",
], start=1):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    p.paragraph_format.left_indent = Cm(1.0)
    p.paragraph_format.first_line_indent = Cm(-0.6)
    p.paragraph_format.space_after = Pt(3)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r = p.add_run(f"{i}.  {t}")
    set_font(r)

heading("1.3  Tujuan Penulisan")
justify("Sejalan dengan rumusan masalah, makalah ini bertujuan untuk:", first_line=1.25,
        space_after=4)
for i, t in enumerate([
    "menjelaskan pengertian penghargaan dan sanksi dalam perspektif perilaku organisasi;",
    "menguraikan bentuk, tujuan, dan jenis penghargaan serta sanksi dalam dunia kerja;",
    "menganalisis keterkaitan penghargaan dan sanksi dengan kinerja anggota organisasi;",
    "menelaah peran kepemimpinan dalam menerapkan penghargaan dan sanksi, termasuk dalam "
    "lingkup organisasi pendidikan.",
], start=1):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    p.paragraph_format.left_indent = Cm(1.0)
    p.paragraph_format.first_line_indent = Cm(-0.6)
    p.paragraph_format.space_after = Pt(3)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r = p.add_run(f"{i}.  {t}")
    set_font(r)

heading("1.4  Manfaat Penulisan")
justify(
    "Secara teoretis, makalah ini diharapkan dapat memperkaya pemahaman mengenai penghargaan "
    "dan sanksi sebagai bagian dari kajian perilaku organisasi dan kepemimpinan. Secara "
    "praktis, tulisan ini dapat menjadi bahan refleksi bagi pengelola dan pemimpin "
    "organisasi, khususnya di bidang pendidikan, dalam merancang kebijakan penghargaan dan "
    "sanksi yang lebih adil dan berorientasi pada peningkatan kinerja. Bagi penulis sendiri, "
    "penyusunan makalah ini menjadi sarana untuk melatih kemampuan menelaah literatur secara "
    "kritis dan menuangkannya dalam bentuk karya tulis ilmiah.")
page_break()

# =========================================================
# BAB II PEMBAHASAN
# =========================================================
heading("BAB II", level=0, space_before=0, space_after=0)
heading("PEMBAHASAN", level=0, space_before=0, space_after=8)

heading("2.1  Penghargaan dan Sanksi dalam Bingkai Perilaku Organisasi")
justify(
    "Sebelum masuk pada pembahasan yang lebih khusus, ada baiknya kita menempatkan "
    "penghargaan dan sanksi pada kerangka yang lebih luas, yaitu perilaku organisasi. "
    "Perilaku organisasi pada dasarnya mempelajari bagaimana individu dan kelompok bersikap "
    "dan bertindak di dalam organisasi, serta faktor apa saja yang memengaruhinya. Salah "
    "satu pertanyaan mendasar dalam bidang ini adalah bagaimana organisasi dapat mengarahkan "
    "perilaku anggotanya agar selaras dengan tujuan bersama.")
justify(
    "Penghargaan dan sanksi merupakan dua mekanisme yang lazim digunakan untuk menjawab "
    "pertanyaan tersebut. Keduanya bekerja melalui prinsip yang sederhana namun kuat, yaitu "
    "perilaku yang memperoleh konsekuensi menyenangkan cenderung diulang, sedangkan perilaku "
    "yang berbuah konsekuensi tidak menyenangkan cenderung dihindari. Dalam praktik "
    "manajemen, prinsip ini diterjemahkan menjadi sistem penghargaan bagi mereka yang "
    "berprestasi dan sistem sanksi bagi mereka yang melanggar aturan (Putri, n.d.).")
justify(
    "Yang perlu digarisbawahi, penghargaan dan sanksi bukan sekadar alat untuk memberi "
    "imbalan atau hukuman. Keduanya juga menyampaikan pesan tentang nilai-nilai yang dianut "
    "organisasi. Ketika sebuah lembaga konsisten menghargai kejujuran dan kerja keras, "
    "anggota akan menangkap bahwa hal itulah yang dihargai dan diharapkan. Sebaliknya, "
    "ketika pelanggaran dibiarkan tanpa konsekuensi, lambat laun akan tumbuh anggapan bahwa "
    "aturan tidak perlu ditaati. Oleh karena itu, penerapan keduanya selalu memiliki dimensi "
    "psikologis dan dimensi keadilan yang tidak bisa diabaikan.")

heading("2.2  Konsep Penghargaan (Reward)")
justify(
    "Penghargaan dapat dipahami sebagai bentuk apresiasi yang diberikan organisasi kepada "
    "anggotanya atas kontribusi dan hasil kerja yang telah dicapai. Bentuknya dapat berupa "
    "sesuatu yang bersifat material maupun non-material, dan pada intinya bertujuan memotivasi "
    "anggota agar bekerja lebih baik serta berprestasi dalam mencapai tujuan organisasi "
    "(Lusiana et al., 2023). Dalam praktik sehari-hari, penghargaan sering dijadikan alat "
    "untuk menjaga dan meningkatkan motivasi, karena seseorang yang merasa kerja kerasnya "
    "dihargai cenderung terdorong untuk mengulangi, bahkan meningkatkan, prestasinya.")
justify(
    "Penghargaan tidak selalu identik dengan uang. Dalam banyak kasus, pengakuan, pujian "
    "yang tulus, kesempatan mengembangkan diri, atau promosi jabatan justru memiliki daya "
    "dorong yang besar. Octavia et al. (2025) mencatat bahwa penghargaan dapat berupa "
    "insentif finansial maupun non-finansial seperti pengakuan dan promosi, dan ketika "
    "diberikan secara objektif dan transparan, penghargaan tersebut mampu memperkuat "
    "kepercayaan antara manajemen dan anggota serta menumbuhkan rasa memiliki terhadap "
    "organisasi. Hal ini menunjukkan bahwa nilai sebuah penghargaan tidak hanya terletak "
    "pada besarnya, tetapi juga pada cara dan keadilan dalam pemberiannya.")
justify(
    "Dari sisi tujuan, sistem penghargaan umumnya diarahkan untuk menarik orang-orang "
    "berkualitas, mempertahankan mereka agar tetap bertahan dalam organisasi, sekaligus "
    "memotivasi agar terus menampilkan kinerja terbaik (Lusiana et al., 2023). Tujuan ini "
    "memperlihatkan bahwa penghargaan bukan biaya yang sia-sia, melainkan investasi untuk "
    "menjaga kualitas dan loyalitas sumber daya manusia. Secara umum, bentuk penghargaan "
    "dapat dikelompokkan sebagai berikut.")
bullet("Penghargaan finansial, misalnya gaji yang layak, bonus atas pencapaian target, "
       "insentif, dan tunjangan.")
bullet("Penghargaan non-finansial, misalnya pujian, pengakuan atas prestasi, piagam, "
       "kesempatan mengikuti pelatihan, serta promosi jabatan.")
justify(
    "Dari pengamatan saya di lingkungan pendidikan, kedua bentuk penghargaan tersebut sama-sama "
    "ada. Penghargaan finansial biasanya melekat pada tunjangan sertifikasi atau tunjangan "
    "kinerja, sedangkan penghargaan non-finansial muncul dalam bentuk pemilihan guru "
    "berprestasi, pemberian kesempatan mengikuti pelatihan, hingga kepercayaan untuk memegang "
    "tugas tambahan seperti menjadi wakil kepala sekolah. Menurut saya, untuk konteks "
    "pendidik, bentuk penghargaan non-finansial sering kali lebih berkesan. Alasannya, "
    "pekerjaan mendidik banyak bertumpu pada panggilan profesi, sehingga pengakuan atas "
    "dedikasi dan kesempatan untuk berkembang terasa lebih bermakna daripada sekadar nominal "
    "tambahan. Meski begitu, saya menyadari bahwa penghargaan finansial tetap penting sebagai "
    "bentuk penghargaan yang adil atas beban kerja yang dijalankan.")

heading("2.3  Konsep Sanksi (Punishment)")
justify(
    "Jika penghargaan berfungsi mendorong perilaku positif, sanksi atau hukuman bekerja "
    "untuk meredam perilaku yang menyimpang dari aturan. Sanksi dapat dipahami sebagai "
    "konsekuensi yang diberikan kepada anggota yang melanggar ketentuan, dengan tujuan "
    "menimbulkan efek jera dan mencegah pelanggaran yang sama terjadi kembali (Lusiana et "
    "al., 2023). Meskipun terdengar negatif, keberadaan sanksi sebenarnya penting untuk "
    "menjaga keteraturan, disiplin, dan rasa tanggung jawab dalam organisasi.")
justify(
    "Penting untuk dipahami bahwa sanksi yang baik bersifat korektif, bukan semata-mata "
    "menghukum. Octavia et al. (2025) menekankan bahwa hukuman seharusnya berfungsi sebagai "
    "sarana memperbaiki perilaku kerja yang menyimpang dan meningkatkan kedisiplinan, bukan "
    "sebagai alat untuk menekan atau menyakiti. Dengan sudut pandang ini, sanksi diberikan "
    "bukan untuk membalas kesalahan, melainkan untuk membantu anggota kembali pada jalur "
    "perilaku yang diharapkan organisasi.")
justify(
    "Berdasarkan waktu penerapannya, sanksi sering dibedakan menjadi dua jenis. Sanksi "
    "preventif merupakan tindakan yang ditempuh untuk mencegah terjadinya pelanggaran, "
    "misalnya melalui sosialisasi aturan dan peringatan dini. Sementara itu, sanksi represif "
    "diberikan setelah pelanggaran terjadi, dengan bentuk yang bertingkat mulai dari teguran, "
    "pemotongan tunjangan, penundaan kenaikan jabatan, hingga pada kasus yang berat berupa "
    "pemutusan hubungan kerja (Lusiana et al., 2023). Penerapan sanksi yang bertingkat "
    "seperti ini mencerminkan asas keadilan, yaitu berat ringannya konsekuensi disesuaikan "
    "dengan tingkat pelanggaran.")
justify(
    "Meski demikian, sanksi adalah instrumen yang perlu digunakan dengan hati-hati. Bila "
    "diterapkan secara berlebihan atau tidak adil, sanksi dapat menimbulkan rasa takut, "
    "menurunkan motivasi, dan merusak hubungan kerja. Karena itu, sanksi sebaiknya diberikan "
    "secara proporsional, konsisten, dan disertai penjelasan yang jelas agar anggota memahami "
    "kesalahan yang dilakukan dan tahu cara memperbaikinya.")

heading("2.4  Kinerja dan Faktor yang Memengaruhinya")
justify(
    "Kinerja merupakan muara dari pembahasan ini. Secara sederhana, kinerja dapat diartikan "
    "sebagai hasil kerja yang dicapai seseorang dalam melaksanakan tugas yang menjadi "
    "tanggung jawabnya. Kinerja bukan hanya soal seberapa banyak pekerjaan diselesaikan, "
    "tetapi juga mencakup kualitas hasil, ketepatan waktu, dan kesesuaiannya dengan standar "
    "yang ditetapkan organisasi (Lusiana et al., 2023).")
justify(
    "Tinggi rendahnya kinerja tidak berdiri sendiri. Ia dipengaruhi oleh banyak faktor, mulai "
    "dari kondisi kerja, aturan yang berlaku, kompetensi yang dimiliki, sampai sejauh mana "
    "kebutuhan dan keinginan anggota terpenuhi oleh organisasi (Lusiana et al., 2023). "
    "Ketika seseorang merasa diperlakukan adil dan kebutuhannya diperhatikan, ia cenderung "
    "menampilkan kinerja yang lebih baik. Sebaliknya, kinerja yang rendah sering menjadi "
    "tanda adanya persoalan yang lebih dalam, baik pada diri individu maupun pada sistem "
    "pengelolaan organisasi.")
justify(
    "Dalam kerangka inilah penghargaan dan sanksi menemukan perannya. Keduanya merupakan "
    "bagian dari upaya organisasi untuk memengaruhi faktor-faktor yang menentukan kinerja, "
    "khususnya motivasi dan disiplin. Dengan demikian, membahas penghargaan dan sanksi pada "
    "akhirnya tidak dapat dipisahkan dari pembahasan tentang bagaimana kinerja dibentuk dan "
    "ditingkatkan.")

heading("2.5  Keterkaitan Penghargaan dan Sanksi dengan Kinerja")
justify(
    "Bagian ini menjadi inti pembahasan, yaitu bagaimana sebenarnya penghargaan dan sanksi "
    "berhubungan dengan kinerja. Berbagai penelitian di Indonesia memberikan gambaran yang "
    "cukup konsisten sekaligus menyimpan nuansa yang menarik untuk dicermati.")
justify(
    "Sejumlah studi menemukan bahwa penghargaan dan sanksi, ketika diterapkan bersama-sama, "
    "berpengaruh positif dan signifikan terhadap kinerja. Widiati dan Merdekawati (2022) "
    "dalam penelitiannya pada UD. Langgan Wajar Karaban menyimpulkan bahwa penghargaan, "
    "hukuman, dan disiplin kerja secara bersama berpengaruh signifikan terhadap kinerja "
    "karyawan. Temuan serupa diperoleh Octavia et al. (2025) yang menegaskan bahwa semakin "
    "tepat dan konsisten penghargaan maupun hukuman yang diberikan, semakin meningkat pula "
    "kinerja karyawan. Hal ini memperkuat keyakinan bahwa kedua instrumen tersebut memang "
    "berperan nyata dalam membentuk perilaku kerja.")
justify(
    "Namun gambaran tersebut tidak sepenuhnya seragam ketika kedua variabel diuji secara "
    "terpisah. Lusiana et al. (2023) menemukan bahwa penghargaan secara parsial berpengaruh "
    "signifikan terhadap kinerja, sedangkan sanksi secara parsial tidak berpengaruh "
    "signifikan; baru ketika diuji secara bersama-sama, penghargaan dan sanksi menunjukkan "
    "pengaruh yang positif dan signifikan. Pola yang mirip ditemukan Anita et al. (2025), "
    "yang mencatat bahwa penghargaan berpengaruh positif dan signifikan terhadap kinerja, "
    "sementara hukuman justru menunjukkan pengaruh yang tidak signifikan terhadap kinerja "
    "karyawan pada objek yang diteliti.")
justify(
    "Perbedaan hasil ini sebaiknya tidak dipandang sebagai pertentangan, melainkan sebagai "
    "pengingat bahwa pengaruh penghargaan dan sanksi sangat bergantung pada konteks. "
    "Penghargaan tampak lebih konsisten berdampak positif karena sifatnya yang memotivasi "
    "secara langsung. Sanksi, sebaliknya, memiliki dampak yang lebih bergantung pada cara "
    "penerapannya. Jika dijalankan secara adil dan korektif, sanksi dapat menumbuhkan "
    "disiplin; namun jika dirasa tidak adil atau berlebihan, pengaruhnya terhadap kinerja "
    "bisa melemah, bahkan menjadi negatif.")
justify(
    "Dari rangkaian temuan tersebut dapat ditarik benang merah bahwa penghargaan dan sanksi "
    "bekerja paling baik ketika dipadukan secara seimbang. Penghargaan menjaga semangat dan "
    "motivasi, sementara sanksi menjaga aturan dan disiplin. Ketika keduanya berjalan "
    "beriringan dalam sistem yang adil dan transparan, organisasi memperoleh kombinasi yang "
    "mampu mendorong kinerja secara berkelanjutan (Octavia et al., 2025).")
justify(
    "Kecenderungan serupa juga terlihat pada kajian internasional. Zhu et al. (2023) dalam "
    "penelitiannya menemukan bahwa penghargaan yang bersifat kontingen, yakni yang dikaitkan "
    "secara jelas dengan perilaku tertentu, cenderung lebih mampu mendorong perilaku patuh "
    "dibandingkan hukuman. Hal itu terjadi karena penghargaan tersebut menumbuhkan sikap "
    "afektif yang positif, seperti meningkatnya harga diri dan menurunnya kecemasan. Temuan "
    "ini memperkuat gambaran dari penelitian di Indonesia bahwa penghargaan memiliki daya "
    "dorong yang lebih konsisten, sementara hukuman bekerja secara lebih bergantung pada "
    "konteks dan persepsi keadilan.")
justify(
    "Berdasarkan pengamatan saya sendiri, pola tersebut cukup masuk akal. Di lingkungan "
    "pendidikan, sanksi yang diterapkan umumnya tergolong ringan, misalnya teguran lisan, "
    "sehingga efek langsungnya terhadap kinerja tidak selalu terlihat besar. Selain itu, "
    "banyak pendidik bekerja karena dorongan dari dalam diri, bukan semata-mata karena takut "
    "dihukum. Saya juga memperhatikan bahwa ketika sebuah sanksi dirasa tidak adil atau "
    "diterapkan tanpa penjelasan yang memadai, dampaknya cenderung negatif, yaitu menurunnya "
    "semangat, bukan justru perbaikan. Karena itu, menurut saya kunci keberhasilan bukan "
    "terletak pada seberapa keras sanksi diberikan, melainkan pada seberapa adil dan jelas "
    "sanksi tersebut dijalankan.")

heading("2.6  Peran Kepemimpinan dalam Penerapan Penghargaan dan Sanksi")
justify(
    "Sebaik apa pun rancangan sistem penghargaan dan sanksi, keberhasilannya pada akhirnya "
    "ditentukan oleh orang yang menjalankannya, yaitu pemimpin. Pemimpinlah yang memutuskan "
    "siapa yang layak dihargai, kapan sanksi perlu dijatuhkan, dan bagaimana keduanya "
    "dikomunikasikan kepada anggota. Keputusan-keputusan ini menuntut kebijaksanaan, sebab "
    "menyangkut rasa keadilan yang sangat sensitif di mata anggota organisasi.")
justify(
    "Pemimpin yang efektif memahami bahwa keadilan dan konsistensi adalah kunci. Penghargaan "
    "yang diberikan berdasarkan kedekatan, bukan prestasi, akan kehilangan maknanya dan "
    "memicu kecemburuan. Demikian pula sanksi yang diterapkan secara pilih kasih akan "
    "menumbuhkan rasa tidak percaya. Karena itu, transparansi dalam menetapkan kriteria dan "
    "konsistensi dalam penerapan menjadi prasyarat agar penghargaan dan sanksi benar-benar "
    "mendukung kinerja, bukan justru merusaknya (Octavia et al., 2025).")
justify(
    "Selain adil, pemimpin juga dituntut peka membaca kebutuhan anggotanya. Sebagian orang "
    "lebih terdorong oleh penghargaan finansial, sebagian lain lebih menghargai pengakuan dan "
    "kesempatan berkembang. Pemimpin yang mampu mengenali perbedaan ini dapat meramu "
    "penghargaan dan sanksi secara lebih tepat sasaran. Dengan begitu, kepemimpinan tidak "
    "hanya berperan sebagai pelaksana kebijakan, tetapi juga sebagai penjaga keseimbangan "
    "antara penegakan aturan dan pemeliharaan semangat kerja.")

heading("2.7  Implikasi dalam Konteks Organisasi Pendidikan")
justify(
    "Pembahasan di atas sebagian besar bersumber dari penelitian di lingkungan perusahaan. "
    "Meski demikian, prinsip-prinsipnya relevan untuk diterapkan dalam organisasi pendidikan. "
    "Sekolah dan perguruan tinggi pada hakikatnya juga organisasi yang menggerakkan manusia, "
    "yaitu guru, dosen, dan tenaga kependidikan, yang kinerjanya berdampak langsung pada mutu "
    "layanan pendidikan.")
justify(
    "Dalam konteks ini, penghargaan dapat diwujudkan dalam beragam bentuk, mulai dari "
    "pengakuan atas guru berprestasi, kesempatan mengikuti pengembangan profesi, hingga "
    "pemberian tunjangan kinerja. Sanksi pun memiliki ruang penerapan, misalnya terhadap "
    "pelanggaran disiplin kehadiran atau kelalaian dalam menjalankan tugas. Sama seperti "
    "temuan pada organisasi bisnis, efektivitas penerapannya di lembaga pendidikan akan "
    "sangat bergantung pada keadilan, konsistensi, dan kepemimpinan kepala sekolah atau "
    "pimpinan lembaga.")
justify(
    "Hal yang perlu menjadi catatan adalah karakter khas organisasi pendidikan. Pekerjaan "
    "mendidik banyak bertumpu pada motivasi internal dan panggilan profesi, sehingga "
    "penghargaan yang bersifat pengakuan dan pengembangan diri sering kali lebih bermakna "
    "daripada sekadar imbalan materi. Sanksi pun sebaiknya tetap dijaga agar bersifat "
    "korektif dan mendidik, sejalan dengan nilai-nilai yang diemban dunia pendidikan itu "
    "sendiri.")
justify(
    "Berdasarkan apa yang saya amati, sekolah pada umumnya sudah memiliki bentuk penghargaan "
    "dan sanksi yang cukup beragam. Penghargaan tampak pada pemilihan guru atau tenaga "
    "kependidikan berprestasi, baik di tingkat sekolah maupun kabupaten, serta pemberian "
    "kesempatan untuk melanjutkan studi atau mengikuti kegiatan pengembangan profesi. "
    "Sementara itu, sanksi biasanya mengikuti aturan disiplin pegawai yang bersifat "
    "bertingkat, dimulai dari teguran lisan, teguran tertulis, hingga konsekuensi yang lebih "
    "berat untuk pelanggaran serius. Sebagai seseorang yang sedang mendalami manajemen "
    "pendidikan, saya berpandangan bahwa penghargaan yang paling sesuai bagi pendidik adalah "
    "yang menyentuh sisi profesional, misalnya pengakuan atas inovasi pembelajaran dan "
    "dukungan untuk terus belajar. Penghargaan semacam ini tidak hanya meningkatkan motivasi "
    "individu, tetapi juga berdampak langsung pada mutu pembelajaran yang diterima peserta "
    "didik.")
page_break()

# =========================================================
# BAB III PENUTUP
# =========================================================
heading("BAB III", level=0, space_before=0, space_after=0)
heading("PENUTUP", level=0, space_before=0, space_after=8)

heading("3.1  Simpulan")
justify(
    "Berdasarkan pembahasan yang telah diuraikan, dapat ditarik beberapa simpulan. Pertama, "
    "penghargaan dan sanksi merupakan dua instrumen dalam perilaku organisasi yang digunakan "
    "untuk mengarahkan perilaku anggota agar selaras dengan tujuan organisasi. Penghargaan "
    "berfungsi mendorong perilaku positif, sedangkan sanksi berfungsi menjaga aturan dan "
    "disiplin.")
justify(
    "Kedua, penghargaan dapat berbentuk finansial maupun non-finansial dan bertujuan menarik, "
    "mempertahankan, serta memotivasi anggota berkualitas. Sanksi sebaiknya bersifat korektif "
    "dan diterapkan secara bertingkat sesuai berat ringannya pelanggaran, bukan sekadar alat "
    "untuk menghukum.")
justify(
    "Ketiga, berbagai penelitian menunjukkan bahwa penghargaan dan sanksi secara bersama-sama "
    "berpengaruh positif terhadap kinerja, meskipun pengaruh sanksi secara terpisah tidak "
    "selalu signifikan. Hal ini menegaskan bahwa dampak keduanya sangat bergantung pada "
    "konteks serta cara penerapannya. Keempat, kepemimpinan memegang peran sentral, sebab "
    "keadilan, konsistensi, dan kepekaan pemimpin menentukan apakah penghargaan dan sanksi "
    "akan mendukung atau justru menghambat kinerja, termasuk dalam organisasi pendidikan.")

heading("3.2  Saran")
justify("Berdasarkan simpulan tersebut, beberapa saran yang dapat diajukan adalah sebagai "
        "berikut.", first_line=1.25, space_after=4)
for i, t in enumerate([
    "Organisasi sebaiknya merancang sistem penghargaan dan sanksi secara seimbang, adil, dan "
    "transparan agar keduanya benar-benar mendorong kinerja.",
    "Penghargaan tidak perlu selalu berbentuk materi; pengakuan dan kesempatan pengembangan "
    "diri dapat menjadi pilihan yang bermakna, terutama bagi tenaga pendidik.",
    "Sanksi hendaknya diterapkan secara proporsional dan korektif, disertai komunikasi yang "
    "jelas agar tidak menimbulkan rasa tidak adil.",
    "Pemimpin organisasi, termasuk pimpinan lembaga pendidikan, perlu konsisten dan peka "
    "terhadap kebutuhan anggota dalam menjalankan kebijakan penghargaan dan sanksi.",
], start=1):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    p.paragraph_format.left_indent = Cm(1.0)
    p.paragraph_format.first_line_indent = Cm(-0.6)
    p.paragraph_format.space_after = Pt(3)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r = p.add_run(f"{i}.  {t}")
    set_font(r)
page_break()

# =========================================================
# DAFTAR PUSTAKA
# =========================================================
heading("DAFTAR PUSTAKA", level=0, space_before=0, space_after=10)


def ref(text):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.left_indent = Cm(1.27)
    p.paragraph_format.first_line_indent = Cm(-1.27)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r = p.add_run(text)
    set_font(r)
    return p


ref("Anita, Chandrayanti, T., & Yuliastanty, S. (2025). Pengaruh disiplin kerja, "
    "penghargaan (reward) dan hukuman (punishment) terhadap kinerja karyawan Beauty "
    "Licious. Ekasakti Matua Jurnal Manajemen, 3(2), 123\u2013135. "
    "https://doi.org/10.31933/emjm.v3i2.1257")
ref("Lusiana, S., Sufri, M., Modding, B., Basalamah, M. S. A., & Kadir, D. (2023). "
    "Pengaruh penghargaan dan sanksi terhadap kinerja karyawan. Center of Economic Student "
    "Journal, 6(2), 184\u2013198. https://doi.org/10.56750/csej.v6i2.582")
ref("Octavia, L. A., Nersiwad, & Kasnowo. (2025). Pengaruh penghargaan, hukuman, dan "
    "lingkungan kerja terhadap kinerja kerja (Studi pada UD Anugrah, Brangkal Sooko "
    "Mojokerto). Jurnal Manajemen, Bisnis dan Kewirausahaan (JUMBIKU), 5(2), 511\u2013526. "
    "https://doi.org/10.55606/jumbiku.v5i2.5699")
ref("Putri, M. N. (n.d.). Pengaruh penghargaan dan hukuman terhadap motivasi kerja di "
    "organisasi publik [Naskah tidak dipublikasikan]. Universitas Diponegoro.")
ref("Riansyah, R. O. (2021). Pengaruh reward dan punishment terhadap kinerja karyawan pada "
    "PT. Sabda Maju Bersama [Skripsi, Universitas Islam Riau].")
ref("Widiati, E., & Merdekawati, A. R. (2022). Pengaruh penghargaan, hukuman, dan disiplin "
    "kerja terhadap kinerja karyawan UD. Langgan Wajar Karaban. Jurnal Akuntansi & "
    "Manajemen (JAM), 33(2), 108\u2013120.")
ref("Zhu, N., Liu, Y., Zhang, J., & Wang, N. (2023). Contingent reward versus punishment and "
    "compliance behavior: The mediating role of affective attitude and the moderating role of "
    "operational capabilities of artificial intelligence. Humanities and Social Sciences "
    "Communications, 10(1), Artikel 590. https://doi.org/10.1057/s41599-023-02090-2")

# =========================================================
doc.save("Makalah_Penghargaan_dan_Sanksi_dalam_Pekerjaan_dan_Kinerja.docx")
print("OK - dokumen tersimpan")
