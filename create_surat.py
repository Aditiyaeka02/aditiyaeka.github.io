from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

def add_header_logo(doc):
    """Add header with logo placeholder"""
    section = doc.sections[0]
    header = section.header
    header_para = header.paragraphs[0]
    header_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # Add company name as text (logo placeholder)
    run = header_para.add_run("ROMINDO PRIMAVETCOM")
    run.font.size = Pt(16)
    run.font.bold = True
    run.font.color.rgb = RGBColor(204, 102, 0)

def create_surat_keterangan():
    # Create document
    doc = Document()
    
    # Set margins
    sections = doc.sections
    for section in sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1.25)
        section.right_margin = Inches(1.25)
    
    # Add header with logo
    add_header_logo(doc)
    
    # Title
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_run = title.add_run("SURAT KETERANGAN PENGALAMAN KERJA")
    title_run.font.size = Pt(14)
    title_run.font.bold = True
    title_run.font.underline = True
    
    # Document number
    doc_num = doc.add_paragraph()
    doc_num.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc_num_run = doc_num.add_run("No. PLA.098/08/2025/EXT")
    doc_num_run.font.size = Pt(11)
    
    # Add spacing
    doc.add_paragraph()
    
    # Opening statement
    opening = doc.add_paragraph("Yang bertanda tangan di bawah ini :")
    opening.paragraph_format.space_after = Pt(6)
    
    # First person details
    p1 = doc.add_paragraph()
    p1.add_run("Nama\t\t: Drh. Setiadjit Djoko Santosa")
    
    p2 = doc.add_paragraph()
    p2.add_run("Jabatan\t\t: Plant Manager")
    
    p3 = doc.add_paragraph()
    p3.add_run("Alamat\t\t: PT. Romindo Primavetcom")
    
    p4 = doc.add_paragraph()
    p4.add_run("\t\t  Jababeka I, Jl. Jababeka III Blok C No. 18R, Pasir Gombong")
    
    p5 = doc.add_paragraph()
    p5.add_run("\t\t  Kec. Cikarang Utara. Bekasi, Jawa Barat.")
    p5.paragraph_format.space_after = Pt(12)
    
    # Statement
    statement = doc.add_paragraph("Menerangkan bahwa :")
    statement.paragraph_format.space_after = Pt(6)
    
    # Second person details
    p6 = doc.add_paragraph()
    p6.add_run("Nama\t\t: Dede Kurniawan")
    
    p7 = doc.add_paragraph()
    p7.add_run("Jabatan\t\t: Petugas Tehnik")
    
    p8 = doc.add_paragraph()
    p8.add_run("Alamat\t\t: Perumahan Citra Karawang Megah Blok A 12 no.14 RT. 018/008")
    
    p9 = doc.add_paragraph()
    p9.add_run("\t\t  Desa Lemah Mulya Kec. Majalaya Kab. Karawang")
    p9.paragraph_format.space_after = Pt(12)
    
    # Work period
    work_period = doc.add_paragraph()
    work_period.add_run("Telah bekerja pada perusahaan kami PT. Romindo Primavetcom, terhitung mulai tanggal 10 Agustus 2007 sampai dengan tanggal 26 Agustus 2025.")
    work_period.paragraph_format.space_after = Pt(12)
    
    # Closing statement
    closing = doc.add_paragraph()
    closing.add_run("Demikian Surat Keterangan Pengalaman Kerja ini kami buat dan untuk dapat dipergunakan sebagaimana mestinya.")
    closing.paragraph_format.space_after = Pt(12)
    
    # Date and place
    date_place = doc.add_paragraph()
    date_place.add_run("Cikarang, 27 Agustus 2025")
    date_place.paragraph_format.space_after = Pt(48)
    
    # Signature section
    signature = doc.add_paragraph()
    signature_run = signature.add_run("Drh. Setiadjit DS")
    signature_run.font.bold = True
    signature_run.font.underline = True
    
    position = doc.add_paragraph()
    position.add_run("Plant Manager")
    position.paragraph_format.space_after = Pt(24)
    
    # Add footer with office addresses
    section = doc.sections[0]
    footer = section.footer
    footer_para = footer.paragraphs[0]
    footer_para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    
    footer_run = footer_para.add_run(
        "HEAD OFFICE : Jl. Dr. Saharjo No. 264, Jakarta 12870, Indonesia, Telp. (62-21) 8300500, Fax. (62-21) 8298678, 8280878\n"
        "BRANCHES      : Jakarta - Bandung - Semarang - Surabaya - Medan - Padang - Payakumbuh - Palembang - Lampung\n"
        "                      Pontianak - Banjarmasin - Balikpapan - Makassar - Manado"
    )
    footer_run.font.size = Pt(7)
    
    # Save document
    doc.save('/vercel/sandbox/Surat_Keterangan_Pengalaman_Kerja.docx')
    print("✓ Dokumen Word berhasil dibuat: Surat_Keterangan_Pengalaman_Kerja.docx")

if __name__ == "__main__":
    create_surat_keterangan()
