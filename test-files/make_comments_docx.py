"""Writes comments.docx: a small letter with Word comments, as a template might carry them.

Comment 0 spans one phrase, comment 1 spans two paragraphs, comment 2 is a reply to comment 0
(commentsExtended.xml, w15:paraIdParent) and comment 1 is marked resolved (w15:done).
Run: python3 make_comments_docx.py   (no dependencies)
"""
import zipfile
from pathlib import Path

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'
W15 = 'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"'
R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
MC = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14 w15"'

def run(text):
    return f'<w:r><w:t xml:space="preserve">{text}</w:t></w:r>'

def ref(i):
    return f'<w:r><w:commentReference w:id="{i}"/></w:r>'

document = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document {W} {R} {W14} {MC}><w:body>
<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>SURAT PERMOHONAN PEMINJAMAN RUANGAN</w:t></w:r></w:p>
<w:p>{run("Nomor: ")}<w:commentRangeStart w:id="0"/><w:commentRangeStart w:id="2"/>{run("[isi nomor surat]")}<w:commentRangeEnd w:id="0"/>{ref(0)}<w:commentRangeEnd w:id="2"/>{ref(2)}</w:p>
<w:p>{run("Kepada Yth. Kepala Bagian Sarana dan Prasarana")}</w:p>
<w:p><w:commentRangeStart w:id="1"/>{run("Dengan hormat, kami mengajukan permohonan peminjaman ruangan untuk kegiatan [nama kegiatan].")}</w:p>
<w:p>{run("Kegiatan dilaksanakan pada [tanggal] di [gedung].")}<w:commentRangeEnd w:id="1"/>{ref(1)}</w:p>
<w:p>{run("Paragraf ini tanpa komentar dan bisa diedit.")}</w:p>
<w:p>{run("Hormat kami,")}</w:p>
<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>
</w:body></w:document>'''

def comment(i, author, initials, text, para_id):
    return (f'<w:comment w:id="{i}" w:author="{author}" w:date="2026-12-01T09:00:00Z" w:initials="{initials}">'
            f'<w:p w14:paraId="{para_id}" w14:textId="77777777"><w:r><w:annotationRef/></w:r>{run(text)}</w:p></w:comment>')

comments = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments {W} {W14} {MC}>
{comment(0, "SAK BEM", "SB", "Nomor diisi oleh SAK, jangan diubah pengaju.", "10000001")}
{comment(1, "SAK BEM", "SB", "Sesuaikan nama kegiatan, tanggal, dan gedung.", "10000002")}
{comment(2, "Sekjen", "SJ", "Setuju, biarkan kosong.", "10000003")}
</w:comments>'''

extended = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w15:commentsEx {W15} {MC}>
<w15:commentEx w15:paraId="10000001" w15:done="0"/>
<w15:commentEx w15:paraId="10000002" w15:done="1"/>
<w15:commentEx w15:paraId="10000003" w15:paraIdParent="10000001" w15:done="0"/>
</w15:commentsEx>'''

content_types = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>
<Override PartName="/word/commentsExtended.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"/>
</Types>'''

root_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>'''

doc_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>
<Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/>
</Relationships>'''

out = Path(__file__).with_name('comments.docx')
with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
    z.writestr('[Content_Types].xml', content_types)
    z.writestr('_rels/.rels', root_rels)
    z.writestr('word/document.xml', document)
    z.writestr('word/_rels/document.xml.rels', doc_rels)
    z.writestr('word/comments.xml', comments)
    z.writestr('word/commentsExtended.xml', extended)
print(out)
