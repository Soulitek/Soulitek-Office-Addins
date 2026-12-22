"""Creates dirty.docx and clean.docx for the manual Word test. Run: python tests/fixtures/make.py"""
import zipfile
from pathlib import Path

HERE = Path(__file__).parent
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'
W15 = 'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"'
R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
OOX = "application/vnd.openxmlformats-officedocument.wordprocessingml"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WHO = 'w:author="דנה כהן" w:date="2026-01-05T09:00:00Z"'


def run(text, props=""):
    return f'<w:r><w:rPr>{props}<w:rtl/></w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>'


def para(*parts):
    return f'<w:p><w:pPr><w:bidi/></w:pPr>{"".join(parts)}</w:p>'


def commented(cid, text):
    return (f'<w:commentRangeStart w:id="{cid}"/>{run(text)}<w:commentRangeEnd w:id="{cid}"/>'
            f'<w:r><w:commentReference w:id="{cid}"/></w:r>')


def comment(cid, para_id, text):
    return (f'<w:comment w:id="{cid}" {WHO} w:initials="דכ">'
            f'<w:p w14:paraId="{para_id}"><w:pPr><w:bidi/></w:pPr>{run(text)}</w:p></w:comment>')


def build(name, body, author, dirty):
    types = [("word/document.xml", f"{OOX}.document.main+xml"),
             ("docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml")]
    rels, files, sect = [], {}, ""
    if dirty:
        types += [("word/comments.xml", f"{OOX}.comments+xml"),
                  ("word/commentsExtended.xml", f"{OOX}.commentsExtended+xml"),
                  ("word/header1.xml", f"{OOX}.header+xml")]
        rels = [("rId1", f"{REL}/comments", "comments.xml"),
                ("rId2", "http://schemas.microsoft.com/office/2011/relationships/commentsExtended",
                 "commentsExtended.xml"),
                ("rId3", f"{REL}/header", "header1.xml")]
        files["word/comments.xml"] = (
            f'<w:comments {W} {W14}>{comment(0, "00000001", "לבדוק מול דנה לפני שליחה")}'
            f'{comment(1, "00000002", "טופל")}</w:comments>')
        files["word/commentsExtended.xml"] = (
            f'<w15:commentsEx {W15}><w15:commentEx w15:paraId="00000001" w15:done="0"/>'
            f'<w15:commentEx w15:paraId="00000002" w15:done="1"/></w15:commentsEx>')
        files["word/header1.xml"] = f'<w:hdr {W}>{para(run("הצעת מחיר מספר XXX"))}</w:hdr>'
        sect = '<w:headerReference w:type="default" r:id="rId3"/>'
    files["word/document.xml"] = (
        f'<w:document {W} {R}><w:body>{body}<w:sectPr>{sect}<w:pgSz w:w="11906" w:h="16838"/>'
        f'<w:bidi/></w:sectPr></w:body></w:document>')
    files["docProps/core.xml"] = (
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"'
        ' xmlns:dc="http://purl.org/dc/elements/1.1/">'
        f'<dc:creator>{author}</dc:creator><cp:lastModifiedBy>{author}</cp:lastModifiedBy></cp:coreProperties>')
    relns = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"'
    files["word/_rels/document.xml.rels"] = f'<Relationships {relns}>' + "".join(
        f'<Relationship Id="{i}" Type="{t}" Target="{x}"/>' for i, t, x in rels) + "</Relationships>"
    files["_rels/.rels"] = (
        f'<Relationships {relns}><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/'
        'core-properties" Target="docProps/core.xml"/></Relationships>')
    files["[Content_Types].xml"] = (
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        + "".join(f'<Override PartName="/{p}" ContentType="{t}"/>' for p, t in types) + "</Types>")
    with zipfile.ZipFile(HERE / name, "w", zipfile.ZIP_DEFLATED) as z:
        for path in sorted(files, key=lambda p: p != "[Content_Types].xml"):
            z.writestr(zipfile.ZipInfo(path, (2026, 1, 5, 9, 0, 0)), HEAD + files[path])


build("dirty.docx", "".join([
    para(run("לכבוד [שם הלקוח]")),
    para(commented(0, "המחיר כולל התקנה.")),
    para(commented(1, "התמיכה ניתנת בימים א-ה.")),
    para(run("התשלום "), f'<w:ins w:id="10" {WHO}>{run("עד 30 יום")}</w:ins>',
         f'<w:del w:id="11" {WHO}><w:r><w:rPr><w:rtl/></w:rPr><w:delText>חינם</w:delText></w:r></w:del>'),
    para(run("סעיף חשוב", f'<w:b/><w:bCs/>').replace(
        "<w:rtl/>", f'<w:rtl/><w:rPrChange w:id="12" {WHO}><w:rPr><w:rtl/></w:rPr></w:rPrChange>')),
    para(run("ראו מקור [1] לפרטים נוספים.")),
    para(run("חתימה: ____________")),
]), "ישראל ישראלי", dirty=True)
build("clean.docx", para(run("שלום, זה מסמך נקי.")), "", dirty=False)
