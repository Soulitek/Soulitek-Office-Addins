"""Creates ten-comments.docx, a longer Hebrew proposal with 10 comments. All names are made up.

Run: python tests/fixtures/make_ten_comments.py
"""
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

TARGET = Path(__file__).parent / 'ten-comments.docx'
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'
W15 = 'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
OOX = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PACKAGE = 'http://schemas.openxmlformats.org/package/2006'

DANA, YOSSI = ('דנה כהן', 'דכ'), ('יוסי לוי', 'יל')
comments = []


def run(text):
    return f'<w:r><w:rPr><w:rtl/></w:rPr><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def note(text, who, *lines, done=False):
    """Text of the document with a comment on it. More than one line makes a comment with several paragraphs."""
    cid = len(comments)
    comments.append((who, lines, done))
    return (f'<w:commentRangeStart w:id="{cid}"/>{run(text)}<w:commentRangeEnd w:id="{cid}"/>'
            f'<w:r><w:commentReference w:id="{cid}"/></w:r>')


def para(*pieces, style=None):
    style = f'<w:pStyle w:val="{style}"/>' if style else ''
    body = ''.join(p if p.startswith('<w:') else run(p) for p in pieces)
    return f'<w:p><w:pPr>{style}<w:bidi/></w:pPr>{body}</w:p>'


def heading(*pieces):
    return para(*pieces, style='Heading1')


def table(*rows):
    borders = ''.join(f'<w:{side} w:val="single" w:sz="4" w:color="999999"/>'
                      for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'))
    out = f'<w:tbl><w:tblPr><w:bidiVisual/><w:tblW w:w="9000" w:type="dxa"/><w:tblBorders>{borders}</w:tblBorders></w:tblPr>'
    out += '<w:tblGrid>' + '<w:gridCol w:w="3000"/>' * 3 + '</w:tblGrid>'
    for row in rows:
        cells = ''.join(f'<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>{para(cell)}</w:tc>' for cell in row)
        out += f'<w:tr>{cells}</w:tr>'
    return out + '</w:tbl>'


body = [
    para('הצעה לשירותי מחשוב', style='Title'),
    para('לכבוד: חברת הדוגמה בע"מ'),
    para('תאריך: ', note('5 בינואר 2026', DANA, 'לעדכן לתאריך של היום לפני ששולחים')),

    heading('1. רקע'),
    para('חברת הדוגמה מעסיקה 25 עובדים בשני משרדים, בתל אביב ובחיפה. ',
         note('העובדים נתקלים בתקלות מחשב כמעט בכל שבוע', YOSSI, 'קצת חריף. אולי "מדי פעם"?'),
         ', ואין היום גורם אחד שאחראי על הטיפול בהן. התוצאה היא זמן עבודה שהולך לאיבוד ותחושה שאף אחד לא רואה את התמונה המלאה.'),
    para('בפגישה שקיימנו סיכמנו שהמטרה הראשונה היא יציבות: שכל עובד יוכל להתחיל את היום בלי לחכות לתיקון. '
         'המטרה השנייה היא אבטחה בסיסית וגיבוי מסודר, כדי שתקלה או טעות אנוש לא יעצרו את העסק.'),

    heading('2. מה כולל השירות'),
    para('מוקד תמיכה לעובדים בטלפון ובמייל, ',
         note('בימים א-ה בין 8:00 ל-18:00', DANA, 'הלקוח ביקש גם יום שישי. לבדוק מה סיכמנו'),
         '. כל פנייה מקבלת מספר, והעובד יכול לראות מה מצב הטיפול בה.'),
    para('ניהול מרוכז של כל המחשבים: עדכוני מערכת, התקנת תוכנות והסרה של תוכנות שאין בהן צורך. '
         'רוב העבודה נעשית מרחוק ובלי להפריע לעובדים.'),
    para('גיבוי יומי של הקבצים והמיילים. ',
         note('פעם ברבעון נבצע שחזור לדוגמה', YOSSI, 'מעולה, זה מה שמבדיל אותנו. להשאיר', done=True),
         ' ונשלח לכם סיכום קצר עם התוצאה.'),
    para('ביקור במשרד פעם בחודש, לפי תיאום מראש. בביקור נעבור על הציוד, נטפל בבעיות שהצטברו ונענה על שאלות של העובדים.'),

    heading('3. מה לא כלול'),
    para('רכישת ציוד ורישיונות תוכנה אינה כלולה במחיר החודשי. לפני כל רכישה נשלח הצעה נפרדת, ולא נזמין דבר בלי אישור בכתב.'),
    para(note('עבודות תשתית, כמו פריסת כבלים והקמת ארון תקשורת, יתומחרו בנפרד.', DANA,
              'צריך לנסח את זה ברור יותר.',
              'בפעם הקודמת הלקוח הבין שזה כלול, והיה ויכוח על החשבון.')),

    heading('4. ', note('לוח זמנים', YOSSI, 'לוודא שיש לנו מספיק אנשים בפברואר')),
    para('שבוע ראשון: מיפוי של המחשבים, המשתמשים והתוכנות בשני המשרדים.'),
    para('שבוע שני: התקנת כלי הניהול והגיבוי, והדרכה קצרה לעובדים על פתיחת פנייה.'),
    para('שבוע שלישי: טיפול בתקלות הפתוחות לפי סדר דחיפות, וישיבת סיכום עם ההנהלה.'),

    heading('5. מחיר'),
    para('המחירים אינם כוללים מע"מ.'),
    table(('שירות', 'כמות', 'מחיר חודשי'),
          ('תמיכה וניהול מחשבים', '25 עובדים', note('3,750 ש"ח', DANA, 'המחיר הזה לפני ההנחה או אחריה?')),
          ('גיבוי קבצים ומיילים', '25 עובדים', '500 ש"ח'),
          ('ביקור חודשי', 'ביקור אחד', 'כלול')),
    para('התשלום יתבצע אחת לחודש, ', note('שוטף + 30', YOSSI, 'מול הלקוח הזה עדיף שוטף בלבד. הם מאחרים בתשלום'), '.'),

    heading('6. תנאים'),
    para(note('ההתקשרות היא לשנה.', YOSSI, 'לשאול את עורכת הדין אם צריך סעיף על הארכה אוטומטית'), ' כל צד יכול לסיים אותה בהודעה של 30 יום מראש, בכתב. '
         'בסיום נעביר לכם את כל הסיסמאות, הרישיונות והתיעוד שברשותנו.'),
    para('אנחנו מתחייבים לשמור על סודיות המידע שנחשף אליו במהלך העבודה, גם אחרי סיום ההתקשרות.'),
    para('ההצעה בתוקף ל-14 יום. ', note('נשמח לענות על כל שאלה.', DANA, 'להוסיף כאן טלפון ישיר'), ' תודה על האמון.'),
    para('בברכה,'),
    para('ישראל ישראלי'),
]
assert len(comments) == 10


def comment_xml(cid, who, lines):
    paragraphs = ''.join(
        f'<w:p w14:paraId="{cid * 16 + i + 1:08X}"><w:pPr><w:bidi/></w:pPr>{run(line)}</w:p>' for i, line in enumerate(lines))
    return f'<w:comment w:id="{cid}" w:author="{who[0]}" w:date="2026-01-05T09:{cid:02}:00Z" w:initials="{who[1]}">{paragraphs}</w:comment>'


def style(kind, name, size, extra=''):
    return (f'<w:style w:type="paragraph" w:styleId="{kind}"><w:name w:val="{name}"/><w:basedOn w:val="Normal"/>'
            f'<w:pPr><w:keepNext/><w:spacing w:before="280" w:after="120"/>{extra}</w:pPr>'
            f'<w:rPr><w:b/><w:bCs/><w:color w:val="1F3864"/><w:sz w:val="{size}"/><w:szCs w:val="{size}"/></w:rPr></w:style>')


files = {
    '[Content_Types].xml': f'<Types xmlns="{PACKAGE}/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        + ''.join(f'<Override PartName="/word/{part}.xml" ContentType="{OOX}.{kind}+xml"/>' for part, kind in (
            ('document', 'document.main'), ('styles', 'styles'), ('settings', 'settings'),
            ('comments', 'comments'), ('commentsExtended', 'commentsExtended'))) + '</Types>',
    '_rels/.rels': f'<Relationships xmlns="{PACKAGE}/relationships">'
        f'<Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>',
    'word/_rels/document.xml.rels': f'<Relationships xmlns="{PACKAGE}/relationships">'
        f'<Relationship Id="rId1" Type="{REL}/styles" Target="styles.xml"/>'
        f'<Relationship Id="rId2" Type="{REL}/settings" Target="settings.xml"/>'
        f'<Relationship Id="rId3" Type="{REL}/comments" Target="comments.xml"/>'
        '<Relationship Id="rId4" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended"'
        ' Target="commentsExtended.xml"/></Relationships>',
    'word/document.xml': f'<w:document {W}><w:body>{"".join(body)}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>'
        '<w:bidi/></w:sectPr></w:body></w:document>',
    'word/styles.xml': f'<w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr>'
        '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="24"/><w:szCs w:val="24"/>'
        '<w:lang w:val="en-US" w:bidi="he-IL"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>'
        '<w:spacing w:after="160" w:line="320" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
        + style('Title', 'Title', 44) + style('Heading1', 'heading 1', 30, '<w:outlineLvl w:val="0"/>') + '</w:styles>',
    'word/settings.xml': f'<w:settings {W}><w:compat><w:compatSetting w:name="compatibilityMode"'
        ' w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>',
    'word/comments.xml': f'<w:comments {W} {W14}>'
        + ''.join(comment_xml(i, who, lines) for i, (who, lines, _) in enumerate(comments)) + '</w:comments>',
    'word/commentsExtended.xml': f'<w15:commentsEx {W15}>' + ''.join(
        f'<w15:commentEx w15:paraId="{i * 16 + len(lines):08X}" w15:done="{int(done)}"/>'
        for i, (_, lines, done) in enumerate(comments)) + '</w15:commentsEx>',
}

with zipfile.ZipFile(TARGET, 'w', zipfile.ZIP_DEFLATED) as package:
    for name, content in files.items():
        package.writestr(name, HEAD + content)
print(f'{TARGET.name}: {len(comments)} comments, {TARGET.stat().st_size} bytes')
