"""Build the Word letter template from Tony's sample letter by swapping the
job-specific text for {{PLACEHOLDERS}}. Everything else (letterhead, footer,
styles, T&Cs) is kept byte-for-byte."""
import sys, zipfile, shutil, copy, re
from lxml import etree

SRC, OUT_DOTX, OUT_DOCX = sys.argv[1], sys.argv[2], sys.argv[3]
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
NS = {'w': W}
q = lambda t: '{%s}%s' % (W, t)

z = zipfile.ZipFile(SRC)
root = etree.fromstring(z.read('word/document.xml'))
body = root.find('w:body', NS)

def texts(p):
    return [t for t in p.iter(q('t'))]

def ptext(p):
    return ''.join(t.text or '' for t in texts(p))

def replace_in(p, old, new):
    ts = texts(p)
    full = ''.join(t.text or '' for t in ts)
    i = full.find(old)
    assert i >= 0, (old, full)
    j = i + len(old)
    pos = 0
    first = True
    for t in ts:
        s = t.text or ''
        a, b = pos, pos + len(s)
        pos = b
        if b <= i or a >= j:
            continue
        lo, hi = max(i, a) - a, min(j, b) - a
        if first:
            t.text = s[:lo] + new + s[hi:]
            first = False
        else:
            t.text = s[:lo] + s[hi:]
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    # drop runs left empty
    for t in ts:
        if t.text == '':
            r = t.getparent()
            if len([c for c in r if c.tag != q('rPr')]) == 1:
                r.getparent().remove(r)

# unwrap block-level content controls (the addressee block sits in one)
for sdt in body.findall('w:sdt', NS):
    for c in list(sdt.find('w:sdtContent', NS)):
        sdt.addprevious(c)
    body.remove(sdt)
paras = [p for p in body if p.tag == q('p')]
def find_para(start):
    for p in paras:
        if ptext(p).strip().startswith(start):
            return p
    raise KeyError(start)

# 1. Date: replace the date-picker content control with a plain run
p = find_para('15 December 2026')
sdt = p.find('w:sdt', NS)
run = copy.deepcopy(sdt.find('w:sdtContent/w:r', NS))
run.find('w:t', NS).text = '{{DATE}}'
p.replace(sdt, run)

replace_in(find_para('Reference'), 'Q60393', '{{REF}}')
replace_in(find_para('Tanya Walton'), 'Tanya Walton', '{{CONTACT}}')
replace_in(find_para('OREFLOW'), 'OREFLOW', '{{COMPANY}}')
replace_in(find_para('Procurement Officer'), 'Procurement Officer', '{{POSITION}}')
replace_in(find_para('0419 842 215'), '0419 842 215', '{{PHONE}}')
replace_in(find_para('Subject'), 'C5340 J72033 Vibrating Feeder', '{{JOB_NAME}}')
p = find_para('We are pleased')
replace_in(p, 'Fixed Price Quotation', '{{PRICE_TYPE}}')
replace_in(p, 'C5340 J72033 VIBRATING FEEDER', '{{EMAIL_TITLE}}')
replace_in(p, ' received on 9/12/2026', ' received on {{RECEIVED}}')

# Signature block: Brush Script line, bold name, role, mobile, email
sig = [x for x in paras if ptext(x).strip() == 'Ben Winks']
assert len(sig) == 2
replace_in(sig[0], 'Ben Winks', '{{SIGNER}}')
replace_in(sig[1], 'Ben Winks', '{{SIGNER}}')
replace_in(find_para('Managing Director'), 'Managing Director', '{{SIGNER_ROLE}}')
replace_in(find_para('Mobile:'), '0418 902 461', '{{SIGNER_PHONE}}')
p = find_para('Email')
replace_in(p, 'ben@empirewelding.com.au', '{{SIGNER_EMAIL}}')
# the email is a mailto hyperlink: drop the link wrapper, keep the run
for h in p.findall('w:hyperlink', NS):
    for c in list(h):
        h.addprevious(c)
    p.remove(h)

# 2. Pricing table: header, one template item row, total row
tbl = body.find('w:tbl', NS)
rows = tbl.findall('w:tr', NS)
assert len(rows) == 5
for r in rows[2:4]:
    tbl.remove(r)
def set_cell(tc, text, right=False):
    ps = tc.findall('w:p', NS)
    p = ps[0]
    rs = p.findall('w:r', NS)
    for r in rs[1:]:
        p.remove(r)
    if rs:
        t = rs[0].find('w:t', NS)
        t.text = text
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    if right:
        ppr = p.find('w:pPr', NS)
        jc = ppr.find('w:jc', NS)
        if jc is None:
            jc = etree.SubElement(ppr, q('jc')); ppr.insert(0, jc)
        jc.set(q('val'), 'right')
item = rows[1].findall('w:tc', NS)
for tc, txt, rt in zip(item, ['{{I}}', '{{DESC}}', '{{Q}}', '{{UNIT}}', '{{COST}}'],
                       [False, False, False, True, True]):
    set_cell(tc, txt, rt)
tot = rows[4].findall('w:tc', NS)
for tc in tot:
    print('total cell:', repr(ptext(tc)))
set_cell(tot[0], '')
set_cell(tot[-1], '{{TOTAL}}', True)

xml = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)

def write(out, as_template):
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as o:
        for info in list(z.infolist()):
            data = z.read(info.filename)
            if info.filename == 'word/document.xml':
                data = xml
            elif info.filename == '[Content_Types].xml' and as_template:
                data = data.replace(
                    b'wordprocessingml.document.main+xml',
                    b'wordprocessingml.template.main+xml')
            ni = zipfile.ZipInfo(info.filename, info.date_time); ni.compress_type = zipfile.ZIP_DEFLATED
            o.writestr(ni, data)
write(OUT_DOTX, True)
write(OUT_DOCX, False)
print('placeholders:', sorted(set(re.findall(r'\{\{[A-Z_]+\}\}', ptext(root)))))
