"""Read Word's cached text locally and report leads for manual inspection. Python 3.9+."""
import argparse
import json
import re
import sys
import zipfile
from collections import defaultdict
from xml.etree import ElementTree as ET

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'
O = '{urn:schemas-microsoft-com:office:office}'
LABEL = r'([图表])\s*((?:[A-Z][.-])?\d+(?:[.-]\d+)*)'
REFERENCE = re.compile(LABEL)
CAPTION = re.compile('^' + LABEL + r'(?!\d)(?=\s|[：:])')
EQ = re.compile(r'[（(]\s*(\d+)\s*[）)]\s*$')


def inspect(path, stop=None):
    with zipfile.ZipFile(path) as z:
        info = z.getinfo('word/document.xml')
        if info.file_size > 128 * 1024 * 1024:
            raise ValueError('正文 XML 超过 128 MiB，请分章检查。')
        doc = ET.fromstring(z.read(info))
    records, stops, bad, equations = [], [], [], []
    labels, mentions = defaultdict(list), defaultdict(list)
    word_refs, bookmarks = [], {}
    para_no = {p: i for i, p in enumerate(doc.iter(W+'p'), 1)}
    left_objects = {}
    for tr in doc.iter(W+'tr'):
        before = []
        for tc in tr.findall(W+'tc'):
            cell = tc.findall(W+'p')
            if len(before) == 1:
                for paragraph in cell:
                    left_objects[para_no[paragraph]] = before[0]
            before.extend(para_no[paragraph] for paragraph in cell if
                          paragraph.find('.//'+M+'oMath') is not None or
                          any(re.search('equation|mathtype', obj.get('ProgID', ''), re.I)
                              for obj in paragraph.iter(O+'OLEObject')))
    omml = ole = 0
    for no, p in enumerate(doc.iter(W+'p'), 1):
        text = ''.join((' ' if x.tag == W+'tab' else x.text or '')
                       for x in p.iter() if x.tag in (W+'t', W+'tab')).strip()
        fields = ' '.join([x.text or '' for x in p.iter(W+'instrText')] +
                          [x.get(W+'instr','') for x in p.iter(W+'fldSimple')])
        if stop and ''.join(text.split()).startswith(''.join(stop.split())):
            stops.append({'段号': no, '文字': text[:70]})
            break
        records.append(no)
        for bookmark in p.iter(W+'bookmarkStart'):
            bookmarks[bookmark.get(W+'name', '')] = no
        for match in re.finditer(r'\bREF\s+"?([^"\s\\]+)', fields, re.I):
            word_refs.append((no, match[1]))
        if re.search(r'�|错误[！!]\s*未找到引用源|Error!\s*Reference source not found',text,re.I):
            bad.append({'段号':no, '片段':text[:100]})
        n = sum(1 for _ in p.iter(M+'oMath'))
        k = sum(1 for obj in p.iter(O+'OLEObject')
                if re.search('mathtype|equation',obj.get('ProgID',''),re.I))
        omml += n
        ole += k
        eq = EQ.search(text)
        eq_field = re.search(r'\bSEQ\s+(?:Equation|公式)\b', fields, re.I)
        if (n or k or eq_field) and eq:
            obj = no if n or k else left_objects.get(no)
            equations.append({'段号':no, '编号':int(eq[1]), '对象候选段':obj,
                              '定位方式':('同表行前格对象与 SEQ 域' if obj and obj != no else
                                         'SEQ 域' if eq_field else '对象与同段编号')})
        style = p.find('./'+W+'pPr/'+W+'pStyle')
        sty = style.get(W+'val','') if style is not None else ''
        seq = re.search(r'\bSEQ\s+(?:Table|Figure|图|表)',fields,re.I)
        ref = re.search(r'\b(?:REF|PAGEREF)\s',fields,re.I)
        head = REFERENCE.match(text)
        if head and (seq or 'caption' in sty.lower() or '题注' in sty or
                     (not ref and CAPTION.match(text) and len(text) < 110 and
                      not re.match(r'^(中|可见|显示|说明|表明|给出|所示|展示)',text[head.end():].strip()))):
            labels[head[1]+head[2]].append({'段号':no, '文字':text[:100],
                                         '定位方式':'SEQ 域' if seq else '样式或文本推断'})
        else:
            for m in REFERENCE.finditer(text):
                mentions[m[1]+m[2]].append(no)
    return {
        '范围':'主文档 XML 文本，含表格，段号从 1 起。排除页眉页脚及图片内文字。',
        '已读段数':len(records), '截止点':stops,
        '范围提醒':'未命中指定起点，已扫描全文，请复查。' if stop and not stops else '',
        '题注候选':{key:{'位置':value, '其他提及段号':mentions.get(key,[])}
                  for key,value in labels.items()},
        '未见单独提及的题注':[key for key in labels if key not in mentions],
        '同号多处题注候选':[key for key in labels if len(labels[key])>1],
        '仅见提及的标号':{k:v for k,v in mentions.items() if k not in labels},
        'Word数学对象数':omml, '疑似公式OLE对象数':ole,
        'REF域目标候选':[{'来源段':a, '目标段':bookmarks.get(b)} for a,b in word_refs],
        '范围内未找到目标的REF来源段':[a for a,b in word_refs if b not in bookmarks],
        '公式同段末尾编号候选':equations,
        '相邻编号待查':[{'前段':a['段号'],'后段':b['段号'],'编号':[a['编号'],b['编号']]}
                   for a,b in zip(equations, equations[1:]) if b['编号'] != a['编号']+1],
        '异常字符或失效引用候选':bad,
        '限制':'段号不是页码。纯文字题注、连续范围、分章编号、文本框和域缓存可能误判。'
               '对象数量不等于独立公式数。请在 Word 和导出的 PDF 中核实。'
    }


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('docx')
    parser.add_argument('--stop-before', help='遇到此前缀即停止，忽略空格，不含该段')
    args = parser.parse_args()
    try:
        result = inspect(args.docx, args.stop_before)
    except (OSError, KeyError, ET.ParseError, ValueError, zipfile.BadZipFile) as e:
        parser.error(str(e))
    sys.stdout.reconfigure(encoding='utf-8')
    print(json.dumps(result, ensure_ascii=False, indent=2))
