"""把工程會「工程施工查核小組查核品質缺失扣點紀錄表」docx 轉成代號對照表 markdown。

用法：python build_code_table.py 扣點紀錄表.docx 輸出資料夾 版次
例：python build_code_table.py 工程施工查核小組查核品質缺失扣點紀錄表.docx ../references 114.10
產出：deduction-codes-{版次}.md（一般工程）、deduction-codes-{版次}-heritage.md（文化資產修復工程，檔內有才產）
範本換版時重跑一次即可。
"""
import re
import sys
import zipfile
from pathlib import Path

CODE = re.compile(r'□\s*([4-7](?:\.\d{2,3}){1,4})\s*(\[[^\]]*\])?')


def paragraphs(docx):
    xml = zipfile.ZipFile(docx).read('word/document.xml').decode('utf8')
    for p in re.findall(r'<w:p[ >].*?</w:p>', xml, flags=re.S):
        t = re.sub(r'<[^>]+>', '', p)
        t = re.sub(r'[ 　\t]+', ' ', t).strip()
        if t:
            yield t


def to_lines(paras):
    """每個 □代號 拆成一行；沒有 □ 的標題行（如「5.07 …工程」）原樣保留。"""
    out = []
    for t in paras:
        t = re.sub(r'^小(?=□|[4-7]\.)', '', t)  # 細項、小標題前的「小」字標記
        # 官方表一條缺失常被換行拆成好幾段：不是代號、不是標題的段落接回上一條
        # （上一條以「：」結尾者為「其他」兜底項，後面接的是表格說明，不接）
        if re.match(r'(施工品質|施工進度|規劃設計|說明|預定進度|異常說明|\d\.\s|（[一二三四五六七]）)', t):
            out.append('')  # 表格說明段落：截斷續接
        if out and out[-1].startswith('- `') and not out[-1].endswith('：') and not CODE.match(t) \
                and not re.match(r'^[一二三四五六七]、|^[4-7]\.\d{2}', t):
            m = re.search(r'□\s*[4-7](?:\.\d{2,3}){1,4}', t)
            out[-1] += t[:m.start()] if m else t
            if not m:
                continue
            t = t[m.start():]
        parts = re.split(r'(?=□\s*[4-7](?:\.\d{2,3}){1,4})', t)
        for s in parts:
            s = s.strip()
            if not s:
                continue
            m = CODE.match(s)
            if m:
                body = s[m.end():].strip()
                out.append(f'- `{m.group(1)}` {m.group(2) or ""} {body}'.replace('  ', ' '))
            elif len(s) < 60 and re.match(r'^[一二三四五六七]、|^[4-7]\.\d{2}(\.\d{2,3})*\s*[^\d\s」.]', s):
                out.append(f'\n### {s}\n')
    return out


def main(docx, outdir, ver):
    paras = list(paragraphs(docx))
    # 檔內第二份表頭（古蹟）開始處切開
    heads = [i for i, t in enumerate(paras) if re.search(r'查核小組專用', t)]
    split = heads[1] - 2 if len(heads) > 1 else len(paras)
    outdir = Path(outdir)
    outdir.mkdir(parents=True, exist_ok=True)
    for name, suffix, chunk in (('', '', paras[:split]), ('-古蹟', '-heritage', paras[split:])):
        lines = to_lines(chunk)
        if not any(l.startswith('- `') for l in lines):
            continue
        n = sum(l.startswith('- `') for l in lines)
        head = (f'# 工程施工查核小組查核品質缺失扣點紀錄表（{ver}版）{name}代號對照\n\n'
                f'> 由 `scripts/build_code_table.py` 從官方 docx 自動產生，勿手改；共 {n} 條。\n'
                f'> 格式：`代號` [一般缺失扣點,嚴重缺失扣點] 缺失內容。尾碼 `.99` 為「其他」兜底項。\n')
        p = outdir / f'deduction-codes-{ver}{suffix}.md'
        p.write_text(head + '\n'.join(lines) + '\n', encoding='utf-8')
        print(p, n)


if __name__ == '__main__':
    main(*sys.argv[1:4])
