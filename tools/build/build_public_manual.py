"""docs/ の Markdown から、利用者向けの Word 版手順書（公開版）を作る。
使い方（リポジトリの一番上で）：
  python3 tools/build/build_public_manual.py <フローチャート画像.png> <出力.docx>
必要なもの：pandoc、python-docx、tools/build/reference.docx（スタイル定義）
任意：LibreOffice（あれば目次とページ番号を埋めた状態で保存する）

全体版（build_manual.py）との違い：
- 第1部（はじめに〜STEP8）だけを載せる。標準化チーム・IPL担当向けの付録は載せない。
- 本文では参考資料の名前を出さない（「発明塾のコツ」→「コツ」、本文中の出典の括弧書きを外す）。
- 各章の「根拠」は外し、巻末の「参考資料」にまとめる（AIのスキル名は載せない）。
- 開発用の記述（リポジトリ内のファイルの場所、未解決事項の番号）を外す。
"""
import os, re, subprocess, sys, tempfile, shutil
import docx
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Pt

img, out = sys.argv[1], sys.argv[2]
work = tempfile.mkdtemp()
shutil.copy(img, os.path.join(work, "flow.png"))

FILES = ["docs/00_はじめに.md", "docs/01_全体像.md", "docs/02_4つの基準.md"] + \
        ["docs/steps/" + f for f in sorted(os.listdir("docs/steps"))]

SOURCE_WORDS = r"発明塾|紹介資料|企画術|実践手順書|ダイセル版|技術マーケティングQ&A"


def split_sources(t):
    """「根拠」の節を本文から取り出す。戻り値：(本文, 根拠の行のリスト)"""
    m = re.search(r"^## (?:\d+\.\s*)?根拠\s*\n(.*?)(?=^## |\Z)", t, flags=re.M | re.S)
    if not m:
        return t, []
    lines = [l for l in m.group(1).splitlines() if l.strip().startswith("-")]
    lines = [l for l in lines if not l.strip().startswith("- スキル")]
    return t[:m.start()] + t[m.end():], lines


def public(t):
    # 章「発明塾の手法との関係」は付録の案内なので外す
    t = re.sub(r"^## \d+\.\s*発明塾の手法との関係\s*\n.*?(?=^## |\Z)", "", t, flags=re.M | re.S)
    t = re.sub(r"^## 発明塾のコツ", "## コツ", t, flags=re.M)
    # 本文中の出典の括弧書きを外す
    t = re.sub(r"（[^（）\n]*(?:" + SOURCE_WORDS + r")[^（）\n]*）", "", t)
    t = t.replace("発明塾の「売れる・勝てる・儲かる」と、実践手順書 v1.0・ダイセル版IPL手順書（2026-04-20）の",
                  "これまでの社内の手順書で使ってきた")
    # 開発用の記述
    t = re.sub(r"^フローチャートの画像（PowerPoint で描いたもの）.*\n", "", t, flags=re.M)
    t = re.sub(r"（できることは確認中：[^）]*）", "（できることは確認中）", t)
    t = re.sub(r"[：、]?docs/99 の U\d+", "", t)
    return t


def clean(t):
    t = re.sub(r"^> IPL標準フロー.*\n", "", t, flags=re.M)
    t = re.sub(r"```mermaid.*?```", "@@FLOW@@", t, flags=re.S)
    t = re.sub(r"\[(?:(?:\.\./)*templates/)?([^\]]+?)(?:\.md|\.csv)?\]\((?:\.\./)*templates/[^)]+\)", r"ワークシート集（Excel）の「\1」シート", t)
    t = re.sub(r"\[([^\]]+)\]\((?!http)[^)]+\)", r"\1", t)
    t = re.sub(r"(?:\.\./)*templates/(\d\d[a-z]?_[^\s）)、。]+?)\.(?:md|csv)", r"ワークシート集（Excel）の「\1」シート", t)
    t = re.sub(r"(?:\.\./)*templates/", "ワークシート集（Excel）", t)
    t = re.sub(r"(?:\.\./)*(?:docs/)?(?:steps/)?STEP(\d)_[^\s）)、。]+?\.md", r"STEP\1の章", t)
    t = re.sub(r"(?:\.\./)*(?:docs/)?(0[0-2]|9\d)_([^\s）)、。]+?)\.md", r"「\2」の章", t)
    t = t.replace("（steps/）", "（各STEPの章）")
    return t.replace("@@FLOW@@", "![IPL標準フロー フローチャート（実線＝進む、点線＝戻る）](flow.png){width=100%}")


body, refs = [], []
for p in FILES:
    t = open(p, encoding="utf-8").read()
    title = re.search(r"^# (.+)$", t, flags=re.M).group(1).strip()
    t, src = split_sources(t)
    body.append(clean(public(t)) + "\n")
    if src:
        refs.append((title, src))

md = ['---', 'title: "IPL標準フロー 手順書"',
      'subtitle: "事業・研究の一人ひとりが自らIPランドスケープを進めるために"',
      'date: "v1.2（公開版）　2026年12月"', 'lang: ja-JP', 'toc-title: "目次"', '---', '']
md += body
md += ["# 参考資料", "",
       "この手順書を作るときに参考にした資料です。社内の資料は、社内で保管しているものです。"
       "本文中では資料名を省いています。", ""]
for title, src in refs:
    md += [f"## {title}", ""] + src + [""]
text = "\n".join(md)

left = re.findall(r".{0,20}発明塾.{0,20}", "\n".join(body))
if left:
    print("注意：本文に資料名が残っています：", *left[:10], sep="\n  ")

open(os.path.join(work, "manual.md"), "w", encoding="utf-8").write(text)
ref = os.path.abspath("tools/build/reference.docx")
subprocess.run(["pandoc", "manual.md", "-o", "manual.docx", "--reference-doc", ref, "--toc", "--toc-depth=1",
                "-f", "markdown-implicit_figures"], cwd=work, check=True)

d = docx.Document(os.path.join(work, "manual.docx"))
for t in d.tables:
    for c in t.rows[0].cells:
        tcPr = c._tc.get_or_add_tcPr(); sh = OxmlElement("w:shd")
        sh.set(qn("w:val"), "clear"); sh.set(qn("w:fill"), "DCE9ED"); tcPr.append(sh)
        for p in c.paragraphs:
            for r in p.runs:
                r.bold = True
for p in d.paragraphs:
    if p.style.name.lower() == "heading 1":
        p.paragraph_format.page_break_before = True


def field(run, code):
    for kind, txt in (("begin", None), (None, code), ("separate", None), (None, "1"), ("end", None)):
        if kind:
            e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), kind)
        elif txt == code:
            e = OxmlElement("w:instrText"); e.set(qn("xml:space"), "preserve"); e.text = code
        else:
            e = OxmlElement("w:t"); e.text = txt
        run._r.append(e)


for s in d.sections:
    hp = s.header.paragraphs[0]; hp.text = "IPL標準フロー 手順書 v1.2（公開版）"
    hp.runs[0].font.size = Pt(8)
    fp = s.footer.paragraphs[0]; fp.alignment = 1
    r = fp.add_run(); r.font.size = Pt(9); field(r, "PAGE")

u = OxmlElement("w:updateFields"); u.set(qn("w:val"), "true"); d.settings.element.append(u)
d.core_properties.title = "IPL標準フロー 手順書 v1.2（公開版）"
tmp = os.path.join(work, "out.docx")
d.save(tmp)

# LibreOffice があれば、目次を埋めてから保存する（Word で開いたときの更新の確認を不要にする）
filled = False
try:
    import uno  # noqa: F401
    py = r'''
import sys, time, subprocess, uno
from com.sun.star.beans import PropertyValue
src, dst = sys.argv[1], sys.argv[2]
p = subprocess.Popen(["soffice", "--headless", "--invisible", "--norestore",
    "--accept=socket,host=localhost,port=2099;urp;"])
ctx = None
for _ in range(60):
    try:
        lc = uno.getComponentContext()
        res = lc.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", lc)
        ctx = res.resolve("uno:socket,host=localhost,port=2099;urp;StarOffice.ComponentContext"); break
    except Exception:
        time.sleep(1)
desk = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
def pv(n, v):
    x = PropertyValue(); x.Name = n; x.Value = v; return x
doc = desk.loadComponentFromURL(uno.systemPathToFileUrl(src), "_blank", 0, (pv("Hidden", True),))
idx = doc.getDocumentIndexes()
for i in range(idx.getCount()):
    idx.getByIndex(i).update()
doc.refresh()
doc.storeToURL(uno.systemPathToFileUrl(dst), (pv("FilterName", "MS Word 2007 XML"),))
doc.close(True)
try:
    desk.terminate()
except Exception:
    pass
p.wait(timeout=30)
'''
    helper = os.path.join(work, "fill_toc.py")
    open(helper, "w").write(py)
    filled_path = os.path.join(work, "filled.docx")
    subprocess.run([sys.executable, helper, tmp, filled_path], check=True, timeout=180)
    if os.path.exists(filled_path):
        shutil.copy(filled_path, out); filled = True
except Exception as e:
    print("目次は Word で開いたときに更新されます（LibreOffice での更新は省略）：", e)
if not filled:
    shutil.copy(tmp, out)
print("saved", out, "（目次を埋めた状態）" if filled else "")
