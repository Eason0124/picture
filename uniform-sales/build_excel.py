"""
Build the uniform sales collection sheet (制服販售收款表).

設計給 Google 試算表使用（上傳 .xlsx 後轉成 Google 試算表），也能在 Excel 開。
- 表單回應自動帶入（Google 試算表），或手動貼上（Excel）
- 「收款」頁：依班級座號排好，志工找名字 → 照金額收錢 → 選「已收」
- 「對帳」頁：零用金 + 帳上應有現金 vs 實際點鈔、各志工收款小計

Usage:
    python3 build_excel.py                     # 產生空白範本
    python3 build_excel.py --sample out.xlsx   # 產生含測試資料的版本（驗算用）
"""
import sys
from datetime import datetime

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

OUTPUT = "制服販售收款表.xlsx"
MAX_ROW = 501  # 回應最多 500 筆（第 2~501 列）
PRODUCTS = [  # 顯示名稱, 表單題目關鍵字, 單價
    ("桃T", "桃紅", 220),
    ("短T", "短袖", 240),
    ("短褲", "短褲", 180),
    ("長T", "長袖", 260),
    ("長褲", "長褲", 250),
]
SIZES = ["105", "115", "125", "135", "145", "155", "165", "175"]
FIELDS = [  # 欄位名稱, 表單題目關鍵字
    ("時間", "時間戳記"), ("班級", "班級"), ("座號", "座號"), ("姓名", "姓名"), ("電話", "電話"),
    ("我要", "我要"), ("原購買資訊", "原購買"), ("欲更換", "欲更換"),
]
CLASSES = ["101", "102", "103", "104", "201", "202", "203", "204", "301", "302", "303", "304",
           "401", "402", "403", "404", "501", "502", "503", "504", "601", "602", "603", "604",
           "快樂班", "幼兒園藍班", "幼兒園黃班", "幼兒園紅班", "幼兒園綠班"]
VOID = "作廢(有較新一筆)"
EXCHANGE = "換貨申請"
MULTI = "重複勾選請確認"  # 方格題同一尺寸勾了多格（例如 1件 和 2件），以最大件數計
PAID, PROBLEM = "已收", "有問題"
LINKED_SHEET = "表單回應 1"  # Google 表單連結試算表時自動建立的工作表名稱

# 表單實際匯出的標題列（依 2026/12 讀到的表單結構）
FORM_HEADERS = ["時間戳記", "電子郵件地址", "學生班級", "學生座號", "學生姓名", "連絡電話", "我要......"]
FORM_GRID = {"短袖": "短袖運動上衣", "短褲": "運動短褲", "長袖": "長袖運動上衣", "長褲": "運動長褲", "桃紅": "桃紅 T-shirt"}
for _kw in ["短袖", "短褲", "長袖", "長褲", "桃紅"]:
    FORM_HEADERS += [f"{FORM_GRID[_kw]} [尺寸{s}]" for s in SIZES]
FORM_HEADERS += ["原購買資訊", "欲更換之衣服及尺寸"]

thin = Side(style="thin", color="000000")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
HEAD_FILL = PatternFill("solid", fgColor="D9D9D9")
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")  # 黃色 = 要手動填的格子
TOTAL_FILL = PatternFill("solid", fgColor="FFFF00")
GREEN = PatternFill("solid", fgColor="D9EAD3")
RED = PatternFill("solid", fgColor="F4CCCC")
GREY = PatternFill("solid", fgColor="EFEFEF")
ORANGE = PatternFill("solid", fgColor="FCE5CD")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
MONEY = '"$"#,##0;-"$"#,##0'
RESP = "表單回應!$A:$CZ"


def style_header(ws, row, ncol):
    for c in range(1, ncol + 1):
        cell = ws.cell(row, c)
        cell.font = Font(bold=True)
        cell.fill = HEAD_FILL
        cell.alignment = CENTER
        cell.border = BORDER


def build(sample_rows=None):
    wb = Workbook()

    # ================= 使用說明 =================
    ws = wb.active
    ws.title = "使用說明"
    lines = [
        ("制服販售收款表", "title"),
        ("", ""),
        ("【志工：販售當天只看「收款」這一頁】", "bold"),
        ("1. 問家長「幾年幾班、幾號、小朋友名字」，在「收款」找到那一列（已依班級、座號排好）", ""),
        ("2. 照「要收」欄的金額收錢", ""),
        ("3. 「收款狀態」選「已收」，「收款人」填你的名字 → 整列變綠色", ""),
        ("4. 金額不對、家長說訂錯、要換尺寸 → 選「有問題」，「實收」填實際收到的錢，「備註」寫原因 → 整列變紅色", ""),
        ("5. 現場臨時購買或換貨 → 記在「現場與換貨」頁，一樣填實收和收款人", ""),
        ("6. 灰色的列是「作廢」或「換貨申請」，不用收錢", ""),
        ("7. 橘色的列是家長同一尺寸勾了好幾格（例如 1件 和 2件），先以最大件數計，請跟家長確認件數再收錢", ""),
        ("", ""),
        ("【負責人：事前設定一次】", "bold"),
        ("・「設定」頁填「預購截止時間」：截止前的訂單依班級座號排序；截止後才填的接在最下面，不會打亂已經勾過的列", ""),
        ("・販售開始前，在「對帳」頁填零用金（找零用的錢）", ""),
        ("・收攤點完現金，在「對帳」頁填實際點鈔金額 → 看結果", ""),
        ("・換班時，在「對帳」下方填志工名字，可以看每個人經手多少錢", ""),
        ("", ""),
        ("【規則】", "bold"),
        ("・同一位同學（班級＋座號＋姓名相同）填了好幾次，以最後一筆為準，前面的標「作廢」，要收 $0", ""),
        ("・選「更換尺寸」的標「換貨申請」，不自動算錢；實際退換記在「現場與換貨」", ""),
        ("・單價在「設定」頁，漲價時改那裡就好", ""),
        ("・最多 500 筆回應；請不要排序「收款」頁（勾選會對錯人），找人用搜尋或篩選", ""),
        ("・灰色分頁（明細、表單回應、設定）是自動計算的，不要手動改", ""),
    ]
    for i, (t, kind) in enumerate(lines, 1):
        c = ws.cell(i, 1, t)
        if kind == "title":
            c.font = Font(bold=True, size=16)
        elif kind == "bold":
            c.font = Font(bold=True, size=12)
    ws.column_dimensions["A"].width = 110

    # ================= 表單回應 =================
    wr = wb.create_sheet("表單回應")
    if sample_rows:
        for c, h in enumerate(FORM_HEADERS, 1):
            wr.cell(1, c, h)
        for r, row in enumerate(sample_rows, 2):
            for c, v in enumerate(row, 1):
                if v != "":
                    wr.cell(r, c, v)
    else:
        # Google 試算表：自動帶入表單連結的工作表；Excel：整張回應貼上覆蓋這格即可
        wr["A1"] = f"=ARRAYFORMULA(INDIRECT(\"'{LINKED_SHEET}'!A1:CZ{MAX_ROW}\"))"
        # 讓匯入後的工作表格線涵蓋 A1:CZ501，公式才展得開（只設格式、不放值）
        wr[f"CZ{MAX_ROW}"].alignment = Alignment(horizontal="left")
    wr.freeze_panes = "A2"

    # ================= 設定 =================
    st = wb.create_sheet("設定")
    st.append(["品項", "表單題目關鍵字", "單價"])
    for name, kw, price in PRODUCTS:
        st.append([name, kw, price])
    style_header(st, 1, 3)
    for r in range(2, 2 + len(PRODUCTS)):
        st.cell(r, 3).fill = INPUT_FILL
    CUT_ROW = 2 + len(PRODUCTS) + 1
    st.cell(CUT_ROW, 1, "預購截止時間").font = Font(bold=True)
    st.cell(CUT_ROW, 2).fill = INPUT_FILL
    st.cell(CUT_ROW, 2).number_format = "yyyy/mm/dd hh:mm"
    st.cell(CUT_ROW, 3, "例：2026/11/27 12:00。空白＝全部依班級座號排序")
    if sample_rows:
        st.cell(CUT_ROW, 2, datetime(2026, 11, 27, 12, 0))
    CUTOFF = f"設定!$B${CUT_ROW}"

    SIZE_ROW = CUT_ROW + 3
    st.cell(SIZE_ROW - 1, 1, "（以下自動計算，請勿修改）各品項各尺寸在「表單回應」的欄號")
    st.cell(SIZE_ROW, 1, "品項＼尺寸")
    for j, s in enumerate(SIZES):
        st.cell(SIZE_ROW, 2 + j, s)
    for i in range(len(PRODUCTS)):
        r = SIZE_ROW + 1 + i
        st.cell(r, 1, f"=A{2 + i}")
        for j in range(len(SIZES)):
            col = L(2 + j)
            st.cell(r, 2 + j, f'=IFERROR(MATCH("*"&$B${2 + i}&"*"&{col}${SIZE_ROW}&"*",表單回應!$1:$1,0),0)')
    style_header(st, SIZE_ROW, 1 + len(SIZES))

    # 方格題欄位範圍（偵測重複勾選用）
    GR = SIZE_ROW + len(PRODUCTS) + 1
    grid_area = f"$B${SIZE_ROW + 1}:${L(1 + len(SIZES))}${SIZE_ROW + len(PRODUCTS)}"
    st.cell(GR, 1, "方格欄範圍")
    st.cell(GR, 2, f"=MIN({grid_area})")
    st.cell(GR, 3, f"=MAX({grid_area})")
    GMIN, GMAX = f"設定!$B${GR}", f"設定!$C${GR}"

    FIELD_ROW = SIZE_ROW + len(PRODUCTS) + 3
    st.cell(FIELD_ROW - 1, 1, "基本資料欄號")
    field_cell = {}
    for k, (name, kw) in enumerate(FIELDS):
        r = FIELD_ROW + k
        st.cell(r, 1, name)
        st.cell(r, 2, kw)
        st.cell(r, 3, f'=IFERROR(MATCH("*"&B{r}&"*",表單回應!$1:$1,0),0)')
        field_cell[name] = f"設定!$C${r}"

    CLASS_ROW = FIELD_ROW + len(FIELDS) + 2
    st.cell(CLASS_ROW - 1, 1, "班級排序（可增減）")
    for k, cls in enumerate(CLASSES):
        st.cell(CLASS_ROW + k, 1, cls)
    CLASS_RANGE = f"設定!$A${CLASS_ROW}:$A${CLASS_ROW + len(CLASSES) + 10}"
    for col in "ABC":
        st.column_dimensions[col].width = 18

    def grid_cell(i, j):
        return f"設定!${L(2 + j)}${SIZE_ROW + 1 + i}"

    def price_cell(i):
        return f"設定!$C${2 + i}"

    def field(name, r):
        fc = field_cell[name]
        return f'IF({fc}=0,"",INDEX({RESP},{r},{fc})&"")'

    # ================= 計算（隱藏：每筆每品項每尺寸件數） =================
    cc = wb.create_sheet("計算")
    for i, (name, _, _) in enumerate(PRODUCTS):
        for j, s in enumerate(SIZES):
            cc.cell(1, 1 + i * len(SIZES) + j, f"{name}{s}")
    for r in range(2, MAX_ROW + 1):
        for i in range(len(PRODUCTS)):
            for j in range(len(SIZES)):
                g = grid_cell(i, j)
                x = f'INDEX({RESP},{r},{g})&""'
                # 核取方塊格可能同時勾多格（如「1件, 2件」）→ 取最大件數，並在明細標示請確認
                pick = "".join(f'IF(ISNUMBER(SEARCH("{q}件",{x})),{q},' for q in (4, 3, 2, 1))
                cc.cell(r, 1 + i * len(SIZES) + j,
                        f'=IF({g}=0,0,{pick}IFERROR(VALUE({x}),0)' + ")" * 4 + ")")
        # 這一筆有沒有重複勾選
        cc.cell(r, 1 + len(PRODUCTS) * len(SIZES),
                f'=IF({GMIN}=0,0,COUNTIF(INDEX({RESP},{r},{GMIN}):INDEX({RESP},{r},{GMAX}),"*,*"))')
    MULTI_COL = L(1 + len(PRODUCTS) * len(SIZES))
    cc.cell(1, 1 + len(PRODUCTS) * len(SIZES), "重複勾選數")

    def qty_ref(i, j, r):
        return f"計算!{L(1 + i * len(SIZES) + j)}{r}"

    # ================= 明細（依表單回應順序，全公式） =================
    md = wb.create_sheet("明細")
    heads = ["班級", "座號", "姓名", "電話", "類型"] + [p[0] for p in PRODUCTS] + \
            ["購買內容", "應付金額", "狀態", "原購買資訊", "欲更換", "排序鍵", "截止前", "收款順位"]
    md.append(heads)
    style_header(md, 1, len(heads))
    FQ = 6  # 第一個品項欄 F
    n = len(PRODUCTS)
    cD, cAmt, cSt = L(FQ + n), L(FQ + n + 1), L(FQ + n + 2)
    cFrom, cTo = L(FQ + n + 3), L(FQ + n + 4)
    cKey, cFrz, cRank = L(FQ + n + 5), L(FQ + n + 6), L(FQ + n + 7)
    END = MAX_ROW + 1
    fc_time = field_cell["時間"]
    for r in range(2, MAX_ROW + 1):
        blank = f'C{r}=""'
        md[f"A{r}"] = f"={field('班級', r)}"
        md[f"B{r}"] = f"={field('座號', r)}"
        md[f"C{r}"] = f"=TRIM({field('姓名', r)})"
        md[f"D{r}"] = f"={field('電話', r)}"
        md[f"E{r}"] = f'=IF({blank},"",IF(ISNUMBER(SEARCH("更換",{field("我要", r)})),"{EXCHANGE}","購買"))'
        for i in range(n):
            refs = ",".join(qty_ref(i, j, r) for j in range(len(SIZES)))
            md.cell(r, FQ + i, f'=IF({blank},"",SUM({refs}))')
        parts = []
        for i, (name, _, _) in enumerate(PRODUCTS):
            for j, s in enumerate(SIZES):
                q = qty_ref(i, j, r)
                parts.append(f'IF({q}>0,"{name}{s}×"&{q}&" ","")')
        md[f"{cD}{r}"] = f'=IF({blank},"",TRIM({"&".join(parts)}))'
        amt = "+".join(f"{L(FQ + i)}{r}*{price_cell(i)}" for i in range(n))
        md[f"{cAmt}{r}"] = f'=IF({blank},"",IF({cSt}{r}="{VOID}",0,{amt}))'
        nx = r + 1
        md[f"{cSt}{r}"] = (
            f'=IF({blank},"",IF(COUNTIFS(A{nx}:A${END},A{r},B{nx}:B${END},B{r},'
            f'C{nx}:C${END},C{r},E{nx}:E${END},E{r})>0,"{VOID}",IF(E{r}="{EXCHANGE}","{EXCHANGE}",'
            f'IF(計算!{MULTI_COL}{r}>0,"{MULTI}",""))))'
        )
        md[f"{cFrom}{r}"] = f"={field('原購買資訊', r)}"
        md[f"{cTo}{r}"] = f"={field('欲更換', r)}"
        # 排序鍵：班級順序 × 10^7 + 座號 × 10^4 + 列號（同班同號依填寫順序）
        md[f"{cKey}{r}"] = (f'=IF({blank},"",IFERROR(MATCH(A{r},{CLASS_RANGE},0),99)*10^7'
                            f'+IFERROR(VALUE(B{r}),0)*10^4+ROW())')
        # 截止前 = 1：參與排序；截止後 = 0：依填寫順序接在最後（避免打亂已勾選的列）
        ts = f"IF({fc_time}=0,0,N(INDEX({RESP},{r},{fc_time})))"
        md[f"{cFrz}{r}"] = f'=IF({blank},"",IF(OR({CUTOFF}="",{ts}=0),1,IF({ts}<={CUTOFF},1,0)))'
        md[f"{cRank}{r}"] = (
            f'=IF({blank},"",IF({cFrz}{r}=1,COUNTIFS(${cKey}$2:${cKey}${MAX_ROW},"<"&{cKey}{r},'
            f'${cFrz}$2:${cFrz}${MAX_ROW},1)+1,COUNTIF(${cFrz}$2:${cFrz}${MAX_ROW},1)'
            f'+COUNTIF(${cFrz}$2:{cFrz}{r},0)))'
        )
        md[f"{cAmt}{r}"].number_format = MONEY
    md.freeze_panes = "D2"
    md.auto_filter.ref = f"A1:{L(len(heads))}{MAX_ROW}"
    for c, w in enumerate([7, 6, 10, 12, 9] + [6] * n + [34, 10, 16, 20, 20, 12, 6, 8], 1):
        md.column_dimensions[L(c)].width = w

    def md_rng(col):
        return f"明細!${col}$2:${col}${MAX_ROW}"

    # ================= 收款（志工用，依班級座號排序） =================
    sk = wb.create_sheet("收款", 1)
    heads = ["序", "班級", "座號", "姓名", "購買內容", "要收", "說明",
             "收款狀態", "實收(金額不同才填)", "收款人", "備註", "明細列", "標籤序"]
    sk.append(heads)
    style_header(sk, 1, len(heads))
    for c in range(8, 12):
        sk.cell(1, c).fill = INPUT_FILL
    for r in range(2, MAX_ROW + 1):
        k = r - 1
        sk[f"L{r}"] = f'=IFERROR(MATCH({k},{md_rng(cRank)},0)+1,"")'
        # 要收 > 0 的才印標籤（作廢、換貨申請不印），依收款頁順序編號
        sk[f"M{r}"] = f'=IF(N(F{r})>0,COUNTIF(M$1:M{r - 1},">0")+1,"")'

        def get(col, r=r):
            return f'=IF($L{r}="","",INDEX(明細!${col}:${col},$L{r}))'
        sk[f"A{r}"] = f'=IF($L{r}="","",{k})'
        sk[f"B{r}"] = get("A")
        sk[f"C{r}"] = get("B")
        sk[f"D{r}"] = get("C")
        sk[f"E{r}"] = get(cD)
        sk[f"F{r}"] = get(cAmt)
        sk[f"G{r}"] = get(cSt)
        sk[f"F{r}"].number_format = MONEY
        sk[f"F{r}"].font = Font(bold=True, size=14)
        sk[f"I{r}"].number_format = MONEY
        for c in range(1, 12):
            sk.cell(r, c).border = BORDER
            sk.cell(r, c).alignment = Alignment(vertical="center", wrap_text=(c == 5))
    dv = DataValidation(type="list", formula1=f'"{PAID},{PROBLEM}"', allow_blank=True)
    sk.add_data_validation(dv)
    dv.add(f"H2:H{MAX_ROW}")
    area = f"A2:K{MAX_ROW}"
    sk.conditional_formatting.add(area, FormulaRule(formula=[f'$H2="{PAID}"'], fill=GREEN, stopIfTrue=True))
    sk.conditional_formatting.add(area, FormulaRule(formula=[f'$H2="{PROBLEM}"'], fill=RED, stopIfTrue=True))
    sk.conditional_formatting.add(area, FormulaRule(formula=[f'$G2="{MULTI}"'], fill=ORANGE, stopIfTrue=True))
    sk.conditional_formatting.add(area, FormulaRule(formula=[f'OR($G2="{VOID}",$G2="{EXCHANGE}")'],
                                                    fill=GREY, stopIfTrue=True))
    sk.column_dimensions["L"].hidden = True
    sk.column_dimensions["M"].hidden = True
    for c, w in zip("ABCDEFGHIJK", [5, 8, 6, 10, 30, 11, 14, 10, 12, 10, 20]):
        sk.column_dimensions[c].width = w
    sk.freeze_panes = "E2"
    sk.print_title_rows = "1:1"

    def sk_rng(col):
        return f"收款!${col}$2:${col}${MAX_ROW}"

    # ================= 現場與換貨 =================
    EX_MAX = 200
    ex = wb.create_sheet("現場與換貨", 2)
    heads = ["類型", "班級", "座號", "姓名", "品項", "尺寸", "數量", "應收", "實收", "收款人", "備註"]
    ex.append(heads)
    style_header(ex, 1, len(heads))
    ex.append(["說明→", "", "", "", "選品項", "", "退回填負數", "自動", "實際收(退)的錢", "", "例：長T135換145"])
    for c in range(1, len(heads) + 1):
        ex.cell(2, c).font = Font(italic=True, color="808080")
    for r in range(3, EX_MAX + 1):
        ex[f"H{r}"] = (f'=IF(OR(E{r}="",G{r}=""),"",IFERROR(VLOOKUP(E{r},設定!$A$2:$C${1 + n},3,0)*G{r},'
                       f'"品項錯"))')
        for c in "IJ":
            ex[f"{c}{r}"].fill = INPUT_FILL
        for c in "HI":
            ex[f"{c}{r}"].number_format = MONEY
    dv_type = DataValidation(type="list", formula1='"現場購買,換貨"', allow_blank=True)
    dv_item = DataValidation(type="list", formula1='"' + ",".join(p[0] for p in PRODUCTS) + '"', allow_blank=True)
    ex.add_data_validation(dv_type)
    ex.add_data_validation(dv_item)
    dv_type.add(f"A3:A{EX_MAX}")
    dv_item.add(f"E3:E{EX_MAX}")
    for c, w in zip("ABCDEFGHIJK", [10, 7, 6, 10, 8, 7, 9, 9, 12, 10, 24]):
        ex.column_dimensions[c].width = w
    ex.freeze_panes = "A3"

    def ex_rng(col):
        return f"現場與換貨!${col}$3:${col}${EX_MAX}"

    # ================= 對帳 =================
    rc = wb.create_sheet("對帳", 2)
    rows = [
        ("項目", "金額／筆數", "說明"),
        ("零用金", None, "← 開始前放在錢箱裡找零用的錢"),                                                      # 2
        ("預購：已收", f'=SUMIFS({sk_rng("F")},{sk_rng("H")},"{PAID}")', "「收款」選已收的要收金額"),            # 3
        ("預購：有問題的實收", f'=SUMIFS({sk_rng("I")},{sk_rng("H")},"{PROBLEM}")', "「收款」選有問題的實收金額"),  # 4
        ("現場與換貨實收", f"=SUM({ex_rng('I')})", "退錢填負數會自動扣掉"),                                       # 5
        ("錢箱應有現金", "=N(B2)+B3+B4+B5", "零用金 + 以上收款"),                                                # 6
        ("實際點鈔金額", None, "← 收攤點完現金填這裡"),                                                          # 7
        ("差額", '=IF(B7="","",B7-B6)', "負數 = 現金比帳上少（找錯錢、漏登記實收）；正數 = 有收錢沒登記"),          # 8
        ("結果", '=IF(B7="","請先填實際點鈔金額",IF(B8=0,"✅ 帳平",'
                 'IF(B8<0,"⚠️ 現金少 $"&ABS(B8),"⚠️ 現金多 $"&B8)))', ""),                                    # 9
        ("", "", ""),                                                                                          # 10
        ("預購應收總額", f"=SUM({sk_rng('F')})", "所有訂單（不含作廢）"),                                         # 11
        ("未付款人數", f'=COUNTIFS({sk_rng("F")},">0",{sk_rng("H")},"")', "「收款」頁收款狀態空白的人"),            # 12
        ("未收金額", f'=SUMIFS({sk_rng("F")},{sk_rng("H")},"")', "還沒來付錢的人的應付總額"),                     # 13
        ("有問題筆數", f'=COUNTIF({sk_rng("H")},"{PROBLEM}")', "「收款」紅色的列，收攤後逐筆確認"),                 # 14
        ("待處理換貨申請", f'=COUNTIF({sk_rng("G")},"{EXCHANGE}")', "表單上申請換尺寸的人"),                        # 15
        ("", "", ""),                                                                                          # 16
        ("志工交接：填名字", "此人經手金額", "換班時兩人一起點錢，核對這個數字"),                                    # 17
    ]
    for r in rows:
        rc.append(list(r))
    style_header(rc, 1, 3)
    style_header(rc, 17, 3)
    for r in range(18, 26):
        a = f"A{r}"
        rc[a].fill = INPUT_FILL
        rc[f"B{r}"] = (f'=IF({a}="","",SUMIFS({sk_rng("F")},{sk_rng("J")},{a},{sk_rng("H")},"{PAID}")'
                       f'+SUMIFS({sk_rng("I")},{sk_rng("J")},{a},{sk_rng("H")},"{PROBLEM}")'
                       f'+SUMIFS({ex_rng("I")},{ex_rng("J")},{a}))')
    for r in list(range(2, 16)) + list(range(18, 26)):
        for c in range(1, 4):
            rc.cell(r, c).border = BORDER
        rc.cell(r, 2).number_format = "0" if r in (12, 14, 15) else MONEY
    for a in ("B2", "B7"):
        rc[a].fill = INPUT_FILL
    for a in ("A6", "A9", "B9"):
        rc[a].font = Font(bold=True, size=12)
    rc["A9"].fill = rc["B9"].fill = TOTAL_FILL
    rc.column_dimensions["A"].width = 20
    rc.column_dimensions["B"].width = 30
    rc.column_dimensions["C"].width = 56

    # ================= 各班統計 =================
    cs = wb.create_sheet("各班統計", 4)
    heads = ["班級", "訂購人數"] + [p[0] for p in PRODUCTS] + ["應收", "已收", "未付款人數"]
    cs.append(heads)
    style_header(cs, 1, len(heads))
    valid = f'{md_rng(cSt)},"<>{VOID}"'
    for k, cls in enumerate(CLASSES, 2):
        cs.cell(k, 1, cls)
        cs.cell(k, 2, f'=COUNTIFS({sk_rng("B")},A{k},{sk_rng("F")},">0")')
        for i in range(n):
            cs.cell(k, 3 + i, f'=SUMIFS({md_rng(L(FQ + i))},{md_rng("A")},A{k},{valid})')
        cs.cell(k, 3 + n, f'=SUMIFS({sk_rng("F")},{sk_rng("B")},A{k})')
        cs.cell(k, 4 + n, f'=SUMIFS({sk_rng("F")},{sk_rng("B")},A{k},{sk_rng("H")},"{PAID}")'
                          f'+SUMIFS({sk_rng("I")},{sk_rng("B")},A{k},{sk_rng("H")},"{PROBLEM}")')
        cs.cell(k, 5 + n, f'=COUNTIFS({sk_rng("B")},A{k},{sk_rng("F")},">0",{sk_rng("H")},"")')
    tr = len(CLASSES) + 2
    cs.cell(tr, 1, "合計")
    for c in range(2, len(heads) + 1):
        cs.cell(tr, c, f"=SUM({L(c)}2:{L(c)}{tr - 1})")
    for r in range(2, tr + 1):
        for c in range(1, len(heads) + 1):
            cs.cell(r, c).border = BORDER
            cs.cell(r, c).alignment = CENTER
        for c in (3 + n, 4 + n):
            cs.cell(r, c).number_format = MONEY
    for c in range(1, len(heads) + 1):
        cs.cell(tr, c).fill = TOTAL_FILL
        cs.cell(tr, c).font = Font(bold=True)
    cs.column_dimensions["A"].width = 12
    for c in range(3 + n, 6 + n):
        cs.column_dimensions[L(c)].width = 11
    cs.freeze_panes = "B2"

    # ================= 尺寸統計 =================
    sz = wb.create_sheet("尺寸統計", 5)
    heads = ["品項"] + SIZES + ["合計"]
    sz.append(heads)
    style_header(sz, 1, len(heads))
    for i, (name, _, _) in enumerate(PRODUCTS):
        r = 2 + i
        sz.cell(r, 1, name)
        for j in range(len(SIZES)):
            col = L(1 + i * len(SIZES) + j)
            sz.cell(r, 2 + j, f"=SUMIFS(計算!${col}$2:${col}${MAX_ROW},{valid})")
        sz.cell(r, 2 + len(SIZES), f"=SUM(B{r}:{L(1 + len(SIZES))}{r})")
        for c in range(1, len(heads) + 1):
            sz.cell(r, c).border = BORDER
            sz.cell(r, c).alignment = CENTER

    # ================= 裝袋標籤（A4 列印，每頁 3 欄 × 6 列 = 18 張） =================
    build_labels(wb, len(wb.sheetnames) - 4)

    # 分頁顏色：綠 = 志工用、黃 = 對帳、灰 = 系統頁
    for name in ("明細", "表單回應", "計算", "設定"):
        wb[name].sheet_properties.tabColor = "999999"
    wb["裝袋標籤"].sheet_properties.tabColor = "6AA84F"
    for name in ("收款", "現場與換貨"):
        wb[name].sheet_properties.tabColor = "6AA84F"
    wb["對帳"].sheet_properties.tabColor = "F1C232"
    cc.sheet_state = "hidden"
    wb.active = wb.sheetnames.index("收款")
    return wb


def build_labels(wb, index):
    """
    每張標籤 5 列：①序號＋班級座號 ②姓名 ③購買內容 ④應收金額 ⑤剪裁線
    欄位：A 標籤1｜B 輔助(隱藏)｜C 間隔｜D 標籤2｜E 輔助｜F 間隔｜G 標籤3｜H 輔助
    沒有訂單的格子全部顯示空白，不會印出框線。
    """
    from openpyxl.worksheet.pagebreak import Break, RowBreak
    lb = wb.create_sheet("裝袋標籤", index)
    ACROSS, PER_PAGE, LINES = 3, 6, 5
    n_rows = (MAX_ROW - 1 + ACROSS - 1) // ACROSS  # 500 張標籤需要的標籤列數
    lab_cols = [(1, 2), (4, 5), (7, 8)]  # (標籤欄, 輔助欄)
    heights = [22, 30, 50, 26, 14]
    title = Font(bold=True, size=12)
    lb.page_setup.paperSize = lb.PAPERSIZE_A4
    lb.page_setup.orientation = "portrait"
    lb.page_setup.fitToWidth = 1
    lb.page_setup.fitToHeight = 0
    lb.sheet_properties.pageSetUpPr.fitToPage = True
    lb.page_margins.left = lb.page_margins.right = 0.3
    lb.page_margins.top = lb.page_margins.bottom = 0.4
    breaks = RowBreak()
    for i in range(n_rows):
        top = 1 + i * LINES
        for li, h in enumerate(heights):
            lb.row_dimensions[top + li].height = h
        for j, (lc, hc) in enumerate(lab_cols):
            k = i * ACROSS + j + 1
            H = f"{L(hc)}{top}"
            lb[H] = f'=IFERROR(MATCH({k},收款!$M$2:$M${MAX_ROW},0)+1,"")'

            def ref(col, H=H):
                return f"INDEX(收款!${col}:${col},{H})"
            C = L(lc)
            lb[f"{C}{top}"] = f'=IF({H}="","","#"&{ref("A")}&"　"&{ref("B")}&"班 "&{ref("C")}&"號"&IF({ref("G")}<>"","　⚠請確認",""))'
            lb[f"{C}{top + 1}"] = f'=IF({H}="","",{ref("D")})'
            lb[f"{C}{top + 2}"] = f'=IF({H}="","",{ref("E")})'
            lb[f"{C}{top + 3}"] = f'=IF({H}="","","應收 $"&TEXT({ref("F")},"#,##0"))'
            lb[f"{C}{top + 4}"] = f'=IF({H}="","","✂ - - - - - - - - - - - - - - - - - - - - - -")'
            lb[f"{C}{top}"].font = title
            lb[f"{C}{top + 1}"].font = Font(bold=True, size=18)
            lb[f"{C}{top + 2}"].font = Font(size=11)
            lb[f"{C}{top + 2}"].alignment = Alignment(wrap_text=True, vertical="top")
            lb[f"{C}{top + 3}"].font = Font(bold=True, size=14)
            lb[f"{C}{top + 4}"].font = Font(size=8, color="999999")
        if (i + 1) % PER_PAGE == 0:
            breaks.append(Break(id=top + LINES - 1))
    lb.row_breaks = breaks
    for lc, hc in lab_cols:
        lb.column_dimensions[L(lc)].width = 34
        lb.column_dimensions[L(hc)].hidden = True
    for c in (3, 6):
        lb.column_dimensions[L(c)].width = 2
    return lb


def sample_rows():
    """依 12/4 紙本明細表模擬表單回應（驗算用），含截止後才填的資料。"""
    idx = {h: i for i, h in enumerate(FORM_HEADERS)}
    kw_of = {p[0]: p[1] for p in PRODUCTS}
    seq = [0]

    def row(c, seat, name, items, ex=None, late=False):
        seq[0] += 1
        r = [""] * len(FORM_HEADERS)
        r[idx["時間戳記"]] = datetime(2026, 11, 28, 9, 0) if late else datetime(2026, 11, 20, 8, seq[0])
        r[idx["學生班級"]], r[idx["學生座號"]], r[idx["學生姓名"]] = c, seat, name
        r[idx["連絡電話"]] = "0900000000"
        r[idx["我要......"]] = "更換尺寸" if ex else "購買新衣"
        for p, s, q in items:
            r[idx[f"{FORM_GRID[kw_of[p]]} [尺寸{s}]"]] = f"{q}件"
        if ex:
            r[idx["原購買資訊"]], r[idx["欲更換之衣服及尺寸"]] = ex
        return r

    return [
        row(504, 24, "測試二十五號", [("桃T", "135", 1), ("桃T", "145", 1), ("短T", "135", 1), ("短T", "145", 1), ("短褲", "145", 1), ("長T", "145", 1), ("長褲", "145", 1)]),
        row(101, 23, "測試一號", [("桃T", "105", 1), ("桃T", "115", 1), ("短T", "105", 1), ("短T", "115", 1), ("長T", "105", 1), ("長T", "115", 1), ("長褲", "105", 1)]),
        row(302, 33, "測試十三號", [("長褲", "135", 3)]),  # 先填錯，後面重填
        row(101, 27, "測試二號", [("長T", "115", 1), ("長褲", "115", 1)]),
        row(102, 5, "測試三號", [("長T", "125", 1), ("長T", "135", 1), ("長褲", "115", 1), ("長褲", "125", 1)]),
        row(102, 33, "測試四號", [("短褲", "125", 1), ("長T", "125", 2), ("長褲", "125", 1)]),
        row(104, 33, "測試六號", [("長T", "115", 2), ("長褲", "115", 2)]),
        row(302, 33, "測試十三號", [("長褲", "135", 1)]),
        row(304, 32, "測試十五號", [("桃T", "145", 1), ("短T", "145", 2), ("長T", "135", 1), ("長T", "145", 1)]),
        row(302, 23, "測試十二號", [], ("長運褲155*1", "長運衣135*1")),
        row(201, 5, "測試七號", [("長T", "145", 1), ("長褲", "145", 1)], late=True),  # 截止後才填
    ]


if __name__ == "__main__":
    if len(sys.argv) > 2 and sys.argv[1] == "--sample":
        build(sample_rows()).save(sys.argv[2])
    else:
        build().save(OUTPUT)
    print("ok")
