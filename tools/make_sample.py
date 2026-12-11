#!/usr/bin/env python3
"""架空の業務要件サンプル一式を再現可能に生成する。

題材: 株式会社サンプルワークス(架空) 社内備品貸出管理システム
生成物 (../sample/):
  requirements.docx      業務要件定義書
  requirements.xlsx      要件一覧(帳票レイアウト型) / 画面・項目一覧 / 改訂履歴 ほか
  flow.png               業務フロー図
  _ground-truth.json     仕込んだ問題の一覧

注意: ブラインド検証のため、構造化担当は本スクリプトと _ground-truth.json を
構造化完了まで読まないこと。
実在の会社・人物・資料とは一切関係のない完全な架空サンプルである。
"""
import json
import math
from datetime import date
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Cm, Pt, RGBColor

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from PIL import Image, ImageDraw, ImageFont

BASE = Path(__file__).resolve().parent.parent
OUT = BASE / "sample"
FONT_PATH = "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"
FONT_BOLD = "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc"

TITLE = "社内備品貸出管理システム"
COMPANY = "株式会社サンプルワークス"


# ---------------------------------------------------------------- docx
def _set_jp_font(run, name="游ゴシック", size=None, bold=None):
    run.font.name = name
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), name)
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold


def _shade(cell, hexcolor):
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), hexcolor)
    shd.set(qn("w:val"), "clear")
    cell._tc.get_or_add_tcPr().append(shd)


def make_docx(path: Path):
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = sec.bottom_margin = Cm(2.0)
    sec.left_margin = sec.right_margin = Cm(2.2)

    style = doc.styles["Normal"]
    style.font.name = "游ゴシック"
    style.font.size = Pt(10.5)
    style.element.rPr.rFonts.set(qn("w:eastAsia"), "游ゴシック")
    style.paragraph_format.space_after = Pt(6)
    style.paragraph_format.line_spacing = 1.15
    for name, size in (("Heading 1", 16), ("Heading 2", 13), ("Heading 3", 11.5)):
        s = doc.styles[name]
        s.font.name = "游ゴシック"
        s.font.size = Pt(size)
        s.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
        s.element.rPr.rFonts.set(qn("w:eastAsia"), "游ゴシック")

    hdr = sec.header.paragraphs[0]
    hdr.text = f"{TITLE}　業務要件定義書"
    hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for r in hdr.runs:
        _set_jp_font(r, size=8.5)
    ftr = sec.footer.paragraphs[0]
    ftr.text = "文書番号 BHS-REQ-001　第1.2版　社外秘"
    ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for r in ftr.runs:
        _set_jp_font(r, size=8.5)

    def p(text="", **kw):
        par = doc.add_paragraph()
        if text:
            _set_jp_font(par.add_run(text), **kw)
        return par

    def bullets(items):
        for it in items:
            par = doc.add_paragraph(style="List Bullet")
            _set_jp_font(par.add_run(it))

    def table(headers, rows, widths=None):
        t = doc.add_table(rows=1, cols=len(headers))
        t.style = "Table Grid"
        t.autofit = False
        if widths:
            for i, w in enumerate(widths):
                t.columns[i].width = Cm(w)
        for i, h in enumerate(headers):
            c = t.rows[0].cells[i]
            c.text = ""
            _set_jp_font(c.paragraphs[0].add_run(h), size=10, bold=True)
            _shade(c, "D9E2F0")
        for row in rows:
            cells = t.add_row().cells
            for i, v in enumerate(row):
                cells[i].text = ""
                _set_jp_font(cells[i].paragraphs[0].add_run(str(v)), size=10)
        doc.add_paragraph()
        return t

    # --- 表紙 ---
    for _ in range(4):
        p()
    par = p(COMPANY, size=13); par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    par = p(TITLE, size=24, bold=True); par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    par = p("業務要件定義書", size=20, bold=True); par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p(); p()
    for line in ("文書番号：BHS-REQ-001", "第1.2版", "2026年11月20日",
                 "作成：総務部 業務改善推進課", "承認：総務部長"):
        par = p(line, size=12); par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_page_break()

    doc.add_heading("改訂履歴", level=1)
    table(["版", "日付", "改訂内容", "作成者"], [
        ["0.8", "2026年10月15日", "初版(ドラフト)。総務部内レビュー用", "業務改善推進課"],
        ["1.0", "2026年10月29日", "部門長レビュー指摘を反映。棚卸し要件を追加", "業務改善推進課"],
        ["1.1", "2026年11月10日", "非機能要件(セキュリティ・バックアップ)を追記", "情報システム部"],
        ["1.2", "2026年11月20日", "業務ルール表を整理し、要件一覧・フロー図と版を合わせた", "業務改善推進課"],
    ], widths=[1.6, 3.2, 7.6, 3.6])

    doc.add_heading("1. 概要", level=1)
    doc.add_heading("1.1 目的", level=2)
    p("本書は、本社および2支店で共用する社内備品(ノートPC、プロジェクター、カメラ、"
      "計測器、会議用スピーカー等、約2,400点)の予約・貸出・返却を一元管理する"
      "「社内備品貸出管理システム」(以下、本システム)の業務要件を定義するものである。"
      "対象利用者は全社員約850名とし、総務部の窓口業務の省力化と、備品の所在・利用状況の"
      "可視化を目的とする。")
    doc.add_heading("1.2 背景と課題", level=2)
    p("現在、備品の貸出は総務部管理の共有スプレッドシートと紙の貸出簿で運用されている。"
      "拠点ごとに台帳が分かれているため、他拠点の在庫が分からず、同じ物品を重複して"
      "購入するケースが年数件発生している。また、返却期限を過ぎても督促が担当者の"
      "手作業に依存しており、延滞が1か月以上放置された事例もあった。棚卸しの際には"
      "物品の所在確認に毎回2週間程度を要している。")
    bullets([
        "台帳が拠点ごとに分散し、全社の在庫・所在が把握できない",
        "予約の重複や貸出簿への記入漏れにより、当日になって借りられないことがある",
        "延滞督促・棚卸しが手作業で、総務部の負荷が大きい",
        "利用実績が集計できず、購入・廃棄の判断材料がない",
    ])
    doc.add_heading("1.3 対象範囲", level=2)
    p("対象は、総務部が管理する共用備品の台帳管理、検索・予約、貸出申請と承認、"
      "受け渡し・返却、延滞管理、棚卸し、通知、利用実績の集計とする。"
      "個人に常時貸与するPC・携帯電話の管理(情報システム部所管)、消耗品の発注、"
      "固定資産の会計処理(減価償却等)は対象外とする。ただし備品台帳には取得価格と"
      "取得日を保持し、会計システムとは備品コードで突合できるようにする。")
    doc.add_heading("1.4 関連資料", level=2)
    bullets([
        "要件一覧・画面項目一覧(requirements.xlsx、本書と同版)",
        "業務フロー図(flow.png)",
        "社内備品管理規程(総務部、2024年4月改定)",
        "情報セキュリティ基本方針(情報システム部)",
    ])

    doc.add_heading("2. 用語定義", level=1)
    table(["用語", "定義"], [
        ["備品", "総務部が管理し、社員に貸し出す共用物品。1点ごとに備品コードを付与する"],
        ["備品管理者", "総務部の担当者。台帳の登録・棚卸し・窓口での受け渡しを行う"],
        ["利用者", "備品を予約・借用する一般社員"],
        ["貸出申請", "利用者が備品・期間を指定して行う予約兼貸出の申し込み"],
        ["延滞", "返却期限を過ぎても返却が記録されていない状態"],
        ["棚卸し", "台帳と現物を突き合わせて所在・状態を確認する定期作業"],
        ["点検中", "破損の疑い等により貸出を停止し、状態を確認している状態"],
    ], widths=[3.4, 12.6])

    doc.add_heading("3. 利用者と権限", level=1)
    table(["ロール", "対象", "主な権限"], [
        ["利用者", "全社員", "検索、予約・貸出申請、自分の申請の取消・延長、履歴照会"],
        ["部門長", "各部門の長", "自部門社員の貸出申請の承認・否認、自部門の利用状況照会"],
        ["備品管理者", "総務部担当者", "台帳管理、受け渡し・返却記録、棚卸し、延滞対応、集計"],
        ["システム管理者", "情報システム部", "マスタ管理、ロール付与、監査ログ照会"],
    ], widths=[3.2, 3.4, 9.4])
    p("認証は社内SSO(SAML連携)を用い、本システム独自のパスワードは保持しない。"
      "社員情報は人事システムから日次で連携し、退職者は自動で無効化する。"
      "退職予定者に貸出中の備品がある場合は、無効化の7日前に備品管理者へ通知する。")

    doc.add_heading("4. 業務概要", level=1)
    p("将来業務の流れは別紙の業務フロー図(flow.png)のとおりである。利用者はWeb画面から"
      "備品を検索して予約・貸出申請を行い、システムが空き状況を確認する。一定額以上の"
      "備品は部門長の承認を経て貸出が確定し、利用者は総務窓口でQRコードを提示して"
      "物品を受け取る。返却時も窓口でQRコードを読み取り、状態確認のうえ返却を記録する。"
      "支店では総務担当が窓口業務を代行するが、台帳と予約は全社で一元化する。")

    doc.add_heading("5. 機能要件", level=1)
    doc.add_heading("5.1 備品台帳管理", level=2)
    p("備品管理者は、備品コード、名称、カテゴリ、メーカー・型番、シリアル番号、"
      "取得価格、取得日、保管拠点・保管場所、写真、付属品、状態を登録・変更できる。"
      "備品コードは「B-」に続く6桁の連番とし、QRコードラベルを印刷できること。"
      "CSVによる一括登録・一括更新に対応し、登録時にはシリアル番号の重複をチェックする。"
      "廃棄した備品は削除せず「廃棄済」として履歴を残す。")
    doc.add_heading("5.2 検索・予約", level=2)
    p("利用者はカテゴリ、キーワード、保管拠点、利用したい期間で備品を検索でき、"
      "期間を指定した場合はその期間に借りられるものだけを表示できること。"
      "各備品の予約カレンダーを月単位で表示し、空き状況が一目で分かるようにする。"
      "予約は貸出予定日の60日前から受け付ける。同一備品・同一期間の重複予約は"
      "システムで防止し、申請の確定順に受け付ける。希望期間に空きがない場合は、"
      "同カテゴリの代替候補を提示する。")
    doc.add_heading("5.3 貸出申請・承認", level=2)
    p("利用者は備品、貸出期間、利用目的、利用場所を指定して申請する。"
      "取得価格が50,000円以上の備品については、申請者の部門長の承認を必要とし、"
      "50,000円未満の備品はシステムが自動で承認する。部門長は承認依頼一覧から"
      "承認・否認を行い、否認時は理由の入力を必須とする。申請から3営業日を過ぎても"
      "承認・否認が行われない場合は、部門長へ督促メールを送信する。"
      "貸出期間は原則として最大14日間とし、これを超える申請は画面でエラーとする。"
      "1人あたりの同時貸出は、予約確定分を含めて5点までとする。")
    doc.add_heading("5.4 貸出・返却", level=2)
    p("受け渡しは総務窓口(支店は総務担当席)で行い、備品管理者が備品のQRコードと"
      "利用者の社員証を読み取って貸出を記録する。予約した貸出予定日の翌営業日までに"
      "受け取りがない申請は自動で取り消し、利用者へ通知する。返却時も同様にQRコードを"
      "読み取り、付属品の有無と外観を確認して返却を記録する。貸出期間の延長は、"
      "次の予約が入っていない場合に限り1回まで申請できる。取消は貸出開始前まで可能とする。")
    doc.add_heading("5.5 延滞・破損対応", level=2)
    p("返却期限を過ぎた貸出は延滞として一覧表示し、期限の翌日から返却が記録されるまで、"
      "利用者へ毎日督促メールを送信する。延滞中の利用者は新規の予約を行えない。"
      "返却時に破損が見つかった場合や、利用者から紛失の申し出があった場合は、"
      "備品管理者が破損・紛失報告(発生日、状況、写真)を登録し、総務部内へ通知する。"
      "破損の疑いがある備品は「点検中」として貸出を停止する。")
    doc.add_heading("5.6 棚卸し", level=2)
    p("棚卸しは年2回(6月・12月)実施する。備品管理者は拠点・カテゴリを指定して"
      "棚卸し対象一覧を作成し、スマートフォンでQRコードを読み取って現物確認を記録する。"
      "貸出中の物品は借用者への確認依頼メールで所在を確認する。未確認のものは"
      "差異一覧として出力し、棚卸し結果を部門長へ報告できること。")
    doc.add_heading("5.7 通知", level=2)
    p("以下のタイミングでメール通知を行う。通知文面はテンプレートとして管理し、"
      "システム管理者が変更できること。")
    bullets([
        "申請受付・承認・否認・自動取消のとき(利用者宛)",
        "承認依頼および承認督促のとき(部門長宛)",
        "返却日が近づいたとき、適切なタイミングでリマインドを送信する(利用者宛)",
        "延滞が発生したとき(利用者宛、3日を超えた場合は部門長にも写しを送る)",
        "棚卸しの確認依頼のとき(借用者宛)",
    ])
    doc.add_heading("5.8 集計・履歴照会", level=2)
    p("備品管理者は、カテゴリ別・拠点別・部門別の貸出件数、稼働率、延滞件数を"
      "月次で集計し、CSVで出力できる。利用実績の少ない備品の一覧も出力でき、"
      "購入・廃棄計画の検討に使えるようにする。貸出履歴は備品ごと・利用者ごとに"
      "照会できるが、利用者が照会できるのは自分の履歴のみとする。")
    doc.add_heading("5.9 マスタ・権限管理", level=2)
    p("カテゴリ、保管拠点・保管場所、通知テンプレートをマスタとして管理する。"
      "ロール付与はシステム管理者のみが行える。台帳の変更、承認、受け渡し等の"
      "操作は監査ログに記録し、1年間保持する。")

    doc.add_heading("6. 業務ルール", level=1)
    table(["ID", "ルール", "内容"], [
        ["BR-01", "予約受付期間", "貸出予定日の60日前から前日まで予約を受け付ける"],
        ["BR-02", "最大貸出期間", "1回の貸出は最大14日間とする"],
        ["BR-03", "同時貸出上限", "1人あたり予約確定分を含めて5点まで"],
        ["BR-04", "承認基準", "取得価格50,000円以上の備品は部門長承認が必要。未満は自動承認"],
        ["BR-05", "重複予約の禁止", "同一備品・同一期間の予約は先着1件のみ確定する"],
        ["BR-06", "延長", "次の予約がない場合に限り、延長申請は1回まで"],
        ["BR-07", "延滞中の制限", "延滞がある利用者は新規予約不可"],
        ["BR-08", "受け取り期限", "貸出予定日の翌営業日までに受け取りがない申請は自動取消"],
        ["BR-09", "棚卸し", "年2回(6月・12月)実施し、結果を部門長へ報告する"],
    ], widths=[1.8, 3.8, 10.4])

    doc.add_heading("7. 状態遷移", level=1)
    doc.add_heading("7.1 備品の状態", level=2)
    table(["状態", "説明", "主な遷移先"], [
        ["貸出可能", "保管場所にあり、予約・貸出ができる", "予約済 / 貸出中 / 点検中"],
        ["予約済", "確定した予約がある(期間ごとに判定)", "貸出中 / 貸出可能"],
        ["貸出中", "利用者に貸し出されている", "貸出可能 / 点検中"],
        ["点検中", "破損の疑い等で貸出を停止している", "貸出可能 / 廃棄済"],
        ["廃棄済", "廃棄が決定し、台帳に履歴のみ残す", "―"],
    ], widths=[3.0, 7.4, 5.6])
    doc.add_heading("7.2 申請の状態", level=2)
    table(["状態", "説明"], [
        ["承認待ち", "部門長承認が必要な申請が承認を待っている"],
        ["確定", "承認(または自動承認)され、受け取りを待っている"],
        ["貸出中", "窓口で受け渡しが記録された"],
        ["返却済", "返却が記録された"],
        ["否認 / 取消", "部門長が否認した、または利用者・システムが取り消した"],
    ], widths=[3.4, 12.6])

    doc.add_heading("8. 画面・帳票", level=1)
    p("画面一覧と主な項目は要件一覧(requirements.xlsx)の「画面・項目一覧」シートに示す。"
      "帳票は、棚卸し差異一覧、月次利用実績、延滞一覧の3種とし、いずれもCSV出力と"
      "印刷用レイアウトを用意する。画面はPCブラウザを主とし、棚卸しの現物確認画面のみ"
      "スマートフォンでの利用を前提とする。")

    doc.add_heading("9. 非機能要件", level=1)
    doc.add_heading("9.1 可用性・運用時間", level=2)
    p("利用時間は平日7時から21時を基本とし、この時間帯の稼働率は99.5%以上を目標とする。"
      "計画停止は2週間前までに全社へ告知する。")
    doc.add_heading("9.2 性能", level=2)
    p("全社員約850名が利用し、同時接続は最大120名程度を想定する。通常の検索・申請操作で"
      "十分なレスポンスを確保し、棚卸し期間や月初などアクセスが集中するピーク時においても"
      "快適に利用できること。台帳件数は将来5,000点程度まで増えても支障がないようにする。")
    doc.add_heading("9.3 セキュリティ", level=2)
    p("社内SSO(SAML)で認証し、通信はTLSで暗号化する。ロールごとの画面・データ制御を行い、"
      "他人の貸出履歴は参照できないようにする。監査ログは改ざんできない形で1年間保持する。"
      "社外からのアクセスはVPN経由のみとする。")
    doc.add_heading("9.4 バックアップ", level=2)
    p("データベースは日次でバックアップし、30日分を保持する。障害時は前日のバックアップ"
      "時点まで復旧できることとし、復旧手順を運用手順書に定める。")
    doc.add_heading("9.5 対応環境", level=2)
    p("社内標準ブラウザ(Microsoft Edge、Google Chromeの最新版)で動作すること。"
      "棚卸し画面は社給スマートフォンのブラウザとカメラ(QR読取)で利用できること。")

    doc.add_heading("10. 移行・教育", level=1)
    p("既存の拠点別スプレッドシート3ファイル(約2,400点)を、備品コードを新規採番したうえで"
      "CSV一括登録で移行する。移行前にシリアル番号の重複と所在不明分を総務部で棚卸しして"
      "確定させる。利用者向けに15分程度の操作説明動画と簡易マニュアルを用意し、"
      "備品管理者向けには窓口業務の研修を拠点ごとに1回実施する。")

    doc.add_heading("11. 前提・制約", level=1)
    bullets([
        "人事システムとの社員情報連携は日次バッチ(CSV)とする",
        "会計システムとの連携は行わず、備品コードによる手動突合とする",
        "QRコードラベルと窓口用リーダーは総務部が調達する",
        "稼働開始は2027年4月を目標とし、2027年2月から本社で先行試行する",
        "予算は総務部の業務改善予算の範囲内とし、詳細は別途見積による",
    ])
    p("以上")

    doc.save(path)


# ---------------------------------------------------------------- xlsx
THIN = Side(style="thin", color="8A8A8A")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEAD_FILL = PatternFill("solid", fgColor="1F3A5F")
SUB_FILL = PatternFill("solid", fgColor="D9E2F0")
CAT_FILL = PatternFill("solid", fgColor="FFF2CC")
HEAD_FONT = Font(name="游ゴシック", size=11, bold=True, color="FFFFFF")
BASE_FONT = Font(name="游ゴシック", size=11)
WRAP = Alignment(wrap_text=True, vertical="center")
WRAP_TOP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _cell(ws, ref, value, font=BASE_FONT, fill=None, alignment=WRAP_TOP, border=BORDER):
    c = ws[ref]
    if value is not None:  # MergedCell は value 代入不可(書式のみ付ける)
        c.value = value
    c.font = font
    c.alignment = alignment
    c.border = border
    if fill:
        c.fill = fill
    return c


def make_xlsx(path: Path):
    wb = Workbook()

    # ---- 表紙 ----
    ws = wb.active
    ws.title = "表紙"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    for col, w in zip("ABCDEFG", (4, 22, 22, 22, 22, 22, 4)):
        ws.column_dimensions[col].width = w
    ws.merge_cells("B3:F3")
    _cell(ws, "B3", COMPANY, Font(name="游ゴシック", size=13), border=Border(),
          alignment=CENTER)
    ws.merge_cells("B5:F5")
    _cell(ws, "B5", TITLE, Font(name="游ゴシック", size=20, bold=True), border=Border(),
          alignment=CENTER)
    ws.merge_cells("B6:F6")
    _cell(ws, "B6", "要件一覧・画面項目一覧", Font(name="游ゴシック", size=16, bold=True),
          border=Border(), alignment=CENTER)
    for i, line in enumerate(("文書番号：BHS-REQ-002", "第1.2版　2026/11/20",
                              "作成：総務部 業務改善推進課", "",
                              "※本ファイルは業務要件定義書(BHS-REQ-001)と同版です。",
                              "※黄色のセルは総務部確認中、グレーは対象外を表します(現時点で該当なし)。")):
        r = 9 + i
        ws.merge_cells(f"B{r}:F{r}")
        _cell(ws, f"B{r}", line, border=Border(), alignment=CENTER)
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True

    # ---- 要件一覧(帳票レイアウト型) ----
    ws = wb.create_sheet("要件一覧")
    widths = {"A": 3, "B": 16, "C": 16, "D": 12, "E": 26, "F": 52, "G": 9,
              "H": 12, "I": 13, "J": 30, "K": 10}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    ws.column_dimensions["K"].hidden = True  # 旧ID(非表示列)
    ws.merge_cells("B1:J1")
    _cell(ws, "B1", f"{TITLE}　要件一覧",
          Font(name="游ゴシック", size=16, bold=True, color="1F3A5F"), border=Border(),
          alignment=Alignment(vertical="center"))
    ws.row_dimensions[1].height = 28
    ws.merge_cells("B2:J2")
    _cell(ws, "B2", "文書番号：BHS-REQ-002　／　第1.2版　／　2026/11/20　／　総務部 業務改善推進課",
          Font(name="游ゴシック", size=10), border=Border())
    ws.merge_cells("B3:J3")
    _cell(ws, "B3", "※優先度「高」は2027年4月の稼働開始に必須。「中」以下は稼働後の追加も可とする。"
                    "概算工数は情報システム部の粗い見積もり(人日)。",
          Font(name="游ゴシック", size=10, italic=True), border=Border())
    # 4行目は空行
    ws.row_dimensions[4].height = 8

    # 2段見出し(5〜6行目)
    ws.merge_cells("B5:C5")
    _cell(ws, "B5", "分類", HEAD_FONT, HEAD_FILL, CENTER)
    _cell(ws, "C5", None, HEAD_FONT, HEAD_FILL, CENTER)
    for col, label in (("D", "要件ID"), ("E", "要件名"), ("F", "要件概要"),
                       ("G", "優先度"), ("H", "担当部門"), ("I", "概算工数"), ("J", "備考")):
        ws.merge_cells(f"{col}5:{col}6")
        _cell(ws, f"{col}5", label, HEAD_FONT, HEAD_FILL, CENTER)
        _cell(ws, f"{col}6", None, HEAD_FONT, HEAD_FILL, CENTER)
    _cell(ws, "B6", "大分類", HEAD_FONT, HEAD_FILL, CENTER)
    _cell(ws, "C6", "中分類", HEAD_FONT, HEAD_FILL, CENTER)
    _cell(ws, "K5", "旧ID", HEAD_FONT, HEAD_FILL, CENTER)

    # (大分類, 中分類, ID, 要件名, 概要, 優先度, 担当, 工数, 備考, 旧ID)
    rows = [
        ("資産台帳", "登録", "FR-001", "資産の登録・変更",
         "資産コード、名称、カテゴリ、型番、シリアル番号、取得価格、取得日、保管拠点、写真、付属品を登録・変更できる",
         "高", "総務部", 8, "資産コードはB-＋6桁連番", "A-01"),
        ("資産台帳", "登録", "FR-002", "CSV一括登録",
         "拠点別台帳からの移行を想定し、CSVで一括登録・一括更新できる。シリアル番号の重複はエラー一覧を出す",
         "高", "総務部", "5人日", "約2,400点", "A-02"),
        ("資産台帳", "登録", "FR-003", "QRラベル印刷",
         "資産コードのQRコードラベルを1点ずつ／まとめて印刷できる",
         "高 ", "総務部", 3, "ラベル用紙は総務部調達", "A-03"),
        ("資産台帳", "廃棄", "FR-004", "廃棄処理",
         "廃棄した資産は削除せず「廃棄済」として履歴を残す",
         "中", "総務部", "2", "", "A-04"),
        ("予約・貸出", "検索", "FR-005", "資産検索",
         "カテゴリ、キーワード、保管拠点、利用期間で検索でき、期間内に借りられるものだけに絞り込める",
         "高", "総務部", 10, "", "B-01"),
        ("予約・貸出", "検索", "FR-006", "予約カレンダー表示",
         "資産ごとの空き状況を月単位のカレンダーで表示する",
         "高", "総務部", "約6", "", "B-02"),
        ("予約・貸出", "申請", "FR-007", "貸出申請",
         "資産、貸出期間、利用目的、利用場所を指定して申請する。予約は貸出予定日の60日前から受付。\n貸出期間は1回につき最長30日までとし、超える場合はエラーとする",
         "高", "総務部", 8, "重複予約は先着1件のみ確定", "B-03"),
        ("予約・貸出", "申請", "FR-008 ", "貸出上限チェック",
         "1人あたりの同時貸出は予約確定分を含めて3点までとし、超える申請は受け付けない",
         "高", "総務部", 2, "", "B-04"),
        ("予約・貸出", "申請", "FR-009", "代替候補の提示",
         "希望期間に空きがない場合、同カテゴリの代替候補を提示する",
         "中", "総務部", "4人日", "", "B-05"),
        ("予約・貸出", "承認", "FR-010", "部門長承認",
         "取得価格5万円以上の資産は部門長承認が必要。5万円未満は自動承認。否認時は理由必須",
         "高", "各部門", 6, "3営業日で督促メール", "C-01"),
        ("予約・貸出", "承認", "FR-011", "承認依頼一覧",
         "部門長が自部門の承認待ち申請を一覧し、まとめて承認できる",
         "中", "各部門", 3, "", "C-02"),
        # ← ここに空行(分類の切れ目)を入れる
        None,
        ("貸出・返却", "窓口", "FR-012", "受け渡し記録",
         "窓口でQRコードと社員証を読み取り、貸出を記録する。貸出予定日の翌営業日までに受け取りがない申請は自動取消",
         "高", "総務部", 5, "", "D-01"),
        ("貸出・返却", "窓口", "FR-013", "返却記録",
         "QRコードを読み取り、付属品の有無と外観を確認して返却を記録する",
         "高", "総務部", 4, "", "D-02"),
        ("貸出・返却", "窓口", "FR-014", "延長・取消",
         "次の予約がない場合に限り延長は1回まで。取消は貸出開始前まで可能",
         "中", "総務部", "3", "", "D-03"),
        ("貸出・返却", "延滞", "FR-015", "延滞管理",
         "延滞一覧を表示し、期限の翌日から毎日督促メールを送る。延滞中は新規予約不可",
         "高", "総務部", 4, "3日超で部門長にも写し", "D-04"),
        ("貸出・返却", "破損", "FR-016", "破損・紛失報告",
         "破損・紛失の報告(発生日、状況、写真)を登録し、総務部内へ通知する。破損の疑いがある資産は点検中にする",
         "中", "総務部", "3人日", "", "D-05"),
        ("棚卸し", "実施", "FR-017", "棚卸し対象作成・現物確認",
         "年２回(6月・12月)。拠点・カテゴリで対象一覧を作り、スマホでQRを読んで現物確認を記録する",
         "高", "総務部", 8, "貸出中は借用者へ確認依頼", "E-01"),
        ("棚卸し", "実施", "FR-018", "差異一覧",
         "未確認の資産を差異一覧として出力し、部門長へ報告できる",
         "中", "総務部", 3, "", "E-02"),
        ("通知・集計", "通知", "FR-019", "メール通知",
         "申請・承認・否認・自動取消・督促・棚卸し確認依頼をメールで通知する。返却前のリマインドも送る(送信時期は運用で調整)",
         "高", "情シス部", 5, "文面はテンプレート管理", "F-01"),
        ("通知・集計", "集計", "FR-020", "利用実績集計",
         "カテゴリ別・拠点別・部門別の貸出件数、稼働率、延滞件数を月次集計しCSV出力する",
         "中", "総務部", "約5", "", "F-02"),
        ("管理", "マスタ", "FR-021", "マスタ・権限管理",
         "カテゴリ、保管拠点・場所、通知テンプレート、ロール付与を管理する。社員情報は人事システムから日次連携",
         "高", "情シス部", 6, "SSO(SAML)認証", "G-01"),
        ("管理", "監査", "FR-022", "監査ログ",
         "台帳変更・承認・受け渡し等の操作を記録し、1年間保持する",
         "中", "情シス部", "－", "基盤側で対応想定", "G-02"),
    ]

    r = 7
    placed = []  # (row, data)
    for row in rows:
        if row is None:
            ws.row_dimensions[r].height = 8  # 分類の切れ目の空行
            r += 1
            continue
        placed.append((r, row))
        ws.row_dimensions[r].height = 42 if len(row[4]) > 60 else 30
        _cell(ws, f"B{r}", row[0], BASE_FONT, CAT_FILL, CENTER)
        _cell(ws, f"C{r}", row[1], BASE_FONT, None, CENTER)
        _cell(ws, f"D{r}", row[2], BASE_FONT, None, CENTER)
        _cell(ws, f"E{r}", row[3])
        _cell(ws, f"F{r}", row[4])
        _cell(ws, f"G{r}", row[5], BASE_FONT, None, CENTER)
        _cell(ws, f"H{r}", row[6], BASE_FONT, None, CENTER)
        _cell(ws, f"I{r}", row[7], BASE_FONT, None, CENTER)  # 数値と文字列が混在
        _cell(ws, f"J{r}", row[8])
        _cell(ws, f"K{r}", row[9], BASE_FONT, None, CENTER)
        r += 1

    # 大分類・中分類の縦結合(連続する同一値)
    for col_idx, col in ((0, "B"), (1, "C")):
        start = None
        prev = None
        seq = placed + [(None, None)]
        for row_no, data in seq:
            key = None if data is None else (
                data[0] if col_idx == 0 else (data[0], data[1]))
            contiguous = (start is not None and row_no is not None
                          and row_no == prev_row + 1)
            if key != prev or not contiguous:
                if start is not None and prev_row > start:
                    ws.merge_cells(f"{col}{start}:{col}{prev_row}")
                start = row_no
                prev = key
            if row_no is not None:
                prev_row = row_no

    r += 1
    ws.merge_cells(f"B{r}:J{r}")
    _cell(ws, f"B{r}", "※概算工数の合計は別紙の見積書を参照のこと。本一覧の工数は検討用の目安であり、"
                       "基盤構築・テスト・移行支援を含まない。",
          Font(name="游ゴシック", size=10, italic=True), border=Border())
    r += 1
    ws.merge_cells(f"B{r}:J{r}")
    _cell(ws, f"B{r}", "※非機能要件は業務要件定義書(BHS-REQ-001)9章を参照。",
          Font(name="游ゴシック", size=10, italic=True), border=Border())
    ws.freeze_panes = "D7"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.page_setup.fitToWidth = 1
    ws.print_title_rows = "1:6"
    ws.print_area = f"B1:J{r}"

    # ---- 画面・項目一覧 ----
    ws = wb.create_sheet("画面・項目一覧")
    for col, w in zip("ABCDEFGH", (3, 14, 24, 26, 14, 9, 12, 44)):
        ws.column_dimensions[col].width = w
    ws.merge_cells("B1:H1")
    _cell(ws, "B1", f"{TITLE}　画面・項目一覧",
          Font(name="游ゴシック", size=16, bold=True, color="1F3A5F"), border=Border(),
          alignment=Alignment(vertical="center"))
    ws.row_dimensions[1].height = 28
    ws.merge_cells("B2:H2")
    _cell(ws, "B2", "※主な画面のみ抜粋。必須欄の○は入力必須、△は条件付き必須。",
          Font(name="游ゴシック", size=10, italic=True), border=Border())
    ws.row_dimensions[3].height = 8
    for col, label in zip("BCDEFGH", ("画面ID", "画面名", "項目名", "型", "必須", "桁数", "備考")):
        _cell(ws, f"{col}4", label, HEAD_FONT, HEAD_FILL, CENTER)

    items = [
        ("SC-01", "資産検索", "カテゴリ", "選択", "", "", "マスタから選択"),
        ("SC-01", "資産検索", "キーワード", "文字列", "", "50", "名称・型番の部分一致"),
        ("SC-01", "資産検索", "利用期間(自〜至)", "日付", "", "", "指定時は空きのある資産のみ表示"),
        ("SC-02", "貸出申請", "資産コード", "文字列", "○", 8, "B-＋6桁"),
        ("SC-02", "貸出申請", "貸出開始日", "日付", "○", "", "60日前から予約可"),
        ("SC-02", "貸出申請", "返却予定日", "日付", "○", "", "開始日から30日以内"),
        ("SC-02", "貸出申請", "利用目的", "文字列", "○", "100文字", ""),
        ("SC-02", "貸出申請", "利用場所", "文字列", "〇", 50, "社外持ち出しの場合は行き先も記入"),
        ("SC-03", "承認依頼一覧", "申請者", "表示", "", "", "自部門の申請のみ"),
        ("SC-03", "承認依頼一覧", "取得価格", "数値", "", "9桁", "円単位。5万円以上が承認対象"),
        ("SC-03", "承認依頼一覧", "否認理由", "文字列", "△", "200文字", "否認時のみ必須"),
        ("SC-04", "資産台帳登録", "名称", "文字列", "○", 60, ""),
        ("SC-04", "資産台帳登録", "シリアル番号", "文字列", "△", 30, "ある場合は必須。重複チェックあり"),
        ("SC-04", "資産台帳登録", "取得価格", "数値", "○", "9", "円(税抜)"),
        ("SC-04", "資産台帳登録", "保管拠点・場所", "選択", "○", "", "本社／横浜支店／名古屋支店"),
        ("SC-04", "資産台帳登録", "写真", "ファイル", "", "", "jpg/png、5MBまで"),
        ("SC-05", "窓口受け渡し", "QRコード", "読取", "○", "", "資産コード"),
        ("SC-05", "窓口受け渡し", "社員証番号", "読取", "○", 10, ""),
        ("SC-06", "棚卸し現物確認", "QRコード", "読取", "○", "", "スマホのカメラで読取"),
        ("SC-06", "棚卸し現物確認", "状態", "選択", "○", "", "良好／要確認"),
    ]
    r = 5
    placed = []
    for it in items:
        placed.append((r, it))
        ws.row_dimensions[r].height = 24
        _cell(ws, f"B{r}", it[0], BASE_FONT, SUB_FILL, CENTER)
        _cell(ws, f"C{r}", it[1], BASE_FONT, SUB_FILL, CENTER)
        _cell(ws, f"D{r}", it[2])
        _cell(ws, f"E{r}", it[3], BASE_FONT, None, CENTER)
        _cell(ws, f"F{r}", it[4], BASE_FONT, None, CENTER)
        _cell(ws, f"G{r}", it[5], BASE_FONT, None, CENTER)  # 数値/文字列/単位付き混在
        _cell(ws, f"H{r}", it[6])
        r += 1
    for col in ("B", "C"):
        start, prev, prev_row = None, None, None
        for row_no, data in placed + [(None, None)]:
            key = None if data is None else data[0]
            if key != prev:
                if start is not None and prev_row > start:
                    ws.merge_cells(f"{col}{start}:{col}{prev_row}")
                start, prev = row_no, key
            if row_no is not None:
                prev_row = row_no
    ws.freeze_panes = "B5"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1

    # ---- 改訂履歴 ----
    ws = wb.create_sheet("改訂履歴")
    for col, w in zip("ABCDEF", (3, 10, 18, 62, 20, 20)):
        ws.column_dimensions[col].width = w
    ws.merge_cells("B1:F1")
    _cell(ws, "B1", "改訂履歴", Font(name="游ゴシック", size=16, bold=True, color="1F3A5F"),
          border=Border(), alignment=Alignment(vertical="center"))
    ws.row_dimensions[1].height = 28
    for col, label in zip("BCDEF", ("版", "日付", "改訂内容", "作成者", "承認者")):
        _cell(ws, f"{col}3", label, HEAD_FONT, HEAD_FILL, CENTER)
    history = [
        ("0.8", date(2026, 10, 15), "初版(ドラフト)", "業務改善推進課", "―"),
        ("1.0", "2026年10月29日", "部門長レビュー反映、棚卸し要件(FR-017/018)を追加",
         "業務改善推進課", "総務部長"),
        ("1.1", "2026/11/10", "画面・項目一覧を追加", "情報システム部", "総務部長"),
        ("1.2", "R8.11.20", "業務要件定義書と版を合わせ、備考欄を整理",
         "業務改善推進課", "総務部長"),
    ]
    r = 4
    for h in history:
        ws.row_dimensions[r].height = 26
        _cell(ws, f"B{r}", h[0], BASE_FONT, None, CENTER)
        c = _cell(ws, f"C{r}", h[1], BASE_FONT, None, CENTER)  # 日付型と文字列が混在
        if isinstance(h[1], date):
            c.number_format = "yyyy/mm/dd"
        _cell(ws, f"D{r}", h[2])
        _cell(ws, f"E{r}", h[3], BASE_FONT, None, CENTER)
        _cell(ws, f"F{r}", h[4], BASE_FONT, None, CENTER)
        r += 1

    wb.save(path)


# ---------------------------------------------------------------- flow.png
def make_flow(path: Path):
    W, H = 2000, 1880
    img = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(img)
    f_title = ImageFont.truetype(FONT_BOLD, 46, index=0)
    f_sub = ImageFont.truetype(FONT_PATH, 26, index=0)
    f_box = ImageFont.truetype(FONT_BOLD, 32, index=0)
    f_small = ImageFont.truetype(FONT_PATH, 26, index=0)
    f_label = ImageFont.truetype(FONT_BOLD, 28, index=0)
    INK, LINE = (30, 40, 55), (70, 85, 110)
    BLUE, GREEN, AMBER, GREY = (219, 231, 248), (220, 240, 224), (253, 238, 205), (238, 238, 238)

    def text_center(cx, cy, lines, fonts=None, gap=8):
        fonts = fonts or [f_box] * len(lines)
        heights = [d.textbbox((0, 0), t, font=f)[3] for t, f in zip(lines, fonts)]
        y = cy - (sum(heights) + gap * (len(lines) - 1)) / 2
        for t, f, h in zip(lines, fonts, heights):
            w = d.textlength(t, font=f)
            d.text((cx - w / 2, y), t, font=f, fill=INK)
            y += h + gap

    def box(cx, cy, w, h, lines, fill=BLUE, fonts=None):
        d.rounded_rectangle([cx - w/2, cy - h/2, cx + w/2, cy + h/2],
                            radius=18, fill=fill, outline=LINE, width=3)
        text_center(cx, cy, lines, fonts)
        return (cx, cy, w, h)

    def oval(cx, cy, w, h, label):
        d.ellipse([cx - w/2, cy - h/2, cx + w/2, cy + h/2],
                  fill=GREY, outline=LINE, width=3)
        text_center(cx, cy, [label])

    def diamond(cx, cy, w, h, lines):
        pts = [(cx, cy - h/2), (cx + w/2, cy), (cx, cy + h/2), (cx - w/2, cy)]
        d.polygon(pts, fill=AMBER, outline=LINE, width=3)
        text_center(cx, cy, lines)
        return pts

    def arrow(points):
        d.line(points, fill=LINE, width=4, joint="curve")
        (x1, y1), (x2, y2) = points[-2], points[-1]
        ang = math.atan2(y2 - y1, x2 - x1)
        for da in (2.75, -2.75):
            d.line([(x2, y2), (x2 + 22 * math.cos(ang + da),
                               y2 + 22 * math.sin(ang + da))], fill=LINE, width=4)

    def label(x, y, s):
        w = d.textlength(s, font=f_label)
        d.rectangle([x - w/2 - 8, y - 4, x + w/2 + 8, y + 40], fill="white")
        d.text((x - w/2, y), s, font=f_label, fill=(160, 60, 30))

    C, L, R = 1000, 430, 1570
    d.text((C - d.textlength(f"{TITLE}　業務フロー図", font=f_title) / 2, 36),
           f"{TITLE}　業務フロー図", font=f_title, fill=(31, 58, 95))
    sub = "貸出申請から返却まで　／　総務部 業務改善推進課　2026年11月20日　第1.2版"
    d.text((C - d.textlength(sub, font=f_sub) / 2, 100), sub, font=f_sub, fill=(90, 100, 115))

    oval(C, 195, 260, 76, "開始")
    arrow([(C, 233), (C, 278)])
    box(C, 335, 560, 110, ["備品を検索して予約・貸出申請", "［利用者］"],
        fonts=[f_box, f_small])
    arrow([(C, 390), (C, 438)])
    box(C, 495, 560, 110, ["空き状況・期間チェック", "［システム］予約は60日前から"],
        fill=GREEN, fonts=[f_box, f_small])
    arrow([(C, 550), (C, 600)])
    diamond(C, 700, 540, 200, ["取得価格が", "100,000円以上？"])

    # 分岐1: いいえ→自動承認(左) / はい→部門長承認(右)
    arrow([(C - 270, 700), (L, 700), (L, 812)])
    label(580, 655, "いいえ")
    arrow([(C + 270, 700), (R, 700), (R, 812)])
    label(1420, 655, "はい")
    box(L, 870, 480, 110, ["自動承認", "［システム］"], fill=GREEN,
        fonts=[f_box, f_small])
    box(R, 870, 520, 110, ["部門長承認", "［部門長］否認時は理由を通知"],
        fonts=[f_box, f_small])
    arrow([(L, 925), (L, 985), (C - 120, 985), (C - 120, 1022)])
    arrow([(R, 925), (R, 985), (C + 120, 985), (C + 120, 1022)])
    box(C, 1080, 560, 110, ["貸出確定・受取案内を通知", "［システム］"], fill=GREEN,
        fonts=[f_box, f_small])
    arrow([(C, 1135), (C, 1180)])
    box(C, 1238, 560, 110, ["総務窓口で受け渡し", "QRコードと社員証を読取"],
        fonts=[f_box, f_small])
    arrow([(C, 1293), (C, 1338)])
    box(C, 1396, 560, 110, ["利用・返却、状態確認", "［利用者／備品管理者］"],
        fonts=[f_box, f_small])
    arrow([(C, 1451), (C, 1492)])
    diamond(C, 1582, 460, 180, ["破損・紛失", "あり？"])

    arrow([(C - 230, 1582), (L, 1582), (L, 1668)])
    label(600, 1537, "なし")
    arrow([(C + 230, 1582), (R, 1582), (R, 1668)])
    label(1400, 1537, "あり")
    box(L, 1720, 420, 100, ["返却完了を記録"])
    box(R, 1720, 540, 100, ["破損・紛失報告を登録し", "総務部へ通知"],
        fonts=[f_box, f_box])
    arrow([(L, 1770), (L, 1818), (C - 140, 1818)])
    arrow([(R, 1770), (R, 1818), (C + 140, 1818)])
    oval(C, 1818, 260, 76, "終了")

    img.save(path)


# ---------------------------------------------------------------- ground truth
GROUND_TRUTH = [
    {
        "id": "GT-01", "type": "矛盾",
        "summary": "最大貸出期間が要件定義書では14日間、要件一覧では30日になっている",
        "sources": ["docx 5.3節・業務ルールBR-02",
                    "xlsx 要件一覧 FR-007 / 画面・項目一覧 SC-02 返却予定日"],
        "keywords": ["貸出期間", "14日", "30日"],
    },
    {
        "id": "GT-02", "type": "矛盾",
        "summary": "部門長承認が必要な取得価格の基準が定義書・一覧では50,000円(5万円)以上、"
                   "フロー図では100,000円以上になっている",
        "sources": ["docx 5.3節・業務ルールBR-04", "xlsx 要件一覧 FR-010",
                    "flow.png 承認分岐の条件"],
        "keywords": ["取得価格", "承認", "50,000", "100,000"],
    },
    {
        "id": "GT-03", "type": "矛盾",
        "summary": "1人あたりの同時貸出上限(予約確定分含む)が定義書では5点、"
                   "要件一覧では3点になっている",
        "sources": ["docx 5.3節・業務ルールBR-03", "xlsx 要件一覧 FR-008"],
        "keywords": ["同時貸出", "5点", "3点"],
    },
    {
        "id": "GT-04", "type": "欠け",
        "summary": "破損・紛失報告を登録して総務部へ通知するところまでしかなく、"
                   "修理・弁償(費用負担)・廃棄判断の流れと、紛失した備品の状態遷移が未定義",
        "sources": ["docx 5.5節・7.1節 状態遷移", "xlsx 要件一覧 FR-016",
                    "flow.png 破損・紛失分岐"],
        "keywords": ["破損", "紛失", "費用負担"],
    },
    {
        "id": "GT-05", "type": "欠け",
        "summary": "部門長が不在・長期休暇の場合の代理承認(代行者・エスカレーション)が"
                   "未定義で、3営業日後の督促メールしか定められていない",
        "sources": ["docx 5.3節", "xlsx 要件一覧 FR-010"],
        "keywords": ["代理承認", "部門長", "不在"],
    },
    {
        "id": "GT-06", "type": "曖昧",
        "summary": "性能要件が「十分なレスポンス」「快適に利用できる」のみで、"
                   "応答時間などの測定可能な基準がない",
        "sources": ["docx 9.2節 性能"],
        "keywords": ["レスポンス", "性能", "快適"],
    },
    {
        "id": "GT-07", "type": "曖昧",
        "summary": "返却前リマインドの送信時期が「返却日が近づいたら適切なタイミング」"
                   "(一覧では「運用で調整」)で、具体的な日数・回数が未定",
        "sources": ["docx 5.7節 通知", "xlsx 要件一覧 FR-019"],
        "keywords": ["リマインド", "返却日", "適切なタイミング"],
    },
    {
        "id": "GT-08", "type": "用語ゆれ",
        "summary": "同じ対象が定義書では「備品」(一部「物品」)、要件一覧・画面項目一覧では"
                   "「資産」(資産台帳・資産コード・資産検索)と呼ばれており、用語定義は"
                   "「備品」のみ",
        "sources": ["docx 2章 用語定義・1.2節・4章・5.6節",
                    "xlsx 要件一覧 資産台帳 / 画面・項目一覧 資産検索ほか"],
        "keywords": ["備品", "資産", "物品"],
    },
]


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    make_docx(OUT / "requirements.docx")
    make_xlsx(OUT / "requirements.xlsx")
    make_flow(OUT / "flow.png")
    (OUT / "_ground-truth.json").write_text(
        json.dumps(GROUND_TRUTH, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8")
    for name in ("requirements.docx", "requirements.xlsx", "flow.png",
                 "_ground-truth.json"):
        p = OUT / name
        print(f"{p}  {p.stat().st_size:,} bytes")


if __name__ == "__main__":
    main()
