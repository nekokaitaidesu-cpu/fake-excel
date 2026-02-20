"""
偽Excel風アプリケーション - "ProSheet 365"
デタラメ入力が有能なビジネスマンの仕事に変わるジョークアプリ

必要ライブラリ: openpyxl（xlsx書き出し用、pip install openpyxl）
実行: python fake_excel.py
"""

import tkinter as tk
from tkinter import ttk, font as tkfont, filedialog, messagebox
import random
import string
import datetime
import os

# ============================================================
# 定数・設定
# ============================================================

EXCEL_GREEN = "#217346"
EXCEL_DARK_GREEN = "#185C37"
EXCEL_LIGHT_GREEN = "#E2EFDA"
EXCEL_HEADER_BG = "#D6DCE4"
EXCEL_GRID_LINE = "#D4D4D4"
EXCEL_SELECT_BLUE = "#4472C4"
EXCEL_SELECT_BG = "#D9E2F3"
EXCEL_WHITE = "#FFFFFF"
EXCEL_FORMULA_BAR_BG = "#F3F3F3"

VISIBLE_ROWS = 35
VISIBLE_COLS = 15
TOTAL_ROWS = 9999
COL_WIDTH = 90
ROW_HEIGHT = 22
ROW_HEADER_WIDTH = 45

# ビジネス用語・関数の置換リスト
BUSINESS_TERMS = [
    # Excel関数系
    "=VLOOKUP(A2, Master!$A$1:$F$100, 3, FALSE)",
    "=VLOOKUP(B5, Sheet2!$A:$D, 4, FALSE)",
    "=VLOOKUP(C{r}, 売上DB!$A$1:$H$500, 5, FALSE)",
    "=SUMIFS(Data!C:C, Data!A:A, \">2024/01/01\")",
    "=SUMIFS(売上!D:D, 売上!B:B, \"東京\", 売上!A:A, \">=\"&DATE(2025,1,1))",
    "=SUMPRODUCT((A2:A100=\"完了\")*(C2:C100))",
    "=INDEX(Master!B:B, MATCH(A{r}, Master!A:A, 0))",
    "=INDEX(MATCH(1,(部門=B2)*(月度=C$1),0))",
    "=IFERROR(VLOOKUP(A{r}, 顧客DB!A:E, 3, FALSE), \"未登録\")",
    "=IFERROR(INDEX(価格表!$B:$B,MATCH(D{r},価格表!$A:$A,0)),\"-\")",
    "=COUNTIFS(Status!A:A, \"未完了\", Status!C:C, \"<\"&TODAY())",
    "=IF(AND(D{r}>100000, E{r}=\"承認済\"), \"◎\", IF(D{r}>50000, \"○\", \"△\"))",
    "=ROUND(AVERAGE(C2:C{r})*1.08, 0)",
    "=TEXT(TODAY(), \"yyyy/mm/dd\")&\" 更新\"",
    "=CONCATENATE(B{r}, \"_\", TEXT(A{r}, \"yyyymmdd\"), \"_v2\")",
    "=OFFSET($A$1, COUNTA($A:$A)-1, 0)",
    "=SUBTOTAL(9, D2:D{r})",
    "=PERCENTILE.INC(Score!B:B, 0.75)",
    "=FORECAST.ETS(DATE(2026,3,1), B2:B{r}, A2:A{r})",
    "=XLOOKUP(G2, 商品マスタ!A:A, 商品マスタ!C:C, \"該当なし\")",
    "=LET(x, FILTER(A2:D100, C2:C100>10000), SORT(x, 4, -1))",
    "=LAMBDA(x, y, x*y*(1+税率))(D{r}, E{r})",
    # 金額系
    "¥12,450,000",
    "¥3,280,500",
    "¥845,000",
    "¥28,900,000",
    "¥156,200",
    "¥1,025,400",
    "¥67,340,000",
    "¥4,590,800",
    "¥920,150",
    "¥15,780,000",
    "$125,000.00",
    "$2,340.50",
    "€89,500.00",
    # パーセンテージ・実績系
    "前年比 125% 達成",
    "前年比 98.3%",
    "前年比 142% ↑",
    "YoY +23.5%",
    "達成率 108.7%",
    "達成率 94.2% (未達)",
    "進捗率 87%",
    "利益率 12.4%",
    "原価率 68.2%",
    "粗利率 31.8%",
    "ROI 215%",
    "CAGR 8.7%",
    # ステータス系
    "Pending Review",
    "Approved",
    "承認済",
    "差戻し",
    "要確認",
    "対応中",
    "完了",
    "Critical Error Check",
    "Under Investigation",
    "Escalated to Manager",
    "見積提出済",
    "契約締結待ち",
    "検収完了",
    "請求書発行済",
    "入金確認済",
    "N/A",
    "TBD",
    "WIP",
    "ASAP対応",
    # 日付系
    "2025/04/01",
    "2025/12/31",
    "2026/01/15",
    "2026/03/31",
    "2025/09/30",
    "FY2025 Q3",
    "FY2025 Q4",
    "FY2026 Q1",
    # 部門・プロジェクト系
    "営業本部 第一営業部",
    "経営企画室",
    "DX推進プロジェクト",
    "基幹システム刷新PJ",
    "クラウド移行Phase2",
    "グローバル展開TF",
    "コスト削減施策 #A-042",
    "品質改善タスク B-017",
    "新規事業開発 PoC",
    "M&A検討案件 #2025-003",
    # 人名・担当系
    "田中部長 承認",
    "鈴木課長 レビュー中",
    "佐藤（経理）確認済",
    "担当: 山田",
    "CC: 高橋、伊藤",
    # その他リアルな数値
    "1,247",
    "3,580",
    "42",
    "189",
    "2,901",
    "56,230",
    "780",
    "99.97%",
    "0.003",
    "-¥2,450,000",
    "±5.2%",
]

# ランダム装飾用の色
HIGHLIGHT_COLORS = [
    "#FFFF00",  # 黄色（警告）
    "#FFC7CE",  # 薄い赤（エラー）
    "#C6EFCE",  # 薄い緑（OK）
    "#BDD7EE",  # 薄い青（情報）
    "#FCE4D6",  # 薄いオレンジ
    "#E2EFDA",  # Excel薄緑
]

TEXT_COLORS = [
    "#000000",  # 黒
    "#FF0000",  # 赤
    "#0000FF",  # 青
    "#006100",  # 濃い緑
    "#9C0006",  # 暗い赤
    "#C65911",  # オレンジ
]

FONT_FAMILIES = [
    "Yu Gothic UI",
    "Meiryo UI",
    "Arial",
    "Calibri",
    "ＭＳ ゴシック",
    "ＭＳ Ｐゴシック",
    "メイリオ",
    "Consolas",
]


def col_letter(index):
    """0-based index を Excel列文字に変換 (A, B, ..., Z, AA, AB, ...)"""
    result = ""
    while True:
        result = chr(65 + index % 26) + result
        index = index // 26 - 1
        if index < 0:
            break
    return result


class FakeExcelApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Microsoft Excel - 2025年度_売上実績管理表_v3.2_最終版(確定).xlsx")
        self.root.geometry("1280x780")
        self.root.configure(bg=EXCEL_WHITE)
        self.root.minsize(800, 500)

        # アイコン設定（無くてもOK）
        try:
            self.root.iconbitmap(default="")
        except Exception:
            pass

        # 状態管理
        self.cell_data = {}       # (row, col) -> text
        self.cell_formats = {}    # (row, col) -> {bg, fg, bold, font}
        self.current_row = 0
        self.current_col = 0
        self.scroll_row = 0
        self.scroll_col = 0
        self.editing = False
        self.boss_mode = False
        self.total_keystrokes = 0
        self.total_cells_filled = 0

        # 初期データを生成（既に作業中に見せる）
        self._generate_initial_data()

        # UIを構築
        self._build_ui()

        # キーバインド
        self.root.bind("<F12>", self._toggle_boss_mode)
        self.root.bind("<Escape>", self._cancel_edit)
        self.root.bind("<F11>", self._toggle_fullscreen)
        self.root.bind("<Control-s>", self._save_as_xlsx)
        self.root.bind("<Control-S>", self._save_as_xlsx)

        # 初回描画
        self.root.after(100, self._redraw)

    # ============================================================
    # 初期データ生成
    # ============================================================
    def _generate_initial_data(self):
        """起動時に既にデータが入っているように見せる"""
        # ヘッダー行
        headers = [
            "管理番号", "部門", "担当者", "案件名", "売上金額",
            "原価", "粗利", "粗利率", "ステータス", "更新日",
            "備考", "承認者", "優先度", "カテゴリ", "納期"
        ]
        for c, h in enumerate(headers):
            self.cell_data[(0, c)] = h
            self.cell_formats[(0, c)] = {
                "bg": EXCEL_DARK_GREEN, "fg": "#FFFFFF",
                "bold": True, "font": "Yu Gothic UI"
            }

        # 数行のサンプルデータ
        sample_rows = [
            ["A-001", "営業一部", "田中太郎", "基幹システム導入", "¥28,900,000",
             "¥18,200,000", "¥10,700,000", "37.0%", "契約締結待ち", "2025/11/20",
             "Q4計上予定", "鈴木部長", "高", "SI", "2026/03/31"],
            ["A-002", "営業二部", "佐藤花子", "クラウド移行PJ", "¥15,780,000",
             "¥9,450,000", "¥6,330,000", "40.1%", "進行中", "2025/12/01",
             "", "高橋部長", "中", "クラウド", "2026/06/30"],
            ["A-003", "経営企画", "山田一郎", "DX推進コンサル", "¥4,590,800",
             "¥2,800,000", "¥1,790,800", "39.0%", "完了", "2025/10/15",
             "検収済", "伊藤本部長", "高", "コンサル", "2025/12/31"],
            ["A-004", "営業一部", "鈴木健太", "データ分析基盤", "¥67,340,000",
             "¥42,100,000", "¥25,240,000", "37.5%", "提案中", "2025/12/10",
             "来週プレゼン", "鈴木部長", "最高", "DX", "2026/09/30"],
            ["A-005", "営業三部", "高橋美咲", "セキュリティ対策", "¥3,280,500",
             "¥2,100,000", "¥1,180,500", "36.0%", "見積提出済", "2025/11/28",
             "競合あり", "中村部長", "中", "セキュリティ", "2026/01/31"],
        ]
        for r, row_data in enumerate(sample_rows, start=1):
            for c, val in enumerate(row_data):
                self.cell_data[(r, c)] = val
                # 一部にフォーマット適用
                if c == 8:  # ステータス列
                    if val == "完了":
                        self.cell_formats[(r, c)] = {
                            "bg": "#C6EFCE", "fg": "#006100",
                            "bold": True, "font": "Yu Gothic UI"
                        }
                    elif "提案" in val or "見積" in val:
                        self.cell_formats[(r, c)] = {
                            "bg": "#BDD7EE", "fg": "#000000",
                            "bold": False, "font": "Yu Gothic UI"
                        }
                if c == 4 or c == 5 or c == 6:  # 金額列
                    self.cell_formats.setdefault((r, c), {}).update({"font": "Consolas"})
                if c == 12 and val in ("高", "最高"):
                    self.cell_formats[(r, c)] = {
                        "bg": "#FFC7CE", "fg": "#9C0006",
                        "bold": True, "font": "Yu Gothic UI"
                    }

        self.current_row = len(sample_rows) + 1
        self.current_col = 0
        self.total_cells_filled = len(sample_rows) * len(headers)

    # ============================================================
    # UI構築
    # ============================================================
    def _build_ui(self):
        # --- メニューバー風（飾り） ---
        self.menubar = tk.Menu(self.root)
        for label in ["ファイル(F)", "ホーム(H)", "挿入(N)", "ページレイアウト(P)",
                       "数式(M)", "データ(A)", "校閲(R)", "表示(W)", "ヘルプ(E)"]:
            menu = tk.Menu(self.menubar, tearoff=0)
            menu.add_command(label="(この機能はダミーです)")
            self.menubar.add_cascade(label=label, menu=menu)
        self.empty_menu = tk.Menu(self.root)  # Boss Mode用の空メニュー
        self.root.config(menu=self.menubar)

        # --- リボンバー風（簡易） ---
        ribbon = tk.Frame(self.root, bg="#F3F3F3", height=40)
        ribbon.pack(fill=tk.X, side=tk.TOP)
        ribbon.pack_propagate(False)

        # 保存ボタン（実際に動作する）
        save_btn = tk.Label(ribbon, text="💾 保存(xlsx)", bg="#F3F3F3", fg="#217346",
                            font=("Yu Gothic UI", 8, "bold"), padx=8, cursor="hand2")
        save_btn.pack(side=tk.LEFT, pady=2)
        save_btn.bind("<Button-1>", self._save_as_xlsx)
        save_btn.bind("<Enter>", lambda e, w=save_btn: w.configure(bg="#D6E4F0"))
        save_btn.bind("<Leave>", lambda e, w=save_btn: w.configure(bg="#F3F3F3"))

        ribbon_buttons = [
            "│",
            "📋 貼り付け", "✂ 切り取り", "📝 コピー",
            "│", "B", "I", "U", "│",
            "🔤 フォント", "📊 条件付き書式", "📈 グラフ挿入",
            "│", "Σ オートSUM", "🔽 フィルタ", "⟳ 更新"
        ]
        for btn_text in ribbon_buttons:
            if btn_text == "│":
                sep = tk.Frame(ribbon, width=1, bg="#CCCCCC")
                sep.pack(side=tk.LEFT, fill=tk.Y, padx=4, pady=5)
            else:
                b = tk.Label(ribbon, text=btn_text, bg="#F3F3F3", fg="#333333",
                             font=("Yu Gothic UI", 8), padx=6, cursor="hand2")
                b.pack(side=tk.LEFT, pady=2)
                b.bind("<Enter>", lambda e, w=b: w.configure(bg="#D6E4F0"))
                b.bind("<Leave>", lambda e, w=b: w.configure(bg="#F3F3F3"))

        # --- 名前ボックス＋数式バー ---
        formula_frame = tk.Frame(self.root, bg=EXCEL_FORMULA_BAR_BG, height=26)
        formula_frame.pack(fill=tk.X, side=tk.TOP)
        formula_frame.pack_propagate(False)

        self.name_box = tk.Entry(formula_frame, width=8, font=("Calibri", 10),
                                 relief=tk.SOLID, bd=1, justify=tk.CENTER)
        self.name_box.pack(side=tk.LEFT, padx=(2, 0), pady=2)
        self.name_box.insert(0, "A1")
        self.name_box.configure(state="readonly")

        tk.Label(formula_frame, text=" fx ", bg=EXCEL_FORMULA_BAR_BG,
                 font=("Calibri", 10, "italic"), fg="#666666").pack(side=tk.LEFT)

        sep = tk.Frame(formula_frame, width=1, bg="#CCCCCC")
        sep.pack(side=tk.LEFT, fill=tk.Y, padx=2, pady=3)

        self.formula_entry = tk.Entry(formula_frame, font=("Calibri", 10),
                                       relief=tk.FLAT, bg=EXCEL_WHITE)
        self.formula_entry.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=2, pady=2)

        # --- メインエリア（Canvas + スクロールバー） ---
        main_frame = tk.Frame(self.root, bg=EXCEL_WHITE)
        main_frame.pack(fill=tk.BOTH, expand=True)

        self.canvas = tk.Canvas(main_frame, bg=EXCEL_WHITE, highlightthickness=0)
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.v_scroll = ttk.Scrollbar(main_frame, orient=tk.VERTICAL,
                                       command=self._on_v_scroll)
        self.v_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        self.h_scroll = ttk.Scrollbar(self.root, orient=tk.HORIZONTAL,
                                       command=self._on_h_scroll)
        self.h_scroll.pack(fill=tk.X, side=tk.BOTTOM)

        # スクロールバー初期設定
        self._update_scrollbars()

        # --- ステータスバー ---
        status_frame = tk.Frame(self.root, bg=EXCEL_GREEN, height=24)
        status_frame.pack(fill=tk.X, side=tk.BOTTOM)
        status_frame.pack_propagate(False)

        self.status_left = tk.Label(status_frame, text="準備完了",
                                     bg=EXCEL_GREEN, fg="white",
                                     font=("Yu Gothic UI", 8), anchor=tk.W)
        self.status_left.pack(side=tk.LEFT, padx=8)

        self.status_right = tk.Label(status_frame, text="",
                                      bg=EXCEL_GREEN, fg="white",
                                      font=("Yu Gothic UI", 8), anchor=tk.E)
        self.status_right.pack(side=tk.RIGHT, padx=8)

        self.status_mode = tk.Label(status_frame, text="  入力  ",
                                     bg=EXCEL_DARK_GREEN, fg="white",
                                     font=("Yu Gothic UI", 8))
        self.status_mode.pack(side=tk.RIGHT, padx=2)

        # --- 入力用の隠しEntry ---
        self.edit_entry = tk.Entry(self.canvas, font=("Calibri", 11),
                                    relief=tk.SOLID, bd=2,
                                    highlightcolor=EXCEL_SELECT_BLUE,
                                    highlightthickness=1)
        self.edit_entry.bind("<Return>", self._on_enter)
        self.edit_entry.bind("<Tab>", self._on_tab)
        self.edit_entry.bind("<Up>", lambda e: self._move_cursor(-1, 0))
        self.edit_entry.bind("<Down>", lambda e: self._move_cursor(1, 0))
        self.edit_entry.bind("<Left>", self._on_left)
        self.edit_entry.bind("<Right>", self._on_right)
        self.edit_entry.bind("<KeyPress>", self._on_keypress)

        # Canvasイベント
        self.canvas.bind("<Configure>", self._on_resize)
        self.canvas.bind("<Button-1>", self._on_click)
        self.canvas.bind("<MouseWheel>", self._on_mousewheel)

        # --- Boss Mode オーバーレイ ---
        self.boss_frame = tk.Frame(self.root, bg="#0078D4")
        self.boss_canvas = tk.Canvas(self.boss_frame, bg="#0078D4",
                                      highlightthickness=0)
        self.boss_canvas.pack(fill=tk.BOTH, expand=True)

        # フォーカスを入力欄に
        self.root.after(200, lambda: self._start_editing())

    # ============================================================
    # 描画
    # ============================================================
    def _redraw(self):
        if self.boss_mode:
            return

        self.canvas.delete("all")
        cw = self.canvas.winfo_width()
        ch = self.canvas.winfo_height()

        if cw < 10 or ch < 10:
            self.root.after(50, self._redraw)
            return

        visible_rows = (ch - ROW_HEIGHT) // ROW_HEIGHT + 1
        visible_cols = (cw - ROW_HEADER_WIDTH) // COL_WIDTH + 1

        # 列ヘッダー背景
        self.canvas.create_rectangle(
            0, 0, cw, ROW_HEIGHT,
            fill=EXCEL_HEADER_BG, outline=""
        )
        # 行ヘッダー背景
        self.canvas.create_rectangle(
            0, 0, ROW_HEADER_WIDTH, ch,
            fill=EXCEL_HEADER_BG, outline=""
        )
        # 左上角
        self.canvas.create_rectangle(
            0, 0, ROW_HEADER_WIDTH, ROW_HEIGHT,
            fill=EXCEL_HEADER_BG, outline=EXCEL_GRID_LINE
        )

        # 列ヘッダー
        for ci in range(visible_cols + 1):
            col = self.scroll_col + ci
            x = ROW_HEADER_WIDTH + ci * COL_WIDTH
            if x > cw:
                break

            is_current = (col == self.current_col)
            bg = EXCEL_SELECT_BLUE if is_current else EXCEL_HEADER_BG
            fg = "#FFFFFF" if is_current else "#333333"

            self.canvas.create_rectangle(
                x, 0, x + COL_WIDTH, ROW_HEIGHT,
                fill=bg, outline=EXCEL_GRID_LINE
            )
            self.canvas.create_text(
                x + COL_WIDTH // 2, ROW_HEIGHT // 2,
                text=col_letter(col), fill=fg,
                font=("Calibri", 9, "bold" if is_current else "")
            )

        # 行ヘッダー + セル
        for ri in range(visible_rows + 1):
            row = self.scroll_row + ri
            y = ROW_HEIGHT + ri * ROW_HEIGHT
            if y > ch:
                break

            is_current_row = (row == self.current_row)
            hdr_bg = EXCEL_SELECT_BLUE if is_current_row else EXCEL_HEADER_BG
            hdr_fg = "#FFFFFF" if is_current_row else "#333333"

            # 行番号
            self.canvas.create_rectangle(
                0, y, ROW_HEADER_WIDTH, y + ROW_HEIGHT,
                fill=hdr_bg, outline=EXCEL_GRID_LINE
            )
            self.canvas.create_text(
                ROW_HEADER_WIDTH // 2, y + ROW_HEIGHT // 2,
                text=str(row + 1), fill=hdr_fg,
                font=("Calibri", 9, "bold" if is_current_row else "")
            )

            # セル
            for ci in range(visible_cols + 1):
                col = self.scroll_col + ci
                x = ROW_HEADER_WIDTH + ci * COL_WIDTH
                if x > cw:
                    break

                is_current_cell = (row == self.current_row and col == self.current_col)
                fmt = self.cell_formats.get((row, col), {})
                cell_bg = fmt.get("bg", EXCEL_WHITE)
                cell_fg = fmt.get("fg", "#000000")
                cell_bold = fmt.get("bold", False)
                cell_font_family = fmt.get("font", "Calibri")

                # セル背景
                if is_current_cell:
                    # 選択セルは後でEntryを配置するので背景だけ
                    self.canvas.create_rectangle(
                        x, y, x + COL_WIDTH, y + ROW_HEIGHT,
                        fill=cell_bg, outline=""
                    )
                else:
                    self.canvas.create_rectangle(
                        x, y, x + COL_WIDTH, y + ROW_HEIGHT,
                        fill=cell_bg, outline=EXCEL_GRID_LINE, width=1
                    )

                # セルテキスト
                text = self.cell_data.get((row, col), "")
                if text and not is_current_cell:
                    weight = "bold" if cell_bold else ""
                    self.canvas.create_text(
                        x + 4, y + ROW_HEIGHT // 2,
                        text=text, fill=cell_fg,
                        font=(cell_font_family, 10, weight),
                        anchor=tk.W, width=COL_WIDTH - 8
                    )

                # 選択セルの青枠
                if is_current_cell:
                    self.canvas.create_rectangle(
                        x, y, x + COL_WIDTH, y + ROW_HEIGHT,
                        outline=EXCEL_SELECT_BLUE, width=2
                    )

        # 入力Entryの配置
        self._position_edit_entry()

        # 名前ボックス更新
        cell_name = f"{col_letter(self.current_col)}{self.current_row + 1}"
        self.name_box.configure(state="normal")
        self.name_box.delete(0, tk.END)
        self.name_box.insert(0, cell_name)
        self.name_box.configure(state="readonly")

        # 数式バー更新
        current_text = self.cell_data.get((self.current_row, self.current_col), "")
        self.formula_entry.delete(0, tk.END)
        self.formula_entry.insert(0, current_text)

        # ステータスバー更新
        self.status_right.configure(
            text=f"セル数: {self.total_cells_filled}  |  "
                 f"キー入力: {self.total_keystrokes}  |  "
                 f"行 {self.current_row + 1}, 列 {self.current_col + 1}"
        )

    def _position_edit_entry(self):
        """現在のセル位置にEntryを配置"""
        rel_row = self.current_row - self.scroll_row
        rel_col = self.current_col - self.scroll_col

        x = ROW_HEADER_WIDTH + rel_col * COL_WIDTH + 2
        y = ROW_HEIGHT + rel_row * ROW_HEIGHT + 2
        w = COL_WIDTH - 4
        h = ROW_HEIGHT - 4

        cw = self.canvas.winfo_width()
        ch = self.canvas.winfo_height()

        if 0 <= x < cw and 0 <= y < ch:
            fmt = self.cell_formats.get(
                (self.current_row, self.current_col), {}
            )
            bg = fmt.get("bg", EXCEL_WHITE)
            fg = fmt.get("fg", "#000000")
            bold = fmt.get("bold", False)
            ff = fmt.get("font", "Calibri")
            weight = "bold" if bold else "normal"

            self.edit_entry.configure(bg=bg, fg=fg,
                                       font=(ff, 10, weight),
                                       insertbackground=fg)
            self.edit_entry.place(x=x, y=y, width=w, height=h)
            self.edit_entry.focus_set()
        else:
            self.edit_entry.place_forget()

    # ============================================================
    # イベントハンドラ
    # ============================================================
    def _on_keypress(self, event):
        if event.keysym in ("Return", "Tab", "Up", "Down", "Left", "Right",
                            "Shift_L", "Shift_R", "Control_L", "Control_R",
                            "Alt_L", "Alt_R", "F12", "F11", "Escape"):
            return
        self.total_keystrokes += 1
        self.status_left.configure(text="入力中...")

    def _on_left(self, event=None):
        """←キー: Entry内が空 or カーソルが先頭ならセル移動"""
        if self.edit_entry.get() == "" or self.edit_entry.index(tk.INSERT) == 0:
            self._move_cursor(0, -1)
            return "break"
        # テキストがある場合はEntry内のカーソル移動（デフォルト動作）

    def _on_right(self, event=None):
        """→キー: Entry内が空 or カーソルが末尾ならセル移動"""
        text = self.edit_entry.get()
        if text == "" or self.edit_entry.index(tk.INSERT) == len(text):
            self._move_cursor(0, 1)
            return "break"
        # テキストがある場合はEntry内のカーソル移動（デフォルト動作）

    def _on_enter(self, event=None):
        """Enterキー: デタラメ入力をビジネス用語に変換"""
        typed = self.edit_entry.get().strip()

        if typed:
            # 入力内容に関わらず、ビジネス用語に置換
            term = random.choice(BUSINESS_TERMS)
            # {r} を現在の行番号に置換
            term = term.replace("{r}", str(self.current_row + 1))

            self.cell_data[(self.current_row, self.current_col)] = term

            # ランダム装飾（20%の確率）
            if random.random() < 0.20:
                self._apply_random_format(self.current_row, self.current_col)

            self.total_cells_filled += 1
            self.status_left.configure(text="セルを更新しました")

            # たまに行全体にフォーマットを適用（5%）
            if random.random() < 0.05:
                bg = random.choice(HIGHLIGHT_COLORS)
                for c in range(VISIBLE_COLS):
                    if (self.current_row, c) in self.cell_data:
                        self.cell_formats.setdefault(
                            (self.current_row, c), {}
                        )["bg"] = bg

        # 次のセルへ移動
        self.current_row += 1
        self._ensure_visible()
        self.edit_entry.delete(0, tk.END)
        self._redraw()
        return "break"

    def _on_tab(self, event=None):
        """Tabキー: 右のセルへ移動"""
        typed = self.edit_entry.get().strip()
        if typed:
            term = random.choice(BUSINESS_TERMS)
            term = term.replace("{r}", str(self.current_row + 1))
            self.cell_data[(self.current_row, self.current_col)] = term
            if random.random() < 0.20:
                self._apply_random_format(self.current_row, self.current_col)
            self.total_cells_filled += 1

        self.current_col += 1
        self._ensure_visible()
        self.edit_entry.delete(0, tk.END)
        self._redraw()
        return "break"

    def _move_cursor(self, dr, dc):
        """矢印キーでカーソル移動"""
        typed = self.edit_entry.get().strip()
        if typed:
            term = random.choice(BUSINESS_TERMS)
            term = term.replace("{r}", str(self.current_row + 1))
            self.cell_data[(self.current_row, self.current_col)] = term
            self.total_cells_filled += 1

        self.current_row = max(0, self.current_row + dr)
        self.current_col = max(0, self.current_col + dc)
        self._ensure_visible()
        self.edit_entry.delete(0, tk.END)
        self._redraw()
        return "break"

    def _on_click(self, event):
        """クリックでセル選択"""
        col = (event.x - ROW_HEADER_WIDTH) // COL_WIDTH + self.scroll_col
        row = (event.y - ROW_HEIGHT) // ROW_HEIGHT + self.scroll_row

        if col >= 0 and row >= 0 and event.x > ROW_HEADER_WIDTH and event.y > ROW_HEIGHT:
            self.current_row = row
            self.current_col = col
            self.edit_entry.delete(0, tk.END)
            existing = self.cell_data.get((row, col), "")
            if existing:
                self.edit_entry.insert(0, existing)
            self._redraw()

    def _on_mousewheel(self, event):
        """マウスホイールでスクロール"""
        delta = -1 if event.delta > 0 else 1
        self.scroll_row = max(0, self.scroll_row + delta * 3)
        self._update_scrollbars()
        self._redraw()

    def _on_v_scroll(self, *args):
        if args[0] == "moveto":
            self.scroll_row = int(float(args[1]) * TOTAL_ROWS)
        elif args[0] == "scroll":
            self.scroll_row = max(0, self.scroll_row + int(args[1]) * 3)
        self._update_scrollbars()
        self._redraw()

    def _on_h_scroll(self, *args):
        if args[0] == "moveto":
            self.scroll_col = int(float(args[1]) * 256)
        elif args[0] == "scroll":
            self.scroll_col = max(0, self.scroll_col + int(args[1]))
        self._update_scrollbars()
        self._redraw()

    def _on_resize(self, event=None):
        self._redraw()

    def _cancel_edit(self, event=None):
        """Escapeで編集キャンセル。フルスクリーン中は標準ウィンドウに戻す"""
        if self.boss_mode:
            self._toggle_boss_mode()
            return
        if self.root.attributes("-fullscreen"):
            self.root.attributes("-fullscreen", False)
            return
        self.edit_entry.delete(0, tk.END)
        self.edit_entry.focus_set()

    def _toggle_fullscreen(self, event=None):
        """F11でフルスクリーン切替"""
        current = self.root.attributes("-fullscreen")
        self.root.attributes("-fullscreen", not current)

    # ============================================================
    # xlsx書き出し
    # ============================================================
    def _save_as_xlsx(self, event=None):
        """現在のデータを実際のExcelファイル(.xlsx)として保存"""
        try:
            from openpyxl import Workbook
            from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        except ImportError:
            messagebox.showerror(
                "ライブラリ未インストール",
                "xlsxの書き出しには openpyxl が必要です。\n\n"
                "以下のコマンドでインストールしてください:\n"
                "  pip install openpyxl"
            )
            return

        # 保存先を選択
        filepath = filedialog.asksaveasfilename(
            title="Excelファイルとして保存",
            defaultextension=".xlsx",
            filetypes=[("Excel ファイル", "*.xlsx"), ("すべてのファイル", "*.*")],
            initialfile="2025年度_売上実績管理表_v3.2_最終版(確定).xlsx"
        )
        if not filepath:
            return

        self.status_left.configure(text="保存中...")
        self.root.update_idletasks()

        wb = Workbook()
        ws = wb.active
        ws.title = "売上実績"

        # データが存在する範囲を特定
        if not self.cell_data:
            messagebox.showinfo("情報", "保存するデータがありません。")
            return

        max_row = max(r for r, c in self.cell_data.keys()) + 1
        max_col = max(c for r, c in self.cell_data.keys()) + 1

        # 列幅を設定
        for c in range(max_col):
            col_l = col_letter(c)
            ws.column_dimensions[col_l].width = 18

        thin_border = Border(
            left=Side(style="thin", color="D4D4D4"),
            right=Side(style="thin", color="D4D4D4"),
            top=Side(style="thin", color="D4D4D4"),
            bottom=Side(style="thin", color="D4D4D4"),
        )

        # データとフォーマットを書き込み
        for (row, col_idx), text in self.cell_data.items():
            cell = ws.cell(row=row + 1, column=col_idx + 1, value=text)
            cell.border = thin_border

            fmt = self.cell_formats.get((row, col_idx), {})

            # フォント
            font_name = fmt.get("font", "Yu Gothic UI")
            bold = fmt.get("bold", False)
            fg_color = fmt.get("fg", "000000").lstrip("#")
            cell.font = Font(name=font_name, bold=bold, color=fg_color, size=10)

            # 背景色
            bg_color = fmt.get("bg", "").lstrip("#")
            if bg_color and bg_color.upper() != "FFFFFF":
                cell.fill = PatternFill(start_color=bg_color,
                                         end_color=bg_color,
                                         fill_type="solid")

            cell.alignment = Alignment(vertical="center")

        # ヘッダー行を固定
        ws.freeze_panes = "A2"

        try:
            wb.save(filepath)
            self.status_left.configure(text=f"保存完了: {os.path.basename(filepath)}")
            messagebox.showinfo(
                "保存完了",
                f"Excelファイルを保存しました。\n\n{filepath}"
            )
        except PermissionError:
            messagebox.showerror(
                "保存エラー",
                "ファイルが他のプログラムで開かれています。\n"
                "閉じてから再度保存してください。"
            )
        except Exception as e:
            messagebox.showerror("保存エラー", f"保存に失敗しました:\n{e}")

    # ============================================================
    # 装飾
    # ============================================================
    def _apply_random_format(self, row, col):
        """ランダムな装飾を適用"""
        fmt = {}
        choice = random.random()

        if choice < 0.3:
            fmt["bg"] = random.choice(HIGHLIGHT_COLORS)
        elif choice < 0.5:
            fmt["fg"] = random.choice(["#FF0000", "#0000FF", "#9C0006"])
            fmt["bold"] = True
        elif choice < 0.7:
            fmt["bg"] = random.choice(HIGHLIGHT_COLORS)
            fmt["bold"] = True
        elif choice < 0.85:
            fmt["font"] = random.choice(FONT_FAMILIES)
        else:
            fmt["bg"] = "#FFC7CE"
            fmt["fg"] = "#9C0006"
            fmt["bold"] = True

        existing = self.cell_formats.get((row, col), {})
        existing.update(fmt)
        self.cell_formats[(row, col)] = existing

    # ============================================================
    # スクロール
    # ============================================================
    def _ensure_visible(self):
        """現在のセルが見えるようにスクロール"""
        cw = self.canvas.winfo_width()
        ch = self.canvas.winfo_height()
        visible_rows = max(1, (ch - ROW_HEIGHT) // ROW_HEIGHT - 1)
        visible_cols = max(1, (cw - ROW_HEADER_WIDTH) // COL_WIDTH - 1)

        if self.current_row >= self.scroll_row + visible_rows:
            self.scroll_row = self.current_row - visible_rows + 1
        if self.current_row < self.scroll_row:
            self.scroll_row = self.current_row

        if self.current_col >= self.scroll_col + visible_cols:
            self.scroll_col = self.current_col - visible_cols + 1
        if self.current_col < self.scroll_col:
            self.scroll_col = self.current_col

        self._update_scrollbars()

    def _update_scrollbars(self):
        ch = self.canvas.winfo_height()
        visible_rows = max(1, (ch - ROW_HEIGHT) // ROW_HEIGHT)
        top = self.scroll_row / TOTAL_ROWS
        bottom = (self.scroll_row + visible_rows) / TOTAL_ROWS
        self.v_scroll.set(top, bottom)

        cw = self.canvas.winfo_width()
        visible_cols = max(1, (cw - ROW_HEADER_WIDTH) // COL_WIDTH)
        left = self.scroll_col / 256
        right = (self.scroll_col + visible_cols) / 256
        self.h_scroll.set(left, right)

    def _start_editing(self):
        self.edit_entry.focus_set()
        self._redraw()

    # ============================================================
    # Boss Mode（緊急回避）
    # ============================================================
    def _toggle_boss_mode(self, event=None):
        if not self.boss_mode:
            self.boss_mode = True

            # フルスクリーン前の状態を保存
            self._was_fullscreen = bool(self.root.attributes("-fullscreen"))

            # メニューバーを非表示にしてフルスクリーン化
            self.root.config(menu=self.empty_menu)
            self.root.attributes("-fullscreen", True)

            # オーバーレイ表示
            self.boss_frame.place(x=0, y=0, relwidth=1, relheight=1)
            self.boss_frame.lift()
            self.boss_canvas.delete("all")
            self.boss_canvas.configure(bg="#0078D4")

            # Boss Modeではcanvas自体にF12/Escを受け付けるようフォーカス
            self.boss_canvas.focus_set()

            # 回転アニメーション用
            self.update_percent = 0
            self.root.after(100, self._boss_mode_draw)
        else:
            self.boss_mode = False
            self.boss_frame.place_forget()

            # メニューバーを復元
            self.root.config(menu=self.menubar)

            # フルスクリーン状態を復元
            if not self._was_fullscreen:
                self.root.attributes("-fullscreen", False)

            self._redraw()
            self.edit_entry.focus_set()

    def _boss_mode_draw(self):
        """Boss Mode開始後、ウィンドウサイズ確定してから描画開始"""
        if not self.boss_mode:
            return
        w = self.root.winfo_width()
        h = self.root.winfo_height()
        self._draw_update_screen(w, h)
        self._animate_update()

    def _draw_update_screen(self, w, h):
        self.boss_canvas.delete("all")
        cx, cy = w // 2, h // 2

        # 大きな丸い進捗インジケータ
        import math
        radius = 40
        for i in range(12):
            angle = math.radians(i * 30 + self.update_percent * 3)
            x = cx + radius * math.cos(angle)
            y = cy - 80 + radius * math.sin(angle)
            alpha = (i + self.update_percent % 12) % 12
            shade = int(255 - alpha * 18)
            color = f"#{shade:02x}{shade:02x}{shade:02x}"
            dot_r = 4 if alpha < 6 else 3
            self.boss_canvas.create_oval(
                x - dot_r, y - dot_r, x + dot_r, y + dot_r,
                fill=color, outline=""
            )

        # テキスト
        self.boss_canvas.create_text(
            cx, cy + 10,
            text="更新プログラムを構成しています",
            fill="white", font=("Yu Gothic UI", 24)
        )
        self.boss_canvas.create_text(
            cx, cy + 55,
            text=f"{min(self.update_percent, 99)}% 完了",
            fill="white", font=("Yu Gothic UI", 16)
        )
        self.boss_canvas.create_text(
            cx, cy + 90,
            text="PC の電源を切らないでください",
            fill="#AACCEE", font=("Yu Gothic UI", 11)
        )

    def _animate_update(self):
        if not self.boss_mode:
            return
        self.update_percent += 1
        if self.update_percent > 150:
            self.update_percent = random.randint(20, 45)

        w = self.root.winfo_width()
        h = self.root.winfo_height()
        self._draw_update_screen(w, h)
        self.root.after(200, self._animate_update)


# ============================================================
# メイン
# ============================================================
def main():
    root = tk.Tk()

    # Windowsでの表示改善
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass

    app = FakeExcelApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
