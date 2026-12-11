<!-- forge-md 1.3 | source: loan-ledger.xlsx | type: xlsx | sha256: 753a7522863f4b43 -->
> 【変換器】このファイルは元資料の忠実な文字起こしである。要約・言い換え・補完はしていない。原文以外の可視文言は『> 【変換器】』行と『〔…〕』見出しだけ。出所は <!-- src: --> コメント。

> 【変換器】セル色は solid 塗りのみ『背景RRGGBB』で付記。色の意味づけ（例: 黄色=確認中）は原文の注記に従い、変換器は解釈しない。テーマ色は theme XML の基準色＋HLS輝度のtint/shade 計算による近似で、Excel の丸めと各チャネル1程度ずれうるため、元値（theme番号・tint等）は直後の『色の元値』に1回だけ置く（同じRRGGBBに元値が重なる場合だけセル側にも併記）。
> 【変換器】色の元値: 背景DBEEF4 = theme8 tint=0.7999816888943144

## 〔定義名〕
> 【変換器】定義名 備品区分 = メモ!$A$3:$A$4（対象=ブック全体）

## 〔シート: 貸出台帳〕
<!-- src: loan-ledger.xlsx | シート「貸出台帳」 -->
> 【変換器】状態=visible; 使用範囲=A1:H8; 結合範囲=A1:E1,A4:A5,G3:H3; 非表示行=6
> 【変換器】印刷タイトル: '貸出台帳'!$1:$3（定義名 _xlnm.Print_Titles）
> 【変換器】印刷範囲: '貸出台帳'!$A$1:$H$8（定義名 _xlnm.Print_Area）
<!-- src: loan-ledger.xlsx | シート「貸出台帳」行1 -->
- 行1: A1(A1:E1結合)=貸出台帳（架空） {背景DBEEF4}
<!-- src: loan-ledger.xlsx | シート「貸出台帳」行3 -->
- 行3: A3=区分 | B3=備品 | C3=貸出日 | D3=日数 | E3=備考
<!-- src: loan-ledger.xlsx | シート「貸出台帳」行4 -->
- 行4: A4(A4:A5結合)=一般 | B4=ノートPC | C4=2026-11-02T00:00:00 {日付 元値=46328 書式=yyyy-mm-dd} | D4=14 {コメントあり（行の直後）} | E4=延長不可
> 【変換器】セルコメント D4 作者=架空太郎（以下、本文を原文のまま引用）
> 14日は暫定値。docx側と要突合<br>根拠は {仮} ; 2026-12-11 時点
<!-- src: loan-ledger.xlsx | シート「貸出台帳」行5 -->
- 行5: B5=プロジェクター | C5=2026-11-05T00:00:00 {日付 元値=46331 書式=yyyy-mm-dd} | D5=約10 | E5=黄色=確認中<br>返却日は未定 {背景FFFF00}
<!-- src: loan-ledger.xlsx | シート「貸出台帳」行6 -->
- 行6 [非表示行]: A6=高額 | B6=計測器 | C6=2026-11-09T00:00:00 {日付 元値=46335 書式=yyyy-mm-dd} | D6=7日 | E6=承認 \| 部門長
<!-- src: loan-ledger.xlsx | シート「貸出台帳」行7 -->
- 行7: A7=高額 | B7=カメラ | C7=2026-11-12T00:00:00 {日付 元値=46338 書式=yyyy-mm-dd} | E7=日数未入力
<!-- src: loan-ledger.xlsx | シート「貸出台帳」行8 -->
- 行8: A8=合計 | D8= {数式 =SUM(D4:D4); 計算結果の保存なし}

<!-- src: loan-ledger.xlsx | シート「貸出台帳」値なしセルの塗り -->
### 〔値なしセルの塗り〕
> 【変換器】値が無い（空文字列を含む）明示セルの solid 塗り。入力欄・帯・飾りの区別や色の意味は解釈しない。矩形範囲への集約は表示のためで、範囲内の全セルが同じ色。行・列の既定書式だけのセル（XMLに c 要素なし）は含まない。
> 【変換器】値なしsolid塗り 背景C6EFCE 1セル: G7
> 【変換器】値なしsolid塗り 背景DBEEF4 4セル: G4:H5
> 【変換器】値なしsolid塗り 背景FFFFFF 1セル: H7
> 【変換器】値なしsolid塗り（結合起点。結合範囲つき） 背景DBEEF4 1セル: G3(G3:H3結合)

<!-- src: loan-ledger.xlsx | シート「貸出台帳」データ検証 -->
### 〔データ検証〕
> 【変換器】dataValidation 3件＋拡張（x14、シート跨ぎリスト等）0件。属性はXMLのまま（showDropDown=1 はドロップダウンを出さない意味等、変換器は解釈し直さない）。式は展開も評価もしない（範囲・定義名を指す式の先の値は、そのセル・定義名の記述を見ること）。
> 【変換器】データ検証1: 対象=F4:F7; 種類=list; allowBlank=1; showDropDown=0; showInputMessage=1; showErrorMessage=1
> 【変換器】データ検証1 式 formula1（list なら選択肢）（次行に原文のまま）
> "貸出中, 返却済, 確認中"
> 【変換器】データ検証1 入力メッセージの題名（次行に原文のまま）
> 入力方法
> 【変換器】データ検証1 入力メッセージ（次行に原文のまま）
> 状態を選ぶ<br>未定なら確認中 {仮}
> 【変換器】データ検証1 エラーメッセージの題名（次行に原文のまま）
> 状態エラー
> 【変換器】データ検証1 エラーメッセージ（次行に原文のまま）
> 一覧から選んでください
> 【変換器】データ検証2: 対象=D4:D7; 種類=whole; operator=between; allowBlank=0; showDropDown=0; showInputMessage=0; showErrorMessage=1
> 【変換器】データ検証2 式 formula1（list なら選択肢）（次行に原文のまま）
> 1
> 【変換器】データ検証2 式 formula2（次行に原文のまま）
> 30
> 【変換器】データ検証2 エラーメッセージ（次行に原文のまま）
> 日数は1から30まで
> 【変換器】データ検証3: 対象=A4:A7; 種類=list; allowBlank=0; showDropDown=0; showInputMessage=1; showErrorMessage=0
> 【変換器】データ検証3 式 formula1（list なら選択肢）（次行に原文のまま）
> 備品区分
> 【変換器】データ検証3 入力メッセージの題名（次行に原文のまま）
> 区分
> 【変換器】データ検証3 入力メッセージ（次行に原文のまま）
> 定義名の先を見ること

<!-- src: loan-ledger.xlsx | シート「貸出台帳」条件付き書式 -->
### 〔条件付き書式〕
> 【変換器】conditionalFormatting 2件・ルール3件。評価していない（今どのセルに効いているかは言わない。セルの背景色の記述は保存書式のみ）。
> 【変換器】条件付き書式1: 対象=D4:D7; type=cellIs; priority=1; operator=greaterThan; dxfId=0; 書式: 塗り=FFC7CE（dxf bgColor, patternType=solid）; 文字色=9C0006; 太字
> 【変換器】条件付き書式1 式 formula1（次行に原文のまま）
> 10
> 【変換器】条件付き書式2: 対象=D4:D7; type=colorScale; priority=3; colorScale[cfvo(type=min), cfvo(type=max), color=63BE7B, color=F8696B]
> 【変換器】条件付き書式3: 対象=E4:E7; type=expression; priority=2; dxfId=1; 書式: 塗り=FFEB9C（dxf bgColor, patternType=solid）
> 【変換器】条件付き書式3 式 formula1（次行に原文のまま）
> ISNUMBER(SEARCH("確認中",$E4))

## 〔シート: メモ〕
<!-- src: loan-ledger.xlsx | シート「メモ」 -->
> 【変換器】状態=hidden; 使用範囲=A1:A4
<!-- src: loan-ledger.xlsx | シート「メモ」行1 -->
- 行1: A1=非表示シートのメモ: 旧台帳は廃止予定
<!-- src: loan-ledger.xlsx | シート「メモ」行3 -->
- 行3: A3=一般
<!-- src: loan-ledger.xlsx | シート「メモ」行4 -->
- 行4: A4=高額

<!-- src: loan-ledger.xlsx | シート「メモ」表（行単位表現の再掲） -->
> 【変換器】上の行単位表現と同内容の表。値の重複は表示用で、正本は行単位表現。
| 非表示シートのメモ: 旧台帳は廃止予定 |
|---|
| 一般 |
| 高額 |
