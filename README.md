# AWS X-Ray トレース調査ツール一式（Windows 11 + Excel 版）

AWS CLI / AWS SDK が使えず、**AWSマネジメントコンソールの閲覧権限のみ**の環境で、X-Ray のトレース一覧や「Raw data（未加工データ）」JSON を手元の Windows PC の Excel に取り込んで分析するためのツール一式です。

## 前提・制約

- **AWS CLI / AWS SDK は使用しません**（すべてローカル PC 内で完結）
- **AWS マネジメントコンソール（閲覧のみ）** からコピーしたデータを使用します
- **CloudWatch Logs へのトレース出力・Transaction Search は不要**です
- **AWS 側の設定変更は一切行いません**
- **動作環境**: Windows 11 / Windows PowerShell 5.1（標準搭載）/ Microsoft Excel（出力した `.xlsx` の閲覧・分析に使用）
  - PowerShell 7 でも動作します（JSON の読み込みは System.Text.Json に自動で切り替わり、日時らしい文字列も書かれたまま読みます）
  - Excel ファイル（`.xlsx`）は Excel COM（`Excel.Application`）を使わず、.NET 標準の ZIP/XML 機能だけで OpenXML 形式の `.xlsx` を直接生成します（Windows PowerShell 5.1 / PowerShell 7 のどちらでも高速かつ安定して動作し、生成されたファイルは通常どおり Windows 上の Excel で開きます）
- **実行ポリシーの考慮不要**: 各 `.bat` ファイルが `-ExecutionPolicy Bypass` をそのプロセス限りで指定して PowerShell を起動するため、PC のシステム設定変更や署名対応は不要です
- Excel 変換用の 2 番・3 番の BAT は、インストール済みの PowerShell 7（Program Files 配下の標準パス、次に Microsoft Store 版の実行エイリアス）を優先します。見つからない場合と、1 番・4 番の BAT では Windows PowerShell 5.1 を使います。どの BAT も親ウィンドウのモジュールパスを引き継ぎません。

---

## フォルダ・ファイル構成

コードの処理順・計算根拠・検証範囲は [実装レビュー](docs/Implementation_Review.md) を参照してください。

```text
AWSXray_Script_Tool/
├── README.md                          # この説明書
├── XRay_Guide.xlsx                    # 使い方・フィルタ式・調査観点をまとめたガイドExcel
├── XRay_Guide.xlsx.base64.txt         # 上記ガイドExcelのBase64テキスト版（持ち込み・配布用）
├── config.psd1                        # 設定ファイル（既定リージョン・タイムライン列数・一覧の並び順・遅い借り受けのしきい値・トレースマップを描くか・自動で開くか・取り込み時の通知音）
│
├── 1_SaveRawJsonFromClipboard.bat     # [起動用] コピーするだけで Raw data JSON / トレース一覧を自動保存（起動したままにする）
├── 2_ConvertJsonToExcel.bat           # [起動用] input\json\*.json を Excel に変換（1トレース=1シート）。ファイルのドロップも可
├── 2_ConvertJsonToExcel_Clipboard.bat # [起動用] コピー中の Raw data だけを直接 Excel 化
├── 3_FormatTraceList.bat              # [起動用] input\tracelist\ のトレース一覧テキストを Excel 化。ファイルのドロップも可
├── 3_FormatTraceList_Clipboard.bat    # [起動用] クリップボードのトレース一覧を直接 Excel 化
├── 4_RestoreExcelFromBase64.bat       # [起動用] Base64テキストから XRay_Guide.xlsx を復元
│
├── input/
│   ├── json/                          # トレース詳細の Raw data JSON (*.json) を配置
│   └── tracelist/                     # トレース一覧のコピペテキスト (*.txt / *.tsv / *.csv) を配置
├── output/                            # 生成された Excel ファイル (.xlsx) の出力先
├── samples/                           # 動作確認用サンプルデータ（JSON / トレース一覧テキスト）
│   └── sample_trace_java_db_synthetic.json  # 合成サンプル: Java + DB プール借り受け・初期接続の表示確認用（実在のトレースではない）
├── docs/
│   ├── Implementation_Review.md       # 処理の流れ・修正理由・検証結果
│   └── XRay_Filter_Expressions.md     # X-Ray コンソール用 フィルタ式リファレンス
└── scripts/                           # PowerShell スクリプト本体（直接起動せず .bat から使用）
    ├── XRayXlsx.ps1                   # OpenXML (.xlsx) 直接生成ライブラリ（Excel COM 不要・.NET 標準機能のみ）
    ├── XRayCommon.ps1                 # 共通関数（JSON 読み込み・トレースのモデル化・ファイル保存・テーマ・状態の定義）
    ├── XRayAnalysis.ps1               # 処理の分類（アプリ / DB クエリ / DB 借り受け / DB 初期接続 など）と自己時間
    ├── XRayTraceWorkbook.ps1          # トレース Excel のシート作成
    ├── XRayTraceMap.ps1               # トレースマップ（サービス間の呼び出し図）の組み立て・階層型の配置・線の経路・図形の作成
    ├── Save-RawJsonFromClipboard.ps1
    ├── ConvertTo-XRayExcel.ps1
    ├── Format-TraceList.ps1
    ├── Build-GuideWorkbook.ps1
    ├── Replace-XRayFile.ps1           # 作業ファイルと既存ファイルの置換
    ├── Encode-XlsxToBase64.ps1
    └── Restore-XlsxFromBase64.ps1
tests/                                 # 自動テスト（生成した本物の .xlsx を直接検証。Excel 起動不要）
    └── Run-Tests.ps1
```

---

## 基本の調査フロー（全体像）

トレース ID が既に分かっている場合は、コンソールの「トレース」の検索欄に ID を入力して詳細を開けます。1 件だけ調べるときは一覧用 Excel を作る手間が省けます。[AWS 公式のトレース表示手順](https://docs.aws.amazon.com/xray/latest/devguide/xray-console-traces.html)

### 今開いているトレースだけ調べる

1. トレース詳細の「Raw data（未加工データ）」で JSON 全体をコピーします。
2. **`2_ConvertJsonToExcel_Clipboard.bat`** をダブルクリックします。現在のコピーだけを読み、`output\` に詳細ブックを作ります。以前の調査ファイルは混ざりません。

この操作では `input\json\` に JSON を保存しません。自動保存用の 1 番の BAT を起動している場合は、そちらが別途保存します。保存したくない場合はコピーの前に 1 番を `q` で終了してください。Excel には URL・SQL などが残り得ます。

PowerShell からは `pwsh -NoProfile -File .\scripts\ConvertTo-XRayExcel.ps1 -Clipboard` でも実行できます。`-NoDetails` や `-NoOpen` との併用も可能です。`-Path` や `-InputDir` とは併用できません。

### 複数のトレースや一覧を集めて調べる

**最初に `1_SaveRawJsonFromClipboard.bat` を起動して、ウィンドウを開いたままにしておきます。** 以降はブラウザでコピー（`Ctrl+C`）するだけで、内容を判定して保存します（この画面に戻って Enter を押す必要はありません）。

| コピーした内容 | 保存先 |
|---|---|
| トレース詳細の **Raw data（未加工データ）** の JSON | `input\json\<トレースID>.json` |
| トレース一覧の表（行を選択してコピー） | `input\tracelist\tracelist_<日時>.txt` |
| それ以外（URL や文章、X-Ray と関係のない JSON やプログラムの一部など） | 保存しない（無視。警告音も鳴らしません） |

保存すると Windows の通知音が鳴り、同じ内容が保存済みのときは別の音、取り込めなかったとき（Raw data のコピーが途中で切れている等）は警告音が鳴ります。ウィンドウのタイトル（タスクバー）にも保存件数が出るので、ブラウザを見たまま結果が分かります（音を止めるには `config.psd1` の `ClipboardSound` を `$false` にします）。
同じ内容をもう一度コピーしても二重には保存しません（「保存済みです」と表示します）。保存中にエラーが起きた場合は、原因を解消してから Enter で再試行できます。`Enter` で今のクリップボードを取り込み直し、`q` で終了します。

1. **X-Ray コンソールで絞り込む**  
   CloudWatch コンソール ＞「X-Ray トレース」＞「トレース」を開き、期間と **フィルタ式**（例: `http.method = "POST" AND fault`）を指定して検索します。  
   ※ フィルタ式の書き方は [docs/XRay_Filter_Expressions.md](docs/XRay_Filter_Expressions.md) または [XRay_Guide.xlsx](XRay_Guide.xlsx) を参照してください。
2. **トレース一覧を整形する（任意・件数が多いとき）**  
   検索結果のトレース一覧表を範囲選択してコピー（`Ctrl+C`）します（1_ が起動していれば `input\tracelist\` に保存されます。複数ページは各ページをコピーするだけです）。`3_FormatTraceList.bat` を実行すると、`input\tracelist\` の一覧をまとめて整形します。1_ を使わない場合は、コピーした状態で `3_FormatTraceList_Clipboard.bat` を実行します。  
   `output\XRay_TraceList_YYYYMMDD_HHMMSS_mmm.xlsx` が作成されて Excel で開き、フィルタ・ソート・URL別の応答時間集計（平均 / P95 / 最大）が確認できます。
3. **詳細を見たいトレースの「Raw data」をコピーする**  
   コンソール（または整形したExcelのトレースIDリンク）からトレース詳細画面を開き、**「Raw data（未加工データ）」** タブ/セクションを表示して JSON 全体をコピー（表示欄で `Ctrl+A` → `Ctrl+C`）します。1_ が起動していれば `input\json\<トレースID>.json` に保存されます。続けて別のトレースを開いてコピーするだけで連続保存できます。
   - **手動配置**: メモ帳やエディタに貼り付けて `input\json\` に保存しても構いません（UTF-8 推奨。メモ帳の既定の `.txt` のままでも読み込みます）。
4. **Excel に変換する（1 トレース = 1 シート）**  
   `2_ConvertJsonToExcel.bat` をダブルクリックします。`input\json\` 内の `.json` / `.txt` が読み込まれ、`output\XRay_Trace_YYYYMMDD_HHMMSS_mmm.xlsx` が作成されて Excel で開きます。同じ内容のファイルは 1 回だけ変換します。  
   特定のファイルだけを変換したいときは、JSON ファイル（またはフォルダ）を `2_ConvertJsonToExcel.bat` のアイコンに**ドラッグ＆ドロップ**します（一覧も同様に `3_FormatTraceList.bat` へドロップできます）。

> ファイル指定なしで通常の変換用 BAT を実行すると、対応する入力フォルダの全ファイルが対象です。調査対象を限定したい場合は、対象ファイルを BAT にドロップするか、直接変換用の `_Clipboard.bat` を使用してください。
> 作成したブックを自動で開かないようにするには、`config.psd1` の `OpenOutput` を `$false` にします。

---

## 入力形式と失敗時の動作

- 入力ファイル（JSON / トレース一覧）の文字コードは UTF-8 を推奨します。UTF-8 として読めないファイル（メモ帳の「ANSI」= Shift_JIS 保存など）は警告を出して ANSI として読み直します。
- CSV はカンマ区切り、`Trace ID`（または `トレース ID`）見出し付きです。CSV をクリップボードから直接使う場合も、1 番の BAT で `.txt` として保存した場合も、見出しがあれば CSV として読みます。引用符で囲まれた値にカンマがあっても処理できます。見出し付き TSV も列名で読み、`Response time` / `Response time (ms)` と `Duration` / `Duration (ms)` を区別し、URL 等に生の `"` が含まれていても行を落としません。見出しは英語・日本語のどちらでもよく、空白の有無（`トレース ID` と `トレースID` など）は区別しません。コンソールで空欄を表す `-` / `--` / `–` / `—` は欠測として扱います。
- **省略表記のトレース ID**: コンソールの一覧で列幅が狭いと、トレース ID の先頭が `...`（または `…`）で省略されて表示されることがあります（例: `...cfifcaa6065bc2f6c06c6684`）。この表記もトレース ID として読み込み、表示された文字列をそのまま「トレースID」列に出力します。省略表記の ID がある場合だけ、末尾に「ID表記」列を追加します。この列には「省略表記 (完全な ID は不明。リンクなし)」と書くか、同じ一覧や `input\json` に保存済みの Raw data の中に一致する完全な ID が **1 件だけ** ある場合は、その ID を書きます。コンソールへのリンクは、完全な ID か、一意に一致した完全な ID がある場合にだけ付けます。省略された部分を推測して完全な ID を作り出すことはしません。見出しが `ID` だけの場合もトレース ID 列として扱います。
- 見出しなしのコピー形式は従来の推測処理です。応答時間・所要時間の順序や欠落を厳密に区別したい場合は、見出し付きで入力してください。
- Raw data の JSON に複数トレースがある場合、トレースごとに別シートにします。正常分だけの出力時は終了コード 3、出力できるトレースがない場合は 2 を返します。
- 一覧の途中に読み込めないファイルや不正な行がある場合は、警告を表示して正常分を出力します（終了コード 3）。詳細・一覧とも、明示指定した一部のファイルが見つからない場合も、正常分を出力して終了コード 3 を返します。有効な行が 0 件ならブックを作成せず終了コード 2 を返します。
- 2・3 の PowerShell スクリプトで出力名を指定するときは拡張子を `.xlsx` にします。上書きには `-Force` が必要です。既定の出力名の末尾 `mmm` はミリ秒です。

## 遅いトレースや大きな入力を調べるとき

- 一覧を応答時間の遅い順に開きたい場合、`config.psd1` の `TraceListSortBy` を `'ResponseTime'` にして、通常どおり 3 番の BAT を実行します。トレース全体の所要時間順は `'Duration'`、元の入力順は既定の `'InputOrder'` です。欠測値は最後に置き、同じ時間の行は入力順のままです。PowerShell からは `-SortBy` で実行ごとに上書きできます。
- 大きなトレースでまずタイムラインとDBイベントを見たい場合、PowerShell で下記を実行すると詳細属性の展開だけを省略できます。Index・エラー・タイムラインは残ります。**機密情報の削除機能ではありません。** URL・SQL などは他の欄に残り得ます。

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\scripts\ConvertTo-XRayExcel.ps1 -NoDetails
```

## 各機能の詳細

### 1. Raw data JSON → Excel 変換（`2_ConvertJsonToExcel.bat`）

各トレースを別のワークシートに出力し、先頭に全体の `Index` シートを作成します。
開始・終了がそろった有効な区間が 1 つもない場合、セグメントから算出する所要時間はサマリで「算出不可」、Index とタイムラインの全体行で空欄になります。開始と終了が同時刻の実測値は 0 ms です。JSON の Duration は別に表示します。
シート名は JSON のファイル名です。1_ で保存したファイル（`<トレースID>.json`）は、トレース ID の末尾 24 桁をシート名にします（シート名は 31 文字までのため、以前は ID の末尾が切れていました。コンソールの一覧で ID が省略表示されるときに見える末尾と同じ部分で探せます）。完全な ID は各シートの 2 行目と Index にあります。Index のトレース ID は、完全な ID のときコンソールの該当トレースへのリンクです。
配色はモノトーン（黒・グレー・白）が基調で、色は「処理の分類」と「異常ステータス」にだけ使います。

Index の列は次のとおりです。`所要[ms]` はトレースの経過時間（セグメントから算出した壁時計）で、分類の `[ms]` は自己時間の合計です（列は「分類と色」の表の順）。

| 列 | 内容 |
|---|---|
| `No` / `シート` / `トレースID` / `開始時刻 (ローカル)` / `所要[ms]` / `状態` | シート名は各トレースシートへのリンク。`所要[ms]` は経過時間 |
| `アプリ[ms]` / `DBクエリ[ms]` / `DB借り受け[ms]` / `DB初期接続[ms]` / `外部/AWS[ms]` / `初期化[ms]` | 分類ごとの自己時間の合計。その分類のノードが無ければ 0、ノードはあるが自己時間を算出できなければ空欄 |
| `DB初期接続[件]` | DB 初期接続の件数（同じ分類の入れ子は外側で 1 回）。1 件以上なら紫 |
| `セグメント` / `サブセグメント` / `Fault` / `Error` / `Throttle` / `処理中` | セグメント・サブセグメントの数と、状態ごとのノード数 |
| `入口の URL` / `ソースファイル` | 入口セグメントの URL と、読み込んだファイル |

各トレースシートは、上部の **トレースマップ** と、その下の 6 セクションで構成されます。**行は固定せず、左端の 2 列だけを固定します。** 図が縦に長い場合は、4 行目のリンクからタイムライン・DB 接続・例外・詳細属性へ直接移動できます。Index に戻るリンクもあります。トレース ID が完全な形式のときは「コンソール」リンクで CloudWatch の該当トレースを開きます（リージョンは `config.psd1`）。

#### トレースマップ（シート上部）

X-Ray コンソールのトレース詳細に表示される「トレースマップ」を、そのトレースの Raw data から Excel の図形で再現します。

合成サンプル（`samples/sample_trace_java_db_synthetic.json`）では次の図になります（この例では DB 名を短く表記しています。Excel では長い名前も折り返して表示します。円の中は平均所要と回数）。

```text
                                     ╭──▶ (11ms 4回)  orderdb@orders-proxy…  Database::SQL
Client ──▶ (420ms) order-service ────┼──▶ (16ms 1回)  SQS                    AWS::SQS::Queue
           AWS::EC2::Instance        ╰194 ms─▶ (186ms) inventory-service ──▶ (77ms) inventorydb@inventor…
                                               AWS::ECS::Container                Database::SQL
```

- **ノード（円）**: セグメント（サービス）を「名前 + 種類（origin）」でまとめたものです。入口の前に `Client` を置きます。名前と種類は円の下に書きます。
- **灰色の円**: 下流のセグメントが記録されていない呼び出し先です。コンソールの推論ノードと同じく、namespace が `aws` / `remote` のサブセグメントと SQL・DB クエリを、呼び出し先ごとに 1 つの円にします（例: `DynamoDB` = `AWS::DynamoDB::Table`、`orderdb@host` = `Database::SQL`、外部 HTTP = `remote`）。下流のセグメントがある呼び出しは、そのサービスへの矢印になります。X-Ray が補った推論セグメントのある呼び出しとない呼び出しは、同じ円にまとめます。
- **円の枠 = 状態の内訳**: コンソールと同じく、OK（緑）・Error（橙）・Throttle（黄土）・Fault（赤）・処理中（灰）の回数の割合で枠をドーナツ状に塗り分けます（1 種類だけなら枠全体がその色。処理中だけのときは破線）。異常があれば名前の下に「Fault 1 / 3」のように内訳を書きます。状態の色・凡例・一覧シートの状態の色は、`XRayCommon.ps1` の状態の定義（`XRayStatusDefs`）1 か所から作ります。
- **円の中と矢印の数字は概数**です（10 ms 未満は小数 2 桁まで、10 ms 以上は整数ミリ秒、1 秒以上は秒）。同じ 151.25 ms がサマリでは 151.3 ms、円の中では 151 ms になります。正確な値はタイムラインにあります。円の内側に収まらない値は文字を 6 pt まで小さくし、それでも入らなければ末尾を「…」で省略します（全文は円の代替テキスト）。
- **矢印**: 呼び出し元 → 呼び出し先。数字は呼び出し側から見た回数と平均所要で、**呼び出し先の円と同じ値になる矢印には書きません**。呼び出し側の時間が呼び出し先のセグメントの所要と違うとき（上の例の 194 ms と 186 ms の差は呼び出しにかかったネットワーク等の時間）と、複数の呼び出し元から呼ばれる円への矢印にだけ書きます。往復の呼び出しは 2 本を上下に離して描き、それぞれに数字を書きます。円・名前・他の数字と重ならずに置ける場所が無い数字は描きません（回数と平均所要は線の代替テキストに残ります）。
- **配置**: 呼び出しの順に左から右へ並べます（階層型のレイアウト）。2 層以上をまたぐ呼び出しは、間の層に通過点を置いて他の円や名前を避けて回り込みます。層の中では線の交差が少なくなる順に並べ、呼び出しの連なりはなるべく一直線にそろえます。分岐が多い場合は、呼び出し元の右に縦線を引き、各宛先への矢印をつなぎます。
- **表示件数**: 各層のノードをすべて表示し、長い名前や種類は折り返します。各層が 3 ノード以下なら大きな円の下に名前を表示します。4 ノード以上の層がある場合は、小さな円を層ごとに縦 1 列に並べ、円の右に名前・種類・回数・平均所要を表示します。ノードが増えると図の高さが伸び、サマリ以降の各セクションはその下に続きます。
- DB のプール借り受け・物理接続、ローカルのサブセグメントはコンソールと同じく図に含めません（タイムラインと DB 接続イベントで確認します）。
- 凡例は A〜B 列（固定）、図は C 列から右に置きます。図は横にスクロールすると下の詳細と一緒に動き、A〜B 列は固定のままです。どちらも固定列の境界をまたがないので、横にスクロールしても図が分断されません。凡例には状態（処理中の破線を含む）・灰色の円（記録のない呼び出し先）を書きます。文字枠の幅は文字の幅から求め、A〜B 列に入らないときは状態を 1 列にし、長い文を折り返します。
- 図の円・矢印・名前は 1 つの図形グループにまとめてあり、Excel の表示倍率・フォント・実際の列幅が見積もりと違っても、矢印の端と円の縁はずれません。列幅のピクセルへの換算は、ブックの標準フォント（Meiryo UI 10 pt）の数字の幅 8 px で見積もります。
- 図を省略するには、`config.psd1` の `TraceMap` を `$false` にするか、PowerShell で `-NoTraceMap` を付けて実行します。この場合も左端の 2 列だけを固定し、5 行目からサマリを表示します。

1. **サマリ**  
   トレースID、開始時刻（ローカル / UTC）、所要時間（セグメントから算出・JSON の Duration）、ステータス（ノードのうち最も重い Fault / Throttle / Error / Pending / OK）、セグメント数/サブセグメント数、状態ごとのノード数（Fault / Error / Throttle / 処理中）、入口セグメントの HTTP メソッド/URL/ステータス、経由したサービス、**DB クエリ / DB プール借り受け / DB 初期接続の件数・所要合計・最大所要**（外側のノードの所要時間で、自己時間ではありません）、サイズ上限の超過（`LimitExceeded`。「あり」のときは一部のセグメントが欠けている可能性があります）。借り受けのうち `SlowBorrowMs` 以上かかり、内側に初期接続の記録がないものは、件数を併記します。入口セグメントの結果がこのステータスと違うときだけ「入口セグメントのステータス」を追加します（コンソール一覧のバッジは入口側です）。初期接続が 1 件以上あると紫の太字で表示します。同じ分類の入れ子（例: ラッパー DataSource の `getConnection` の内側の `HikariDataSource.getConnection`、`createPoolEntry` の内側の `Driver.connect`）は外側で 1 回と数え、内側の行には注記を付けます。
2. **処理時間の内訳（自己時間）**  
   分類ごとの件数・自己時間・割合・最大所要（`最大所要[ms]`。1 回の所要時間の最大で、自己時間ではありません）をバー付きで表示します。自己時間は「所要時間から子ノードの区間を除いた時間」です（並行処理があると合計が全体の所要を超えることがあります）。 重なる可能性がある子の時刻が不足する場合、親の自己時間は空欄です。割合は自己時間を算出できたノードの合計に対する割合です。分類内の全ノードで自己時間が欠測の場合、内訳と Index の該当時間は空欄です。
3. **DB 接続イベント（プール借り受け・初期接続）**  
   トレースに記録された借り受け・初期接続だけを、タイムラインと同じ形式で抜き出します。
4. **セグメント タイムライン**  
   親子階層順にインデント（`└`）表示し、分類・状態・HTTP・開始[ms]・所要[ms]・自己[ms]・ガントチャート風のバー・注記・Origin/Namespace・URL/SQL・ID/親ID を表示します。先頭の「全体」行は、各時点で最も時間を占めた処理の分類です。
5. **エラー / 例外**  
   Fault / Error / Throttle のノードと、例外（`cause`）が記録されたノードの例外の種類・メッセージ・スタック（上位32フレーム。それ以降は詳細属性）。例外の記録がないノードは、HTTP ステータスと「(例外の記録なし)」を書きます。`cause` が別セグメントの例外 ID だけのときは、同じトレース内の例外を参照して内容を出します。
6. **詳細属性**  
   `http` / `aws` / `sql` / `annotations` / `metadata` / `cause`（作業ディレクトリ、全スタック、remote など）を `キー.パス` 形式で展開します（No はタイムラインの No）。キーは D〜H 列、値は I 列から右へ表示します。D〜H 列に入らない長いキーは D〜H を結合して折り返し、行を高くします（6 行まで。セルの値は常に全文）。

#### 分類と色

| 分類 | 色 | 判定に使うトレースの情報 |
|---|---|---|
| アプリ処理 | グレー | サービス自身の処理（Java に限らない。Lambda の関数セグメント `AWS::Lambda::Function` を含む）。セグメント本体（API Gateway・Lambda サービスなど AWS マネージドの origin 以外）と、namespace の無いローカルのサブセグメント |
| DBクエリ | 青 | `sql` 属性、`db.system` / `db.statement` などの属性（annotations / metadata）、DynamoDB 呼び出し。`namespace` が `aws` でも、これらの記録があれば DB クエリです（RDS Data API など） |
| DB借り受け | 黄土 | 名前（または `code.function`）が `getConnection` / `borrowConnection` / `acquireConnection` などで、DB 関連属性・クラス名・親ノードなどの根拠がある |
| DB初期接続 | 紫 | DB の文脈（`sql`・`db.*` 属性、借り受けの内側、名前に jdbc / datasource / pool / Driver など）での `connect` / `createConnection` / `newConnection` など |
| 外部/AWS | 淡いグレー | namespace が `remote` / `aws`、HTTP の URL、AWS SDK の operation、API Gateway・Lambda サービスなどのセグメント |
| 初期化 | 茶灰 | 名前が `Initialization` / `Init` / `Restore` / `Cold Start` と完全一致するサブセグメント（Java の `init` や `restore` は対象外） |

#### DB 接続の表示（プール借り受け・初期接続）について

- **トレースに書かれていることだけを表示し、推測で作り出しません。**
- **X-Ray SDK for Java の SQL 計装（`TracingDataSource` / `TracingInterceptor`）はクエリしか記録しません。** プールからの借り受けや物理接続はサブセグメントにならないため、この場合は「DB 接続イベント: 検出なし」と表示されます。
- 閲覧できる Raw data に `HikariDataSource.getConnection` や `Driver.connect` などの記録があるとき、その時間を調べられます。「検出なし」の場合は、タイムラインの DB クエリと親処理の自己時間までを確認できます。手元のデータからプール待ち時間を個別に復元することはできません。
- X-Ray が下流呼び出しから生成した推論セグメントもタイムラインに表示します。DynamoDB などの推論セグメントの自己時間は対応する分類に加え、同じ呼び出し元と重なる操作件数は 1 回と数えます。
- 物理接続のスパンが無く、借り受けが `config.psd1` の `SlowBorrowMs`（既定 50ms）以上かかった場合は、注記に「借り受けが 50ms 以上（推定: 物理接続の新規作成 または プールの空き待ち）」と書きます。これは推定なので、初期接続の件数には数えません。なお `DB初期接続` 自体もスパン名・属性からの分類であり、接続成功や RDS Proxy から Aurora への物理接続確立を直接証明しません。長い借り受けには接続検証・認証・ネットワーク・スケジューリングなども含まれ得ます。

#### 対応している JSON 形式
- X-Ray コンソールの「Raw data」そのままの JSON（`{ "Id": "...", "Duration": ..., "Segments": [ { "Id": "...", "Document": ... } ] }`）
  - `Document` が文字列（エスケープされたJSON文字列）の場合も、展開済みオブジェクトの場合も両方対応しています。
- `Traces` 配列形式（`{ "Traces": [ ... ] }`）
- セグメントドキュメント単体または配列

---

### 2. トレース一覧の整形（`3_FormatTraceList.bat` / `3_FormatTraceList_Clipboard.bat`）

X-Ray コンソールのトレース一覧画面を表ごとコピーしたテキストを整形し、以下の2シートを持つ Excel を出力します。

- **トレース一覧 シート**（Excelテーブル・オートフィルタ付き）  
  トレースID（コンソール詳細画面へのリンク。`HYPERLINK` 関数なので、並べ替えやフィルタをしても各行のリンクはそのまま）、ステータス（色分け）、タイムスタンプ、経過時間(Age)、HTTPメソッド、URL、レスポンスコード（5xx強調）、レスポンスタイム[ms]、Duration[ms]、クライアントIP、その他
- **集計 シート**  
  `メソッド + URL（クエリ文字列除く）` ごとに、件数 / Fault数 / Error数 / Throttle数 / 平均応答[ms] / 最小[ms] / P95[ms] / 最大[ms] を自動集計します。

#### 使い方
- `1_SaveRawJsonFromClipboard.bat` を起動した状態で、コンソールの一覧表を範囲選択して `Ctrl+C` します（ページごとに `input\tracelist\tracelist_<日時>.txt` に保存）。`3_FormatTraceList.bat` でまとめて処理します。
- 1_ を使わない場合は、コピーした状態で `3_FormatTraceList_Clipboard.bat` を実行するか、`input\tracelist\*.txt` に貼り付けて `3_FormatTraceList.bat` を実行します。`.txt` / `.tsv` / `.csv` を `3_FormatTraceList.bat` にドラッグ＆ドロップすると、そのファイルだけを処理します。
- 一覧のつもりで Raw data（JSON）を渡した場合は、1_ / 2_ を使うよう案内して終了します。
- 同じ完全なトレース ID は最初の 1 行を採用します。省略表記は同じ表示でも別リクエストの可能性があるので、各行を集計します。重なるページを何度もコピーすると、省略表記の分だけ件数が増える場合があります。見出し付き TSV / CSV ではページごとに繰り返された同じ見出しを読み飛ばします。
- 表の上のタイトル行（例: `トレース (1,000+)`）やフィルタ式の行が一緒にコピーされていても、その下の見出し行を見つけて列名で読みます。ページの間に挟まったタイトル行（区切りの無い 1 項目だけの行）も読み飛ばします。
- タブ区切り・複数スペース区切り・1セル1行形式のいずれでも、値の内容から自動判別して整形します（コンソール表示言語が英語でも日本語でも動作します）。

---

### 3. 設定ファイル（`config.psd1`）

設定できる項目は次のとおりです（実際のファイルのコメントは英語で書いています。日本語のコメントを書き足す場合は UTF-8 で保存してください。BOM の有無は問いません。設定ファイルは式やコマンドを実行せず、定数だけを読みます）。

```powershell
@{
    # トレース一覧のリンク先AWSリージョン
    Region = 'ap-northeast-1'

    # タイムラインのガントバーの分割列数 (10～200)
    TimelineBuckets = 40

    # 一覧の並び順: InputOrder (入力順) / ResponseTime / Duration (遅い順)
    TraceListSortBy = 'InputOrder'

    # DB プール借り受けがこのミリ秒以上なら「遅い借り受け (推定)」と注記する
    SlowBorrowMs = 50

    # トレース詳細シートの上部にトレースマップを描く ($true / $false)
    TraceMap = $true

    # 作成したブックを Excel で自動的に開く ($true / $false)
    OpenOutput = $true

    # 1_SaveRawJsonFromClipboard: 保存したときに通知音、保存済みのときは別の音、取り込めなかったときに警告音を鳴らす ($true / $false)
    ClipboardSound = $true
}
```

真偽の設定（`TraceMap` / `OpenOutput` / `ClipboardSound`）は `$true` / `$false` で書きます。`'false'` のように引用符で囲んで書いた場合も「無効」として扱い、それ以外の値はエラーで知らせます。

---

### 4. ガイドExcelの Base64 エンコード / 復元

メールやチャット等で `.xlsx` ファイルの添付が制限される環境向けに、ガイドExcel（`XRay_Guide.xlsx`）を Base64 テキスト化した `XRay_Guide.xlsx.base64.txt` と復元スクリプトを用意しています。

- **復元する**: `4_RestoreExcelFromBase64.bat` を実行（または `scripts\Restore-XlsxFromBase64.ps1` を実行）  
  → `XRay_Guide.xlsx.base64.txt` から `XRay_Guide.xlsx` を復元し、SHA256 ハッシュを表示します。既存ファイルと内容が同じならそのまま終了し、異なる場合は既存ファイルを `.bak` に退避して置換します。置換がアクセス拒否になる環境では、`scripts\Restore-XlsxFromBase64.ps1 -OutputPath .\XRay_Guide_restored.xlsx` で新しい名前に復元できます。
- **任意の `.xlsx` を Base64 化する**:  
  `powershell -ExecutionPolicy Bypass -File scripts\Encode-XlsxToBase64.ps1 -InputPath "対象の.xlsx"`

---

## 自動テスト（開発者向け）

生成された本物の OpenXML（`.xlsx`）の ZIP / XML 構造・セル値・数式・書式・テーブル・条件付き書式・枠固定・列幅・トレースマップの図形（線が円や名前を横切らないこと、ラベルが重ならないこと、図形グループの固定位置）と解析ロジックを自動検証します（Excel の起動は不要です）。

```powershell
powershell -ExecutionPolicy Bypass -File tests\Run-Tests.ps1
```

> ガイドの内容を変えたときは、`scripts\Build-GuideWorkbook.ps1` を実行し、続いて `scripts\Encode-XlsxToBase64.ps1 -Force` で配布用テキストを更新します。

---

## サンプルデータでの動作確認手順

`samples/` フォルダにダミーデータを用意しています。初回確認時は以下をお試しください。

1. `samples\sample_trace_*.json` を `input\json\` にコピーし、`2_ConvertJsonToExcel.bat` を実行（`sample_trace_java_db_synthetic.json` は DB 借り受け・初期接続の表示を確認するための合成サンプルです）
2. `samples\sample_tracelist_*.txt` を `input\tracelist\` にコピーし、`3_FormatTraceList.bat` を実行
3. `output\` に作成された `.xlsx` を開いて結果を確認

---

## よくある質問・トラブルシューティング

- **生成した `.xlsx` が自動で Excel で開かない**  
  本ツールは Excel COM を使わずに `.xlsx` を直接生成し、最後に Windows の関連付け（`Invoke-Item`）でファイルを開きます。自動で開かない場合は `output\` フォルダに生成された `.xlsx` を直接 Excel から開いてください。自動で開きたくない場合は `config.psd1` の `OpenOutput` を `$false` にします。
- **ドラッグ＆ドロップしたファイルが見つからないと表示される**  
  フォルダ名やファイル名に `&` `^` `%` などの記号が入っていると、Windows のコマンドプロンプトが引数を正しく渡せない場合があります。名前を変えるか、`input\json\` / `input\tracelist\` に置いてダブルクリックで実行してください。
- **1_SaveRawJsonFromClipboard.bat がコピーを取り込まない**  
  ウィンドウを閉じていないか確認してください。X-Ray の Raw data・トレース一覧以外のコピーは無視します。Raw data が途中で切れていると「Raw data (JSON) として読み取れません」と表示され、警告音が鳴ります（表示欄で `Ctrl+A` してからコピーしてください）。PowerShell ISE などキー入力を監視できない環境では、従来どおり Enter を押したときに取り込みます（`-Manual` で常にこの方式）。  
  数 MB の Raw data をブラウザが書き込んでいる途中はクリップボードを読まず（Windows API で短時間だけ開き、開けなければ次の確認で読み直します）、書き込みが終わってから取り込みます。以前は書き込み中に読むと空として扱い、そのコピーを取りこぼすことがありました。  
  従来のコンソールでは、ウィンドウ内をクリックすると選択モードになって表示が止まり、その間は取り込みも止まっていました。取り込み中はこの「簡易編集モード」を無効にしています（終了すると元に戻ります。取り込み中に文字を選択するときは、タイトルバーの右クリック →「編集」→「範囲指定」）。Windows Terminal では通常どおり選択できます。
- **「出力先のパスが長すぎます」と表示される**  
  Excel は 218 文字を超えるパスに保存できません。ツールのフォルダを `C:\XRayTool` など短い場所に移してください。
- **前回の出力を Excel で開いたまま上書き（`-Force`）した**  
  置き換えられない場合は、作成した結果を `元の名前_時刻.xlsx` の別名で保存し、警告を表示します。
- **JSON 解析エラーになる**  
  メッセージに、読めなくなった位置（行・文字数の目安）が表示されます。Raw data の先頭 `{` から末尾 `}` までが途中で切れていないか確認してください。`1_SaveRawJsonFromClipboard.bat` を使うと前後の余分な文字を除去し、JSON 形式を検証してから保存できます。
- **トレース一覧のリンクを開くと違うリージョンが開く**  
  `config.psd1` の `Region` を対象のリージョン（例: `us-east-1`）に変更してください。

### 入力品質と安全性

- 同一トレース内にセグメント ID の重複、`Segment.Id` と `Document.id` の不一致、トレース ID の不整合がある場合、誤集計を避けるためそのトレースを拒否します。重複が正当な更新であっても自動マージしません。複数トレースの一部だけ失敗した場合は終了コード 3 です。
- 複数の一覧ファイルのうち、見出しだけのファイルや、トレース ID を持つ行がないファイルがあれば、ファイル名を警告し、正常分を出力して終了コード 3 を返します。全入力を通して有効な行がなければ終了コード 2 です。
- Excel のリンク列ではツールが生成したリンクだけを数式として扱います。入力から読み込んだ `=` で始まる ID も文字列として保持します。
- 一覧の CSV/見出し付き TSV の不正な数値・列数・ID は警告し、無効値を欠測または行除外とした部分出力は終了コード 3 を返します。集計の `応答時間の集計件数` は平均・P95・最大の母数です。`< 1 ms` などは上限値で近似し、その他列に元の表記を残します。見出しなしの入力は推定であり、曖昧な値には見出し付き TSV/CSV を推奨します。
- Base64 エンコードで既存ファイルを置換するときは `-Force` が必要です。入力と出力の同一パスは禁止します。
- `input/` と `output/` は Git の管理対象から除外しています。URL・SQL・IP・例外情報等の機密性を確認し、実データをリポジトリへコミットしないでください。除外設定は既に追跡されているファイルには適用されません。
- 回帰テスト: `powershell.exe -NoProfile -ExecutionPolicy Bypass -File tests\Run-Tests.ps1` または `pwsh -NoProfile -File tests/Run-Tests.ps1`。GitHub Actions は Windows PowerShell 5.1 と PowerShell 7 の両方で、実際に生成した `.xlsx` の内容まで検証します。
