# AWS X-Ray トレース調査ツール一式（Windows 11 + Excel 版）

AWS CLI / AWS SDK が使えず、**AWSマネジメントコンソールの閲覧権限のみ**の環境で、X-Ray のトレース一覧や「Raw data（未加工データ）」JSON を手元の Windows PC の Excel に取り込んで分析するためのツール一式です。

## 前提・制約

- **AWS CLI / AWS SDK は使用しません**（すべてローカル PC 内で完結）
- **AWS マネジメントコンソール（閲覧のみ）** からコピーしたデータを使用します
- **CloudWatch Logs へのトレース出力・Transaction Search は不要**です
- **AWS 側の設定変更は一切行いません**
- **動作環境**: Windows 11 / Windows PowerShell 5.1（標準搭載）/ Microsoft Excel（デスクトップ版）
- **実行ポリシーの考慮不要**: 各 `.bat` ファイルが `-ExecutionPolicy Bypass` をそのプロセス限りで指定して PowerShell を起動するため、PC のシステム設定変更や署名対応は不要です

---

## フォルダ・ファイル構成

```text
AWSXray_Script_Tool/
├── README.md                          # この説明書
├── XRay_Guide.xlsx                    # 使い方・フィルタ式・調査観点をまとめたガイドExcel
├── XRay_Guide.xlsx.base64.txt         # 上記ガイドExcelのBase64テキスト版（持ち込み・配布用）
├── config.psd1                        # 設定ファイル（既定リージョン・タイムライン列数）
│
├── 1_SaveRawJsonFromClipboard.bat     # [起動用] クリップボードの Raw data JSON を保存
├── 2_ConvertJsonToExcel.bat           # [起動用] input\json\*.json を Excel に変換（1JSON=1シート）
├── 3_FormatTraceList.bat              # [起動用] input\tracelist\ のトレース一覧テキストを Excel 化
├── 3_FormatTraceList_Clipboard.bat    # [起動用] クリップボードのトレース一覧を直接 Excel 化
├── 4_RestoreExcelFromBase64.bat       # [起動用] Base64テキストから XRay_Guide.xlsx を復元
│
├── input/
│   ├── json/                          # トレース詳細の Raw data JSON (*.json) を配置
│   └── tracelist/                     # トレース一覧のコピペテキスト (*.txt / *.tsv / *.csv) を配置
├── output/                            # 生成された Excel ファイル (.xlsx) の出力先
├── samples/                           # 動作確認用サンプルデータ（JSON / トレース一覧テキスト）
├── docs/
│   └── XRay_Filter_Expressions.md     # X-Ray コンソール用 フィルタ式リファレンス
└── scripts/                           # PowerShell スクリプト本体（直接起動せず .bat から使用）
    ├── XRayCommon.ps1
    ├── Save-RawJsonFromClipboard.ps1
    ├── ConvertTo-XRayExcel.ps1
    ├── Format-TraceList.ps1
    ├── Build-GuideWorkbook.ps1
    ├── Encode-XlsxToBase64.ps1
    └── Restore-XlsxFromBase64.ps1
```

---

## 基本の調査フロー（全体像）

1. **X-Ray コンソールで絞り込む**  
   CloudWatch コンソール ＞「X-Ray トレース」＞「トレース」を開き、期間と **フィルタ式**（例: `http.method = "POST" AND fault`）を指定して検索します。  
   ※ フィルタ式の書き方は [docs/XRay_Filter_Expressions.md](docs/XRay_Filter_Expressions.md) または [XRay_Guide.xlsx](XRay_Guide.xlsx) を参照してください。
2. **トレース一覧を整形する（任意・件数が多いとき）**  
   検索結果のトレース一覧表を範囲選択してコピー（`Ctrl+C`）し、`3_FormatTraceList_Clipboard.bat`（または `input\tracelist\` に `.txt` 保存して `3_FormatTraceList.bat`）を実行します。  
   `output\XRay_TraceList_YYYYMMDD_HHMMSS.xlsx` が出力され、Excel上でフィルタ・ソート・URL別の応答時間集計（平均 / P95 / 最大）が確認できます。
3. **詳細を見たいトレースの「Raw data」を取得する**  
   コンソール（または整形したExcelのトレースIDリンク）からトレース詳細画面を開き、**「Raw data（未加工データ）」** タブ/セクションを表示して JSON 全体をコピー（`Ctrl+C`）します。
4. **JSON を保存する**  
   - **簡単な方法**: `1_SaveRawJsonFromClipboard.bat` を起動し、コピーした状態で `Enter` を押すと `input\json\<トレースID>.json` として保存されます（複数のトレースを連続でコピー→Enter で保存可能。`q` + `Enter` で終了）。
   - **手動配置**: メモ帳やエディタに貼り付けて `input\json\任意の名前.json`（UTF-8）として保存しても構いません。
5. **Excel に変換する（1 JSON ファイル = 1 シート）**  
   `2_ConvertJsonToExcel.bat` をダブルクリックします。  
   `input\json\` 内の全 `.json` ファイルが読み込まれ、`output\XRay_Trace_YYYYMMDD_HHMMSS.xlsx` に出力されます。

---

## 各機能の詳細

### 1. Raw data JSON → Excel 変換（`2_ConvertJsonToExcel.bat`）

1つの JSON ファイルを 1 つのワークシートに出力し、先頭に全体の `Index` シートを作成します。

各トレースシートは、X-Ray コンソールのトレース詳細画面に近い以下の4セクション構成です。

1. **■ トレース サマリ**  
   トレースID、開始時刻（ローカル / UTC）、Duration[ms]（JSON値・セグメント算出値）、ステータス（Fault / Throttle / Error / OK）、セグメント数/サブセグメント数、ルート HTTP メソッド/URL/ステータス、関与サービス、`LimitExceeded`
2. **■ セグメント タイムライン（Segments timeline 相当）**  
   セグメント・サブセグメントを親子階層順にインデント（`└`）表示し、開始[ms]・所要[ms]・ステータス・HTTP情報・リソース・ID/親ID、さらに右側に色付きの**ガントチャート風タイムラインバー**（青=OK、赤=Fault、橙=Error、黄=Throttle）を描画します。
3. **■ エラー / 例外**  
   `fault` / `error` / `throttle` が発生したノードの例外タイプ、メッセージ、スタックトレース（上位8フレーム）を抽出します。
4. **■ 詳細属性**  
   `http` / `aws` / `sql` / `annotations` / `metadata` などの全フィールドを `キー.パス` 形式で展開します。

#### 対応している JSON 形式
- X-Ray コンソールの「Raw data」そのままの JSON（`{ "Id": "...", "Duration": ..., "Segments": [ { "Id": "...", "Document": ... } ] }`）
  - `Document` が文字列（エスケープされたJSON文字列）の場合も、展開済みオブジェクトの場合も両方対応しています。
- `Traces` 配列形式（`{ "Traces": [ ... ] }`）
- セグメントドキュメント単体または配列

---

### 2. トレース一覧の整形（`3_FormatTraceList.bat` / `3_FormatTraceList_Clipboard.bat`）

X-Ray コンソールのトレース一覧画面を表ごとコピーしたテキストを整形し、以下の2シートを持つ Excel を出力します。

- **トレース一覧 シート**（Excelテーブル・オートフィルタ付き）  
  トレースID（コンソール詳細画面へのハイパーリンク付き）、ステータス（色分け）、タイムスタンプ、経過時間(Age)、HTTPメソッド、URL、レスポンスコード（5xx強調）、レスポンスタイム[ms]、Duration[ms]、クライアントIP、その他
- **集計 シート**  
  `メソッド + URL（クエリ文字列除く）` ごとに、件数 / Fault数 / Error数 / Throttle数 / 平均応答[ms] / 最小[ms] / P95[ms] / 最大[ms] を自動集計します。

#### 使い方
- コンソールの一覧表をドラッグ選択して `Ctrl+C` し、`3_FormatTraceList_Clipboard.bat` を実行します（複数ページ分まとめたい場合は、ページごとにテキストファイルへ追記して `input\tracelist\*.txt` に保存し、`3_FormatTraceList.bat` を実行してください。重複トレースIDは自動除外されます）。
- タブ区切り・複数スペース区切り・1セル1行形式のいずれでも、値の内容から自動判別して整形します（コンソール表示言語が英語でも日本語でも動作します）。

---

### 3. 設定ファイル（`config.psd1`）

```powershell
@{
    # トレース一覧のリンク先AWSリージョン
    Region = 'ap-northeast-1'

    # タイムラインのガントバーの分割列数 (10～200)
    TimelineBuckets = 40
}
```

---

### 4. ガイドExcelの Base64 エンコード / 復元

メールやチャット等で `.xlsx` ファイルの添付が制限される環境向けに、ガイドExcel（`XRay_Guide.xlsx`）を Base64 テキスト化した `XRay_Guide.xlsx.base64.txt` と復元スクリプトを用意しています。

- **復元する**: `4_RestoreExcelFromBase64.bat` を実行（または `scripts\Restore-XlsxFromBase64.ps1` を実行）  
  → `XRay_Guide.xlsx.base64.txt` から `XRay_Guide.xlsx` を復元し、SHA256 ハッシュを表示します（既存の `XRay_Guide.xlsx` がある場合は `.bak` に自動退避します）。
- **任意の `.xlsx` を Base64 化する**:  
  `powershell -ExecutionPolicy Bypass -File scripts\Encode-XlsxToBase64.ps1 -InputPath "対象の.xlsx"`

---

## サンプルデータでの動作確認手順

`samples/` フォルダにダミーデータを用意しています。初回確認時は以下をお試しください。

1. `samples\sample_trace_*.json` を `input\json\` にコピーし、`2_ConvertJsonToExcel.bat` を実行
2. `samples\sample_tracelist_*.txt` を `input\tracelist\` にコピーし、`3_FormatTraceList.bat` を実行
3. `output\` に作成された `.xlsx` を開いて結果を確認

---

## よくある質問・トラブルシューティング

- **「Excelを起動できませんでした」と表示される**  
  本ツールは Excel の COM オートメーション（`Excel.Application`）を使用します。Windows 版のデスクトップ Microsoft Excel がインストールされている必要があります（Web 版 Excel のみの環境では動作しません）。
- **JSON 解析エラーになる**  
  Raw data の先頭 `{` から末尾 `}` までが途中で切れていないか確認してください。`1_SaveRawJsonFromClipboard.bat` を使うと前後の余分な文字を除去し、JSON 形式を検証してから保存できます。
- **トレース一覧のリンクを開くと違うリージョンが開く**  
  `config.psd1` の `Region` を対象のリージョン（例: `us-east-1`）に変更してください。
