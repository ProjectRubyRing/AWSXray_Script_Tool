<#
.SYNOPSIS
  X-Ray 調査ガイド Excel (XRay_Guide.xlsx) を生成する。
.DESCRIPTION
  シート: 使い方 / フィルタ式 / 調査の観点 / 出力シートの見方
  生成後は Encode-XlsxToBase64.ps1 で Base64 テキスト化する。
#>
[CmdletBinding()]
param([string]$OutputPath)

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\XRayCommon.ps1"
if (-not $OutputPath) { $OutputPath = Join-Path (Get-ToolRoot) 'XRay_Guide.xlsx' }
$OutputPath = Resolve-ToolPath $OutputPath
$outDir = Split-Path -Parent $OutputPath
if ($outDir -and -not (Test-Path -LiteralPath $outDir)) { New-Item -ItemType Directory -Path $outDir | Out-Null }

function New-Rows { return , ([System.Collections.Generic.List[object]]::new()) }

# ------------------------------------------------------------ 使い方
$usage = New-Rows
$usage.Add(@('手順', '操作', '詳細'))
$usage.Add(@('0', '前提', 'AWS CLI / SDK は使わず、マネジメントコンソールの閲覧だけで調べる。AWS 側の設定は変更しない (CloudWatch Logs への出力や Transaction Search も不要)。必要なもの: Windows 11、Excel、PowerShell 5.1 (標準搭載) または 7。'))
$usage.Add(@('準備', '自動取り込みを起動', '1_SaveRawJsonFromClipboard.bat を起動し、ウィンドウを開いたままにする。以降はブラウザで Ctrl+C するだけで、Raw data は input\json、トレース一覧は input\tracelist に保存される (同じ内容は二重に保存せず、X-Ray と関係のないコピーは無視する。q で終了)。保存すると通知音、保存済みの内容は別の音、取り込めなかったとき (コピーが途中で切れているなど) は警告音が鳴り、ウィンドウのタイトルに件数が出る。'))
$usage.Add(@('1', 'トレースを検索', 'CloudWatch コンソール > X-Ray トレース > トレースで期間とフィルタ式を指定。完全なトレース ID が分かっていれば検索欄に入力し、該当する詳細を開いて手順 4 へ。'))
$usage.Add(@('2', 'トレース一覧をコピー', '検索結果の一覧表をマウスで範囲選択して Ctrl+C (ページごとに保存される)。1_ を使わない場合は、メモ帳に貼り付けて input\tracelist\ に .txt で保存するか、コピーした状態で 3_FormatTraceList_Clipboard.bat を実行する。'))
$usage.Add(@('3', '一覧を整形', '3_FormatTraceList.bat をダブルクリック (ファイルのドラッグ＆ドロップも可)。output\XRay_TraceList_*.xlsx が作られて Excel で開く (「トレース一覧」シートに経過時間(Age)・レスポンスタイム[ms]・所要時間(Duration)[ms] など、「集計」シートに URL 別の件数・平均・P95・最大)。'))
$usage.Add(@('4', 'Raw data をコピー', '整形した Excel のトレース ID のリンクからトレース詳細画面を開き (リージョンは config.psd1)、「Raw data」(未加工データ) の表示欄で Ctrl+A → Ctrl+C。続けて別のトレースを開いてコピーするだけで連続保存できる。'))
$usage.Add(@('5', 'Excel に変換', '2_ConvertJsonToExcel.bat をダブルクリック (JSON ファイルのドラッグ＆ドロップも可)。1 件だけ直接変換する場合はコピー後に 2_ConvertJsonToExcel_Clipboard.bat を実行。output\XRay_Trace_*.xlsx を直接生成して Excel で開く。'))
$usage.Add(@('6', '分析', 'Index シートで全体を比べ、気になるトレースのシートでトレースマップ・サマリ・タイムライン・例外・詳細属性を確認する。'))
$usage.Add(@('', '', ''))
$usage.Add(@('補足', '古い入力', 'input\json と input\tracelist のファイルは毎回すべて読み込まれる。調査対象が変わったら古いファイルを移すか削除する。'))
$usage.Add(@('補足', '実行ポリシー', 'bat が -ExecutionPolicy Bypass を付けて起動する (そのプロセスだけに有効で、PC の設定は変えない)。ps1 を直接実行する必要はない。'))
$usage.Add(@('補足', 'この Excel の復元', 'XRay_Guide.xlsx.base64.txt と scripts\Restore-XlsxFromBase64.ps1 があれば 4_RestoreExcelFromBase64.bat で復元できる。'))

# ------------------------------------------------------------ フィルタ式
$f = New-Rows
$f.Add(@('分類', '構文', '説明', '例', '備考'))
$f.Add(@('真偽キーワード', 'ok', 'リクエスト全体の結果が正常 (HTTP 2xx)', 'ok', ''))
$f.Add(@('真偽キーワード', 'error', 'リクエスト全体の結果がクライアントエラー (4xx)', 'error', '下流で起きて途中で処理されたエラーは見つからない。その場合は service("名前") { error } を使う'))
$f.Add(@('真偽キーワード', 'fault', 'リクエスト全体の結果がサーバーエラー (5xx)', 'fault', '同上。どこかで起きた障害をすべて探すには service() { fault }'))
$f.Add(@('真偽キーワード', 'throttle', 'リクエスト全体の結果がスロットリング (429)', 'throttle', ''))
$f.Add(@('真偽キーワード', 'partial / inferred / first / remote / root', '未完了のセグメントを含む / 推論されたセグメントを含む / その他の補助的な真偽キーワード', 'partial', '意味の詳細は公式ドキュメント「Filter expressions」を参照'))
$f.Add(@('数値キーワード', 'responsetime', 'リクエスト処理時間 (秒)', 'responsetime > 5', 'ミリ秒ではなく秒'))
$f.Add(@('数値キーワード', 'duration', 'トレース全体の所要時間 (秒)', 'duration >= 10', ''))
$f.Add(@('数値キーワード', 'http.status', 'HTTP ステータスコード', 'http.status = 502', ''))
$f.Add(@('文字列キーワード', 'http.method', 'HTTP メソッド', 'http.method = "POST"', 'POSTのみに絞る代表例'))
$f.Add(@('文字列キーワード', 'http.url', 'リクエスト URL', 'http.url CONTAINS "/orders"', ''))
$f.Add(@('文字列キーワード', 'http.useragent', 'User-Agent', 'http.useragent CONTAINS "curl"', ''))
$f.Add(@('文字列キーワード', 'http.clientip', 'クライアント IP', 'http.clientip = "203.0.113.10"', ''))
$f.Add(@('文字列キーワード', 'user', 'セグメントの user フィールド', 'user = "alice"', ''))
$f.Add(@('注釈', 'annotation[キー]', 'アプリが付与した annotations で検索 (文字列/数値/真偽)', 'annotation[tenant] = "acme"', 'annotations はインデックス化され検索可能。metadata は検索不可'))
$f.Add(@('サービス', 'service("名前")', '指定サービスを通ったトレース', 'service("orders-fn")', ''))
$f.Add(@('サービス', 'service("名前") { 条件 }', '指定サービスの中で条件を満たすもの', 'service("orders-fn") { fault }', '波括弧内の書き方は画面のヘルプで要確認'))
$f.Add(@('エッジ', 'edge("送信元","送信先")', '2サービス間の呼び出しに限定', 'edge("orders-api/prod","orders-fn")', '同上'))
$f.Add(@('根本原因', 'rootcause.fault.service { 条件 }', '障害の根本原因として記録されたサービスで絞り込み', 'rootcause.fault.service { name = "payment-api" }', ''))
$f.Add(@('演算子', '= != < <= > >=', '数値・文字列の比較', 'responsetime >= 3', ''))
$f.Add(@('演算子', 'BEGINSWITH / ENDSWITH / CONTAINS', '文字列の前方一致 / 後方一致 / 部分一致', 'http.url BEGINSWITH "https://api."', ''))
$f.Add(@('演算子', 'AND / OR / ( )', '条件の結合とグルーピング', '(error OR fault) AND http.method = "POST"', ''))
$f.Add(@('組合せ例', 'POSTだけ', 'POSTリクエストのみ', 'http.method = "POST"', ''))
$f.Add(@('組合せ例', 'POSTのサーバーエラー', 'POSTで5xxのもの', 'http.method = "POST" AND fault', ''))
$f.Add(@('組合せ例', 'POSTで遅い', 'POSTで処理が3秒超', 'http.method = "POST" AND responsetime > 3', ''))
$f.Add(@('組合せ例', '特定URLのPOST', 'URLに /orders を含むPOST', 'http.method = "POST" AND http.url CONTAINS "/orders"', ''))
$f.Add(@('組合せ例', 'GET以外', 'GET以外のメソッド', 'http.method != "GET"', ''))
$f.Add(@('組合せ例', '4xxまたは5xx', 'クライアント/サーバーエラー全て', 'error OR fault', ''))
$f.Add(@('組合せ例', '特定テナントの障害', 'annotation と fault の組合せ', 'annotation[tenant] = "acme" AND fault', ''))
$f.Add(@('組合せ例', '特定サービス経由の障害', 'サービス指定 + fault', 'service("orders-fn") AND fault', ''))

# ------------------------------------------------------------ 調査の観点
$v = New-Rows
$v.Add(@('観点', '見る場所', '判断のしかた'))
$v.Add(@('どこが遅いか', '処理時間の内訳 / タイムライン 自己[ms]', 'まず内訳でアプリ自身の処理と DB のどちらが長いかを見る。次に自己[ms] の大きい行を探す。開始[ms] の間が空いているところは、記録されていない処理 (未計装) の可能性がある。'))
$v.Add(@('フロントとバックのどちらが遅いか', 'トレースマップの「どこで時間がかかったか」', 'フロント自身・バック自身・フロント → DB・バック → DB・クライアント → DB (直接) に分けた時間と割合を比べる。割合の大きい行と同じ色の矢印・円が、調べる場所。DB への呼び出しは、回数が多くて合計が長いのか、1 回が長いのかを「平均」と「最大」で見分ける。'))
$v.Add(@('DB 接続が遅いか', 'DB 接続イベント / タイムライン', '借り受けの所要時間と、内側の初期接続の記録を確認する。借り受けに時間がかかった原因やプールの状態は、この時間だけでは特定できない。'))
$v.Add(@('どこで失敗したか', 'ステータス列 (Fault/Error/Throttle) と エラー/例外セクション', 'インデントが最も深い異常の行が、根本原因の候補になる。例外の種類とメッセージを確認する。'))
$v.Add(@('リトライ・多重呼び出し', '同名サブセグメントの繰り返し', '同じ名前の呼び出しが続くときは、間隔 (開始[ms]) と annotations (retry など) を見る。'))
$v.Add(@('下流サービスの影響', 'namespace=remote/aws の行', 'HTTP と「URL / SQL / 操作」の列で呼び出し先を特定する。Fault が多い呼び出し先は、一覧の集計シートでも確認する。'))
$v.Add(@('再現条件', '詳細属性: http.request.*, annotations.*', 'メソッド・URL・クライアントIP・テナント等の共通点を探し、フィルタ式で同条件のトレースを再検索。'))
$v.Add(@('データの欠落', 'サマリの「サイズ上限の超過 (LimitExceeded)」/ フィルタ式 partial', 'トレースがサイズの上限を超えると、一部のセグメントが Raw data に含まれないことがある。タイムラインに不自然な空きがないかも確認する。'))

# ------------------------------------------------------------ 出力シートの見方
$o = New-Rows
$o.Add(@('セクション', '列/項目', '内容'))
$role = @{}
foreach ($rd in (Get-XRayRoleDefs)) { $role[$rd.Key] = $rd.Label }
$o.Add(@('トレースマップ', 'どこで時間がかかったか (左上の表)', 'トレース全体の時間を場所ごとに分けた表。フロントコンテナ自身の処理、バックコンテナ自身の処理、DB への呼び出し (呼び出し元ごと)、外部・AWS の呼び出し、サービス間の通信など。値は自己時間なので、同じ時間を 2 か所に数えない (並行して動く処理があると、合計は全体の時間を超える)。行の左の見本は、図の円・矢印と同じ色。'))
$o.Add(@('トレースマップ', 'DB への矢印の色', ('DB へのアクセスは、呼び出し元ごとに色を分ける。{0}コンテナ → DB = 青、{1}コンテナ → DB = 赤紫、{2} → DB (直接) = 青緑の破線。矢印には必ず「呼び出し元 → DB」と、回数・所要の合計・平均を書く (同じ役割の複数のサービスが同じ DB を呼ぶときは、サービス名も書く)。同じ DB は 1 つの円柱にまとめ、矢印は呼び出し元ごとに分けて水平に並べる。サマリの「DB クエリ」の内訳と、タイムライン・DB 接続イベントの名前の色も同じ。' -f $role['Front'], $role['Back'], $role['Client'])))
$o.Add(@('トレースマップ', 'フロント / バック / クライアント直接の決め方', '入口のリクエストを最初に受けるサービスがフロント、他のサービスから呼ばれるサービスがバック (API Gateway や Lambda サービスは飛ばす)。サービス名に front・frontend・back・backend などの語があれば、名前を優先する。違うときは config.psd1 の FrontServices / BackServices / ClientServices にサービス名を書く。クライアント直接は、どのサービスにも属さない DB 呼び出し (親の無いセグメントとして記録されたもの)。親の記録が欠けている呼び出しは「呼び出し元の記録なし」と示し、クライアント直接には含めない。'))
$o.Add(@('トレースマップ', '円 / 円柱 / 矢印 / 配置', 'X-Ray コンソールのトレースマップを、このトレースの Raw data から再現した図。円 = サービス (セグメント名 + 種類でまとめる)、円柱 = DB (DynamoDB を含む)、灰色の円 = 下流のセグメントが記録されていない呼び出し先 (SQS・S3・外部 HTTP など)、矢印 = 呼び出し元 → 呼び出し先。呼び出しの順に左から右へ並べ、2 層以上をまたぐ呼び出しは他の円や名前を避けて回り込む。すべてのノードと数字を表示し、長い名前は折り返す。1 層に 4 つ以上あるときは小さな円を縦に並べ、名前を右に書く。'))
$o.Add(@('トレースマップ', '枠の色 / 中の数字 / 名前の下', '枠 = 状態の内訳。コンソールと同じく OK (緑)・Error (橙)・Throttle (黄土)・Fault (赤)・処理中 (灰色の破線) の回数の割合で塗り分ける。中 = 所要の合計と回数 (小さな円のときは名前の下)。2 回以上なら平均と最大も書く。「自身の処理」 = 下流の呼び出しを除いた、そのサービスだけの時間 (DB のプール借り受け・接続の時間を含む)。名前の下の帯 = いつ動いていたか (左端がトレースの開始、右端が終了。濃い色は自身の処理、薄い色は呼び出し先の応答待ち)。'))
$o.Add(@('トレースマップ', '矢印の数字', '呼び出し側で測った時間。DB 以外の矢印には、呼び出し先の円と値や状態が違うときだけ書く (呼び出し側 640 ms / 呼び出し先 624 ms の差は、通信などの時間)。DB への矢印は常に表示する。図の数字は概数 (10 ms 以上は整数ミリ秒、1 秒以上は秒) で、正確な値はタイムライン。'))
$o.Add(@('トレースマップ', 'スクロールと表示設定', 'トレース詳細シートは左 2 列だけを固定する。時間の表と図の見方は A〜B 列、図は C 列から右にあり、サマリとタイムラインは図の下に続く。図の円・矢印・名前は 1 つの図形グループなので、表示倍率や列幅が違ってもずれない。config.psd1 の TraceMap = $false (または -NoTraceMap) で図を省略できる。'))
$o.Add(@('サマリ', 'トレースID / 開始時刻 / 所要時間', '所要時間は 2 種類: セグメントの最も早い開始から最も遅い終了までの値と、JSON の Duration (秒) をミリ秒に換算した値。'))
$o.Add(@('サマリ', 'ステータス', 'Fault > Throttle > Error > Pending > OK の順で最も重いノード。異常は色付き。入口セグメントの結果がこれと違うときだけ「入口セグメントのステータス」を追加する (コンソール一覧のバッジは入口側)。'))
$o.Add(@('サマリ', 'DB クエリ / DB プール借り受け / DB 初期接続', 'DB クエリは、下の「うち …から」の行で呼び出し元 (フロント・バック・クライアントから直接) ごとに分ける。件数・所要合計・最大所要 (外側のノードの所要時間で、自己時間ではない。同じ分類の入れ子は外側で 1 回と数える)。初期接続が 1 件以上あれば紫の太字。借り受けのうち、SlowBorrowMs (既定 50 ms) 以上かかり、初期接続の記録がないものは件数を併記する (物理接続の新規作成またはプールの空き待ちと推定)。'))
$o.Add(@('サマリ', 'Fault / Error / Throttle / 処理中 (ノード数)', '状態ごとのノード数。終了時刻のない処理中のノードも数える (処理中だけのトレースはステータスが Pending)。'))
$o.Add(@('サマリ', 'サイズ上限の超過 (LimitExceeded)', '「あり」は、トレースがサイズの上限を超えたことを示す。一部のセグメントが Raw data に含まれず、所要時間や件数が実際より少ない可能性がある。'))
$o.Add(@('処理時間の内訳', '自己時間', '所要時間から子ノードの区間を除いた時間を分類ごとに合計。バーは割合。並行処理があると合計が全体の所要を超えることがある。最大所要[ms] は 1 回の所要時間の最大 (自己時間ではない)。'))
# 分類の名前は分類の定義 (XRayAnalysis.ps1 の XRayCategoryDefs) の表示名と同じにする
$cat = @{}
foreach ($cd in (Get-XRayCategoryDefs)) { $cat[$cd.Key] = $cd.Label }
$o.Add(@('分類 (色)', ('{0} (グレー)' -f $cat['App']), 'サービス自身の処理 (Java に限らない。Lambda の関数セグメントを含む)。セグメント本体とローカルのサブセグメント。API Gateway や Lambda サービス自体のセグメントは外部/AWS。'))
$o.Add(@('分類 (色)', ('{0} (青)' -f $cat['DbQuery']), 'sql 属性 / db.* 属性を持つサブセグメント、DynamoDB 呼び出し。'))
$o.Add(@('分類 (色)', ('{0} (黄土)' -f $cat['DbBorrow']), 'getConnection / borrowConnection などのサブセグメント (コネクションプールからの借り受け)。'))
$o.Add(@('分類 (色)', ('{0} (紫)' -f $cat['DbConnect']), 'DB コンテキストでの connect / createConnection などのサブセグメント (物理接続の新規作成)。'))
$o.Add(@('分類 (色)', ('{0} (淡いグレー)' -f $cat['Remote']), 'HTTP・AWS SDK の呼び出し (namespace が remote / aws) と、API Gateway・Lambda サービスなどのセグメント。'))
$o.Add(@('分類 (色)', ('{0} (茶灰)' -f $cat['Init']), ('名前が Initialization / Init / Restore / Cold Start と完全一致するサブセグメント (コールドスタート)。Java の init や restore は{0}。' -f $cat['App'])))
$o.Add(@('DB 接続イベント', '借り受け・初期接続の一覧', 'トレースに記録されたものだけを表示する。標準の SQL 計装 (X-Ray SDK for Java の TracingDataSource など) はクエリのみを記録するため、借り受け・初期接続はデータソースや接続プールへの追加計装があるときだけ表示される。'))
$o.Add(@('タイムライン', '全体 行', '各時点で最も時間を占めた処理の分類を色で表示。'))
$o.Add(@('タイムライン', '名前', 'インデント(└)が親子関係。サービスと DB の行の文字の色は呼び出し元 (フロント = 青、バック = 赤紫、クライアントから直接 = 青緑)。セグメントは太字・淡いグレー行。他サービスのセグメントは呼び出し元サブセグメントの下に配置。'))
$o.Add(@('タイムライン', '開始[ms] / 所要[ms] / 自己[ms]', 'トレースの開始からの経過ミリ秒 / そのノードの所要時間 / 子を除いた自己時間。処理中 (in_progress) のノードは所要が空欄で、バーはトレースの終わりまで薄いグレーになる。'))
$o.Add(@('タイムライン', 'バー (ガント)', '横軸はトレース全体を config.psd1 の TimelineBuckets の列数に分けたもの。色は分類。'))
$o.Add(@('タイムライン', '注記', '「借り受け中に初期接続が発生 (配下スパンからの推定)」「借り受けが 50 ms 以上 (推定: 物理接続の新規作成またはプールの空き待ち)」「終了時刻なし (処理中)」「時刻不整合 (終了時刻が開始時刻より前)」など。'))
$o.Add(@('エラー / 例外', '例外の種類 / メッセージ / スタック', 'cause.exceptions の内容 (ステータスが OK でも例外記録があれば表示する。type が省略されている場合は「(例外の種類記載なし)」)。スタックは上位 32 フレーム。cause が例外 ID だけのときは、同じトレース内の例外を参照する。例外の記録がない異常の行には、HTTP ステータスと「(例外の記録なし)」を表示する。'))
$o.Add(@('詳細属性', 'キー / 値', 'http / aws / sql / annotations / metadata / cause (作業ディレクトリ、全スタック、remote) を「キー.パス」形式で展開したもの。No はタイムラインと対応している。D〜H 列に入らない長いキーは折り返して行を高くする。'))
$idxSelf = (@(Get-XRayCategoryDefs) | ForEach-Object { $_.IndexTitle }) -join '・'
$o.Add(@('Index', 'シート別一覧', ('各トレースシートへのリンク付き。完全なトレース ID はコンソールの該当トレースへのリンク。所要[ms] はトレースの経過時間。分類ごとの自己時間 ({0}) と DB初期接続[件] (物理接続の新規作成と判定された件数) で比較できる。分類の自己時間は、その分類のノードが無ければ 0、ノードはあるが自己時間を算出できなければ空欄。Fault / Error / Throttle / 処理中 はノード数。' -f $idxSelf)))
$o.Add(@('トレースシート', '上部のリンク', '4 行目のリンクからタイムライン / DB接続 / 例外 / 詳細属性 / Index へ直接移動できる。完全なトレース ID のときは「コンソール」で CloudWatch の該当トレースを開く (リージョンは config.psd1)。'))
$o.Add(@('Index', 'シート名', 'JSON のファイル名。1_ で保存した <トレースID>.json は、トレース ID の末尾 24 桁 (コンソールの一覧で ID が省略表示されるときに見える部分)。完全な ID は Index と各シートの 2 行目。'))

$T = Get-XRayTheme
$defs = @(
    @{ Name = '使い方'; Table = 'GuideUsage'; Rows = $usage; Widths = @(8, 28, 130) },
    @{ Name = 'フィルタ式'; Table = 'GuideFilter'; Rows = $f; Widths = @(18, 40, 55, 55, 55) },
    @{ Name = '調査の観点'; Table = 'GuideView'; Rows = $v; Widths = @(24, 48, 100) },
    @{ Name = '出力シートの見方'; Table = 'GuideOutput'; Rows = $o; Widths = @(16, 36, 120) }
)

$OutputPath = Write-XRayReportFile -OutputPath $OutputPath -Force -WriteWorkbook {
    param($savePath)
    $wb = New-XlsxWorkbook -DefaultFontName $T.Font -DefaultFontSize $T.FontSize
    for ($i = 0; $i -lt $defs.Count; $i++) {
        $d = $defs[$i]
        $ws = Add-XlsxWorksheet -Workbook $wb -Name $d.Name
        $rng = Write-XlsxRows -Sheet $ws -Row 1 -Col 1 -Rows $d.Rows -AsText -HeaderRows 1
        Set-XlsxStyle -Sheet $ws -R1 $rng.R1 -C1 $rng.C1 -R2 $rng.R2 -C2 $rng.C2 -WrapText $true -VAlign 'top'
        Add-XlsxTable -Sheet $ws -Name $d.Table -R1 $rng.R1 -C1 $rng.C1 -R2 $rng.R2 -C2 $rng.C2 -ColumnNames ([string[]]$d.Rows[0]) -Style 'TableStyleMedium1'
        for ($c = 0; $c -lt $d.Widths.Count; $c++) { Set-XlsxColumnWidth -Sheet $ws -Col ($c + 1) -Width ([double]$d.Widths[$c]) }
        # 折り返し行数から初期の行高を見積もる (customHeight=0 のため Excel が開く際にも自動調整される)
        for ($r = 0; $r -lt $d.Rows.Count; $r++) {
            $maxLines = 1
            $rowVals = $d.Rows[$r]
            for ($c = 0; $c -lt $rowVals.Count; $c++) {
                $cw = [math]::Max(4.0, [double]$d.Widths[$c] - 2.0)
                $tw = Get-XRayTextWidth ([string]$rowVals[$c])
                $lines = [int][math]::Ceiling([math]::Max(1.0, $tw / $cw))
                if ($lines -gt $maxLines) { $maxLines = $lines }
            }
            if ($maxLines -gt 1) {
                Set-XlsxRowHeight -Sheet $ws -Row ($r + 1) -Height ([math]::Round($maxLines * 14.4, 1)) -CustomHeight $false
            }
        }
        Set-XlsxView -Sheet $ws -SplitRow 1
    }
    $wb.ActiveSheetIndex = 0
    Save-XlsxWorkbook -Workbook $wb -Path $savePath
}
Write-Host ("作成しました: {0}" -f $OutputPath) -ForegroundColor Green
exit 0
