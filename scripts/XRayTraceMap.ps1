# XRayTraceMap.ps1 - X-Ray コンソールの「トレースマップ」(サービス間の呼び出し図) を Raw data から組み立てて描く
# XRayTraceWorkbook.ps1 から dot-source される。図の組み立て (グラフ・配置・線の経路) は Excel に依存しない (単体テスト可能)。
# 注意: このファイルは UTF-8 (BOM付き) で保存すること (Windows PowerShell 5.1 で日本語を正しく読むため)
#
# コンソールのトレースマップと同じ考え方で図にし、DB への呼び出し元と処理時間が分かるように描き足す。
#  - 円: セグメント (サービス) を「名前 + 種類 (origin)」でまとめたもの。入口の前に Client を置く。
#    入口のリクエストを最初に受けるサービスに「フロント」、他のサービスから呼ばれるサービスに「バック」の札を付ける (Set-XRayTraceMapRoles)。
#  - 円柱: DB (SQL・DynamoDB など)。灰色の円: それ以外の、下流のセグメントが記録されていない呼び出し先 (SQS、外部 HTTP など)。
#  - 矢印: 呼び出し元 → 呼び出し先。DB への矢印は呼び出し元の役割 (フロント / バック / クライアントから直接) の色で太く描き、
#    「フロント → DB」と回数・所要を必ず添える。親の無い DB 呼び出し (呼び出しそのものがセグメントとして記録されたもの) は Client からの直接の呼び出しにする。
#  - 円の枠 = 状態の内訳 (コンソールと同じく OK / Error / Throttle / Fault / 処理中 の割合で塗り分ける。色と凡例は状態の定義 XRayStatusDefs)。
#    円の中 = 所要の合計と回数 (概数)。名前の下の帯 = トレース全体のうち、いつ処理していたか。
#  - DB のプール借り受け・物理接続、ローカルのサブセグメントはコンソールと同じく図に含めない (サービスの「DB 接続」の時間とタイムラインで確認する)。
#
# 配置 (階層型レイアウト。Sugiyama 法):
#  1. 深さ優先で循環 (戻りエッジ) を見つけて除き、最長経路で左から右の層を決める。
#  2. 2 層以上をまたぐエッジは、間の層に通過点 (ダミー) を置く。線が途中のノードを貫かず、通過点の位置で迂回する。
#  3. 層の中の並びは、隣の層の位置の平均 (重心) と隣どうしの入れ替えで、交差の最も少ない並びを使う。
#  4. 呼び出し先の左に、入ってくる矢印ごとの「車線」(数字の高さ + 間隔) を積み、その高さをノードの占める範囲に含めてから縦の位置を決める。
#     つながる相手の位置の平均に近づけながら、重ならない間隔と図の高さの範囲を守る (線をなるべく水平にする)。
#     ぶつかるときはサービスの位置を優先し、長い線は通れる 1 つの高さにそろえる。
#  5. 列の間は左から「曲がる場所 → 数字の場所 → 矢印の先」の順に区切る。線が上下に動くのは曲がる場所だけで、数字の場所では車線を水平に進む。
#     車線どうし・通過点・名前は縦に重ならないので、数字が他の線・名前・数字に重なることがなく、すべての数字を描ける。

# 状態の重さ (状態の定義 XRayStatusDefs の Rank。OK < Pending < Error < Throttle < Fault)
$script:XRayMapStatusRank = @{}
foreach ($sd in (Get-XRayStatusDefs)) { $script:XRayMapStatusRank[$sd.Key] = $sd.Rank }

function Get-XRayMapWorseStatus {
    param([string]$A, [string]$B)
    if ([string]::IsNullOrEmpty($A)) { return $B }
    if ([string]::IsNullOrEmpty($B)) { return $A }
    if ($script:XRayMapStatusRank[$B] -gt $script:XRayMapStatusRank[$A]) { return $B }
    return $A
}

function Get-XRayMapInferredType {
    # 推論ノードの種類 (コンソールの表記に合わせる)
    param($Node)
    $ns = [string]$Node.Doc['namespace']
    $name = [string]$Node.Name
    if ($ns -eq 'aws') {
        # 旧 SDK (AWS SDK for Java v1 など) の名前は AmazonDynamoDBv2・AmazonSQS・Amazon S3・AWSLambda など
        switch -regex ($name) {
            '^(?i)(?:amazon ?)?dynamodb(?:v2)?$' { return 'AWS::DynamoDB::Table' }
            '^(?i)(?:amazon ?)?sqs$' { return 'AWS::SQS::Queue' }
            '^(?i)(?:amazon ?)?sns$' { return 'AWS::SNS::Topic' }
            '^(?i)(?:amazon ?)?s3$' { return 'AWS::S3::Bucket' }
            '^(?i)(?:aws ?)?lambda$' { return 'AWS::Lambda' }
            '^(?i)(?:amazon ?)?kinesis$' { return 'AWS::Kinesis::Stream' }
            '^(?i)(?:sfn|stepfunctions|states)$' { return 'AWS::StepFunctions::StateMachine' }
            '^(?i)(?:eventbridge|events)$' { return 'AWS::Events' }
        }
        if ($name -match '^[A-Za-z0-9]+$') { return 'AWS::' + $name }
        return 'AWS'
    }
    if ($Node.Doc['sql'] -is [System.Collections.IDictionary] -or $Node.Category -eq 'DbQuery') { return 'Database::SQL' }
    return 'remote'
}

# ---------------------------------------------------------------- 呼び出し元の役割 (フロント / バック / クライアント)
# 名前の中の語で決める規則。語の区切りは記号・数字・大文字の始まり (order-front、OrderFrontService、APIFront)。
# frontend / backend は続けて書いた名前 (orderbackend) でも、front / back は後ろに container・app・api などが続く名前 (frontcontainer) でも見つける。
# feedback・callback・backup・backoffice のような別の語や、「フィードバック」「バックアップ」は含めない
$script:XRayFrontNameRx = [regex]::new('(?:^|[^a-z])(?:front(?:containers?|app|api|web|service|server|svc)?|bff)(?:[^a-z]|\z)|frontend|storefront|フロント', 'IgnoreCase, CultureInvariant')
$script:XRayBackNameRx = [regex]::new('(?:^|[^a-z])back(?:containers?|app|api|web|service|server|svc)?(?![\W_]*office)(?:[^a-z]|\z)|backend|(?<!フィード|コール|ロール|フォール|プレイ|キャッシュ)バック(?!アップ|グラウンド|オフィス|ログ)', 'IgnoreCase, CultureInvariant')
$script:XRayNameWordRx = [regex]::new('(?<=[a-z0-9])(?=[A-Z])|(?<=[A-Z])(?=[A-Z][a-z])', 'CultureInvariant')
$script:XRayClientNameRx = [regex]::new('^(?:client|クライアント)\z', 'IgnoreCase, CultureInvariant')

function Get-XRayServiceRoleByName {
    # サービス名から役割を決める: 設定 (config.psd1 の FrontServices / BackServices / ClientServices。ワイルドカード可) → 名前の中の語。
    # 名前から決められなければ空文字 (呼び出しの順で決める)。RoleNames: @{ Front = @(名前の型, ...); Back = @(...); Client = @(...) }
    param([string]$Name, $RoleNames)
    if ($null -ne $RoleNames) {
        foreach ($role in 'Front', 'Back', 'Client') {
            foreach ($pattern in @($RoleNames[$role])) { if ($pattern -and $Name -like $pattern) { return $role } }
        }
    }
    if ($script:XRayClientNameRx.IsMatch($Name.Trim())) { return 'Client' }
    $words = $script:XRayNameWordRx.Replace($Name, ' ')
    $front = $script:XRayFrontNameRx.IsMatch($words); $back = $script:XRayBackNameRx.IsMatch($words)
    if ($front -and -not $back) { return 'Front' }
    if ($back -and -not $front) { return 'Back' }
    return ''
}

function Set-XRayTraceMapRoles {
    # サービスのノードに役割 (Role) を付け、DB へのエッジに呼び出し元の役割 (Access) を付ける。
    #  - 名前で決まるサービスはその役割。決まらないサービスは、入口からたどって最初に届くものがフロント、残り (他のサービスから呼ばれるもの) がバック。
    #    API Gateway・Lambda サービスなど AWS のサービスと、呼び出し先だけのノードには役割を付けず、その先へたどる。
    #  - 入口は Client。Client の先にサービスが無いとき (入口のセグメントの親が記録されていないトレース) は、最も早く始まったサービスを入口とみなす。
    param($Graph, $RoleNames)
    $nodes = $Graph.Nodes; $edges = $Graph.Edges
    $cnt = $nodes.Count
    $out = [object[]]::new($cnt)
    for ($i = 0; $i -lt $cnt; $i++) { $out[$i] = [System.Collections.Generic.List[int]]::new() }
    foreach ($e in $edges) { $out[$e.From].Add($e.To) }
    $isApp = [bool[]]::new($cnt)
    for ($i = 0; $i -lt $cnt; $i++) {
        $g = $nodes[$i]
        if ($g.Kind -eq 'Client') { $g.Role = 'Client'; continue }
        if ($g.Kind -ne 'Service' -or $g.Managed -or $g.Partial) { continue }
        $isApp[$i] = $true
        $g.Role = Get-XRayServiceRoleByName $g.Name $RoleNames
    }
    $seen = [bool[]]::new($cnt)
    $queue = [System.Collections.Generic.Queue[int]]::new()
    for ($i = 0; $i -lt $cnt; $i++) { if ($nodes[$i].Kind -eq 'Client') { $seen[$i] = $true; $queue.Enqueue($i) } }
    $found = $false
    while ($queue.Count -gt 0) {
        $v = $queue.Dequeue()
        foreach ($t in $out[$v]) {
            if ($seen[$t]) { continue }
            $seen[$t] = $true
            if ($isApp[$t] -and $nodes[$t].Role -ne 'Client') {
                $found = $true
                if (-not $nodes[$t].Role) { $nodes[$t].Role = 'Front' }
            } else { $queue.Enqueue($t) }
        }
    }
    if (-not $found) {
        $first = $null
        for ($i = 0; $i -lt $cnt; $i++) {
            if ($isApp[$i] -and $nodes[$i].Role -ne 'Client' -and ($null -eq $first -or $nodes[$i].FirstStart -lt $first.FirstStart)) { $first = $nodes[$i] }
        }
        if ($null -ne $first -and -not $first.Role) { $first.Role = 'Front' }
    }
    for ($i = 0; $i -lt $cnt; $i++) { if ($isApp[$i] -and -not $nodes[$i].Role) { $nodes[$i].Role = 'Back' } }
    foreach ($e in $edges) {
        if (-not $nodes[$e.To].IsDb) { continue }
        $e.Access = 'Other'
        if ($nodes[$e.From].Role) { $e.Access = $nodes[$e.From].Role }
    }
}

function New-XRayTraceMapGraph {
    # 戻り値: @{ Nodes; Edges; TotalMs; Parts; RoleOf }。Nodes[0] は Client (入口が無いトレースでは Client を含めない)。
    #  Parts:  自己時間を場所 (フロント自身・バック自身・DB への呼び出し元ごと・外部など) に分けた一覧 (XRayMapPartDefs の順)
    #  RoleOf: モデルのノードの Order → そのノードが動いているサービスの役割 (DB などへの呼び出しは呼び出し元の役割。決まらなければ Other)
    # RoleNames: 設定で指定したサービス名 (Get-XRayServiceRoleByName)
    # 性能: スパンの数だけ回るループの中では関数・スクリプトブロックを呼ばない (円と矢印を新しく作るときだけ呼ぶ)。
    #   状態ごとの回数だけを数え、最も重い状態 (Status) は最後に 1 回だけ求める
    param($Model, $RoleNames = $null)
    $flat = $Model.Nodes.ToArray()
    $IDict = [System.Collections.IDictionary]
    $size = $flat.Count
    foreach ($x in $flat) { if ($x.Order -ge $size) { $size = $x.Order + 1 } }
    $owner = [object[]]::new($size)          # Order → 所属するセグメント (孤立したサブセグメントの木はその根)
    $isCall = [bool[]]::new($size)           # 下流への呼び出しを表すサブセグメントか (コンソールが推論ノードを作る対象)
    $outerCall = [object[]]::new($size)      # 同じセグメントの中で一番外側の下流呼び出し (自分が一番外側なら自分、呼び出しの外なら $null)
    $hasSegChild = [bool[]]::new($size)      # 下流のセグメントが記録されている呼び出し
    # フラットな一覧は親が子より先に並ぶ (前順)
    foreach ($x in $flat) {
        $o = $x.Order
        $p = $x.Parent
        if ($x.Kind -eq 'Segment') {
            if ($null -ne $p -and $x.Doc['inferred'] -is [bool] -and $x.Doc['inferred']) {
                $pOwn = $owner[$p.Order]
                if ($null -ne $pOwn -and (Test-XRayCallSegment $pOwn)) {
                    # 親の無い呼び出しセグメント (OTel CLIENT スパン等) の配下に推論セグメントが付いた場合も、同じ 1 回の呼び出しとしてまとめる
                    $owner[$o] = $pOwn
                    $outerCall[$o] = $outerCall[$p.Order]
                    continue
                }
            }
            $owner[$o] = $x
            # 親の無い呼び出しそのものがセグメントとして記録された場合 (OTel の CLIENT スパンなど)、
            # その内側のサブセグメントは同じ呼び出しの一部であり、呼び出し先からの新たな下流呼び出しにしない
            if (Test-XRayCallSegment $x) { $outerCall[$o] = $x }
            if ($null -ne $p) {
                $hasSegChild[$p.Order] = $true
                # 呼び出しの入れ子 (AWS SDK の呼び出しの中の HTTP 呼び出しなど) の内側に下流のセグメントがあるときは、
                # 外側の呼び出しも「記録がある」とみなす (1 回の呼び出しを、サービスと記録のない呼び出し先の 2 つに描かない)
                $oc = $outerCall[$p.Order]
                if ($null -ne $oc) { $hasSegChild[$oc.Order] = $true }
            }
            continue
        }
        $ns = [string]$x.Doc['namespace']
        $isCall[$o] = $ns -eq 'aws' -or $ns -eq 'remote' -or $x.Category -eq 'DbQuery' -or $x.Doc['sql'] -is $IDict
        if ($null -eq $p) {
            $owner[$o] = $x
            if ($isCall[$o]) { $outerCall[$o] = $x }
            continue
        }
        $po = $p.Order
        $own = $owner[$po]
        if ($null -eq $own) { $own = $p; while ($own.Kind -ne 'Segment' -and $null -ne $own.Parent) { $own = $own.Parent } }   # 念のため (親が後にあるとき)
        $owner[$o] = $own
        if ($p.Kind -ne 'Segment' -or $null -ne $outerCall[$po]) { $outerCall[$o] = $outerCall[$po] }
        if ($isCall[$o] -and $null -eq $outerCall[$o]) { $outerCall[$o] = $x }
    }

    $nodes = [System.Collections.Generic.List[object]]::new()
    # サービス名は大文字小文字を区別する (@{} は区別しないので使わない)
    $nodeByKey = [System.Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
    $edges = [System.Collections.Generic.List[object]]::new()
    $edgeByKey = @{}
    $newNode = {
        param([string]$key, [string]$name, [string]$type, [string]$kind, [int]$order)
        $g = [pscustomobject]@{
            Index = $nodes.Count; Key = $key; Name = $name; Type = $type; Kind = $kind; FirstOrder = $order; FirstStart = [double]::MaxValue
            IsDb = $false; Managed = $false; Partial = $false; Role = ''
            Count = 0; TotalMs = 0.0; TimedCount = 0; MaxMs = $null; Faults = 0; Errors = 0; Throttles = 0; Pendings = 0; Status = 'OK'
            OwnMs = 0.0; OwnMissing = $false; ConnectMs = 0.0; Callees = 0
            Spans = [System.Collections.Generic.List[object]]::new(); OwnSpans = [System.Collections.Generic.List[object]]::new()
            Layer = 0; Position = 0; X = 0.0; Y = 0.0
        }
        $nodes.Add($g); $nodeByKey[$key] = $g
        return $g
    }
    $newEdge = {
        param([string]$key, $from, $to)
        $e = [pscustomobject]@{
            From = $from.Index; To = $to.Index; Access = ''; Count = 0; TotalMs = 0.0; TimedCount = 0; MaxMs = $null
            Faults = 0; Errors = 0; Throttles = 0; Pendings = 0; Status = 'OK'; Back = $false
        }
        $edges.Add($e); $edgeByKey[$key] = $e
        $from.Callees++
        return $e
    }

    # 呼び出し元の側のノード: Client (親の無いセグメントの呼び出し元) と、親の記録がないものの呼び出し元
    $client = $null; $unknown = $null
    foreach ($r in $Model.Roots) { if ($r.Kind -eq 'Segment' -and -not $r.ParentId) { $client = & $newNode 'C|Client' 'Client' '' 'Client' -1; break } }
    foreach ($r in $Model.Roots) { if ($r.Kind -ne 'Segment' -or $r.ParentId) { $unknown = & $newNode 'C|Unknown' '(呼び出し元の記録なし)' '' 'Unknown' -1; break } }

    # セグメントのノード。出現順 (タイムラインと同じ親子順) に作る。
    $svcOf = [object[]]::new($size)
    foreach ($x in $flat) {
        if ($owner[$x.Order] -ne $x) { continue }
        $doc = $x.Doc
        $type = [string]$x.Origin
        $kind = 'Service'; $partial = $false
        if ($x.Kind -ne 'Segment') {
            # 所属するセグメントの記録がないサブセグメント: 呼び出しなら呼び出し先、そうでなければどこかのサービスの処理の一部
            if ($isCall[$x.Order]) { $kind = 'Inferred' } else { $partial = $true }
        } elseif (Test-XRayCallSegment $x) { $kind = 'Inferred' }
        # 種類: 推論セグメントは origin が呼び出し先の種類。それ以外の呼び出しの origin は記録した側の種類なので使わない
        if ($kind -eq 'Inferred' -and (-not $type -or $doc['inferred'] -isnot [bool] -or -not $doc['inferred'])) { $type = Get-XRayMapInferredType $x }
        $isDb = $kind -eq 'Inferred' -and $x.Category -eq 'DbQuery'
        # 同じ DB は、推論セグメントの有無や呼び出しの記録のされ方が違っても 1 つにまとめる (名前だけで見分ける)
        if ($isDb) { $key = 'D|' + $x.Name } elseif ($kind -eq 'Inferred') { $key = 'I|' + $x.Name + '|' + $type } else { $key = 'S|' + $x.Name + '|' + $type }
        $g = $nodeByKey[$key]
        if ($null -eq $g) {
            $g = & $newNode $key ([string]$x.Name) $type $kind $x.Order
            $g.IsDb = $isDb; $g.Partial = $partial
            $g.Managed = $kind -eq 'Service' -and $x.Category -eq 'Remote'
        }
        $g.Count++
        $ms = $x.DurationMs
        if ($null -ne $ms) { $g.TotalMs += $ms; $g.TimedCount++; if ($null -eq $g.MaxMs -or $ms -gt $g.MaxMs) { $g.MaxMs = $ms } }
        if ($null -ne $x.Start -and $x.Start -lt $g.FirstStart) { $g.FirstStart = $x.Start }
        $st = $x.Status
        if ($st -eq 'Fault') { $g.Faults++ } elseif ($st -eq 'Error') { $g.Errors++ } elseif ($st -eq 'Throttle') { $g.Throttles++ } elseif ($st -eq 'Pending') { $g.Pendings++ }
        $svcOf[$x.Order] = $g
    }

    $calleeOf = [System.Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)   # 種類の判定に使う値 (DB か・namespace) + 名前 → 呼び出し先のノード (同じ呼び出し先の種類を毎回求めない)
    $edgeOf = [object[]]::new($size)         # 呼び出し (サブセグメント) とその先のセグメントの Order → エッジ
    foreach ($x in $flat) {
        $o = $x.Order
        $p = $x.Parent
        $st = $x.Status
        $ms = $x.DurationMs
        if ($owner[$o] -eq $x) {
            # セグメント: 呼び出し元 (親サブセグメントの所属セグメント) からのエッジ
            $target = $svcOf[$o]
            if ($null -eq $p) {
                $src = $unknown
                if ($x.Kind -eq 'Segment' -and -not $x.ParentId) { $src = $client }
                if ($null -eq $src) { continue }
            } else {
                $src = $svcOf[$owner[$p.Order].Order]
                if ($null -eq $src) { continue }
                if ($src -eq $target) { $target.Spans.Add(@($x.Start, $x.End, $null)); continue }   # 同じサービスどうしの呼び出しは矢印にしない (コンソールと同じ)
                if ($p.Kind -eq 'Subsegment') {
                    if ($null -ne $p.DurationMs) { $ms = $p.DurationMs }
                    $st = Get-XRayMapWorseStatus $p.Status $st
                }
            }
        } else {
            # サブセグメント: 下流セグメントが記録されていない呼び出しだけを呼び出し先のノードにする (入れ子の呼び出しは外側で 1 回)
            if (-not $isCall[$o] -or $outerCall[$o] -ne $x -or $hasSegChild[$o]) { continue }
            $src = $svcOf[$owner[$o].Order]
            if ($null -eq $src) { continue }
            $isDb = $x.Category -eq 'DbQuery' -or $x.Doc['sql'] -is $IDict
            $callKey = '|'; if ($isDb) { $callKey = 'db|' }
            $callKey += [string]$x.Doc['namespace'] + '|' + $x.Name
            $target = $calleeOf[$callKey]
            if ($null -eq $target) {
                $type = Get-XRayMapInferredType $x
                if ($isDb) { $key = 'D|' + $x.Name } else { $key = 'I|' + $x.Name + '|' + $type }
                $target = $nodeByKey[$key]
                if ($null -eq $target) { $target = & $newNode $key ([string]$x.Name) $type 'Inferred' $o; $target.IsDb = $isDb }
                $calleeOf[$callKey] = $target
            }
            if ($src -eq $target) { continue }
            $target.Count++
            if ($null -ne $ms) { $target.TotalMs += $ms; $target.TimedCount++; if ($null -eq $target.MaxMs -or $ms -gt $target.MaxMs) { $target.MaxMs = $ms } }
            if ($null -ne $x.Start -and $x.Start -lt $target.FirstStart) { $target.FirstStart = $x.Start }
            if ($st -eq 'Fault') { $target.Faults++ } elseif ($st -eq 'Error') { $target.Errors++ } elseif ($st -eq 'Throttle') { $target.Throttles++ } elseif ($st -eq 'Pending') { $target.Pendings++ }
        }
        $edgeKey = [string]$src.Index + '>' + $target.Index
        $e = $edgeByKey[$edgeKey]
        if ($null -eq $e) { $e = & $newEdge $edgeKey $src $target }
        $e.Count++
        if ($null -ne $ms) { $e.TotalMs += $ms; $e.TimedCount++; if ($null -eq $e.MaxMs -or $ms -gt $e.MaxMs) { $e.MaxMs = $ms } }
        if ($st -eq 'Fault') { $e.Faults++ } elseif ($st -eq 'Error') { $e.Errors++ } elseif ($st -eq 'Throttle') { $e.Throttles++ } elseif ($st -eq 'Pending') { $e.Pendings++ }
        $edgeOf[$o] = $e
        if ($null -ne $p -and $owner[$o] -eq $x -and $p.Kind -ne 'Segment') {
            $edgeOf[$p.Order] = $e
            $oc = $outerCall[$p.Order]
            if ($null -ne $oc) { $edgeOf[$oc.Order] = $e }
        }
        # 時間の帯に描く区間 (呼び出し先のノードは、どの呼び出し元からの区間かをエッジで持つ)
        $target.Spans.Add(@($x.Start, $x.End, $e))
    }
    foreach ($g in $nodes) { $g.Status = Get-XRayMapWorstOf $g }
    foreach ($e in $edges) { $e.Status = Get-XRayMapWorstOf $e }
    $graph = [pscustomobject]@{ Nodes = $nodes; Edges = $edges; TotalMs = [double]$Model.TotalMs; TraceStart = $Model.TraceStart; Parts = $null; RoleOf = $null }
    Set-XRayTraceMapRoles $graph $RoleNames

    # 自己時間を場所に分ける: サービスの中の処理はそのサービスへ、呼び出し (とその中の処理) は呼び出し先へ。
    # 下流のセグメントが記録されている呼び出しの自己時間 (呼び出し側の所要 - 呼び出し先の所要) は、サービス間の通信などの時間
    $partMs = @{}; $partMissing = @{}
    $roleOf = [string[]]::new($size)
    foreach ($x in $flat) {
        $o = $x.Order
        $svc = $svcOf[$owner[$o].Order]
        $oc = $outerCall[$o]
        $ms = $x.SelfMs
        if ($svc.Kind -eq 'Service') { $roleOf[$o] = $svc.Role }
        if ($svc.Kind -eq 'Service' -and $null -eq $oc) {
            if ($svc.Role) { $part = 'Own' + $svc.Role } elseif ($svc.Managed) { $part = 'OwnManaged' } else { $part = 'OwnOther' }
            if ($null -eq $ms) { $svc.OwnMissing = $true }
            else {
                $svc.OwnMs += $ms
                if ($x.Category -eq 'DbBorrow' -or $x.Category -eq 'DbConnect') { $svc.ConnectMs += $ms }
            }
            if ($null -ne $x.SelfIntervals) { foreach ($iv in $x.SelfIntervals) { $svc.OwnSpans.Add($iv) } }
        } else {
            if ($null -ne $oc) { $e = $edgeOf[$oc.Order] } else { $e = $edgeOf[$owner[$o].Order] }
            $part = 'Net'
            if ($null -ne $e) {
                $target = $nodes[$e.To]
                if ($target.IsDb) { $part = 'Db' + $e.Access } elseif ($target.Kind -eq 'Inferred') { $part = 'External' }
                if ($svc.Kind -ne 'Service') { $roleOf[$o] = $nodes[$e.From].Role }
            }
        }
        if (-not $roleOf[$o]) { $roleOf[$o] = 'Other' }
        if ($null -eq $ms) { $partMissing[$part] = 1 + $partMissing[$part] } else { $partMs[$part] = $ms + $partMs[$part] }
    }
    $partCount = @{}
    foreach ($e in $edges) {
        $target = $nodes[$e.To]
        if ($target.IsDb) { $part = 'Db' + $e.Access } elseif ($target.Kind -eq 'Inferred') { $part = 'External' } else { continue }
        $partCount[$part] = $e.Count + $partCount[$part]
    }
    $graph.Parts = @(foreach ($pd in $script:XRayMapPartDefs) {
            if ($null -eq $partMs[$pd.Key] -and $null -eq $partMissing[$pd.Key] -and $null -eq $partCount[$pd.Key]) { continue }
            [pscustomobject]@{ Key = $pd.Key; Kind = $pd.Kind; Role = $pd.Role; Ms = $partMs[$pd.Key]; Missing = [int]$partMissing[$pd.Key]; Count = [int]$partCount[$pd.Key] }
        })
    $graph.RoleOf = $roleOf
    return $graph
}

# 「どこで時間がかかったか」の行 (この順に並べる)。Kind: Own (サービスの中) / Db (DB への呼び出し) / Other (それ以外)
$script:XRayMapPartDefs = @(
    [pscustomobject]@{ Key = 'OwnFront';   Kind = 'Own';   Role = 'Front' }
    [pscustomobject]@{ Key = 'OwnBack';    Kind = 'Own';   Role = 'Back' }
    [pscustomobject]@{ Key = 'OwnClient';  Kind = 'Own';   Role = 'Client' }
    [pscustomobject]@{ Key = 'DbFront';    Kind = 'Db';    Role = 'Front' }
    [pscustomobject]@{ Key = 'DbBack';     Kind = 'Db';    Role = 'Back' }
    [pscustomobject]@{ Key = 'DbClient';   Kind = 'Db';    Role = 'Client' }
    [pscustomobject]@{ Key = 'DbOther';    Kind = 'Db';    Role = 'Other' }
    [pscustomobject]@{ Key = 'External';   Kind = 'Other'; Role = '' }
    [pscustomobject]@{ Key = 'OwnManaged'; Kind = 'Other'; Role = '' }
    [pscustomobject]@{ Key = 'Net';        Kind = 'Other'; Role = '' }
    [pscustomobject]@{ Key = 'OwnOther';   Kind = 'Other'; Role = '' }
)

function Get-XRayMapRoleUnitName {
    # 役割の呼び名: 「フロントコンテナ」。その役割のサービスがすべて Lambda 関数なら「フロント関数」
    param($Graph, [string]$Role)
    $label = $script:XRayRoleByKey[$Role].Label
    if ($Role -ne 'Front' -and $Role -ne 'Back') { return $label }
    $any = $false; $allLambda = $true
    foreach ($g in $Graph.Nodes) {
        if ($g.Kind -ne 'Service' -or $g.Role -ne $Role) { continue }
        $any = $true
        if ($g.Type -notlike 'AWS::Lambda*') { $allLambda = $false }
    }
    if ($any -and $allLambda) { return $label + '関数' }
    return $label + 'コンテナ'
}

function Get-XRayMapAccessTitle {
    # DB への矢印に書く見出し (呼び出し元 → DB)
    param([string]$Access, $From = $null)
    if ($Access -eq 'Client') { return 'クライアント → DB (直接)' }
    if ($Access -eq 'Front' -or $Access -eq 'Back') { return $script:XRayRoleByKey[$Access].Label + ' → DB' }
    if ($null -ne $From -and $From.Managed) { return 'AWS サービス → DB' }
    return '呼び出し元不明 → DB'
}

function Get-XRayMapPartLabel {
    # 「どこで時間がかかったか」の行の名前
    param($Graph, $Part)
    if ($Part.Kind -eq 'Own') { return (Get-XRayMapRoleUnitName $Graph $Part.Role) + '自身の処理' }
    if ($Part.Kind -eq 'Db') {
        if ($Part.Role -eq 'Other') { return 'その他 → DB' }
        return (Get-XRayMapAccessTitle $Part.Role)
    }
    switch ($Part.Key) {
        'External'   { return '外部・AWS の呼び出し' }
        'OwnManaged' { return 'AWS サービス自身の処理' }
        'Net'        { return 'サービス間の通信など' }
        default      { return '所属サービス不明の処理' }
    }
}

function Copy-XRayTraceMapGraph {
    # 配置用にグラフを複製する (元のグラフのノード・エッジの Index や層は変えない)
    param($Graph)
    $nodes = [System.Collections.Generic.List[object]]::new()
    foreach ($x in $Graph.Nodes) { $nodes.Add($x.PSObject.Copy()) }
    $edges = [System.Collections.Generic.List[object]]::new()
    foreach ($e in $Graph.Edges) { $edges.Add($e.PSObject.Copy()) }
    return [pscustomobject]@{ Nodes = $nodes; Edges = $edges; TotalMs = $Graph.TotalMs; TraceStart = $Graph.TraceStart; Parts = $Graph.Parts; Layers = @() }
}

function Set-XRayTraceMapLayers {
    # 左から右へ層 (Layer) を割り当てる。循環するエッジは Back = $true にして層の計算から外す。
    # 戻り値: 層ごとのノードの一覧 (層の中は出現順)
    param($Graph)
    $nodes = $Graph.Nodes; $edges = $Graph.Edges
    $cnt = $nodes.Count
    if ($cnt -eq 0) { return , @() }
    $out = [object[]]::new($cnt); $inDeg = [int[]]::new($cnt)
    for ($i = 0; $i -lt $cnt; $i++) { $out[$i] = [System.Collections.Generic.List[object]]::new() }
    foreach ($e in $edges) { $e.Back = $false; $out[$e.From].Add($e); $inDeg[$e.To]++ }
    # 深さ優先で戻りエッジを見つける (0=未訪問, 1=訪問中, 2=完了)。呼び出し元のないノード (Client) から始める
    $state = [int[]]::new($cnt)
    $starts = [System.Collections.Generic.List[int]]::new()
    for ($i = 0; $i -lt $cnt; $i++) { if ($inDeg[$i] -eq 0) { $starts.Add($i) } }
    for ($i = 0; $i -lt $cnt; $i++) { $starts.Add($i) }
    foreach ($s in $starts) {
        if ($state[$s] -ne 0) { continue }
        $stack = [System.Collections.Generic.Stack[object]]::new()
        $stack.Push(@($s, 0)); $state[$s] = 1
        while ($stack.Count -gt 0) {
            $top = $stack.Pop()
            $v = [int]$top[0]; $k = [int]$top[1]
            if ($k -lt $out[$v].Count) {
                $stack.Push(@($v, ($k + 1)))
                $e = $out[$v][$k]
                if ($state[$e.To] -eq 1) { $e.Back = $true }
                elseif ($state[$e.To] -eq 0) { $state[$e.To] = 1; $stack.Push(@($e.To, 0)) }
            } else {
                $state[$v] = 2
            }
        }
    }
    # 最長経路で層を決める (Kahn 法)
    $deg = [int[]]::new($cnt)
    foreach ($e in $edges) { if (-not $e.Back) { $deg[$e.To]++ } }
    $queue = [System.Collections.Generic.Queue[int]]::new()
    for ($i = 0; $i -lt $cnt; $i++) { $nodes[$i].Layer = 0; if ($deg[$i] -eq 0) { $queue.Enqueue($i) } }
    while ($queue.Count -gt 0) {
        $v = $queue.Dequeue()
        foreach ($e in $out[$v]) {
            if ($e.Back) { continue }
            if ($nodes[$e.To].Layer -lt $nodes[$v].Layer + 1) { $nodes[$e.To].Layer = $nodes[$v].Layer + 1 }
            $deg[$e.To]--
            if ($deg[$e.To] -eq 0) { $queue.Enqueue($e.To) }
        }
    }
    # Client 以外の始点 (呼び出し元の記録がないノード) は、呼び出し先の直前の層へ寄せる (長い矢印を作らない)
    $hasPred = [bool[]]::new($cnt)
    foreach ($e in $edges) { if (-not $e.Back) { $hasPred[$e.To] = $true } }
    for ($i = 0; $i -lt $cnt; $i++) {
        if ($hasPred[$i] -or $nodes[$i].Kind -eq 'Client') { continue }
        $min = [int]::MaxValue
        foreach ($e in $out[$i]) { if (-not $e.Back -and $nodes[$e.To].Layer -lt $min) { $min = $nodes[$e.To].Layer } }
        if ($min -ne [int]::MaxValue -and $min - 1 -gt $nodes[$i].Layer) { $nodes[$i].Layer = $min - 1 }
    }
    # 層ごとに出現順で並べる
    $maxLayer = 0
    foreach ($g in $nodes) { if ($g.Layer -gt $maxLayer) { $maxLayer = $g.Layer } }
    $layers = [object[]]::new($maxLayer + 1)
    for ($l = 0; $l -le $maxLayer; $l++) { $layers[$l] = [System.Collections.Generic.List[object]]::new() }
    foreach ($g in $nodes) { $layers[$g.Layer].Add($g) }
    for ($l = 0; $l -le $maxLayer; $l++) {
        $items = $layers[$l].ToArray()
        if ($items.Count -gt 1) {
            $keys = [object[]]::new($items.Count)
            for ($i = 0; $i -lt $items.Count; $i++) { $keys[$i] = [System.Tuple[int, int]]::new([int]$items[$i].FirstOrder, [int]$items[$i].Index) }
            [Array]::Sort($keys, $items)
        }
        for ($i = 0; $i -lt $items.Count; $i++) { $items[$i].Position = $i }
        $layers[$l] = [System.Collections.Generic.List[object]]::new([object[]]$items)
    }
    return , $layers
}

# ---------------------------------------------------------------- 文字の幅
# Meiryo UI の文字幅 (1 em = 1000。ASCII 0x20〜0x7E)。図のラベルの省略位置と文字枠の大きさを決めるための見積もり。
# かなは約 0.82 em (太字 0.9 em)、漢字・全角記号は 1 em。実際の表示幅は Excel の描画で数 % 変わるため、文字枠には余白を持たせる。
$script:XRayMapGlyphW = [int[]]@(
    340, 379, 449, 804, 621, 1032, 727, 259, 439, 439, 621, 804, 349, 439, 349, 449, 621, 621, 621, 621, 621, 621, 621, 621, 621, 621,
    430, 430, 804, 804, 804, 531, 1020, 678, 673, 672, 749, 618, 571, 728, 743, 403, 444, 661, 557, 831, 741, 762, 596, 762, 683, 635,
    636, 729, 683, 1001, 669, 631, 651, 439, 621, 439, 804, 621, 621, 580, 608, 507, 608, 577, 335, 607, 618, 254, 329, 551, 254, 959,
    618, 594, 608, 608, 413, 498, 379, 618, 566, 833, 556, 566, 506, 600, 439, 600, 804)
$script:XRayMapGlyphWBold = [int[]]@(
    332, 385, 537, 833, 677, 1141, 828, 296, 492, 492, 677, 833, 347, 468, 347, 594, 677, 677, 677, 677, 677, 677, 677, 677, 677, 677,
    404, 404, 833, 833, 833, 582, 1003, 740, 731, 688, 790, 653, 616, 775, 806, 509, 507, 743, 603, 908, 810, 801, 687, 801, 750, 674,
    661, 783, 729, 1051, 729, 702, 673, 492, 677, 492, 833, 677, 677, 630, 666, 547, 666, 620, 391, 666, 680, 305, 374, 625, 305, 1026,
    680, 649, 666, 666, 470, 550, 426, 680, 609, 895, 641, 609, 567, 652, 500, 652, 833)

# 文字列 → 幅 (1 em = 1000)。標準と太字で分ける。同じ種類名・見出し・数字が何度も出てくるので覚えておく
$script:XRayMapEmCache = [System.Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
$script:XRayMapEmCacheBold = [System.Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
function Measure-XRayMapText {
    # 文字列の表示幅の見積もり (ピクセル。96 dpi・倍率 100%)。Size: ポイント
    param([string]$Text, [double]$Size, [switch]$Bold)
    if (-not $Text) { return 0.0 }
    $cache = $script:XRayMapEmCache; $tbl = $script:XRayMapGlyphW; $kana = 816
    if ($Bold) { $cache = $script:XRayMapEmCacheBold; $tbl = $script:XRayMapGlyphWBold; $kana = 900 }
    $em = $cache[$Text]
    if ($null -ne $em) { return $em * $Size / 750.0 }
    if ($script:XlsxSerializerReady) {
        $em = [XRayTool.MapTextMetrics]::MeasureEm($Text, [bool]$Bold)
        $cache[$Text] = $em
        return $em * $Size / 750.0
    }
    $em = 0
    foreach ($ch in $Text.ToCharArray()) {
        $c = [int]$ch
        if ($c -ge 0x20 -and $c -le 0x7E) { $em += $tbl[$c - 0x20] }
        elseif ($c -ge 0xDC00 -and $c -le 0xDFFF) { continue }   # 下位サロゲート (上位サロゲートで 1 文字と数えた)
        elseif ($c -eq 0xB7) { $em += 350 }
        elseif ($c -ge 0x3040 -and $c -le 0x30FF) { $em += $kana }
        elseif ($c -lt 0x2000) { $em += 620 }
        else { $em += 1000 }
    }
    $cache[$Text] = $em
    # em / 1000 x ポイント x 96 / 72
    return $em * $Size / 750.0
}

function Get-XRayMapCharWidths {
    # 文字 (UTF-16 の 1 単位) ごとの幅 (1 em = 1000) の配列。Measure-XRayMapText と同じ見積もりで、省略・折り返しの位置を決めるのに使う。
    # サロゲート ペアは上位側に 1 文字分の幅を持たせ、下位側は 0 (ペアを分けない)
    param([string]$Text, [bool]$Bold)
    if ($script:XlsxSerializerReady) { return , [XRayTool.MapTextMetrics]::CharWidths($Text, $Bold) }
    $tbl = $script:XRayMapGlyphW; $kana = 816
    if ($Bold) { $tbl = $script:XRayMapGlyphWBold; $kana = 900 }
    $out = [int[]]::new($Text.Length)
    $i = 0
    foreach ($ch in $Text.ToCharArray()) {
        $c = [int]$ch
        if ($c -ge 0x20 -and $c -le 0x7E) { $out[$i] = $tbl[$c - 0x20] }
        elseif ($c -ge 0xDC00 -and $c -le 0xDFFF) { $out[$i] = 0 }
        elseif ($c -eq 0xB7) { $out[$i] = 350 }
        elseif ($c -ge 0x3040 -and $c -le 0x30FF) { $out[$i] = $kana }
        elseif ($c -lt 0x2000) { $out[$i] = 620 }
        else { $out[$i] = 1000 }
        $i++
    }
    return , $out
}

function Get-XRayMapLineHeight {
    # Excel 16.0 の Meiryo UI で 7.5 pt の 1 行は約 12.4 pt。折り返し行にも行間を含めてからピクセルに換算する。
    param([double]$Size)
    return $Size * 4.0 / 3.0 * 1.7
}

function Get-XRayMapFitText {
    # 図のラベル用に、幅 MaxWidth (ピクセル) に収まるよう末尾を「…」で省略する (全文は図形の代替テキストとタイムラインにある)
    param([string]$Text, [double]$Size, [double]$MaxWidth, [switch]$Bold)
    if ($script:XlsxSerializerReady) { return [XRayTool.MapTextMetrics]::FitText($Text, $Size, $MaxWidth, [bool]$Bold) }
    $s = [string](ConvertTo-CellText $Text -SingleLine)
    if ((Measure-XRayMapText $s $Size -Bold:$Bold) -le $MaxWidth) { return $s }
    $ell = [string][char]0x2026
    $budget = $MaxWidth - (Measure-XRayMapText $ell $Size -Bold:$Bold)
    # 性能: 1 文字ごとに Measure-XRayMapText を呼ばず、文字ごとの幅を先に求めて足していく
    $em = Get-XRayMapCharWidths $s ([bool]$Bold)
    $w = 0.0
    $i = 0
    while ($i -lt $em.Count) {
        $cw = $em[$i] * $Size / 750.0
        if ($w + $cw -gt $budget) { break }
        $w += $cw; $i++
        while ($i -lt $em.Count -and $em[$i] -eq 0) { $i++ }   # 下位サロゲートは上位と一緒に進める
    }
    return $s.Substring(0, $i).TrimEnd() + $ell
}

function Get-XRayMapTextBoxWidth {
    # 文字枠の幅: 文字の幅の見積もりに、Excel の描画の差を見込んだ余白 (12 px か 8 % の大きい方) を足す
    param([double]$TextWidth)
    return [math]::Ceiling($TextWidth + [math]::Max(12.0, $TextWidth * 0.08))
}

# 折り返してよい区切り (この文字の後ろで改行する)
$script:XRayMapBreakChars = @{}
foreach ($breakChar in [char[]]' 、。:.-_@/') { $script:XRayMapBreakChars[$breakChar] = $true }
$script:XRayMapSplitCache = [System.Collections.Generic.Dictionary[string, string[]]]::new([StringComparer]::Ordinal)

function Split-XRayMapText {
    # 文字枠の幅 (余白込み) に合わせ、句読点やホスト名・サービス名の区切りで折り返す。
    # (区切りが行の後半に無いときは文字の途中で改行する。サロゲート ペアは分けない)
    # 結果は覚えておく (複数のトレースに同じサービス名・種類が何度も出てくる)
    param([string]$Text, [double]$Size, [double]$MaxBoxWidth, [switch]$Bold)
    if (-not $Text) { return , [string[]]@() }
    $cacheKey = [string]$Size + '|' + $MaxBoxWidth + '|' + [int][bool]$Bold + '|' + $Text
    $known = $script:XRayMapSplitCache[$cacheKey]
    if ($null -ne $known) { return , $known }
    if ($script:XlsxSerializerReady) {
        $splitArr = [XRayTool.MapTextMetrics]::SplitText($Text, $Size, $MaxBoxWidth, [bool]$Bold)
        $script:XRayMapSplitCache[$cacheKey] = $splitArr
        return , $splitArr
    }
    # 性能: 1 文字ごとに幅と文字枠の計算の関数を呼ばない (Windows PowerShell 5.1 は 1 回の呼び出しに数十 µs かかる)。
    #   文字枠の幅 = ceil(w + max(12, w * 0.08)) (Get-XRayMapTextBoxWidth)。これが上限を超えるのは、w + max(12, w * 0.08) が上限の整数部を超えるとき
    $limit = [math]::Floor($MaxBoxWidth)
    $em = Get-XRayMapCharWidths $Text ([bool]$Bold)
    $sum = 0
    foreach ($e in $em) { $sum += $e }
    $w = $sum * $Size / 750.0
    $pad = $w * 0.08; if ($pad -lt 12.0) { $pad = 12.0 }
    if ($w + $pad -le $limit) {
        $script:XRayMapSplitCache[$cacheKey] = [string[]]@($Text)
        return , $script:XRayMapSplitCache[$cacheKey]
    }
    $lines = [System.Collections.Generic.List[string]]::new()
    $breaks = $script:XRayMapBreakChars
    $rest = $Text; $base = 0   # base: rest の先頭の、Text の中の位置
    while ($rest.Length -gt 0) {
        # 収まる最長の文字数
        $n = $rest.Length
        $i = 0; $w = 0.0
        while ($i -lt $n) {
            $cw = $em[$base + $i] * $Size / 750.0
            if ($i -gt 0) {
                $sum = $w + $cw
                $pad = $sum * 0.08; if ($pad -lt 12.0) { $pad = 12.0 }
                if ($sum + $pad -gt $limit) { break }
            }
            $w += $cw; $i++
            while ($i -lt $n -and $em[$base + $i] -eq 0) { $i++ }   # 下位サロゲートは上位と一緒に進める
        }
        if ($i -eq $n) { $lines.Add($rest); break }
        $cut = $i
        $half = [math]::Floor($i / 2)
        for ($j = $i; $j -gt $half -and $j -gt 1; $j--) {
            if ($breaks[$rest[$j - 1]]) { $cut = $j; break }
            if ($j -lt $n -and $rest[$j] -eq '(') { $cut = $j; break }
        }
        if ($cut -gt 1 -and $cut -lt $n -and [char]::IsHighSurrogate($rest[$cut - 1]) -and [char]::IsLowSurrogate($rest[$cut])) { $cut-- }
        $lines.Add($rest.Substring(0, $cut).TrimEnd())
        $rest = $rest.Substring($cut).TrimStart()
        $base += $n - $rest.Length
    }
    $script:XRayMapSplitCache[$cacheKey] = $lines.ToArray()
    return , $script:XRayMapSplitCache[$cacheKey]
}

# ---------------------------------------------------------------- 数値の表記
function Format-XRayMapMs {
    param($Ms)
    if ($null -eq $Ms) { return '-' }
    $ci = [System.Globalization.CultureInfo]::InvariantCulture
    $v = [double]$Ms
    if ($v -lt 10) { return $v.ToString('0.##', $ci) + ' ms' }
    if ($v -lt 999.5) { return $v.ToString('0', $ci) + ' ms' }
    return ($v / 1000.0).ToString('0.##', $ci) + ' s'
}

function Get-XRayMapAverage {
    param($Item)
    if ($Item.TimedCount -le 0) { return $null }
    return $Item.TotalMs / $Item.TimedCount
}

function Get-XRayMapStatusText {
    # 異常の内訳 (例: "Fault 1 / 3")。すべて OK なら空。すべて処理中のときも空 (回数と所要の側に「処理中」と書くため)。-NoTotal: 「/ 回数」を付けない
    param($Item, [switch]$NoTotal)
    if ($Item.Pendings -eq $Item.Count) { return '' }
    $parts = [System.Collections.Generic.List[string]]::new()
    if ($Item.Faults -gt 0) { $parts.Add(('Fault {0}' -f $Item.Faults)) }
    if ($Item.Throttles -gt 0) { $parts.Add(('Throttle {0}' -f $Item.Throttles)) }
    if ($Item.Errors -gt 0) { $parts.Add(('Error {0}' -f $Item.Errors)) }
    if ($Item.Pendings -gt 0) { $parts.Add(('処理中 {0}' -f $Item.Pendings)) }
    if ($parts.Count -eq 0) { return '' }
    $text = $parts -join ' · '
    if (-not $NoTotal -and $Item.Count -gt 1) { $text += (' / {0}' -f $Item.Count) }
    return $text
}

function Get-XRayMapWorstOf {
    # 内訳から最も重い状態 (Fault > Throttle > Error > Pending > OK)
    param($Item)
    if ($Item.Faults -gt 0) { return 'Fault' }
    if ($Item.Throttles -gt 0) { return 'Throttle' }
    if ($Item.Errors -gt 0) { return 'Error' }
    if ($Item.Pendings -gt 0) { return 'Pending' }
    return 'OK'
}

function Get-XRayMapStatsText {
    # 回数と所要 (例: "4 回 · 計 44 ms (平均 11 ms)"。1 回なら "11 ms")。-AlwaysCount: 1 回でも "1 回 · 11 ms" と書く
    param($Item, [switch]$AlwaysCount)
    $avg = Get-XRayMapAverage $Item
    $unknown = '所要不明'; if ($Item.Pendings -gt 0 -and $Item.Pendings -eq $Item.Count) { $unknown = '処理中' }
    if ($Item.Count -gt 1) {
        if ($null -eq $avg) { return ('{0} 回 · {1}' -f $Item.Count, $unknown) }
        $more = ''; if ($Item.TimedCount -lt $Item.Count) { $more = ' 以上' }   # 処理中などで所要の分からない呼び出しがある
        return ('{0} 回 · 計 {1}{2} (平均 {3})' -f $Item.Count, (Format-XRayMapMs $Item.TotalMs), $more, (Format-XRayMapMs $avg))
    }
    $text = $unknown
    if ($null -ne $avg) { $text = Format-XRayMapMs $avg }
    if ($AlwaysCount) { return ('{0} 回 · {1}' -f $Item.Count, $text) }
    return $text
}

function Get-XRayMapOwnText {
    # サービス自身の処理時間 (下流の呼び出しを除いた自己時間の合計)。下流の呼び出しも DB 接続も無いサービスは所要と同じになるので書かない
    param($Node)
    if ($Node.Kind -ne 'Service' -or $Node.Partial -or $Node.OwnMissing) { return '' }
    if ($Node.Callees -eq 0 -and $Node.ConnectMs -le 0) { return '' }
    $text = '自身の処理 ' + (Format-XRayMapMs $Node.OwnMs)
    if ($Node.ConnectMs -gt 0) { $text += ' (うち DB 接続 ' + (Format-XRayMapMs $Node.ConnectMs) + ')' }
    return $text
}

# ---------------------------------------------------------------- 配置
function Get-XRayMapStyle {
    # 図の寸法 (ピクセル) と文字の大きさ (ポイント)。Large: 1 層 3 ノードまで (名前は円の下)。Compact: それ以上 (小さな円、名前は円の右)
    #  PairStep: 往復の呼び出し (A → B と B → A) の 2 本の線の間隔 / LaneGap: 呼び出し先の左に積む車線の間隔
    #  CurveW: 列の間で線が曲がる場所の最小の幅 / EndW: 数字の右から呼び出し先までの幅 (矢じりと、円の縁へ寄せる曲線)
    #  Slack: 縦の位置を決めるときに、最も高い層より上下へはみ出してよい量 (線を水平にするための遊び。最後に詰める)
    param([string]$Style)
    if ($Style -eq 'Large') {
        return @{
            Style = 'Large'; R = 30.0; Ring = 4.0; ClientR = 20.0; NameSize = 9.0; SubSize = 7.0; InnerSize = 8.5; CountSize = 7.0; ClientSize = 7.0; CallSize = 7.5
            NameMaxW = 170.0; SubMaxW = 190.0; LabelGap = 4.0; Sep = 14.0; DummyHalf = 7.0; DummySep = 8.0; DummyW = 14.0; Slack = 60.0
            PadX = 12.0; PadY = 12.0; PortStep = 8.0; PairStep = 20.0; LaneGap = 6.0; CurveW = 56.0; EndW = 30.0
            DbHalfW = 33.0; DbHalfH = 36.0; DbCap = 7.0; StripW = 130.0; StripH = 5.0; TagH = 16.0
        }
    }
    return @{
        Style = 'Compact'; R = 12.0; Ring = 3.0; ClientR = 12.0; NameSize = 8.0; SubSize = 7.0; InnerSize = 0.0; CountSize = 0.0; ClientSize = 8.0; CallSize = 7.0
        NameMaxW = 220.0; SubMaxW = 280.0; LabelGap = 6.0; Sep = 8.0; DummyHalf = 5.0; DummySep = 4.0; DummyW = 14.0; Slack = 40.0
        PadX = 12.0; PadY = 10.0; PortStep = 6.0; PairStep = 16.0; LaneGap = 5.0; CurveW = 56.0; EndW = 24.0
        DbHalfW = 12.0; DbHalfH = 14.0; DbCap = 4.0; StripW = 150.0; StripH = 4.0; TagH = 0.0
    }
}

function New-XRayMapRun {
    # 図の文字の並び 1 つ。Role: Ink (本文) / Sub (補足) / Status (ノード・エッジの状態の色) / 呼び出し元の役割の Key (その役割の色)
    param([string]$Text, [double]$Size, [bool]$Bold, [string]$Role)
    return [pscustomobject]@{ Text = $Text; Size = $Size; Bold = $Bold; Role = $Role }
}

function New-XRayMapInnerRun {
    # 円の中の 1 行。円の内側の幅 MaxWidth (ピクセル) に収まらないときは、文字を MinSize (pt) まで 0.5 pt ずつ小さくし、
    # それでも収まらなければ末尾を「…」で省略する (全文は円の代替テキストにある)。値の単位 (ms / s) を残すため、省略より先に文字を小さくする
    param([string]$Text, [double]$Size, [bool]$Bold, [string]$Role, [double]$MaxWidth, [double]$MinSize = 6.0)
    $sz = $Size
    while ($sz -gt $MinSize -and (Measure-XRayMapText $Text $sz -Bold:$Bold) -gt $MaxWidth) { $sz = [math]::Max($MinSize, $sz - 0.5) }
    $t = $Text
    if ((Measure-XRayMapText $t $sz -Bold:$Bold) -gt $MaxWidth) { $t = Get-XRayMapFitText $t $sz $MaxWidth -Bold:$Bold }
    return (New-XRayMapRun $t $sz $Bold $Role)
}

# AWS のエンドポイント名 (orderdb@orders-proxy.proxy-xxxx.ap-northeast-1.rds.amazonaws.com) を、見分ける部分と、長く共通する残りに分ける
$script:XRayMapEndpointRx = [regex]::new('^((?:[^@]*@)?[^.@]+)(\..+\.amazonaws\.com(?:\.cn)?)\z', 'IgnoreCase, CultureInvariant')

function New-XRayMapNodeVisual {
    # ノードの形・大きさ・中の文字・名前の行と、ノードが占める範囲 (中心から上 Up / 下 Down、列の幅 ColW) を決める。
    # LaneSpan: 左に積む車線の高さの合計 (DB の円柱はこの高さまで伸ばし、どの矢印も水平に届くようにする)
    param($Node, $P, [double]$LaneSpan = 0.0, [double]$TotalMs = 0.0)
    $compact = $P.Style -eq 'Compact'
    $kind = $Node.Kind
    $caller = $kind -eq 'Client' -or $kind -eq 'Unknown'
    $role = [string]$Node.Role
    $roleLabel = ''; if ($role) { $roleLabel = $script:XRayRoleByKey[$role].Label }
    $shape = 'Circle'; $halfW = $P.R; $halfH = $P.R
    if ($caller) { $halfW = $P.ClientR; $halfH = $P.ClientR }
    elseif ($Node.IsDb) { $shape = 'Cylinder'; $halfW = $P.DbHalfW; $halfH = [math]::Max($P.DbHalfH, $LaneSpan / 2.0 + 2.0) }
    $inner = [System.Collections.Generic.List[object]]::new()
    $lines = [System.Collections.Generic.List[object]]::new()
    if ($caller) {
        if ($kind -eq 'Unknown') {
            $lines.Add(@(New-XRayMapRun '呼び出し元の記録なし' $P.SubSize $true 'Sub'))
            if (-not $compact) { $inner.Add((New-XRayMapRun '?' $P.InnerSize $true 'Sub')) }
        } elseif ($compact) { $lines.Add(@(New-XRayMapRun $roleLabel $P.ClientSize $true $role)) }
        else { $inner.Add((New-XRayMapRun 'Client' $P.ClientSize $true 'Sub')) }
    } else {
        $statusText = ''; if ($Node.Status -ne 'OK') { $statusText = Get-XRayMapStatusText $Node }
        $avg = Get-XRayMapAverage $Node
        $avgText = Format-XRayMapMs $avg; $sumText = $avgText; if ($Node.Count -gt 1) { $sumText = Format-XRayMapMs $Node.TotalMs }
        $name = ConvertTo-CellText $Node.Name -SingleLine
        $tail = ''
        $m = $script:XRayMapEndpointRx.Match($name)
        if ($m.Success) { $name = $m.Groups[1].Value; $tail = $m.Groups[2].Value }
        foreach ($part in (Split-XRayMapText $name $P.NameSize $P.NameMaxW -Bold)) { $lines.Add(@(New-XRayMapRun $part $P.NameSize $true 'Ink')) }
        if ($compact -and $roleLabel) {
            # 小さな円では札の代わりに、名前の後ろへ役割を書く
            $last = $lines.Count - 1
            $lines[$last] = @($lines[$last][0], (New-XRayMapRun ('  ' + $roleLabel) $P.SubSize $true $role))
        }
        if ($tail) { foreach ($part in (Split-XRayMapText $tail $P.SubSize $P.SubMaxW)) { $lines.Add(@(New-XRayMapRun $part $P.SubSize $false 'Sub')) } }
        $type = ConvertTo-CellText $Node.Type -SingleLine
        $own = Get-XRayMapOwnText $Node
        if (-not $compact) {
            # 中に書ける幅: 枠の内側の直径の 9 割 (文字の行は円の中心より上下にずれるので、楕円の左右が欠ける分を見込む)
            $innerW = 0.9 * 2.0 * ($halfW - $P.Ring)
            $head = $avgText.Replace(' ', '')
            if ($null -eq $avg) { $head = '不明'; if ($Node.Pendings -gt 0) { $head = '処理中' } }
            elseif ($Node.Count -gt 1) { $head = '計' + $sumText.Replace(' ', '') }
            $inner.Add((New-XRayMapInnerRun $head $P.InnerSize $true 'Ink' $innerW))
            $inner.Add((New-XRayMapInnerRun ('{0} 回' -f $Node.Count) $P.CountSize $false 'Sub' $innerW))
            if ($type) { foreach ($part in (Split-XRayMapText $type $P.SubSize $P.SubMaxW)) { $lines.Add(@(New-XRayMapRun $part $P.SubSize $false 'Sub')) } }
            # 1 行に入らなければ「(うち DB 接続 …)」を次の行に分ける (数字と単位の間で折り返さない)
            $ownLines = @($own)
            if ($own -and (Measure-XRayMapText $own $P.SubSize) + 12.0 -gt $P.StripW + 12.0) { $ownLines = @($own -replace ' \(', "`n(" -split "`n") }
            foreach ($part in $ownLines) { if ($part) { $lines.Add(@(New-XRayMapRun $part $P.SubSize $false 'Ink')) } }
            if ($Node.Count -gt 1 -and $null -ne $avg) {
                $lines.Add(@(New-XRayMapRun ('平均 {0} · 最大 {1}' -f $avgText, (Format-XRayMapMs $Node.MaxMs)) $P.SubSize $false 'Ink'))
            }
            if ($statusText) { foreach ($part in (Split-XRayMapText $statusText $P.SubSize $P.SubMaxW -Bold)) { $lines.Add(@(New-XRayMapRun $part $P.SubSize $true 'Status')) } }
        } else {
            # 所要を太字で先に書き、回数・平均・種類・異常の内訳を続ける。1 行に入らない種類は独立した行に折り返す
            $time = '所要不明'; $rest = ''
            if ($null -ne $avg) { $time = $avgText } elseif ($Node.Pendings -gt 0) { $time = '処理中' }
            if ($Node.Count -gt 1) {
                $rest = ' · {0} 回' -f $Node.Count
                if ($null -ne $avg) {
                    $time = '計 ' + $sumText; if ($Node.TimedCount -lt $Node.Count) { $time += ' 以上' }
                    $rest += ' (平均 {0})' -f $avgText
                }
            }
            $bad = ''; if ($statusText) { $bad = ' · ' + $statusText }
            $fixedW = (Measure-XRayMapText ($time + $bad) $P.SubSize -Bold) + (Measure-XRayMapText $rest $P.SubSize)
            $typeAlone = $false
            if ($type) {
                if ($fixedW + (Measure-XRayMapText (' · ' + $type) $P.SubSize) -le $P.SubMaxW) { $rest += ' · ' + $type } else { $typeAlone = $true }
            }
            $runs = @(New-XRayMapRun $time $P.SubSize $true 'Ink')
            if ($rest) { $runs += New-XRayMapRun $rest $P.SubSize $false 'Sub' }
            if ($bad) { $runs += New-XRayMapRun $bad $P.SubSize $true 'Status' }
            $lines.Add($runs)
            if ($typeAlone) { foreach ($part in (Split-XRayMapText $type $P.SubSize $P.SubMaxW)) { $lines.Add(@(New-XRayMapRun $part $P.SubSize $false 'Sub')) } }
            if ($own) { foreach ($part in (Split-XRayMapText $own $P.SubSize $P.SubMaxW)) { $lines.Add(@(New-XRayMapRun $part $P.SubSize $false 'Ink')) } }
        }
    }
    $labelW = 0.0; $textH = 0.0
    foreach ($ln in $lines) {
        $w = 0.0; $h = 0.0
        foreach ($run in $ln) {
            $w += Measure-XRayMapText $run.Text $run.Size -Bold:$run.Bold
            $lh = $run.Size * 4.0 / 3.0 * 1.7   # Get-XRayMapLineHeight と同じ計算
            if ($lh -gt $h) { $h = $lh }
        }
        if ($w -gt $labelW) { $labelW = $w }
        $textH += $h
    }
    if ($lines.Count -gt 0) { $labelW = Get-XRayMapTextBoxWidth $labelW; $textH = [math]::Ceiling($textH + 2.0) }
    # 時間の帯は名前の枠の下に続ける (名前の枠の高さ LabelH に含める)
    $strip = -not $caller -and $TotalMs -gt 0 -and ($Node.TimedCount -gt 0 -or $Node.Pendings -gt 0)
    $labelH = $textH
    if ($strip) { $labelH = $textH + $P.StripH + 4.0; if ($labelW -lt $P.StripW) { $labelW = $P.StripW } }
    # 役割の札 (大きな円だけ。円の上に置く)
    $tag = $null
    if (-not $compact -and $roleLabel) { $tag = [pscustomobject]@{ Text = $roleLabel; Role = $role; X = 0.0; Y = 0.0; Width = [math]::Ceiling((Measure-XRayMapText $roleLabel 7.0 -Bold) + 16.0); Height = $P.TagH } }
    $lane = $LaneSpan / 2.0
    if ($compact) {
        $up = [math]::Max([math]::Max($halfH, $labelH / 2.0), $lane) + 1.0; $down = $up
        $colW = 2 * $halfW
        if ($lines.Count -gt 0) { $colW = 2 * $halfW + $P.LabelGap + $labelW }
    } else {
        $up = $halfH + 2.0
        if ($null -ne $tag) { $up += $tag.Height + 3.0 }
        $down = $halfH + 2.0
        if ($lines.Count -gt 0) { $down = $halfH + $P.LabelGap + $labelH + 2.0 }
        if ($lane -gt $up) { $up = $lane }
        if ($lane -gt $down) { $down = $lane }
        $colW = [math]::Max(2 * $halfW, $labelW)
        if ($null -ne $tag -and $tag.Width -gt $colW) { $colW = $tag.Width }
    }
    return [pscustomobject]@{
        Node = $Node; Description = (Get-XRayMapNodeDescription $Node); Shape = $shape; R = $halfW; HalfH = $halfH; Cap = $P.DbCap; Ring = $P.Ring
        Inner = $inner.ToArray(); Lines = $lines.ToArray(); Tag = $tag
        LabelW = $labelW; LabelH = $labelH; TextH = $textH; Up = $up; Down = $down; ColW = $colW
        X = 0.0; Y = 0.0; LabelX = 0.0; LabelY = 0.0; EndScale = 1.0; Strip = $strip; StripX = 0.0; StripY = 0.0; StripParts = $null
    }
}

function New-XRayMapEdgeLabel {
    # 矢印に付ける数字 (呼び出し側から見た回数と所要)。戻り値: @{ Title; Text; Status; Width; Height } / $null (書かない)
    #  - DB への矢印: 必ず書く。1 行目 (Title) に「フロント → DB」、2 行目に回数・所要の合計と平均。
    #    同じ役割の複数のサービスが同じ DB を呼ぶとき (Named) は「バック (stock-api) → DB」とサービス名も書く (線をたどらなくても分かるように)
    #  - それ以外: 呼び出し先の円と同じ値になる矢印には書かない。呼び出し側の時間が呼び出し先の所要と違うとき (差は通信など) と、
    #    状態が違うとき (呼び出し側だけが時間切れで失敗したなど)、複数の呼び出し元から呼ばれる円への矢印にだけ書く
    param($Edge, $From, $To, [int]$InDegree, $P, [bool]$Named)
    $status = ''; if ($Edge.Status -ne 'OK') { $status = Get-XRayMapStatusText $Edge -NoTotal }
    if ($To.IsDb) {
        $size = $P.CallSize
        $title = Get-XRayMapAccessTitle $Edge.Access $From
        if ($Named -and $From.Kind -eq 'Service') { $title = $title.Replace(' → DB', (' ({0}) → DB' -f (Get-XRayMapFitText $From.Name $size 130.0 -Bold))) }
        $text = Get-XRayMapStatsText $Edge -AlwaysCount
        $w = Measure-XRayMapText $text $size
        if ($status) { $w += Measure-XRayMapText (' · ' + $status) $size -Bold }
        $w = [math]::Max($w, (Measure-XRayMapText $title $size -Bold))
        return [pscustomobject]@{ Title = $title; Text = $text; Status = $status; Size = $size; Width = [math]::Ceiling($w * 1.04 + 16.0); Height = [math]::Ceiling(2 * (Get-XRayMapLineHeight $size) + 4.0) }
    }
    $sameState = $Edge.Faults -eq $To.Faults -and $Edge.Errors -eq $To.Errors -and $Edge.Throttles -eq $To.Throttles -and $Edge.Pendings -eq $To.Pendings
    $same = $sameState -and $Edge.Count -eq $To.Count -and (Format-XRayMapMs $Edge.TotalMs) -eq (Format-XRayMapMs $To.TotalMs) -and $Edge.TimedCount -eq $To.TimedCount
    if ($InDegree -lt 2 -and $same) { return $null }
    if ($InDegree -lt 2 -and $sameState) { $status = '' }
    if ($InDegree -lt 2 -and $Edge.Count -eq 1) { $text = '呼び出し側 ' + (Get-XRayMapStatsText $Edge) } else { $text = Get-XRayMapStatsText $Edge -AlwaysCount }
    $w = Measure-XRayMapText $text 7.0
    if ($status) { $w += Measure-XRayMapText (' · ' + $status) 7.0 -Bold }
    return [pscustomobject]@{ Title = ''; Text = $text; Status = $status; Size = 7.0; Width = [math]::Ceiling($w * 1.04 + 8.0); Height = [math]::Ceiling((Get-XRayMapLineHeight 7.0)) }
}

function Set-XRayMapLayerOrder {
    # 層の並びを、隣の層 (Nb: 前の層または次の層のつながり) の位置の平均 (重心) の順にする。
    # 隣のないノードは今の位置を保つ。同じ値は今の並びを保つ (結果を決定的にする)。
    param($Ids, $Nb, [int[]]$Pos)
    $k = $Ids.Count
    if ($k -le 1) { return }
    $arr = $Ids.ToArray()
    $keys = [object[]]::new($k)
    for ($i = 0; $i -lt $k; $i++) {
        $v = $arr[$i]
        $key = [double]$Pos[$v]
        if ($Nb[$v].Count -gt 0) {
            $s = 0.0
            foreach ($w in $Nb[$v]) { $s += $Pos[$w] }
            $key = $s / $Nb[$v].Count
        }
        $keys[$i] = [System.Tuple[double, int]]::new($key, $Pos[$v])
    }
    [Array]::Sort($keys, $arr)
    $Ids.Clear(); $Ids.AddRange([int[]]$arr)
    for ($i = 0; $i -lt $k; $i++) { $Pos[$arr[$i]] = $i }
}

function Set-XRayMapLayerY {
    # 層の中の並び順を保ったまま、各頂点の縦位置 Y を希望の位置 Desired に近づける。
    # 隣どうしの間隔 (下の広がり + 間隔 + 上の広がり) と図の上下 (Top / Bottom) を守る、重み付きの二乗誤差が最小の位置
    # (間隔の分をずらすと単調回帰になる。プール隣接違反アルゴリズムで解き、上下の範囲で切り詰める)。
    # ノードの重みを通過点より大きくし、ぶつかるときは長い線の側が譲る (サービスの連なりが波打たない)
    param([int[]]$Ids, [double[]]$Desired, [double[]]$Up, [double[]]$Down, [bool[]]$IsDummy, [double]$Sep, [double]$DummySep, [double]$Top, [double]$Bottom, [double[]]$Y)
    if ($script:XlsxSerializerReady) {
        [XRayTool.MapLayoutHelper]::SetLayerY($Ids, $Desired, $Up, $Down, $IsDummy, $Sep, $DummySep, $Top, $Bottom, $Y)
        return
    }
    $k = $Ids.Count
    if ($k -eq 0) { return }
    $G = [double[]]::new($k)
    for ($i = 1; $i -lt $k; $i++) {
        $a = $Ids[$i - 1]; $b = $Ids[$i]
        $s = $Sep; if ($IsDummy[$a] -or $IsDummy[$b]) { $s = $DummySep }
        $G[$i] = $G[$i - 1] + $Down[$a] + $s + $Up[$b]
    }
    # ブロックごとの 個数 / 重みの合計 / 重み付きの平均
    $size = [int[]]::new($k); $weight = [double[]]::new($k); $mean = [double[]]::new($k); $nb = 0
    for ($i = 0; $i -lt $k; $i++) {
        $size[$nb] = 1; $mean[$nb] = $Desired[$i] - $G[$i]
        $weight[$nb] = 20.0; if ($IsDummy[$Ids[$i]]) { $weight[$nb] = 1.0 }
        $nb++
        while ($nb -gt 1 -and $mean[$nb - 2] -gt $mean[$nb - 1]) {
            $w = $weight[$nb - 2] + $weight[$nb - 1]
            $mean[$nb - 2] = ($mean[$nb - 2] * $weight[$nb - 2] + $mean[$nb - 1] * $weight[$nb - 1]) / $w
            $weight[$nb - 2] = $w; $size[$nb - 2] += $size[$nb - 1]; $nb--
        }
    }
    $minQ = $Top + $Up[$Ids[0]]
    $maxQ = $Bottom - $Down[$Ids[$k - 1]] - $G[$k - 1]
    if ($maxQ -lt $minQ) { $maxQ = $minQ }
    $i = 0
    for ($b = 0; $b -lt $nb; $b++) {
        $q = $mean[$b]
        if ($q -lt $minQ) { $q = $minQ } elseif ($q -gt $maxQ) { $q = $maxQ }
        for ($j = 0; $j -lt $size[$b]; $j++) { $Y[$Ids[$i]] = $q + $G[$i]; $i++ }
    }
}

function Set-XRayMapLongLines {
    # 2 つ以上の通過点が続く長い線を、通れるなら 1 つの高さにそろえる (層ごとに 1 段ずつ折れないように)。
    # それぞれの通過点が動ける範囲 (層の中の上下の隣との間) の共通部分のうち、今の高さの平均に最も近い位置にする
    param($Chains, $Order, [int[]]$Pos, $Layer, [bool[]]$IsDummy, [double[]]$Up, [double[]]$Down, $P, [double[]]$Y)
    foreach ($ch in $Chains) {
        $count = $ch.Ids.Count - 2
        if ($count -lt 2) { continue }
        $low = [double]::MinValue; $high = [double]::MaxValue; $sum = 0.0
        for ($i = 1; $i -le $count; $i++) {
            $v = $ch.Ids[$i]; $ids = $Order[$Layer[$v]]; $at = $Pos[$v]
            if ($at -gt 0) { $a = $ids[$at - 1]; $edge = $Y[$a] + $Down[$a] + $P.DummySep + $Up[$v]; if ($edge -gt $low) { $low = $edge } }
            if ($at -lt $ids.Count - 1) { $a = $ids[$at + 1]; $edge = $Y[$a] - $Up[$a] - $P.DummySep - $Down[$v]; if ($edge -lt $high) { $high = $edge } }
            $sum += $Y[$v]
        }
        if ($low -gt $high) { continue }
        $level = [math]::Max($low, [math]::Min($high, $sum / $count))
        for ($i = 1; $i -le $count; $i++) { $Y[$ch.Ids[$i]] = $level }
    }
}

function Move-XRayMapVertices {
    # 各層の頂点を、つながる相手の高さの平均に近づける (掃引)。Directions の順に、1: 前の層に合わせる / -1: 次の層に合わせる / 0: 両方。
    # 高さは頂点の中心ではなく、その線の車線の高さで比べる (数字の付いた矢印も水平に近づく)。
    # ノードは隣のノードに合わせ、通過点 (長い線) は気にしない (呼び出しの連なりをまっすぐ保ち、長い線の側を曲げる)。
    # 隣が通過点だけのノード (長い線でだけつながる) と通過点自身は、線の前後に同じ重さで合わせる (長い線をまっすぐにする)。
    # Y (頂点の高さ) を書き換える
    param([int[]]$Directions, $Order, $Pred, $Succ, $SuccLane, $LaneOff, [bool[]]$IsDummy, [double[]]$Up, [double[]]$Down, $P, [double]$Top, [double]$Bottom, [double[]]$Y)
    $nLayers = $Order.Count
    foreach ($dir in $Directions) {
        for ($step = 0; $step -lt $nLayers; $step++) {
            $l = $step; if ($dir -lt 0) { $l = $nLayers - 1 - $step }
            $ids = $Order[$l]
            $k = $ids.Count
            $desired = [double[]]::new($k)
            for ($i = 0; $i -lt $k; $i++) {
                $v = $ids[$i]
                $free = $IsDummy[$v]
                $s = 0.0; $c = 0
                if ($dir -ge 0) {
                    $list = $Pred[$v]; $offs = $LaneOff[$v]; $hasReal = $false
                    if (-not $free) { foreach ($w in $list) { if (-not $IsDummy[$w]) { $hasReal = $true; break } } }
                    for ($j = 0; $j -lt $list.Count; $j++) {
                        $w = $list[$j]
                        if ($hasReal -and $IsDummy[$w]) { continue }
                        $s += $Y[$w] - $offs[$j]; $c++
                    }
                }
                if ($dir -le 0) {
                    $list = $Succ[$v]; $at = $SuccLane[$v]; $hasReal = $false
                    if (-not $free) { foreach ($w in $list) { if (-not $IsDummy[$w]) { $hasReal = $true; break } } }
                    for ($j = 0; $j -lt $list.Count; $j++) {
                        $w = $list[$j]
                        if ($hasReal -and $IsDummy[$w]) { continue }
                        $s += $Y[$w] + $LaneOff[$w][$at[$j]]; $c++
                    }
                }
                if ($c -gt 0) { $desired[$i] = $s / $c } else { $desired[$i] = $Y[$v] }
            }
            if ($k -eq 1) {
                # 1 つだけの層は、上下の範囲に収めるだけでよい
                $v = $ids[0]; $at = $desired[0]; $max = [math]::Max($Top + $Up[$v], $Bottom - $Down[$v])
                if ($at -gt $max) { $at = $max }; if ($at -lt $Top + $Up[$v]) { $at = $Top + $Up[$v] }
                $Y[$v] = $at
            } else { Set-XRayMapLayerY -Ids $ids.ToArray() -Desired $desired -Up $Up -Down $Down -IsDummy $IsDummy -Sep $P.Sep -DummySep $P.DummySep -Top $Top -Bottom $Bottom -Y $Y }
        }
    }
}

function Get-XRayMapPortOffsets {
    # ノードの右側に並べる接続点の縦の位置 (ノードの中心からのずれ。ピクセル)。Partners: 並べた順の線の相手 (頂点の番号)、
    # Desired: それぞれの線が水平に出られる位置 (相手の車線の高さ - ノードの中心)。
    # 間隔 (同じ相手との 2 本 = 往復の呼び出しは PairStep、それ以外は Step) と範囲 (± MaxHalf) を守りながら、希望の位置に最も近づける
    # (まっすぐ進める線は一直線になり、上下の相手へ向かう線はその方向へ寄る)。並べた幅が範囲を超えるときは、間隔の比を保って縮める
    param([int[]]$Partners, [double[]]$Desired, [double]$Step, [double]$PairStep, [double]$MaxHalf = [double]::MaxValue)
    if ($script:XlsxSerializerReady) { return , [XRayTool.MapLayoutHelper]::GetPortOffsets($Partners, $Desired, $Step, $PairStep, $MaxHalf) }
    $k = $Partners.Count
    $at = [double[]]::new($k)
    for ($j = 1; $j -lt $k; $j++) {
        $gapY = $Step
        if ($Partners[$j] -eq $Partners[$j - 1]) { $gapY = $PairStep }
        $at[$j] = $at[$j - 1] + $gapY
    }
    if ($k -eq 0) { return , $at }
    $span = $at[$k - 1]
    if ($span -gt 2.0 * $MaxHalf) {
        $scale = 2.0 * [math]::Max(0.0, $MaxHalf) / $span
        for ($j = 0; $j -lt $k; $j++) { $at[$j] = $at[$j] * $scale }
        $span = $at[$k - 1]
    }
    # 間隔の分をずらすと単調回帰になる (Set-XRayMapLayerY と同じ解き方)
    $sum = [double[]]::new($k); $cnt = [int[]]::new($k); $mean = [double[]]::new($k); $nb = 0
    for ($j = 0; $j -lt $k; $j++) {
        $want = [math]::Max( - $MaxHalf, [math]::Min($MaxHalf, $Desired[$j])) - $at[$j]
        $sum[$nb] = $want; $cnt[$nb] = 1; $mean[$nb] = $want; $nb++
        while ($nb -gt 1 -and $mean[$nb - 2] -gt $mean[$nb - 1]) {
            $sum[$nb - 2] += $sum[$nb - 1]; $cnt[$nb - 2] += $cnt[$nb - 1]; $mean[$nb - 2] = $sum[$nb - 2] / $cnt[$nb - 2]; $nb--
        }
    }
    $j = 0
    for ($b = 0; $b -lt $nb; $b++) {
        $base = [math]::Max( - $MaxHalf, [math]::Min($MaxHalf - $span, $mean[$b]))
        for ($m = 0; $m -lt $cnt[$b]; $m++) { $at[$j] += $base; $j++ }
    }
    return , $at
}

function Get-XRayMapCrossings {
    # 隣り合う層の間で交差する線分の組の数。上の層の並びの順に線分をたどり、それまでの線分のうち下の層の位置がより下にあるものを数える
    # (転倒数。フェニック木で O(線分の数 × log(層の大きさ))。端点を共有する線分は交差と数えない)
    param($Order, $Succ, [int[]]$Pos)
    $total = 0
    for ($l = 0; $l -lt $Order.Count - 1; $l++) {
        $size = $Order[$l + 1].Count
        # 片側が 1 点なら全ての線が端点を共有し、交差しない。
        if ($Order[$l].Count -le 1 -or $size -le 1) { continue }
        $tree = [int[]]::new($size + 1); $seen = 0
        foreach ($u in $Order[$l]) {
            foreach ($w in $Succ[$u]) {
                $upTo = 0; $i = $Pos[$w] + 1
                while ($i -gt 0) { $upTo += $tree[$i]; $i -= $i -band ( - $i) }
                $total += $seen - $upTo
            }
            foreach ($w in $Succ[$u]) {
                $i = $Pos[$w] + 1
                while ($i -le $size) { $tree[$i]++; $i += $i -band ( - $i) }
                $seen++
            }
        }
    }
    return $total
}

function Switch-XRayMapNeighbors {
    # 層の中の隣どうしを、交差が減るなら入れ替える (重心の並べ替えで残った交差を減らす)。戻り値: 減らした交差の数
    param($Order, $Pred, $Succ, [int[]]$Pos)
    $gain = 0
    foreach ($ids in $Order) {
        for ($i = 0; $i -lt $ids.Count - 1; $i++) {
            $v = $ids[$i]; $w = $ids[$i + 1]
            $diff = 0
            foreach ($nb in @($Pred, $Succ)) {
                foreach ($a in $nb[$v]) {
                    $pa = $Pos[$a]
                    foreach ($b in $nb[$w]) { if ($pa -gt $Pos[$b]) { $diff++ } elseif ($pa -lt $Pos[$b]) { $diff-- } }
                }
            }
            if ($diff -gt 0) { $ids[$i] = $w; $ids[$i + 1] = $v; $Pos[$w] = $i; $Pos[$v] = $i + 1; $gain += $diff }
        }
    }
    return $gain
}

function Get-XRayMapStripRuns {
    # 時間の区間 @(開始, 終了) (エポック秒。終了が無ければトレースの終わりまで) を、幅 Width (px) の帯の上で塗る範囲 @(左, 右, 左, 右, …) にする。
    # 短い区間も 1.5 px は塗り、重なり・隙間が 1 px 未満の区間はまとめる (何百回の呼び出しでも範囲の数は帯の幅までに収まる)
    param($Spans, [double]$Start, [double]$TotalMs, [double]$Width)
    if ($script:XlsxSerializerReady -and $Spans -is [System.Collections.IList]) {
        return , [XRayTool.MapLayoutHelper]::GetStripRuns($Spans, $Start, $TotalMs, $Width)
    }
    $lo = [double[]]::new($Spans.Count); $hi = [double[]]::new($Spans.Count); $m = 0
    $scale = $Width * 1000.0 / $TotalMs
    foreach ($sp in $Spans) {
        $s = $sp[0]; $e = $sp[1]
        if ($null -eq $s -or ($null -ne $e -and $e -lt $s)) { continue }
        $x0 = ($s - $Start) * $scale
        $x1 = $Width; if ($null -ne $e) { $x1 = ($e - $Start) * $scale }
        if ($x0 -lt 0) { $x0 = 0.0 }
        if ($x1 -lt $x0 + 1.5) { $x1 = $x0 + 1.5 }
        if ($x1 -gt $Width) { $x1 = $Width; if ($x0 -gt $x1 - 1.5) { $x0 = $x1 - 1.5 } }
        $lo[$m] = $x0; $hi[$m] = $x1; $m++
    }
    if ($m -gt 1) { [Array]::Sort($lo, $hi, 0, $m) }
    $runs = [System.Collections.Generic.List[double]]::new()
    for ($i = 0; $i -lt $m; $i++) {
        $last = $runs.Count - 1
        if ($last -gt 0 -and $lo[$i] -lt $runs[$last] + 1.0) { if ($hi[$i] -gt $runs[$last]) { $runs[$last] = $hi[$i] } }
        else { $runs.Add($lo[$i]); $runs.Add($hi[$i]) }
    }
    return , $runs.ToArray()
}

function Get-XRayTraceMapLayout {
    # 図の配置 (ピクセル。図の左上が 0,0)。コンソールと同じく左から右へ呼び出しの順に並べる。
    # 1 層 LargeRows 個までなら大きな円 (名前は円の下)。それより多ければ小さな円 (名前は円の右) で全ノードを縦に並べる。
    # 戻り値: @{ Graph (図に描くグラフ。ノードに Layer / Position / X / Y); Style; Width; Height; Nodes (円・名前の位置); Paths (線); Branches (分岐の縦線); EdgeLabels }
    param($Graph, [int]$LargeRows = 3)
    if ($LargeRows -lt 1) { $LargeRows = 1 }
    $g = Copy-XRayTraceMapGraph $Graph
    $g.Layers = Set-XRayTraceMapLayers $g
    $maxCount = 0
    foreach ($ly in $g.Layers) { if ($ly.Count -gt $maxCount) { $maxCount = $ly.Count } }
    $styleName = 'Large'
    if ($maxCount -gt $LargeRows) { $styleName = 'Compact' }
    $P = Get-XRayMapStyle $styleName
    $compact = $styleName -eq 'Compact'
    $nodes = $g.Nodes; $edges = $g.Edges
    $n = $nodes.Count
    $nLayers = $g.Layers.Count
    $layout = [pscustomobject]@{
        Graph = $g; Layers = $g.Layers; Style = $styleName; Params = $P; Width = 200.0; Height = 2 * $P.PadY + 2 * $P.R
        Nodes = [object[]]@()
        Branches = [System.Collections.Generic.List[object]]::new()
        Paths = [System.Collections.Generic.List[object]]::new(); EdgeLabels = [System.Collections.Generic.List[object]]::new()
    }
    if ($n -eq 0) { return $layout }

    # ---- 頂点と線の連なり: 2 層以上をまたぐエッジは間の層に通過点 (ダミー) を置く。戻りエッジは向きを逆にして同じように通す (描くときに元の向きへ戻す)。
    # 頂点の番号はノードが 0〜n-1、通過点が n 以降。vPred[v] の並びが、頂点 v の左の車線の番号になる (vSuccLane: 次の頂点の側の車線の番号)
    $vLayer = [System.Collections.Generic.List[int]]::new()
    $vPred = [System.Collections.Generic.List[object]]::new(); $vSucc = [System.Collections.Generic.List[object]]::new(); $vSuccLane = [System.Collections.Generic.List[object]]::new()
    for ($i = 0; $i -lt $n; $i++) {
        $vLayer.Add([int]$nodes[$i].Layer)
        $vPred.Add([System.Collections.Generic.List[int]]::new()); $vSucc.Add([System.Collections.Generic.List[int]]::new()); $vSuccLane.Add([System.Collections.Generic.List[int]]::new())
    }
    $inDeg = [int[]]::new($n)
    $sameRole = @{}   # DB と役割の組 → その役割で呼んでいるサービスの数
    foreach ($e in $edges) { $inDeg[$e.To]++; if ($e.Access) { $sameRole[[string]$e.To + $e.Access] = 1 + $sameRole[[string]$e.To + $e.Access] } }
    $chains = [System.Collections.Generic.List[object]]::new()
    $laneH = [object[]]::new($n); $laneSpan = [double[]]::new($n); $rightOf = [object[]]::new($n)
    for ($i = 0; $i -lt $n; $i++) { $laneH[$i] = [System.Collections.Generic.List[double]]::new(); $rightOf[$i] = [System.Collections.Generic.List[int]]::new() }
    foreach ($e in $edges) {
        if ($e.From -eq $e.To) { continue }
        $a = [int]$e.From; $b = [int]$e.To; $rev = $false
        if ($nodes[$b].Layer -lt $nodes[$a].Layer) { $a = [int]$e.To; $b = [int]$e.From; $rev = $true }
        $ids = [System.Collections.Generic.List[int]]::new(); $ids.Add($a)
        $prev = $a
        for ($l = $nodes[$a].Layer + 1; $l -lt $nodes[$b].Layer; $l++) {
            $d = $vLayer.Count
            $vLayer.Add($l)
            $vPred.Add([System.Collections.Generic.List[int]]::new()); $vSucc.Add([System.Collections.Generic.List[int]]::new()); $vSuccLane.Add([System.Collections.Generic.List[int]]::new())
            $vSucc[$prev].Add($d); $vSuccLane[$prev].Add(0); $vPred[$d].Add($prev)
            $ids.Add($d); $prev = $d
        }
        # 車線の高さ: 数字があればその高さ + 間隔、無ければ線の間隔だけ
        $label = New-XRayMapEdgeLabel $e $nodes[$e.From] $nodes[$e.To] $inDeg[$e.To] $P ($sameRole[[string]$e.To + $e.Access] -gt 1)
        $h = $P.PortStep + 2.0; if ($null -ne $label) { $h = $label.Height + $P.LaneGap }
        $lane = $vPred[$b].Count
        $vSucc[$prev].Add($b); $vSuccLane[$prev].Add($lane); $vPred[$b].Add($prev)
        $laneH[$b].Add($h); $laneSpan[$b] += $h
        $ids.Add($b)
        $rightOf[$a].Add($chains.Count)
        $chains.Add([pscustomobject]@{ Edge = $e; Ids = $ids.ToArray(); Reversed = $rev; Label = $label; Lane = $lane })
    }
    $vn = $vLayer.Count
    $isDummy = [bool[]]::new($vn)
    for ($v = $n; $v -lt $vn; $v++) { $isDummy[$v] = $true }

    # ---- ノードの見た目 (円・円柱の大きさ、名前の行、占める範囲)
    $vis = [object[]]::new($n)
    for ($i = 0; $i -lt $n; $i++) { $vis[$i] = New-XRayMapNodeVisual $nodes[$i] $P $laneSpan[$i] $g.TotalMs }

    # ---- 層の中の並び: ノードは層の出現順、ダミーはその後ろから始め、重心で上下に並べ替えて交差の最も少ない並びを使う。残った交差は隣どうしの入れ替えで減らす
    $order = [object[]]::new($nLayers)
    for ($l = 0; $l -lt $nLayers; $l++) { $order[$l] = [System.Collections.Generic.List[int]]::new() }
    foreach ($ly in $g.Layers) { foreach ($gn in $ly) { $order[$gn.Layer].Add([int]$gn.Index) } }
    for ($v = $n; $v -lt $vn; $v++) { $order[$vLayer[$v]].Add($v) }
    $pos = [int[]]::new($vn)
    for ($l = 0; $l -lt $nLayers; $l++) { for ($i = 0; $i -lt $order[$l].Count; $i++) { $pos[$order[$l][$i]] = $i } }
    $saveOrder = {
        $snap = [object[]]::new($nLayers)
        for ($l = 0; $l -lt $nLayers; $l++) { $snap[$l] = $order[$l].ToArray() }
        return , $snap
    }
    for ($l = 1; $l -lt $nLayers; $l++) { Set-XRayMapLayerOrder $order[$l] $vPred $pos }
    $best = & $saveOrder
    $bestCross = Get-XRayMapCrossings $order $vSucc $pos
    for ($it = 0; $it -lt 7 -and $bestCross -gt 0; $it++) {
        if ($it % 2 -eq 0) { for ($l = $nLayers - 2; $l -ge 0; $l--) { Set-XRayMapLayerOrder $order[$l] $vSucc $pos } }
        else { for ($l = 1; $l -lt $nLayers; $l++) { Set-XRayMapLayerOrder $order[$l] $vPred $pos } }
        $c = Get-XRayMapCrossings $order $vSucc $pos
        if ($c -lt $bestCross) { $bestCross = $c; $best = & $saveOrder }
    }
    for ($l = 0; $l -lt $nLayers; $l++) {
        $order[$l].Clear(); $order[$l].AddRange([int[]]$best[$l])
        for ($i = 0; $i -lt $order[$l].Count; $i++) { $pos[$order[$l][$i]] = $i }
    }
    for ($it = 0; $it -lt 6 -and $bestCross -gt 0; $it++) {
        $gain = Switch-XRayMapNeighbors $order $vPred $vSucc $pos
        if ($gain -le 0) { break }
        $bestCross -= $gain
    }

    # ---- 右側の接続点: 小さな円では名前の右端から線を出す。6 本以上に分かれるときは縦線 (分岐) を引き、そこから各宛先の高さへ水平に伸ばす
    # (DB への矢印は、役割の色の別の縦線に分ける)。
    # それより少なければ、接続点を並べた幅がノードの帯 (Up / Down) に収まるよう先に帯を広げる (線が同じ列の他の名前や円を横切らない)。
    # 並べる順は縦の位置が決まってから決めるが、同じ相手の 2 本は必ず隣り合うので、並べた幅は順序によらない
    $useBus = [bool[]]::new($n)
    if ($compact) {
        for ($i = 0; $i -lt $n; $i++) {
            $k = $rightOf[$i].Count
            if ($k -le 1) { continue }
            $reversed = $false
            $partners = [int[]]::new($k)
            for ($j = 0; $j -lt $k; $j++) { $ch = $chains[$rightOf[$i][$j]]; $partners[$j] = $ch.Ids[1]; if ($ch.Reversed) { $reversed = $true } }
            if ($k -ge 6 -and -not $reversed) { $useBus[$i] = $true; continue }
            [Array]::Sort($partners)
            $offs = Get-XRayMapPortOffsets $partners ([double[]]::new($k)) $P.PortStep $P.PairStep
            $need = ($offs[$k - 1] - $offs[0]) / 2.0 + 2.0   # 並べた幅の半分 + 線の太さの分の余白
            if ($need -gt $vis[$i].Up) { $vis[$i].Up = $need; $vis[$i].Down = $need }
        }
    }

    # ---- 縦の位置: 各層を積み上げた高さの最大を図の高さにし、つながる相手の位置の平均に近づける (上下の掃引を繰り返す)
    $up = [double[]]::new($vn); $dn = [double[]]::new($vn)
    for ($v = 0; $v -lt $vn; $v++) {
        if ($v -lt $n) { $up[$v] = $vis[$v].Up; $dn[$v] = $vis[$v].Down } else { $up[$v] = $P.DummyHalf; $dn[$v] = $P.DummyHalf }
    }
    $extent = [double[]]::new($nLayers)
    $content = 0.0
    for ($l = 0; $l -lt $nLayers; $l++) {
        $ids = $order[$l]
        $ext = 0.0
        for ($i = 0; $i -lt $ids.Count; $i++) {
            $ext += $up[$ids[$i]] + $dn[$ids[$i]]
            if ($i -gt 0) { if ($isDummy[$ids[$i]] -or $isDummy[$ids[$i - 1]]) { $ext += $P.DummySep } else { $ext += $P.Sep } }
        }
        $extent[$l] = $ext
        if ($ext -gt $content) { $content = $ext }
    }
    $top = $P.PadY - $P.Slack; $bottom = $P.PadY + $content + $P.Slack
    $Y = [double[]]::new($vn)
    for ($l = 0; $l -lt $nLayers; $l++) {
        $ids = $order[$l].ToArray()
        $yy = $P.PadY + ($content - $extent[$l]) / 2.0
        for ($i = 0; $i -lt $ids.Count; $i++) {
            if ($i -gt 0) { if ($isDummy[$ids[$i]] -or $isDummy[$ids[$i - 1]]) { $yy += $P.DummySep } else { $yy += $P.Sep } }
            $yy += $up[$ids[$i]]
            $Y[$ids[$i]] = $yy
            $yy += $dn[$ids[$i]]
        }
    }
    # 車線の縦の位置 (呼び出し先の中心からのずれ): 相手の高さの順に上から積む (同じ相手の 2 本はエッジの順)
    $laneOff = [object[]]::new($vn)
    for ($v = 0; $v -lt $vn; $v++) { $laneOff[$v] = [double[]]::new($vPred[$v].Count) }
    $setLanes = {
        for ($i = 0; $i -lt $n; $i++) {
            $k = $vPred[$i].Count
            if ($k -le 1) { continue }
            $keys = [object[]]::new($k); $idx = [int[]]::new($k)
            for ($j = 0; $j -lt $k; $j++) { $keys[$j] = [System.Tuple[double, int]]::new($Y[$vPred[$i][$j]], $j); $idx[$j] = $j }
            [Array]::Sort($keys, $idx)
            $at = - $laneSpan[$i] / 2.0
            foreach ($j in $idx) { $h = $laneH[$i][$j]; $laneOff[$i][$j] = $at + $h / 2.0; $at += $h }
        }
    }
    $sweep = @{ Order = $order; Pred = $vPred; Succ = $vSucc; SuccLane = $vSuccLane; LaneOff = $laneOff; IsDummy = $isDummy; Up = $up; Down = $dn; P = $P; Top = $top; Bottom = $bottom; Y = $Y }
    Move-XRayMapVertices -Directions @(-1, 1, -1, 1, -1, 1) @sweep
    & $setLanes
    Move-XRayMapVertices -Directions @(-1, 1, 0) @sweep
    Set-XRayMapLongLines $chains $order $pos $vLayer $isDummy $up $dn $P $Y
    # 使わなかった上下の遊びを詰める (いちばん上のノードを上の余白に合わせる)
    $top = [double]::MaxValue; $bottom = 0.0
    for ($v = 0; $v -lt $vn; $v++) { if ($Y[$v] - $up[$v] -lt $top) { $top = $Y[$v] - $up[$v] } }
    for ($v = 0; $v -lt $vn; $v++) { $Y[$v] += $P.PadY - $top; if ($Y[$v] + $dn[$v] -gt $bottom) { $bottom = $Y[$v] + $dn[$v] } }
    & $setLanes

    # ---- 線の両端の高さ: 左端はノードの右側の接続点 (相手の車線の高さの順に上から並べる)、右端は車線の高さを円の縁に寄せた位置 (円柱は車線のまま水平に届く)
    $cn = $chains.Count
    $startOff = [double[]]::new($cn); $endOff = [double[]]::new($cn)
    for ($i = 0; $i -lt $n; $i++) {
        $k = $rightOf[$i].Count
        if ($k -gt 1 -and -not $useBus[$i]) {
            $keys = [object[]]::new($k); $arr = $rightOf[$i].ToArray()
            for ($j = 0; $j -lt $k; $j++) {
                $ch = $chains[$arr[$j]]; $w = $ch.Ids[1]
                $wy = $Y[$w]; if ($ch.Ids.Count -eq 2) { $wy += $laneOff[$w][$ch.Lane] }
                $keys[$j] = [System.Tuple[double, int]]::new($wy, $arr[$j])
            }
            [Array]::Sort($keys, $arr)
            $partners = [int[]]::new($k); $desired = [double[]]::new($k)
            for ($j = 0; $j -lt $k; $j++) { $partners[$j] = $chains[$arr[$j]].Ids[1]; $desired[$j] = $keys[$j].Item1 - $Y[$i] }
            # 円の縁に置く接続点は円の高さの 65 % の範囲、名前の右端の接続点は (広げた) 帯の内側に並べる。
            # 名前の右端では中央の近くに寄せる (帯の端まで広げると、すぐ上や下のノードから出る線と近づき、どのノードの線か見分けにくい)
            $maxHalf = 0.65 * $vis[$i].R
            if ($compact) {
                $maxHalf = [math]::Min($vis[$i].Up, $vis[$i].Down) - 2.0
                for ($j = 0; $j -lt $k; $j++) { $desired[$j] = [math]::Max(-0.4 * $maxHalf, [math]::Min(0.4 * $maxHalf, $desired[$j])) }
            }
            $offs = Get-XRayMapPortOffsets $partners $desired $P.PortStep $P.PairStep $maxHalf
            for ($j = 0; $j -lt $k; $j++) { $startOff[$arr[$j]] = $offs[$j] }
        }
        $far = 0.0
        foreach ($off in $laneOff[$i]) { if ([math]::Abs($off) -gt $far) { $far = [math]::Abs($off) } }
        if ($vis[$i].Shape -eq 'Circle' -and $far -gt 0.7 * $vis[$i].R) { $vis[$i].EndScale = 0.7 * $vis[$i].R / $far }
    }

    # ---- 列の間の区切り: 縦線の場所 (gBus) → 曲がる場所 (gCurve) → 数字の場所 (gLabel) → 矢印の先 (gEnd)
    $gBus = [int[]]::new($nLayers); $gDy = [double[]]::new($nLayers); $gLabel = [double[]]::new($nLayers); $gEnd = [double[]]::new($nLayers)
    # 縦線の番号 (列の間の左から)。[ノード * 2]: DB 以外、[ノード * 2 + 1]: DB への矢印。使わなければ -1
    $busSlot = [int[]]::new($n * 2)
    for ($i = 0; $i -lt $n; $i++) {
        $busSlot[$i * 2] = -1; $busSlot[$i * 2 + 1] = -1
        if (-not $useBus[$i]) { continue }
        $l = $vLayer[$i]
        foreach ($toDb in 0, 1) {
            foreach ($ci in $rightOf[$i]) { if ([int]$nodes[$chains[$ci].Edge.To].IsDb -eq $toDb) { $busSlot[$i * 2 + $toDb] = $gBus[$l]; $gBus[$l]++; break } }
        }
    }
    for ($ci = 0; $ci -lt $cn; $ci++) {
        $ch = $chains[$ci]; $ids = $ch.Ids; $lastAt = $ids.Count - 1
        $y0 = $Y[$ids[0]] + $startOff[$ci]
        for ($s = 0; $s -lt $lastAt; $s++) {
            $l = $vLayer[$ids[$s]]; $w = $ids[$s + 1]
            $y1 = $Y[$w]; if ($s -eq $lastAt - 1) { $y1 += $laneOff[$w][$ch.Lane] }
            if ($s -gt 0 -or -not $useBus[$ids[0]]) { $dist = [math]::Abs($y1 - $y0); if ($dist -gt $gDy[$l]) { $gDy[$l] = $dist } }
            $y0 = $y1
        }
        $b = $ids[$lastAt]; $l = $vLayer[$b] - 1
        $off = $laneOff[$b][$ch.Lane]
        $endOff[$ci] = $off * $vis[$b].EndScale
        $need = 20.0; if ([math]::Abs($off - $endOff[$ci]) -gt 0.5) { $need = $P.EndW }
        if ($need -gt $gEnd[$l]) { $gEnd[$l] = $need }
        if ($null -ne $ch.Label -and $ch.Label.Width -gt $gLabel[$l]) { $gLabel[$l] = $ch.Label.Width }
    }

    # ---- 横の位置: 列の幅 (名前の幅) と列の間
    $colW = [double[]]::new($nLayers)
    for ($v = 0; $v -lt $vn; $v++) {
        $w = $P.DummyW; if ($v -lt $n) { $w = $vis[$v].ColW }
        if ($w -gt $colW[$vLayer[$v]]) { $colW[$vLayer[$v]] = $w }
    }
    $colLeft = [double[]]::new($nLayers); $colRight = [double[]]::new($nLayers)
    $gapCurve0 = [double[]]::new($nLayers); $gapCurve1 = [double[]]::new($nLayers); $gapLabel1 = [double[]]::new($nLayers)
    $xx = $P.PadX
    for ($l = 0; $l -lt $nLayers; $l++) {
        $colLeft[$l] = $xx; $xx += $colW[$l]; $colRight[$l] = $xx
        if ($l -eq $nLayers - 1) { break }
        if ($gBus[$l] -gt 0) { $xx += 10.0 + 9.0 * $gBus[$l] }
        $gapCurve0[$l] = $xx
        # 上下に大きく動く線ほど、曲がる場所を広く取る (急な傾きで線が詰まって見えないように)
        if ($gDy[$l] -gt 1.0) { $xx += [math]::Min(140.0, [math]::Max($P.CurveW, 34.0 + 0.24 * $gDy[$l])) } else { $xx += 36.0 }
        $gapCurve1[$l] = $xx
        if ($gLabel[$l] -gt 0) { $xx += $gLabel[$l] + 10.0 }
        $gapLabel1[$l] = $xx
        $xx += $gEnd[$l]
    }
    $width = $xx + $P.PadX
    $height = $bottom + $P.PadY
    $traceStart = $g.TraceStart
    for ($i = 0; $i -lt $n; $i++) {
        $vs = $vis[$i]; $l = $vLayer[$i]
        $vx = ($colLeft[$l] + $colRight[$l]) / 2.0; if ($compact) { $vx = $colLeft[$l] + $vs.R }
        $vy = $Y[$i]
        $vs.X = $vx; $vs.Y = $vy
        if ($compact) { $vs.LabelX = $vx + $vs.R + $P.LabelGap; $vs.LabelY = $vy - $vs.LabelH / 2.0; $vs.StripX = $vs.LabelX + 1.0; $vs.StripY = $vs.LabelY + $vs.TextH + 1.0 }
        else { $vs.LabelX = $vx - $vs.LabelW / 2.0; $vs.LabelY = $vy + $vs.HalfH + $P.LabelGap; $vs.StripX = $vx - $P.StripW / 2.0; $vs.StripY = $vs.LabelY + $vs.TextH + 2.0 }
        if ($null -ne $vs.Tag) { $vs.Tag.X = $vx - $vs.Tag.Width / 2.0; $vs.Tag.Y = $vy - $vs.HalfH - 3.0 - $vs.Tag.Height }
        $nodes[$i].X = $vx; $nodes[$i].Y = $vy; $nodes[$i].Position = $pos[$i]
        if (-not $vs.Strip) { continue }
        # 時間の帯: サービスは「処理していた時間 (濃い色)」と「呼び出し先の応答待ち (薄い色)」、DB は呼び出し元の役割ごとの色、それ以外は灰色
        $node = $vs.Node; $stripW = $P.StripW
        $parts = [System.Collections.Generic.List[object]]::new()
        if ($node.Kind -eq 'Service') {
            $parts.Add([pscustomobject]@{ Tone = 'Wait'; Role = $node.Role; Runs = (Get-XRayMapStripRuns $node.Spans $traceStart $g.TotalMs $stripW) })
            if ($node.OwnSpans.Count -gt 0) { $parts.Add([pscustomobject]@{ Tone = 'Fill'; Role = $node.Role; Runs = (Get-XRayMapStripRuns $node.OwnSpans $traceStart $g.TotalMs $stripW) }) }
        } elseif ($node.IsDb) {
            foreach ($rd in $script:XRayRoleDefs) {
                $mine = [System.Collections.Generic.List[object]]::new()
                foreach ($sp in $node.Spans) { if ($null -ne $sp[2] -and $sp[2].Access -eq $rd.Key) { $mine.Add($sp) } }
                if ($mine.Count -gt 0) { $parts.Add([pscustomobject]@{ Tone = 'Fill'; Role = $rd.Key; Runs = (Get-XRayMapStripRuns $mine $traceStart $g.TotalMs $stripW) }) }
            }
        } else { $parts.Add([pscustomobject]@{ Tone = 'Fill'; Role = ''; Runs = (Get-XRayMapStripRuns $node.Spans $traceStart $g.TotalMs $stripW) }) }
        $vs.StripParts = $parts.ToArray()
    }

    # ---- 分岐の縦線 (呼び出し元の名前の右端から水平に出て、宛先の高さの範囲を縦に結ぶ)
    $busX = [double[]]::new($n * 2); $busY = [double[]]::new($n * 2)
    for ($i = 0; $i -lt $n; $i++) {
        if (-not $useBus[$i]) { continue }
        # 縦線が 2 本あるときは、名前の右端から出る線も上下に離す
        $apart = 0.0; if ($busSlot[$i * 2] -ge 0 -and $busSlot[$i * 2 + 1] -ge 0) { $apart = 3.5 }
        foreach ($toDb in 0, 1) { $busX[$i * 2 + $toDb] = $colRight[$vLayer[$i]] + 10.0 + 9.0 * $busSlot[$i * 2 + $toDb]; $busY[$i * 2 + $toDb] = $Y[$i] + $apart * (2 * $toDb - 1) }
        if ($busSlot[$i * 2] -lt 0) { continue }   # DB への矢印だけ: 縦線は矢印の側で描く
        $cx = $busX[$i * 2]; $cy = $busY[$i * 2]
        $y0 = $cy; $y1 = $cy
        foreach ($ci in $rightOf[$i]) {
            $ch = $chains[$ci]; $w = $ch.Ids[1]
            if ($nodes[$ch.Edge.To].IsDb) { continue }
            $wy = $Y[$w]; if ($ch.Ids.Count -eq 2) { $wy += $laneOff[$w][$ch.Lane] }
            if ($wy -lt $y0) { $y0 = $wy }
            if ($wy -gt $y1) { $y1 = $wy }
        }
        $layout.Branches.Add([pscustomobject]@{
            From = $nodes[$i]
            Commands = @(@('M', ($vis[$i].LabelX + $vis[$i].LabelW + 2.0), $cy), @('L', $cx, $cy), @('M', $cx, $y0), @('L', $cx, $y1))
        })
    }

    # ---- 線の経路: 列の中と数字の場所は水平に進み、曲がる場所だけで上下に動く (3 次ベジェ曲線。両端は水平)。
    # 高さの差が 3 px 未満なら曲げずにまっすぐ進み、呼び出し先の縁に少しずれて届かせる (車線と通過点の間隔はそれより広いので、隣の線や数字とは重ならない)。
    # 区間は @('L', x0, y0, x1, y1) / @('C', x0, y0, 制御点 1, 制御点 2, x1, y1)
    for ($ci = 0; $ci -lt $cn; $ci++) {
        $ch = $chains[$ci]; $ids = $ch.Ids; $lastAt = $ids.Count - 1
        $e = $ch.Edge
        $a = $ids[0]; $b = $ids[$lastAt]
        $segs = [System.Collections.Generic.List[object]]::new()
        $va = $vis[$a]
        $cy = $Y[$a] + $startOff[$ci]
        if ($useBus[$a]) {
            # 分岐の縦線から水平に出る。DB への矢印は、呼び出し元からたどれるよう縦線も含めて役割の色で描く
            $w = $ids[1]
            $wy = $Y[$w]; if ($lastAt -eq 1) { $wy += $laneOff[$w][$ch.Lane] }
            $cx = $busX[$a * 2]
            if ($nodes[$b].IsDb) {
                $cx = $busX[$a * 2 + 1]; $cy = $busY[$a * 2 + 1]
                $segs.Add(@('L', ($va.LabelX + $va.LabelW + 2.0), $cy, $cx, $cy))
                if ([math]::Abs($wy - $cy) -gt 0.01) { $segs.Add(@('L', $cx, $cy, $cx, $wy)) }
            }
            $cy = $wy
        } elseif ($compact) { $cx = $va.LabelX + $va.LabelW + 2.0 }
        else { $cx = $va.X + [math]::Sqrt([math]::Max(0.0, $va.R * $va.R - $startOff[$ci] * $startOff[$ci])) + 1.5 }
        for ($s = 0; $s -lt $lastAt; $s++) {
            $l = $vLayer[$ids[$s]]; $w = $ids[$s + 1]
            $wy = $Y[$w]; if ($s -eq $lastAt - 1) { $wy += $laneOff[$w][$ch.Lane] }
            if ([math]::Abs($wy - $cy) -ge 3.0) {
                $x0 = $gapCurve0[$l]; $x1 = $gapCurve1[$l]; $mid = ($x1 - $x0) / 2.0
                if ($x0 - $cx -gt 0.01) { $segs.Add(@('L', $cx, $cy, $x0, $cy)) } else { $x0 = $cx }
                $segs.Add(@('C', $x0, $cy, ($x0 + $mid), $cy, ($x1 - $mid), $wy, $x1, $wy))
                $cx = $x1; $cy = $wy
            }
        }
        $vb = $vis[$b]; $l = $vLayer[$b] - 1
        $laneY = $cy   # 数字を置く高さ (呼び出し先の車線)
        $ey = $Y[$b] + $endOff[$ci]
        if ($vb.Shape -eq 'Cylinder' -or [math]::Abs($ey - $cy) -lt 3.0) { $ey = $cy }
        if ($vb.Shape -eq 'Cylinder') { $ex = $vb.X - $vb.R - 1.5 }
        else { $ex = $vb.X - [math]::Sqrt([math]::Max(0.0, $vb.R * $vb.R - ($ey - $Y[$b]) * ($ey - $Y[$b]))) - 1.5 }
        if ($ey -ne $cy) {
            # 車線から円の縁へ寄せる (数字の右から列の左端まで。列の中では名前に触れない高さを水平に進む)
            $x0 = $gapLabel1[$l]; $x1 = [math]::Min($ex, $colLeft[$l + 1]); $mid = ($x1 - $x0) / 2.0
            if ($x0 - $cx -gt 0.01) { $segs.Add(@('L', $cx, $cy, $x0, $cy)) }
            $segs.Add(@('C', $x0, $cy, ($x0 + $mid), $cy, ($x1 - $mid), $ey, $x1, $ey))
            $cx = $x1; $cy = $ey
        }
        if ($ex - $cx -gt 0.01) { $segs.Add(@('L', $cx, $cy, $ex, $cy)) }
        $cmds = [System.Collections.Generic.List[object]]::new()
        if ($ch.Reversed) {
            # 戻りエッジ: 層の順に組んだ経路を逆にたどる (矢じりを本来の呼び出し先に付ける)
            $sg = $segs[$segs.Count - 1]
            $cmds.Add(@('M', $sg[$sg.Count - 2], $sg[$sg.Count - 1]))
            for ($j = $segs.Count - 1; $j -ge 0; $j--) {
                $sg = $segs[$j]
                if ($sg[0] -eq 'L') { $cmds.Add(@('L', $sg[1], $sg[2])) } else { $cmds.Add(@('C', $sg[5], $sg[6], $sg[3], $sg[4], $sg[1], $sg[2])) }
            }
        } else {
            $cmds.Add(@('M', $segs[0][1], $segs[0][2]))
            foreach ($sg in $segs) { if ($sg[0] -eq 'L') { $cmds.Add(@('L', $sg[3], $sg[4])) } else { $cmds.Add(@('C', $sg[3], $sg[4], $sg[5], $sg[6], $sg[7], $sg[8])) } }
        }
        $layout.Paths.Add([pscustomobject]@{ Edge = $e; From = $nodes[$e.From]; To = $nodes[$e.To]; Commands = $cmds; Status = $e.Status; Reversed = $ch.Reversed })

        # 数字: 車線の上、数字の場所の右端にそろえて置く
        $label = $ch.Label
        if ($null -eq $label) { continue }
        $layout.EdgeLabels.Add([pscustomobject]@{
            X = $gapLabel1[$l] - 4.0 - $label.Width; Y = $laneY - $label.Height / 2.0; Width = $label.Width; Height = $label.Height
            Title = $label.Title; Text = $label.Text; Status = $label.Status; Size = $label.Size; Access = $e.Access; StatusOf = $e.Status; To = $e.To
            Description = ('{0} → {1}' -f $nodes[$e.From].Name, $nodes[$e.To].Name)
        })
    }
    # 同じ DB への数字の枠は幅をそろえる (縦に並ぶ枠の左右の端が一直線になる)
    $widest = @{}
    foreach ($lb in $layout.EdgeLabels) { if ($lb.Title -and $lb.Width -gt [double]$widest[$lb.To]) { $widest[$lb.To] = $lb.Width } }
    foreach ($lb in $layout.EdgeLabels) { if ($lb.Title) { $lb.X -= $widest[$lb.To] - $lb.Width; $lb.Width = $widest[$lb.To] } }

    $layout.Width = [math]::Ceiling([math]::Max(200.0, $width))
    $layout.Height = [math]::Ceiling($height)
    $layout.Nodes = $vis
    return $layout
}

# ---------------------------------------------------------------- 描画
function Get-XRayMapStatusColor {
    # 枠・矢印・文字の状態の色 (状態の定義 XRayStatusDefs の Map。無ければセルの塗りと同じ色。知らない状態は OK の色)
    param([string]$Status, $Theme)
    $sd = Get-XRayStatusDef $Status
    if ($null -eq $sd) { return $Theme.MapOk }
    if ($sd.Map) { return $Theme[$sd.Map] }
    return $Theme.StatusFill[$sd.Key]
}

function Get-XRayMapRunColor {
    param([string]$Role, [string]$Status, $Theme)
    if ($Role -eq 'Ink') { return $Theme.Ink }
    if ($Role -eq 'Status') {
        if ($Status -eq 'OK' -or $Status -eq 'Pending') { return $Theme.Sub }
        return (Get-XRayMapStatusColor $Status $Theme)
    }
    if ($Theme.RoleFill.ContainsKey($Role)) { return $Theme.RoleFill[$Role] }
    return $Theme.Sub
}

function ConvertTo-XRayMapParagraphs {
    # 図の文字の行 (並びの配列) を Add-XlsxShape の Paragraphs にする
    param($Lines, [string]$Status, $Theme)
    $ink = $Theme.Ink; $sub = $Theme.Sub
    $paras = @(foreach ($ln in $Lines) {
            $runs = @(foreach ($r in $ln) {
                    if ($r.Role -eq 'Ink') { $color = $ink } elseif ($r.Role -eq 'Sub') { $color = $sub } else { $color = Get-XRayMapRunColor $r.Role $Status $Theme }
                    @{ Text = $r.Text; Size = $r.Size; Bold = $r.Bold; Color = $color }
                })
            @{ Runs = $runs }
        })
    return , $paras
}

function Get-XRayMapNodeDescription {
    # 円・名前の代替テキスト (図では省く値も含めて書く)
    param($Node)
    if ($Node.Kind -eq 'Client') { return 'Client (トレースの入口への呼び出し元)' }
    if ($Node.Kind -eq 'Unknown') { return '呼び出し元の記録なし (親のセグメントが Raw data に無い呼び出し)' }
    $d = $Node.Name
    if ($Node.Type) { $d = '{0} ({1})' -f $Node.Name, $Node.Type }
    if ($Node.Role) { $d += ' [' + $script:XRayRoleByKey[$Node.Role].Label + ']' }
    $d += ' — ' + (Get-XRayMapStatsText $Node)
    if ($Node.Count -gt 1 -and $null -ne $Node.MaxMs) { $d += '、最大 ' + (Format-XRayMapMs $Node.MaxMs) }
    $own = Get-XRayMapOwnText $Node
    if ($own) { $d += ' · ' + $own }
    $st = Get-XRayMapStatusText $Node
    if ($st) { $d += ' · ' + $st }
    return $d
}

function Get-XRayMapStatusParts {
    # 状態ごとの回数 (塗り分けの順は状態の定義 XRayStatusDefs の順)。戻り値: @(回数, 状態) の並び (0 回の状態は含めない)
    param($Node)
    $counts = @{ 'Error' = $Node.Errors; 'Throttle' = $Node.Throttles; 'Fault' = $Node.Faults; 'Pending' = $Node.Pendings }
    $counts['OK'] = [math]::Max(0, $Node.Count - $Node.Faults - $Node.Errors - $Node.Throttles - $Node.Pendings)
    $parts = [System.Collections.Generic.List[object]]::new()
    foreach ($sd in (Get-XRayStatusDefs)) { if ($counts[$sd.Key] -gt 0) { $parts.Add(@($counts[$sd.Key], $sd.Key)) } }
    if ($parts.Count -eq 0) { $parts.Add(@(1, 'OK')) }
    return , $parts
}

function Add-XRayMapRing {
    # ノードの円。枠は状態の内訳 (OK・Error・Throttle・Fault・処理中) の割合で塗り分ける (1 種類だけなら太い枠の円)
    param($Target, $Visual, $Theme)
    $T = $Theme
    $g = $Visual.Node
    $R = $Visual.R; $w = $Visual.Ring
    $cx = $Visual.X; $cy = $Visual.Y
    $desc = $Visual.Description
    $paras = @()
    if ($Visual.Inner.Count -gt 0) {
        $list = [System.Collections.Generic.List[object]]::new()
        foreach ($innerRun in $Visual.Inner) { $list.Add(@($innerRun)) }
        $paras = ConvertTo-XRayMapParagraphs $list.ToArray() $g.Status $T
    }
    $name = 'Node {0}' -f $g.Index
    if ($g.Kind -eq 'Client' -or $g.Kind -eq 'Unknown') {
        if ($g.Kind -eq 'Client') { $name = 'Node Client' }
        Add-XlsxShape -Sheet $Target -X ($cx - $R) -Y ($cy - $R) -Width (2 * $R) -Height (2 * $R) -Geometry 'ellipse' -FillColor $T.LabelFill -LineColor $T.Faint -LineWidth 1.25 -LineDash:($g.Kind -eq 'Unknown') -Paragraphs $paras -FontName $T.Font -Name $name -Description $desc
        return
    }
    $fill = $T.White
    if ($g.Kind -eq 'Inferred') { $fill = $T.MapInferred } elseif ($g.Role) { $fill = $T.RoleTint[$g.Role] }
    $parts = Get-XRayMapStatusParts $g
    if ($parts.Count -eq 1) {
        $st = $parts[0][1]
        $gr = $R - $w / 2.0
        $sdef = Get-XRayStatusDef $st
        $dash = $null -ne $sdef -and $sdef.Dash
        Add-XlsxShape -Sheet $Target -X ($cx - $gr) -Y ($cy - $gr) -Width (2 * $gr) -Height (2 * $gr) -Geometry 'ellipse' -FillColor $fill -LineColor (Get-XRayMapStatusColor $st $T) -LineWidth ($w * 0.75) -LineDash:$dash -Paragraphs $paras -FontName $T.Font -Name $name -Description $desc
        return
    }
    # 内側の円 (文字) を先に描き、その上に枠の円弧を重ねる。内側の円は円弧の下に少し潜らせて隙間を作らない
    $ir = $R - $w + 0.75
    Add-XlsxShape -Sheet $Target -X ($cx - $ir) -Y ($cy - $ir) -Width (2 * $ir) -Height (2 * $ir) -Geometry 'ellipse' -FillColor $fill -Paragraphs $paras -FontName $T.Font -Name $name -Description $desc
    $total = 0.0
    foreach ($pc in $parts) { $total += $pc[0] }
    $cum = 0.0
    $thick = [long][math]::Round($w / (2 * $R) * 100000)
    foreach ($pc in $parts) {
        # 12 時の方向から時計回り (DrawingML の角度は 3 時の方向が 0、時計回り、1/60000 度)
        $a1 = [long][math]::Round(((270.0 + 360.0 * $cum / $total) % 360.0) * 60000)
        $cum += $pc[0]
        $a2 = [long][math]::Round(((270.0 + 360.0 * $cum / $total) % 360.0) * 60000)
        if ($a1 -eq $a2) { continue }
        Add-XlsxShape -Sheet $Target -X ($cx - $R) -Y ($cy - $R) -Width (2 * $R) -Height (2 * $R) -Geometry 'blockArc' -FillColor (Get-XRayMapStatusColor $pc[1] $T) -Adjust @{ adj1 = $a1; adj2 = $a2; adj3 = $thick } -Name ('{0} {1}' -f $name, $pc[1]) -Description ('{0}: {1} / {2}' -f $pc[1], $pc[0], $g.Count)
    }
}

function Get-XRayMapCylinderCommands {
    # 円柱の輪郭 (閉じた形)。X, Y: 中心。上下の丸みは楕円の弧 (3 次ベジェ曲線で近似)、Cap: 弧の高さ
    param([double]$X, [double]$Y, [double]$HalfW, [double]$HalfH, [double]$Cap)
    $kx = 0.5523 * $HalfW; $ky = 0.5523 * $Cap
    $left = $X - $HalfW; $right = $X + $HalfW; $top = $Y - $HalfH; $bottom = $Y + $HalfH
    return @(
        @('M', $left, ($top + $Cap)),
        @('C', $left, ($top + $Cap - $ky), ($X - $kx), $top, $X, $top), @('C', ($X + $kx), $top, $right, ($top + $Cap - $ky), $right, ($top + $Cap)),
        @('L', $right, ($bottom - $Cap)),
        @('C', $right, ($bottom - $Cap + $ky), ($X + $kx), $bottom, $X, $bottom), @('C', ($X - $kx), $bottom, $left, ($bottom - $Cap + $ky), $left, ($bottom - $Cap)),
        @('Z')
    )
}

function Get-XRayMapCylinderOutline {
    # 円柱の輪郭を、上の中央から時計回りに割合 Shares (合計 1) で分けた線の並び (状態の内訳の塗り分け用)。弧は折れ線で近似する
    param([double]$X, [double]$Y, [double]$HalfW, [double]$HalfH, [double]$Cap, [double[]]$Shares)
    $px = [System.Collections.Generic.List[double]]::new(); $py = [System.Collections.Generic.List[double]]::new()
    $top = $Y - $HalfH + $Cap; $bottom = $Y + $HalfH - $Cap
    foreach ($q in @(@(90, 0, $top), @(0, -90, $bottom), @(-90, -180, $bottom), @(-180, -270, $top))) {
        for ($i = 0; $i -le 8; $i++) {
            $rad = ($q[0] + ($q[1] - $q[0]) * $i / 8.0) * [math]::PI / 180.0
            $px.Add($X + $HalfW * [math]::Cos($rad)); $py.Add($q[2] - $Cap * [math]::Sin($rad))
        }
    }
    $len = [double[]]::new($px.Count)
    for ($i = 1; $i -lt $px.Count; $i++) { $len[$i] = $len[$i - 1] + [math]::Sqrt([math]::Pow($px[$i] - $px[$i - 1], 2) + [math]::Pow($py[$i] - $py[$i - 1], 2)) }
    $whole = $len[$px.Count - 1]
    $out = [System.Collections.Generic.List[object]]::new()
    $from = 0.0; $i = 1; $sx = $px[0]; $sy = $py[0]
    foreach ($share in $Shares) {
        $to = [math]::Min($whole, $from + $share * $whole)
        $cmds = [System.Collections.Generic.List[object]]::new()
        $cmds.Add(@('M', $sx, $sy))
        while ($i -lt $px.Count -and $len[$i] -le $to) { if ($len[$i] -gt $from) { $cmds.Add(@('L', $px[$i], $py[$i])) }; $i++ }
        if ($i -lt $px.Count) {
            $rate = 0.0; if ($len[$i] -gt $len[$i - 1]) { $rate = ($to - $len[$i - 1]) / ($len[$i] - $len[$i - 1]) }
            $sx = $px[$i - 1] + ($px[$i] - $px[$i - 1]) * $rate; $sy = $py[$i - 1] + ($py[$i] - $py[$i - 1]) * $rate
            $cmds.Add(@('L', $sx, $sy))
        }
        if ($cmds.Count -gt 1) { $out.Add($cmds) } else { $out.Add($null) }
        $from = $to
    }
    return , $out
}

function Add-XRayMapCylinder {
    # DB の円柱。輪郭は円の枠と同じく状態の内訳で塗り分ける
    param($Target, $Visual, $Theme)
    $T = $Theme
    $g = $Visual.Node
    $line = [math]::Max(2.0, $Visual.Ring - 1.0)
    $halfW = $Visual.R - $line / 2.0; $halfH = $Visual.HalfH - $line / 2.0; $cap = $Visual.Cap
    $cx = $Visual.X; $cy = $Visual.Y
    $name = 'Node {0}' -f $g.Index
    $parts = Get-XRayMapStatusParts $g
    $body = Get-XRayMapCylinderCommands $cx $cy $halfW $halfH $cap
    $rimColor = $T.MapEdge
    if ($parts.Count -eq 1) {
        $sdef = Get-XRayStatusDef $parts[0][1]
        $rimColor = Get-XRayMapStatusColor $parts[0][1] $T
        Add-XlsxPath -Sheet $Target -Commands $body -FillColor $T.MapInferred -LineColor $rimColor -LineWidth ($line * 0.75) -LineDash:($null -ne $sdef -and $sdef.Dash) -NoArrow -Name $name -Description $Visual.Description
    } else {
        Add-XlsxPath -Sheet $Target -Commands $body -FillColor $T.MapInferred -LineColor $null -NoArrow -Name $name -Description $Visual.Description
        $total = 0.0
        foreach ($pc in $parts) { $total += $pc[0] }
        $shares = [double[]]@(foreach ($pc in $parts) { $pc[0] / $total })
        $pieces = Get-XRayMapCylinderOutline $cx $cy $halfW $halfH $cap $shares
        for ($i = 0; $i -lt $pieces.Count; $i++) {
            if ($null -eq $pieces[$i]) { continue }
            Add-XlsxPath -Sheet $Target -Commands $pieces[$i] -LineColor (Get-XRayMapStatusColor $parts[$i][1] $T) -LineWidth ($line * 0.75) -NoArrow -Name ('{0} {1}' -f $name, $parts[$i][1]) -Description ('{0}: {1} / {2}' -f $parts[$i][1], $parts[$i][0], $g.Count)
        }
    }
    # 上の面の手前の縁
    $kx = 0.5523 * $halfW; $ky = 0.5523 * $cap; $rimY = $cy - $halfH + $cap
    Add-XlsxPath -Sheet $Target -LineColor $rimColor -LineWidth 1.0 -NoArrow -Name ($name + ' rim') -Commands @(
        @('M', ($cx - $halfW), $rimY), @('C', ($cx - $halfW), ($rimY + $ky), ($cx - $kx), ($rimY + $cap), $cx, ($rimY + $cap)), @('C', ($cx + $kx), ($rimY + $cap), ($cx + $halfW), ($rimY + $ky), ($cx + $halfW), $rimY)
    )
    if ($Visual.Inner.Count -eq 0) { return }
    $list = [System.Collections.Generic.List[object]]::new()
    foreach ($innerRun in $Visual.Inner) { $list.Add(@($innerRun)) }
    $textTop = $rimY + $cap
    Add-XlsxShape -Sheet $Target -X ($cx - $halfW) -Y $textTop -Width (2 * $halfW) -Height ($cy + $halfH - 1.0 - $textTop) -Geometry 'rect' -Paragraphs (ConvertTo-XRayMapParagraphs $list.ToArray() $g.Status $T) -FontName $T.Font -Name ($name + ' text')
}

function Get-XRayMapToneColor {
    # 時間の帯の色。Tone: Fill (処理していた時間) / Wait (呼び出し先の応答待ち)。役割が無ければ灰色
    param([string]$Tone, [string]$Role, $Theme)
    if ($Tone -eq 'Wait') { if ($Role) { return $Theme.RoleWait[$Role] } return $Theme.Rule }
    if ($Role) { return $Theme.RoleFill[$Role] }
    return $Theme.MapBusy
}

function Add-XRayMapStrips {
    # すべてのノードの時間の帯を、色ごとに 1 つの図形 (塗りつぶした四角の集まり) にして描く (ノードが何百あっても図形は数個で済む)
    param($Target, $Layout, $Theme)
    $height = $Layout.Params.StripH; $width = $Layout.Params.StripW
    $track = [System.Collections.Generic.List[double]]::new()
    $byTone = [ordered]@{}   # 'Wait|Front' など → 四角 (左, 上, 右, 下) の並び。応答待ち (薄い色) を先に、処理中 (濃い色) を後に描く
    foreach ($tone in 'Wait', 'Fill') {
        foreach ($vs in $Layout.Nodes) {
            if (-not $vs.Strip) { continue }
            $left = $vs.StripX; $top = $vs.StripY; $bottom = $top + $height
            if ($tone -eq 'Wait') { $track.AddRange([double[]]@($left, $top, ($left + $width), $bottom)) }
            foreach ($part in $vs.StripParts) {
                $runs = $part.Runs
                if ($part.Tone -ne $tone -or $runs.Count -eq 0) { continue }
                $key = $tone + '|' + $part.Role
                if ($null -eq $byTone[$key]) { $byTone[$key] = [System.Collections.Generic.List[double]]::new() }
                $byTone[$key].AddRange([double[]]@(for ($i = 0; $i -lt $runs.Count; $i += 2) { $left + $runs[$i]; $top; $left + $runs[$i + 1]; $bottom }))
            }
        }
    }
    if ($track.Count -eq 0) { return }
    Add-XlsxBars -Sheet $Target -Rects $track.ToArray() -FillColor $Theme.MapTrack -Name 'Time track' -Description '時間の帯の地 (トレースの開始〜終了)'
    foreach ($key in $byTone.get_Keys()) {
        $tone, $role = $key -split '\|'
        $desc = '処理していた時間'; if ($tone -eq 'Wait') { $desc = '呼び出し先の応答を待っていた時間' }
        Add-XlsxBars -Sheet $Target -Rects $byTone[$key].ToArray() -FillColor (Get-XRayMapToneColor $tone $role $Theme) -Name ('Time ' + ($tone + ' ' + $role).Trim()) -Description $desc
    }
}

function Add-XRayTraceMapShapes {
    # 配置済みの図を図形として描く。Target: シート、または Add-XlsxShapeGroup のグループ (座標はその左上から)
    param($Target, $Layout, $Theme)
    $T = $Theme
    $canvas = $T.MapCanvas
    $compact = $Layout.Style -eq 'Compact'
    # 線 (円・名前の下に描く)。DB への矢印は呼び出し元の役割の色で太く、他の線より上に描く (異常は矢印の数字と円柱の枠で示す)
    foreach ($branch in $Layout.Branches) {
        Add-XlsxPath -Sheet $Target -Commands $branch.Commands -LineColor $T.MapEdge -LineWidth 1.5 -NoArrow -Name ('Branch {0}' -f $branch.From.Index) -Description ($branch.From.Name + ' からの分岐')
    }
    foreach ($toDb in $false, $true) {
        foreach ($pth in $Layout.Paths) {
            if (($pth.Edge.Access -ne '') -ne $toDb) { continue }
            $color = $T.MapEdge; $width = 1.5; $dash = $false
            if ($toDb) { $rd = $script:XRayRoleByKey[$pth.Edge.Access]; $color = $T.RoleFill[$rd.Key]; $width = 2.25; $dash = $rd.Dash }
            elseif ($pth.Status -ne 'OK' -and $pth.Status -ne 'Pending') { $color = Get-XRayMapStatusColor $pth.Status $T }
            $desc = '{0} → {1}: {2}' -f $pth.From.Name, $pth.To.Name, (Get-XRayMapStatsText $pth.Edge -AlwaysCount)
            if ($pth.Edge.Count -gt 1 -and $null -ne $pth.Edge.MaxMs) { $desc += '、最大 ' + (Format-XRayMapMs $pth.Edge.MaxMs) }
            $st = Get-XRayMapStatusText $pth.Edge
            if ($st) { $desc += ' · ' + $st }
            Add-XlsxPath -Sheet $Target -Commands $pth.Commands -LineColor $color -LineWidth $width -LineDash:$dash -Name ('Edge {0}-{1}' -f $pth.Edge.From, $pth.Edge.To) -Description $desc
        }
    }
    # 名前と円・円柱、役割の札
    foreach ($vs in $Layout.Nodes) {
        $g = $vs.Node
        if ($vs.Lines.Count -gt 0) {
            $halign = 'ctr'; if ($compact) { $halign = 'l' }
            Add-XlsxShape -Sheet $Target -X $vs.LabelX -Y $vs.LabelY -Width $vs.LabelW -Height $vs.TextH -Geometry 'rect' -FillColor $canvas -Paragraphs (ConvertTo-XRayMapParagraphs $vs.Lines $g.Status $T) -HAlign $halign -VAnchor 't' -FontName $T.Font -Name ('Label {0}' -f $g.Index) -Description $vs.Description
        }
        if ($vs.Shape -eq 'Cylinder') { Add-XRayMapCylinder -Target $Target -Visual $vs -Theme $T } else { Add-XRayMapRing -Target $Target -Visual $vs -Theme $T }
        if ($null -ne $vs.Tag) {
            Add-XlsxShape -Sheet $Target -X $vs.Tag.X -Y $vs.Tag.Y -Width $vs.Tag.Width -Height $vs.Tag.Height -Geometry 'roundRect' -Adjust @{ adj = 50000 } -FillColor $T.RoleFill[$vs.Tag.Role] -Paragraphs @(@{ Text = $vs.Tag.Text; Size = 7.0; Bold = $true; Color = $T.White }) -FontName $T.Font -Name ('Role {0}' -f $g.Index) -Description ('役割: ' + $vs.Tag.Text)
        }
    }
    Add-XRayMapStrips -Target $Target -Layout $Layout -Theme $T
    # 矢印の数字 (線の上に重ねる)。DB への呼び出しは役割の色の枠で囲み、1 行目に「呼び出し元 → DB」を書く
    foreach ($lb in $Layout.EdgeLabels) {
        $runs = [System.Collections.Generic.List[object]]::new()
        $runs.Add(@{ Text = $lb.Text; Size = $lb.Size; Color = $T.Ink })
        if ($lb.Status) { $runs.Add(@{ Text = (' · ' + $lb.Status); Size = $lb.Size; Bold = $true; Color = (Get-XRayMapRunColor 'Status' $lb.StatusOf $T) }) }
        if ($lb.Title) {
            $color = $T.RoleFill[$lb.Access]
            $paras = @(@{ Runs = @(@{ Text = $lb.Title; Size = $lb.Size; Bold = $true; Color = $color }) }, @{ Runs = $runs.ToArray() })
            Add-XlsxShape -Sheet $Target -X $lb.X -Y $lb.Y -Width $lb.Width -Height $lb.Height -Geometry 'roundRect' -Adjust @{ adj = 14000 } -FillColor $T.White -LineColor $color -LineWidth 1.25 -LineDash:($script:XRayRoleByKey[$lb.Access].Dash) -Paragraphs $paras -FontName $T.Font -Name 'DB call' -Description $lb.Description
        } else {
            Add-XlsxShape -Sheet $Target -X $lb.X -Y $lb.Y -Width $lb.Width -Height $lb.Height -Geometry 'rect' -FillColor $canvas -Paragraphs @(@{ Runs = $runs.ToArray() }) -FontName $T.Font -Name 'Edge label' -Description $lb.Description
        }
    }
}

function New-XRayMapTextItem {
    # 凡例・時間の表の文字枠 1 つ。幅は文字の幅 + 余白で、右端が MaxWidth を超える文は折り返して行を増やす (Extra: 1 行のときより高くなった分)
    param([double]$X, [double]$Y, [string]$Text, [double]$Size, [bool]$Bold, $Color, [string]$Name, [double]$MaxWidth, [double]$MinHeight = 13.0)
    $lines = Split-XRayMapText $Text $Size ($MaxWidth - $X) -Bold:$Bold
    $w = 0.0
    foreach ($ln in $lines) {
        $bw = Get-XRayMapTextBoxWidth (Measure-XRayMapText $ln $Size -Bold:$Bold)
        if ($bw -gt $w) { $w = $bw }
    }
    $lineHeight = [math]::Ceiling((Get-XRayMapLineHeight $Size))
    $MinHeight = [math]::Max($MinHeight, $lineHeight)
    $extra = ($lines.Count - 1) * $lineHeight
    return [pscustomobject]@{ Kind = 'Text'; X = $X; Y = $Y; Width = $w; Height = ($MinHeight + $extra); Extra = $extra; Lines = $lines; Spacing = 0.0; Size = $Size; Bold = $Bold; Color = $Color; Align = 'l'; Name = $Name }
}

function Get-XRayMapItemsSize {
    # 文字枠・見本の並びの大きさ (左上が 0,0)
    param($Items)
    $right = 0.0; $bottom = 0.0
    foreach ($it in $Items) {
        if ($it.X + $it.Width -gt $right) { $right = $it.X + $it.Width }
        if ($it.Y + $it.Height -gt $bottom) { $bottom = $it.Y + $it.Height }
    }
    return @([math]::Ceiling($right), [math]::Ceiling($bottom))
}

function Get-XRayTraceMapTimeLayout {
    # 「どこで時間がかかったか」: 自己時間を場所 (フロントの中・バックの中・DB への呼び出し元ごと・外部など) に分けた表。
    # 図の矢印の色の説明も兼ねる (行の左に、図と同じ色・線の見本を置く)。幅は MaxWidth に収め、余った幅をバーに使う。
    # 戻り値: @{ Width; Height; Items } / $null (時間を求められないトレース)
    param($Graph, $Theme, [double]$MaxWidth = 460.0)
    if ($Graph.TotalMs -le 0 -or $null -eq $Graph.Parts -or $Graph.Parts.Count -eq 0) { return $null }
    $T = $Theme
    $size = 7.5; $lineH = 20.0
    $items = [System.Collections.Generic.List[object]]::new()
    $title = New-XRayMapTextItem 0.0 2.0 ('どこで時間がかかったか (全体 {0})' -f (Format-XRayMapMs $Graph.TotalMs)) 8.5 $true $T.Ink 'Time title' $MaxWidth 16.0
    $items.Add($title)
    $y = $title.Y + $title.Height + 4.0

    # 列 (名前・回数・時間・割合)。列ごとに 1 つの文字枠にし、行の間隔を固定して見本・バーと高さをそろえる。残りの幅をバーに使う
    $cols = @(
        [pscustomobject]@{ Name = 'name';  Align = 'l'; Bold = $false; Color = $T.Ink; Lines = @(); Width = 0.0 }
        [pscustomobject]@{ Name = 'count'; Align = 'r'; Bold = $false; Color = $T.Sub; Lines = @(); Width = 0.0 }
        [pscustomobject]@{ Name = 'value'; Align = 'r'; Bold = $true;  Color = $T.Ink; Lines = @(); Width = 0.0 }
        [pscustomobject]@{ Name = 'rate';  Align = 'r'; Bold = $false; Color = $T.Sub; Lines = @(); Width = 0.0 }
    )
    $sum = 0.0; $missing = 0
    foreach ($part in $Graph.Parts) {
        $count = ''; if ($part.Count -gt 0) { $count = '{0} 回' -f $part.Count }
        $time = '算出不可'; $rate = ''
        if ($null -ne $part.Ms) {
            $time = Format-XRayMapMs $part.Ms
            $share = $part.Ms / $Graph.TotalMs * 100.0
            $rate = '{0:0}%' -f $share; if ($part.Ms -gt 0 -and $share -lt 1) { $rate = '1% 未満' }
            $sum += $part.Ms
        }
        $missing += $part.Missing
        $cells = @((Get-XRayMapPartLabel $Graph $part), $count, $time, $rate)
        for ($c = 0; $c -lt 4; $c++) {
            $col = $cols[$c]; $col.Lines += $cells[$c]
            $w = Measure-XRayMapText $cells[$c] $size -Bold:$col.Bold
            if ($w -gt $col.Width) { $col.Width = $w }
        }
    }
    $x = 26.0   # 見本 (円・矢印) の幅
    foreach ($col in $cols) {
        if ($col.Width -le 0) { continue }
        $w = [math]::Ceiling($col.Width * 1.06 + 4.0)
        $items.Add([pscustomobject]@{ Kind = 'Text'; X = $x; Y = $y; Width = $w; Height = ($lineH * $col.Lines.Count); Extra = 0.0; Lines = [string[]]$col.Lines; Spacing = ($lineH * 0.75); Size = $size; Bold = $col.Bold; Color = $col.Color; Align = $col.Align; Name = ('Time ' + $col.Name) })
        $x += $w + 8.0
    }
    $barW = [math]::Min(170.0, $MaxWidth - $x - 2.0)
    $scale = [math]::Max($sum, $Graph.TotalMs)
    foreach ($part in $Graph.Parts) {
        $mid = $y + $lineH / 2.0
        $color = $T.MapBusy; if ($part.Role) { $color = $T.RoleFill[$part.Role] }
        if ($part.Kind -eq 'Db') {
            $items.Add([pscustomobject]@{ Kind = 'Arrow'; X = 1.0; Y = ($mid - 4.0); Width = 19.0; Height = 8.0; Color = $color; Dash = $script:XRayRoleByKey[$part.Role].Dash; Name = ('Time key ' + $part.Key) })
        } else {
            $fill = $T.MapInferred; if ($part.Role) { $fill = $T.RoleTint[$part.Role] }
            $items.Add([pscustomobject]@{ Kind = 'Ring'; X = 5.0; Y = ($mid - 5.5); Width = 11.0; Height = 11.0; Fill = $fill; Line = $color; Dash = $false; Name = ('Time key ' + $part.Key) })
        }
        if ($barW -ge 24.0 -and $null -ne $part.Ms -and $part.Ms -gt 0) {
            # サービスの中の時間は薄い色、DB への呼び出しは濃い色 (同じ役割の 2 行を見分ける)
            $barColor = $color; if ($part.Kind -eq 'Own') { $barColor = $T.RoleWait[$part.Role] }
            $items.Add([pscustomobject]@{ Kind = 'Bar'; X = $x; Y = ($mid - 4.5); Width = [math]::Max(1.5, $barW * $part.Ms / $scale); Height = 9.0; Color = $barColor; Name = ('Time bar ' + $part.Key) })
        }
        $y += $lineH
    }
    $notes = @()
    if ($sum -gt $Graph.TotalMs * 1.01) { $notes += '並行して動く処理があるため、合計は全体の時間を超えます。' }
    if ($missing -gt 0) { $notes += '開始・終了の時刻がそろわない処理 ({0} 件) は含みません。' -f $missing }
    foreach ($note in $notes) {
        $tb = New-XRayMapTextItem 0.0 ($y + 1.0) $note 7.0 $false $T.Sub 'Time note' $MaxWidth
        $items.Add($tb); $y += $tb.Height + 1.0
    }
    $box = Get-XRayMapItemsSize $items
    return [pscustomobject]@{ Width = $box[0]; Height = ($box[1] + 2.0); Items = $items; Shapes = $null; ShapesNative = $false }
}

$script:XRayMapLegendCache = @{}
function Get-XRayTraceMapLegendLayout {
    # 図の見方 (円の枠の状態・円柱・灰色の円・時間の帯・数字の意味・ノード数) の位置と大きさ (左上が 0,0。ピクセル)。
    # 状態の項目は状態の定義 (XRayStatusDefs) の順。文字枠の幅は文字の幅の見積もり + 余白 (Get-XRayMapTextBoxWidth) で、固定の幅にしない。
    # 固定列 (A〜B 列) の中に置くため、幅 MaxWidth を超えないよう状態の 2 列を 1 列にし、長い文は折り返す (行を増やす)。
    # 戻り値: @{ Width; Height; Items }。Items は Kind = 'Ring' / 'Can' / 'Bar' / 'Arrow' (見本) と 'Text' (文字枠)
    # 幅・円の大きさ・件数・全体の時間が同じトレースでは、同じものを使い回す (配色は 1 種類)
    param($Layout, $Theme, [int]$Services, [int]$Calls, [double]$MaxWidth = 300.0)
    $total = Format-XRayMapMs $Layout.Graph.TotalMs
    $cacheKey = $Layout.Style + '|' + $MaxWidth + '|' + $Services + '|' + $Calls + '|' + $total
    $known = $script:XRayMapLegendCache[$cacheKey]
    if ($null -ne $known) { return $known }
    $T = $Theme
    $items = [System.Collections.Generic.List[object]]::new()
    $textH = [math]::Ceiling((Get-XRayMapLineHeight 7.5))
    $lineH = $textH + 2.0
    $ringTop = ($textH - 10.0) / 2.0
    $ringW = 15.0   # 円 (10 px) と文字の間
    $y = 2.0
    $title = New-XRayMapTextItem 0.0 $y '図の見方 (円・円柱の枠 = 状態の内訳)' 7.5 $true $T.Sub 'Legend title' $MaxWidth 14.0
    $items.Add($title)
    $y += $lineH + $title.Extra

    # 状態: 2 列に並べ、A〜B 列に入らなければ 1 列
    $sdefs = @(Get-XRayStatusDefs)
    $texts = [object[]]::new($sdefs.Count)
    for ($i = 0; $i -lt $sdefs.Count; $i++) {
        $sd = $sdefs[$i]
        $tc = Get-XRayMapStatusColor $sd.Key $T
        if ($T.StatusFill.ContainsKey($sd.Key)) { $tc = $T.StatusFill[$sd.Key] }   # 処理中の文字は読める濃さ (セルの塗りと同じ灰色)
        $texts[$i] = [pscustomobject]@{ Def = $sd; Text = $sd.Legend; Color = $tc; Width = (Get-XRayMapTextBoxWidth (Measure-XRayMapText $sd.Legend 7.5)) }
    }
    $colW0 = 0.0; $colW1 = 0.0
    for ($i = 0; $i -lt $texts.Count; $i++) {
        if ($i % 2 -eq 0) { $colW0 = [math]::Max($colW0, $texts[$i].Width) } else { $colW1 = [math]::Max($colW1, $texts[$i].Width) }
    }
    $cols = 2
    $x1 = 2.0 + $ringW + $colW0 + 6.0
    if ($x1 + $ringW + $colW1 -gt $MaxWidth) { $cols = 1 }
    for ($i = 0; $i -lt $texts.Count; $i++) {
        $col = $i % $cols; $row = [math]::Floor($i / $cols)
        $x0 = 2.0; if ($col -eq 1) { $x0 = $x1 }
        $y0 = $y + $row * $lineH
        $sd = $texts[$i].Def
        $items.Add([pscustomobject]@{ Kind = 'Ring'; X = $x0; Y = ($y0 + $ringTop); Width = 10.0; Height = 10.0; Fill = $T.White; Line = (Get-XRayMapStatusColor $sd.Key $T); Dash = [bool]$sd.Dash; Name = ('Legend ' + $sd.Key) })
        $items.Add((New-XRayMapTextItem ($x0 + $ringW) $y0 $texts[$i].Text 7.5 $false $texts[$i].Color ('Legend text ' + $sd.Key) $MaxWidth))
    }
    $y += [math]::Ceiling($texts.Count / $cols) * $lineH

    # 形の意味: 円柱と灰色の円。見本の右に文を置く
    $items.Add([pscustomobject]@{ Kind = 'Can'; X = 2.0; Y = ($y + $ringTop - 1.0); Width = 10.0; Height = 12.0; Fill = $T.MapInferred; Line = $T.MapOk; Name = 'Legend db' })
    $tb = New-XRayMapTextItem (2.0 + $ringW) $y '円柱: DB。矢印の色 = 呼び出し元 (フロント・バック・クライアント)' 7.5 $false $T.Sub 'Legend db text' $MaxWidth
    $items.Add($tb); $y += $lineH + $tb.Extra
    $items.Add([pscustomobject]@{ Kind = 'Ring'; X = 2.0; Y = ($y + $ringTop); Width = 10.0; Height = 10.0; Fill = $T.MapInferred; Line = $T.MapOk; Dash = $false; Name = 'Legend inferred' })
    $tb = New-XRayMapTextItem (2.0 + $ringW) $y '灰色の円: 下流の記録がない呼び出し先' 7.5 $false $T.Sub 'Legend inferred text' $MaxWidth
    $items.Add($tb); $y += $lineH + $tb.Extra

    # 時間の帯と数字の意味
    $how = '円・円柱の中: 所要の合計と回数'
    if ($Layout.Style -eq 'Compact') { $how = '名前の下: 所要の合計・回数・種類' }
    foreach ($note in @(
            $how, ('名前の下の帯: いつ動いていたか (左端 0 ms 〜 右端 {0})。濃い色は自身の処理、薄い色は呼び出し先の応答待ち' -f $total),
            '自身の処理: 下流の呼び出しを除いた、そのサービスだけの時間', '矢印の数字: 呼び出し側で測った値 (DB 以外は円と同じなら省略)')) {
        $tb = New-XRayMapTextItem 2.0 $y $note 7.0 $false $T.Sub 'Legend note' $MaxWidth
        $items.Add($tb)
        $y += $tb.Height + 1.0
    }
    $counts = New-XRayMapTextItem 2.0 ($y + 1.0) ('ノード {0} / 呼び出し {1} 回' -f $Services, $Calls) 7.5 $true $T.Ink 'Legend counts' $MaxWidth 14.0
    $items.Add($counts)
    $box = Get-XRayMapItemsSize $items
    $legend = [pscustomobject]@{ Width = $box[0]; Height = ($box[1] + 2.0); Items = $items; Shapes = $null; ShapesNative = $false }
    $script:XRayMapLegendCache[$cacheKey] = $legend
    return $legend
}

function Add-XRayTraceMapItems {
    # 図の見方・時間の表を図形で描く。Target: シートまたはグループ (左上が 0,0)。Spec: Get-XRayTraceMapLegendLayout / Get-XRayTraceMapTimeLayout の戻り値
    # 作った図形は Spec に覚えておき、同じ Spec を使う次のシートではそのまま追加する (C# 版と PowerShell 版の型が一致するときだけ再利用する)
    param($Target, $Spec, $Theme)
    $isNative = [bool]$script:XlsxSerializerReady
    if ($null -ne $Spec.Shapes -and $Spec.ShapesNative -eq $isNative) { $Target.Shapes.AddRange($Spec.Shapes); return }
    $before = $Target.Shapes.Count
    $font = $Theme.Font
    foreach ($it in $Spec.Items) {
        switch ($it.Kind) {
            'Ring' { Add-XlsxShape -Sheet $Target -X $it.X -Y $it.Y -Width $it.Width -Height $it.Height -Geometry 'ellipse' -FillColor $it.Fill -LineColor $it.Line -LineWidth 2.0 -LineDash:$it.Dash -Name $it.Name }
            'Can' { Add-XlsxPath -Sheet $Target -Commands (Get-XRayMapCylinderCommands ($it.X + $it.Width / 2.0) ($it.Y + $it.Height / 2.0) ($it.Width / 2.0) ($it.Height / 2.0) 2.5) -FillColor $it.Fill -LineColor $it.Line -LineWidth 1.5 -NoArrow -Name $it.Name }
            'Bar' { Add-XlsxShape -Sheet $Target -X $it.X -Y $it.Y -Width $it.Width -Height $it.Height -Geometry 'rect' -FillColor $it.Color -Name $it.Name }
            'Arrow' {
                $mid = $it.Y + $it.Height / 2.0
                Add-XlsxPath -Sheet $Target -Commands @(@('M', $it.X, $mid), @('L', ($it.X + $it.Width), $mid)) -LineColor $it.Color -LineWidth 2.25 -LineDash:$it.Dash -Name $it.Name
            }
            'Text' {
                $paras = [System.Collections.Generic.List[object]]::new()
                foreach ($ln in $it.Lines) { $paras.Add(@{ Text = $ln; Size = $it.Size; Bold = $it.Bold; Color = $it.Color }) }
                Add-XlsxShape -Sheet $Target -X $it.X -Y $it.Y -Width $it.Width -Height $it.Height -Geometry 'rect' -HAlign $it.Align -VAnchor 't' -LineSpacing $it.Spacing -Paragraphs $paras.ToArray() -FontName $font -Name $it.Name
            }
        }
    }
    $Spec.Shapes = [object[]]$Target.Shapes.GetRange($before, $Target.Shapes.Count - $before).ToArray()
    $Spec.ShapesNative = $isNative
}
