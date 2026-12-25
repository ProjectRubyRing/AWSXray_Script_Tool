# AWS X-Ray フィルタ式（Filter Expressions）クイックリファレンス

AWS マネジメントコンソール（CloudWatch ＞ X-Ray トレース ＞ トレース）の検索バーでそのまま使えるフィルタ式のまとめです。  
※ AWS CLI や Transaction Search は不要で、標準の X-Ray トレース検索画面で利用できます。

---

## 1. よく使う実践例（コピペ用）

| 調べたいこと | フィルタ式 |
|---|---|
| **POST リクエストのみ** | `http.method = "POST"` |
| **POST かつ サーバーエラー (5xx)** | `http.method = "POST" AND fault` |
| **POST かつ クライアントエラー (4xx)** | `http.method = "POST" AND error` |
| **POST かつ エラー全般 (4xx / 5xx)** | `http.method = "POST" AND (error OR fault)` |
| **POST で処理時間が 3 秒超** | `http.method = "POST" AND responsetime > 3` |
| **特定 URL パスを含む POST** | `http.method = "POST" AND http.url CONTAINS "/orders"` |
| **GET 以外のリクエスト** | `http.method != "GET"` |
| **HTTP ステータス 502 または 504** | `http.status = 502 OR http.status = 504` |
| **リクエスト全体がスロットリング (429)** | `throttle` |
| **特定サービスを通り、リクエスト全体がエラー** | `service("orders-fn") AND (error OR fault)` |
| **特定サービス内部で fault** | `service("orders-fn") { fault }` |
| **どこかのサービスで fault（途中で処理されたものを含む）** | `service() { fault }` |
| **特定アノテーション値で絞り込み** | `annotation[tenant] = "acme" AND fault` |
| **特定クライアント IP からのアクセス** | `http.clientip = "203.0.113.10"` |

---

## 2. キーワード一覧

### 真偽キーワード（単独で指定可能）

| キーワード | 意味 |
|---|---|
| `ok` | リクエスト全体の結果が HTTP 2xx（正常終了） |
| `error` | リクエスト全体の結果が HTTP 4xx（クライアントエラー） |
| `fault` | リクエスト全体の結果が HTTP 5xx（サーバーエラー） |
| `throttle` | リクエスト全体の結果が HTTP 429（スロットリング） |
| `partial` | 未完了（`in_progress`）セグメントを含むトレース |
| `inferred` | 推論された（計装されていない）セグメントを含むトレース |

> **注意**: `error` / `fault` / `throttle` を単独で使うと、利用者に返った最終的な結果だけを検索します。下流で起きて途中で処理されたエラーは見つかりません。特定のサービスは `service("名前") { fault }`、どこかで起きた障害すべては `service() { fault }` で探します。

### 数値キーワード

| キーワード | 意味 | 単位 / 例 |
|---|---|---|
| `responsetime` | レスポンスタイム（**秒単位**） | `responsetime > 5`（5秒超） / `responsetime >= 0.5`（500ms以上） |
| `duration` | トレース全体の所要時間（**秒単位**） | `duration >= 10` |
| `http.status` | HTTP ステータスコード | `http.status = 500` / `http.status >= 500` |

> **注意**: `responsetime` と `duration` の単位は **ミリ秒ではなく秒** です（例: 500ms 以上を探す場合は `responsetime >= 0.5`）。

### 文字列キーワード

| キーワード | 意味 | 例 |
|---|---|---|
| `http.method` | HTTP メソッド | `http.method = "POST"` |
| `http.url` | リクエスト URL | `http.url BEGINSWITH "https://api.example.com/v1/"` |
| `http.useragent` | User-Agent ヘッダ | `http.useragent CONTAINS "curl"` |
| `http.clientip` | クライアント IP アドレス | `http.clientip = "203.0.113.10"` |
| `user` | セグメントの `user` フィールド | `user = "alice"` |

---

## 3. アノテーション（`annotation[キー]`）

アプリケーションコード側で X-Ray SDK 等により付与した `annotations` はインデックス化されており、コンソールから直接検索できます。

```text
annotation[orderId] = "ORD-1001"
annotation[retry] >= 1
annotation[isAdmin] = true
```

> **注意**: `metadata`（メタデータ）はインデックス化されないため、フィルタ式では検索できません（Raw data JSON を Excel 化した後の「詳細属性」セクションで確認してください）。

---

## 4. サービス・エッジ・根本原因による絞り込み

| 構文 | 意味 | 例 |
|---|---|---|
| `service("名前")` | 指定したサービス名を通過したトレース | `service("orders-api/prod")` |
| `service("名前") { 条件 }` | 指定サービスのセグメント内で条件を満たす | `service("orders-fn") { fault AND responsetime > 2 }` |
| `edge("送信元", "送信先")` | 2サービス間の呼び出しを含むトレース | `edge("orders-api/prod", "orders-fn")` |
| `edge("送信元", "送信先") { 条件 }` | 指定エッジ上で条件を満たす | `edge("orders-api/prod", "orders-fn") { fault }` |
| `rootcause.fault.service { 条件 }` | 障害の根本原因として記録されたサービスを検索 | `rootcause.fault.service { name = "payment-api" }` |

---

## 5. 演算子と記述ルール

- **比較演算子**: `=`、`!=`、`<`、`<=`、`>`、`>=`
- **文字列演算子**: `BEGINSWITH`（前方一致）、`ENDSWITH`（後方一致）、`CONTAINS`（部分一致）
- **論理演算子**: `AND`、`OR`、`!`（否定）、`( )`（グルーピング）
- **文字列リテラル**: ダブルクォート `"` で囲みます（例: `"POST"`）。シングルクォートは使いません。
- 条件を並べると AND と同じ意味になります（例: `ok !partial`）。
- 詳しくは [AWS 公式のフィルタ式リファレンス](https://docs.aws.amazon.com/xray/latest/devguide/xray-console-filters.html) を参照してください。
