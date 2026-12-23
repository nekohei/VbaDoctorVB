# 作業指示書: C#版ツール5種のVB.NET版への移植

作成日: 2026-12-15
対象リポジトリ: `C:\Users\1784\Source\Repos\VBnet\VbaDoctorVB`（VB.NET版、以下「本リポジトリ」）
参照リポジトリ: `C:\Users\1784\Source\Repos\CSharp\VbaDoctor`（C#版、**参照のみ・変更禁止**）

---

## 0. 作業前に必ず読むもの

1. 本リポジトリの `AGENTS.md`（制約の正本。本書と矛盾したら AGENTS.md を優先）
2. 本リポジトリの `README.md` と `SESSION_LOG.md`（現状と設計方針）
3. C#版の該当コード（下表）

| ツール | C#版の場所 |
|---|---|
| DismissDialog | `src/VbaDoctor/Mcp/VbaDoctorServer.cs` 389行付近、`src/VbaDoctor/Services/DialogService.cs` |
| Screenshot / SelectRibbonTab / ScreenshotRibbonTab | `src/VbaDoctor/Services/ExcelDoctorService.cs` 546〜651行付近 |
| ExportSheetToJson | `src/VbaDoctor/Services/ExcelDoctorService.cs` 399行付近、`docs/specification.ja.md`「シートJSON」 |
| GetRibbonXml / SetRibbonXml | `src/VbaDoctor/Services/ExcelDoctorService.cs` 1038〜1114行付近 |

---

## 1. 守るべき制約（AGENTS.md の要約）

- C#版リポジトリや他の兄弟リポジトリは**一切変更しない**。コードの共有・参照追加もしない（読んで仕様を理解するだけ）。
- `net10.0-windows` / x64。`Option Explicit On`・`Option Infer On`・`Option Strict On` を維持する。COM 遅延バインディングが必要な箇所だけ、ファイル単位で `Option Strict Off` に隔離する。
- MCP は stdio。**標準出力にログを書かない**（診断は標準エラーへ）。
- ツール名・引数名は PascalCase。本リポジトリの既存ツールに合わせ、**応答 JSON のキーも PascalCase**（例: `Success`, `Hwnd`, `DialogCount`）にする。C#版の snake_case キーはそのまま持ち込まない。
- Office COM 操作は子 Worker プロセス（`src/VbaDoctorVB.Worker`）でのみ行う。
- **既存の Excel プロセスには接続しない**。操作対象は VbaDoctorVB が起動・記録した Excel PID に属するものだけ。
- `Async Sub` は使わない。COM 解放・後始末は明示的に書く。
- 自動テストで Excel/Access を起動しない（ユーザーの明示的な依頼がある場合のみ）。

---

## 2. 推奨する実装順序

Excel を起動せずに検証できるものから進める。

1. **GetRibbonXml / SetRibbonXml**（ZIP 操作のみ。親プロセス側で完結）
2. **ExportSheetToJson**（Worker に COM コマンド追加）
3. **DismissDialog**（既存の `NativeDialogService` を拡張）
4. **Screenshot**（Worker 側）→ 余力があれば **SelectRibbonTab / ScreenshotRibbonTab**

1ツールごとに「実装 → `dotnet build VbaDoctorVB.sln` → JSON-RPC スモークテスト → README・SESSION_LOG 更新」を回し、まとめて大量に変更しないこと。

---

## 3. 各ツールの仕様と設計上の助言

### 3.1 GetRibbonXml

**機能**: `.xlsm` を ZIP として開き、カスタムリボン XML を読み取って返す。Excel は使わない。

- 引数: `FilePath`（必須）
- 探索順: `customUI/customUI.xml` → `customUI14/customUI14.xml`。最初に見つかったものを返す。
- 見つからない場合はエラーにせず、`Status = "NoCustomUi"` 相当の正常応答を返す（C#版は `no_custom_ui`）。
- 応答例: `Success`, `Path`, `Entry`, `Xml`, `Status`

**助言（C#版からの改善点）**
- **文字コード**: C#版は Shift-JIS 固定で読み書きしているが、リボン XML は通常 UTF-8（BOM 有無あり）。日本語ラベルが文字化けする恐れがある。
  - 推奨: BOM → XML 宣言の `encoding` 属性の順に判定し、無指定なら UTF-8 とする。応答に判定した `Encoding` を含める。
  - この方針は C#版と挙動が変わるため、**実装前にユーザーへ確認する**こと。
- 実装場所: 親プロセス（`src/VbaDoctorVB/`）に新規ファイル（例: `RibbonXmlStore.vb`）。`System.IO.Compression` を使用。

### 3.2 SetRibbonXml

**機能**: `.xlsm` 内の既存カスタムリボン XML を置き換える。

- 引数: `FilePath`（必須）、`Xml`（必須）、`CloseIfOpen`（任意、既定 `False`）
- 既存エントリ（`customUI/customUI.xml` 優先、次に `customUI14/customUI14.xml`）の中身だけを差し替える。**エントリが無いブックへの新規追加はしない**（`_rels/.rels` や `[Content_Types].xml` の編集が必要になるため対象外。エラーを返す）。
- 手順: 一時ファイルに全エントリを書き直し → 成功したら元ファイルを置換。

**助言**
- **書き込み前に `Xml` を XML としてパースして整形式か検証**する（壊れた XML を書くとブックが開けなくなる）。
- **書き込み前にバックアップ**: 既存の `WorkbookVersionStore`（`CreateWorkbookVersion` と同じ仕組み）で現行ファイルを版として退避してから置換することを推奨。
- 一時ファイルは同じフォルダに作り、失敗時は必ず削除する（`Try/Finally`）。
- ブックが VbaDoctorVB の Excel で開いている場合:
  - `CloseIfOpen = False` → エラーで拒否。
  - `CloseIfOpen = True` → C#版は「保存して閉じる」。本リポジトリでは Worker の `CloseFile` 経由で閉じる。保存の有無は C#版に合わせて保存ありで良いが、応答で「保存して閉じた」ことを明示する。
- VbaDoctorVB 外の Excel で開かれている（ファイルロック中）場合は、置換時に IOException になる。分かりやすいエラーメッセージで返す。
- 書き込み時の文字コードは 3.1 で判定した元の文字コードを維持する。

### 3.3 ExportSheetToJson

**機能**: ワークシート1枚の `UsedRange` を AI 読解向けの JSON にして返す（読み取り専用。ブックの完全な保存・復元形式ではない）。

| 引数 | 既定値 | 意味 |
|---|---|---|
| `FilePath` / `WorkbookName` | — | どちらか必須。パスなら必要に応じて開く。名前なら開いているブック |
| `SheetName` / `SheetIndex` | `SheetIndex=1` | 対象シート。`SheetIndex` は1始まり |
| `IncludeEmptyCells` | `False` | 空セルも出力 |
| `IncludeFormulas` | `True` | 数式セルに `Formula` を付ける |
| `IncludeText` | `True` | 表示文字列（`Range.Text`）を付ける |
| `IncludeMergeInfo` | `True` | 結合セルの `MergeArea`・行数・列数を付ける |
| `MaxCells` | `5000` | 出力セル数上限。超過時は打ち切って `Truncated=True` |
| `CloseAfterRead` | `True` | **この呼び出しで開いたブックだけ**保存せずに閉じる |

- 応答（シート単位）: `Workbook`, `Path`, `Sheet`, `SheetIndex`, `UsedRange`, `RowCount`, `ColumnCount`, `TotalUsedCells`, `EmittedCells`, `Truncated`, `MaxCells`, `OpenedHere`, `Cells`
- 応答（セル単位）: `Address`（相対形式 例 `B3`）, `Row`, `Column`, `Value`, 任意で `Text` / `Formula` / `MergeArea` / `MergeRows` / `MergeColumns`

**助言**
- `FilePath` で開くときは**マクロ無効**（`EnableMacros=False`）で開く。
- `OpenedHere` を必ず追跡し、`CloseAfterRead` は自分で開いたときだけ効かせる（既に開いていたブックは閉じない）。`Finally` で確実に閉じる。
- **性能**: C#版はセルを1つずつ COM で読んでおり遅い。`UsedRange.Value2` と `UsedRange.Formula` は2次元配列で一括取得し、`Text` と結合情報だけセル単位で取る構成を推奨。タイムアウトは C#版同様 20 秒程度を目安に、`ExecuteCommandAsync` へ渡す。
- **値の正規化**: `DBNull`→null、`NaN/Infinity`→文字列、`DateTime`→ISO 8601 文字列。**エラー値セル（#N/A 等）は Value2 が Int32 で返り数値と区別できない**ので、`Text` が `#` で始まる場合などに `IsError=True` を付ける等の工夫を検討する。
- `MaxCells <= 0` は引数エラー。
- 実装場所: Worker の `ExcelComService.vb`（または新規ファイル）＋ Worker `Program.vb` の `Select Case` にコマンド追加＋親 `McpServer.vb` にツール定義と `CallToolAsync` の分岐を追加。

### 3.4 DismissDialog

**機能**: `CheckDialog` で検出したダイアログに対し、必要なら入力欄へ文字を入れ、指定テキストのボタンを押す。

| 引数 | 必須 | 意味 |
|---|---|---|
| `DialogHwnd` | ○ | `CheckDialog` 応答の `Hwnd` |
| `ButtonText` | ○ | 押すボタンの表示文字（完全一致） |
| `InputText` | | 入力欄（最初の Edit）に設定する文字 |

- 応答例: `Success`, `Status="Dismissed"`, `ButtonClicked`, `TextEntered`
- ボタンが見つからない／入力欄が無いのに `InputText` 指定 → エラー。

**助言（最重要: 安全性）**
- C#版は渡された hwnd を**無検証**で操作している。本リポジトリでは必ず次を検証してから操作すること:
  1. ウィンドウが存在し可視で、クラス名が `#32770` である。
  2. `GetWindowThreadProcessId` で得た PID が、**VbaDoctorVB が記録している所有 Excel PID に含まれる**。
  - どちらかを満たさなければ拒否する。
- 既存の `src/VbaDoctorVB.Worker/NativeDialogService.vb`（親プロセスにもリンク済み）に `AnalyzeDialog` とボタン押下定数があるので、そこに `SetEditText`（`WM_SETTEXT` を `SendMessageTimeout`+`SMTO_ABORTIFHUNG` で）と「指定ボタン押下」を追加する形が自然。ボタン押下は `BM_CLICK` を `PostMessage` で送る（`SendMessage` はダイアログがモーダルループ中にブロックし得る）。
- 実装場所: **親プロセス側**（`WorkerProcessClient` 経由で所有 PID を取得）。ダイアログが出ている＝Worker が COM 呼び出しで固まっている状況が主な用途なので、Worker に依頼すると応答できない。
- **デッドロック注意**: `WorkerProcessClient.GetDialogStatusAsync` は `_gate` を取得している。Worker コマンド実行中に `_gate` が保持されたままだと、DismissDialog も待たされて目的を果たせない。所有 PID の取得が `_gate` 無しで安全に行えるか確認し、必要なら PID 一覧の読み取り専用経路を用意する。
- 既存の「既知 VBE リセットダイアログの自動クリック」「未知 VBA ダイアログで Worker 終了」の監視ロジックと競合しないこと。

### 3.5 Screenshot（＋ SelectRibbonTab / ScreenshotRibbonTab）

**機能**: 所有 Excel のメインウィンドウを PNG で保存する。

- 引数: `SavePath`（必須）。保存先フォルダが無ければ作成。
- 応答例: `Success`, `Path`, `Size`（`幅x高さ`）, `Status="Captured"`

**助言**
- C#版はウィンドウ矩形を `CopyFromScreen` で撮るため、**前面に他ウィンドウが重なると写り込む**。`PrintWindow`（`PW_RENDERFULLCONTENT`）でウィンドウ自身を描画させる方式を推奨。失敗時のみ `CopyFromScreen` にフォールバック。
- Excel が非表示（`Visible=False`）・最小化だと意味のある画像にならない。その場合はエラーか、応答に `Visible=False` を含めて明示する。勝手に表示状態を変える場合は応答に記録する。
- `System.Drawing` が必要。親プロジェクトは `UseWindowsForms` 未設定、Worker は設定済みなので **Worker 側に実装**するのが簡単。
- 対象は所有 Excel のウィンドウハンドル（`Application.hWnd`）のみ。
- SelectRibbonTab（任意）: UI Automation で `ControlType.TabItem` かつ `Name=タブ名` を探し `SelectionItemPattern.Select()`。C#版は Excel を表示・最大化・前面化する副作用がある点に注意。見つからない場合はエラーではなく `Selected=False` を返す。ScreenshotRibbonTab は「選択→撮影」の合成。

---

## 4. 検証

- 毎回: `dotnet build VbaDoctorVB.sln` で 0 warning / 0 error。
- JSON-RPC スモークテスト（Excel を起動しない範囲）:
  - `tools/list` に新ツールが PascalCase で出ること。
  - 必須引数欠落・不正値（`MaxCells=0`、存在しない `FilePath`、存在しない/所有外の `DialogHwnd`）でエラー応答になること。
  - Get/SetRibbonXml は Excel 不要なので、**テスト用 `.xlsm` のコピー**（`samples/` 等に置く。元ファイルは触らない）で読み取り・書き換え・バックアップ作成・壊れた XML の拒否まで確認できる。
- Excel 実機テスト（ExportSheetToJson / DismissDialog / Screenshot）は**ユーザーの明示的な許可を得てから**行う。終了後は `ExcelProcessStatus` で所有 Excel が残っていないことを確認する。
- サンドボックス環境では Excel COM 生成が `Cannot create ActiveX component.` で失敗する既知事象あり（SESSION_LOG 2026-12-15 参照）。

---

## 5. ドキュメント更新

- `README.md` の「Current MCP tools」に追加ツールを追記。
- `SESSION_LOG.md` に日付見出しで作業内容・決定事項・未完了事項を追記。
- 文字コード方針（3.1）や CloseIfOpen の扱いなど、C#版と挙動を変えた点は「C#版との差分」として明記する。

---

## 6. ユーザーに確認が必要な事項（勝手に決めない）

1. リボン XML の文字コード判定を C#版（Shift-JIS 固定）から変更してよいか。
2. SetRibbonXml 実行前の自動バックアップ（WorkbookVersionStore 利用）を入れてよいか。
3. Excel 実機テストの実施可否と、使用してよいテスト用ブック。
4. SelectRibbonTab / ScreenshotRibbonTab まで今回の範囲に含めるか。
5. コミットの要否（ユーザーの指示があるまでコミットしない）。
