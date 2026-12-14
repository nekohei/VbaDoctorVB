# Session Log

## 2026-12-11: VbaDoctorVB 初回構築

### 目的

既存の C# 版 VbaDoctor を置き換えず、同じ問題領域を VB.NET らしくゼロから実装する独立プロジェクトとして、`VbaDoctorVB` を新規作成した。

C# 版 VbaDoctor は実用品・参照実装として維持し、VbaDoctorVB は個人開発と技術検証を兼ねて独立に育てる方針とした。

### 初回実装

- `VbaDoctorVB.sln` を作成。
- VB.NET コンソールプロジェクト `src/VbaDoctorVB/VbaDoctorVB.vbproj` を作成。
- ターゲットを `net8.0-windows`、プラットフォームを x64 に設定。
- `Option Explicit On`、`Option Infer On`、`Option Strict On` を既定に設定。
- 外部パッケージを追加せず、`System.Text.Json` による MCP over stdio の最小基盤を実装。
- 以下の JSON-RPC / MCP メソッドに対応。
  - `initialize`
  - `notifications/initialized`
  - `ping`
  - `tools/list`
  - `tools/call`
- 最初の PascalCase MCP ツール `ServerStatus` を追加。
  - サーバー名
  - バージョン
  - 言語
  - .NET ランタイム
  - OS
  - プロセス ID
  を返す。
- `README.md`、`AGENTS.md`、`.gitignore` を作成。
- Git リポジトリを初期化。

### 設計方針

- MCP サーバー名は `vba-doctor-vb` とする。
- 公開するツール名と引数名は PascalCase とする。
- MCP の標準出力には JSON-RPC 応答だけを書き、診断情報は標準エラーへ出す。
- Office COM 操作は将来、子 Worker プロセスへ分離する。
- VbaDoctorVB が起動した Office プロセスの PID だけを管理し、任意の既存 Excel / Access には既定で接続しない。
- プロジェクト全体は `Option Strict On` を維持し、COM の遅延バインディングが必要な範囲だけを明示的に分離する。
- Access の `AccessVBOM` 設定は変更しない。
- Office 実機操作を伴う自動テストは、ユーザーから明示的に依頼された場合だけ行う。

### 検証

次のビルドに成功した。

```powershell
dotnet build VbaDoctorVB.sln
```

結果:

- 0 warning
- 0 error

JSON-RPC 行を標準入力へ送り、次を確認した。

- `initialize` がプロトコルバージョン、capabilities、serverInfo を返す。
- `tools/list` に `ServerStatus` が公開される。
- `tools/call` で `ServerStatus` を実行できる。
- 応答が標準出力へ1行JSONとして返る。

Excel / Access は起動しておらず、Office COM 統合テストはまだ行っていない。

### 現在の状態

- VB.NET 製 MCP サーバーの最小基盤は動作済み。
- Git リポジトリは初期化し、初回コミットを作成済み。
- Excel / Access COM サービスと Worker プロセスは未実装。
- C# 版 VbaDoctor には、この新規プロジェクト作成による変更を加えていない。

### 次回の候補

1. COM Worker のプロセス構成と親子間 JSON 通信を設計する。
2. Worker が起動した Office PID を親へ通知する仕組みを作る。
3. `OpenWorkbook`、`ListOpenFiles`、`CloseFile` を実装する。
4. Office を起動しないプロトコルテストを追加する。
5. 小さいテストブックを使う段階で、明示的な許可を得て Excel COM 統合テストを行う。

## 2026-12-11: COM Worker基盤

### 実装

- `VbaDoctorVB.Worker` 子プロセスを追加。
- 親子間通信に1行1 JSONの内部プロトコルを実装。
- 親プロセスが起動した Worker PID だけを所有PIDとして記録。
- 正常終了コマンドが失敗した場合も、所有Worker PIDだけを終了するフォールバックを追加。
- MCPツール `StartComWorker`、`ComWorkerStatus`、`StopComWorker` を追加。
- MCPサーバーの標準入力が閉じた際に、起動済みWorkerを自動終了するクリーンアップを追加。

### 検証

- `dotnet build VbaDoctorVB.sln`: 0 warning / 0 error。
- JSON-RPC経由でWorker起動、同一PIDでの状態取得、正常終了を確認。
- MCPサーバーのEOF時にWorkerが残留しないことを確認。
- Excel / Access は起動していない。

### 次回の候補

1. Worker内にExcelの新規COMインスタンス起動を実装する。
2. ExcelウィンドウハンドルからPIDを取得し、所有Office PIDとして親へ通知する。
3. 所有するExcelだけを正常終了・解放する。

## 2026-12-14: .NET 10移行とブック本体のローカル世代管理

### 実装

- 親サーバーとWorkerを `net10.0-windows` へ移行。
- `CreateWorkbookVersion` を追加し、保存済みブック本体をローカル履歴へ保存できるようにした。
- 保存名を `<元のブック名>_yyyyMMdd-HHmmss.<拡張子>` に統一。
- 保存先を `<repository>/.vba-doctor/versions` とし、`.gitignore` に `/.vba-doctor/` を自動追加。
- SHA-256が同じ内容の重複保存を抑止。
- `ListWorkbookVersions` と `RestoreWorkbookVersion` を追加。
- 復元前に現在のブックを自動退避し、開いている、またはロック中のブックは置換しない安全策を追加。

### 検証

- `dotnet build VbaDoctorVB.sln`: 0 warning / 0 error。
- Officeを起動せず、一時 `.xlsm` で新規保存、重複抑止、2世代の一覧、復元、SHA-256一致を確認。
- 日時付きファイル名と `/.vba-doctor/` のGit除外を確認。

## 2026-12-14: Excel COM基本操作

### 実装

- COM操作をWorkerの単一STAスレッドに限定。
- COM遅延バインディングを `Option Strict Off` の `ExcelComService.vb` へ隔離。
- `OpenWorkbook` を追加し、VbaDoctorVB専用の新規Excelプロセスでのみブックを開くようにした。
- ExcelウィンドウハンドルからPIDを取得し、Workerから親サーバーへ通知。
- 親サーバーはExcelのPID、プロセス名、起動時刻を記録し、同一の所有プロセスだけを異常時の後始末対象とするようにした。
- `ListOpenFiles` と `CloseFile` を追加。
- ブックオープン時にVBA自動実行、Excelイベント、外部リンク更新、警告表示を無効化。
- 最後のブックを閉じた際に所有Excelを正常終了し、COM参照を明示解放。

### 検証

- `dotnet build VbaDoctorVB.sln`: 0 warning / 0 error。
- Officeを起動せず、Excel操作ツールの公開、空の一覧、存在しないブックパスの拒否、Worker終了を確認。
- Excel実機を起動するCOM統合テストは未実施。

## 2026-12-14: C#版準拠のWorker安全機構とExcel VBA基本操作

### 実装

- C#版を仕様基準として、Worker起動時に親MCPプロセスIDを渡すように変更。
- Workerに親プロセス監視スレッドを追加し、親終了時にはWorker自身だけを終了するようにした。
- Excel生成直後、ブックを開く処理の完了前に所有Excel PIDイベントを親へ送る内部プロトコルを追加。
- 親側ではPID、プロセス名、起動時刻を記録し、PID再利用時に別プロセスを対象にしない照合を維持。
- タイムアウトや通信障害ではWorkerだけを終了し、所有Excelを自動終了しないように変更。
- `ExcelProcessStatus` と `RecoverExcel` を追加。Worker終了後は開いているブックを確認できないため、`KillEvenWithOpenWorkbooks=True` が明示された場合だけ記録済みExcelを終了する。
- Excel基本操作の公開引数をC#版に合わせた。
  - `OpenWorkbook(FilePath, EnableMacros=True)`
  - `CloseFile(FileName, Save=True)`
- Excel専用の次のVBA基本操作をWorkerへ追加。
  - `ListVbaModules`
  - `GetVbaCode`
  - `SetVbaCode`
  - `AddVbaModule`
  - `RemoveVbaModule`
- AccessではVBProjectを使用せず、今後SaveAsText/LoadFromText方式で別途実装する方針を維持。

### 検証

- `dotnet build VbaDoctorVB.sln`: 0 warning / 0 error。
- Officeを起動しないJSON-RPCスモークテストで以下を確認。
  - Workerの起動、状態取得、正常終了
  - 存在しないブックの安全な拒否
  - 未オープンブックに対するVBA操作の安全な拒否
  - Worker停止後の`RecoverExcel`が強制指定なしでは終了処理を行わないこと
- AGENTS.mdの規則に従い、Excel実機を起動するCOM統合テストは未実施。

### 未実装の主なC#版機能

- VBEダイアログ監視・既知ダイアログ確認
- `RunMacro`、`CompileVbaProject`
- VBAソースフォルダとの同期、適用、新規ブック生成
- リボンXML、スクリーンショット、シートJSON出力
- Access COMとSaveAsText/LoadFromText操作

## 2026-12-14: VBEダイアログ監視、マクロ実行、コンパイル

### 実装

- Win32 APIで所有Excel PIDのモーダルダイアログを列挙・解析する`NativeDialogService`を追加。
- Worker要求の待機中、親プロセスが200ms間隔でダイアログを監視するようにした。
- タイトルが`Microsoft Visual Basic for Applications`である未知のVBEダイアログを検出した場合、Workerだけを終了し、Excel PIDとダイアログ情報を保持して返すようにした。
- 「プロジェクトがリセットされます」の既知ダイアログは、`ConfirmKnownVbeDialogs=True`が明示された場合だけOKを押す。
- `CheckDialog`を追加。
- `RunMacro`を追加。指定時間内に完了しない場合は`RequestId`を返し、Worker内で実行状態を保持する。
- `GetMacroResult`を追加。
- `CompileVbaProject`を追加。
  - VBEを表示してUI Automationでデバッグメニューのコンパイル項目を実行。
  - UI Automationで項目を取得できない場合はC#版と同様にSendKeysへフォールバック。
  - コンパイル後のダイアログ、使用方式、フォールバック有無、ログを返す。
- WorkerプロジェクトでWindows FormsとWPF/UI Automationを有効化。

### 検証

- `dotnet build VbaDoctorVB.sln`: 0 warning / 0 error。
- Officeを起動しないJSON-RPCスモークテストで以下を確認。
  - `CheckDialog`、`RunMacro`、`GetMacroResult`、`CompileVbaProject`の公開
  - `RunMacro`の配列・タイムアウト引数スキーマ
  - 所有Office PIDがない状態で`CheckDialog`が空一覧を返すこと
  - 未オープンブックに対するマクロ実行・コンパイルの安全な拒否
- Excel実機を起動するCOM/VBE統合テストはAGENTS.mdの規則により未実施。

## 2026-12-14: 中断時の引き継ぎ

### 現在の到達点

- C#版VbaDoctorを仕様基準として、Excel COM処理を子Workerへ分離済み。
- Workerが起動したExcelだけを所有対象とし、既存Excelへは接続しない。
- Excel生成直後のPID通知、親プロセス監視、PID・プロセス名・起動時刻による所有確認を実装済み。
- タイムアウトや未知VBEダイアログではWorkerだけを終了し、Excelを自動終了せず、明示的な`RecoverExcel`に委ねる。
- 次のExcel/MCP機能を実装済み。
  - `OpenWorkbook`
  - `ListOpenFiles`
  - `CloseFile`
  - `ExcelProcessStatus`
  - `RecoverExcel`
  - `ListVbaModules`
  - `GetVbaCode`
  - `SetVbaCode`
  - `AddVbaModule`
  - `RemoveVbaModule`
  - `CheckDialog`
  - `RunMacro`
  - `GetMacroResult`
  - `CompileVbaProject`
- ブック本体のGit管理外ローカル世代管理も実装済み。
  - `CreateWorkbookVersion`
  - `ListWorkbookVersions`
  - `RestoreWorkbookVersion`
- 公開MCPツールは合計21件。

### 最終検証結果

```text
dotnet build VbaDoctorVB.sln
Build succeeded.
0 Warning(s)
0 Error(s)
```

- JSON-RPC over stdioでWorkerの起動・停止とツール公開を確認済み。
- `CheckDialog`が所有Office PIDなしの状態で空一覧を返すことを確認済み。
- 未オープンブックに対するVBA操作、マクロ実行、コンパイルが安全に拒否されることを確認済み。
- 未知の`RequestId`を指定した`GetMacroResult`がエラーを返すことを確認済み。
- Excel、Accessは検証中に起動していない。

### 未検証・注意事項

- AGENTS.mdの規則により、Excelを起動する自動統合テストは未実施。
- 実Excel環境では次を確認する必要がある。
  - `OpenWorkbook`から`CloseFile`までのCOM参照解放
  - Excel PIDの即時通知
  - VBAモジュールの取得・追加・更新・削除
  - `RunMacro`の引数、戻り値、長時間実行、`GetMacroResult`
  - 日本語・英語VBEでのUI Automationコンパイル
  - UI Automation失敗時のSendKeysフォールバック
  - 既知VBEリセットダイアログと未知VBEダイアログの監視動作
- VBA操作にはExcel側の通常の「VBAプロジェクト オブジェクト モデルへのアクセスを信頼する」設定が必要だが、VbaDoctorVB自身はこの設定を変更しない。
- Accessでは`AccessVBOM`を使用しない。今後もSaveAsText/LoadFromText方式で実装する。

### 次回の推奨着手順

1. ユーザーの明示的な許可を得て、小さなテスト用`.xlsm`でExcel COM統合試験を行う。
2. 統合試験で判明したCOM解放、マクロ、VBE操作の問題を修正する。
3. VBAソースフォルダとの同期、適用、新規ブック生成を実装する。
4. AccessのSaveAsText/LoadFromText操作を実装する。

### Git状態

- 今回の変更は未コミット。
- C#版VbaDoctorには変更を加えていない。
- 再開時は最初に`git status --short`と`git diff`で、ユーザーによる中断中の変更を確認すること。

## 2026-12-14: VBAソース出力とGit属性管理

### 実装

- 手作業でVBEへ直接インポートできる運用仕様に合わせて`SyncToSource`を追加。
  - VBEが出力した一時ファイルをCP932として読み込む。
  - `src`側の`.bas`、`.cls`、`.frm`、`.dcm`はCP932で保存する。
  - UserFormの`.frx`はバイナリのままコピーする。
  - ブックに存在しない既存ソースは削除せず、`orphaned`として報告する。
  - 自動的に開いたブックは`CloseAfter=True`の場合、保存せず閉じる。
- `CheckEncoding`を追加し、ソースの文字コードとCP932変換不可文字を検査可能にした。
- `CheckVbaGitAttributes`と`EnsureVbaGitAttributes`を追加。
  - `working-tree-encoding=CP932`とCRLFを指定し、作業ツリーはCP932、GitインデックスはUTF-8とする。
  - `.frx`とExcelブックのバイナリ指定
  - 既存`.gitattributes`の無関係な行を保持
- ソース変換処理は親とWorkerで共有する単一のVB.NET実装とした。
- `SyncFromSource`を追加。
  - BOM付きUTF-8、UTF-8、CP932のソースを読み取る。
  - CP932変換不可文字を拒否してからVBE用一時ファイルを生成する。
  - `.dcm`は既存のドキュメントモジュールへコードを設定する。
  - `.frm`と対応する`.frx`を一緒にインポートする。
- `ApplyVbaSourceToWorkbook`を追加。
  - 既存ブックへの適用と保存を一括実行する。
  - `UseAsciiTempPath=True`では一時的なASCII名のコピーへ適用後、元ブックへ戻す。
- `CreateWorkbookFromVbaSource`を追加。
  - 新規`.xlsm`へソース一式をインポートする。
  - 既存の出力先は上書きしない。
  - 途中失敗時は新規作成ファイルを可能な範囲で後始末する。

### 検証

- `dotnet build VbaDoctorVB.sln`: 0 warning / 0 error。
- ユーザー方針に従い、Excel実機テストおよびJSON-RPCスモークテストは実施していない。

### 現在のソース管理ツール

- `SyncToSource`
- `SyncFromSource`
- `ApplyVbaSourceToWorkbook`
- `CreateWorkbookFromVbaSource`
- `CheckEncoding`
- `CheckVbaGitAttributes`
- `EnsureVbaGitAttributes`

公開MCPツールは合計28件。

## 2026-12-14: 終了時引き継ぎ

### 本日の最終状態

- Excel/VBAの主要ソース運用をC#版と同じ公開ツール名で実装した。
  - `SyncToSource`
  - `SyncFromSource`
  - `ApplyVbaSourceToWorkbook`
  - `CreateWorkbookFromVbaSource`
  - `CheckEncoding`
  - `CheckVbaGitAttributes`
  - `EnsureVbaGitAttributes`
- 手作業でVBEへ直接インポートできる余地を残すため、VB.NET版ではVBAソースの作業ツリー形式をCP932＋CRLFとした。
- `.gitattributes`の`working-tree-encoding=CP932`により、GitインデックスではUTF-8、checkout後はCP932となる設計にした。
- `.frx`とExcelブックはバイナリとして扱う。
- `SyncToSource`はブックに存在しない既存ソースを削除せず、`orphaned`として報告する。
- C#版VbaDoctorは参照のみで、一切変更していない。

### 最終ビルド

```text
dotnet build VbaDoctorVB.sln
Build succeeded.
0 Warning(s)
0 Error(s)
```

### 未実施

- ユーザー方針により、本日はExcelを起動する実機テストを実施していない。
- JSON-RPCスモークテストも今回追加したソース管理ツールについては未実施。

### 明日の確認候補

1. 小さな`.xlsm`を`SyncToSource`で出力し、`.bas`等がCP932＋CRLFであることを確認する。
2. `EnsureVbaGitAttributes`後、`git add`時のGit内部UTF-8化とcheckout後のCP932復元を確認する。
3. `SyncFromSource`と`ApplyVbaSourceToWorkbook`で標準、クラス、フォーム、ドキュメントモジュールを往復する。
4. `.frm`と`.frx`の組み合わせを確認する。
5. `CreateWorkbookFromVbaSource`で新規`.xlsm`を生成する。
6. 既存のブック開閉、マクロ実行、コンパイル、ダイアログ監視も実Excelで確認する。

### C#版との差分

- 現行C#版はVBAソースをBOM付きUTF-8で作業ツリーへ保存する。
- VB.NET版は試験的にCP932作業ツリー＋`working-tree-encoding=CP932`を採用した。
- VB.NET版で安定性を確認するまで、C#版へこの文字コード方式を反映しない。
- C#版にある`DismissDialog`、`Screenshot`、`ExportSheetToJson`、`GetRibbonXml`、`SetRibbonXml`はVB.NET版では未実装。
