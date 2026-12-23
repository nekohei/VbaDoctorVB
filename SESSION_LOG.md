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

## 2026-12-15: ExpOrderVBAでの初回Excel実機テスト

### 目的

- `ExpOrderVBA`を実験対象として、VB.NET版VbaDoctorのExcel COMと`SyncToSource`を実機検証する。
- このセッションでは「VbaDoctor」をVB.NET版、「C#版」を従来のC#実装として区別した。
- C#版のMCPツールは検証に使用しない方針を確認した。

### 実施内容と結果

- VB.NET版をMCP over stdioで直接起動し、`ServerStatus`で次を確認した。
  - `server_name`: `vba-doctor-vb`
  - `version`: `0.1.0`
  - `language`: `VB.NET`
  - framework: `.NET 10.0.16`
- 対象ブックとして、更新日時が2024年12月5日09:35の次のファイルを使用した。
  - `C:\Users\1784\Source\Repos\VBA\Excel\ExpOrderVBA\bin\輸出依頼_20241204.xlsm`
- サンドボックス内からの最初の`SyncToSource`は、WorkerでExcel COMを生成する際に次のエラーとなった。
  - `Cannot create ActiveX component.`
- ユーザー承認後、同じVB.NET版VbaDoctorを通常のWindowsユーザー環境で起動して再実行し、`SyncToSource`に成功した。
- `ExpOrderVBA\src`へ43コンポーネントを出力した。
  - 標準モジュール: 14ファイル
  - ドキュメントモジュール: 25ファイル
  - UserForm: 4ファイル
  - UserForm付属の`.frx`: 4ファイル
- `orphaned`は0件だった。
- `CheckEncoding`で全テキストソースが`cp932`、全ファイルが`cp932_safe=true`、全体が`all_safe=true`であることを確認した。
- 実機テスト後も、VbaDoctorが所有するExcelプロセスは残留しなかった。

### 判明事項

- `SyncToSource`は実ブックに対して正常動作し、CP932ソースとUserFormバイナリを出力できた。
- 制限されたサンドボックスではExcel COM生成に失敗するが、通常の対話型Windowsユーザー環境では成功する。
- `ExpOrderVBA`の既存`.gitattributes`はUTF-8指定であり、`CheckVbaGitAttributes`は`compliant=false`を返した。
- 今回は依頼範囲外のため、`.gitattributes`は変更していない。
- VbaDoctor側の改善候補として、Excel COMを利用できない環境を事前診断し、構造化された分かりやすいエラーを返す案がある。今回はコード変更していない。

### Codex MCP設定

- ユーザー共通の`C:\Users\1784\.codex\config.toml`が、C#版VbaDoctorを`mcp_servers.vbadoctor`として登録していたことを確認した。
- C#版の登録とC#版固有のツール承認設定を削除し、VB.NET版をユーザー共通MCPとして登録した。

```toml
[mcp_servers.vbadoctor]
command = 'C:\Users\1784\Source\Repos\VBnet\VbaDoctorVB\src\VbaDoctorVB\bin\Debug\net10.0-windows\VbaDoctorVB.exe'
cwd = 'C:\Users\1784\Source\Repos\VBnet\VbaDoctorVB'
```

- `codex mcp list`でVB.NET版のパス、`cwd`、`enabled`を確認した。
- 設定反映後のMCP再接続は、VS Codeの再起動後に確認する。

### ExpOrderVBA側の変更

- `src`を対象ブックの内容で置き換え、テキストソースをCP932とした。
- `.vscode/settings.json`のVBAファイル関連付けを、VB.NET用の`vb`から導入済みVBA拡張の`vba`へ変更した。
- `files.encoding = "shiftjis"`は維持した。
- 作業開始前から存在した`bin`内の旧ブック5件の削除には触れていない。

### 次回の確認事項

1. VS Code再起動後、接続済み`mcp__vbadoctor`が`ServerStatus`でVB.NET版を返すことを確認する。
2. MCPツールとしての`SyncToSource`が、手動JSON-RPCを使わずExcel COMを実行できることを確認する。
3. `ExpOrderVBA`の`.gitattributes`をCP932運用へ変更するか、ユーザーの指示を得て決定する。
4. 必要に応じて、Excel COM利用不可時の事前診断と構造化エラーをVbaDoctorへ追加する。

## 2026-12-15: ExpOrderVBA反映試験で判明したVBE操作の改善

### 判明した問題

- `ConfirmKnownVbeDialogs=False`でドキュメントモジュールを更新すると、既知のVBEプロジェクトリセット確認が残り、未知ダイアログ扱いにもならずWorkerがタイムアウトした。
- `CompileVbaProject`はコンパイル結果の`Dialogs` JsonArrayを別のJsonObjectへそのまま追加し、`The node already has a parent.`で応答生成に失敗した。
- `OpenWorkbook(EnableMacros=False)`はExcelの現在のAutomationSecurityを継承しており、マクロ無効を強制していなかった。
- VBA直接更新ツールとソース同期ツールの一部で、Worker待機時間を`DoctorTimeout`から指定できなかった。

### 改善

- `CompileVbaProject`の`Dialogs`を`DeepClone`して返すようにした。
- `OpenWorkbook`は`EnableMacros=False`で`msoAutomationSecurityForceDisable`を明示設定するようにした。
- `SyncToSource`、`SyncFromSource`、`ApplyVbaSourceToWorkbook`はブックをマクロ強制無効で開くようにした。
- `SetVbaCode`、`AddVbaModule`、`RemoveVbaModule`に`ConfirmKnownVbeDialogs`と`DoctorTimeout`を追加し、既知のリセット確認を既定で承認するようにした。
- ソース同期・適用・新規作成ツールにも`DoctorTimeout`を追加した。
- `ApplyVbaSourceToWorkbook`の`UseAsciiTempPath=True`には`CloseAfterApply=True`が必要であることをツール説明へ明記した。

### 安全な実機確認手順

- 対象ブックは先に`OpenWorkbook(EnableMacros=False)`で開く。
- 変更対象だけのソースフォルダから`ApplyVbaSourceToWorkbook(CloseAfterApply=False, ConfirmKnownVbeDialogs=True)`で反映する。
- `CompileVbaProject`成功後に限り`CloseFile(Save=True)`で保存する。
- 失敗時は`CloseFile(Save=False)`または`RecoverExcel`で未確認の変更を破棄する。

### 検証結果

- 接続中のMCPサーバーが通常のDebug出力をロックしていたため、一時出力先へビルドした。
- `dotnet build VbaDoctorVB.sln -p:BaseOutputPath=<一時出力先>`: 0 warning / 0 error。
- JSON-RPCスモークテストで、対象7ツールのスキーマに`DoctorTimeout`と必要な`ConfirmKnownVbeDialogs`が公開されることを確認した。
- 改修版VbaDoctorVBを別プロセスで起動し、ExpOrderVBAに対して次を確認した。
  - `OpenWorkbook(EnableMacros=False)`: 成功
  - `Sheet06`のみの`ApplyVbaSourceToWorkbook`: 成功
  - `CompileVbaProject`: `Status=Ok`、`Method=UIAutomation`、`DialogDetected=False`
  - `CloseFile(Save=True)`: 成功
  - 終了後の所有Excelプロセス数・開いているブック数: 0
- JSON-RPC試験ハーネスでは標準入出力をUTF-8と明示する必要があることも確認した。
- 接続中のMCP親プロセスとWorkerを、所有Excelがないことを確認して停止し、実機検証済みの親`VbaDoctorVB.dll`とWorker一式を通常のDebug実行先へ反映した。次回MCP接続から改修版が有効になる。

## 2026-12-15: コンパイル前のVBE初期化と既コンパイル済み判定

- ブックを開いた直後に`Application.VBE`へアクセスすると、VBAプロジェクトが未初期化のため`0x800A03EC`を返す場合があることを確認した。
- `CompileVbaProject`内で先に`VBProject.VBComponents.Count`を読み取り、VBEを初期化してからコンパイルするようにした。
- VBE操作の準備に失敗した場合は、汎用エラーではなく`Stage`、`ErrorCode`、`ExceptionType`を含む構造化結果を返すようにした。
- `CompileVbaProject`は無効なコンパイルメニューを正常な既コンパイル済み状態として扱い、`Status=Ok`、`Reason=AlreadyCompiled`を返すようにした。
- メニュー状態が取得後に変化する競合も、`ElementNotEnabledException`またはCOM例外後の無効状態を再確認して同様に扱う。
- 一時出力先へのビルドは0 warning / 0 errorだった。
- `輸出依頼_20261215.xlsm`をマクロ無効で開き、事前の`ListVbaModules`なしで`CompileVbaProject`が`Status=Ok`、`Method=UIAutomation`、ダイアログなしとなることを確認した。
- 検証済みWorkerを通常のDebug実行先へ反映し、接続中MCPのWorkerを再起動した後も同じ結果を確認した。ブックは`Save=False`で閉じ、所有Excelプロセスの残留は0だった。

## 2026-12-15: Excelセル範囲の読み書き

- `GetRangeValues`を追加し、開いているブックの指定シート・アドレスを2次元JSON配列として取得できるようにした。
- `SetRangeValues`を追加し、指定範囲へ2次元JSON配列を書き込めるようにした。書込み時に自動保存は行わない。
- 誤操作と巨大応答を防ぐため、1回の操作を最大10,000セルに制限した。
- 書込み値は文字列、数値、真偽値、`null`に限定し、対象範囲と配列の行列数が一致しない場合はエラーにする。
- 一時出力先へのビルドは0 warning / 0 errorだった。
- テスト専用ブックの`Sheet1!A1:C2`へ文字列・数値・真偽値・`null`を書き込み、`GetRangeValues`で同じ値を読み戻せることを確認した。
- `CloseFile(Save=False)`後に再度開くと`A1:C2`がすべて空欄であり、`SetRangeValues`が自動保存しないことを確認した。
- 試験終了後の所有Excelプロセスと開いているブックは0だった。
- 接続中の旧Workerと親MCPプロセスを、所有Excelがないことを確認して停止し、検証済みの親・Workerバイナリを通常のDebug実行先へ配備した。新ツール定義の再読込みにはVS Codeの再起動が必要。

## 2026-12-16: ExpOrderVBA改修セッション終了

- 作業ブックは`ExpOrderVBA/bin/輸出依頼_20261215.xlsm`。元の`輸出依頼_20241204.xlsm`は`bin/old`へ退避した。
- `Sheet06`へCurrency変換・乗算の保存前検証を追加し、入力値が範囲外の場合はDB更新処理へ進む前に対象セルを示して中止するようにした。
- 実ブックへの反映とVBAコンパイルをVB.NET版VbaDoctorで確認した。DB処理および実運用の保存マクロは実行していない。
- VbaDoctorへ`GetRangeValues`と`SetRangeValues`を追加し、テスト専用ブックで読取り、書込み、`Save=False`による破棄を確認した。
- 検証済みバイナリは通常のDebug実行先へ配備済み。MCP親プロセスを停止しているため、次回利用前にVS Codeを再起動して再接続する。

# 2026-12-18 Target workbook concurrency safety

- `SyncFromSource` and `ApplyVbaSourceToWorkbook` now fail fast when the target workbook is already open or locked.
- VBA changes are prepared in a same-directory working copy instead of directly modifying the target.
- Immediately before commit, the target is checked again for an external lock and compared with its initial size, last-write time, and SHA-256 hash.
- If the target is opened or changed during processing, the original remains untouched and the response reports the conflict plus the retained working-copy path when available.
- Safe commit requires `CloseAfter=true` / `CloseAfterApply=true`.
- Release solution build and Debug Worker build completed with 0 warnings and 0 errors.
- An exclusive-lock smoke test returned `Success=false` / `target_already_open`, left the target hash unchanged, and started no Excel process.

## 2026-12-18: Ribbon XML source management

- Added `GetRibbonXml` and `SetRibbonXml` for existing `customUI/customUI.xml` and `customUI14/customUI14.xml` package entries without starting Excel.
- Added `SyncRibbonToSource` and `SyncRibbonFromSource`.
- Ribbon source is stored below `<source>/ribbon` while retaining package-shaped `customUI` / `customUI14` subdirectories.
- Export preserves the original XML bytes in the working tree and records encoding, BOM, line ending, and SHA-256 in `ribbon-manifest.json`.
- A scoped `ribbon/.gitattributes` keeps non-UTF-8 XML in its workbook encoding in the working tree while Git stores normalized UTF-8 text.
- Import verifies well-formed XML, supported package paths, source containment, and manifest encoding/BOM consistency.
- Ribbon updates replace existing entries only; creating new custom UI parts and their package relationships remains out of scope.
- `SetRibbonXml` and `SyncRibbonFromSource` create a local workbook version before replacement and reject open or locked workbooks. `CloseIfOpen=True` can save and close a workbook owned by VbaDoctorVB first.
- A synthetic `.xlsm` ZIP fixture verified tool registration, UTF-8 Japanese XML reading, byte-identical source export, manifest/Git attribute generation, source import, automatic version backup, direct XML replacement, and malformed XML rejection without launching Excel.
- A temporary-output build completed with 0 warnings and 0 errors. After confirming that the connected old MCP had no Worker or owned Excel process, it was stopped and the normal Debug output was rebuilt successfully with 0 warnings and 0 errors.

## 2026-12-21: Worksheet JSON export

- Added `ExportSheetToJson` with the C# tool's PascalCase contract.
- The tool accepts either `FilePath` or `WorkbookName`, selects a sheet by name or 1-based index, and supports optional empty cells, formulas, displayed text, merge information, `MaxCells`, and close-after-read behavior.
- `FilePath` opens the workbook with macros force-disabled. `CloseAfterRead` closes only a workbook opened by that call and never closes a workbook that was already owned and open.
- `UsedRange.Value2` and formulas are retrieved in bulk to reduce COM calls. Per-cell COM access is limited to displayed text and merge information when requested.
- Response keys use PascalCase. Error-looking displayed text is marked with `IsError` and `ErrorText` to make Excel error cells easier to identify.
- A temporary-output solution build completed with 0 warnings and 0 errors.
- JSON-RPC smoke tests confirmed the published schema and rejected `MaxCells=0`, `SheetIndex=0`, and calls missing both workbook selectors without starting Excel.
- Excel was not launched because no explicit real-Excel test permission was given.
- Two connected old MCP parent processes had no Worker children or owned Excel processes, so they were stopped and the normal Debug output was rebuilt successfully with 0 warnings and 0 errors.
