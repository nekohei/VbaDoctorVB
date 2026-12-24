# VbaDoctorVB

日本語 | [English](README.en.md)

VbaDoctorVBは、ExcelおよびAccessのVBA自動化を目的とした、VB.NET製のローカルMCPサーバーです。既存のC#版VbaDoctorを置き換えるものではなく、VB.NETらしい実装を検証する独立プロジェクトとして開発しています。

## 動作要件

- Windows x64
- .NET 10 SDK
- Excel COMツールを使う場合はMicrosoft Excel

## ビルド

```powershell
dotnet build VbaDoctorVB.sln
```

## 実行

```powershell
dotnet .\src\VbaDoctorVB\bin\Debug\net10.0-windows\VbaDoctorVB.dll
```

サーバーは標準入力から1行1件のJSON-RPC要求を読み取り、標準出力へ応答します。MCPストリームを壊さないよう、診断情報は標準エラーへ出力します。

## 現在のMCPツール

- `ServerStatus`: サーバー、VB.NETランタイム、OS、プロセスIDを返します。
- `StartComWorker`: 所有するCOM Worker子プロセスを起動し、JSON Lines通信を確認します。
- `ComWorkerStatus`: 所有するCOM Workerの状態を確認します。
- `StopComWorker`: 所有するCOM Workerを正常終了します。
- `OpenWorkbook`: VbaDoctorVB専用の新規Excelプロセスでブックを開きます。
- `ListOpenFiles`: 所有Excelで開いているブックを列挙します。
- `CloseFile`: 所有ブックを閉じ、必要に応じて保存します。
- `ExcelProcessStatus`: 所有Excel PIDと開いているブックを報告します。
- `RecoverExcel`: Worker障害後の所有Excelを確認し、明示指定時のみ終了します。
- `ListVbaModules`: 開いているExcelブックのVBAコンポーネントを列挙します。
- `GetRangeValues`: 最大10,000セルを2次元JSON配列として読み取ります。
- `SetRangeValues`: 最大10,000セルへ2次元JSON配列を書き込みます。自動保存はしません。
- `ExportSheetToJson`: ワークシートの`UsedRange`を、数式、表示文字列、結合情報などを含むAI読解向けJSONとして出力します。出力件数は`MaxCells`、走査件数は`MaxScannedCells`で制限します。
- `GetVbaCode`: VBAコンポーネントのコードを取得します。
- `SetVbaCode`: VBAコンポーネントのコードを置換します。
- `AddVbaModule`: 標準モジュールまたはクラスモジュールを追加します。
- `RemoveVbaModule`: ドキュメントモジュール以外のVBAコンポーネントを削除します。
- `CheckDialog`: 所有Excelが表示しているネイティブダイアログを報告します。
- `DismissDialog`: 所有Excelに属するダイアログだけを検証し、指定ボタンを押して任意のEditへ文字を設定します。
- `Screenshot`: 所有Excelプロセスの可視・非最小化メインウィンドウをPNGとして保存します。PrintWindowが失敗した場合は、接続モニタごとにウィンドウとの交差領域を撮影し、複数モニタと負座標を扱います。フォールバック撮影は画面上に重なる他ウィンドウも写る場合があります。
- `RunMacro`: Excel VBAマクロをWorkerのSTAスレッドで同期実行します。`Timeout`または`DoctorTimeout`超過時はWorkerだけを終了します。
- `GetMacroResult`: 互換性のため、保存された直近のマクロ実行結果をRequest IDで返します。
- `CompileVbaProject`: UI Automationを優先し、SendKeysをフォールバックとしてVBAプロジェクトをコンパイルします。
- `SyncToSource`: VBAコンポーネントをVBEへ手動インポート可能なCP932ソースとして出力します。
- `SyncFromSource`: VBAソースを作業コピーへ適用し、安全確認後に対象ブックを置換します。
- `ApplyVbaSourceToWorkbook`: VBAソースを既存ブックへ適用します。
- `CreateWorkbookFromVbaSource`: VBAソースから新しい`.xlsm`を作成します。既存ファイルは上書きしません。
- `GetRibbonXml`: Excelを起動せず、Officeパッケージ内のRibbon XMLを読み取ります。
- `SetRibbonXml`: Ribbon XMLを検証して置換し、置換前にブックをローカル履歴へ退避します。
- `SyncRibbonToSource`: Ribbon XMLを元のバイト列と文字コードを保って`<source>/ribbon`へ出力します。
- `SyncRibbonFromSource`: マニフェストで管理されたRibbon XMLを検証してブックへ戻します。
- `CheckEncoding`: VBAソースの文字コードとCP932変換可否を検査します。
- `CheckVbaGitAttributes`: VBA用`.gitattributes`規則を確認します。
- `EnsureVbaGitAttributes`: 無関係な行を保持しながらVBA用`.gitattributes`規則を作成・更新します。
- `CreateWorkbookVersion`: 保存済みブックをローカル世代管理へコピーします。
- `ListWorkbookVersions`: 保存されているローカル世代を列挙します。
- `RestoreWorkbookVersion`: 現在のブックを退避してから指定世代を復元します。

公開するツール名と引数名はPascalCaseです。

## Excel COMの安全設計

Excel COM操作は子Worker内だけで実行します。VbaDoctorVBは新しいExcelプロセスを起動し、任意の既存Excelプロセスには接続しません。WorkerはExcel生成直後にPIDを親へ通知し、親はPID、プロセス名、起動時刻を記録してPID再利用による誤操作を防ぎます。

`OpenWorkbook`の`EnableMacros`は既定で`False`であり、Officeの自動化セキュリティをマクロ強制無効へ設定します。マクロを有効にする場合だけ明示的に`True`を指定してください。ソース同期・適用処理もマクロを強制無効にしてブックを開きます。通信障害やタイムアウト時はWorkerだけを終了し、未保存作業の可能性があるExcelは明示的な`RecoverExcel`に委ねます。`StopComWorker`も、開いているブックがある場合は停止を拒否します。

VBA操作にはExcel側で通常の「VBAプロジェクト オブジェクト モデルへのアクセスを信頼する」設定が必要です。VbaDoctorVB自身はこの設定を変更しません。

## VBAソース管理

`SyncToSource`は`.bas`、`.cls`、`.frm`、`.dcm`をCP932＋CRLFで保存し、UserFormの`.frx`はバイナリのまま扱います。ブックに存在しない既存ソースは削除せず、`orphaned`として報告します。

標準の`.gitattributes`では`working-tree-encoding=CP932`を使用します。作業ツリーではVBEへ直接インポートできるCP932を維持し、GitインデックスではUTF-8として保存します。CP932で表現できない文字は、VBEへ渡す前に拒否します。

`SyncFromSource`と`ApplyVbaSourceToWorkbook`は、対象ブックが開いていないことを確認し、同じディレクトリの作業コピーへ変更を適用します。コミット直前にロック、サイズ、更新日時、SHA-256を再確認し、競合時は元ブックを変更しません。

## Ribbon XML管理

Ribbonソースは次の構成で保存します。

```text
src/ribbon/
  .gitattributes
  ribbon-manifest.json
  customUI/customUI.xml
  customUI14/customUI14.xml
```

`SyncRibbonToSource`は元のXMLバイト列を作業ツリーへ保存し、文字コード、BOM、改行、SHA-256をマニフェストへ記録します。`SyncRibbonFromSource`は文字コードとBOMの一致を確認し、既存のパッケージエントリだけを置換します。新しいRibbonパーツの追加は、リレーションシップや`[Content_Types].xml`の変更が必要になるため対象外です。

## ブックのローカル世代管理

ブック本体は`<repository>/.vba-doctor/versions`へ保存され、このディレクトリはGit管理外になります。保存名は次の形式です。

```text
MyWorkbook_20261214-153045-123.xlsm
```

ディスクへ保存済みの状態だけが対象です。未保存のExcel変更は記録されません。対象ブックが開いている、またはロックされている場合は復元を拒否します。

## 開発記録

- 重要な開発履歴と設計判断: [docs/development-history.md](docs/development-history.md)
- コードレビュー記録: [docs/reviews/](docs/reviews/)
