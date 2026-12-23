# VbaDoctorVB 全機能コードレビュー

- 実施日: 2026-12-23
- 対象: 現在の作業ツリー（過去に実装した全機能と、前回レビュー後の未コミット修正を含む）
- 方法: 静的コードレビュー、`dotnet build`、Officeを起動しないJSON-RPC検証の既存結果を確認
- 制約: Excel / Accessを起動する実動作試験は、プロジェクト規約に従い実施していない

## 結論

VBAソースの安全適用、リボンXML置換、所有PIDの限定、セル数制限など、重要な安全策は実装されている。一方、Excelプロセスの復旧、マクロ実行のCOMスレッド、マクロ有効化の既定値にHigh相当の問題がある。これらを解消するまで、未保存ブックを伴う障害復旧と、信頼できないブックのオープン、長時間マクロの非同期実行は安全とは判断しない。

## 指摘事項

### High 1: 障害後に保持したExcelがサーバー終了時に無条件終了される

対象: `src/VbaDoctorVB/WorkerProcessClient.vb:232-250`, `:525-535`

Workerタイムアウト時は、未保存作業を保護するためWorkerだけを終了し、所有Excelを`RecoverExcel`へ委ねる設計になっている。しかし、その後MCPサーバーが終了して`DisposeAsync`へ進むと、`StopCoreAsync`はWorkerが停止済みでも`TerminateOwnedOfficeProcesses()`を無条件に呼ぶ。`KillEvenWithOpenWorkbooks`の確認を経ず、保持したExcelと未保存内容を失う可能性がある。

推奨:

- Worker停止後のExcelは、明示的な`RecoverExcel(KillEvenWithOpenWorkbooks=True)`以外では終了しない。
- 通常停止と異常停止後の復旧状態を分け、異常停止時はPIDと手動復旧手順を返す。

### High 2: `RunMacro`がExcel COMを別のThreadPoolスレッドから操作する

対象: `src/VbaDoctorVB.Worker/ExcelComService.vb:1318-1376`, `src/VbaDoctorVB.Worker/Program.vb:13-18`

Excel COMオブジェクトはWorkerのSTAメインスレッドで生成されるが、`RunMacro`は`Task.Run`内から同じ`_excelApplication`を呼び出す。マクロ継続中もメインループは別コマンドを受けられるため、同一Excel COMへ複数スレッドから同時アクセスする状態になる。COM呼び出し拒否、ハング、状態破損の原因になる。

推奨:

- Excel COM操作を単一STAスレッドへ直列化する。
- 非同期マクロが必要なら、専用STA実行キューまたはマクロ専用Workerに分離し、実行中は同一Excelへの操作を拒否する。
- 完了済み結果と待機ハンドルを破棄し、結果辞書を無制限に増やさない。

### High 3: `OpenWorkbook`が既定で全マクロを有効化する

対象: `src/VbaDoctorVB/McpServer.vb:408-417`, `src/VbaDoctorVB.Worker/Program.vb:50-55`, `src/VbaDoctorVB.Worker/ExcelComService.vb:81-94`

`EnableMacros`を省略すると`True`になり、`AutomationSecurity=1`（Low）でブックを開く。信頼できないブックの`Workbook_Open`等が明示的な同意なしに実行され得る。自動化ツールの既定値として危険である。

推奨:

- MCPとWorkerの既定値をともに`False`へ変更する。
- `True`は明示指定時だけ許可し、ツール説明とREADMEに副作用を明記する。

### Medium 1: `OpenWorkbook`が外部リンク更新を明示的に無効化していない

対象: `src/VbaDoctorVB.Worker/ExcelComService.vb:93`

`Workbooks.Open`へ`UpdateLinks:=0`を渡していない。Excel設定やブック内容により、外部リンクへの接続・更新・プロンプトが発生する可能性がある。

推奨: 通常の自動化オープンでは`UpdateLinks:=0`を明示し、必要ならリンク更新を別の明示オプションにする。

### Medium 2: `CloseFile`失敗時にも管理対象からブックを削除する

対象: `src/VbaDoctorVB.Worker/ExcelComService.vb:150-160`

`Workbook.Close`が保存失敗やCOMエラーを返しても、`Finally`でCOM参照を解放し、辞書から削除する。その後は再試行や状態確認ができず、最後の1冊ならExcel終了処理にも進み得る。

推奨: Close成功後だけ辞書から削除する。失敗時は管理状態を保持し、呼び出し側へ回復可能なエラーを返す。

### Medium 3: VBAコンパイル失敗が`Success=True`で返る

対象: `src/VbaDoctorVB.Worker/ExcelComService.vb:1417-1450`

コンパイラが失敗した場合も例外時も、レスポンスの`Success`が常に`True`である。`Status=Error`だけを見ない呼び出し側は成功と誤認する。

推奨: コンパイル不成功時と例外時は`Success=False`にし、MCPの`isError`との意味も統一する。

### Medium 4: 世代復元が確認後の同時変更を上書きし得る

対象: `src/VbaDoctorVB/WorkbookVersionStore.vb:118-137`

現在版のバックアップ後、復元用一時ファイルを作成して`File.Replace`するまでに対象が変更されても、置換直前の同一性確認がない。別プロセスの更新を上書きする狭い競合窓がある。復元後ハッシュ確認は復元元との一致だけを確認するため、競合消失は検知できない。

推奨: 現在版のハッシュを保持し、置換時に退避された実ファイルのハッシュを照合する。競合時は退避ファイルを戻し、復元用コピーを保持する。

### Medium 5: 不完全な管理ブロックで`.gitattributes`後半を削除する

対象: `src/VbaDoctorVB/VbaGitAttributes.vb:91-109`

管理ブロックのBEGINがありENDが欠落している場合、BEGIN以降の全行を管理対象として削除し、そのまま書き戻す。ユーザー独自ルールを失う可能性がある。

推奨: BEGIN/ENDの対応を先に検証し、不正な場合は変更せずエラーにする。

### Medium 6: VBAソース出力が途中失敗時に部分更新を残す

対象: `src/VbaDoctorVB.Worker/ExcelComService.vb:1118-1195`

`SyncToSource`は出力先へモジュールを1件ずつ直接上書きする。途中でVBE Exportや文字コード変換が失敗すると、一部だけ新しく、一部は古い状態のディレクトリが残る。

推奨: 一時ディレクトリへ全件出力・検証後、ファイル単位またはディレクトリ単位で反映する。失敗時は既存ソースを変更しない。

### Medium 7: 一時出力ビルドが古いWorkerを同梱し得る

対象: `src/VbaDoctorVB/VbaDoctorVB.vbproj:21-28`

`CopyWorkerOutput`がWorker出力を`bin\$(Configuration)\net10.0-windows`へ固定している。`BaseOutputPath`等を指定したビルドでは、そのビルドで生成したWorkerではなく通常`bin`に残った古いWorkerを親出力へコピーし得る。前回のJSON-RPC検証でも再現し、手動コピーで回避した。

推奨: ProjectReferenceのターゲット出力を参照するか、Workerと親で同じ出力プロパティを使う。

### Low 1: 完了済みマクロ結果と待機オブジェクトが解放されない

対象: `src/VbaDoctorVB.Worker/ExcelComService.vb:1325-1386`

`_macroResults`から完了結果を削除する経路がなく、`ManualResetEventSlim`も破棄されない。長時間稼働でメモリとハンドル相当の資源が増える。

推奨: 結果取得後または保持期限後に削除し、待機オブジェクトを確実に破棄する。

### Low 2: CP932とBOMなしUTF-8の自動判定には原理的な曖昧さがある

対象: `src/VbaDoctorVB/VbaSourceEncoding.vb`

厳格UTF-8として解釈可能なCP932バイト列はUTF-8と判定され得る。通常の日本語ソースでは頻度は高くないが、誤判定時は文字化けした内容を取り込む可能性がある。

推奨: `.gitattributes`や明示オプションを優先し、自動判定結果と選択理由をレスポンスに含める。

## 機能別確認結果

| 機能群 | 判定 | 主な確認内容 |
|---|---|---|
| MCP / stdio | 概ね良好 | 標準出力はJSON-RPC用途に限定。ツール名・引数はPascalCase。 |
| Worker / PID管理 | 要修正 | 所有PIDのみ扱う点は良好。異常停止後のExcel無条件終了がHigh。 |
| ブック開閉 | 要修正 | 既存Excelへ接続しない。同名別パス競合を拒否。マクロ既定値、外部リンク、Close失敗処理に問題。 |
| セル範囲読書き | 良好 | 10000セル制限、二次元配列検証、COM解放を確認。 |
| シートJSON出力 | 良好（未実機） | `MaxCells`と`MaxScannedCells`を分離し、走査上限と打切り理由を返す。 |
| VBAソース安全適用 | 良好（未実機） | 作業コピー、強制マクロ無効、失敗時非保存、ハッシュ付き競合検知を確認。 |
| VBAソース出力 | 要改善 | 文字コード変換と孤立ファイル報告は良好。部分更新が残る。 |
| VBA直接編集 | 注意 | 操作自体は明確だが、公開APIは開いている実ブックを直接変更するため自動保存しない点を利用側が理解する必要がある。 |
| マクロ実行 | 要修正 | 別スレッドCOM操作がHigh。結果保持にも資源管理課題。 |
| VBAコンパイル / ダイアログ | 要修正 | 所有PID限定・既知ダイアログ限定は良好。失敗の成功扱いを修正すべき。 |
| リボンXML | 良好（未実機） | XML・文字コード・パス検証、事前世代保存、置換時競合復旧を確認。 |
| ブック世代管理 | 要修正 | ハッシュ検証、Git管理外保存、衝突しにくい名前は良好。復元時競合窓がある。 |
| Git属性 / 文字コード | 要修正 | 標準ルールは妥当。不完全マーカー時の削除が危険。 |
| ビルド / 配置 | 要修正 | 通常ビルドは成功。カスタム出力時のWorker取り違えがある。 |
| Access | 未実装 | 現状の公開機能はExcel中心。AccessVBOMを変更するコードは確認されない。 |

## テスト状況と残存リスク

- テストプロジェクトは存在しない。
- 通常の`dotnet build VbaDoctorVB.sln`は前回確認時に警告0・エラー0。
- Officeを起動しないJSON-RPC検証では、`MaxScannedCells=0`の入力拒否を確認済み。
- Excel / VBE / リボン / マクロの実動作は未検証。High修正後、ユーザーが許可した場合のみ、専用の使い捨てブックで手動スモークテストを行う。

## 推奨対応順

1. 異常停止後のExcel無条件終了を止める。
2. `RunMacro`を単一STA実行モデルへ変更する。
3. `EnableMacros`の既定値をFalseへ変更する。
4. Mediumを、ブックデータ消失に近い順（復元競合、Close失敗、Git属性、外部リンク、コンパイル結果、ソース出力、ビルド構成）に修正する。
5. Lowと自動テスト整備を行う。

## 対応結果（2026-12-23）

- High 1: 対応済み。Worker停止済みの場合に所有Officeを終了しない。Worker稼働中でも開いたブックがあれば`StopComWorker`を拒否し、明示的な`RecoverExcel`へ委ねる。
- High 2: 対応済み。`RunMacro`をWorkerのSTAメインスレッド上の同期実行へ変更し、Excel COMの並行操作を廃止した。`Timeout`と`DoctorTimeout`の短い方を親側の上限とする。
- High 3: 対応済み。MCPとWorkerの`EnableMacros`既定値をともに`False`へ変更した。
- Medium 1: 対応済み。`Workbooks.Open`へ`UpdateLinks:=0`を指定した。
- Medium 2: 対応済み。`Workbook.Close`成功後だけ管理辞書から削除するようにした。
- Medium 3: 対応済み。コンパイル不成功と例外を`Success=False`で返すようにした。
- Medium 4: 対応済み。世代復元時に置換直前の実ファイルを退避・照合し、競合または検証失敗時は元へ戻すようにした。
- Medium 5: 対応済み。管理ブロックのBEGIN/ENDを事前検証し、不完全な場合は`.gitattributes`を変更しない。
- Medium 6: 対応済み。全ソースを一時領域へ出力後に反映し、反映途中の失敗はバックアップからロールバックする。
- Medium 7: 対応済み。`CopyWorkerOutput`が`BaseOutputPath`を尊重し、同じビルドのWorker出力をコピーするようにした。
- Low 1: 対応済み。バックグラウンド待機オブジェクトを廃止し、保持するマクロ結果を直近100件に制限した。
- Low 2: 未対応。文字コードの原理的な曖昧さは、明示指定を含むインターフェース設計が必要なため、別途扱う。

検証:

- `dotnet build VbaDoctorVB.sln -p:BaseOutputPath=obj\review-final\`: 警告0、エラー0。
- カスタム出力先の親プロジェクト配下に、同じビルド時刻のWorker一式がコピーされることを確認した。
- Officeを起動しないJSON-RPC確認で、Worker未起動時の`StopComWorker`が`WorkerNotRunning`を返し、`OfficeProcessIds=[]`のまま終了することを確認した。
- 実行中の通常出力`VbaDoctorVB.exe`はファイルロック中のため、通常出力先への再配置だけは未実施。
- Excel / Accessは起動していない。
