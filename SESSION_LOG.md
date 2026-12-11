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
