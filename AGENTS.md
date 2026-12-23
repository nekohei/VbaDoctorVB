# AGENTS.md

## Project

VbaDoctorVB is a VB.NET / .NET 10 Windows MCP server for Excel and Access VBA automation. It is an independent experimental implementation inspired by the C# VbaDoctor project.

## Boundaries

- Keep this repository independent from the C# VbaDoctor repository.
- Do not modify sibling repositories while working here.
- Target Windows x64 and `net10.0-windows`.
- Use MCP over stdio. Never write logs or diagnostics to standard output.
- Expose only PascalCase tool names and arguments.

## VB.NET conventions

- Keep `Option Explicit On`, `Option Infer On`, and `Option Strict On` by default.
- Isolate Office COM late binding in narrowly scoped files or projects that explicitly use `Option Strict Off`.
- Use `Async Function`; avoid `Async Sub` except for framework-required event handlers.
- Keep cleanup and COM release behavior explicit.

## Office safety

- Never attach to arbitrary existing Office processes by default.
- Record the PIDs of Office processes created by VbaDoctorVB.
- Terminate only owned PIDs.
- Keep Office COM work in a child Worker process.
- Prefer VBA source-file workflows over long interactive VBE operations.
- Do not enable or modify AccessVBOM settings.

## Build and verification

```powershell
dotnet build VbaDoctorVB.sln
```

Use JSON-RPC lines over stdin for protocol smoke tests. Do not launch Excel or Access in automated tests unless explicitly requested.

## Documentation policy

- Keep `README.md` as the primary Japanese user documentation.
- Keep the secondary English documentation in `README.en.md`.
- Record durable implementation history and design decisions in `docs/development-history.md`.
- Record code-review scope, checks, findings, and unverified areas in dated files under `docs/reviews/`.
- Keep detailed session notes in local `SESSION_LOG.md`; do not commit that file.
- Never put secrets, credentials, private connection strings, or unnecessary machine-specific details in committed documentation.
