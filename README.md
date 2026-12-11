# VbaDoctorVB

VbaDoctorVB is an experimental VB.NET implementation of a local MCP server for Excel and Access VBA automation.

The existing C# VbaDoctor remains the production reference implementation. This repository starts independently from a small MCP-over-stdio foundation and will grow in VB.NET-native form.

## Requirements

- Windows x64
- .NET 10 SDK
- Microsoft Office for future COM integration

## Build

```powershell
dotnet build VbaDoctorVB.sln
```

## Run

```powershell
dotnet .\src\VbaDoctorVB\bin\Debug\net10.0-windows\VbaDoctorVB.dll
```

The server reads one JSON-RPC request per line from standard input and writes responses to standard output. Diagnostic output must go to standard error so that the MCP stream remains valid.

## Current MCP tool

- `ServerStatus`: returns the server version, VB.NET runtime, operating system, and process ID.

Tool names and public arguments use PascalCase.
