# Claude Code HCL/Domino Skill

A comprehensive LotusScript and HCL Domino reference skill for [Claude Code](https://claude.ai/code), designed to help AI assistants write correct LotusScript code for Domino web applications.

## Why This Exists

Claude (and most LLMs) frequently confuse LotusScript with Visual Basic — they look similar but have critical differences that produce broken code. This skill provides Claude Code with accurate reference material for:

- LotusScript language syntax (distinct from VBA)
- HCL Domino backend object model
- Modern Domino 10-14 features (DQL, JSON, HTTP)
- Web agent patterns for building Domino-based web APIs

## Skill Files

| File | Description |
|------|-------------|
| [SKILL.md](lotusscript/SKILL.md) | Main entry point — LotusScript vs VBA differences, backend-only scope, web agent essentials, common gotchas |
| [syntax-fundamentals.md](lotusscript/syntax-fundamentals.md) | Data types, control flow, error handling, strings, arrays, Lists, classes, the Evaluate function |
| [domino-object-model.md](lotusscript/domino-object-model.md) | Backend class hierarchy — NotesSession, NotesDatabase, NotesDocument, NotesView, and more |
| [domino-modern-features.md](lotusscript/domino-modern-features.md) | Domino 10-14 additions — DQL, JSON classes, NotesHTTPRequest, LS2J, MIME handling |
| [web-agent-patterns.md](lotusscript/web-agent-patterns.md) | Web agent patterns — CGI variables, JSON APIs, CRUD operations, RESTful routing, authentication |

## Installation

### Claude Code (Personal Skills)

Copy the `lotusscript/` directory into your Claude Code skills folder:

```bash
cp -r lotusscript/ ~/.claude/skills/lotusscript/
```

Claude Code will automatically discover the skill and use it when working with LotusScript or Domino code.

### Verification

After installation, the skill should appear in Claude Code's skill list. You can verify by asking Claude Code to write a LotusScript web agent — it should:

- Use `Option Public` and `Option Declare` (not `Option Explicit`)
- Use `ByRef` as default parameter passing (not `ByVal`)
- Use `Print` for HTTP response output
- Use backend classes only (no `NotesUI*` classes)
- Use pipe `|` delimiters for strings containing quotes

## Target Platform

- **HCL Domino 14** (includes all features from Domino 10+)
- **Backend classes only** — designed for web-based applications where LotusScript agents serve as HTTP endpoints
- **No front-end (UI) classes** — `NotesUIWorkspace`, `NotesUIDocument`, etc. are excluded

## Key Concepts

### LotusScript Is NOT Visual Basic

The most common AI mistake. Critical differences include:

- Default parameter passing is **ByRef** (VB uses ByVal)
- **List** type for associative arrays (no VB equivalent)
- **ForAll** loop for iterating Lists and arrays (no VB equivalent)
- `StrLeft`, `StrRight`, `StrLeftBack`, `StrRightBack` (LS-specific string functions)
- `Option Declare` instead of `Option Explicit`
- `Sub New` / `Sub Delete` for constructors/destructors (not `Class_Initialize`)
- `Evaluate()` to call @Formula language from LotusScript

See [SKILL.md](lotusscript/SKILL.md) for the full comparison table.

### Web Agent Architecture

Domino web agents receive HTTP requests and return responses via `Print` statements:

```lotusscript
Sub Initialize
    Dim session As New NotesSession
    Dim webDoc As NotesDocument
    Set webDoc = session.DocumentContext  ' CGI variables

    Print "Content-Type: application/json"
    Print ""
    Print |{"status": "ok"}|
End Sub
```

See [web-agent-patterns.md](lotusscript/web-agent-patterns.md) for complete CRUD patterns and RESTful routing.

## Contributing

This skill is maintained for the Gigbuilder CRM project. If you find errors or want to add coverage for additional Domino classes, open an issue or submit a PR.

## License

MIT
