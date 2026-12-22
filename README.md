# OpenVisio Pro (Base Starter for Gemini CLI)

A web-based Microsoft Visio Professional clone engineered around Visio's native **ShapeSheet** architecture, OPC `.vsdx`/`.vssx`/`.vstx` lossless XML round-tripping, legacy OLE2 `.vsd`/`.vss`/`.vst` binary parsing, and Fluent Ribbon look-and-feel.

## Quick Start
```bash
npm install
npm run test
npm run dev
```

## Starting with Gemini CLI
Launch Gemini CLI inside this project directory. `GEMINI.md` automatically loads `AGENTS.md`, `PROJECT_STATE.md`, and `TASKS.md` and enforces the **HALT Protocol** (one bite-sized task at a time with verification and operator approval).

First prompt to give Gemini CLI:
> `Begin Task T0.1 from TASKS.md and follow AGENTS.md + HALT Protocol.`
