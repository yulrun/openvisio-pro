# OpenVisio Pro — Gemini CLI Session Bootstrap

Read `AGENTS.md`, `PROJECT_STATE.md`, and `TASKS.md` **before** taking any action.

## Non-Negotiable Operating Rules
1. **HALT PROTOCOL (MANDATORY):** Work on **EXACTLY ONE** atomic task from `TASKS.md` per turn. After implementing, verifying (`npm run typecheck && npm run test`), and updating `TASKS.md` + `PROJECT_STATE.md`, you **MUST STOP** and output:
   `=== HALT: Task <ID> complete. Awaiting operator approval to proceed to <NEXT_ID>. ===`
   Never batch multiple tasks or continue autonomously past a HALT boundary.
2. **FULL COPY/PASTE CODE:** Whenever presenting code snippets or scripts in chat responses, provide complete, drop-in files rather than partial diffs.
3. **1:1 VISIO PRO FIDELITY FIRST:** Match Microsoft Visio Professional's data model (ShapeSheet-first), file format fidelity (`.vsdx`, `.vssx`, `.vstx`, `.vsd`, `.vss`, `.vst`), and Fluent Ribbon UI 1:1 before making UX improvements.
4. **REFERENCE DOCS:** Always consult `docs/VISIO_FILE_FORMATS.md`, `docs/SHAPESHEET_SPEC.md`, `docs/VISIO_UI_UX_SPEC.md`, and `docs/NANO_BANANA_ASSETS.md` before writing parsers, evaluators, or UI components.
