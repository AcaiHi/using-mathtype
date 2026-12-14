# AGENTS.md — using-mathtype

## Mission & Scope
- Single responsibility: compile LaTeX or MathML into editable MathType `Equation.DSMT4` OLE libraries via `mathtype-cli`.
- Core deliverables: `mathtype-cli` Go CLI (`src/`), embedded Windows COM bridge (`scripts/`), `SKILL.md`, `reference/`, and bilingual docs.
- Source of truth: modify MTEF v5 patching/COM orchestration in `src/` and usage rules in `SKILL.md`; keep `evals/eval-record.json` current.

## Non-Goals (Out of Scope)
- Do not decide where equations belong inside existing documents or assemble full theses (use `writing-thesis`).
- Do not silently downgrade failed MathType builds to Office OMML or handle Visio vector conversions (use `using-visio`).
- Move MTEF binary internals and COM diagnostics to `reference/` instead of bloating `SKILL.md`.

## Engineering & Hygiene Red Lines
- Run `go vet ./...` and `go test -race -count=1 ./...` in `src/` before pushing.
- Run `skill-lint check . --profile oss-skill --git-log --strict` (zero Emoji, zero PII, zero `Co-Authored-By`).
- Never push binaries or machine-local paths; keep `SKILL.md` concise and `PATH`-based.
