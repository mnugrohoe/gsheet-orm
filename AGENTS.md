# Rules for AI coding assistants

## Scope
- gsheet-orm is a **general** ORM for Google Sheets. Features asked for by one app (for example Prime) are built as general options, never as app-specific code or defaults.
- Public behaviour is documented in `README.md` and `docs/API.md` in the same change. `test/docs.test.ts` runs the documented examples.
- `skills/gsheet-orm/SKILL.md` is the agent-facing summary. Update it in the same change as any public API or default it describes.

## Git workflow (set by the owner)
- Work on the `claude` branch. Commit without asking, in small commits.
- Before every commit run `pnpm typecheck`, `pnpm test` and `pnpm build`, and **commit the built `dist/` together with the source**. Apps install this package from GitHub, so `dist/` must always match `src/`.
- After committing, fast-forward `main` to `claude` and push both branches without asking. Bump `version` in `package.json` for a release.
- This machine's Git fails on HTTPS with "unable to get local issuer certificate". Use `git -c http.sslBackend=schannel <fetch|pull|push>`.
- After a push, update the dependency in the apps that use it (Prime: see its `docs/06-AGENTS.md`, section 7).

## Known issue
- On Windows, some `toThrow(GSheetError)` assertions fail now and then: the error is correct but `instanceof` fails across vitest workers. It happens on the code before 0.5.0 too. Rerun, or match the message in new tests.
