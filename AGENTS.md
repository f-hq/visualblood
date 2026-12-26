# Visual Blood contributor guide

Work in `osolmaz/visualblood-private`. The earlier repository contains private history and must stay private.
Read [the export procedure](docs/PUBLIC_SYNC.md) before changing public files. Keep the public preview local unless publication is explicitly authorized.
Run `make public-check` after committing on a clean checkout. Supply a reviewed `Public-Subject` trailer on each commit that changes the public tree.

Start with [the handoff](docs/HANDOFF.md), [the architecture and naming decisions](docs/DECISIONS.md), and the first unfinished item in [the implementation plan](docs/PLAN.md).
The handoff records the last verified result. Examples in the plan describe future behavior.

- Visual Blood is in **alpha mode (`0.x`)**: cut over cleanly in place when improving the C/Rust/WASM ABI or internal interfaces instead of keeping legacy shims or incrementing `VB_ABI_VERSION` (held at `1` during alpha). Do not bump `VB_ABI_VERSION` until the owner declares the ABI stable; keep matched header, library, and crate builds paired per release.
- Ask the owner before introducing or changing a public interface (C/Rust/WASM ABI, CLI commands or flags, or the embedding `Host` interface), inventing a non-standard or coined name, changing the `caps: []` sandbox boundary, or adding internal milestone jargon to public docs. Follow [docs/DECISIONS.md](docs/DECISIONS.md).
- Write all compiler and interpreter code in Blood. Keep one source of truth for each language rule. Add a package when the first caller needs it.
- Keep compiler and runtime behavior independent of the file system, the clock and Office. Pass external services through narrow interfaces.
- Use typed records for internal engine state. Validate external data at entry. Keep native calls in platform or binding code.
- Include a failing test for each fix and tests for new behavior. Keep changes small enough to review. Check for duplicate logic before adding helpers.
- Keep the original test input and the failing observation when results differ. A prediction or alternative engine cannot certify Microsoft compatibility.
- Never run submitted macros in Office. Use only reviewed test source in isolated reference sessions. Never put private documents, credentials or machine details in commits.
- Run `make check` and `git diff --check` before handoff. After adding the Blood workspace, include the focused Blood commands specified in the plan. Do not report unrun tests as passing.
- Update the handoff with commands, results, limitations and the next task. Link the code and test for each completed plan item. Keep proposed behavior separate from shipped behavior.
- Write each commit message in Conventional Commits form. Append `[skip ci]` to documentation-only commits. Do not add agent attribution.

The [Slophammer guidelines](https://github.com/osolmaz/slophammer/blob/main/docs/AGENT_ENTRYPOINT.md) apply.
Blood has no matching checker yet. Keep local and CI checks identical. When a supported language gains production code, add its matching pinned checker and configuration with the first package.
