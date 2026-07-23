# Commit conventions

- When Codex creates a Git commit, append the following trailer:
  `Assisted-by: OpenAI Codex`
- Do not add this trailer to commits that Codex did not help create.

# Implementation conventions

- Use the official TypeScript Compiler API to inspect TypeScript syntax and types. Do not parse the `main` signature with regular expressions or manual string parsing.
