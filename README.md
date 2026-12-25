# OpenCode Global Config

This repository tracks the OpenCode configuration directory at `~/.config/opencode`.
It is an ongoing project: the Office Manager plugin, custom agents, commands, and docs evolve over time.

## Secrets

Two config files contain secrets and are **excluded from git** via `.gitignore`:

| File                        | Contains          | Template              |
| --------------------------- | ----------------- | --------------------- |
| `opencode.json`             | Gateway API key   | `opencode.json.example` |
| `service.json`              | Service password  | `service.json.example`  |
| `sensitive-encrypt/*-private.pem` | RSA private keys | *(regenerate)*     |

On a fresh clone, copy each `.example` file to its real name and fill in the values.
Private keys must be regenerated locally (the public keys are committed).

## Layout

```
agents/            Subagent definitions (code-reviewer, debugger, …, office-manager)
commands/          Slash command definitions
office-manager/    Office Manager plugin (the main project)
sensitive-encrypt/ Sensitive-file encryption/decryption plugin
CHEATSHEET.md      Quick reference for agents, commands, and plugin options
cli.json           TUI keybinds and appearance (no secrets)
```

## Office Manager plugin

The plugin in `office-manager/` watches parallel subagent batches and delivers one
consolidated conclusion per batch. Run its mock test suite:

```powershell
Copy-Item office-manager/index.js <harness-dir>/index.js -Force
node <harness-dir>/test.mjs
```

See `CHEATSHEET.md` for full option documentation.
