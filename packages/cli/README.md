# BigDogOffice CLI

The CLI creates, reads, edits, converts and renders Office documents with the same local engines as the desktop. Its bundle is produced by `npm run build -w @genoffice/cli` and included in desktop packages.

```sh
bigdogoffice --version
bigdogoffice create --type xlsx --from orders.csv --out orders.xlsx --header --infer-dates
bigdogoffice info report.docx --json
bigdogoffice create --type docx --from report.md --word-brief layout.txt --out formatted.docx
bigdogoffice docs read report.docx --full --json
bigdogoffice sheet apply budget.xlsx --cells changes.json --dry-run
bigdogoffice sheet recalc budget.xlsx --out verified.xlsx
bigdogoffice sheet read budget.xlsx --notes --json
bigdogoffice slides read deck.pptx --comments --json
bigdogoffice sheet read budget.xlsx --range A1:D20 --json
bigdogoffice slides read proposal.pptx --full --json
bigdogoffice guide docs
bigdogoffice guide sheets
bigdogoffice guide slides design
```

Use the supported guide before authoring operations. The bundled [Skill](../../skills/bigdogoffice/SKILL.md) describes the presentation pipeline and file rules. Source operations are local; optional cloud search/media features use the configured provider. CLI access and approvals are separate from the in-app Agent.

An editor-owned open file cannot be overwritten with an independent stale CLI model. Save/close the editor or choose another output. Source builds can select an isolated profile using `GENOFFICE_USER_DATA`; local app export uses the built desktop runtime.

## Office file workflows

Use `bigdogoffice help workflow` to see the supported file operations. For example, save this
input as `job.json` to preview a Word-to-PDF conversion.

```json
{"files":["report.docx"],"target":"pdf","preview":true}
```

```sh
bigdogoffice workflow office.batch_convert --ops job.json --json
```

Check the per-file results before removing `preview` to save copies. A partial result can
already include saved files. Verify them and retry only the rows that did not run.

## One-click setup and MCP

Open **Settings → Integrations**, select the components and choose a client. **Set up detected** targets the detected featured assistants. Select a name to preconfigure an assistant. This does not download an assistant or change a model.

| Mode | What the action does |
| --- | --- |
| Skill + CLI (default) | Install or update the local Skill, verify the bundled CLI, record the launcher and configure the current user's command path when needed. Reopen the terminal. |
| MCP | Verify the bundled stdio server and register it with the selected client. Leaves Skill files and PATH alone. |
| Both | Run both checks. MCP registration is per client even when the Skill directory is shared. |

```sh
bigdogoffice skill setup codex --mode both --dry-run --json
bigdogoffice skill setup claude-code codex orca opencode workbuddy --mode both --json
bigdogoffice skill setup all --mode mcp --json
bigdogoffice skill setup workbuddy --mode skill --json
bigdogoffice mcp list --json
bigdogoffice mcp install orca --json
# Only after reviewing the local plugin, exact command and permissions returned by Orca
bigdogoffice skill setup orca --mode mcp --orca-approval <reviewed-fingerprint> --json
```

| Assistant | User Skill location | MCP registration |
| --- | --- | --- |
| Claude Code | `~/.claude/skills` | User `~/.claude.json` or `$CLAUDE_CONFIG_DIR/.claude.json` |
| Codex | `~/.agents/skills` | `$CODEX_HOME/config.toml` or `~/.codex/config.toml` |
| Orca | `~/.agents/skills` | The local `local.bigdogoffice-mcp` declarative plugin |
| OpenCode | `~/.agents/skills` | `opencode.json` or an existing `opencode.jsonc` under the user config directory |
| WorkBuddy | `~/.workbuddy/skills` | `~/.workbuddy/mcp.json` |

The local MCP process runs on the same host as the documents. Its tools include document reads, edits and exports. A registered entry means the configuration was read back. The setup probe separately verifies `initialize` and `tools/list`. Restart the assistant or open a new chat to load changes. Host approvals still apply. Use an explicit network configuration only if you need the separate Streamable HTTP service.

Orca 1.4.276 or later supports MCP server contributions. Enable plugins in local Orca and review the grant on first registration. If the CLI or plugin support is unavailable, expand the Orca row and paste the generated JSON under **MCP servers**. Manage or remove this plugin in Orca. The desktop never enables plugins on your behalf. For file-based clients, expand a row to copy the client-specific snippet or remove a matching entry. A mismatched entry, a modified Skill, or an ambiguous configuration is preserved by one-click setup.

For `--mode mcp` and `--mode both`, `all` selects detected clients from the table. `mcp install all` applies to the wider list of file-based clients only. `skill install` remains available for file-only installation. A setup result may be partial. Check each destination before retrying.

## Finding the launcher

On Windows use `%LOCALAPPDATA%\Programs\bigdogoffice\resources\cli\bigdogoffice.cmd` for the default installation. On macOS the launcher is inside `Contents/Resources/cli`. Linux deployments ship it under `resources/cli`. Use the actual application folder for custom installations. `bigdogoffice install-cli` explicitly configures a terminal command. Existing terminals may need to be reopened.

The Skill can use a verified local launcher without changing PATH. The packaged app and CLI maintain `~/.bigdogoffice/launcher` on explicit integration actions. `BIGDOGOFFICE_CLI_DIR` selects the discovery directory. The record is one absolute directory, never a command line. On Windows, run the launcher inside it with `& (Join-Path $dir 'bigdogoffice.cmd') --version`. The CLI version is inlined by `build.mjs`.

## Agent Skills and Orca

Orca discovers the standard `~/.agents/skills/bigdogoffice/SKILL.md`. Codex, Cursor, Gemini CLI, GitHub Copilot, OpenCode, DeepSeek Harness, Grok and Pi can use the same location. Kiro CLI 3.7.1 and later support the shared location. Use `claude` for Claude Code's own home, `antigravity` for `~/.gemini/config/skills`, or a named target such as `hermes`, `windsurf` or `openclaw`. The CLI groups names that use one directory, checks every target and copies only the entry, its command reference and UI metadata. `all` selects detected directories. Detection is based on local configuration directories. It cannot prove which application is running.

`skill doctor` reports local files, available launcher routes and next checks. Add `--verify` to `skill doctor orca` to query the local Orca catalog. The command checks local registrations without opening a chat or sharing any skills. Verify the actual Orca catalog with `orca skills installed --json`, and use `bigdogoffice capabilities --json` on the same execution host. A remote workspace needs its own CLI and skill. An exported ZIP contains no executable, account configuration or API key. A Skill-only installation leaves file permissions, provider access and MCP settings unchanged. Use `--dir <skills-directory>` for a specific project or another compatible agent. For example, `bigdogoffice skill install --dir ./.agents/skills` writes into that project's shared skill directory. Review user-modified copies before using `--force`. Uninstall removes only managed files that still match the install record. Uninstalling the shared copy affects all its readers. Name `agents` explicitly to remove the shared copy.


The bundled skill follows the [Agent Skills specification](https://agentskills.io/specification). The separate locations follow the [Claude Code skill guide](https://code.claude.com/docs/en/skills) and the [Antigravity skill guide](https://antigravity.google/docs/migration/workflows-to-skills/). See the [DeepSeek Harness skill catalog](https://github.com/deepseek-ai/deepseek-harness/blob/master/docs/subsystems/skills.md) for its shared and per-project sources.

Use `bigdogoffice help --json` for the command list and `bigdogoffice help docs --json` for flags. JSON mode writes one result object, including errors and warnings, and keeps renderer progress off the error stream. Use `bigdogoffice capabilities --json` to select supported routes. Older packages may only provide plain-text help. An agent should run the concrete per-format commands if the `office` dispatcher is absent.

```sh
bigdogoffice skill list --json
bigdogoffice skill install orca codex dsh claude antigravity --dry-run --json
bigdogoffice skill install orca claude antigravity --json
bigdogoffice skill doctor orca --verify --json
bigdogoffice skill pack --out bigdogoffice-skill.zip --json
bigdogoffice skill uninstall claude --dry-run --json
```
