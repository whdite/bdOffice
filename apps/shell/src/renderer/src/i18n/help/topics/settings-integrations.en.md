# Settings, appearance and integrations

## Get started

Choose any of the five steps at first launch or select **Skip tour**. Reopen the tour using the compass on Home or under **Settings → General**.

1. **Set up an API** by choosing a provider and entering your key. Expand model and address settings if needed. Testing sends a small request that may use quota. Save after a successful test.
2. **Connect an account** by following the supported sign-in flow. One API or account connection is enough.
3. **Try the Agent** with an editable example. You can add files before sending. Append or dismiss the example if a draft already exists.
4. **BigDog Bot** can manage tasks, notifications and automations. Enable it when needed. Message intake is an independent opt-in.
5. **Use a Skill** by installing or importing it in the library, then selecting it from the + menu in the Agent composer.

## Appearance and language

Open Settings at the bottom of the sidebar. Choose your language and a light, dark or system mode in General. Six independent color palettes apply to Home, workspaces and settings. A desktop palette change leaves document content and editor colors intact.

## Models, images and search

Use the AI Model tabs for API setup, account connections, image generation and web search. Choose a model from the list or enter a model ID directly.

- **Web search** provides automatic routing and configurable services. Image search has separate settings.
- **Local file search** is also accessible beside the Home search field. By default the index stays local. If you enable ranking and save, the selected service receives the query, file and folder names and up to 1,200 characters for each of the first 20 matches. With a cloud provider this information leaves your computer. Connection tests use a built-in example.

## Files and privacy

General includes the save directory, session restore, excluded folders, auto-save and tab sleep. Files in excluded folders stay out of recent files, search and session restore. Appearance and Skill changes leave your reporting choices unchanged. See the privacy notice for details about the improvement program.

## Default apps and notices

Use General to configure file associations where supported and follow the system prompts. The Help menu offers third-party licenses and a manual update check. Changing channels does not downgrade an installed beta.

## Mobile and runtime

Phone collaboration supports pairing and connection settings. Share the pairing code only with your own device. The runtime page checks local capabilities and lists available repairs.

## About and updates

After an upgrade the current changelog appears once on Home. A new installation includes the release summary in the tour. Use **Settings → About** to review the changelog, choose an update channel or check for a newer version. Available updates and the local changelog are independent.

## Connect your assistants

Choose the components in **Settings → Integrations**, then select Claude Code, Codex, Orca, OpenCode or WorkBuddy. **Set up detected** configures the detected assistants in this list.

| Mode | What changes |
| --- | --- |
| Skill + CLI | Install the skill and configure the local CLI and user PATH as needed. Reopen the terminal. |
| MCP | Register local document tools over stdio. Skill files and PATH stay unchanged. |
| Both | Configure and check both routes. |

Codex, Orca and OpenCode share the same Skill. MCP is registered per assistant. **Registered** means the configuration was read back. Restart the assistant or open a new chat, then try “Use BigDogOffice to turn my outline into a Word report and check the layout.”

Expand a row to copy its MCP configuration or remove a matching entry. Custom settings are preserved. Orca requires approval of its local declarative plugin. Manage or remove it in Orca. You can also paste the generated JSON under MCP servers in Orca Settings.

Choose **Other assistants and skill management** for a custom folder or export the Skill ZIP for compatible clients. Configure remote execution hosts separately. Local stdio works with the HTTP service switched off.

## Command-line cheat sheet

| Command               | What it does               |
| --------------------- | -------------------------- |
| `bigdogoffice <file>` | open a file                |
| `bigdogoffice mcp`    | start the local MCP server |
| `bigdogoffice --help` | every command and flag     |
