# Configuration and local data

The repository contains no user provider configuration, accounts, databases, device identities, private signing keys or deployment credentials. `apps/remote-server/.env.example` contains empty fields and a loopback development URL.

## Model selection in Windows 1.3.1

1. In **Settings → AI Model**, open the conversation API tab, choose the connection and set its endpoint and model. To work with a small list on a gateway, turn off **Fetch upstream models automatically**. Manual refresh remains available.
2. Open **Choose available models**. Search and select the models you want in the chat menu, then save. Refreshing the catalog does not enable every new model. Image generation has separate settings.
3. For a connected ChatGPT account, choose the models on the account tab. These selections take effect immediately. Switch to another model before removing the current one.
4. Check the connection name in the chat menu when two providers use the same model ID. Your choice applies to subsequent requests. Reasoning effort is saved per connection and model. Choose **Default** to clear an override. Available levels depend on the connection and model.

Configure the provider, model and API key in the desktop onboarding or settings. Skipping model setup still allows ordinary document editing. Credentials belong in the application's local profile or OS storage, not source files.

The bundled Cua driver does not require a separate hosted model account. AI calls and optional search/image services use their configured providers. OS and application permissions continue to apply.

## Environment variables

| Variable | Purpose |
|---|---|
| `GENOFFICE_USER_DATA` | Select a separate local desktop profile |
| `BIGDOG_REMOTE_CONFIG` | Path to a local, ignored Remote host configuration |
| `JAVA_HOME`, `ANDROID_HOME`, `BIGDOG_GRADLE_HOME` | Android build tool locations |
| `BIGDOG_ANDROID_SIGNING_DIR` | Your own Android signing directory |
| `BUILD_DIR` | Desktop packaging output directory |
| `BIGDOG_UPDATE_URL` | Optional HTTPS update feed for your distribution |

The desktop build can optionally inject analytics/font-mirror settings. These values are not supplied by this source distribution; without analytics metadata the tracker is a no-op. See [privacy details](../PRIVACY.md). Do not place secrets in package metadata, logs or screenshots.

## Data separation

Profiles contain Session summaries and conversation JSON, task ledgers, local caches and device state. Exporting a Session is separate from granting another host permission to act on files. Back up profiles and signing keys through your own private storage; do not add them to this repository.
