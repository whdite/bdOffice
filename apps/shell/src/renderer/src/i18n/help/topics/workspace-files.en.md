# AI BigDog sessions & workspace files

Use the Home direct command bar or **AI BigDog** in the sidebar to work across multiple files, build spreadsheets, create presentations and organize project folders. The AI sidebar switches cleanly between **Chats**, **Files** and **Work records**, remembering your last tab.

## Workspace, live streaming and pinned approvals

- **Active workspace**: the folder pill at the top shows the current workspace root for sessions, file trees and relative paths. Hover to see the full path or click to switch folders without moving existing files.
- **Live streaming Markdown**: assistant answers stream directly in full Markdown without mid-reply truncation. Reasoning and tool calls stay neatly grouped in an expandable activity capsule, alongside in-conversation BigDog event stickers.
- **Sticky approval dock**: pending write or command approvals stay pinned directly above the composer so you can click **Deny**, **Allow once** or **Allow round** immediately, with optional expandable technical details.
- **Work records & receipts**: open **Work records** from the header status or sidebar tab to search tasks, filter unread items, inspect session outputs, compare changes and undo supported runs.
- **Manage one record**　Right-click a record or select **…** to mark it as read or delete it. You have six seconds to undo a deletion. The original chat, files and task progress are preserved. A new result or request for a reply brings the task back.

## Drag targets decide the action

| What you drag | Where you drop it | Result |
| --- | --- | --- |
| File | Chat composer | Adds a file reference and inserts `@filename` into the draft |
| File | Another session in Chats | Attaches the reference to that session and switches to it while preserving drafts |
| File or subfolder | A folder in the file tree | Moves the item locally (prompts on name conflict to cancel or keep both) |
| Folder | Home command bar, sidebar AI BigDog or chat pane | Opens that folder as a workspace and starts a grouped session |
| Selected files on Home | **Use in AI BigDog** button | Creates a session for that folder with the selected files attached |

When dragging from Files to another chat, hover over the **Chats** tab first to reveal the session list. Dropping onto a session only references files — it never moves them or auto-sends a prompt.

## File tree actions and shortcuts

Right-click any file, folder or empty space in the file tree (or click **…** in the workspace header) to create Word, Excel, PPT, Markdown, plain-text or code files, duplicate, rename or move to Trash:

| Shortcut | Action |
| --- | --- |
| Ctrl + C / Ctrl + X / Ctrl + V | Copy, cut and paste inside the file tree |
| Alt + Shift + C | Copy full file path |
| Ctrl + Alt + Shift + C | Copy workspace-relative path |
| F2 | Rename inline (keeps extension) |
| Delete | Confirm and move to system Trash |

Renaming or moving files inside BigDogOffice automatically updates drafts and references in idle sessions while keeping running tasks and saved receipts intact. The workspace root itself is protected from deletion.

## Related topics

- Document-scoped editor assistants: [AI assistant panel](help://ai-panel).
- Always-on desktop companion: [Desktop companion (BigDog Pet)](help://desktop-pet).
