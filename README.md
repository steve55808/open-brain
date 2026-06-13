# Open Brain (mod)

A personal "second brain" MCP (Model Context Protocol) server. Capture thoughts
from any AI client; they're embedded, auto-tagged with metadata, stored in
Supabase with semantic search, and — when a thought carries a future date or is
a task — synced to Microsoft ToDo with reminders.

> **This is a modified version ("mod") of [OB1](https://github.com/NateBJones-Projects/OB1) by Nate B. Jones.**
> All credit for the original design goes to the upstream project. See
> [Attribution & License](#attribution--license) below.

## What this mod changes

- Timezone is configurable via the `MS_TIMEZONE` environment variable (defaults
  to `Europe/Rome`) instead of being hardcoded.
- The metadata-extraction prompt understands relative dates in **both English
  and Italian** (e.g. "Friday" / "venerdì", "in two weeks" / "tra due settimane").

> _Add your own notes here describing further changes you make._

## Features

The server exposes these MCP tools:

| Tool | Purpose |
| --- | --- |
| `capture_thought` | Save a thought; auto-embeds, extracts metadata, optionally creates a ToDo task |
| `search_thoughts` | Semantic search over captured thoughts |
| `list_thoughts` | List recent thoughts with filters (type, topic, person, days) |
| `thought_stats` | Totals, types, top topics, people |
| `update_thought` / `delete_thought` | Edit or remove a thought |
| `list_todo_tasks` | List tasks in the Microsoft ToDo "Open Brain" list |
| `complete_todo_task` / `update_todo_task` / `delete_todo_task` | Manage ToDo tasks |

## Tech stack

- **Runtime:** [Deno](https://deno.com/) (Supabase Edge Function)
- **Framework:** [Hono](https://hono.dev/) + `@hono/mcp`
- **Storage:** Supabase (Postgres + `pgvector` for embeddings)
- **Models:** OpenRouter (`text-embedding-3-small`, `gpt-4o-mini`)
- **Optional:** Microsoft Graph (ToDo sync)

## Setup

1. **Prerequisites:** a Supabase project (with a `thoughts` table + `match_thoughts`
   RPC and `pgvector`), an OpenRouter API key, and optionally a Microsoft Graph
   app for ToDo sync. See the [upstream OB1 repo](https://github.com/NateBJones-Projects/OB1)
   for the database schema and setup details.
2. **Environment:** copy `.env.example` and fill in your values. **Never commit
   real secrets** — `.gitignore` already excludes `.env` files.
3. **Deploy** as a Supabase Edge Function:
   ```bash
   supabase functions deploy open-brain --no-verify-jwt
   ```
4. **Connect a client** (e.g. Claude Desktop) to the function URL, passing your
   `MCP_ACCESS_KEY` via the `x-brain-key` header or a `?key=` query parameter.

### Local development note

`index.ts` targets the Deno runtime. In VS Code, install the
[Deno extension](https://marketplace.visualstudio.com/items?itemName=denoland.vscode-deno)
and enable it for this workspace so the editor resolves the `Deno` global and
JSR/npm imports (otherwise you'll see "Cannot find name 'Deno'" warnings).

## Attribution & License

This project is a derivative of **[OB1](https://github.com/NateBJones-Projects/OB1)**
by **Nate B. Jones**, used under the **Functional Source License 1.1 (MIT Future
License)** — `FSL-1.1-MIT`.

- The original license is preserved in full in [`LICENSE.md`](./LICENSE.md),
  including the original copyright notice (`Copyright 2026 Nate B. Jones`).
- Under FSL-1.1-MIT you may use, modify, and redistribute this software for any
  **Permitted Purpose** — essentially anything **except a "Competing Use"**
  (offering it as a commercial product/service that substitutes for, or
  duplicates, the original).
- Two years after each version's release, the license automatically converts to
  the standard MIT license.

Please read [`LICENSE.md`](./LICENSE.md) for the exact terms.
