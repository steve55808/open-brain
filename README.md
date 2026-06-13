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

## How it works

The server is a single Deno Edge Function exposing an MCP endpoint over HTTP.
Every request must carry the shared secret `MCP_ACCESS_KEY` (via the
`x-brain-key` header or a `?key=` query parameter); otherwise it returns `401`.

**Capturing a thought** (`capture_thought`) runs this pipeline:

1. **Embed** — the text is sent to OpenRouter (`text-embedding-3-small`) to get a
   vector.
2. **Extract metadata** — in parallel, `gpt-4o-mini` returns structured JSON:
   `people`, `action_items`, `dates_mentioned`, `topics`, `type`, and — crucially
   for the ToDo sync — `due_date`, `due_time`, and a `task_title`.
3. **Decide on ToDo sync** — if the metadata contains a valid **future** `due_date`,
   the thought is also pushed to Microsoft ToDo (see below). This is best-effort:
   if the sync fails, the thought is still saved and a warning is returned.
4. **Store** — the content, embedding, and final metadata (including
   `ms_todo_task_id` when a task was created) are inserted into the `thoughts`
   table in Supabase.

**Retrieval** (`search_thoughts`) embeds the query and calls the Postgres
`match_thoughts` RPC, which does a `pgvector` cosine-similarity search and
returns the closest thoughts above a threshold.

**Lifecycle linkage** — because the thought stores `ms_todo_task_id`, the ToDo
tools accept *either* a Microsoft task ID *or* an Open Brain thought UUID.
Completing or deleting a task also marks the linked thought closed
(`completed_at` + `closed_reason`), keeping the two systems in sync.

## How the Microsoft ToDo sync works

This part is **optional** — if the `MS_*` variables are unset, every ToDo feature
simply no-ops and the rest of the server works normally.

When enabled, the flow is:

- **Authentication** uses OAuth 2.0 against Microsoft Graph with the
  `Tasks.ReadWrite offline_access` scope. The function never does an interactive
  login at request time; instead it reads a **refresh token** stored in a Supabase
  table called `ms_graph_tokens` (row `id = 'microsoft_todo'`), exchanges it for a
  short-lived **access token** at `login.microsoftonline.com/common/oauth2/v2.0/token`,
  and caches that access token (with its expiry) back into the same row. Refresh
  tokens are rotated if Microsoft returns a new one.
- **Task creation** — when a thought has a future date, the function `POST`s a task
  to the list identified by `MS_TODO_LIST_ID`. The thought's text becomes the task
  body and `task_title` (or the first line) becomes the title.
- **Reminders** — a reminder (`isReminderOn` + `reminderDateTime`) is set **only**
  when the user gave an explicit time. Date-only thoughts get a due date at noon
  with no notification, to avoid timezone edge cases shifting the date.
- **Timezone** — due/reminder datetimes are sent in the `MS_TIMEZONE` you
  configure. Graph stores them as UTC, so on read the server converts back to
  `MS_TIMEZONE` for display.

> **Important — one-time bootstrap:** this server only *refreshes* tokens; it does
> not perform the initial interactive consent. You must obtain the first refresh
> token once (register an Azure AD app, grant the `Tasks.ReadWrite offline_access`
> scope, complete the auth-code flow) and insert it into the `ms_graph_tokens`
> row before ToDo sync will work. Follow the
> [upstream OB1 repo](https://github.com/NateBJones-Projects/OB1) for that initial
> setup, since the consent/bootstrap step lives outside this function.

## Tech stack

- **Runtime:** [Deno](https://deno.com/) (Supabase Edge Function)
- **Framework:** [Hono](https://hono.dev/) + `@hono/mcp`
- **Storage:** Supabase (Postgres + `pgvector` for embeddings)
- **Models:** OpenRouter (`text-embedding-3-small`, `gpt-4o-mini`)
- **Optional:** Microsoft Graph (ToDo sync)

## Setup

1. **Prerequisites** — a Supabase project and an OpenRouter API key. In Supabase
   you need:
   - the `pgvector` extension enabled;
   - a `thoughts` table (`content`, `embedding` vector, `metadata` jsonb,
     `created_at`);
   - the `match_thoughts` RPC for similarity search;
   - **only if you want ToDo sync:** a `ms_graph_tokens` table holding a row
     `id = 'microsoft_todo'` with columns `refresh_token`, `access_token`,
     `access_token_expires_at`, `updated_at`, plus a registered Azure AD app
     (see [How the Microsoft ToDo sync works](#how-the-microsoft-todo-sync-works)).

   See the [upstream OB1 repo](https://github.com/NateBJones-Projects/OB1) for the
   exact database schema and the one-time Microsoft consent/bootstrap.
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
