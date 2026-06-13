# Open Brain (mod)

A personal "second brain" MCP (Model Context Protocol) server. Capture thoughts
from any AI client; they're embedded, auto-tagged with metadata, stored in
Supabase with semantic search, and — when a thought carries a future date or is
a task — synced to Microsoft ToDo with reminders.

> **This is a modified version ("mod") of [OB1](https://github.com/NateBJones-Projects/OB1) by Nate B. Jones.**
> All credit for the original design goes to the upstream project. See
> [Attribution & License](#attribution--license) below.

## What this mod changes

Compared to the upstream OB1 server, this version adds a full **Microsoft ToDo**
integration and CRUD on thoughts. It also doesn't include upstream's `search` /
`fetch` tools — but those were added upstream *after* this mod was branched, so
they were never part of it (see the note at the end of this section).

**Added**

- **Microsoft ToDo sync (entirely new).** Full Microsoft Graph integration:
  OAuth token handling with refresh-token rotation and access-token caching
  (`ms_graph_tokens` table), and create / list / update / complete / delete of
  tasks — plus reminders and timezone-aware due dates.
- **Four new ToDo tools:** `list_todo_tasks`, `complete_todo_task`,
  `update_todo_task`, `delete_todo_task`.
- **Two new thought tools:** `update_thought` and `delete_thought` (the original
  had no edit/delete).
- **Auto-sync on capture:** `capture_thought` now creates a ToDo task
  automatically when a thought carries a *future* date.
- **Richer metadata extraction:** three new fields — `due_date`, `due_time`,
  `task_title` — and relative-date understanding in **both English and Italian**
  (e.g. "Friday" / "venerdì", "in two weeks" / "tra due settimane").
- **Two-way thought ↔ task linkage:** thoughts store `ms_todo_task_id`;
  completing/deleting a task closes the linked thought (`completed_at` +
  `closed_reason`), and the ToDo tools accept either a Microsoft task ID or a
  thought UUID.
- **Configurable timezone** via the `MS_TIMEZONE` env var (default `Europe/Rome`)
  instead of a hardcoded value.

**Not included (added upstream later)**

- Upstream's read-only `search` and `fetch` tools — the ChatGPT / deep-research
  compatibility aliases that let ChatGPT use Open Brain as a citable source — and
  the `OPEN_BRAIN_CITATION_BASE_URL` variable they rely on. These were added
  upstream on **2026-05-03**, *after* this mod was branched (late April 2026), so
  they were never part of it — this is a timeline gap, not a deliberate removal.
  To add them, copy the two tools from the
  [upstream repo](https://github.com/NateBJones-Projects/OB1).

  **Do you need them?** Not for full MCP clients like **Claude** (Desktop,
  claude.ai, Claude Code), which call the real tools by name (`search_thoughts`,
  `list_thoughts`, `capture_thought`, …). `search`/`fetch` are read-only,
  reduced-shape aliases that only matter for **ChatGPT** connector / deep-research
  sessions, where ChatGPT requires those exact tool names (and uses
  `OPEN_BRAIN_CITATION_BASE_URL` for citation links). Add them only if you plan to
  connect ChatGPT to the same Open Brain.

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
> token once and insert it into the `ms_graph_tokens` row before ToDo sync will
> work. Full step-by-step instructions are in
> [Microsoft ToDo — one-time setup from scratch](#3-microsoft-todo--one-time-setup-from-scratch-optional).

## Tech stack

- **Runtime:** [Deno](https://deno.com/) (Supabase Edge Function)
- **Framework:** [Hono](https://hono.dev/) + `@hono/mcp`
- **Storage:** Supabase (Postgres + `pgvector` for embeddings)
- **Models:** OpenRouter (`text-embedding-3-small`, `gpt-4o-mini`)
- **Optional:** Microsoft Graph (ToDo sync)

## Setup

You need a [Supabase](https://supabase.com/) project, an
[OpenRouter](https://openrouter.ai/) API key, and the
[Supabase CLI](https://supabase.com/docs/guides/cli). Microsoft ToDo is optional.

### 1. Database schema (Supabase / Postgres)

Run this in the Supabase SQL editor. The embedding dimension is **1536**, which
matches OpenRouter's `text-embedding-3-small`. The similarity index uses **HNSW**.

```sql
-- Extensions
create extension if not exists vector;    -- pgvector (embeddings)
create extension if not exists pgcrypto;  -- gen_random_uuid()

-- Captured thoughts
create table if not exists thoughts (
  id                   uuid primary key default gen_random_uuid(),
  content              text not null,
  embedding            vector(1536),
  metadata             jsonb default '{}'::jsonb,
  created_at           timestamptz default now(),
  updated_at           timestamptz default now(),
  content_fingerprint  text
);

-- Indexes
create index if not exists thoughts_embedding_idx
  on thoughts using hnsw (embedding vector_cosine_ops);   -- cosine similarity
create index if not exists thoughts_metadata_idx
  on thoughts using gin (metadata);                       -- metadata filters
create index if not exists thoughts_created_at_idx
  on thoughts using btree (created_at desc);              -- recent-first listing

-- Deduplication on content_fingerprint
create unique index if not exists thoughts_content_fingerprint_idx
  on thoughts using btree (content_fingerprint);
create unique index if not exists idx_thoughts_fingerprint
  on thoughts using btree (content_fingerprint)
  where content_fingerprint is not null;

-- Similarity search used by the search_thoughts tool
create or replace function match_thoughts (
  query_embedding vector,
  match_threshold double precision default 0.7,
  match_count     integer default 10,
  filter          jsonb default '{}'::jsonb
)
returns table (
  id         uuid,
  content    text,
  metadata   jsonb,
  similarity double precision,
  created_at timestamptz
)
language plpgsql
as $$
begin
  return query
  select
    t.id,
    t.content,
    t.metadata,
    1 - (t.embedding <=> query_embedding) as similarity,
    t.created_at
  from thoughts t
  where 1 - (t.embedding <=> query_embedding) > match_threshold
    and (filter = '{}'::jsonb or t.metadata @> filter)
  order by t.embedding <=> query_embedding
  limit match_count;
end;
$$;
```

> **Note:** `updated_at` and `content_fingerprint` (plus its two unique indexes)
> support deduplication carried over from OB1; the current `index.ts` doesn't
> read or write them, but they're harmless to keep and match the live schema.

If you want **Microsoft ToDo sync**, also create the token table (a single row
holds the OAuth tokens; you fill in `refresh_token` in step 3):

```sql
create table if not exists ms_graph_tokens (
  id                       text primary key,
  refresh_token            text not null,
  access_token             text,
  access_token_expires_at  timestamptz,
  updated_at               timestamptz not null default now()
);
```

### 2. Environment variables

Copy `.env.example` and fill in your values. **Never commit real secrets** —
`.gitignore` already excludes `.env` files.

| Variable | Required | Description |
| --- | --- | --- |
| `SUPABASE_URL` | ✅ | Supabase project URL. *Injected automatically* by the Supabase Edge runtime. |
| `SUPABASE_SERVICE_ROLE_KEY` | ✅ | Service-role key. *Injected automatically* by the Supabase Edge runtime. |
| `OPENROUTER_API_KEY` | ✅ | OpenRouter key for embeddings + metadata extraction. |
| `MCP_ACCESS_KEY` | ✅ | Shared secret clients must send (`x-brain-key` header or `?key=`). Use a long random string. |
| `MS_CLIENT_ID` | — | Azure AD app (client) ID. Enables ToDo sync. |
| `MS_CLIENT_SECRET` | — | Azure AD app client secret. |
| `MS_TODO_LIST_ID` | — | ID of the Microsoft ToDo list to write to. |
| `MS_TIMEZONE` | — | IANA timezone for due dates/reminders. Defaults to `Europe/Rome`. |

Set them on the function with `supabase secrets set KEY=value` (the two
`SUPABASE_*` ones are provided by the platform and don't need setting).

### 3. Microsoft ToDo — one-time setup from scratch (optional)

Skip this whole section if you don't want ToDo sync. The server only ever
*refreshes* tokens, so you bootstrap the first **refresh token** once, by hand.

**a) Register an Azure AD application**

1. Go to the [Azure Portal](https://portal.azure.com/) → **Microsoft Entra ID**
   → **App registrations** → **New registration**.
2. **Supported account types:** choose one that includes **personal Microsoft
   accounts** (Microsoft ToDo is a consumer service), e.g. *"Accounts in any
   organizational directory and personal Microsoft accounts"*.
3. **Redirect URI:** platform **Web**, value `http://localhost`. (Used only to
   capture the auth code once; it never has to actually serve a page.)
4. Register. Copy the **Application (client) ID** → this is `MS_CLIENT_ID`.
5. **Certificates & secrets** → **New client secret** → copy the secret **Value**
   (not the ID) → this is `MS_CLIENT_SECRET`.
6. **API permissions** → **Add a permission** → **Microsoft Graph** →
   **Delegated permissions** → add `Tasks.ReadWrite` and `offline_access`.

**b) Get the initial refresh token (OAuth authorization-code flow)**

1. Open this URL in a browser (replace `MS_CLIENT_ID`), sign in and consent:
   ```
   https://login.microsoftonline.com/common/oauth2/v2.0/authorize?client_id=MS_CLIENT_ID&response_type=code&redirect_uri=http://localhost&response_mode=query&scope=Tasks.ReadWrite%20offline_access
   ```
2. The browser redirects to `http://localhost/?code=…` and fails to load — that's
   expected. Copy the long `code` value from the address bar.
3. Exchange the code for tokens:
   ```bash
   curl -X POST https://login.microsoftonline.com/common/oauth2/v2.0/token \
     -d client_id=MS_CLIENT_ID \
     -d client_secret=MS_CLIENT_SECRET \
     -d grant_type=authorization_code \
     -d redirect_uri=http://localhost \
     -d scope="Tasks.ReadWrite offline_access" \
     -d code=PASTE_CODE_HERE
   ```
4. From the JSON response, copy the **`refresh_token`** and store it in Supabase:
   ```sql
   insert into ms_graph_tokens (id, refresh_token)
   values ('microsoft_todo', 'PASTE_REFRESH_TOKEN_HERE');
   ```

**c) Find the target list ID (`MS_TODO_LIST_ID`)**

Using the `access_token` from the previous response, list your ToDo lists and
pick (or create) the one you want the server to write to:

```bash
# List existing lists — copy the "id" of the one you want
curl -H "Authorization: Bearer ACCESS_TOKEN" \
  https://graph.microsoft.com/v1.0/me/todo/lists

# Or create a dedicated "Open Brain" list and use the id it returns
curl -X POST https://graph.microsoft.com/v1.0/me/todo/lists \
  -H "Authorization: Bearer ACCESS_TOKEN" \
  -H "Content-Type: application/json" \
  -d '{"displayName":"Open Brain"}'
```

Set the chosen `id` as `MS_TODO_LIST_ID`.

### 4. Deploy

```bash
supabase functions deploy open-brain --no-verify-jwt
```

### 5. Connect a client

Point an MCP client (e.g. Claude Desktop) at the function URL, passing your
`MCP_ACCESS_KEY` via the `x-brain-key` header or a `?key=` query parameter.

### Local development note

`index.ts` targets the Deno runtime. In VS Code, install the
[Deno extension](https://marketplace.visualstudio.com/items?itemName=denoland.vscode-deno)
and enable it for this workspace so the editor resolves the `Deno` global and
JSR/npm imports (otherwise you'll see "Cannot find name 'Deno'" warnings).

## Troubleshooting

| Symptom | Likely cause & fix |
| --- | --- |
| **`401 Invalid or missing access key`** | The client isn't sending the right secret. Pass `MCP_ACCESS_KEY` via the `x-brain-key` header or `?key=…`. Make sure the value matches the `MCP_ACCESS_KEY` set on the function. |
| **Every request 401s even with the key**, or the platform rejects it before your code runs | The function is enforcing Supabase JWT auth. Redeploy with `--no-verify-jwt` (this server does its own auth via `MCP_ACCESS_KEY`). |
| **`OpenRouter embeddings failed` / `metadata extraction failed`** | Bad or rate-limited `OPENROUTER_API_KEY`, or no credit on the account. Verify the key and that the models (`text-embedding-3-small`, `gpt-4o-mini`) are accessible. |
| **`search_thoughts` returns nothing** | Either nothing captured yet, or the `threshold` is too high — lower it (the tool defaults to `0.5`). Also confirm the embedding dimension is **1536** and `match_thoughts` exists. |
| **Capture works but no ToDo task is created** | Expected unless the thought has a **future** `due_date`. Past/undated thoughts are intentionally not synced. Check the confirmation message for a `⚠ ToDo sync failed` note. |
| **`Failed to read ms_graph_tokens: no row found`** | You skipped the bootstrap. Insert the `microsoft_todo` row with a valid `refresh_token` (see [step 3](#3-microsoft-todo--one-time-setup-from-scratch-optional)). |
| **`MS token refresh failed: … invalid_grant`** | The refresh token expired or was revoked (Microsoft personal-account refresh tokens lapse after ~90 days of inactivity, or after a password change). Re-run the OAuth bootstrap to get a fresh one and update the row. |
| **Task created but no notification** | Reminders are only set when the thought includes an explicit **time**. Date-only thoughts get a due date but no reminder, by design. |
| **Due date is off by one day** | `MS_TIMEZONE` doesn't match your locale. Set it to your IANA zone (e.g. `Europe/Rome`); Graph stores UTC and the server converts back on read. |
| **Claude Desktop can't connect / streaming errors** | Some connectors omit the `Accept: text/event-stream` header; the server already patches this. Ensure you're on the latest deploy and the URL includes your key. |
| **Editor shows `Cannot find name 'Deno'` / `jsr:` errors** | Install the Deno extension and enable Deno for this folder, then *Developer: Reload Window* (see the note above). It doesn't affect the deployed function. |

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
