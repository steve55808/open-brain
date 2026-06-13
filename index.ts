// Open Brain MCP server — a modified version ("mod") of OB1 by Nate B. Jones.
// Original project: https://github.com/NateBJones-Projects/OB1
// Licensed under FSL-1.1-MIT. See LICENSE.md. Original Copyright 2026 Nate B. Jones.

import "jsr:@supabase/functions-js/edge-runtime.d.ts";

import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StreamableHTTPTransport } from "@hono/mcp";
import { Hono } from "hono";
import { z } from "zod";
import { createClient } from "@supabase/supabase-js";

const SUPABASE_URL = Deno.env.get("SUPABASE_URL")!;
const SUPABASE_SERVICE_ROLE_KEY = Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!;
const OPENROUTER_API_KEY = Deno.env.get("OPENROUTER_API_KEY")!;
const MCP_ACCESS_KEY = Deno.env.get("MCP_ACCESS_KEY")!;

// Microsoft Graph / ToDo (optional — feature degrades gracefully if missing)
const MS_CLIENT_ID = Deno.env.get("MS_CLIENT_ID");
const MS_CLIENT_SECRET = Deno.env.get("MS_CLIENT_SECRET");
const MS_TODO_LIST_ID = Deno.env.get("MS_TODO_LIST_ID");
const MS_GRAPH_BASE = "https://graph.microsoft.com/v1.0";
// IANA timezone used for due dates / reminders. Configurable via env var so the
// project isn't hardcoded to a single locale; defaults to Europe/Rome.
const MS_TIMEZONE = Deno.env.get("MS_TIMEZONE") || "Europe/Rome";

const OPENROUTER_BASE = "https://openrouter.ai/api/v1";
const supabase = createClient(SUPABASE_URL, SUPABASE_SERVICE_ROLE_KEY);

async function getEmbedding(text: string): Promise<number[]> {
  const r = await fetch(`${OPENROUTER_BASE}/embeddings`, {
    method: "POST",
    headers: {
      Authorization: `Bearer ${OPENROUTER_API_KEY}`,
      "Content-Type": "application/json",
    },
    body: JSON.stringify({
      model: "openai/text-embedding-3-small",
      input: text,
    }),
  });
  if (!r.ok) {
    const msg = await r.text().catch(() => "");
    throw new Error(`OpenRouter embeddings failed: ${r.status} ${msg}`);
  }
  const d = await r.json();
  return d.data[0].embedding;
}

// Normalize a time string from the LLM into strict HH:MM (24h).
// Returns null if the input can't be parsed as a valid time.
function normalizeDueTime(t: unknown): string | null {
  if (typeof t !== "string") return null;
  const m = t.trim().match(/^(\d{1,2}):(\d{2})(?::\d{2})?$/);
  if (!m) return null;
  const h = parseInt(m[1], 10);
  const mi = parseInt(m[2], 10);
  if (h < 0 || h > 23 || mi < 0 || mi > 59) return null;
  return `${h.toString().padStart(2, "0")}:${m[2]}`;
}

// Today's date as YYYY-MM-DD in the configured local timezone.
// Using Swedish locale ('sv-SE') as a portable trick to get ISO date format.
function todayLocal(): string {
  return new Date().toLocaleDateString("sv-SE", { timeZone: MS_TIMEZONE });
}

async function extractMetadata(text: string): Promise<Record<string, unknown>> {
  const today = todayLocal();
  const fallback = { topics: ["uncategorized"], type: "observation" };

  try {
    const r = await fetch(`${OPENROUTER_BASE}/chat/completions`, {
      method: "POST",
      headers: {
        Authorization: `Bearer ${OPENROUTER_API_KEY}`,
        "Content-Type": "application/json",
      },
      body: JSON.stringify({
        model: "openai/gpt-4o-mini",
        response_format: { type: "json_object" },
        messages: [
          {
            role: "system",
            content: `Today's date is ${today}. Extract metadata from the user's captured thought. Return JSON with:
- "people": array of people mentioned (empty if none)
- "action_items": array of implied to-dos (empty if none)
- "dates_mentioned": array of dates YYYY-MM-DD (empty if none)
- "topics": array of 1-3 short topic tags (always at least one)
- "type": one of "observation", "task", "idea", "reference", "person_note"
- "due_date": ISO date YYYY-MM-DD if the thought refers to a FUTURE commitment, reminder, deadline, or scheduled event the user wants to be reminded of. Understand relative dates in both English and Italian (e.g. "Friday" / "venerdì", "May 15" / "il 15 maggio", "tomorrow at 9" / "domani alle 9", "in two weeks" / "tra due settimane"). Resolve relative dates using today's date. Set to null for past events, retrospective notes, or thoughts without temporal commitment.
- "due_time": time in HH:MM (24h, local time) if a specific time is mentioned alongside the date. null if only the date is given, or no date.
- "task_title": a short imperative summary (max 80 chars) of what to do — only if "type" is "task" OR "due_date" is set. null otherwise.
Only extract what's explicitly or strongly implied in the text.`,
          },
          { role: "user", content: text },
        ],
      }),
    });

    if (!r.ok) {
      console.error(`OpenRouter metadata extraction failed: ${r.status}`);
      return fallback;
    }

    const d = await r.json();
    return JSON.parse(d.choices[0].message.content);
  } catch (e) {
    console.error("Metadata extraction error:", (e as Error).message);
    return fallback;
  }
}

// --- Microsoft Graph helpers ---

async function getMsAccessToken(): Promise<string> {
  if (!MS_CLIENT_ID || !MS_CLIENT_SECRET) {
    throw new Error("Microsoft Graph credentials not configured (MS_CLIENT_ID / MS_CLIENT_SECRET missing)");
  }

  const { data: row, error: readErr } = await supabase
    .from("ms_graph_tokens")
    .select("refresh_token, access_token, access_token_expires_at")
    .eq("id", "microsoft_todo")
    .single();

  if (readErr || !row) {
    throw new Error(`Failed to read ms_graph_tokens: ${readErr?.message ?? "no row found"}`);
  }

  // Reuse cached access token if still valid (with 5-minute safety buffer)
  if (row.access_token && row.access_token_expires_at) {
    const expiresAt = new Date(row.access_token_expires_at).getTime();
    if (expiresAt > Date.now() + 5 * 60 * 1000) {
      return row.access_token;
    }
  }

  // Otherwise, refresh
  const body = new URLSearchParams({
    client_id: MS_CLIENT_ID,
    client_secret: MS_CLIENT_SECRET,
    refresh_token: row.refresh_token,
    grant_type: "refresh_token",
    scope: "Tasks.ReadWrite offline_access",
  });

  const r = await fetch("https://login.microsoftonline.com/common/oauth2/v2.0/token", {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body,
  });

  if (!r.ok) {
    const txt = await r.text().catch(() => "");
    throw new Error(`MS token refresh failed: ${r.status} ${txt}`);
  }

  const tok = await r.json();

  // Persist new tokens (rotate refresh_token if Microsoft returned a new one)
  const newExpiresAt = new Date(Date.now() + (tok.expires_in - 60) * 1000).toISOString();
  const { error: updateErr } = await supabase
    .from("ms_graph_tokens")
    .update({
      access_token: tok.access_token,
      access_token_expires_at: newExpiresAt,
      refresh_token: tok.refresh_token ?? row.refresh_token,
      updated_at: new Date().toISOString(),
    })
    .eq("id", "microsoft_todo");

  if (updateErr) {
    // Don't fail — the access token is still good for this call
    console.error("Warning: failed to persist MS tokens:", updateErr.message);
  }

  return tok.access_token;
}

async function createMsTodoTask(params: {
  title: string;
  body?: string;
  dueDate: string; // YYYY-MM-DD
  dueTime?: string | null; // HH:MM in local time
}): Promise<string> {
  if (!MS_TODO_LIST_ID) {
    throw new Error("MS_TODO_LIST_ID not configured");
  }

  const accessToken = await getMsAccessToken();

  // Build dueDateTime — Graph expects local datetime + IANA timezone.
  // For date-only thoughts, default to noon to avoid timezone edge cases
  // that could shift the date when displayed.
  const datetimeStr = params.dueTime
    ? `${params.dueDate}T${params.dueTime}:00`
    : `${params.dueDate}T12:00:00`;

  const taskPayload: Record<string, unknown> = {
    title: params.title,
    dueDateTime: {
      dateTime: datetimeStr,
      timeZone: MS_TIMEZONE,
    },
  };

  if (params.body) {
    taskPayload.body = {
      content: params.body,
      contentType: "text",
    };
  }

  // Reminder ONLY when the user gave us an explicit time — otherwise the task
  // appears in ToDo with a due date but no notification.
  if (params.dueTime) {
    taskPayload.isReminderOn = true;
    taskPayload.reminderDateTime = {
      dateTime: datetimeStr,
      timeZone: MS_TIMEZONE,
    };
  } else {
    taskPayload.isReminderOn = false;
  }

  const r = await fetch(
    `${MS_GRAPH_BASE}/me/todo/lists/${encodeURIComponent(MS_TODO_LIST_ID)}/tasks`,
    {
      method: "POST",
      headers: {
        Authorization: `Bearer ${accessToken}`,
        "Content-Type": "application/json",
      },
      body: JSON.stringify(taskPayload),
    }
  );

  if (!r.ok) {
    const txt = await r.text().catch(() => "");
    throw new Error(`Graph create task failed: ${r.status} ${txt}`);
  }

  const data = await r.json();
  return data.id as string;
}

async function msPatchTodoTask(
  msTaskId: string,
  patch: Record<string, unknown>
): Promise<void> {
  if (!MS_TODO_LIST_ID) throw new Error("MS_TODO_LIST_ID not configured");
  const accessToken = await getMsAccessToken();
  const r = await fetch(
    `${MS_GRAPH_BASE}/me/todo/lists/${encodeURIComponent(MS_TODO_LIST_ID)}/tasks/${encodeURIComponent(msTaskId)}`,
    {
      method: "PATCH",
      headers: {
        Authorization: `Bearer ${accessToken}`,
        "Content-Type": "application/json",
      },
      body: JSON.stringify(patch),
    }
  );
  if (!r.ok) {
    const txt = await r.text().catch(() => "");
    throw new Error(`Graph PATCH task failed: ${r.status} ${txt}`);
  }
}

async function msDeleteTodoTask(msTaskId: string): Promise<void> {
  if (!MS_TODO_LIST_ID) throw new Error("MS_TODO_LIST_ID not configured");
  const accessToken = await getMsAccessToken();
  const r = await fetch(
    `${MS_GRAPH_BASE}/me/todo/lists/${encodeURIComponent(MS_TODO_LIST_ID)}/tasks/${encodeURIComponent(msTaskId)}`,
    {
      method: "DELETE",
      headers: { Authorization: `Bearer ${accessToken}` },
    }
  );
  // Treat 404 as success (already gone). Anything else non-2xx is an error.
  if (!r.ok && r.status !== 404) {
    const txt = await r.text().catch(() => "");
    throw new Error(`Graph DELETE task failed: ${r.status} ${txt}`);
  }
}

async function msListTodoTasks(params: {
  status?: "open" | "completed" | "all";
  limit?: number;
}): Promise<Record<string, unknown>[]> {
  if (!MS_TODO_LIST_ID) throw new Error("MS_TODO_LIST_ID not configured");
  const accessToken = await getMsAccessToken();

  const url = new URL(
    `${MS_GRAPH_BASE}/me/todo/lists/${encodeURIComponent(MS_TODO_LIST_ID)}/tasks`
  );
  if (params.status === "open") {
    url.searchParams.set("$filter", "status ne 'completed'");
  } else if (params.status === "completed") {
    url.searchParams.set("$filter", "status eq 'completed'");
  }
  url.searchParams.set("$top", String(params.limit ?? 25));
  url.searchParams.set("$orderby", "createdDateTime desc");

  const r = await fetch(url.toString(), {
    headers: { Authorization: `Bearer ${accessToken}` },
  });
  if (!r.ok) {
    const txt = await r.text().catch(() => "");
    throw new Error(`Graph list tasks failed: ${r.status} ${txt}`);
  }
  const data = await r.json();
  return (data.value || []) as Record<string, unknown>[];
}

async function msFetchTodoTask(msTaskId: string): Promise<Record<string, unknown> | null> {
  if (!MS_TODO_LIST_ID) throw new Error("MS_TODO_LIST_ID not configured");
  const accessToken = await getMsAccessToken();
  const r = await fetch(
    `${MS_GRAPH_BASE}/me/todo/lists/${encodeURIComponent(MS_TODO_LIST_ID)}/tasks/${encodeURIComponent(msTaskId)}`,
    { headers: { Authorization: `Bearer ${accessToken}` } }
  );
  if (r.status === 404) return null;
  if (!r.ok) {
    const txt = await r.text().catch(() => "");
    throw new Error(`Graph fetch task failed: ${r.status} ${txt}`);
  }
  return await r.json();
}

// Resolves either an Open Brain thought UUID or a raw Microsoft Graph task ID
// to a (msTaskId, optional thoughtId) pair. Throws if a UUID is given but the
// thought doesn't exist or has no linked ToDo task.
async function resolveTaskId(id: string): Promise<{
  msTaskId: string;
  thoughtId: string | null;
}> {
  const isUuid = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(id);

  if (isUuid) {
    const { data, error } = await supabase
      .from("thoughts")
      .select("id, metadata")
      .eq("id", id)
      .maybeSingle();
    if (error) throw new Error(`Failed to read thought: ${error.message}`);
    if (!data) throw new Error(`No thought found with ID ${id}`);
    const meta = (data.metadata as Record<string, unknown>) || {};
    if (typeof meta.ms_todo_task_id !== "string") {
      throw new Error(`Thought ${id} has no linked ToDo task`);
    }
    return { msTaskId: meta.ms_todo_task_id, thoughtId: data.id as string };
  }

  // Treat as raw MS task ID. Best-effort lookup of linked thought.
  const { data } = await supabase
    .from("thoughts")
    .select("id")
    .eq("metadata->>ms_todo_task_id", id)
    .maybeSingle();
  return { msTaskId: id, thoughtId: (data?.id as string | undefined) ?? null };
}

// Marks a thought as closed in Open Brain (preserves it as historical record).
// Idempotent: if the thought is already closed, the original timestamp/reason
// are preserved so the historical record reflects the first closure.
// Best-effort: failures are logged but do not fail the caller.
async function markThoughtClosed(
  thoughtId: string,
  reason: "completed" | "deleted"
): Promise<void> {
  const { data, error } = await supabase
    .from("thoughts")
    .select("metadata")
    .eq("id", thoughtId)
    .maybeSingle();
  if (error || !data) {
    console.error(`markThoughtClosed: failed to read thought ${thoughtId}`);
    return;
  }
  const meta = (data.metadata as Record<string, unknown>) || {};

  // Idempotency: if already closed, leave the existing record intact.
  if (typeof meta.completed_at === "string") {
    return;
  }

  const updated = {
    ...meta,
    completed_at: new Date().toISOString(),
    closed_reason: reason,
  };
  const { error: updErr } = await supabase
    .from("thoughts")
    .update({ metadata: updated })
    .eq("id", thoughtId);
  if (updErr) {
    console.error(`markThoughtClosed: update failed for ${thoughtId}: ${updErr.message}`);
  }
}

// --- MCP Server Setup ---

const server = new McpServer({
  name: "open-brain",
  version: "1.0.0",
});

// Tool 1: Semantic Search
server.registerTool(
  "search_thoughts",
  {
    title: "Search Thoughts",
    description:
      "Search captured thoughts by meaning. Use this when the user asks about a topic, person, or idea they've previously captured.",
    inputSchema: {
      query: z.string().describe("What to search for"),
      limit: z.number().optional().default(10),
      threshold: z.number().optional().default(0.5),
    },
  },
  async ({ query, limit, threshold }) => {
    try {
      const qEmb = await getEmbedding(query);
      const { data, error } = await supabase.rpc("match_thoughts", {
        query_embedding: qEmb,
        match_threshold: threshold,
        match_count: limit,
        filter: {},
      });

      if (error) {
        return {
          content: [{ type: "text" as const, text: `Search error: ${error.message}` }],
          isError: true,
        };
      }

      if (!data || data.length === 0) {
        return {
          content: [{ type: "text" as const, text: `No thoughts found matching "${query}".` }],
        };
      }

      const results = data.map(
        (
          t: {
            id: string;
            content: string;
            metadata: Record<string, unknown>;
            similarity: number;
            created_at: string;
          },
          i: number
        ) => {
          const m = t.metadata || {};
          const parts = [
            `--- Result ${i + 1} (${(t.similarity * 100).toFixed(1)}% match) ---`,
            `ID: ${t.id}`,
            `Captured: ${new Date(t.created_at).toLocaleDateString()}`,
            `Type: ${m.type || "unknown"}`,
          ];
          if (Array.isArray(m.topics) && m.topics.length)
            parts.push(`Topics: ${(m.topics as string[]).join(", ")}`);
          if (Array.isArray(m.people) && m.people.length)
            parts.push(`People: ${(m.people as string[]).join(", ")}`);
          if (Array.isArray(m.action_items) && m.action_items.length)
            parts.push(`Actions: ${(m.action_items as string[]).join("; ")}`);
          parts.push(`\n${t.content}`);
          return parts.join("\n");
        }
      );

      return {
        content: [
          {
            type: "text" as const,
            text: `Found ${data.length} thought(s):\n\n${results.join("\n\n")}`,
          },
        ],
      };
    } catch (err: unknown) {
      return {
        content: [{ type: "text" as const, text: `Error: ${(err as Error).message}` }],
        isError: true,
      };
    }
  }
);

// Tool 2: List Recent
server.registerTool(
  "list_thoughts",
  {
    title: "List Recent Thoughts",
    description:
      "List recently captured thoughts with optional filters by type, topic, person, or time range.",
    inputSchema: {
      limit: z.number().optional().default(10),
      type: z.string().optional().describe("Filter by type: observation, task, idea, reference, person_note"),
      topic: z.string().optional().describe("Filter by topic tag"),
      person: z.string().optional().describe("Filter by person mentioned"),
      days: z.number().optional().describe("Only thoughts from the last N days"),
    },
  },
  async ({ limit, type, topic, person, days }) => {
    try {
      let q = supabase
        .from("thoughts")
        .select("id, content, metadata, created_at")
        .order("created_at", { ascending: false })
        .limit(limit);

      if (type) q = q.contains("metadata", { type });
      if (topic) q = q.contains("metadata", { topics: [topic] });
      if (person) q = q.contains("metadata", { people: [person] });
      if (days) {
        const since = new Date();
        since.setDate(since.getDate() - days);
        q = q.gte("created_at", since.toISOString());
      }

      const { data, error } = await q;

      if (error) {
        return {
          content: [{ type: "text" as const, text: `Error: ${error.message}` }],
          isError: true,
        };
      }

      if (!data || !data.length) {
        return { content: [{ type: "text" as const, text: "No thoughts found." }] };
      }

      const results = data.map(
        (
          t: { id: string; content: string; metadata: Record<string, unknown>; created_at: string },
          i: number
        ) => {
          const m = t.metadata || {};
          const tags = Array.isArray(m.topics) ? (m.topics as string[]).join(", ") : "";
          return `${i + 1}. [${new Date(t.created_at).toLocaleDateString()}] (${m.type || "??"}${tags ? " - " + tags : ""})\n   ID: ${t.id}\n   ${t.content}`;
        }
      );

      return {
        content: [
          {
            type: "text" as const,
            text: `${data.length} recent thought(s):\n\n${results.join("\n\n")}`,
          },
        ],
      };
    } catch (err: unknown) {
      return {
        content: [{ type: "text" as const, text: `Error: ${(err as Error).message}` }],
        isError: true,
      };
    }
  }
);

// Tool 3: Stats
server.registerTool(
  "thought_stats",
  {
    title: "Thought Statistics",
    description: "Get a summary of all captured thoughts: totals, types, top topics, and people.",
    inputSchema: {},
  },
  async () => {
    try {
      const { count } = await supabase
        .from("thoughts")
        .select("*", { count: "exact", head: true });

      const { data, error: dataError } = await supabase
        .from("thoughts")
        .select("metadata, created_at")
        .order("created_at", { ascending: false });

      if (dataError) {
        return {
          content: [{ type: "text" as const, text: `Error fetching thoughts: ${dataError.message}` }],
          isError: true,
        };
      }

      const types: Record<string, number> = {};
      const topics: Record<string, number> = {};
      const people: Record<string, number> = {};

      for (const r of data || []) {
        const m = (r.metadata || {}) as Record<string, unknown>;
        if (m.type) types[m.type as string] = (types[m.type as string] || 0) + 1;
        if (Array.isArray(m.topics))
          for (const t of m.topics) topics[t as string] = (topics[t as string] || 0) + 1;
        if (Array.isArray(m.people))
          for (const p of m.people) people[p as string] = (people[p as string] || 0) + 1;
      }

      const sort = (o: Record<string, number>): [string, number][] =>
        Object.entries(o)
          .sort((a, b) => b[1] - a[1])
          .slice(0, 10);

      const lines: string[] = [
        `Total thoughts: ${count}`,
        `Date range: ${
          data?.length
            ? new Date(data[data.length - 1].created_at).toLocaleDateString() +
              " → " +
              new Date(data[0].created_at).toLocaleDateString()
            : "N/A"
        }`,
        "",
        "Types:",
        ...sort(types).map(([k, v]) => `  ${k}: ${v}`),
      ];

      if (Object.keys(topics).length) {
        lines.push("", "Top topics:");
        for (const [k, v] of sort(topics)) lines.push(`  ${k}: ${v}`);
      }

      if (Object.keys(people).length) {
        lines.push("", "People mentioned:");
        for (const [k, v] of sort(people)) lines.push(`  ${k}: ${v}`);
      }

      return { content: [{ type: "text" as const, text: lines.join("\n") }] };
    } catch (err: unknown) {
      return {
        content: [{ type: "text" as const, text: `Error: ${(err as Error).message}` }],
        isError: true,
      };
    }
  }
);

// Tool 4: Capture Thought (with optional Microsoft ToDo sync)
server.registerTool(
  "capture_thought",
  {
    title: "Capture Thought",
    description:
      "Save a new thought to the Open Brain. Generates an embedding and extracts metadata automatically. If the thought is a task or contains a future date/deadline, it is also synced to Microsoft ToDo. Use this when the user wants to save something to their brain directly from any AI client — notes, insights, decisions, reminders, or migrated content from other systems.",
    inputSchema: {
      content: z.string().describe("The thought to capture — a clear, standalone statement that will make sense when retrieved later by any AI"),
    },
  },
  async ({ content }) => {
    try {
      const [embedding, metadata] = await Promise.all([
        getEmbedding(content),
        extractMetadata(content),
      ]);

      const meta = metadata as Record<string, unknown>;

      // Determine whether to also create a Microsoft ToDo task.
      // Per design: any thought that carries a valid future date triggers sync.
      // (This subsumes "type === task with date" since both clauses require a date.)
      const dueDate = typeof meta.due_date === "string" ? meta.due_date : null;
      const dueTime = normalizeDueTime(meta.due_time);
      const isValidDate = dueDate !== null && /^\d{4}-\d{2}-\d{2}$/.test(dueDate);
      const isFuture = isValidDate && dueDate >= todayLocal();
      const shouldSyncToTodo = isValidDate && isFuture;

      let msTaskId: string | null = null;
      let syncError: string | null = null;

      if (shouldSyncToTodo && MS_CLIENT_ID && MS_CLIENT_SECRET && MS_TODO_LIST_ID) {
        try {
          const rawTitle =
            (typeof meta.task_title === "string" && (meta.task_title as string).trim()) ||
            content.split("\n")[0];
          const title = rawTitle.slice(0, 80);

          msTaskId = await createMsTodoTask({
            title,
            body: content,
            dueDate: dueDate as string,
            dueTime,
          });
        } catch (e) {
          syncError = (e as Error).message;
          console.error("MS ToDo sync failed:", syncError);
        }
      } else if (isValidDate && !isFuture) {
        console.log(`Skipping ToDo sync: due_date ${dueDate} is in the past`);
      }

      // Persist thought, including ms_todo_task_id when synced (for future bidirectional sync)
      const finalMetadata = {
        ...metadata,
        source: "mcp",
        ...(msTaskId ? { ms_todo_task_id: msTaskId } : {}),
      };

      const { data: upsertResult, error: upsertError } = await supabase
        .from("thoughts")
        .insert({
          content,
          embedding,
          metadata: finalMetadata,
        })
        .select("id")
        .single();

      if (upsertError) {
        return {
          content: [{ type: "text" as const, text: `Failed to capture: ${upsertError.message}` }],
          isError: true,
        };
      }

      const thoughtId = upsertResult?.id;
      let confirmation = `Captured as ${meta.type || "thought"}`;
      if (thoughtId) confirmation += ` (ID: ${thoughtId})`;
      if (Array.isArray(meta.topics) && meta.topics.length)
        confirmation += ` — ${(meta.topics as string[]).join(", ")}`;
      if (Array.isArray(meta.people) && meta.people.length)
        confirmation += ` | People: ${(meta.people as string[]).join(", ")}`;
      if (Array.isArray(meta.action_items) && meta.action_items.length)
        confirmation += ` | Actions: ${(meta.action_items as string[]).join("; ")}`;
      if (msTaskId) {
        const dueStr = dueTime ? `${dueDate} ${dueTime}` : dueDate;
        confirmation += ` | ✓ ToDo task created (due ${dueStr})`;
      } else if (syncError) {
        confirmation += ` | ⚠ ToDo sync failed: ${syncError}`;
      }

      return {
        content: [{ type: "text" as const, text: confirmation }],
      };
    } catch (err: unknown) {
      return {
        content: [{ type: "text" as const, text: `Error: ${(err as Error).message}` }],
        isError: true,
      };
    }
  }
);

// Tool 5: Delete Thought
server.registerTool(
  "delete_thought",
  {
    title: "Delete Thought",
    description:
      "Permanently delete a thought by its ID. Use list_thoughts or search_thoughts first to find the ID.",
    inputSchema: {
      id: z.string().describe("The UUID of the thought to delete"),
    },
  },
  async ({ id }: { id: string }) => {
    try {
      // Before deleting, check if there's a linked ToDo task and delete it too,
      // to avoid leaving orphans in Microsoft ToDo.
      const { data: existing } = await supabase
        .from("thoughts")
        .select("metadata")
        .eq("id", id)
        .maybeSingle();

      const meta = (existing?.metadata as Record<string, unknown>) || {};
      const linkedTaskId =
        typeof meta.ms_todo_task_id === "string" ? meta.ms_todo_task_id : null;

      let todoSyncNote = "";
      if (linkedTaskId && MS_CLIENT_ID && MS_CLIENT_SECRET && MS_TODO_LIST_ID) {
        try {
          await msDeleteTodoTask(linkedTaskId);
          todoSyncNote = " (linked ToDo task also deleted)";
        } catch (e) {
          // Don't block thought deletion if Graph fails — log and continue.
          console.error("Failed to delete linked ToDo task:", (e as Error).message);
          todoSyncNote = " (warning: linked ToDo task could not be deleted, may be orphan)";
        }
      }

      const { data, error } = await supabase.from("thoughts").delete().eq("id", id).select("id");
      if (error) {
        return {
          content: [{ type: "text" as const, text: `Error: ${error.message}` }],
          isError: true,
        };
      }
      if (!data || data.length === 0) {
        return {
          content: [{ type: "text" as const, text: `No thought found with ID ${id}.` }],
          isError: true,
        };
      }
      return { content: [{ type: "text" as const, text: `Thought ${id} deleted${todoSyncNote}.` }] };
    } catch (err: unknown) {
      return {
        content: [{ type: "text" as const, text: `Error: ${(err as Error).message}` }],
        isError: true,
      };
    }
  }
);

// Tool 6: Update Thought
server.registerTool(
  "update_thought",
  {
    title: "Update Thought",
    description:
      "Update the content of an existing thought by its ID. Re-generates the embedding and metadata automatically. Use list_thoughts or search_thoughts first to find the ID.",
    inputSchema: {
      id: z.string().describe("The UUID of the thought to update"),
      content: z.string().describe("The new content to replace the existing thought"),
    },
  },
  async ({ id, content }: { id: string; content: string }) => {
    try {
      const { data: existing, error: checkError } = await supabase
        .from("thoughts")
        .select("id, metadata")
        .eq("id", id)
        .maybeSingle();

      if (checkError) {
        return {
          content: [{ type: "text" as const, text: `Error: ${checkError.message}` }],
          isError: true,
        };
      }

      if (!existing) {
        return {
          content: [{ type: "text" as const, text: `No thought found with ID ${id}.` }],
          isError: true,
        };
      }

      const [embedding, metadata] = await Promise.all([
        getEmbedding(content),
        extractMetadata(content),
      ]);

      // Preserve ms_todo_task_id link if the original thought had one,
      // so the connection to the existing ToDo task isn't silently lost.
      const existingMeta = (existing.metadata as Record<string, unknown>) || {};
      const preservedTaskId =
        typeof existingMeta.ms_todo_task_id === "string"
          ? { ms_todo_task_id: existingMeta.ms_todo_task_id }
          : {};

      const { error } = await supabase
        .from("thoughts")
        .update({
          content,
          embedding,
          metadata: { ...metadata, source: "mcp", ...preservedTaskId },
        })
        .eq("id", id);

      if (error) {
        return {
          content: [{ type: "text" as const, text: `Error: ${error.message}` }],
          isError: true,
        };
      }

      const meta = metadata as Record<string, unknown>;
      let confirmation = `Updated as ${meta.type || "thought"}`;
      if (Array.isArray(meta.topics) && meta.topics.length)
        confirmation += ` — ${(meta.topics as string[]).join(", ")}`;

      return { content: [{ type: "text" as const, text: confirmation }] };
    } catch (err: unknown) {
      return {
        content: [{ type: "text" as const, text: `Error: ${(err as Error).message}` }],
        isError: true,
      };
    }
  }
);

// Tool 7: List ToDo Tasks
server.registerTool(
  "list_todo_tasks",
  {
    title: "List ToDo Tasks",
    description:
      "List tasks in the user's 'Open Brain' list on Microsoft ToDo. Use to see what's pending or completed, or to find a specific task before updating/completing/deleting it. Operates only on the Open Brain list, never other lists.",
    inputSchema: {
      status: z
        .enum(["open", "completed", "all"])
        .optional()
        .default("open")
        .describe("Filter by status. Default: open (incomplete tasks only)"),
      limit: z.number().optional().default(25).describe("Max tasks to return"),
    },
  },
  async ({ status, limit }) => {
    try {
      const tasks = await msListTodoTasks({ status, limit });
      if (!tasks.length) {
        const label = status === "all" ? "" : `${status} `;
        return {
          content: [{ type: "text" as const, text: `No ${label}tasks found.` }],
        };
      }

      const lines = tasks.map((t, i) => {
        const title = (t.title as string) ?? "(no title)";
        const taskId = t.id as string;
        const taskStatus = (t.status as string) ?? "unknown";
        const completed = taskStatus === "completed" ? " ✓" : "";

        const parts = [`${i + 1}. ${title}${completed}`, `   MS_ID: ${taskId}`];

        const due = t.dueDateTime as { dateTime?: string; timeZone?: string } | undefined;
        if (due?.dateTime) {
          // Microsoft Graph normalizes dueDateTime to UTC on read, regardless of
          // the timezone we used to create it. Convert back to local timezone
          // so the displayed date matches what the user sees in the ToDo app.
          const utcDate = new Date(
            due.dateTime.endsWith("Z") ? due.dateTime : due.dateTime + "Z"
          );
          const localDate = utcDate.toLocaleDateString("sv-SE", {
            timeZone: MS_TIMEZONE,
          });
          const reminderInfo = t.isReminderOn ? " 🔔 reminder set" : "";
          parts.push(`   Due: ${localDate}${reminderInfo}`);
        }

        parts.push(`   Status: ${taskStatus}`);

        const body = t.body as { content?: string } | undefined;
        if (body?.content && body.content.trim()) {
          const firstLine = body.content.split("\n")[0];
          const preview = firstLine.slice(0, 100);
          const truncated = body.content.length > 100 ? "..." : "";
          parts.push(`   Body: ${preview}${truncated}`);
        }

        return parts.join("\n");
      });

      return {
        content: [
          {
            type: "text" as const,
            text: `${tasks.length} task(s):\n\n${lines.join("\n\n")}`,
          },
        ],
      };
    } catch (err: unknown) {
      return {
        content: [{ type: "text" as const, text: `Error: ${(err as Error).message}` }],
        isError: true,
      };
    }
  }
);

// Tool 8: Complete ToDo Task
server.registerTool(
  "complete_todo_task",
  {
    title: "Complete ToDo Task",
    description:
      "Mark a task as completed in Microsoft ToDo. Accepts either a Microsoft task ID or an Open Brain thought UUID. If linked to an Open Brain thought, also marks the thought as completed (preserved as historical record with completed_at timestamp).",
    inputSchema: {
      id: z
        .string()
        .describe("Either the Microsoft task ID (long opaque string) or the Open Brain thought UUID"),
    },
  },
  async ({ id }) => {
    try {
      const { msTaskId, thoughtId } = await resolveTaskId(id);

      // Check current state of the task in ToDo
      const existing = await msFetchTodoTask(msTaskId);

      // Task no longer exists in Microsoft ToDo (e.g. deleted manually from the app).
      if (!existing) {
        let confirmation = `Task no longer exists in Microsoft ToDo (may have been deleted manually).`;
        if (thoughtId) {
          await markThoughtClosed(thoughtId, "deleted");
          confirmation += ` Open Brain thought ${thoughtId} marked as deleted.`;
        }
        return { content: [{ type: "text" as const, text: confirmation }] };
      }

      // Short-circuit if task is already completed in ToDo, to preserve original completion timestamp.
      if (existing.status === "completed") {
        let confirmation = `Task already completed in ToDo`;
        if (thoughtId) {
          await markThoughtClosed(thoughtId, "completed");
          confirmation += ` | Open Brain link verified`;
        }
        return { content: [{ type: "text" as const, text: confirmation }] };
      }

      // Microsoft expects completedDateTime alongside status='completed'.
      // Without trailing 'Z' since timeZone is provided separately.
      const nowIso = new Date().toISOString().slice(0, -1);
      await msPatchTodoTask(msTaskId, {
        status: "completed",
        completedDateTime: { dateTime: nowIso, timeZone: "UTC" },
      });

      let confirmation = `✓ Task completed in ToDo`;
      if (thoughtId) {
        await markThoughtClosed(thoughtId, "completed");
        confirmation += ` | Open Brain thought ${thoughtId} marked completed`;
      }

      return { content: [{ type: "text" as const, text: confirmation }] };
    } catch (err: unknown) {
      return {
        content: [{ type: "text" as const, text: `Error: ${(err as Error).message}` }],
        isError: true,
      };
    }
  }
);

// Tool 9: Update ToDo Task
server.registerTool(
  "update_todo_task",
  {
    title: "Update ToDo Task",
    description:
      "Update fields of a task in Microsoft ToDo. Pass only the fields to change. Accepts either a Microsoft task ID or an Open Brain thought UUID. To change time, pass due_date as well (cannot change time without re-specifying date).",
    inputSchema: {
      id: z
        .string()
        .describe("Either the Microsoft task ID or the Open Brain thought UUID"),
      title: z.string().optional().describe("New task title"),
      due_date: z
        .string()
        .optional()
        .describe("New due date in YYYY-MM-DD format"),
      due_time: z
        .string()
        .optional()
        .describe(
          "New due time in HH:MM format. Pass with due_date to set a reminder. Pass empty string with due_date to remove the reminder."
        ),
      body: z.string().optional().describe("New task body/notes"),
    },
  },
  async ({ id, title, due_date, due_time, body }) => {
    try {
      const { msTaskId } = await resolveTaskId(id);

      const patch: Record<string, unknown> = {};

      if (title !== undefined) patch.title = title.slice(0, 255);
      if (body !== undefined) patch.body = { content: body, contentType: "text" };

      if (due_date !== undefined) {
        if (!/^\d{4}-\d{2}-\d{2}$/.test(due_date)) {
          throw new Error(`Invalid due_date format: '${due_date}' (expected YYYY-MM-DD)`);
        }
        const normalizedTime = due_time ? normalizeDueTime(due_time) : null;
        const dt = normalizedTime
          ? `${due_date}T${normalizedTime}:00`
          : `${due_date}T12:00:00`;
        patch.dueDateTime = { dateTime: dt, timeZone: MS_TIMEZONE };
        if (normalizedTime) {
          patch.isReminderOn = true;
          patch.reminderDateTime = { dateTime: dt, timeZone: MS_TIMEZONE };
        } else {
          patch.isReminderOn = false;
        }
      } else if (due_time !== undefined) {
        throw new Error("To change due_time, please also provide due_date");
      }

      if (Object.keys(patch).length === 0) {
        throw new Error("No fields to update");
      }

      await msPatchTodoTask(msTaskId, patch);

      return {
        content: [
          {
            type: "text" as const,
            text: `Task updated. Changed: ${Object.keys(patch).join(", ")}`,
          },
        ],
      };
    } catch (err: unknown) {
      return {
        content: [{ type: "text" as const, text: `Error: ${(err as Error).message}` }],
        isError: true,
      };
    }
  }
);

// Tool 10: Delete ToDo Task
server.registerTool(
  "delete_todo_task",
  {
    title: "Delete ToDo Task",
    description:
      "Permanently delete a task from Microsoft ToDo. REQUIRES explicit confirmation: first call returns a confirmation prompt with the task title, second call with confirm=true performs the deletion. Accepts either a Microsoft task ID or an Open Brain thought UUID. If linked to an Open Brain thought, also marks the thought as deleted (preserved as historical record).",
    inputSchema: {
      id: z
        .string()
        .describe("Either the Microsoft task ID or the Open Brain thought UUID"),
      confirm: z
        .boolean()
        .optional()
        .default(false)
        .describe(
          "Must be set to true to actually perform the deletion. Default false returns a confirmation prompt."
        ),
    },
  },
  async ({ id, confirm }) => {
    try {
      const { msTaskId, thoughtId } = await resolveTaskId(id);

      if (!confirm) {
        const task = await msFetchTodoTask(msTaskId);

        // Task no longer exists in ToDo — no deletion needed.
        if (!task) {
          let msg = `Task no longer exists in Microsoft ToDo (may have been deleted manually).`;
          if (thoughtId) {
            await markThoughtClosed(thoughtId, "deleted");
            msg += ` Open Brain thought ${thoughtId} marked as deleted.`;
          }
          return { content: [{ type: "text" as const, text: msg }] };
        }

        const taskTitle = (task.title as string) ?? "(unknown)";
        const linkInfo = thoughtId
          ? ` Linked Open Brain thought ${thoughtId} will also be marked as deleted.`
          : "";
        return {
          content: [
            {
              type: "text" as const,
              text: `⚠ Confirmation required to delete task: "${taskTitle}".${linkInfo}\nCall this tool again with confirm: true to proceed.`,
            },
          ],
        };
      }

      await msDeleteTodoTask(msTaskId);

      let confirmation = `✗ Task deleted from ToDo`;
      if (thoughtId) {
        await markThoughtClosed(thoughtId, "deleted");
        confirmation += ` | Open Brain thought ${thoughtId} marked as deleted`;
      }

      return { content: [{ type: "text" as const, text: confirmation }] };
    } catch (err: unknown) {
      return {
        content: [{ type: "text" as const, text: `Error: ${(err as Error).message}` }],
        isError: true,
      };
    }
  }
);

// --- Hono App with Auth + CORS ---

const corsHeaders = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "authorization, x-client-info, apikey, content-type, x-brain-key, accept, mcp-session-id",
  "Access-Control-Allow-Methods": "GET, POST, OPTIONS, DELETE",
};

const app = new Hono();

// CORS preflight — required for browser/Electron-based clients (Claude Desktop, claude.ai)
app.options("*", (c) => {
  return c.text("ok", 200, corsHeaders);
});

app.all("*", async (c) => {
  // Accept access key via header OR URL query parameter
  const provided = c.req.header("x-brain-key") || new URL(c.req.url).searchParams.get("key");
  if (!provided || provided !== MCP_ACCESS_KEY) {
    return c.json({ error: "Invalid or missing access key" }, 401, corsHeaders);
  }

  // Fix: Claude Desktop connectors don't send the Accept header that
  // StreamableHTTPTransport requires. Build a patched request if missing.
  // See: https://github.com/NateBJones-Projects/OB1/issues/33
  if (!c.req.header("accept")?.includes("text/event-stream")) {
    const headers = new Headers(c.req.raw.headers);
    headers.set("Accept", "application/json, text/event-stream");
    const patched = new Request(c.req.raw.url, {
      method: c.req.raw.method,
      headers,
      body: c.req.raw.body,
      // @ts-ignore -- duplex required for streaming body in Deno
      duplex: "half",
    });
    Object.defineProperty(c.req, "raw", { value: patched, writable: true });
  }

  const transport = new StreamableHTTPTransport();
  await server.connect(transport);
  return transport.handleRequest(c);
});

Deno.serve(app.fetch);