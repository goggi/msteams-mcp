# Copilot OpenAI-compatible shim (experimental)

`src/copilot/openai-server.ts` serves Microsoft Copilot as an OpenAI-compatible
chat API so coding agents such as OpenCode can use it as a model. It reuses the
Copilot WebSocket client (`client.ts`) and its browser-captured session.

## Run

Installed as the user service `copilot-openai-shim` (enabled, starts at boot):
`systemctl --user restart copilot-openai-shim` after code changes,
`journalctl --user -u copilot-openai-shim` for the request log. Manually:

```bash
npx tsx src/copilot/openai-server.ts --port 18765
```

- Listens on `127.0.0.1` only and rejects any other `Host` header.
- Every request needs `Authorization: Bearer <key>`. The key is created on first
  run in `~/.teams-mcp-server/copilot-openai-key` (mode 0600).
- Expired Copilot sessions are refreshed with one headless browser attempt; if
  that fails, run `msteams copilot_login`.
- Logs one line per request (model, sizes, tool calls, correction reason,
  early answers, timings), never prompt text.
  `COPILOT_SHIM_DUMP_DIR=<dir>` writes every prompt and reply to files for
  debugging; they contain the whole conversation, so leave it off otherwise.

Models: `copilot-quick` (quick_response), `copilot-auto` (auto) and
`copilot-deep` (think_deeper).

## OpenCode provider

```json
"provider": {
  "copilot-bridge": {
    "npm": "@ai-sdk/openai-compatible",
    "name": "M365 Copilot (local bridge)",
    "options": {
      "baseURL": "http://127.0.0.1:18765/v1",
      "apiKey": "{file:~/.teams-mcp-server/copilot-openai-key}"
    },
    "models": {
      "copilot-quick": { "name": "Copilot Quick", "tool_call": true, "limit": { "context": 100000, "output": 16000 } }
    }
  }
}
```

## How it works

- **Tool calls.** Copilot has no native tool calling. The first turn describes
  the agent's tools and asks for one JSON object per reply:
  `{"tool_calls":[{"name":"...","arguments":{...}}]}` or `{"message":"..."}`.
  Replies are parsed into OpenAI `tool_calls`. Invalid JSON, unknown tools,
  plain text, or a reply claiming it cannot reach the user's files get one
  correction turn in the same conversation.
- **Conversations.** OpenCode resends the whole history each request. The shim
  remembers which Copilot conversation produced each assistant reply (keyed by a
  hash of the history up to it) and sends only the new messages (tool results,
  user turns) as the next turn. The map is kept in
  `~/.teams-mcp-server/copilot-openai-conversations.json` (0600; hashes,
  conversation IDs and last-used times only, no message text, newest 5000
  entries), so threads keep their Copilot conversation across restarts. Edited
  or compacted history, or no match, starts a new conversation with the full
  prompt.
- **Idle cleanup.** Bridge chats unused for 7 days are deleted from the user's
  Copilot history (`COPILOT_SHIM_IDLE_DAYS`, `0` disables). Only conversations
  in the bridge's own map are candidates; the user's other Copilot chats are
  never touched. It runs 10 minutes after start and then every 6 hours, at most
  50 deletes a run, 1 s apart. There is no public delete API: `history.ts`
  loads the Copilot page in the shared headless profile, takes the app's own
  server-function URL and headers from its `RefreshNavPane` call, and posts
  `DeleteConversation` from inside the page. A busy browser profile or failed
  delete is retried on the next run. Resuming a conversation counts as use.
- **Trimmed system prompt.** OpenCode's system prompt is ~45k characters. The
  first turn drops its MCP server instructions and Code Mode catalog (and hides
  the `execute` tool that needs them) and lists skills as one line each, which
  brings the first turn from ~60k to ~23k characters and also keeps the local
  MCP setup out of Copilot. `COPILOT_SHIM_FULL_PROMPT=1` sends it untrimmed.
- **Throttling.** When Copilot throttles the account, the shim returns 429 with
  `Retry-After` and refuses locally for 5 minutes instead of adding requests.
- **Early answers.** Copilot marks its text final (`isLastUpdate`) about 3 s
  before it completes the turn. The shim answers the agent at that point when
  the reply parses cleanly, keeps the socket open until Copilot completes the
  turn, and makes the next turn of that conversation wait for completion.
- **Streaming.** For `{"message":"..."}` replies the JSON string is decoded and
  streamed as it arrives; tool calls are sent once parsed. In tool mode the
  first 240 characters are held back so a "cannot access" reply is not shown.

## Findings (live, 2026-12-18)

- Copilot followed instructions and answered correctly about content deep
  inside prompts up to 400k characters. OpenCode's first prompt is about 60k.
- Copilot sometimes ignores the tool list and says it cannot reach the files,
  or tries its own `/mnt/data` sandbox. The framing and correction turn handle
  this; it is random rather than tied to prompt size.
- OpenCode fixed a toy off-by-one bug in 3 of 3 runs, 6–7 Copilot turns with
  follow-up turns of 100–1,700 characters: about 50 s per run before early
  answers, 34–41 s after.
- Do not close a turn's socket after its text is final: Copilot then drops
  the turn from the conversation. Do not start the next turn while the
  previous one is finishing either: in 2 of 3 runs the overlapping turn lost
  the earlier context (tools and instructions) and the task failed.
- Copilot keeps every conversation in the user's history and can recall
  earlier conversations in a new one. Do not treat a new conversation as
  isolated.

- Trimming cut the first turn from 6–16 s to 3.5–5 s; toy runs took 27–31 s.
- Copilot throttles per user (`PerUserThrottled`, "unable to respond to this
  volume of requests") after heavy use: roughly 100+ requests within an hour,
  including an agent retrying failures. The throttle covers all Copilot use on
  the account while it lasts.

## Limits

- One request per Copilot turn; several seconds per step.
- Only text content is passed through; images are replaced by a placeholder.
- Uses a reverse-engineered browser protocol and session token; it can break
  when Copilot changes, and heavy use may be flagged.
