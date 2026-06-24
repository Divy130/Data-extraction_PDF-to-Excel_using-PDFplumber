#!/usr/bin/env node
'use strict';

/**
 * Session audit logger for Claude Code hooks.
 *
 * Called by PreToolUse / PostToolUse hooks in settings.json:
 *   node .claude/hooks/session-logger.js <phase> <toolName>
 *
 * Claude Code pipes a JSON payload to stdin:
 *   { session_id, tool_name, tool_input: {...}, tool_response?: "..." }
 *
 * Writes one JSON file per session under .claude/logs/:
 *   {date}_{sessionId}.json
 */

const fs   = require('fs');
const path = require('path');

const phase    = process.argv[2] || 'PostToolUse';
const toolHint = process.argv[3] || 'Unknown';
const ts       = new Date().toISOString();

let ctx = {};
try {
  const raw = fs.readFileSync(0, 'utf8');
  if (raw && raw.trim()) ctx = JSON.parse(raw);
} catch (_) {}

const envInput = {};
for (const [k, v] of Object.entries(process.env)) {
  if (!k.startsWith('CLAUDE_TOOL_INPUT_') || !v) continue;
  envInput[k.slice(18).toLowerCase()] = v;
}

const toolName = ctx.tool_name || process.env.CLAUDE_TOOL_NAME || toolHint;
const rawInput = (ctx.tool_input && Object.keys(ctx.tool_input).length > 0)
  ? ctx.tool_input
  : envInput;

const toolResponse = ctx.tool_response ?? null;

const sessionId = ctx.session_id
  || process.env.CLAUDE_SESSION_ID
  || ts.slice(0, 13).replace('T', '_');

const LIMITS = {
  content:     10000,
  new_string:   6000,
  old_string:   3000,
  prompt:      10000,
  description:  2000,
  command:      3000,
  pattern:      1000,
};

function trunc(val, max) {
  const s = typeof val === 'string' ? val : JSON.stringify(val ?? '');
  return s.length > max ? s.slice(0, max) + `\n... [+${s.length - max} chars truncated]` : s;
}

const input = Object.fromEntries(
  Object.entries(rawInput).map(([k, v]) => [k, trunc(v, LIMITS[k] ?? 2000)])
);

const entry = {
  timestamp: ts,
  phase,
  tool: toolName,
  input,
  ...(toolResponse != null
    ? { output: trunc(String(toolResponse), 6000) }
    : {}),
};

const logsDir = path.resolve(__dirname, '..', 'logs');
const date    = ts.slice(0, 10);
const safeId  = sessionId.replace(/[^a-zA-Z0-9_-]/g, '_').slice(0, 64);
const logFile = path.join(logsDir, `${date}_${safeId}.json`);

try {
  fs.mkdirSync(logsDir, { recursive: true });

  let log = { sessionId, date, startedAt: ts, actions: [] };
  try { log = JSON.parse(fs.readFileSync(logFile, 'utf8')); } catch (_) {}

  log.updatedAt = ts;
  log.actions   = Array.isArray(log.actions) ? log.actions : [];
  log.actions.push(entry);

  fs.writeFileSync(logFile, JSON.stringify(log, null, 2), 'utf8');
} catch (err) {
  process.stderr.write(`[session-logger] ${err.message}\n`);
}
