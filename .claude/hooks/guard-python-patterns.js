#!/usr/bin/env node
'use strict';

/**
 * PreToolUse guard for Write and Edit tools.
 * Blocks anti-patterns in Python source files before they reach disk.
 * Exit code 2 = block the tool call; message on stderr is shown to Claude.
 *
 * Only inspects .py files under src/ or tests/.
 *
 * Blocks (exit 2):
 *   1. Bare `except:` — must specify an exception class.
 *   2. `pdfplumber.open(` not inside a `with` block — leaks file handles.
 *   3. Hardcoded absolute Windows / POSIX paths under src/.
 *
 * Warns (exit 0 with stderr):
 *   4. `print(` in src/ — prefer logging.
 */

const fs = require('fs');

let ctx = {};
try {
  const raw = fs.readFileSync(0, 'utf8');
  if (raw && raw.trim()) ctx = JSON.parse(raw);
} catch (_) {}

const toolName = ctx.tool_name || '';
const input    = ctx.tool_input || {};
const filePath = (input.file_path || '').replace(/\\/g, '/');

if (!filePath.endsWith('.py')) process.exit(0);
const inSrc   = filePath.includes('/src/');
const inTests = filePath.includes('/tests/');
if (!inSrc && !inTests) process.exit(0);

const content =
  toolName === 'Write' ? (input.content    || '') :
  toolName === 'Edit'  ? (input.new_string || '') :
  '';

if (!content) process.exit(0);

const violations = [];
const warnings   = [];

// 1. Bare except
if (/^\s*except\s*:/m.test(content)) {
  violations.push(
    'Bare `except:` is BANNED.\n' +
    '  Use a specific exception class: `except ValueError as e:`\n' +
    '  Reason: bare except swallows KeyboardInterrupt, SystemExit, and masks bugs.'
  );
}

// 2. pdfplumber.open not inside a with-block
//    Heuristic: any occurrence of `pdfplumber.open(` whose line does not start with `with `
const lines = content.split('\n');
for (let i = 0; i < lines.length; i++) {
  const line = lines[i];
  if (line.includes('pdfplumber.open(')) {
    const trimmed = line.replace(/^\s+/, '');
    if (!trimmed.startsWith('with ') && !trimmed.startsWith('with(')) {
      violations.push(
        `pdfplumber.open() at line ${i + 1} is not inside a \`with\` block.\n` +
        '  Use: `with pdfplumber.open(path) as pdf:`\n' +
        '  Reason: bare open() leaks file handles on exceptions.'
      );
      break;
    }
  }
}

// 3. Hardcoded absolute paths under src/
if (inSrc) {
  if (/["']\s*[A-Za-z]:\\\\?[^"']+["']/.test(content) ||
      /["']\/(?:home|Users)\/[^"']+["']/.test(content)) {
    violations.push(
      'Hardcoded absolute path in src/ is BANNED.\n' +
      '  Accept a `pathlib.Path` parameter instead.\n' +
      '  Reason: src/ must be portable — no machine-specific paths.'
    );
  }
}

// 4. print( in src/ — warning only
if (inSrc && /^\s*print\s*\(/m.test(content)) {
  warnings.push(
    '`print(...)` in src/ — prefer `log = logging.getLogger(__name__)` + `log.info(...)`.'
  );
}

if (warnings.length > 0) {
  process.stderr.write(
    '\n[GUARD] ⚠️  warnings for ' + filePath + '\n' +
    warnings.map(w => '  ' + w).join('\n') + '\n'
  );
}

if (violations.length > 0) {
  process.stderr.write(
    '\n[GUARD] ❌ BLOCKED write to: ' + filePath + '\n' +
    violations.map(v => '  ' + v).join('\n\n') + '\n\n'
  );
  process.exit(2);
}
