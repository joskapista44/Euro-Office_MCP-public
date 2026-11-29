'use strict';

/**
 * The three product skills (skills/{core,docx,xlsx}/SKILL.md) served by the MCP itself: a client that has this server
 * wired in gets them, nothing else is installed anywhere. Source = the package's own skills/ folder (shipped in the
 * release artifact); the SKILL.md text is read verbatim, never rewritten here.
 *
 * Delivery: `instructions` in the initialize result (the client cuts it at 4096 characters -- Claude Code 2.1.332,
 * CLAUDE_CODE_MAX_MCP_DESCRIPTION_LENGTH default 4096, "Server instructions truncated ... [truncated]"), so each profile
 * carries only what fits; the full text of every skill of the profile is also available as an MCP resource.
 */

const fs = require('node:fs');
const path = require('node:path');

const MAX_INSTRUCTIONS_CHARS = 4096;
const URI_PREFIX = 'euro-office://skills/';
const SKILL_DIR = path.join(__dirname, '..', '..', 'skills');
const NAMES = Object.freeze(['core', 'docx', 'xlsx']);
const MIME = 'text/markdown';

// which skills a profile exposes as resources; `full` has all three, the others core + their own format
const PROFILE_SKILLS = Object.freeze({
  full: ['core', 'docx', 'xlsx'],
  core: ['core'],
  docx: ['core', 'docx'],
  xlsx: ['core', 'xlsx'],
});

// the `full` profile cannot inline all three bodies (5141 characters > 4096): core + this fixed pointer
const FULL_POINTER = [
  '# Format skills',
  '',
  'Before any DOCX work, read the MCP resource euro-office://skills/docx. Before any XLSX work, read the MCP resource',
  'euro-office://skills/xlsx. Both are part of this server (resources/list, resources/read) and hold the rules for',
  'that format; the core usage above applies to both.',
].join('\n');

function stripFrontmatter(text) {
  return text.replace(/^---\r?\n[\s\S]*?\r?\n---\r?\n+/, '');
}

function uriOf(name) { return URI_PREFIX + name; }

/** loadSkills(dir) -> { [name]: { name, uri, text (whole SKILL.md), body (frontmatter stripped), description } } */
function loadSkills(dir = SKILL_DIR) {
  const out = {};
  for (const name of NAMES) {
    let text;
    try { text = fs.readFileSync(path.join(dir, name, 'SKILL.md'), 'utf8'); } catch { continue; }
    const m = /^description:\s*(.+)$/m.exec(text.split(/\r?\n---\r?\n/)[0]);
    out[name] = { name, uri: uriOf(name), text, body: stripFrontmatter(text), description: m ? m[1].trim() : `EURO-MCP ${name} skill` };
  }
  return out;
}

function skillNamesFor(profile) {
  const names = PROFILE_SKILLS[profile];
  if (!names) throw new TypeError('unsupported MCP profile: ' + profile);
  return names;
}

/** the initialize `instructions` string of a profile, or undefined when no skill text is available */
function instructionsFor(skills, profile = 'full') {
  const names = skillNamesFor(profile).filter(n => skills[n]);
  if (!names.length) return undefined;
  const parts = profile === 'full'
    ? [skills.core && skills.core.body, FULL_POINTER].filter(Boolean)
    : names.map(n => skills[n].body.trimEnd());
  return parts.join('\n\n');
}

function resourceListFor(skills, profile = 'full') {
  return skillNamesFor(profile).filter(n => skills[n]).map(n => ({ uri: skills[n].uri, name: `euro-mcp-${n}`, description: skills[n].description, mimeType: MIME }));
}

/** resources/read lookup limited to the profile's own resources; undefined for an unknown (or other profile's) URI */
function readResource(skills, profile, uri) {
  const hit = skillNamesFor(profile).map(n => skills[n]).find(s => s && s.uri === uri);
  return hit ? { uri: hit.uri, mimeType: MIME, text: hit.text } : undefined;
}

module.exports = { MAX_INSTRUCTIONS_CHARS, URI_PREFIX, loadSkills, instructionsFor, resourceListFor, readResource, stripFrontmatter };
