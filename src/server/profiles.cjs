'use strict';
// Tool visibility only. Authorization and release gates remain in tools.cjs.
// "full" is backward-compatible and remains the default.
const PROFILES = Object.freeze(['full', 'core', 'docx', 'xlsx']);
function validProfile(profile) { return PROFILES.includes(profile); }
function selectProfileTools(names, profile = 'full') {
  if (!validProfile(profile)) throw new TypeError('unsupported MCP profile: ' + profile);
  if (profile === 'full') return [...names];
  return names.filter(name => {
    if (name === 'product_status') return true;
    if (profile === 'core') return false;
    if (profile === 'xlsx') return name.startsWith('xlsx_') || name === 'document_create';
    // DOCX profile includes read-only PDF reference/inspection tools.
    return name.startsWith('docx_') || name.startsWith('pdf_') || name === 'document_create';
  });
}
function restrictCreateTool(tool, profile) {
  if (profile !== 'docx' && profile !== 'xlsx') return tool;
  const inputSchema = {
    ...tool.inputSchema,
    properties: {
      ...tool.inputSchema.properties,
      format: { ...tool.inputSchema.properties.format, enum: [profile] },
      // Initial DOCX paragraphs do not apply to XLSX.
      ...(profile === 'xlsx' ? { content: { ...tool.inputSchema.properties.content, description: 'Not supported for XLSX; omit this field.' } } : {}),
    },
  };
  return {
    ...tool,
    inputSchema,
    handler(args) {
      if (!args || args.format !== profile || (profile === 'xlsx' && args.content !== undefined))
        return { ok: false, code: 'PROFILE_FORMAT_NOT_ALLOWED', reason: 'document_create is restricted to ' + profile };
      return tool.handler(args);
    },
  };
}
module.exports = { PROFILES, validProfile, selectProfileTools, restrictCreateTool };
