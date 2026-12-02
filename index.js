// dsh-uno-office-win — LibreOffice (UNO) office engine for DSH, Windows-ready.
//
// Fork of dsh-uno-office (MIT). Adds LibreOffice discovery on Windows, an
// isolated headless soffice profile, and a Writer renderer with full character,
// paragraph, table, list, header/footer, TOC and image formatting.
//
// The plugin deliberately has no package dependencies: it builds the tool
// definition itself (the same shape dsh-tools' defineTool produces) so the
// bundle loads from any directory, including outside the DSH profile.
import { bridge, findUnoPython, findSoffice } from './lib/bridge.js'

export const name = 'dsh-uno-office-win'

export const inject = ['tools']

const DOC_SPEC = [
  'Writer content: {page:{size:"A4"|"A3"|"A5"|"Letter"|"Legal", orientation:"portrait"|"landscape",',
  'margins_cm:{top,bottom,left,right}, header_cm, footer_cm},',
  'defaults:{name,size_pt,color,bold,italic}, styles:[{name, based_on, font, paragraph}],',
  'header:{text,align,page_number,separator_line,font}, footer:{text,align,page_number,font},',
  'blocks:[...]}. Block types: {type:"title"|"subtitle",text} {type:"heading",level,text}',
  '{type:"paragraph",text|runs[],style,align,font,paragraph} {type:"list",ordered,items:[text|{text,level}]}',
  '{type:"table",header,rows:[[cell,...]],widths_cm,header_bg,border_pt,border_color,align,font}',
  '{type:"image",path,width_cm,caption,align} {type:"page_break"} {type:"rule"} {type:"toc",title,levels}.',
  'font keys: name,size_pt,bold,italic,underline("single"|"double"),strikeout,color("#RRGGBB"),',
  'highlight,uppercase,small_caps,superscript,subscript. paragraph keys: align,line_spacing,',
  'space_before_pt,space_after_pt,first_line_indent_cm,left_indent_cm,right_indent_cm,keep_with_next.',
  'Legacy content.paragraphs (string|{text,style|heading}) is still accepted.',
].join(' ')

const CALC_SPEC = 'Calc content: sheets:[{name, rows:[[cell,...]]}]; strings starting with "=" become formulas.'
const IMPRESS_SPEC = 'Impress content: slides:[{title, bullets:[]}].'

function asText(value) {
  return [{ type: 'text', text: typeof value === 'string' ? value : JSON.stringify(value, null, 2) }]
}

// Minimal author-schema compiler: `required: true` on a property becomes an
// entry in the object's `required` array, matching the DSH tool DSL.
function defineTool({ name, description, parameters = {}, output, execute }) {
  const properties = {}
  const required = []
  for (const [key, value] of Object.entries(parameters)) {
    const { required: isRequired, ...rest } = value
    properties[key] = rest
    if (isRequired === true) required.push(key)
  }
  const schema = { type: 'object', properties }
  if (required.length > 0) schema.required = required
  return { name, description, parameters: schema, output, execute }
}

export function apply(ctx) {
  ctx.tools.register(defineTool({
    name: 'lo_status',
    description: 'Check the LibreOffice UNO bridge used by the lo_* tools: bundled python, soffice, headless instance and profile. Call this first if a lo_* tool fails.',
    parameters: {},
    output: { schema: { type: 'string' }, render: (_a, v) => asText(v) },
    async execute() {
      const python = findUnoPython()
      if (!python) {
        return 'LibreOffice UNO python not found. Install LibreOffice and check that ' +
          '<install>\\program\\python.exe can run "import uno".'
      }
      const soffice = findSoffice()
      if (!soffice) {
        return 'LibreOffice soffice executable not found. Install LibreOffice or set DSH_UNO_SOFFICE.'
      }
      const status = await bridge('status')
      return 'UNO bridge OK\n' +
        `python: ${status.python}\nuno: ${status.uno}\nsoffice: ${status.soffice}\n` +
        `port: ${status.port}\nprofile: ${status.profile}\n` +
        `reused_existing: ${status.reused_existing}\nconnected: ${status.connected}`
    },
  }))

  ctx.tools.register(defineTool({
    name: 'lo_create',
    description: `Create a document with LibreOffice (high fidelity). kind: docx|odt (Writer), xlsx|ods (Calc), pptx|odp (Impress). ${DOC_SPEC} ${CALC_SPEC} ${IMPRESS_SPEC}`,
    parameters: {
      kind: { type: 'string', required: true, description: 'docx | odt | xlsx | ods | pptx | odp' },
      path: { type: 'string', required: true, description: 'Absolute output file path' },
      content: { type: 'object', additionalProperties: true, description: 'Structured document spec (see description)' },
    },
    output: { schema: { type: 'string' }, render: (_a, v) => asText(v) },
    async execute(args) {
      return JSON.stringify(await bridge('create', args))
    },
  }))

  ctx.tools.register(defineTool({
    name: 'lo_read',
    description: 'Read a document through LibreOffice: Writer paragraphs plus elements (tables, graphics), Calc cell grids, Impress slides. detail:true adds effective font and paragraph formatting to Writer paragraphs.',
    parameters: {
      path: { type: 'string', required: true, description: 'Absolute document path' },
      detail: { type: 'boolean', description: 'Include effective formatting for Writer paragraphs' },
    },
    output: { schema: { type: 'string' }, render: (_a, v) => asText(v) },
    async execute(args) {
      return JSON.stringify(await bridge('read', args))
    },
  }))

  ctx.tools.register(defineTool({
    name: 'lo_edit',
    description: [
      'Edit a document with LibreOffice. Writer ops:',
      '{op:"replace",find,replace,case_sensitive}',
      '{op:"append_blocks",blocks:[...]} (same block spec as lo_create)',
      '{op:"set_page",page} {op:"set_header",header} {op:"set_footer",footer}',
      '{op:"set_style",style} {op:"format_paragraph",index,font,paragraph} {op:"update_toc"}.',
      'Calc ops: {op:"set_cell",sheet,cell,value|formula} {op:"set_range",sheet,at,rows}',
      '{op:"summary",sheet,cell,func,range} {op:"add_sheet",name}',
      '{op:"create_pivot",sheet,source,target,row_fields,column_fields,data_fields}.',
      'Impress ops: {op:"add_slide",title,bullets} {op:"set_slide_title",slide,title}',
      '{op:"set_slide_bullets",slide,bullets}. Saves in place; use save_as to write elsewhere.',
    ].join(' '),
    parameters: {
      path: { type: 'string', required: true, description: 'Absolute document path' },
      ops: { type: 'array', required: true, items: { type: 'object', additionalProperties: true }, description: 'List of edit operations' },
      save_as: { type: 'string', description: 'Absolute path to save to instead of overwriting' },
    },
    output: { schema: { type: 'string' }, render: (_a, v) => asText(v) },
    async execute(args) {
      return JSON.stringify(await bridge('edit', args))
    },
  }))

  ctx.tools.register(defineTool({
    name: 'lo_convert',
    description: 'Convert or export a document through LibreOffice: pdf|docx|xlsx|pptx|odt|ods|odp|html|csv|txt. High-fidelity PDF export is the flagship use.',
    parameters: {
      path: { type: 'string', required: true, description: 'Absolute source document path' },
      format: { type: 'string', required: true, description: 'Target format' },
      out: { type: 'string', description: 'Absolute output path (defaults to the same stem)' },
    },
    output: { schema: { type: 'string' }, render: (_a, v) => asText(v) },
    async execute(args) {
      return JSON.stringify(await bridge('convert', args))
    },
  }))

  ctx.tools.register(defineTool({
    name: 'lo_review_export',
    description: 'Human-in-the-loop step 1: copy a document into the review folder (~/dsh-uno-office-reviews) so the user can edit it by hand. Tell the user the review_path, then call lo_review_import.',
    parameters: {
      path: { type: 'string', required: true, description: 'Absolute working document path' },
      dir: { type: 'string', description: 'Custom review directory' },
    },
    output: { schema: { type: 'string' }, render: (_a, v) => asText(v) },
    async execute(args) {
      return JSON.stringify(await bridge('review_export', args))
    },
  }))

  ctx.tools.register(defineTool({
    name: 'lo_review_import',
    description: 'Human-in-the-loop step 2: validate that the user-edited review draft still opens in LibreOffice and copy it back over the working document (or to target).',
    parameters: {
      review_path: { type: 'string', required: true, description: 'Path of the user-edited draft' },
      target: { type: 'string', description: 'Where to install the edited file' },
    },
    output: { schema: { type: 'string' }, render: (_a, v) => asText(v) },
    async execute(args) {
      return JSON.stringify(await bridge('review_import', args))
    },
  }))

  ctx.tools.register(defineTool({
    name: 'lo_shutdown',
    description: 'Terminate the shared headless LibreOffice instance started by the lo_* tools. Use it to free memory; the next tool call starts a fresh instance.',
    parameters: {},
    output: { schema: { type: 'string' }, render: (_a, v) => asText(v) },
    async execute() {
      return JSON.stringify(await bridge('shutdown'))
    },
  }))

  // Disabling the plugin in the profile should not leave a headless soffice behind.
  ctx.effect(() => () => {
    bridge('shutdown').catch(() => {})
  })
}
