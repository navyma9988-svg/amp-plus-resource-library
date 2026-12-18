/* AMP+ single-page forms. Keep each widget's original resources and drawing
   geometry. Only its text, current value and print appearance are replaced. */
(function () {
  'use strict';
  function section(names, name) {
    const n = name.match(/ (\d+|A|B)$/);
    if (names.has('Office address')) return ['Office address', 'City, state ZIP code', 'Business email', 'Office phone', 'Website'].includes(name) ? 'Contact information' : 'Correspondence';
    if (n) {
      const key = name.slice(0, n.index);
      let category = 'Item';
      if (names.has('Sheet 1')) category = 'Exhibit';
      else if (names.has('Document 1')) category = 'Document';
      else if (names.has('Action 1')) category = 'Action';
      else if (names.has('Lead 1')) category = 'Agenda item';
      else if (/Observation|Notes/.test(key)) category = 'Observation';
      else if (/Review date|Review milestone/.test(key)) category = 'Review step';
      else if (/Period|Review|Timing for phase/.test(key)) category = 'Phase';
      else if (/Milestone/.test(key)) return 'Milestones';
      else if (/Alternative|Option|Estimate|Effect|Duration|Cost|Stand/.test(key)) category = 'Option';
      else if (/Response/.test(key)) return 'Project intake';
      return category + ' ' + n[1];
    }
    if (/output|outcome|end time|next|support|before|revision notes|checked by|return|planning note|response requested/i.test(name)) return 'Follow-up';
    if (/recommendation|basis|breakdown|premium|trade-off|planning estimate|planning caution|cost|reason|decision requested/i.test(name)) return 'Decision brief';
    return 'Project details';
  }
  const docChars = '•†‡…—–ƒ⁄‹›−‰„“”‘’‚™ﬁﬂŁŒŠŸŽıłœšž';
  const winChars = '€\0‚ƒ„…†‡ˆ‰Š‹Œ\0Ž\0\0‘’“”•–—˜™š›œ\0žŸ';
  function byte(char, win, label) {
    const u = char.codePointAt(0);
    if ((u >= 32 && u <= 126) || (u >= 161 && u <= 255 && u !== 173)) return u;
    if (!win && char === '€') return 160;
    const i = (win ? winChars : docChars).indexOf(char);
    if (i >= 0 && u > 31) return 128 + i;
    throw Error(label + ' contains an unsupported character (' + char + '). Use Latin letters, numbers and standard punctuation.');
  }
  function appearance(lib, doc, field, value) {
    const N = lib.PDFName.of;
    const get = (dict, key) => dict.lookup(N(key));
    const widget = field.acroField.getWidgets()[0];
    const old = get(get(widget.dict, 'AP'), 'N');
    const da = field.acroField.getDefaultAppearance();
    const matched = da.match(/\/(\w+)\s+([\d.]+)\s+Tf/);
    const label = field.getName();
    if (!matched) throw Error('Unknown field style in ' + label);
    const resources = get(old.dict, 'Resources');
    const font = get(get(resources, 'Font'), matched[1]);
    const win = String(get(font, 'Encoding')) === '/WinAnsiEncoding';
    const widths = get(font, 'Widths');
    const first = get(font, 'FirstChar')?.asNumber() || 0;
    const base = widths ? null : lib.StandardFontEmbedder.for(get(font, 'BaseFont').decodeText());
    const [, , w, h] = get(old.dict, 'BBox').asArray().map(x => x.asNumber());
    const measure = new Map();
    function unit(ch) {
      if (!measure.has(ch)) {
        const b = byte(ch, win, label);
        const width = widths ? widths.get(b - first)?.asNumber() / 1000 : base.widthOfTextAtSize(ch, 1);
        if (!Number.isFinite(width)) throw Error('Unsupported character in ' + label + '.');
        measure.set(ch, width);
      }
      return measure.get(ch);
    }
    const nominal = Number(matched[2]);
    let size = nominal, lines;
    for (;;) {
      lines = [];
      let over = false;
      for (const paragraph of value.split('\n')) {
        let line = '', length = 0;
        for (const token of paragraph.match(/ +|[^ ]+/g) || []) {
          const span = Array.from(token).reduce((sum, ch) => sum + unit(ch), 0) * size;
          if (length + span > w - 1 && field.isMultiline() && line.trim() && token.trim()) {
            lines.push(line.trimEnd());
            line = ''; length = 0;
          }
          line += token; length += span;
          if (token.trim() && length > w - 1) over = true;
        }
        lines.push(line);
      }
      if (!over && ((lines.length - 1) * 1.2 + 1.16) * size <= h + 0.2) break;
      size -= 0.25;
      if (size < Math.min(nominal, Math.max(7, nominal * 0.78))) throw Error('Please shorten ' + label + ' so it fits on the printed page.');
    }
    const style = da.replace(matched[0], '/' + matched[1] + ' ' + size + ' Tf');
    const source = new TextDecoder().decode(lib.decodePDFRawStream(old).decode());
    const template = source.split(/\bBT\b|\bQ\s+EMC/)[0];
    const commands = lines.map((ln, i) => {
      const hex = Array.from(ln, ch => byte(ch, win, label).toString(16).padStart(2, '0')).join('');
      return '1 0 0 1 0 ' + (h - size * (1 + 1.2 * i)).toFixed(3) + ' Tm <' + hex + '> Tj';
    });
    const fresh = doc.context.flateStream([template, 'BT', style, ...commands, 'ET', 'Q', 'EMC'].join('\n'), {
      Type: 'XObject', Subtype: 'Form', FormType: 1, Resources: resources, BBox: [0,0,w,h], Matrix:[1,0,0,1,0,0]
    });
    field.acroField.dict.set(N('V'), lib.PDFHexString.fromText(value));
    field.acroField.setDefaultAppearance(style);
    widget.dict.set(N('AP'), doc.context.obj({N: doc.context.register(fresh)}));
  }
  window.loadPdf = async function (buffer) {
    const lib = window.PDFLib;
    const bytes = new Uint8Array(buffer).slice();
    const open = () => lib.PDFDocument.load(bytes, { updateMetadata:false });
    const original = await open();
    const items = original.getForm().getFields();
    if (!items.length || items.some(f => !(f instanceof lib.PDFTextField))) throw Error('This document has no supported AMP+ text fields.');
    const names = new Set(items.map(f => f.getName()));
    const fields = items.map(f => ({
      label:f.getName(), value:f.getText() || '', group:section(names,f.getName()),
      multiline:f.isMultiline(), maxLength:f.getMaxLength()
    }));
    return { fields, async save(values) {
      if (!Array.isArray(values) || values.length !== fields.length) throw Error('Please supply one value for every field.');
      // Reopen for every save. A failed validation or a later undo must never
      // leave stale appearances in this copy, or change the user's source.
      const doc = await open();
      const form = doc.getForm();
      form.getFields().forEach((field, i) => {
        const label = field.getName(), limit = field.getMaxLength();
        const value = String(values[i] ?? '').normalize('NFC').replace(/\r\n?/g,'\n').replace(/[\t\u00a0\u202f]/g,' ');
        if (value === (field.getText() || '')) return;
        if (!field.isMultiline() && /\n/.test(value)) throw Error(label + ' must be a single line.');
        if (limit && value.length > limit) throw Error(label + ' allows up to ' + limit + ' characters.');
        appearance(lib, doc, field, value);
      });
      form.acroForm.dict.set(lib.PDFName.of('NeedAppearances'), lib.PDFBool.False);
      const result = await doc.save({updateFieldAppearances:false,useObjectStreams:false});
      return new Blob([result], {type:'application/pdf'});
    } };
  };
})();
