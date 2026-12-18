/* AMP+ single-page forms. Keep each widget's original resources and drawing
   geometry. Master edits also update the values used by Reset Form. */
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
  const incompatible = 'This PDF is not a compatible AMP+ form. Choose a fillable PDF from the AMP+ library.';
  const baseSizeKey = 'AMPOriginalSize';
  function requireShape(test) {
    if (!test) throw Error(incompatible);
  }

  // These one-page forms use ReportLab text widgets with one normal appearance.
  // Reject other layouts at open time instead of silently rewriting a partial form.
  function readStyle(lib, field) {
    const N = lib.PDFName.of;
    const get = (dict, key) => dict.lookup(N(key));
    const widgets = field.acroField.getWidgets();
    requireShape(widgets.length === 1);
    const widget = widgets[0];
    const old = get(get(widget.dict, 'AP'), 'N');
    const da = field.acroField.getDefaultAppearance();
    const matched = da?.match(/^\/(Helv|HeBo|Time|TiIt|Cour|CoBo)\s+(\d+(?:\.\d+)?)\s+Tf(?=\s+(?:[.\d]+\s+){3}rg\s*$)/);
    requireShape(matched && old instanceof lib.PDFRawStream && String(get(old.dict, 'Subtype')) === '/Form');
    const resources = get(old.dict, 'Resources');
    const font = get(get(resources, 'Font'), matched[1]);
    const win = String(get(font, 'Encoding')) === '/WinAnsiEncoding';
    const widths = get(font, 'Widths');
    const first = get(font, 'FirstChar')?.asNumber() || 0;
    const base = widths ? null : lib.StandardFontEmbedder.for(get(font, 'BaseFont').decodeText());
    requireShape(base || (win && first === 32 && widths.size() === 224));
    const [x, y, w, h] = get(old.dict, 'BBox').asArray().map(n => n.asNumber());
    const rect = widget.getRectangle();
    requireShape(x === 0 && y === 0 && w > 0 && h > 0 &&
      Math.abs(rect.width - w) < 0.01 && Math.abs(rect.height - h) < 0.01);
    const source = new TextDecoder().decode(lib.decodePDFRawStream(old).decode());
    const template = source.split(/\bBT\b|\bQ\s+EMC/)[0];
    requireShape(/^[.\d ]+rg\s+[.\d ]+re\s+f\s+\/Tx\s+BMC\s+q\s+[.\d ]+re\s+W\s+n\s+0 g\s+0 G\s*$/.test(template));

    // Preserve the template's type size separately from the current fitted size.
    // A short replacement can then grow back to its original size after reopening.
    const fitted = Number(matched[2]);
    const nominal = get(field.acroField.dict, baseSizeKey)?.asNumber() ?? fitted;
    requireShape(fitted > 0 && nominal >= fitted && nominal <= h);
    return { widget, da, matched, resources, win, widths, first, base, w, h, template, nominal };
  }

  function inspect(lib, doc) {
    const N = lib.PDFName.of;
    const acro = doc.catalog.lookup(N('AcroForm'));
    requireShape(acro && !acro.has(N('XFA')) && doc.getPageCount() === 1 &&
      doc.getAuthor() === 'Airfield Management Partners Plus' && /^AMP\+\s*\//.test(doc.getTitle()));
    const page = doc.getPage(0);
    const { width, height } = page.getSize();
    requireShape(['612x792','792x612','1224x792'].includes(width + 'x' + height) && !page.getRotation().angle);
    const items = doc.getForm().getFields();
    const annots = new Set(page.node.Annots().asArray().map(ref => doc.context.lookup(ref)));
    requireShape(items.length > 0 && items.length === acro.lookup(N('Fields')).size() && items.length === annots.size);
    const names = new Set();
    for (const field of items) {
      requireShape(field instanceof lib.PDFTextField && !field.isReadOnly() &&
        [0, 4096].includes(field.acroField.getFlags()));
      const label = field.getName();
      requireShape(label.trim() && !names.has(label));
      names.add(label);
      const { widget } = readStyle(lib, field);
      const rect = widget.getRectangle();
      // The supplied fourth milestone extends 6 pt beyond the Letter sheet.
      const bleed = label === 'Milestone 4' ? 6 : 0;
      requireShape(annots.delete(widget.dict) && rect.x >= 0 && rect.y >= 0 &&
        rect.x + rect.width <= width + bleed && rect.y + rect.height <= height);
    }
    return items.map(f => ({
      label:f.getName(), value:f.getText() || '', group:section(names,f.getName()),
      multiline:f.isMultiline(), maxLength:f.getMaxLength()
    }));
  }

  function appearance(lib, doc, field, value) {
    const N = lib.PDFName.of;
    const label = field.getName();
    const { widget, da, matched, resources, win, widths, first, base, w, h, template, nominal } = readStyle(lib, field);
    const fitWidth = Math.min(w, doc.getPage(0).getWidth() - widget.getRectangle().x) - 1;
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
    let size = nominal, lines;
    for (;;) {
      lines = [];
      let over = false;
      for (const paragraph of value.split('\n')) {
        let line = '', length = 0;
        for (const token of paragraph.match(/ +|[^ ]+/g) || []) {
          const span = Array.from(token).reduce((sum, ch) => sum + unit(ch), 0) * size;
          if (length + span > fitWidth && field.isMultiline() && line.trim() && token.trim()) {
            lines.push(line.trimEnd());
            line = ''; length = 0;
          }
          line += token; length += span;
          if (token.trim() && length > fitWidth) over = true;
        }
        lines.push(line);
      }
      if (!over && ((lines.length - 1) * 1.2 + 1.16) * size <= h + 0.2) break;
      size -= 0.25;
      if (size < Math.min(nominal, Math.max(7, nominal * 0.78))) throw Error('Please shorten ' + label + ' so it fits on the printed page.');
    }
    const style = da.replace(matched[0], '/' + matched[1] + ' ' + size + ' Tf');
    const commands = lines.map((ln, i) => {
      const hex = Array.from(ln, ch => byte(ch, win, label).toString(16).padStart(2, '0')).join('');
      return '1 0 0 1 0 ' + (h - size * (1 + 1.2 * i)).toFixed(3) + ' Tm <' + hex + '> Tj';
    });
    const fresh = doc.context.flateStream([template, 'BT', style, ...commands, 'ET', 'Q', 'EMC'].join('\n'), {
      Type: 'XObject', Subtype: 'Form', FormType: 1, Resources: resources, BBox: [0,0,w,h], Matrix:[1,0,0,1,0,0]
    });
    field.acroField.dict.set(N('V'), lib.PDFHexString.fromText(value));
    if (size < nominal) field.acroField.dict.set(N(baseSizeKey), lib.PDFNumber.of(nominal));
    field.acroField.setDefaultAppearance(style);
    widget.dict.set(N('AP'), doc.context.obj({N: doc.context.register(fresh)}));
  }
  window.loadPdf = async function (buffer, master = false) {
    const lib = window.PDFLib;
    const bytes = new Uint8Array(buffer).slice();
    const open = () => lib.PDFDocument.load(bytes, { updateMetadata:false });
    let fields;
    try {
      fields = inspect(lib, await open());
    } catch {
      throw Error(incompatible);
    }
    const count = fields.length;
    return { fields, async save(values) {
      if (!Array.isArray(values) || values.length !== count) throw Error('Please supply one value for every field.');
      // Reopen for every save. A failed validation or a later undo must never
      // leave stale appearances in this copy, or change the user's source.
      const doc = await open();
      const form = doc.getForm();
      form.getFields().forEach((field, i) => {
        const label = field.getName(), limit = field.getMaxLength();
        const value = String(values[i] ?? '').normalize('NFC').replace(/\r\n?/g,'\n').replace(/[\t\u00a0\u202f]/g,' ');
        // Promote an existing filled copy too, even if no typing was needed.
        if (master) field.acroField.dict.set(lib.PDFName.of('DV'), lib.PDFHexString.fromText(value));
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
