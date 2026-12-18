/* Keep the three design libraries in sync with the main catalog. */
(() => {
  'use strict';

  // Catalog filenames are relative to the site, including on project subpaths.
  function localURL(path) {
    if (typeof path !== 'string' || !path || /[\\?#:\x00-\x1f]/.test(path)) return null;
    try {
      const parts = path.split('/').map(decodeURIComponent);
      if (parts.some(part => !part || part === '.' || part === '..' || /[\/\\:\x00-\x1f]/.test(part))) return null;
      return '../../' + parts.map(encodeURIComponent).join('/');
    } catch { return null; }
  }

  function download(file) {
    const url = localURL(file.path);
    if (!url) return null;
    const name = decodeURIComponent(url.split('/').pop());
    const ext = name.split('.').pop().toUpperCase();
    return {url:file.version?url+'?v='+file.version:url, name, ext, label: file.label || 'Download ' + ext};
  }

  function newResource(item) {
    // An upload without a rendered preview uses the library mark.
    const files = [];
    for (const file of item.files) {
      const link = download(file);
      if (!link) continue;
      if (item.edit?.includes(file.path)) {
        const kind = link.ext.toLowerCase();
        files.push({name: item.title, label: 'Edit a copy', ext: link.ext, live: true,
          url: '../../edit.html?id=' + encodeURIComponent(item.id) + '&kind=' + encodeURIComponent(kind)});
      }
      files.push({...link, label: link.label === link.ext ? 'Download file' : link.label});
    }
    if (!files.length) return null;
    return {
      key: item.key, title: item.title, group: item.group || 'Library', desc: item.desc || '',
      preview: localURL(item.pages?.[0]) || '../../web/icon-512.png', files
    };
  }

  function updatedResource(original, item) {
    // A single resource can have three PDFs with different purposes. Neither
    // extension nor position identifies which of them the owner replaced.
    const replacements = new Map();
    for (const file of item.files) {
      if (!file.originalPath) continue;
      const link = download(file);
      const originalURL = localURL(file.originalPath);
      if (link && originalURL) replacements.set(originalURL, link);
    }
    const files = [];
    let changed = false;
    for (const link of original.files) {
      if (link.live && link.url.startsWith('../../edit.html?') && Array.isArray(item.edit) &&
          !item.edit.some(path => path.split('.').pop().toUpperCase() === link.ext)) continue;
      const replacement = replacements.get(link.url);
      if (!replacement) {
        files.push(link);
      } else {
        changed = true;
        const label = link.live ? link.label : replacement.label;
        files.push({...replacement, live: !!link.live, label: /\bupdated\b/i.test(label) ? label : label + ' · Updated'});
      }
    }
    if (!changed) return original;
    return {...original, files, desc: original.desc + ' Preview shows the original design.'};
  }

  window.AMPStyleSync = function (theme, resources, refresh) {
    if (!window.AMPUpdates?.watch) return;
    // Keep pristine defaults so deleting or reverting an update removes every
    // stale URL. Preserve identities referenced by featured items and dialogs.
    const defaults = resources.map(r => ({...r}));
    window.AMPUpdates.watch(items => {
      const available = new Map();
      for (const item of items) {
        if (item.theme !== theme && item.theme !== 'Shared') continue;
        if (item.theme === theme || !available.has(item.key)) available.set(item.key, item);
      }
      const next = defaults.map(original => {
        const item = available.get(original.key);
        available.delete(original.key);
        return item?.updated ? updatedResource(original, item) : original;
      });
      for (const item of available.values()) {
        if (!item.custom) continue;
        const resource = newResource(item);
        if (resource) next.push(resource);
      }
      if (JSON.stringify(next) === JSON.stringify(resources)) return;
      const current = new Map(resources.map(r => [r.key, r]));
      const changed = new Set();
      resources.splice(0, resources.length, ...next.map(resource => {
        const existing = current.get(resource.key);
        if (!existing) return resource;
        if (JSON.stringify(existing) !== JSON.stringify(resource)) changed.add(resource.key);
        return Object.assign(existing, resource);
      }));
      // The list is rebuilt on refresh. Preserve the keyboard user's position.
      const focused = document.activeElement;
      const row = focused?.closest('[data-key]');
      refresh(changed);
      if (row && !focused.isConnected) {
        const nextRow = Array.from(document.querySelectorAll('[data-key]'))
          .find(el => el.dataset.key === row.dataset.key);
        const target = nextRow?.querySelector(focused.matches('.bookmark') ? '.bookmark' : '.select');
        (target || nextRow || document.querySelector('#q, #query'))?.focus({preventScroll:true});
      }
    });
  };
})();
