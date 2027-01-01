// Remembers which Excel file you opened, so it can be reopened automatically.
// The browser keeps only a pointer to the file (never its contents).
(() => {
  if (!window.showOpenFilePicker || !window.indexedDB) return; // other browsers: unchanged

  const store = (mode, action) => new Promise((resolve, reject) => {
    const open = indexedDB.open('finances-remember', 1);
    open.onupgradeneeded = () => open.result.createObjectStore('files');
    open.onerror = () => reject(open.error);
    open.onsuccess = () => {
      const db = open.result;
      const tx = db.transaction('files', mode);
      const request = action(tx.objectStore('files'));
      tx.oncomplete = () => { db.close(); resolve(request.result); };
      tx.onerror = tx.onabort = () => { db.close(); reject(tx.error); };
    };
  });
  const remembered = () => store('readonly', s => s.get('db')).catch(() => null);

  let saved = null; // pointer to the remembered file, if any

  // While no file is loaded, offer a large reopen button in the middle of the page.
  const baseDraw = draw;
  draw = function () {
    baseDraw();
    if (DB || !saved) return;
    const button = document.createElement('button');
    button.textContent = 'Continue with ' + saved.name;
    button.style.cssText = 'font-size:16px;padding:12px 22px;background:var(--acc);color:#fff;border:0;border-radius:10px';
    button.onclick = async () => {
      try {
        if (await saved.requestPermission({ mode: 'readwrite' }) !== 'granted') return;
        await load(saved);
      } catch (e) { fail(e); }
    };
    $('app').prepend(button);
  };

  async function load(h) {
    await queue;
    const file = await h.getFile();
    const result = await read(file);
    use(result.db);
    handle = h;
    stamp = file.lastModified;
    dirty = false;
    status = 'Connected to ' + h.name;
    draw();
    enter();
  }

  const dialog = document.createElement('dialog');
  dialog.style.cssText = 'border:1px solid var(--line);border-radius:12px;padding:20px;background:var(--card);color:var(--ink);max-width:340px';
  dialog.innerHTML = `<form method="dialog">
    <p><b>Open Excel file</b></p>
    <p><label style="display:flex;align-items:center;gap:8px"><input type="checkbox" name="keep" style="width:16px;min-width:0;height:16px;margin:0;padding:0;flex:none;accent-color:var(--acc)"> Remember this file and load it next time</label></p>
    <div class="row" style="justify-content:flex-end">
      <button value="cancel">Cancel</button><button value="open">Choose file</button>
    </div></form>`;
  document.body.append(dialog);

  $('xopen').onclick = () => {
    if (!leave()) return;
    dialog.returnValue = '';
    dialog.showModal();
  };

  dialog.onclose = async () => {
    if (dialog.returnValue !== 'open') return;
    const keep = dialog.querySelector('[name=keep]').checked;
    try {
      const [h] = await showOpenFilePicker({ types });
      if (await h.requestPermission({ mode: 'readwrite' }) !== 'granted') throw Error('no write permission');
      await load(h);
      try {
        await store('readwrite', s => keep ? s.put(h, 'db') : s.delete('db'));
        saved = keep ? h : null;
        if (keep && !(await remembered())) throw Error('not stored');
        say(keep ? 'Connected to ' + h.name + ' (remembered)' : 'Connected to ' + h.name);
      } catch (e) {
        alert('The file is open, but this browser could not remember it.');
      }
    } catch (e) { fail(e); }
  };

  // At start: load straight away if the browser allows it, otherwise show the button.
  (async () => {
    saved = await remembered();
    if (!saved || DB) return;
    draw();
    try {
      if (await saved.queryPermission({ mode: 'readwrite' }) === 'granted' && !DB) await load(saved);
    } catch (e) { say('Could not load ' + saved.name + '. Click “Open Excel file”.'); }
  })();
})();