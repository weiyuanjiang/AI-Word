export function createDocumentSync(desktop, { read, apply, conflict, error }) {
  let current;

  function adopt(slot, next) {
    if (current !== slot || next.version <= slot.version) return;
    slot.version = next.version;
    apply(next.document);
  }

  function attach(document, shared) {
    clearTimeout(current?.timer);
    const slot = { id:shared?.id, version:shared?.version || 0, pending:false, remote:null, writing:null, timer:null };
    current = slot;
    slot.ready = shared ? Promise.resolve() : desktop.attachDocument(document).then(next => {
      slot.id = next.id;
      slot.version = next.version;
    });
    slot.ready.catch(error);
    return slot.ready;
  }

  async function detach() {
    clearTimeout(current?.timer);
    current = null;
    await desktop.detachDocument();
  }

  async function write(slot) {
    await slot.ready;
    while (slot === current && slot.pending) {
      slot.pending = false;
      const document = read();
      const result = await desktop.publishDocument({ id:slot.id,version:slot.version,document });
      if (slot !== current) return;
      if (result.accepted) { slot.version = result.version; continue; }
      if (result.current?.id !== slot.id) return;
      const draft = read();
      await desktop.keepDraft({ ...draft, path:null,source:draft.path || draft.source,dirty:true });
      slot.pending = false;
      adopt(slot,result.current);
      conflict();
    }
    if (slot.remote && slot === current) {
      adopt(slot,slot.remote);
      slot.remote = null;
    }
  }

  function flush() {
    const slot = current;
    if (!slot) return Promise.resolve();
    clearTimeout(slot.timer);
    if (!slot.writing) slot.writing = write(slot).finally(() => { slot.writing = null; });
    return slot.writing;
  }

  function changed() {
    if (!current) return;
    current.pending = true;
    clearTimeout(current.timer);
    current.timer = setTimeout(() => flush().catch(error),55);
  }

  desktop.onDocumentChange(next => {
    const slot = current;
    if (!slot || slot.id !== next.id) return;
    if (slot.pending || slot.writing) slot.remote = next;
    else adopt(slot,next);
  });
  return { attach,detach,changed,flush,ready:() => current?.ready };
}
