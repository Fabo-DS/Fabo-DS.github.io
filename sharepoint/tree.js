// Árbol de carpetas del panel izquierdo (estilo explorador de archivos).
//
// Las subcarpetas se piden a SharePoint sólo al expandir una carpeta (o al abrirla en
// la lista de la derecha, que ya trae sus hijos). Al elegir una carpeta se llama
// onSelect(path), con path = [{ id, name }, …] desde la raíz del proyecto (sin incluirla),
// el mismo formato que state.path del explorador.

const ROOT = "";
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const byName = (a, b) => a.name.localeCompare(b.name, "es", { numeric: true, sensitivity: "base" });

export class FolderTree {
  // listFolders(id|null) -> Promise<[{ id, name }]>
  constructor(el, { listFolders, onSelect }) {
    this.el = el;
    this.listFolders = listFolders;
    this.onSelect = onSelect;
    this.reset("Carpetas");
    el.addEventListener("click", (e) => this._click(e));
    el.addEventListener("keydown", (e) => this._key(e));
  }

  // Nuevo proyecto o biblioteca: vacía el árbol.
  reset(rootLabel) {
    this.gen = (this.gen || 0) + 1; // descarta respuestas de un árbol anterior
    this.nodes = new Map([[ROOT, { id: ROOT, name: rootLabel, parent: null, children: null, expanded: true, loading: false }]]);
    this.selected = ROOT;
    this.render();
  }

  // Hijos ya conocidos (la lista de la derecha trae la carpeta completa): evita otra petición.
  setChildren(folderId, items) {
    const key = folderId || ROOT;
    const node = this.nodes.get(key);
    if (!node) return;
    const folders = items.filter((i) => i.isFolder).map((i) => ({ id: i.id, name: i.name })).sort(byName);
    node.children = folders.map((f) => {
      const old = this.nodes.get(f.id);
      this.nodes.set(f.id, old ? { ...old, name: f.name, parent: key }
        : { id: f.id, name: f.name, parent: key, children: null, expanded: false, loading: false });
      return f.id;
    });
    this.render();
  }

  // Marca la carpeta abierta y expande sus antecesores (cargándolos si hace falta).
  async setPath(path, { select = true } = {}) {
    const gen = this.gen;
    let parent = ROOT;
    for (const p of path) {
      const pn = this.nodes.get(parent);
      if (!pn) break;
      pn.expanded = true;
      if (pn.children === null) await this._load(parent);
      if (gen !== this.gen) return;
      if (!this.nodes.has(p.id)) {
        // Carpeta abierta desde la búsqueda (sin sus antecesores reales): se cuelga del padre conocido.
        this.nodes.set(p.id, { id: p.id, name: p.name.replace(/^…\//, ""), parent, children: null, expanded: false, loading: false });
        pn.children = [...(pn.children || []), p.id];
      }
      parent = p.id;
    }
    if (select) {
      this.selected = path.length ? path.at(-1).id : ROOT;
      const open = this.nodes.get(this.selected);
      if (open) open.expanded = true; // la carpeta abierta se ve desplegada, como en la lista
    }
    this.render();
    this.el.querySelector(".tree-row.sel")?.scrollIntoView({ block: "nearest" });
  }

  // Carpetas cuyo contenido cambió (p. ej. al mover algo): se vuelven a pedir si están abiertas.
  async invalidate(ids) {
    const keys = [...new Set(ids.map((id) => id || ROOT))];
    for (const k of keys) { const n = this.nodes.get(k); if (n) n.children = null; }
    await Promise.all(keys.filter((k) => this.nodes.get(k)?.expanded).map((k) => this._load(k)));
    this.render();
  }

  // ¿`id` es `anc` o está dentro de él? (para no mover una carpeta dentro de sí misma)
  within(id, anc) {
    for (let n = this.nodes.get(id ?? ROOT); n; n = this.nodes.get(n.parent)) if (n.id === anc) return true;
    return false;
  }

  // Sin carpeta seleccionada (p. ej. mostrando resultados de búsqueda).
  clearSelection() { this.selected = null; this.render(); }

  async _load(id) {
    const node = this.nodes.get(id);
    if (!node || node.loading) return;
    const gen = this.gen;
    node.loading = true; this.render();
    try {
      const items = await this.listFolders(id === ROOT ? null : id);
      if (gen !== this.gen) return;
      this.setChildren(id, items.map((i) => ({ ...i, isFolder: true })));
    } catch (e) {
      if (gen !== this.gen) return;
      node.error = e.message;
    } finally {
      node.loading = false;
      if (gen === this.gen) this.render();
    }
  }

  async toggle(id) {
    const node = this.nodes.get(id);
    if (!node) return;
    node.expanded = !node.expanded;
    node.error = "";
    if (node.expanded && node.children === null) await this._load(id);
    else this.render();
  }

  pathOf(id) {
    const out = [];
    for (let n = this.nodes.get(id); n && n.id !== ROOT; n = this.nodes.get(n.parent)) out.unshift({ id: n.id, name: n.name });
    return out;
  }

  _click(e) {
    const row = e.target.closest(".tree-row");
    if (!row) return;
    const id = row.dataset.id;
    if (e.target.closest(".tw")) { this.toggle(id); return; }
    const node = this.nodes.get(id);
    if (node && !node.expanded) this.toggle(id);
    this.selected = id;
    this.render();
    this.onSelect(this.pathOf(id));
  }

  // Flechas: ↑/↓ moverse, → expandir, ← contraer o ir al padre, Enter abrir.
  _key(e) {
    const row = e.target.closest(".tree-row");
    if (!row) return;
    const rows = [...this.el.querySelectorAll(".tree-row")];
    const i = rows.indexOf(row), id = row.dataset.id, node = this.nodes.get(id);
    const focus = (r) => r?.querySelector(".tl")?.focus();
    if (e.key === "ArrowDown") focus(rows[i + 1]);
    else if (e.key === "ArrowUp") focus(rows[i - 1]);
    else if (e.key === "ArrowRight" && node && !node.expanded) this.toggle(id).then(() => focus(this.el.querySelector(`[data-id="${CSS.escape(id)}"]`)));
    else if (e.key === "ArrowLeft") {
      if (node?.expanded && id !== ROOT) this.toggle(id).then(() => focus(this.el.querySelector(`[data-id="${CSS.escape(id)}"]`)));
      else if (node?.parent != null) focus(this.el.querySelector(`[data-id="${CSS.escape(node.parent)}"]`));
    } else return;
    e.preventDefault();
  }

  render() {
    const rowHtml = (id, level) => {
      const n = this.nodes.get(id);
      const leaf = Array.isArray(n.children) && n.children.length === 0;
      const tw = n.loading ? '<span class="tw" aria-hidden="true">${window.absIc("spinner", "spin-ic")}</span>'
        : leaf ? '<span class="tw leaf" aria-hidden="true"></span>'
        : `<button class="tw" type="button" tabindex="-1" aria-label="${n.expanded ? "Contraer" : "Expandir"} ${esc(n.name)}">${window.absIc(n.expanded ? "chevron-down" : "chevron-right")}</button>`;
      const kids = n.expanded && Array.isArray(n.children)
        ? n.children.map((c) => rowHtml(c, level + 1)).join("") : "";
      const err = n.expanded && n.error ? `<li class="tree-err" style="--lvl:${level + 1}">${window.absIc("x")} ${esc(n.error)}</li>` : "";
      return `<li role="treeitem" aria-expanded="${leaf ? "false" : n.expanded}" aria-selected="${id === this.selected}">
        <div class="tree-row${id === this.selected ? " sel" : ""}${id === ROOT ? " root" : ""}" data-id="${esc(id)}" style="--lvl:${level}">
          ${tw}<button class="tl" type="button" title="${esc(n.name)}"><span class="ti" aria-hidden="true">${window.absIc(id === ROOT ? "folders" : n.expanded && !leaf ? "folder-open" : "folder")}</span><span class="tn">${esc(n.name)}</span></button>
        </div>${kids || err ? `<ul role="group">${kids}${err}</ul>` : ""}</li>`;
    };
    this.el.innerHTML = `<ul role="tree" aria-label="Carpetas">${rowHtml(ROOT, 0)}</ul>`;
  }
}
