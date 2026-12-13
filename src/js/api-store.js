/* Antic online: ApiStore, a T.store that reads and writes through the Antic API (server/api) instead of Excel.
 * The screens use it exactly as they use the Excel store; the calculated columns arrive already worked out.
 * It remembers each row's version from the last load, so a save over someone else's newer change is refused
 * (the API says who changed it) rather than overwriting it.
 * Started by taskpane.html?online (served by the API itself). Sign-in is a development stand-in for now:
 * ?tenant=<business> and ?user=<name>, sent as the X-Antic-Tenant and X-Antic-User headers. */
window.T = window.T || {};

(function (T) {
  'use strict';

  class ApiStore {
    constructor(opts) {
      this.base = opts.base || '';
      this.tenant = opts.tenant;
      this.user = opts.user;
      this.versions = {};       // table -> key -> row_version, from the last load
      this.keys = {};           // table -> its key column, from the last load
      this.online = true;
    }
    get isLive() { return true; }

    async call(method, url, body) {
      let res;
      try {
        res = await fetch(this.base + url, { method, headers: { 'Content-Type': 'application/json', 'X-Antic-Tenant': this.tenant, 'X-Antic-User': this.user },
          body: body === undefined ? undefined : JSON.stringify(body), cache: 'no-store' });
      } catch (e) { throw new Error('Antic’s server can’t be reached. Check it is running, then try again.'); }
      let data = null; try { data = await res.json(); } catch (e) { /* not JSON */ }
      if (!res.ok) throw Object.assign(new Error((data && data.error) || `The server answered ${res.status}`), { status: res.status, code: data && data.code, key: data && data.key });
      return data;
    }

    async loadTables(names) {
      const out = await this.call('POST', '/api/load', { names });
      for (const [n, t] of Object.entries(out)) {
        if (t.versions) { this.versions[n] = Object.assign(this.versions[n] || {}, t.versions); delete t.versions; }
      }
      return out;
    }
    async readValues(refs) { return this.call('POST', '/api/values/read', { refs }); }
    async writeValues(map) { await this.call('POST', '/api/values/write', { values: map }); }

    async addRows(name, records) {
      const r = await this.call('POST', `/api/tables/${encodeURIComponent(name)}/add`, { records });
      const v = this.versions[name] || (this.versions[name] = {});
      for (const k of r.keys || []) v[k] = 1;
      return r;
    }
    async updateRows(name, keyCol, changes) {
      const v = this.versions[name] || {};
      const withVersions = changes.map(ch => Object.assign({}, ch, v[ch.key] != null ? { version: v[ch.key] } : {}));
      const r = await this.call('POST', `/api/tables/${encodeURIComponent(name)}/update`, { keyCol, changes: withVersions });
      Object.assign(this.versions[name] || (this.versions[name] = {}), r.versions || {});
      return r;
    }
    async deleteRows(name, keyCol, keys) {
      const r = await this.call('POST', `/api/tables/${encodeURIComponent(name)}/delete`, { keyCol, keys });
      const v = this.versions[name]; if (v) for (const k of keys) delete v[k];
      return r;
    }
    async replaceRows(name) { throw new Error(`${name}: replacing a whole table isn’t done from the screens online`); }

    /** Build model on the server: starts the job and follows it, calling step(text) as it moves on. Returns the job. */
    async serverBuild(step) {
      let job = await this.call('POST', '/api/build');
      while (job.state === 'running') {
        if (step) await step(job.step);
        await new Promise(r => setTimeout(r, 400));
        job = await this.call('GET', '/api/build/' + job.id);
      }
      if (job.state === 'failed') throw new Error(job.error || 'The build failed');
      return job;
    }

    // The database already has every table and column.
    async ensureTable() { return false; }
    async ensureColumns() { return []; }
    async dropEmptyColumns() { return []; }
    async tableColumn() { return null; }
    // Sheets, names, formats and the selection belong to Excel.
    async ensureNames() {} async setNames() {} async writeCells() {} async formatColumns() {} async setWidths() {}
    async writeSheet() {} async activateSheet() {} async sheetMarker() { return null; }
    async readSelection() { throw new Error('Reading cells selected in Excel only works inside Excel: choose a file or paste instead'); }
  }

  T.ApiStore = ApiStore;
  /** ?online in the address: the API's own page (development). Returns the store, or null when not online. */
  T.onlineStore = function () {
    if (!/[?&]online\b/.test(location.search)) return null;
    const p = new URLSearchParams(location.search);
    return new ApiStore({ tenant: (p.get('tenant') || 'demo').toLowerCase(), user: p.get('user') || 'dev@localhost' });
  };
})(window.T);
