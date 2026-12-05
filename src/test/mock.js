// minimal PowerPoint mock storing slides as single-slide packages
window.__log = [];
(function(){
  const slides = []; let nid = 300;
  window.__slides = slides;
  window.__init = b64 => { slides.length = 0; slides.push({ id: (nid++) + '#', b64, tags: {} }); };
  const P = 12700;
  function mkShapes(s){
    // parse xfrm of top items synchronously from cached xml
    const items = (s.geo || []).map(g => ({ id: String(Math.random()), left: g.x/P, top: g.y/P, width: g.w/P, height: g.h/P, textFrame: { autoSizeSetting: '', verticalAlignment: '' }, load(){ } }));
    return { items, load(){} };
  }
  class Ctx {
    constructor(){ this.q = []; const me = this;
      this.presentation = {
        get slides(){ return { items: slides.map(x => ({ id: x.id, tags: { add: (k, v) => { x.tags[k] = v; } } })), load(){}, getItem: id => me.slide(id) }; },
        getSelectedSlides(){ return { items: slides.slice(0, 1), load(){} }; },
        insertSlidesFromBase64(b64, o){ me.q.push(async () => {
          const i = o.targetSlideId == null ? -1 : slides.findIndex(x => x.id === o.targetSlideId); if (o.targetSlideId != null && i < 0) throw new Error('bad target ' + o.targetSlideId);
          const ns = { id: (nid++) + '#', b64, tags: {} };
          const pkg = await UD.openPackage(b64); const doc = UD.parseXml(pkg.files.slide);
          ns.geo = UD.analyze(doc, pkg, { scheme: {} }).map(t => t.g);
          slides.splice(i + 1, 0, ns); __log.push('insert after ' + o.targetSlideId); }); },
        setSelectedSlides(){}
      };
    }
    slide(id){ const me = this; const s = slides.find(x => x.id === id); if (!s) throw new Error('no slide ' + id);
      return { exportAsBase64(){ const r = {}; me.q.push(async () => { r.value = s.b64; }); return r; },
        delete(){ me.q.push(async () => { slides.splice(slides.indexOf(s), 1); __log.push('delete ' + id); }); },
        tags: { items: Object.entries(s.tags).map(([key, value]) => ({ key, value })), load(){}, add(k, v){ s.tags[k] = v; } },
        get shapes(){ return s._sh || (s._sh = mkShapes(s)); } };
    }
    async sync(){ const q = this.q; this.q = []; for (const f of q) await f(); }
  }
  window.PowerPoint = { run: async f => { const c = new Ctx(); const r = await f(c); await c.sync(); return r; } };
  window.Office = { context: null, onReady: () => Promise.resolve({ host: 'PowerPoint' }), HostType: { PowerPoint: 'PowerPoint' }, };
  window.Office.context = { requirements: { isSetSupported: (n,v) => v !== '1.10' }, document: { settings: { _d:{}, get(k){return this._d[k]}, set(k,v){this._d[k]=v}, saveAsync(){} } } };
})();
