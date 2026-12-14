/* Inconsistency Lab — scripts du site
   1. langue EN/FR   2. grille de l'accueil   3. derniers posts Bluesky
   4. publications (OpenAlex)   5. formulaire de contact (Web3Forms)
   Les réglages se modifient dans le Google Doc (section 1. Réglages). */
(function () {
  "use strict";

  // Réglages : viennent du Google Doc (section « 1. Réglages »), via assets/config.js généré à chaque mise à jour.
  var CONFIG = {
    orcid: "0000-0002-1954-2219",
    bluesky: "vaidis.bsky.social",
    blueskyCount: 3,
    pubsPerColumn: 3,
    web3formsKey: "502b2f2e-a6a6-41f5-8dfe-ddb9fb9c55ec",
    contactEmail: "david.vaidis@univ-tlse2.fr",
    excludeDois: [],
    addDois: []
  };
  if (window.IL_CONFIG) for (var ck in window.IL_CONFIG) if (window.IL_CONFIG[ck] !== "" && window.IL_CONFIG[ck] != null) CONFIG[ck] = window.IL_CONFIG[ck];

  var html = document.documentElement;
  function lang() { return html.getAttribute("data-lang") || "en"; }
  function t(en, fr) { return lang() === "fr" ? fr : en; }

  /* 1. Langue -------------------------------------------------------- */
  function setLang(l) {
    html.setAttribute("data-lang", l);
    html.setAttribute("lang", l);
    var btns = document.querySelectorAll(".lang-toggle button");
    for (var i = 0; i < btns.length; i++) btns[i].setAttribute("aria-pressed", String(btns[i].getAttribute("data-l") === l));
    try { localStorage.setItem("il-lang", l); } catch (e) {}
    document.dispatchEvent(new CustomEvent("langchange"));
  }
  var initial = "en";
  try {
    initial = localStorage.getItem("il-lang") || ((navigator.language || "").toLowerCase().indexOf("fr") === 0 ? "fr" : "en");
  } catch (e) {}
  setLang(initial);
  document.addEventListener("click", function (ev) {
    var b = ev.target.closest ? ev.target.closest(".lang-toggle button") : null;
    if (b) setLang(b.getAttribute("data-l"));
  });

  /* 2. Grille 96 carrés (un seul hors norme) -------------------------- */
  var grid = document.getElementById("grid96");
  if (grid) {
    for (var g = 0; g < 96; g++) {
      var c = document.createElement("i");
      if (g === 41) c.className = "odd";
      grid.appendChild(c);
    }
  }

  function el(tag, cls, text) {
    var n = document.createElement(tag);
    if (cls) n.className = cls;
    if (text !== undefined) n.textContent = text;
    return n;
  }
  function fmtDate(iso) {
    try { return new Date(iso).toLocaleDateString(lang() === "fr" ? "fr-FR" : "en-GB", { day: "numeric", month: "short", year: "numeric" }); }
    catch (e) { return iso.slice(0, 10); }
  }

  /* 3. Bluesky --------------------------------------------------------- */
  var postsBox = document.getElementById("bsky-posts");
  var bskyItems = null;
  function renderBsky() {
    if (!postsBox || !bskyItems) return;
    postsBox.innerHTML = "";
    bskyItems.forEach(function (p) {
      var a = el("a", "post");
      a.href = p.url;
      a.appendChild(el("p", "meta", fmtDate(p.date) + " · Bluesky"));
      a.appendChild(el("p", "body", p.text.length > 280 ? p.text.slice(0, 277) + "…" : p.text));
      postsBox.appendChild(a);
    });
  }
  if (postsBox) {
    fetch("https://public.api.bsky.app/xrpc/app.bsky.feed.getAuthorFeed?actor=" + encodeURIComponent(CONFIG.bluesky) + "&filter=posts_no_replies&limit=30")
      .then(function (r) { if (!r.ok) throw new Error(r.status); return r.json(); })
      .then(function (data) {
        bskyItems = (data.feed || [])
          .filter(function (it) { return !it.reason && it.post && it.post.record && it.post.record.text; })
          .slice(0, CONFIG.blueskyCount)
          .map(function (it) {
            var rkey = it.post.uri.split("/").pop();
            return { text: it.post.record.text, date: it.post.record.createdAt, url: "https://bsky.app/profile/" + CONFIG.bluesky + "/post/" + rkey };
          });
        if (bskyItems.length) renderBsky();
      })
      .catch(function () { /* on garde le message par défaut */ });
    document.addEventListener("langchange", renderBsky);
  }

  /* 4. Publications ------------------------------------------------------ */
  var FALLBACK = {
    latest: [
      { y: 2026, t: "Low-tech medicine: Enhanced definition and scope. A narrative review.", j: "Advances in Clinical and Experimental Medicine", doi: "10.17219/acem/224445", c: 2, oa: true, hal: "https://ehesp.hal.science/hal-05713185" },
      { y: 2026, t: "The advantage of Big Team Science: Lessons learned from cognitive science.", j: "Collabra: Psychology", doi: "10.1525/collabra.160129", c: 10, oa: true, hal: "https://hal.science/hal-05312100" },
      { y: 2025, t: "A large-scale study of binding communication to promote ecological behavior.", j: "Journal of Environmental Psychology", doi: "10.1016/j.jenvp.2025.102723", c: 3, oa: true, hal: "https://hal.science/hal-05213008" }
    ],
    cited: [
      { y: 2019, t: "Respectable challenges to respectable theory: Cognitive dissonance theory requires conceptualization clarification and operational tools.", j: "Frontiers in Psychology", doi: "10.3389/fpsyg.2019.01189", c: 117, oa: true, hal: "https://shs.hal.science/halshs-03772464" },
      { y: 2019, t: "Assessing risk-taking: What to measure and how to measure it.", j: "Journal of Risk Research", doi: "10.1080/13669877.2019.1591489", c: 99, oa: false, hal: "https://shs.hal.science/halshs-03772468" },
      { y: 2024, t: "Registered Replication Report: A multi-lab replication of the induced compliance paradigm of cognitive dissonance.", j: "Advances in Methods and Practices in Psychological Science", doi: "10.1177/25152459231213375", c: 53, oa: true, hal: "https://hal.science/hal-04443137" }
    ],
    bts: [
      { y: 2021, t: "A multi-country test of brief reappraisal interventions on emotions during the COVID-19 pandemic.", j: "Nature Human Behaviour", doi: "10.1038/s41562-021-01173-x", c: 191, oa: true, hal: "https://hal.science/hal-03508475" },
      { y: 2022, t: "In COVID-19 health messaging, loss framing increases anxiety with little-to-no concomitant benefits.", j: "Affective Science", doi: "10.1007/s42761-022-00128-3", c: 77, oa: true, hal: "https://hal.science/hal-03846900" },
      { y: 2022, t: "A global experiment on motivating social distancing during the COVID-19 pandemic.", j: "PNAS", doi: "10.1073/pnas.2111091119", c: 72, oa: true, hal: null }
    ]
  };
  function notExcluded(p) { return CONFIG.excludeDois.map(function (x) { return String(x).toLowerCase(); }).indexOf(p.doi.toLowerCase()) < 0; }
  var pubs = { latest: FALLBACK.latest.filter(notExcluded), cited: FALLBACK.cited.filter(notExcluded), bts: FALLBACK.bts.filter(notExcluded) };
  var thisYear = new Date().getFullYear();
  var OA_ICON = '<svg width="12" height="16" viewBox="0 0 12 16" aria-hidden="true"><rect x="1" y="7" width="10" height="8" rx="1.5" fill="none" stroke="currentColor" stroke-width="1.6"></rect><path d="M3.5 7 V4.5 a2.5 2.5 0 0 1 5 0 V3.5" fill="none" stroke="currentColor" stroke-width="1.6"></path><circle cx="6" cy="11" r="1.2" fill="currentColor"></circle></svg>';

  function pubItem(p) {
    var li = el("li");
    li.appendChild(el("span", "yr", String(p.y)));
    var ref = el("div", "ref");
    var ttl = el("span", "ttl", p.t + " ");
    var j = el("em", null, p.j);
    ttl.appendChild(j);
    ttl.appendChild(document.createTextNode("."));
    ref.appendChild(ttl);
    var meta = el("span", "meta");
    meta.appendChild(el("span", null, p.c + " " + t("cit.", "cit.")));
    meta.appendChild(el("span", null, (p.c / Math.max(1, thisYear - p.y + 1)).toFixed(1) + " " + t("cit./yr", "cit./an")));
    if (p.oa) {
      var oa = el("span", "oa");
      oa.innerHTML = OA_ICON;
      oa.appendChild(document.createTextNode(t("Open access", "Accès ouvert")));
      meta.appendChild(oa);
    }
    if (p.doi || p.url) { var d = el("a", null, p.doi ? "DOI ↗" : t("Article ↗", "Article ↗")); d.href = p.doi ? "https://doi.org/" + p.doi : p.url; meta.appendChild(d); }
    if (p.hal) { var h = el("a", null, "HAL ↗"); h.href = p.hal; meta.appendChild(h); }
    ref.appendChild(meta);
    li.appendChild(ref);
    return li;
  }
  /* Chargement OpenAlex commun : travaux liés à l'ORCID + DOI ajoutés dans le Doc.
     Position d'auteur : par ORCID, sinon par nom (« Vaidis »). OpenAlex coupe la liste
     d'auteurs à 100 dans ses réponses : au-delà, on classe en Big Team Science. */
  var OA_SELECT = "&select=doi,title,language,publication_year,publication_date,cited_by_count,open_access,authorships,locations,primary_location,id";
  function oaToPub(w) {
    if (!w.title) return null;
    var doi = w.doi ? w.doi.replace("https://doi.org/", "").toLowerCase() : "";
    // « DOI à exclure » : un DOI, un identifiant OpenAlex (W123…) ou un extrait du titre
    var wid = String(w.id || "").split("/").pop().toLowerCase(), tl = w.title.toLowerCase();
    var hit = CONFIG.excludeDois.some(function (x) {
      x = String(x).toLowerCase().trim();
      return x && (x === doi || x === wid || (x.length > 15 && tl.indexOf(x) >= 0));
    });
    if (hit) return null;
    var au = w.authorships || [], idx = -1, i;
    for (i = 0; i < au.length; i++) { var o = au[i].author && au[i].author.orcid; if (o && o.indexOf(CONFIG.orcid) >= 0) { idx = i; break; } }
    if (idx < 0) for (i = 0; i < au.length; i++) {
      var nm = ((au[i].author && au[i].author.display_name) || "") + " " + (au[i].raw_author_name || "");
      if (/vaidis/i.test(nm)) { idx = i; break; }
    }
    var truncated = au.length >= 100;
    var key = idx === 0 || idx === 1 || (idx > 1 && !truncated && idx === au.length - 1);
    if (idx < 0) key = au.length < 10;
    var hal = null;
    (w.locations || []).forEach(function (l) { var u = l.landing_page_url || ""; if (!hal && /hal\.science|archives-ouvertes\.fr/.test(u)) hal = u.replace(/\/document$/, ""); });
    var pl = w.primary_location || {};
    return {
      y: w.publication_year, date: w.publication_date || String(w.publication_year), t: w.title.replace(/\.$/, "") + ".",
      j: (pl.source && pl.source.display_name) || "", doi: doi, url: pl.landing_page_url || w.id || "",
      c: w.cited_by_count || 0, oa: !!(w.open_access && w.open_access.is_oa), hal: hal, lang: w.language,
      cat: key ? "key" : "bts"
    };
  }
  function loadPubs() {
    function get(u) { return fetch(u).then(function (r) { if (!r.ok) throw new Error(r.status); return r.json(); }); }
    var reqs = [get("https://api.openalex.org/works?filter=author.orcid:" + CONFIG.orcid + ",type:article|review&per-page=200&sort=publication_date:desc" + OA_SELECT)];
    var add = (CONFIG.addDois || []).map(function (x) { return String(x).trim().replace(/^https?:\/\/(dx\.)?doi\.org\//i, ""); }).filter(Boolean);
    if (add.length) reqs.push(get("https://api.openalex.org/works?filter=doi:" + add.map(function (d) { return encodeURIComponent(d).replace(/%2F/gi, "/"); }).join("|") + "&per-page=100" + OA_SELECT).catch(function () { return { results: [] }; }));
    return Promise.all(reqs).then(function (res) {
      var seen = {}, out = [];
      res.forEach(function (data) {
        (data.results || []).forEach(function (w) {
          var p = oaToPub(w); if (!p) return;
          var k1 = p.doi, k2 = p.t.toLowerCase().replace(/[^a-z0-9]/g, "");
          if ((k1 && seen[k1]) || seen[k2]) return;
          if (k1) seen[k1] = true; seen[k2] = true;
          out.push(p);
        });
      });
      out.sort(function (a, b) { return a.date < b.date ? 1 : -1; });
      return out;
    });
  }

  function renderPubs() {
    ["latest", "cited", "bts"].forEach(function (k) {
      var ol = document.getElementById("pubs-" + k);
      if (!ol) return;
      ol.innerHTML = "";
      pubs[k].forEach(function (p) { ol.appendChild(pubItem(p)); });
    });
  }
  if (document.getElementById("pubs-latest")) {
    renderPubs();
    document.addEventListener("langchange", renderPubs);
    loadPubs()
      .then(function (list) {
        var en = list.filter(function (p) { return p.lang === "en"; });
        var key = en.filter(function (p) { return p.cat === "key"; }), other = en.filter(function (p) { return p.cat === "bts"; });
        var n = CONFIG.pubsPerColumn;
        if (key.length < 2 * n) return; // données incomplètes : on garde la liste de secours
        var latest = key.slice(0, n);
        var cited = key.slice(n).sort(function (a, b) { return b.c - a.c; }).slice(0, n);
        var bts = other.sort(function (a, b) { return b.c - a.c; }).slice(0, n);
        pubs = { latest: latest, cited: cited, bts: bts.length ? bts : pubs.bts };
        renderPubs();
      })
      .catch(function () { /* liste de secours */ });
  }

  /* 4 bis. Page « Toutes les publications » ---------------------------------- */
  var allBox = document.getElementById("pubs-all");
  if (allBox) {
    var ALL = [], st = { cat: "all", oa: false, en: false, q: "" };
    var countEl = document.getElementById("pf-count");
    function renderAll() {
      var q = st.q.toLowerCase();
      var list = ALL.filter(function (p) {
        if (st.cat !== "all" && p.cat !== st.cat) return false;
        if (st.oa && !p.oa) return false;
        if (st.en && p.lang !== "en") return false;
        if (q && (p.t + " " + p.j).toLowerCase().indexOf(q) < 0) return false;
        return true;
      });
      allBox.innerHTML = "";
      list.forEach(function (p) { allBox.appendChild(pubItem(p)); });
      countEl.textContent = list.length + " / " + ALL.length + " " + t("publications", "publications");
    }
    document.getElementById("pf-cat").addEventListener("click", function (ev) {
      var b = ev.target.closest("button"); if (!b) return;
      st.cat = b.getAttribute("data-v");
      var bs = this.querySelectorAll("button");
      for (var i = 0; i < bs.length; i++) bs[i].setAttribute("aria-pressed", String(bs[i] === b));
      renderAll();
    });
    document.getElementById("pf-oa").addEventListener("change", function () { st.oa = this.checked; renderAll(); });
    document.getElementById("pf-en").addEventListener("change", function () { st.en = this.checked; renderAll(); });
    document.getElementById("pf-q").addEventListener("input", function () { st.q = this.value; renderAll(); });
    document.addEventListener("langchange", function () { if (ALL.length) renderAll(); });
    loadPubs()
      .then(function (list) { ALL = list; renderAll(); })
      .catch(function () { countEl.innerHTML = t("The list could not be loaded. ", "La liste n’a pas pu être chargée. ") + '<a href="https://cv.hal.science/dcvaidis">HAL ↗</a>'; });
  }

  /* 5. Formulaire de contact (Web3Forms + hCaptcha) ----------------------- */
  var form = document.getElementById("contact-form");
  if (form) {
    var msg = document.getElementById("form-msg");
    form.querySelector('input[name="access_key"]').value = CONFIG.web3formsKey;
    form.addEventListener("submit", function (ev) {
      ev.preventDefault();
      if (CONFIG.web3formsKey.indexOf("VOTRE-CLE") === 0) {
        window.location.href = "mailto:" + CONFIG.contactEmail;
        return;
      }
      var cap = form.querySelector('textarea[name="h-captcha-response"]');
      if (cap && !cap.value) { msg.textContent = t("Please complete the captcha.", "Merci de valider le captcha."); return; }
      msg.textContent = t("Sending…", "Envoi…");
      fetch(form.action, { method: "POST", body: new FormData(form), headers: { Accept: "application/json" } })
        .then(function (r) { return r.json(); })
        .then(function (res) {
          if (res.success) { form.reset(); msg.textContent = t("Thank you, your message has been sent.", "Merci, votre message a bien été envoyé."); }
          else { msg.textContent = t("Sending failed. Please write to ", "L'envoi a échoué. Écrivez à ") + CONFIG.contactEmail; }
        })
        .catch(function () { msg.textContent = t("Sending failed. Please write to ", "L'envoi a échoué. Écrivez à ") + CONFIG.contactEmail; });
    });
  }

  /* Easter egg : Tetris dans un panneau à droite */
  function closeTetris() {
    var d = document.querySelector(".tetris-drawer"), v = document.querySelector(".tetris-veil");
    if (d) d.remove();  // retirer l'iframe coupe aussi la musique
    if (v) v.remove();
  }
  function openTetris() {
    if (document.querySelector(".tetris-drawer")) return;
    var v = document.createElement("div"); v.className = "tetris-veil"; v.addEventListener("click", closeTetris);
    var d = document.createElement("aside"); d.className = "tetris-drawer"; d.setAttribute("aria-label", "Tetris");
    var b = document.createElement("button"); b.className = "close"; b.type = "button"; b.textContent = "✕";
    b.setAttribute("aria-label", t("Close", "Fermer")); b.addEventListener("click", closeTetris);
    var f = document.createElement("iframe"); f.src = "assets/tetris.html"; f.title = "Tetris";
    d.appendChild(b); d.appendChild(f);
    document.body.appendChild(v); document.body.appendChild(d);
    f.addEventListener("load", function () { try { f.contentWindow.focus(); } catch (e) {} });
  }
  var egg = document.querySelector(".egg");
  if (egg) egg.addEventListener("click", openTetris);
  document.addEventListener("keydown", function (e) { if (e.key === "Escape") closeTetris(); });
  window.addEventListener("message", function (e) { if (e.data === "il-tetris-close") closeTetris(); });

  /* Vie du labo : agrandir une photo */
  document.addEventListener("click", function (e) {
    var a = e.target.closest && e.target.closest("a.lb");
    if (!a) return;
    e.preventDefault();
    var box = document.createElement("div"); box.className = "lightbox";
    var im = document.createElement("img"); im.src = a.getAttribute("href"); im.alt = "";
    box.appendChild(im); box.addEventListener("click", function () { box.remove(); });
    document.body.appendChild(box);
  });

  /* Liens vers d'autres sites : nouvel onglet (y compris les liens ajoutés après chargement) */
  function markExternal(a) {
    if (!a || !a.href || !/^https?:/i.test(a.href) || a.host === location.host) return;
    a.target = "_blank";
    a.rel = "noopener noreferrer";
  }
  Array.prototype.forEach.call(document.querySelectorAll("a[href]"), markExternal);
  document.addEventListener("click", function (ev) { markExternal(ev.target.closest && ev.target.closest("a[href]")); }, true);

  var y = document.getElementById("year");
  if (y) y.textContent = String(thisYear);
})();
