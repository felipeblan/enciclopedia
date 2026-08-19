(function () {
  const data = window.SITE_DATA || { documents: [] };
  const app = document.getElementById("app");
  const docs = data.documents;
  const categories = ["Todos", ...new Set(docs.map((doc) => doc.category))];
  let activeCategory = "Todos";
  let query = "";

  const escapeHtml = (value) => String(value ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");

  const runsHtml = (runs = []) => runs.map((run) => {
    let text = escapeHtml(run.text).replaceAll("\n", "<br />");
    if (run.bold) text = `<strong>${text}</strong>`;
    if (run.italic) text = `<em>${text}</em>`;
    if (run.underline) text = `<u>${text}</u>`;
    return text;
  }).join("");

  const slugFromHash = () => decodeURIComponent(location.hash.replace(/^#\/?/, "").split("?")[0]);
  const currentDoc = () => docs.find((doc) => doc.id === slugFromHash());

  function renderHome() {
    const filtered = docs.filter((doc) => {
      const categoryMatch = activeCategory === "Todos" || doc.category === activeCategory;
      const haystack = `${doc.title} ${doc.short} ${doc.category} ${doc.keywords.join(" ")} ${doc.searchText}`.toLowerCase();
      return categoryMatch && (!query || haystack.includes(query.toLowerCase()));
    });

    app.innerHTML = `
      <section class="hero">
        <div>
          <div class="eyebrow">Compendio de taller · 2026</div>
          <h1>Medir bien<br />es <em>entender</em><br />mejor.</h1>
          <p class="hero-intro">Un atlas digital construido a partir de doce informes de metrología y diagnóstico automotriz. Explora cada instrumento por función, aplicación, precisión y cuidado.</p>
        </div>
        <div class="hero-stat"><strong>12</strong><span>instrumentos reunidos<br />en un solo lugar</span></div>
      </section>
      <section class="toolbar" aria-label="Buscar y filtrar instrumentos">
        <label class="search-wrap"><span class="search-icon">⌕</span><input id="search" type="search" placeholder="Buscar por instrumento, parte, norma…" value="${escapeHtml(query)}" /></label>
        <div class="filter-row">${categories.map((category) => `<button class="filter ${activeCategory === category ? "active" : ""}" data-category="${escapeHtml(category)}">${escapeHtml(category)}</button>`).join("")}</div>
      </section>
      <section>
        <div class="section-head"><h2>Índice de instrumentos</h2><span class="result-count">${filtered.length} de ${docs.length}</span></div>
        ${filtered.length ? `<div class="instrument-grid">${filtered.map(cardHtml).join("")}</div>` : `<div class="no-results">No encontramos una coincidencia. Prueba con otra palabra o categoría.</div>`}
      </section>`;

    document.querySelectorAll("[data-category]").forEach((button) => button.addEventListener("click", () => {
      activeCategory = button.dataset.category;
      renderHome();
      document.getElementById("search")?.focus();
    }));
    document.getElementById("search")?.addEventListener("input", (event) => {
      query = event.target.value;
      renderHome();
      const input = document.getElementById("search");
      input?.focus();
      input?.setSelectionRange(query.length, query.length);
    });
  }

  function cardHtml(doc, index) {
    return `<a class="instrument-card accent-${doc.accent}" href="#/${doc.id}">
      <div class="card-top"><span class="card-index">${String(index + 1).padStart(2, "0")}</span><span class="card-accent" aria-hidden="true"></span></div>
      <div class="card-body"><h3>${escapeHtml(doc.title)}</h3><p>${escapeHtml(doc.short)}</p></div>
      <div class="card-footer"><span>${escapeHtml(doc.category)}</span><span class="card-arrow">↗</span></div>
    </a>`;
  }

  function renderAbout() {
    app.innerHTML = `<section class="about-page">
      <div class="eyebrow">Sobre este atlas</div>
      <h1>De los informes<br />al banco de trabajo.</h1>
      <p class="intro">Este sitio organiza los doce informes originales como una biblioteca técnica navegable. El contenido se conserva completo: explicaciones, listas, tablas y material visual.</p>
      <div class="about-grid">
        <article><h2>Medición</h2><p>Instrumentos para comprobar longitud, espesor, planitud, rugosidad y desviación.</p></article>
        <article><h2>Diagnóstico</h2><p>Herramientas para leer síntomas del motor, presión, holguras y sistemas electrónicos.</p></article>
        <article><h2>Aplicación</h2><p>Cada ficha reúne partes, funcionamiento, precisión, usos, cuidados y referencias.</p></article>
      </div>
    </section>`;
  }

  function renderDetail(doc) {
    const headings = doc.nodes.filter((node) => node.type === "heading").slice(0, 12);
    const imageGallery = doc.images.length ? `<div class="gallery">${doc.images.map((src, i) => `<figure><img src="${src}" alt="Imagen de ${escapeHtml(doc.title)} ${i + 1}" loading="lazy" /><figcaption>REFERENCIA VISUAL ${String(i + 1).padStart(2, "0")}</figcaption></figure>`).join("")}</div>` : `<div class="content-note">Este informe no contiene imágenes incrustadas.</div>`;
    app.innerHTML = `<div class="accent-${doc.accent}">
      <section class="detail-hero">
        <div><a class="eyebrow" href="#/">← Volver al índice</a><h1>${escapeHtml(doc.title)}</h1><p class="lead">${escapeHtml(doc.short)}</p></div>
        <div class="detail-meta"><div class="meta-block"><span>Categoría</span><strong>${escapeHtml(doc.category)}</strong></div><div class="meta-block"><span>Extensión</span><strong>${doc.wordCount.toLocaleString("es-EC")} palabras</strong></div><div class="meta-block"><span>Fuente</span><strong>${escapeHtml(doc.source)}</strong></div><div class="meta-block"><span>Contenido</span><strong>Texto · tablas · imágenes</strong></div></div>
      </section>
      <section class="detail-layout">
        <nav class="detail-nav"><a class="back" href="#/">Índice completo</a><p class="section-label">En este informe</p>${headings.map((heading, i) => `<a href="#section-${i}">${runsHtml(heading.runs)}</a>`).join("")}</nav>
        <article class="detail-content"><p class="content-note">Informe original transcrito para consulta digital. Desplázate para revisar el contenido completo.</p>${renderNodes(doc.nodes)}<h2>Referencias visuales</h2>${imageGallery}</article>
        <aside><p class="section-label">Palabras clave</p><div class="filter-row">${doc.keywords.map((word) => `<span class="filter active">${escapeHtml(word)}</span>`).join("")}</div></aside>
      </section>
    </div>`;
    document.querySelectorAll(".detail-content h2, .detail-content h3").forEach((heading, i) => heading.id = `section-${i}`);
  }

  function renderNodes(nodes) {
    let html = "";
    let listOpen = false;
    let headingIndex = 0;
    const closeList = () => { if (listOpen) { html += "</ul>"; listOpen = false; } };
    nodes.forEach((node) => {
      if (node.type === "listItem") {
        if (!listOpen) { html += "<ul>"; listOpen = true; }
        html += `<li style="margin-left:${Math.min(node.level, 2) * 16}px">${runsHtml(node.runs)}</li>`;
      } else {
        closeList();
        if (node.type === "paragraph") html += `<p>${runsHtml(node.runs)}</p>`;
        if (node.type === "heading") {
          const tag = node.level === 1 ? "h2" : "h3";
          html += `<${tag} data-heading-index="${headingIndex++}">${runsHtml(node.runs)}</${tag}>`;
        }
        if (node.type === "table") html += `<table><tbody>${node.rows.map((row) => `<tr>${row.map((cell) => `<td>${escapeHtml(cell).replaceAll("\n", "<br />")}</td>`).join("")}</tr>`).join("")}</tbody></table>`;
      }
    });
    closeList();
    return html;
  }

  function render() {
    const path = slugFromHash();
    if (path === "about") renderAbout();
    else if (currentDoc()) renderDetail(currentDoc());
    else renderHome();
    window.scrollTo({ top: 0, behavior: "instant" });
  }

  window.addEventListener("hashchange", render);
  render();
})();
