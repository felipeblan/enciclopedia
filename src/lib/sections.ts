export interface Section {
  id: string;
  title: string;
  markdown: string;
  html: string;
}

function slugify(value: string): string {
  const replacements: Record<string, string> = {
    á: "a",
    é: "e",
    í: "i",
    ó: "o",
    ú: "u",
    ü: "u",
    ñ: "n",
  };
  return value
    .toLowerCase()
    .replace(/[áéíóúüñ]/g, (c) => replacements[c] || c)
    .replace(/[^a-z0-9]+/g, "-")
    .replace(/^-+|-+$/g, "");
}

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}

function renderInline(text: string): string {
  return escapeHtml(text)
    .replace(/\*\*(.+?)\*\*/g, "<strong>$1</strong>")
    .replace(/\*(.+?)\*/g, "<em>$1</em>")
    .replace(/!\[(.*?)\]\((.*?)\)/g, '<img alt="$1" src="$2" loading="lazy" />')
    .replace(/\[(.*?)\]\((.*?)\)/g, '<a href="$2">$1</a>');
}

export function renderMarkdown(markdown: string): string {
  const lines = markdown.split("\n");
  let html = "";
  let inList = false;
  let listBuffer: string[] = [];
  let inTable = false;
  let tableBuffer: string[][] = [];

  function flushList() {
    if (inList) {
      html += "<ul>" + listBuffer.map((item) => `<li>${item}</li>`).join("") + "</ul>";
      inList = false;
      listBuffer = [];
    }
  }

  function flushTable() {
    if (inTable) {
      if (tableBuffer.length > 0) {
        html += "<table><tbody>";
        for (const row of tableBuffer) {
          html += "<tr>" + row.map((cell) => `<td>${renderInline(cell)}</td>`).join("") + "</tr>";
        }
        html += "</tbody></table>";
      }
      inTable = false;
      tableBuffer = [];
    }
  }

  for (let rawLine of lines) {
    const line = rawLine.trimEnd();
    const trimmed = line.trim();

    if (trimmed === "") {
      flushList();
      flushTable();
      continue;
    }

    if (trimmed.startsWith("|") && trimmed.endsWith("|")) {
      flushList();
      // Skip markdown table separator row like | --- | --- |
      if (/^\|[\s\-:|]+\|$/.test(trimmed)) {
        continue;
      }
      if (!inTable) inTable = true;
      const cells = trimmed
        .slice(1, -1)
        .split("|")
        .map((cell) => cell.trim());
      tableBuffer.push(cells);
      continue;
    }

    if (trimmed.startsWith("### ")) {
      flushList();
      flushTable();
      html += `<h3>${renderInline(trimmed.slice(4))}</h3>`;
      continue;
    }

    if (trimmed.startsWith("## ")) {
      flushList();
      flushTable();
      html += `<h2>${renderInline(trimmed.slice(3))}</h2>`;
      continue;
    }

    if (trimmed.startsWith("- ")) {
      flushTable();
      if (!inList) inList = true;
      listBuffer.push(renderInline(trimmed.slice(2)));
      continue;
    }

    flushList();
    flushTable();
    html += `<p>${renderInline(line)}</p>`;
  }

  flushList();
  flushTable();
  return html;
}

export function parseSections(body: string): { preamble: string; sections: Section[] } {
  const lines = body.split("\n");
  const sections: Section[] = [];
  let preamble = "";
  let currentTitle = "";
  let currentLines: string[] = [];

  function flush() {
    if (currentTitle) {
      const markdown = currentLines.join("\n").trim();
      sections.push({
        id: slugify(currentTitle),
        title: currentTitle,
        markdown,
        html: renderMarkdown(markdown),
      });
    } else if (currentLines.length > 0) {
      preamble = currentLines.join("\n").trim();
    }
  }

  for (const line of lines) {
    if (line.startsWith("## ")) {
      flush();
      currentTitle = line.replace(/^##\s+/, "");
      currentLines = [];
    } else {
      currentLines.push(line);
    }
  }
  flush();

  return { preamble, sections };
}
