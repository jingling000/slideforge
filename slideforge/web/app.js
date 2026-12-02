/* SlideForge workbench — client side.
 * Renders the deck AST returned by the server into a 1280×720 logical canvas
 * that mirrors the .pptx layout (1 inch = 96 px).
 */
(() => {
  "use strict";

  const IN = 96; // px per inch on the logical canvas
  const W = 1280;
  const H = 720;
  const MX = 0.85 * IN;
  const CW = W - 2 * MX;
  const TOP_Y = 0.62 * IN;
  const BODY_Y = 1.92 * IN;
  const BODY_H = H - BODY_Y - 0.95 * IN;
  // a page with no heading and no section label is a preamble: start it high,
  // otherwise the empty band above the text looks like a missing title
  const bodyTop = (t, theme) => (t.bottom > 0 ? Math.max(BODY_Y, t.bottom + bgap(theme)) : 1.15 * IN);

  const MODE_FILENAMES = { md: "deck.md", tex: "deck.tex", json: "deck.json" };
  const MODE_PLACEHOLDERS = {
    md: "在这里粘贴 Markdown…",
    tex: "在这里粘贴 LaTeX（beamer / article）…",
    json: "在这里粘贴 JSON 或 YAML…",
  };
  const MODE_HINTS = {
    md: '用 <code>---</code> 分页 · <code>$$…$$</code> 写公式 · <code>&lt;!-- layout: code --&gt;</code> 指定版式',
    tex: 'beamer：每个 <code>frame</code> 一页 · article：每个 <code>section</code> 一页 · 也支持 <code>\input</code> 子文件',
    json: '与 Markdown 相同的版式：<code>slides[]</code> 里写 <code>title</code> / <code>bullets</code> / <code>table</code> …',
  };

  const state = {
    content: "",
    filename: "deck.md",
    theme: "thesis",
    styles: [],
    mode: "md",
    deck: null,
    themes: [],
    files: [],
    active: 0,
    busy: false,
    llmConfigured: false,
    undoContent: null,
  };

  const $ = (id) => document.getElementById(id);
  const editor = $("editor");
  const slidesEl = $("slides");
  const statusEl = $("status");
  const emptyEl = $("emptyState");

  const KATEX = () => (window.katex ? window.katex : null);

  /* ------------------------------------------------------------- utils */
  const esc = (s) =>
    String(s == null ? "" : s)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");

  const px = (n) => `${Math.round(n * 100) / 100}px`;

  function mathHTML(tex, display) {
    const k = KATEX();
    if (k) {
      try {
        return k.renderToString(tex, { displayMode: !!display, throwOnError: false, strict: false });
      } catch (e) {
        /* fall through */
      }
    }
    return `<span class="math-fallback">${esc(tex)}</span>`;
  }

  function inlineHTML(inlines, size) {
    if (!inlines) return "";
    let out = "";
    for (const seg of inlines) {
      if (seg.type === "text") {
        let t = esc(seg.text || "").replace(/\n/g, "<br/>");
        if (seg.code) t = `<code class="inline-code" style="font-family:var(--mono);font-size:0.92em;color:var(--sf-accent)">${t}</code>`;
        if (seg.bold) t = `<strong>${t}</strong>`;
        if (seg.italic) t = `<em>${t}</em>`;
        /* chapter breadcrumb in front of a page title: quieter than the title */
        if (seg.muted) t = `<span style="color:var(--sf-muted);font-weight:400">${t}</span>`;
        if (seg.link) t = `<a href="${esc(seg.link)}" target="_blank" rel="noreferrer">${t}</a>`;
        out += t;
      } else if (seg.type === "math") {
        out += mathHTML(seg.tex || "", seg.display);
      }
    }
    return out;
  }

  const plain = (inlines) =>
    (inlines || [])
      .map((s) => (s.type === "text" ? s.text : s.type === "math" ? s.tex : ""))
      .join("");

  /* ------------------------------------------------------- theme helpers */
  function themeVars(theme) {
    const c = theme.colors || {};
    const grad = c.cover_grad || [c.bg, c.bg_alt];
    return [
      `--sf-bg:${c.bg}`,
      `--sf-bg-alt:${c.bg_alt}`,
      `--sf-title:${c.title}`,
      `--sf-text:${c.text}`,
      `--sf-muted:${c.muted}`,
      `--sf-accent:${c.accent}`,
      `--sf-accent2:${c.accent2}`,
      `--sf-border:${c.border}`,
      `--sf-code-bg:${c.code_bg}`,
      `--sf-code-text:${c.code_text}`,
      `--sf-rule:${c.table_rule || c.table_border}`,
      `--sf-thead-bg:${c.table_header_bg}`,
      `--sf-thead-text:${c.table_header_text}`,
      `--sf-math:${c.math}`,
      `--sf-grad-a:${grad[0]}`,
      `--sf-grad-b:${grad[1] || grad[0]}`,
      `--sf-font:${(theme.preview && theme.preview.font) || "Segoe UI, sans-serif"}`,
    ].join(";");
  }

  const sz = (theme, key, fallback) => ((theme.sizes && theme.sizes[key]) || fallback) * (4 / 3);
  const bgap = (theme) => (theme.body_gap != null ? theme.body_gap : 0.32) * IN;

  /* ------------------------------------------------------ slide builders */
  function kickerText(slide, theme) {
    if (theme.kicker === false) return "";
    let text = (slide.kicker || "").trim();
    if (!text && theme.kicker_from_section) text = (slide.section || "").trim();
    if (!text) return "";
    return /^[\x00-\x7f]*$/.test(text) ? text.toUpperCase() : text;
  }

  function titleBlock(slide, theme, opts = {}) {
    const inlines = slide.title || [];
    const size = opts.size || sz(theme, "title", 30);
    const titleTop = (theme.title_top != null ? theme.title_top : 0.62) * IN;
    let html = "";
    let top = titleTop;
    const kick = kickerText(slide, theme);
    if (kick) {
      const kSize = sz(theme, "kicker", 10.5);
      html += `<div class="s-kicker" style="left:${px(MX)};top:${px(top)};width:${px(CW)};font-size:${px(
        kSize
      )};height:${px(Math.max(32.6, kSize * 2.6))};line-height:${px(Math.max(32.6, kSize * 2.6))}">${esc(kick)}</div>`;
      top += Math.max(0.34 * IN, kSize * 2.6);
    }
    // no heading at all: the preamble of a note (split pages keep their title)
    if (!inlines.length) return { html, bottom: kick ? top : 0 };
    html += `<div class="s-title" style="left:${px(MX)};top:${px(top)};width:${px(CW)};font-size:${px(size)}">${inlineHTML(
      inlines,
      size
    )}</div>`;
    const textBottom = top + size * 1.17;
    const barH = 5.5;
    const barY = textBottom + 11;
    const barYLong = textBottom + 0.30 * IN;
    const ruleSpec = opts.underline === false ? false : theme.title_rule;
    let bar = "";
    let bottom = textBottom;
    if (ruleSpec) {
      const name = ruleSpec === true ? "stub" : String(ruleSpec).toLowerCase();
      const long = name === "half" || name === "full" || name === "line" || name === "wide" || name === "half-width";
      let bw = 69;
      let bh = barH;
      if (long) {
        const rw = theme.title_rule_width != null ? theme.title_rule_width : 0.42;
        bw = name === "full" || name === "line" || name === "wide" ? CW : rw <= 1 ? CW * rw : rw * IN;
        bh = (theme.title_rule_thickness != null ? theme.title_rule_thickness : 0.05) * IN;
      }
      const ruleTop = long ? barYLong : barY;
      const ruleColor = (theme.colors && theme.colors.title_rule) || (theme.colors && theme.colors.accent);
      bar = `<div class="s-accent-bar" style="left:${px(MX)};top:${px(ruleTop)};width:${px(
        bw
      )};height:${px(bh)};background:${ruleColor}"></div>`;
      bottom = ruleTop + bh;
    }
    return { html: html + bar, bottom };
  }

  function footerBlock(slide, theme, index, total) {
    if (slide.layout === "cover" || slide.layout === "end") return "";
    const label = (state.deck && state.deck.meta && (state.deck.meta.footer || state.deck.meta.author)) || "";
    const y = H - 0.62 * IN;
    return (
      `<div class="s-footer" style="left:${px(MX)};top:${px(y)};width:${px(CW - 90)}">${esc(label)}</div>` +
      `<div class="s-footer" style="right:${px(MX)};top:${px(y)};text-align:right;font-variant-numeric:tabular-nums">${String(
        index
      ).padStart(2, "0")}</div>`
    );
  }

  // monospace advance, in em: every ASCII glyph is the same width (0.6 em covers
  // Courier / Liberation / DejaVu, the faces a browser falls back to), CJK is full
  // width. Sizing by line count alone let long comment lines run past the panel.
  function codeLineEm(text) {
    let w = 0;
    for (const ch of text) w += ch.codePointAt(0) >= 0x2e80 ? 1 : 0.6;
    return w;
  }

  function codeBlockHTML(block, theme, maxHeight) {
    const src = block.code || "";
    const longest = Math.max(10, ...src.split("\n").map(codeLineEm));
    const avail = CW - 48 - 18; // panel padding + the gutter the pptx keeps
    // 10.7px ≈ 8pt, the same floor the builder uses; below that code is unreadable
    const size = Math.max(10.7, Math.min(sz(theme, "code", 12.5) * 1.55, 26, avail / longest));
    const lang = (block.lang || "").toLowerCase();
    let body = esc(src);
    if (window.hljs && lang && lang !== "text") {
      try {
        const res = window.hljs.highlight(src, { language: lang, ignoreIllegals: true });
        body = res.value;
      } catch (e) {
        /* keep escaped source */
      }
    }
    const lines = src.split("\n").length;
    const natural = lines * size * 1.45 + 40;
    const height = maxHeight ? Math.min(maxHeight, natural) : natural;
    return `<div class="s-code" style="height:${px(height)};--sf-code-size:${px(size)}">
      <pre><code class="hljs">${body}</code></pre>
    </div>`;
  }

  const NUMERIC_CELL =
    /^[-+±]?\s*\d[\d,　 ]*(?:\.\d+)?\s*(?:%|‰)?\s*(?:M|K|B|k|ms|s|GB|MB|TB|×|x|pt|px|nm|℃)?$/i;

  function numericColumns(block) {
    const out = new Set();
    const rows = block.rows || [];
    const ncols = Math.max((block.header || []).length, ...rows.map((r) => r.length), 0);
    for (let c = 0; c < ncols; c++) {
      const vals = rows.map((r) => plain(r[c] || [])).filter((v) => v.trim());
      if (vals.length < 2) continue;
      const hits = vals.filter((v) => NUMERIC_CELL.test(v.trim())).length;
      if (hits >= Math.max(2, Math.floor(vals.length * 0.7))) out.add(c);
    }
    return out;
  }

  function tableBlockHTML(block, theme) {
    const booktabs = theme && theme.table_style === "booktabs";
    const numeric = booktabs ? numericColumns(block) : new Set();
    const cellClass = (i) => (numeric.has(i) ? ' class="num"' : "");
    const head = (block.header || [])
      .map((c, i) => `<th${cellClass(i)}>${inlineHTML(c)}</th>`)
      .join("");
    const rows = (block.rows || [])
      .map((r) => `<tr>${r.map((c, i) => `<td${cellClass(i)}>${inlineHTML(c)}</td>`).join("")}</tr>`)
      .join("");
    const size = Math.min(sz(theme, "body", 19) * 0.86, 20.5);
    const cap = block.caption
      ? `<div class="s-caption s-table-caption">${esc(block.caption)}</div>`
      : "";
    return `<div class="s-table-block">${cap}<table class="s-table${booktabs ? " booktabs" : ""}" style="--sf-table-size:${px(
      size
    )}">${head ? `<thead><tr>${head}</tr></thead>` : ""}<tbody>${rows}</tbody></table></div>`;
  }

  function imageBlockHTML(block, theme) {
    const src = block.src || "";
    const cap = block.caption ? `<div class="s-caption">${esc(block.caption)}</div>` : "";
    if (!src) {
      return `<div class="s-img" style="flex:1;min-height:120px;background:var(--sf-bg-alt);border:1px dashed var(--sf-border)">
        <span style="color:var(--sf-muted);font-size:13px">图片缺失${block.placeholder ? "：" + esc(block.placeholder) : ""}</span></div>`;
    }
    const framed = theme && theme.image_border;
    const frame = framed
      ? "border:1px solid var(--sf-border);border-radius:2px"
      : "border-radius:8px";
    return `<div style="display:flex;flex-direction:column;align-items:center;max-height:100%">
      <img src="${esc(src)}" alt="${esc(block.alt || "")}" style="max-width:100%;max-height:${px(320)};object-fit:contain;${frame}"/>
      ${cap}</div>`;
  }

  function mathBlockHTML(block) {
    const cap = block.caption ? `<div class="s-caption">${esc(block.caption)}</div>` : "";
    const num = block.eq_no ? `<span class="s-eq-no">(${block.eq_no})</span>` : "";
    return `<div class="s-math" style="flex:1;min-height:60px;font-size:${px(
      31
    )};padding-right:${num ? px(42) : 0}">${mathHTML(block.tex || "", true)}${num}${cap}</div>`;
  }

  function flowBlock(slide, theme, opts = {}) {
    const body = slide.blocks || [];
    const size = (opts.size || sz(theme, "body", 19)) * (opts.scale || 1);
    const parts = [];
    for (const b of body) {
      switch (b.type) {
        case "paragraph":
          parts.push(
            `<div class="s-p" style="font-size:${px(size)};line-height:1.5;color:var(--sf-text)">${inlineHTML(
              b.inlines,
              size
            )}</div>`
          );
          break;
        case "subhead":
          parts.push(
            `<div class="s-subhead" style="font-size:${px(size * 0.94)}">${inlineHTML(b.inlines, size)}</div>`
          );
          break;
        case "bullets": {
          const cls = b.ordered ? "s-bullets ordered" : "s-bullets";
          const items = (b.items || [])
            .map(
              (it) =>
                `<li class="level-${it.level || 0}" style="font-size:${px(size * (it.level ? 0.94 : 1))}">${inlineHTML(
                  it.inlines,
                  size
                )}</li>`
            )
            .join("");
          parts.push(`<ul class="${cls}" style="line-height:1.45;color:var(--sf-text)">${items}</ul>`);
          break;
        }
        case "code":
          parts.push(codeBlockHTML(b, theme));
          break;
        case "table":
          parts.push(tableBlockHTML(b, theme));
          break;
        case "quote":
          parts.push(
            `<div class="s-quote" style="font-size:${px(size * 1.2)}">${inlineHTML(
              b.inlines,
              size
            )}<cite>${b.cite ? "— " + esc(b.cite) : ""}</cite></div>`
          );
          break;
        case "image":
          parts.push(imageBlockHTML(b));
          break;
        case "math":
          parts.push(mathBlockHTML(b));
          break;
        case "divider":
          parts.push(`<div style="height:1px;background:var(--sf-border);width:34%"></div>`);
          break;
        default:
          break;
      }
    }
    return parts.join("");
  }

  function renderSlide(slide, theme, index, total) {
    const vars = themeVars(theme);
    const isCover = slide.layout === "cover";
    const isEnd = slide.layout === "end";
    const isSection = slide.layout === "section";
    const rootCls = `s${isCover || isEnd ? " s-cover" : ""}`;
    let inner = "";

    if (isCover) {
      const decor = theme.decor !== false;
      const kick = kickerText(slide, theme);
      if (decor) {
        inner += `<div class="s-deco-ring" style="left:${px(876)};top:${px(-144)};width:${px(614)};height:${px(
          614
        )}"></div>`;
        inner += `<div class="s-deco-dot" style="left:${px(1030)};top:${px(96)};width:${px(250)};height:${px(250)}"></div>`;
      }
      const titleSize = sz(theme, "cover_title", 48);
      const sub = slide.subtitle || [];
      inner += `<div style="position:absolute;left:${px(MX)};top:${px(150)};width:${px(CW * 0.86)};height:${px(
        720 - 150 - 150
      )};display:flex;flex-direction:column;justify-content:center">
        ${
          kick
            ? `<div class="s-kicker" style="position:static;font-size:${px(
                sz(theme, "kicker", 10.5)
              )};margin-bottom:${px(18)}">${esc(kick)}</div>`
            : ""
        }
        ${decor ? `<div class="s-accent-bar" style="position:relative;width:${px(59)};height:${px(6.5)};margin-bottom:${px(34)}"></div>` : ""}
        <div class="s-title" style="position:static;font-size:${px(titleSize)};line-height:1.14">${inlineHTML(
        slide.title,
        titleSize
      )}</div>
        ${
          sub.length
            ? `<div style="margin-top:${px(18)};font-size:${px(sz(theme, "cover_subtitle", 19))};color:var(--sf-text);opacity:0.92">${inlineHTML(
                sub
              )}</div>`
            : ""
        }
      </div>`;
      const meta = [slide.author || (state.deck && state.deck.meta.author), slide.date || (state.deck && state.deck.meta.date)]
        .filter(Boolean)
        .join("   ·   ");
      if (meta) {
        inner += `<div class="s-footer" style="left:${px(MX)};top:${px(H - 105)};font-size:13px">${esc(meta)}</div>`;
        inner += decor
          ? `<div class="s-accent-bar" style="left:${px(MX)};top:${px(H - 118)};width:${px(105)};height:${px(3.4)};opacity:.6"></div>`
          : `<div style="position:absolute;left:${px(MX)};top:${px(H - 118)};width:${px(CW)};height:1px;background:var(--sf-border)"></div>`;
      }
    } else if (isEnd) {
      inner += `<div style="position:absolute;left:0;top:0;width:${px(W)};height:${px(
        H
      )};display:flex;flex-direction:column;align-items:center;justify-content:center;gap:${px(22)}">
        <div class="s-title" style="position:static;font-size:${px(sz(theme, "cover_title", 48) * 0.86)};text-align:center">${inlineHTML(
        slide.title,
        sz(theme, "cover_title", 48)
      )}</div>
        ${theme.decor !== false ? `<div class="s-accent-bar" style="position:relative;width:${px(86)};height:${px(6)}"></div>` : ""}
        <div style="font-size:${px(sz(theme, "body", 19))};color:var(--sf-text);text-align:center;max-width:${px(
        CW * 0.7
      )}">${flowBlock(slide, theme)}</div>
      </div>`;
    } else if (isSection) {
      if (theme.decor === false) {
        const top = H / 2 - 1.15 * IN;
        inner += `<div class="s-kicker" style="left:${px(MX)};top:${px(top - 50)};font-size:${px(
          sz(theme, "kicker", 10.5)
        )}">${String(index).padStart(2, "0")}</div>`;
        inner += `<div class="s-title" style="left:${px(MX)};top:${px(top)};width:${px(CW * 0.82)};font-size:${px(
          sz(theme, "section_title", 36)
        )};line-height:1.12">${inlineHTML(slide.title, sz(theme, "section_title", 36))}</div>`;
        inner += `<div class="s-accent-bar" style="left:${px(MX)};top:${px(top + 88)};width:${px(154)};height:${px(
          2.7
        )};border-radius:0"></div>`;
        if (slide.subtitle && slide.subtitle.length) {
          inner += `<div style="position:absolute;left:${px(MX)};top:${px(top + 108)};width:${px(
            CW * 0.7
          )};font-size:${px(sz(theme, "body", 19))};color:var(--sf-text)">${inlineHTML(slide.subtitle)}</div>`;
        }
      } else {
        inner += `<div class="s-section-num" style="right:${px(MX - 20)};top:${px(30)};font-size:${px(224)}">${String(
          index
        ).padStart(2, "0")}</div>`;
        const top = H / 2 - 1.3 * IN;
        inner += `<div class="s-accent-bar" style="left:${px(MX)};top:${px(top + 9)};width:${px(13)};height:${px(
          144
        )};border-radius:3px"></div>`;
        inner += `<div class="s-title" style="left:${px(MX + 53)};top:${px(top)};width:${px(CW - 220)};font-size:${px(
          sz(theme, "section_title", 36)
        )};line-height:1.12">${inlineHTML(slide.title, sz(theme, "section_title", 36))}</div>`;
        if (slide.subtitle && slide.subtitle.length) {
          inner += `<div style="position:absolute;left:${px(MX + 55)};top:${px(top + 92)};width:${px(
            CW - 240
          )};font-size:${px(sz(theme, "body", 19))};color:var(--sf-text)">${inlineHTML(slide.subtitle)}</div>`;
        }
      }
    } else if (slide.layout === "columns") {
      const t = titleBlock(slide, theme);
      inner += t.html;
      const blocks = slide.blocks || [];
      const left = [];
      const right = [];
      let target = left;
      for (const b of blocks) {
        if (b.type === "column-break") {
          if (left.length) target = right;
          continue;
        }
        target.push(b);
      }
      const y = bodyTop(t, theme);
      const h = H - y - 0.85 * IN;
      inner += `<div style="position:absolute;left:${px(MX)};top:${px(y)};width:${px(CW)};height:${px(
        h
      )};display:grid;grid-template-columns:1fr 1px 1fr;gap:${px(26)}">
        <div class="s-body" style="position:static;gap:${px(14)}">${flowBlock({ blocks: left }, theme)}</div>
        <div class="s-col-divider"></div>
        <div class="s-body" style="position:static;gap:${px(14)}">${flowBlock({ blocks: right }, theme)}</div>
      </div>`;
    } else if (slide.layout === "image-right") {
      const t = titleBlock(slide, theme);
      inner += t.html;
      const y = bodyTop(t, theme);
      const h = H - y - 0.85 * IN;
      const imgs = (slide.blocks || []).filter((b) => b.type === "image");
      const rest = (slide.blocks || []).filter((b) => b.type !== "image");
      // figures wider than ~3.2:1 read better full bleed, with the text under them
      // (the pptx renderer does the same, see builder._layout_image_right)
      inner += `<div class="s-imgright" style="position:absolute;left:${px(MX)};top:${px(y)};width:${px(
        CW
      )};height:${px(h)};display:grid;grid-template-columns:46% 54%;gap:${px(36)}">
        <div class="s-body" style="position:static;gap:${px(14)}">${flowBlock({ blocks: rest }, theme)}</div>
        <div class="s-body s-imgright-figure" style="position:static">${imgs
          .map((b) => imageBlockHTML(b, theme))
          .join("")}</div>
      </div>`;
    } else if (slide.layout === "image") {
      const t = titleBlock(slide, theme);
      inner += t.html;
      const y = bodyTop(t, theme);
      const h = H - y - 0.8 * IN;
      const imgs = (slide.blocks || []).filter((b) => b.type === "image");
      inner += `<div style="position:absolute;left:${px(MX)};top:${px(y)};width:${px(CW)};height:${px(
        h
      )};display:flex;flex-direction:column;align-items:center;justify-content:center">${imgs
        .map((b) => imageBlockHTML(b, theme))
        .join("")}</div>`;
    } else {
      const t = titleBlock(slide, theme);
      inner += t.html;
      const y = bodyTop(t, theme);
      const h = H - y - 0.85 * IN;
      const blocks = slide.blocks || [];
      const scale = blocks.length > 4 ? 0.92 : 1;
      const anchorTop = t.bottom > 0 ? "" : "justify-content:flex-start;";
      inner += `<div class="s-body" data-fit style="left:${px(MX)};top:${px(y)};width:${px(CW)};height:${px(
        h
      )};gap:${px(18)};transform-origin:top left;${anchorTop}">${flowBlock(slide, theme, { scale })}</div>`;
    }

    inner += footerBlock(slide, theme, index, total);
    return `<div class="${rootCls}" style="${vars}">${inner}</div>`;
  }

  /* ------------------------------------------------------- DOM rendering */
  function annotateDeck(deck, theme) {
    // keep the raw text so switching themes never double-numbers a caption
    let fig = 0;
    let tbl = 0;
    let eq = 0;
    const labels = theme.caption_labels || {};
    for (const slide of deck.slides || []) {
      for (const b of slide.blocks || []) {
        if (!b._raw) b._raw = { caption: b.caption || "", alt: b.alt || "" };
        const raw = (b._raw.caption || (theme.caption_from_alt ? b._raw.alt : "") || "").trim();
        const numbered = theme.number_captions && raw;
        const prefix = (kind, n) => {
          const label = labels[kind] || (kind === "table" ? "表" : "图");
          return new RegExp("^" + label + "\\s*\\d+").test(raw) ? raw : `${label} ${n}\u3000${raw}`;
        };
        if (b.type === "image") {
          b.caption = numbered ? prefix("figure", ++fig) : raw;
        } else if (b.type === "table") {
          b.caption = numbered ? prefix("table", ++tbl) : raw;
        } else if (b.type === "math") {
          b.caption = raw;
          b.eq_no = theme.equation_numbers ? ++eq : null;
        }
      }
    }
  }

  function renderDeck(deck, theme) {
    annotateDeck(deck, theme);
    state.deck = deck;
    state.themeObj = theme;
    const total = deck.slides.length;
    $("slideCount").textContent = total;
    $("activeThemeLabel").textContent = `${theme.label || theme.name} · ${total} 页`;
    emptyEl.style.display = total ? "none" : "grid";

    slidesEl.innerHTML = deck.slides
      .map(
        (slide, i) => `<div class="slide-card" data-index="${i}">
          <div class="slide-outer"><div class="slide-scale">${renderSlide(slide, theme, i + 1, total)}</div>
          <span class="slide-label">${i + 1} / ${total}</span></div>
        </div>`
      )
      .join("");

    rescaleAll();
    widenImageSlides();
    requestAnimationFrame(() => {
      document.querySelectorAll("[data-fit]").forEach(fitBody);
    });

    const warns = deck.warnings || [];
    const warnEl = $("warnings");
    if (warns.length) {
      warnEl.hidden = false;
      warnEl.innerHTML = warns.map((w) => `<div>· ${esc(w)}</div>`).join("");
    } else {
      warnEl.hidden = true;
    }
  }

  function fitBody(el) {
    el.style.transform = "";
    const max = el.clientHeight;
    const natural = el.scrollHeight;
    if (natural > max + 1 && natural > 0) {
      const k = Math.max(0.62, max / natural);
      el.style.transform = `scale(${k})`;
      el.style.width = `${100 / k}%`;
    }
  }

  function rescaleAll() {
    document.querySelectorAll(".slide-outer").forEach((outer) => {
      const inner = outer.querySelector(".slide-scale");
      if (!inner) return;
      const k = outer.clientWidth / W;
      inner.style.transform = `scale(${k})`;
    });
  }

  /* ------------------------------------------------------------- network */
  let previewTimer = null;

  function setStatus(text, kind) {
    statusEl.textContent = text;
    statusEl.className = "status" + (kind ? " " + kind : "");
  }

  function schedulePreview(delay = 420) {
    clearTimeout(previewTimer);
    previewTimer = setTimeout(preview, delay);
  }

  async function preview() {
    const content = editor.value;
    state.content = content;
    if (!content.trim()) {
      state.deck = null;
      slidesEl.innerHTML = "";
      emptyEl.style.display = "grid";
      $("slideCount").textContent = "0";
      setStatus("就绪");
      return;
    }
    setStatus("解析中…");
    try {
      const res = await fetch("/api/preview", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ content, filename: state.filename, theme: state.theme }),
      });
      if (!res.ok) {
        const data = await res.json().catch(() => ({}));
        throw new Error(data.detail || `HTTP ${res.status}`);
      }
      const data = await res.json();
      state.themes = data.themes || state.themes;
      state.styles = data.styles || state.styles;
      paintStyleSwitch();
      paintThemePicker();
      renderDeck(data.deck, data.theme);
      const n = data.deck.slides.length;
      setStatus(`已解析 ${n} 页 · ${content.length} 字符`, "ok");
    } catch (err) {
      setStatus(`解析失败：${err.message}`, "error");
    }
  }

  async function exportPptx() {
    if (state.busy) return;
    if (!editor.value.trim()) {
      toast("先在左边写点内容吧", true);
      return;
    }
    // opt-in only: the box is off by default and nothing leaves the machine
    // unless the user ticks it
    if ($("condenseOpt").checked && !(await autoCondense())) return;
    const content = editor.value;
    state.busy = true;
    const btn = $("exportBtn");
    btn.disabled = true;
    $("exportLabel").textContent = "生成中…";
    try {
      const form = new FormData();
      form.append("content", content);
      form.append("filename", state.filename || "deck.md");
      form.append("theme", state.theme);
      for (const f of state.files) form.append("files", f, f.webkitRelativePath || f.name);

      const res = await fetch("/api/convert", { method: "POST", body: form });
      if (!res.ok) {
        const data = await res.json().catch(() => ({}));
        throw new Error(data.detail || `HTTP ${res.status}`);
      }
      const blob = await res.blob();
      const name = (state.filename || "deck.md").replace(/\.(md|markdown|txt|tex|latex|ltx|json|ya?ml|docx)$/i, "") + ".pptx";
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = name;
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 4000);
      const count = res.headers.get("X-Slide-Count");
      const rawWarn = res.headers.get("X-Warnings") || "";
      const warns = rawWarn
        ? decodeURIComponent(rawWarn).split(" | ").filter(Boolean)
        : [];
      const tail = warns.length ? ` · 提示：${warns[0]}` : "";
      toast(`已生成 ${name}${count ? `（${count} 页）` : ""}${tail}`, warns.length > 0);
    } catch (err) {
      toast(`生成失败：${err.message}`, true);
    } finally {
      state.busy = false;
      btn.disabled = false;
      $("exportLabel").textContent = "生成 PPTX";
    }
  }

  async function loadSample() {
    try {
      const qs = state.mode === "tex" ? "?format=tex" : "";
      const res = await fetch(`/api/sample${qs}`);
      const data = await res.json();
      editor.value = data.content;
      state.filename = state.mode === "tex" ? "demo.tex" : "demo.md";
      state.files = [];
      updateDocMeta();
      preview();
    } catch (e) {
      toast("示例加载失败", true);
    }
  }

  /* ---------------------------------------------------------------- UI */
  function paintStyleSwitch() {
    const box = $("styleSwitch");
    if (!box) return;
    if (!state.styles.length) {
      box.innerHTML = "";
      return;
    }
    box.innerHTML = state.styles
      .map((st) => {
        const active = st.theme === state.theme;
        return `<button class="style-card${active ? " active" : ""}" data-theme="${
          st.theme
        }" title="${esc(st.description || "")}">
          <span class="style-thumb" style="background:${st.bg};border-color:${
          st.dark ? "rgba(255,255,255,.25)" : "rgba(0,0,0,.14)"
        }">
            <b style="background:${st.title}"></b>
            <i style="background:${st.accent}"></i>
          </span>
          <span><strong>${esc(st.label)}</strong><em>${esc(st.hint || "")}</em></span>
        </button>`;
      })
      .join("");
    box.querySelectorAll(".style-card").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.theme = btn.dataset.theme;
        paintStyleSwitch();
        paintThemePicker();
        preview();
      });
    });
  }

  function paintThemePicker() {
    const box = $("themePicker");
    if (!box || !state.themes.length) return;
    const presetThemes = new Set(state.styles.map((s) => s.theme));
    const rest = state.themes.filter((t) => !presetThemes.has(t.name));
    box.innerHTML =
      (rest.length ? '<span class="picker-label">更多</span>' : "") +
      rest
        .map(
          (t) => `<button class="theme-pill${t.name === state.theme ? " active" : ""}" data-theme="${
            t.name
          }" title="${esc(t.description || "")}">
          <span class="swatch" style="background:${t.bg};border-color:${t.accent}"></span>${esc(
            (t.label || t.name).split(" ")[0]
          )}</button>`
        )
        .join("");
    box.querySelectorAll(".theme-pill").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.theme = btn.dataset.theme;
        paintStyleSwitch();
        paintThemePicker();
        preview();
      });
    });
  }

  function paintMode() {
    document.querySelectorAll(".tab").forEach((t) => t.classList.toggle("active", t.dataset.mode === state.mode));
    editor.placeholder = MODE_PLACEHOLDERS[state.mode] || MODE_PLACEHOLDERS.md;
    const hint = $("editorHint");
    if (hint) hint.innerHTML = MODE_HINTS[state.mode] || MODE_HINTS.md;
  }

  // A cropped toolbar / table row screenshot is unreadable in a half-width column:
  // once the bitmap has loaded, stack it above the text like the pptx does.
  function widenImageSlides() {
    document.querySelectorAll(".s-imgright").forEach((grid) => {
      const figure = grid.querySelector(".s-imgright-figure");
      const img = figure && figure.querySelector("img");
      if (!img) return;
      const apply = () => {
        if (!img.naturalWidth || !img.naturalHeight) return;
        if (img.naturalWidth / img.naturalHeight <= 3.2) return;
        grid.style.gridTemplateColumns = "1fr";
        grid.style.gridTemplateRows = "minmax(0, 1fr) auto";
        figure.style.order = "-1";
      };
      if (img.complete) apply();
      else img.addEventListener("load", apply, { once: true });
    });
  }

  function updateDocMeta() {
    $("docMeta").textContent = `${state.filename} · ${editor.value.length} 字符`;
  }

  function toast(msg, isError) {
    const el = $("toast");
    el.textContent = msg;
    el.className = "toast" + (isError ? " error" : "");
    el.hidden = false;
    clearTimeout(el._t);
    el._t = setTimeout(() => (el.hidden = true), 2800);
  }

  /* ------------------------------------------------------------ condense */
  const LLM_STORE = "slideforge.llm";
  const CONDENSE_OPT = "slideforge.condense";

  function llmSettings() {
    try {
      return JSON.parse(localStorage.getItem(LLM_STORE) || "{}") || {};
    } catch (e) {
      return {};
    }
  }

  function saveLlmSettings(obj) {
    try {
      localStorage.setItem(LLM_STORE, JSON.stringify(obj));
    } catch (e) {
      /* private mode: the key simply lives in memory for this tab */
    }
  }

  function openLlmModal() {
    if (state.mode !== "md") {
      toast("压缩长文只支持 Markdown 稿", true);
      return;
    }
    if (!editor.value.trim()) {
      toast("先写点内容吧", true);
      return;
    }
    const s = llmSettings();
    $("llmKey").value = s.key || "";
    $("llmBase").value = s.base || "";
    $("llmModel").value = s.model || "";
    $("llmChars").value = s.chars || 120;
    $("llmError").textContent = "";
    $("llmModal").hidden = false;
    setTimeout(() => $("llmKey").focus(), 30);
  }

  function closeLlmModal() {
    $("llmModal").hidden = true;
  }

  async function runCondense() {
    const key = $("llmKey").value.trim();
    const base = $("llmBase").value.trim();
    const model = $("llmModel").value.trim();
    const chars = parseInt($("llmChars").value, 10) || 120;
    if (!key && !state.llmConfigured) {
      $("llmError").textContent = "请先填一个 API Key";
      return;
    }
    saveLlmSettings({ key, base, model, chars });

    const btn = $("llmRun");
    btn.disabled = true;
    btn.textContent = "精简中…";
    $("llmError").textContent = "";
    try {
      const res = await fetch("/api/condense", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          content: editor.value,
          max_chars: chars,
          api_key: key,
          base_url: base,
          model,
        }),
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok) throw new Error(data.detail || `HTTP ${res.status}`);
      if (!data.changed) {
        $("llmError").textContent =
          (data.warnings && data.warnings[0]) || `没有超过 ${chars} 字的段落，可以把字数调小再试`;
        return;
      }
      state.undoContent = editor.value;
      editor.value = data.content;
      $("undoCondense").hidden = false;
      closeLlmModal();
      preview();
      toast(`已概括 ${data.changed} 段，可撤销`);
    } catch (err) {
      $("llmError").textContent = err.message;
    } finally {
      btn.disabled = false;
      btn.textContent = "立即精简";
    }
  }

  /* The export-time condense is strictly opt-in: it runs only when the
     「精简长文」 box is ticked, using the settings saved from the modal. */
  async function autoCondense() {
    if (state.mode !== "md") {
      toast("精简只支持 Markdown 稿，已按原文生成", true);
      return true;
    }
    const s = llmSettings();
    if (!s.key && !state.llmConfigured) {
      toast("勾了「生成前精简」，先填一次 API Key", true);
      openLlmModal();
      return false;
    }
    state.busy = true;
    $("exportLabel").textContent = "精简中…";
    try {
      const res = await fetch("/api/condense", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          content: editor.value,
          max_chars: s.chars || 120,
          api_key: s.key || "",
          base_url: s.base || "",
          model: s.model || "",
        }),
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok) throw new Error(data.detail || `HTTP ${res.status}`);
      if (data.changed) {
        state.undoContent = editor.value;
        editor.value = data.content;
        $("undoCondense").hidden = false;
        preview();
        toast(`已概括 ${data.changed} 段，接着生成`);
      }
      return true;
    } catch (err) {
      // a failed condense must not block the export: fall back to the original
      toast(`精简失败，已按原文生成：${err.message}`, true);
      return true;
    } finally {
      state.busy = false;
      $("exportLabel").textContent = "生成 PPTX";
    }
  }

  /* ------------------------------------------------------------ lightbox */
  function openLightbox(index) {
    if (!state.deck) return;
    state.active = Math.max(0, Math.min(index, state.deck.slides.length - 1));
    const lb = $("lightbox");
    lb.hidden = false;
    paintLightbox();
  }

  function paintLightbox() {
    const slide = state.deck.slides[state.active];
    const stage = $("lbStage");
    const theme = state.themeObj || { colors: {}, sizes: {} };
    stage.innerHTML = `<div class="slide-scale" style="transform:scale(${stage.clientWidth / W})">${renderSlide(
      slide,
      theme,
      state.active + 1,
      state.deck.slides.length
    )}</div>`;
    $("lbCounter").textContent = `${state.active + 1} / ${state.deck.slides.length}`;
  }

  function closeLightbox() {
    $("lightbox").hidden = true;
    $("lbStage").innerHTML = "";
  }

  /* --------------------------------------------------------------- files */
  function readFile(file) {
    return new Promise((resolve, reject) => {
      const fr = new FileReader();
      fr.onload = () => resolve(String(fr.result));
      fr.onerror = reject;
      fr.readAsText(file);
    });
  }

  async function handleFiles(fileList) {
    const list = Array.from(fileList || []);
    if (!list.length) return;

    const word = list.find((f) => /\.docx$/i.test(f.name));
    const legacy = list.find((f) => /\.doc$/i.test(f.name));
    if (word || legacy) {
      if (!word) {
        toast("旧版 .doc 不支持，请在 Word 里「另存为 .docx」", true);
        return;
      }
      state.files = list.filter((f) => f !== word);
      setStatus("正在读取 Word…");
      try {
        const form = new FormData();
        form.append("file", word, word.name);
        const res = await fetch("/api/import", { method: "POST", body: form });
        if (!res.ok) {
          const data = await res.json().catch(() => ({}));
          throw new Error(data.detail || `HTTP ${res.status}`);
        }
        const data = await res.json();
        state.mode = "md";
        state.filename = data.filename || "deck.md";
        paintMode();
        editor.value = data.content || "";
        updateDocMeta();
        preview();
        const warns = data.warnings || [];
        toast(
          warns.length
            ? `已导入 Word，${warns.length} 条提示：${warns[0]}`
            : "已导入 Word，可以继续编辑或导出",
          warns.length > 0
        );
      } catch (err) {
        setStatus(`导入失败：${err.message}`, "error");
        toast(`导入失败：${err.message}`, true);
      }
      return;
    }

    state.files = list;
    const src = list.find((f) => /\.(md|markdown|txt|tex|latex|ltx|json|ya?ml)$/i.test(f.name));
    if (src) {
      state.filename = src.name;
      if (/\.(tex|latex|ltx)$/i.test(src.name)) state.mode = "tex";
      else if (/\.(json|ya?ml)$/i.test(src.name)) state.mode = "json";
      else state.mode = "md";
      paintMode();
      try {
        editor.value = await readFile(src);
      } catch (e) {
        toast("读取文件失败", true);
      }
    }
    updateDocMeta();
    preview();
    if (list.length > 1) toast(`已载入 ${list.length} 个文件（含素材）`);
  }

  /* ---------------------------------------------------------------- init */
  function bind() {
    editor.addEventListener("input", () => {
      // once the user edits, the condense snapshot is stale
      state.undoContent = null;
      $("undoCondense").hidden = true;
      updateDocMeta();
      schedulePreview();
    });

    // Tab inserts two spaces instead of moving focus
    editor.addEventListener("keydown", (e) => {
      if (e.key === "Tab") {
        e.preventDefault();
        const s = editor.selectionStart;
        const t = editor.selectionEnd;
        editor.value = editor.value.slice(0, s) + "  " + editor.value.slice(t);
        editor.selectionStart = editor.selectionEnd = s + 2;
        schedulePreview(200);
      }
      if ((e.metaKey || e.ctrlKey) && e.key === "Enter") {
        e.preventDefault();
        exportPptx();
      }
    });

    document.querySelectorAll(".tab").forEach((tab) => {
      tab.addEventListener("click", () => {
        state.mode = tab.dataset.mode;
        paintMode();
        state.filename = MODE_FILENAMES[state.mode] || "deck.md";
        updateDocMeta();
        preview();
      });
    });

    $("sampleBtn").addEventListener("click", loadSample);
    $("clearBtn").addEventListener("click", () => {
      editor.value = "";
      state.files = [];
      state.filename = MODE_FILENAMES[state.mode] || "deck.md";
      updateDocMeta();
      preview();
      editor.focus();
    });
    $("exportBtn").addEventListener("click", exportPptx);

    $("condenseBtn").addEventListener("click", openLlmModal);
    // the export-time switch: remembered per browser, off until the user says so
    const opt = $("condenseOpt");
    try {
      opt.checked = localStorage.getItem(CONDENSE_OPT) === "1";
    } catch (e) {
      opt.checked = false;
    }
    opt.addEventListener("change", () => {
      try {
        localStorage.setItem(CONDENSE_OPT, opt.checked ? "1" : "0");
      } catch (e) {
        /* private mode: applies to this tab only */
      }
      $("llmError").textContent =
        opt.checked && !llmSettings().key && !state.llmConfigured
          ? "开启后生成时会调用模型，先在下面填一个 API Key"
          : "";
    });
    $("llmCancel").addEventListener("click", closeLlmModal);
    $("llmRun").addEventListener("click", runCondense);
    $("llmModal").addEventListener("click", (e) => {
      if (e.target === $("llmModal")) closeLlmModal();
    });
    $("undoCondense").addEventListener("click", () => {
      if (state.undoContent == null) return;
      editor.value = state.undoContent;
      state.undoContent = null;
      $("undoCondense").hidden = true;
      preview();
      toast("已恢复压缩前的稿子");
    });

    const dz = $("dropzone");
    const fi = $("fileInput");
    $("pickBtn").addEventListener("click", () => fi.click());
    dz.addEventListener("click", (e) => {
      if (e.target.tagName !== "BUTTON") fi.click();
    });
    fi.addEventListener("change", () => handleFiles(fi.files));
    ["dragenter", "dragover"].forEach((ev) =>
      dz.addEventListener(ev, (e) => {
        e.preventDefault();
        dz.classList.add("dragging");
      })
    );
    ["dragleave", "drop"].forEach((ev) =>
      dz.addEventListener(ev, (e) => {
        e.preventDefault();
        dz.classList.remove("dragging");
      })
    );
    dz.addEventListener("drop", (e) => handleFiles(e.dataTransfer.files));
    window.addEventListener("dragover", (e) => e.preventDefault());
    window.addEventListener("drop", (e) => e.preventDefault());

    slidesEl.addEventListener("click", (e) => {
      const card = e.target.closest(".slide-card");
      if (card) openLightbox(Number(card.dataset.index));
    });

    $("lbClose").addEventListener("click", closeLightbox);
    $("lightbox").addEventListener("click", (e) => {
      if (e.target.id === "lightbox") closeLightbox();
    });
    $("lbPrev").addEventListener("click", () => {
      state.active = (state.active - 1 + state.deck.slides.length) % state.deck.slides.length;
      paintLightbox();
    });
    $("lbNext").addEventListener("click", () => {
      state.active = (state.active + 1) % state.deck.slides.length;
      paintLightbox();
    });
    document.addEventListener("keydown", (e) => {
      if ($("lightbox").hidden) return;
      if (e.key === "Escape") {
        if (!$("llmModal").hidden) {
          closeLlmModal();
          return;
        }
        closeLightbox();
      }
      if (e.key === "ArrowLeft") $("lbPrev").click();
      if (e.key === "ArrowRight") $("lbNext").click();
    });

    let resizeTimer = null;
    window.addEventListener("resize", () => {
      clearTimeout(resizeTimer);
      resizeTimer = setTimeout(() => {
        rescaleAll();
        if (!$("lightbox").hidden && state.deck) paintLightbox();
      }, 120);
    });
  }

  async function boot() {
    // deep link: /?mode=tex opens the workbench with a LaTeX sample
    const modeParam = (new URLSearchParams(location.search).get("mode") || "").toLowerCase();
    if (MODE_FILENAMES[modeParam]) {
      state.mode = modeParam;
      state.filename = MODE_FILENAMES[modeParam];
    }
    bind();
    paintMode();
    try {
      const res = await fetch("/api/themes");
      const data = await res.json();
      state.themes = data.themes || [];
      state.styles = data.styles || [];
      paintStyleSwitch();
      paintThemePicker();
    } catch (e) {
      /* offline: keep defaults */
    }
    try {
      const res = await fetch("/api/condense/config");
      const cfg = await res.json();
      state.llmConfigured = !!cfg.configured;
    } catch (e) {
      /* older server: the button still works with a key typed in the dialog */
    }
    await loadSample();
    updateDocMeta();
  }

  document.addEventListener("DOMContentLoaded", boot);
})();
