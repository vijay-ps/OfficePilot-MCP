(() => {
  const MEDIA_VIEWS = {
    demo: {
      src: "assets/demo.gif",
      alt: "Live side-by-side execution in LibreOffice Calc, Writer, and Impress controlled by OfficePilot MCP",
      caption:
        "Reads Calc formulas with SHA-256 verification, previews and fills Writer template slots, inserts a native Impress chart, and runs a visual layout audit."
    },
    ppt: {
      src: "assets/slide_showcase.png",
      alt: "Microsoft PowerPoint slides styled with an inbuilt theme and native editable chart",
      caption:
        "Built in Microsoft PowerPoint using inbuilt themes, slide master layouts, and native editable charts—no external AI-generated slide images."
    }
  };

  const CLIENT_META = {
    antigravity: { path: "~/.gemini/antigravity/mcp_config.json", format: "json", disabledField: true },
    "claude-desktop": { path: "%APPDATA%\\Claude\\claude_desktop_config.json", format: "json", disabledField: false },
    "claude-code": { path: "PowerShell / Terminal", format: "cli-claude", disabledField: false },
    cursor: { path: "~/.cursor/mcp.json", format: "json", disabledField: false },
    vscode: { path: ".vscode/mcp.json", format: "vscode-json", disabledField: false },
    codex: { path: "~/.codex/config.toml", format: "toml", disabledField: false }
  };

  let activeClient = "antigravity";
  let activeCategory = "All";
  let catalog = { version: "0.7.2", tools: [], prompts: [], resources: [] };

  function buildConfigText(client, allowedDirsRaw) {
    const allowedDirs = allowedDirsRaw.trim();
    const meta = CLIENT_META[client] || CLIENT_META.antigravity;

    if (meta.format === "cli-claude") {
      return allowedDirs
        ? `claude mcp add officepilot -e OFFICE_MCP_ALLOWED_DIRS="${allowedDirs}" -- uvx officepilot-mcp`
        : "claude mcp add officepilot -- uvx officepilot-mcp";
    }

    if (meta.format === "toml") {
      const envLine = allowedDirs
        ? `\n[mcp_servers.officepilot.env]\nOFFICE_MCP_ALLOWED_DIRS = ${JSON.stringify(allowedDirs)}`
        : "";
      return `[mcp_servers.officepilot]\ncommand = "uvx"\nargs = ["officepilot-mcp"]${envLine}`;
    }

    const entry = {
      command: "uvx",
      args: ["officepilot-mcp"]
    };
    if (meta.disabledField) {
      entry.disabled = false;
    }
    if (allowedDirs) {
      entry.env = { OFFICE_MCP_ALLOWED_DIRS: allowedDirs };
    }

    const rootKey = meta.format === "vscode-json" ? "servers" : "mcpServers";
    return JSON.stringify({ [rootKey]: { officepilot: entry } }, null, 2);
  }

  function renderConfig() {
    const allowedInput = document.getElementById("allowed-dirs-input");
    const pathEl = document.getElementById("config-path-label");
    const outEl = document.getElementById("config-output");
    const meta = CLIENT_META[activeClient] || CLIENT_META.antigravity;
    pathEl.textContent = meta.path;
    outEl.textContent = buildConfigText(activeClient, allowedInput ? allowedInput.value : "");
  }

  function flashCopied(btn, originalLabel) {
    btn.textContent = "Copied";
    btn.classList.add("copied");
    window.setTimeout(() => {
      btn.textContent = originalLabel;
      btn.classList.remove("copied");
    }, 1500);
  }

  function setupMediaTabs() {
    const img = document.getElementById("showcase-img");
    const cap = document.getElementById("showcase-caption");
    document.querySelectorAll(".media-tab").forEach((tab) => {
      tab.addEventListener("click", () => {
        const key = tab.getAttribute("data-media");
        const view = MEDIA_VIEWS[key];
        if (!view) return;
        document.querySelectorAll(".media-tab").forEach((t) => {
          const isMe = t === tab;
          t.classList.toggle("active", isMe);
          t.setAttribute("aria-selected", isMe ? "true" : "false");
        });
        img.src = view.src;
        img.alt = view.alt;
        cap.textContent = view.caption;
      });
    });
  }

  function setupConfigurator() {
    document.querySelectorAll(".client-tab").forEach((tab) => {
      tab.addEventListener("click", () => {
        activeClient = tab.getAttribute("data-client") || "antigravity";
        document.querySelectorAll(".client-tab").forEach((t) => {
          const isMe = t === tab;
          t.classList.toggle("active", isMe);
          t.setAttribute("aria-selected", isMe ? "true" : "false");
        });
        renderConfig();
      });
    });

    const allowedInput = document.getElementById("allowed-dirs-input");
    if (allowedInput) {
      allowedInput.addEventListener("input", renderConfig);
    }

    const copyBtn = document.getElementById("copy-config-btn");
    if (copyBtn) {
      copyBtn.addEventListener("click", async () => {
        const text = document.getElementById("config-output").textContent || "";
        await navigator.clipboard.writeText(text);
        flashCopied(copyBtn, "Copy Config");
      });
    }

    document.querySelectorAll("[data-copy]").forEach((btn) => {
      btn.addEventListener("click", async () => {
        const text = btn.getAttribute("data-copy") || "";
        await navigator.clipboard.writeText(text);
        flashCopied(btn, "Copy");
      });
    });

    renderConfig();
  }

  function renderTools() {
    const searchEl = document.getElementById("tool-search");
    const gridEl = document.getElementById("tools-grid");
    const countEl = document.getElementById("tools-count");
    const q = (searchEl ? searchEl.value : "").trim().toLowerCase();

    const filtered = catalog.tools.filter((tool) => {
      const catOk = activeCategory === "All" || tool.category === activeCategory;
      if (!catOk) return false;
      if (!q) return true;
      return (
        tool.name.toLowerCase().includes(q) ||
        tool.description.toLowerCase().includes(q) ||
        tool.category.toLowerCase().includes(q)
      );
    });

    countEl.textContent = `Showing ${filtered.length} of ${catalog.tools.length} tools`;
    gridEl.innerHTML = "";

    for (const tool of filtered) {
      const card = document.createElement("article");
      card.className = "tool-card";

      const top = document.createElement("div");
      top.className = "tool-top";

      const name = document.createElement("span");
      name.className = "tool-name";
      name.textContent = tool.name;
      top.appendChild(name);

      const badges = document.createElement("div");
      badges.className = "tool-badges";
      if (tool.readOnly) {
        const b = document.createElement("span");
        b.className = "badge badge-ro";
        b.textContent = "read-only";
        badges.appendChild(b);
      } else if (tool.destructive) {
        const b = document.createElement("span");
        b.className = "badge badge-destr";
        b.textContent = "destructive";
        badges.appendChild(b);
      }
      top.appendChild(badges);

      const cat = document.createElement("div");
      cat.className = "tool-cat";
      cat.textContent = tool.category;

      const desc = document.createElement("p");
      desc.className = "tool-desc";
      desc.textContent = tool.description;

      card.append(top, cat, desc);
      gridEl.appendChild(card);
    }
  }

  function setupCatalog(data) {
    catalog = data;
    const verBadge = document.getElementById("version-badge");
    if (verBadge && catalog.version) {
      verBadge.textContent = `v${catalog.version}`;
    }

    const categories = ["All", ...new Set(catalog.tools.map((t) => t.category))];
    const filtersEl = document.getElementById("category-filters");
    filtersEl.innerHTML = "";
    for (const cat of categories) {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = cat === activeCategory ? "filter-pill active" : "filter-pill";
      const count = cat === "All" ? catalog.tools.length : catalog.tools.filter((t) => t.category === cat).length;
      btn.textContent = `${cat} (${count})`;
      btn.addEventListener("click", () => {
        activeCategory = cat;
        filtersEl.querySelectorAll(".filter-pill").forEach((p) => p.classList.toggle("active", p === btn));
        renderTools();
      });
      filtersEl.appendChild(btn);
    }

    const searchEl = document.getElementById("tool-search");
    if (searchEl) {
      searchEl.addEventListener("input", renderTools);
    }

    const promptsEl = document.getElementById("prompts-list");
    promptsEl.innerHTML = "";
    for (const p of catalog.prompts || []) {
      const li = document.createElement("li");
      const strong = document.createElement("strong");
      strong.textContent = p.name;
      const span = document.createElement("span");
      span.textContent = p.description;
      li.append(strong, span);
      promptsEl.appendChild(li);
    }

    const resEl = document.getElementById("resources-list");
    resEl.innerHTML = "";
    for (const r of catalog.resources || []) {
      const li = document.createElement("li");
      const strong = document.createElement("strong");
      strong.textContent = r.uri;
      const span = document.createElement("span");
      span.textContent = r.description;
      li.append(strong, span);
      resEl.appendChild(li);
    }

    renderTools();
  }

  document.addEventListener("DOMContentLoaded", () => {
    setupMediaTabs();
    setupConfigurator();
    fetch("data/catalog.json")
      .then((res) => res.json())
      .then(setupCatalog)
      .catch(() => {
        const countEl = document.getElementById("tools-count");
        if (countEl) countEl.textContent = "Unable to load tool catalog.";
      });
  });
})();
