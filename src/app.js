(() => {
  const $ = (id) => document.getElementById(id);

  const tauri = window.__TAURI__;
  const invoke = tauri?.core?.invoke?.bind(tauri.core);
  const listen = tauri?.event?.listen?.bind(tauri.event);

  const state = {
    file: null,
    path: null,
    runtime: null,
    config: { pdfCommand: "", updateRepo: "", updateProxy: "" },
    converting: false,
    updating: false,
    updateStatus: null,
    logCount: 0,
  };

  const els = {
    dropzone: $("dropzone"),
    fileBanner: $("file-banner"),
    fileBadge: $("file-badge"),
    fileName: $("file-name"),
    fileDetail: $("file-detail"),
    removeBtn: $("remove-file-btn"),
    fileInput: $("file-input-hidden"),
    runtimeChips: $("runtime-chips"),
    settingsBtn: $("settings-btn"),
    optSize: $("opt-size"),
    optDpi: $("opt-dpi"),
    optSpaces: $("opt-spaces"),
    optPreviews: $("opt-previews"),
    optRender: $("opt-render"),
    optAuto: $("opt-auto"),
    optPreset: $("opt-preset"),
    latexPresetRow: $("latex-preset-row"),
    renderToggleNote: $("render-toggle-note"),
    actionSubtitle: $("action-subtitle"),
    outputName: $("output-name"),
    convertBtn: $("convert-btn"),
    convertBtnText: $("convert-btn-text"),
    progressBar: $("progress-bar"),
    progressLabel: $("progress-label"),
    resultCard: $("result-card"),
    log: $("log"),
    copyLogBtn: $("copy-log-btn"),
    clearLogBtn: $("clear-log-btn"),
    settingsModal: $("settings-modal"),
    cfgPdfCommand: $("cfg-pdf-command"),
    runtimeDetails: $("runtime-details"),
    closeSettingsBtn: $("close-settings-btn"),
    cancelSettingsBtn: $("cancel-settings-btn"),
    saveSettingsBtn: $("save-settings-btn"),
    cfgUpdateRepo: $("cfg-update-repo"),
    cfgUpdateProxy: $("cfg-update-proxy"),
    updateBtn: $("update-btn"),
    updateDot: $("update-dot"),
    updateModal: $("update-modal"),
    closeUpdateBtn: $("close-update-btn"),
    updCloseFootBtn: $("upd-close-foot-btn"),
    updCheckBtn: $("upd-check-btn"),
    updCurrentVersion: $("upd-current-version"),
    updRuntimeVersion: $("upd-runtime-version"),
    updRepoHint: $("upd-repo-hint"),
    updRuntimeCard: $("upd-runtime-card"),
    updRuntimeDesc: $("upd-runtime-desc"),
    updRuntimeBadge: $("upd-runtime-badge"),
    updRuntimeFiles: $("upd-runtime-files"),
    updApplyRuntimeBtn: $("upd-apply-runtime-btn"),
    updAppCard: $("upd-app-card"),
    updAppDesc: $("upd-app-desc"),
    updAppBadge: $("upd-app-badge"),
    updAppNotes: $("upd-app-notes"),
    updApplyAppBtn: $("upd-apply-app-btn"),
    updProgressBar: $("upd-progress-bar"),
    updProgressLabel: $("upd-progress-label"),
    updMessage: $("upd-message"),
    footerVersion: $("footer-version"),
  };

  const ALLOWED = new Set(["docx", "tex", "zip", "pdf"]);

  function nowTime() {
    const d = new Date();
    const pad = (n) => String(n).padStart(2, "0");
    return `${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
  }

  function formatBytes(bytes) {
    if (!bytes && bytes !== 0) return "";
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }

  function outputNameFor(name) {
    const idx = name.lastIndexOf(".");
    const stem = idx > 0 ? name.slice(0, idx) : name;
    return `${stem}_MathType.docx`;
  }

  function appendLog(payload) {
    const level = payload?.level || "info";
    const message = payload?.message ?? String(payload);
    if (els.log.querySelector(".log-empty")) {
      els.log.innerHTML = "";
    }
    const line = document.createElement("div");
    line.className = `log-line ${level}`;
    const time = document.createElement("span");
    time.className = "log-time";
    time.textContent = nowTime();
    const msg = document.createElement("span");
    msg.className = "log-msg";
    msg.textContent = message;
    line.append(time, msg);
    els.log.appendChild(line);
    state.logCount += 1;
    while (els.log.children.length > 500) {
      els.log.removeChild(els.log.firstChild);
    }
    els.log.scrollTop = els.log.scrollHeight;
  }

  function clearLog() {
    els.log.innerHTML = '<div class="log-empty">暂无日志，拖入文件后开始转换。</div>';
    state.logCount = 0;
  }

  function setProgress(percent, label) {
    const value = Math.max(0, Math.min(100, Number(percent) || 0));
    els.progressBar.style.width = `${value}%`;
    if (label) els.progressLabel.textContent = label;
  }

  function setRuntimeChips(runtime) {
    const chips = [];
    const add = (label, title, cls) => {
      chips.push(
        `<span class="chip ${cls || ""}" title="${escapeHtml(title || label)}"><span class="dot"></span>${escapeHtml(
          label
        )}</span>`
      );
    };
    if (runtime.pythonOk) {
      add("Python 就绪", runtime.python || "", "ok");
    } else {
      add("Python 缺失", `${runtime.python || "未找到"}\n${runtime.pythonNote || ""}`, "bad");
    }
    if (runtime.mathtypeRs) {
      add("mathtype-rs", `${runtime.mathtypeVersion}\n${runtime.mathtypeRs}`, "ok");
    } else {
      add("mathtype-rs 缺失", "未找到 mathtype-rs.exe", "bad");
    }
    if (runtime.pandoc) {
      add("Pandoc", runtime.pandoc, "ok");
    } else {
      add("Pandoc 未装", "LaTeX / Markdown 路线需要 Pandoc", "warn");
    }
    if (runtime.wordAvailable) {
      add("Word 检查", "Word COM / pywin32 / PyMuPDF 可用", "ok");
    } else {
      add("Word 检查", "Word 或 pywin32 不可用，将跳过渲染检查", "warn");
    }
    const hasPdf = Boolean((runtime.pdfCommand || "").trim()) || (runtime.pdfFrontends || []).length > 0;
    add(
      hasPdf ? "PDF 前端就绪" : "PDF 前端未配",
      hasPdf
        ? `${runtime.pdfCommand || ""}\n${(runtime.pdfFrontends || []).join(", ")}`
        : "PDF 输入需要在设置中配置前端命令",
      hasPdf ? "ok" : "warn"
    );
    els.runtimeChips.innerHTML = chips.join("");
    renderRuntimeDetails(runtime);
  }

  function renderRuntimeDetails(runtime) {
    if (!runtime) return;
    const rows = [
      ["Python", runtime.python ? `${runtime.python} · ${runtime.pythonNote}` : "未找到"],
      ["mathtype-rs", runtime.mathtypeRs ? `${runtime.mathtypeVersion} · ${runtime.mathtypeRs}` : "未找到"],
      ["转换脚本", runtime.scriptsDir || "未找到"],
      ["Pandoc", runtime.pandoc || "未找到"],
      ["Word 渲染", runtime.wordAvailable ? "可用" : "不可用（跳过渲染检查）"],
      ["PDF 前端", runtime.pdfCommand || (runtime.pdfFrontends || []).join(", ") || "未配置 / 未检测到"],
    ];
    els.runtimeDetails.innerHTML = rows
      .map(
        ([k, v]) =>
          `<div class="runtime-item"><span>${escapeHtml(k)}</span><span>${escapeHtml(String(v))}</span></div>`
      )
      .join("");
  }

  function escapeHtml(text) {
    return String(text)
      .replaceAll("&", "&amp;")
      .replaceAll("<", "&lt;")
      .replaceAll(">", "&gt;")
      .replaceAll('"', "&quot;");
  }

  async function refreshRuntime() {
    if (!invoke) return;
    try {
      const runtime = await invoke("get_runtime_info");
      state.runtime = runtime;
      setRuntimeChips(runtime);
      if (runtime.appVersion && els.footerVersion) {
        els.footerVersion.textContent = `MathType Studio v${runtime.appVersion} · 核心转换器 mathtype-rs 1.4.0`;
      }
      if (els.updCurrentVersion && runtime.appVersion) {
        els.updCurrentVersion.textContent = `v${runtime.appVersion}`;
      }
      if (!runtime.wordAvailable) {
        els.optRender.checked = false;
        els.optRender.disabled = true;
        els.renderToggleNote.textContent = "当前环境缺少 Word COM / pywin32 / PyMuPDF，已自动关闭";
      } else {
        els.optRender.disabled = false;
      }
    } catch (err) {
      appendLog({ level: "error", message: `读取运行环境失败：${err}` });
    }
  }

  async function refreshConfig() {
    if (!invoke) return;
    try {
      const cfg = await invoke("get_config");
      state.config = {
        pdfCommand: cfg?.pdfCommand || "",
        updateRepo: cfg?.updateRepo || "",
        updateProxy: cfg?.updateProxy || "",
      };
      els.cfgPdfCommand.value = state.config.pdfCommand;
      els.cfgUpdateRepo.value = state.config.updateRepo;
      els.cfgUpdateProxy.value = state.config.updateProxy;
    } catch (err) {
      appendLog({ level: "warn", message: `读取设置失败：${err}` });
    }
  }

  async function selectFile(path) {
    if (!path) return;
    if (state.converting) {
      appendLog({ level: "warn", message: "当前正在转换，请等待完成后再选择新文件" });
      return;
    }
    if (!invoke) return;
    try {
      const meta = await invoke("path_meta", { path });
      if (!ALLOWED.has(meta.ext)) {
        appendLog({ level: "error", message: `不支持的文件类型：.${meta.ext}` });
        return;
      }
      state.file = meta;
      state.path = meta.path;
      els.fileBanner.classList.remove("hidden");
      els.dropzone.classList.add("has-file");
      els.fileBadge.textContent = meta.ext.toUpperCase();
      els.fileName.textContent = meta.name;
      els.fileDetail.textContent = `${formatBytes(meta.size)} · ${meta.ext.toUpperCase()} · ${meta.path}`;
      els.outputName.textContent = outputNameFor(meta.name);
      els.actionSubtitle.textContent = `已选择 ${meta.ext.toUpperCase()} 文件，准备转换`;
      els.convertBtn.disabled = false;
      const isLatex = meta.ext === "tex" || meta.ext === "zip";
      els.latexPresetRow.classList.toggle("hidden", !isLatex);
      appendLog({ level: "info", message: `已选择文件：${meta.name} (${formatBytes(meta.size)})` });
      if (els.optAuto.checked) {
        setTimeout(() => startConvert(), 60);
      }
    } catch (err) {
      appendLog({ level: "error", message: `读取文件失败：${err}` });
    }
  }

  function clearFile() {
    if (state.converting) return;
    state.file = null;
    state.path = null;
    els.fileBanner.classList.add("hidden");
    els.dropzone.classList.remove("has-file");
    els.outputName.textContent = "等待选择文件…";
    els.actionSubtitle.textContent = "请先拖入或选择一个文件";
    els.convertBtn.disabled = true;
    els.latexPresetRow.classList.add("hidden");
    els.resultCard.classList.add("hidden");
    setProgress(0, "等待开始");
  }

  function collectOptions() {
    const size = Number.parseFloat(els.optSize.value);
    return {
      formulaSize: Number.isFinite(size) && size > 0 ? size : 10.5,
      dpi: Number.parseInt(els.optDpi.value, 10) || 600,
      normalizeSpaces: els.optSpaces.checked,
      scalePreviews: els.optPreviews.checked,
      renderCheck: els.optRender.checked && !els.optRender.disabled,
      latexPreset: els.optPreset.value || "",
    };
  }

  function setConverting(flag) {
    state.converting = flag;
    els.convertBtn.disabled = flag || !state.file;
    els.removeBtn.disabled = flag;
    els.convertBtnText.textContent = flag ? "正在转换…" : "开始转换";
    const icon = els.convertBtn.querySelector("svg");
    if (icon) icon.classList.toggle("spin", flag);
  }

  async function startConvert() {
    if (!state.file || !state.path || state.converting) return;
    if (!invoke) {
      appendLog({ level: "error", message: "当前不在 Tauri 桌面环境中，无法执行转换" });
      return;
    }
    const options = collectOptions();
    setConverting(true);
    els.resultCard.classList.add("hidden");
    els.resultCard.innerHTML = "";
    setProgress(2, "准备开始转换");
    appendLog({ level: "info", message: "—— 开始新的转换任务 ——" });
    try {
      const result = await invoke("convert_file", { input: state.path, options });
      setProgress(100, "转换完成");
      showResult(result, options);
    } catch (err) {
      setProgress(100, "转换失败");
      showError(String(err));
      appendLog({ level: "error", message: String(err) });
    } finally {
      setConverting(false);
    }
  }

  function buildStats(result) {
    const summary = result.summary || {};
    const structure = summary.structure || {};
    const roundtrip = summary.roundtrip || {};
    const render = summary.render || {};
    const stats = [];
    const push = (label, value) => {
      if (value === undefined || value === null || value === "") return;
      stats.push({ label, value: String(value) });
    };
    if (summary.conversion_total != null) {
      push("公式转换", `${summary.conversion_succeeded ?? "?"}/${summary.conversion_total}`);
    }
    push("OLE 对象", structure.mathtype_ole);
    push("原生 MTEF", structure.native_mtef);
    push("残留 OMML", structure.remaining_omml);
    if (roundtrip.total != null) {
      push("反向回读", `${roundtrip.exact ?? roundtrip.succeeded ?? "?"}/${roundtrip.total}`);
    }
    if (structure.max_inline_line_ratio != null) {
      push("最大行高比", `${(Number(structure.max_inline_line_ratio) * 100).toFixed(1)}%`);
    }
    if (render && render.pages != null) {
      push("预览页数", render.pages);
      push("图像出现", render.image_occurrences);
    }
    push("小圆圈字符", structure.bad_text_chars ? Object.keys(structure.bad_text_chars).length : undefined);
    return stats;
  }

  function showResult(result, options) {
    const summary = result.summary || {};
    const structure = summary.structure || {};
    const render = summary.render || {};
    const ocrNote = result.route === "pdf" ? " · PDF 前端路线" : result.route === "zip" || result.route === "tex" ? " · LaTeX 路线" : " · DOCX 路线";
    const allPassed = structure.passed !== false && render.passed !== false;
    const stats = buildStats(result);
    const statsHtml = stats.length
      ? `<div class="stats-grid">${stats
          .map(
            (s) =>
              `<div class="stat"><div class="stat-label">${escapeHtml(s.label)}</div><div class="stat-value">${escapeHtml(
                s.value
              )}</div></div>`
          )
          .join("")}</div>`
      : "";
    const warningHtml = summary.activation_tested === false
      ? `<div class="result-subtitle" style="margin-top:8px">已验证 OLE 类型、MTEF 原生数据、预览及反向读取；本机未实际验证双击启动 MathType。</div>`
      : "";
    els.resultCard.className = `result-card ${allPassed ? "success" : "error"}`;
    els.resultCard.innerHTML = `
      <div class="result-head">
        <div class="result-title-wrap">
          <div class="result-icon">${allPassed ? "✓" : "!"}</div>
          <div>
            <div class="result-title">${allPassed ? "转换成功" : "转换完成，但部分校验存在问题"}</div>
            <div class="result-subtitle">${escapeHtml(result.outputPath)}${ocrNote}</div>
          </div>
        </div>
        <div class="result-actions">
          <button class="result-btn primary" data-action="open-file">打开文件</button>
          <button class="result-btn" data-action="open-folder">打开所在文件夹</button>
        </div>
      </div>
      ${statsHtml}
      ${warningHtml}
    `;
    els.resultCard.classList.remove("hidden");
    els.resultCard.querySelector('[data-action="open-file"]')?.addEventListener("click", () => {
      invoke("open_file", { path: result.outputPath }).catch((e) =>
        appendLog({ level: "error", message: `打开文件失败：${e}` })
      );
    });
    els.resultCard.querySelector('[data-action="open-folder"]')?.addEventListener("click", () => {
      invoke("reveal_in_explorer", { path: result.outputPath }).catch((e) =>
        appendLog({ level: "error", message: `打开文件夹失败：${e}` })
      );
    });
    els.resultCard.scrollIntoView({ behavior: "smooth", block: "nearest" });
  }

  function showError(message) {
    const pdfHint = /PDF 解析前端|PDF 前端/.test(message);
    els.resultCard.className = "result-card error";
    els.resultCard.innerHTML = `
      <div class="result-head">
        <div class="result-title-wrap">
          <div class="result-icon">!</div>
          <div>
            <div class="result-title">转换未完成</div>
            <div class="result-subtitle">请查看下方日志或根据提示调整后重试</div>
          </div>
        </div>
        ${
          pdfHint
            ? '<div class="result-actions"><button class="result-btn primary" data-action="open-pdf-settings">配置 PDF 前端</button></div>'
            : ""
        }
      </div>
      <pre class="result-error-detail">${escapeHtml(message)}</pre>
    `;
    els.resultCard.classList.remove("hidden");
    els.resultCard.querySelector('[data-action="open-pdf-settings"]')?.addEventListener("click", openSettings);
  }

  function openSettings() {
    els.cfgPdfCommand.value = state.config.pdfCommand || "";
    els.cfgUpdateRepo.value = state.config.updateRepo || "";
    els.cfgUpdateProxy.value = state.config.updateProxy || "";
    renderRuntimeDetails(state.runtime);
    els.settingsModal.classList.remove("hidden");
  }

  function closeSettings() {
    els.settingsModal.classList.add("hidden");
  }

  async function saveSettings() {
    const config = {
      ...state.config,
      pdfCommand: els.cfgPdfCommand.value.trim(),
      updateRepo: els.cfgUpdateRepo.value.trim(),
      updateProxy: els.cfgUpdateProxy.value.trim(),
    };
    try {
      await invoke("save_config", { config });
      state.config = config;
      appendLog({ level: "info", message: "设置已保存" });
      closeSettings();
      await refreshRuntime();
    } catch (err) {
      appendLog({ level: "error", message: `保存设置失败：${err}` });
    }
  }

  function setUpdateProgress(percent, label) {
    const value = Math.max(0, Math.min(100, Number(percent) || 0));
    els.updProgressBar.style.width = `${value}%`;
    if (label) els.updProgressLabel.textContent = label;
  }

  function showUpdateMessage(text, kind = "") {
    if (!text) {
      els.updMessage.classList.add("hidden");
      els.updMessage.textContent = "";
      return;
    }
    els.updMessage.className = `update-message ${kind}`.trim();
    els.updMessage.textContent = text;
    els.updMessage.classList.remove("hidden");
  }

  function setUpdateButtonsDisabled(disabled) {
    state.updating = disabled;
    els.updCheckBtn.disabled = disabled;
    els.updApplyRuntimeBtn.disabled = disabled;
    els.updApplyAppBtn.disabled = disabled;
  }

  function openUpdateModal() {
    els.updateModal.classList.remove("hidden");
    setUpdateProgress(0, "");
    showUpdateMessage("");
    if (state.updateStatus) {
      renderUpdateStatus(state.updateStatus);
    } else if (state.runtime?.appVersion) {
      els.updCurrentVersion.textContent = `v${state.runtime.appVersion}`;
    }
    checkUpdates(false);
  }

  function closeUpdateModal() {
    if (state.updating) return;
    els.updateModal.classList.add("hidden");
  }

  function renderUpdateStatus(status) {
    state.updateStatus = status;
    if (!status) return;
    els.updCurrentVersion.textContent = `v${status.currentVersion || "?"}`;
    els.updRuntimeVersion.textContent = status.currentRuntimeVersion || "内置";
    const configured = Boolean(status.configured);
    els.updRepoHint.classList.toggle("hidden", configured);
    els.updRuntimeCard.classList.toggle("hidden", !configured);
    els.updAppCard.classList.toggle("hidden", !configured);
    if (!configured) {
      els.updateDot.classList.add("hidden");
      return;
    }

    const hasAnyUpdate = Boolean(status.runtimeUpdateAvailable || status.appUpdateAvailable);
    els.updateDot.classList.toggle("hidden", !hasAnyUpdate);

    // runtime card
    if (status.runtimeError) {
      els.updRuntimeBadge.textContent = "检查失败";
      els.updRuntimeBadge.className = "update-badge error";
      els.updRuntimeDesc.textContent = status.runtimeError;
      els.updRuntimeFiles.innerHTML = "";
      els.updApplyRuntimeBtn.classList.add("hidden");
    } else if (status.runtimeUpdateAvailable) {
      els.updRuntimeBadge.textContent = "可更新";
      els.updRuntimeBadge.className = "update-badge available";
      els.updRuntimeDesc.textContent = `最新脚本版本 ${status.latestRuntimeVersion || ""} · 需要更新 ${status.runtimeChangedFiles.length} 个文件`;
      els.updRuntimeFiles.innerHTML = (status.runtimeChangedFiles || [])
        .map((f) => `<span class="update-file-chip">${escapeHtml(f)}</span>`)
        .join("");
      els.updApplyRuntimeBtn.classList.remove("hidden");
    } else {
      els.updRuntimeBadge.textContent = "已是最新";
      els.updRuntimeBadge.className = "update-badge latest";
      els.updRuntimeDesc.textContent = status.latestRuntimeVersion
        ? `已使用最新脚本版本 ${status.latestRuntimeVersion}`
        : "未发现需要更新的脚本文件";
      els.updRuntimeFiles.innerHTML = "";
      els.updApplyRuntimeBtn.classList.add("hidden");
    }

    // app card
    if (status.appError) {
      els.updAppBadge.textContent = "检查失败";
      els.updAppBadge.className = "update-badge error";
      els.updAppDesc.textContent = status.appError;
      els.updAppNotes.classList.add("hidden");
      els.updApplyAppBtn.classList.add("hidden");
    } else if (status.appUpdateAvailable) {
      els.updAppBadge.textContent = `发现 v${status.latestAppVersion}`;
      els.updAppBadge.className = "update-badge available";
      els.updAppDesc.textContent = "检测到新的桌面程序版本，可下载安装并自动重启";
      const notes = status.appNotes || "";
      const date = status.appDate ? `发布时间：${status.appDate}` : "";
      const text = [notes, date].filter(Boolean).join("\n");
      if (text) {
        els.updAppNotes.textContent = text;
        els.updAppNotes.classList.remove("hidden");
      } else {
        els.updAppNotes.classList.add("hidden");
      }
      els.updApplyAppBtn.classList.remove("hidden");
    } else {
      els.updAppBadge.textContent = "已是最新";
      els.updAppBadge.className = "update-badge latest";
      els.updAppDesc.textContent = "当前已是最新桌面程序版本";
      els.updAppNotes.classList.add("hidden");
      els.updApplyAppBtn.classList.add("hidden");
    }
  }

  async function checkUpdates(silent = false) {
    if (!invoke) return;
    if (!silent) {
      els.updCheckBtn.disabled = true;
      els.updCheckBtn.textContent = "检查中…";
      showUpdateMessage("");
    }
    try {
      const status = await invoke("check_updates");
      renderUpdateStatus(status);
      if (!status.configured) {
        if (!silent) showUpdateMessage("请先在“设置”中填写 GitHub 仓库（owner/repo）。");
      } else if (status.runtimeUpdateAvailable || status.appUpdateAvailable) {
        const parts = [];
        if (status.runtimeUpdateAvailable) parts.push(`脚本更新 ${status.latestRuntimeVersion || ""}`);
        if (status.appUpdateAvailable) parts.push(`软件 v${status.latestAppVersion}`);
        showUpdateMessage(`发现可用更新：${parts.join("、")}`, "success");
        if (silent) {
          appendLog({ level: "info", message: `发现可用更新：${parts.join("、")}，点击右上角更新按钮查看` });
        }
      } else if (!silent) {
        const errs = [status.runtimeError, status.appError].filter(Boolean);
        if (errs.length === 2 || (status.runtimeError && !status.appError) || (status.appError && !status.runtimeError)) {
          showUpdateMessage(errs.join("\n"), "error");
        } else {
          showUpdateMessage("当前脚本与桌面程序均为最新版本。", "success");
        }
      }
    } catch (err) {
      if (!silent) showUpdateMessage(`检查更新失败：${err}`, "error");
    } finally {
      if (!silent) {
        els.updCheckBtn.disabled = false;
        els.updCheckBtn.textContent = "检查更新";
      }
    }
  }

  async function applyRuntimeUpdate() {
    if (state.updating) return;
    setUpdateButtonsDisabled(true);
    setUpdateProgress(5, "准备下载脚本更新…");
    showUpdateMessage("");
    try {
      const res = await invoke("apply_runtime_update");
      setUpdateProgress(100, "脚本更新完成");
      showUpdateMessage(
        `脚本已更新到 ${res.version}（${(res.updatedFiles || []).length} 个文件），下次转换立即生效。`,
        "success"
      );
      appendLog({ level: "success", message: `转换脚本热更新完成：${res.version}` });
      await refreshRuntime();
      await checkUpdates(true);
    } catch (err) {
      showUpdateMessage(`脚本更新失败：${err}`, "error");
      appendLog({ level: "error", message: `脚本热更新失败：${err}` });
    } finally {
      setUpdateButtonsDisabled(false);
    }
  }

  async function installAppUpdate() {
    if (state.updating) return;
    setUpdateButtonsDisabled(true);
    setUpdateProgress(2, "正在检查并下载更新包…");
    showUpdateMessage("正在下载更新包，请保持网络连接，完成后会自动安装并重启。");
    try {
      await invoke("install_app_update");
    } catch (err) {
      setUpdateProgress(0, "");
      showUpdateMessage(`软件更新失败：${err}`, "error");
      appendLog({ level: "error", message: `软件更新失败：${err}` });
      setUpdateButtonsDisabled(false);
    }
  }

  function bindUi() {
    els.dropzone.addEventListener("click", async (event) => {
      if (event.target === els.removeBtn) return;
      if (!invoke) return;
      try {
        const path = await invoke("pick_input_file");
        if (path) await selectFile(path);
      } catch (err) {
        appendLog({ level: "error", message: `选择文件失败：${err}` });
      }
    });

    els.dropzone.addEventListener("keydown", (event) => {
      if (event.key === "Enter" || event.key === " ") {
        event.preventDefault();
        els.dropzone.click();
      }
    });

    els.removeBtn.addEventListener("click", (event) => {
      event.stopPropagation();
      clearFile();
    });

    els.convertBtn.addEventListener("click", startConvert);
    els.clearLogBtn.addEventListener("click", clearLog);
    els.copyLogBtn.addEventListener("click", async () => {
      const text = Array.from(els.log.querySelectorAll(".log-line"))
        .map((line) => line.textContent)
        .join("\n");
      try {
        await navigator.clipboard.writeText(text);
        appendLog({ level: "info", message: "日志已复制到剪贴板" });
      } catch {
        appendLog({ level: "warn", message: "复制失败，请手动选择日志文本" });
      }
    });

    els.settingsBtn.addEventListener("click", openSettings);
    els.closeSettingsBtn.addEventListener("click", closeSettings);
    els.cancelSettingsBtn.addEventListener("click", closeSettings);
    els.saveSettingsBtn.addEventListener("click", saveSettings);
    els.settingsModal.addEventListener("click", (event) => {
      if (event.target === els.settingsModal) closeSettings();
    });

    els.updateBtn.addEventListener("click", openUpdateModal);
    els.closeUpdateBtn.addEventListener("click", closeUpdateModal);
    els.updCloseFootBtn.addEventListener("click", closeUpdateModal);
    els.updCheckBtn.addEventListener("click", () => checkUpdates(false));
    els.updApplyRuntimeBtn.addEventListener("click", applyRuntimeUpdate);
    els.updApplyAppBtn.addEventListener("click", installAppUpdate);
    els.updateModal.addEventListener("click", (event) => {
      if (event.target === els.updateModal) closeUpdateModal();
    });

    document.addEventListener("keydown", (event) => {
      if (event.key === "Escape") {
        closeSettings();
        closeUpdateModal();
      }
      if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "o") {
        event.preventDefault();
        els.dropzone.click();
      }
    });

    if (tauri?.webview?.getCurrentWebview) {
      const webview = tauri.webview.getCurrentWebview();
      webview?.onDragDropEvent?.((event) => {
        const payload = event.payload || {};
        if (payload.type === "enter" || payload.type === "over") {
          els.dropzone.classList.add("dragging");
        } else if (payload.type === "leave") {
          els.dropzone.classList.remove("dragging");
        } else if (payload.type === "drop") {
          els.dropzone.classList.remove("dragging");
          const paths = payload.paths || [];
          if (paths.length > 0) {
            selectFile(paths[0]);
          }
        }
      });
    }
  }

  async function init() {
    bindUi();
    if (!tauri || !invoke) {
      appendLog({
        level: "warn",
        message: "当前页面不在 Tauri 桌面运行时中，仅用于界面预览。请通过桌面应用启动。",
      });
      return;
    }
    if (listen) {
      await listen("convert-log", (event) => appendLog(event.payload));
      await listen("convert-progress", (event) => {
        const payload = event.payload || {};
        setProgress(payload.percent, payload.label);
      });
      await listen("update-progress", (event) => {
        const payload = event.payload || {};
        setUpdateProgress(payload.percent, payload.label);
      });
    }
    await refreshConfig();
    await refreshRuntime();
    appendLog({ level: "info", message: "MathType Studio 已就绪，拖入 DOCX / LaTeX / PDF 开始转换。" });
    if (state.config.updateRepo) {
      setTimeout(() => checkUpdates(true), 900);
    }
  }

  init();
})();
