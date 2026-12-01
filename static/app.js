(() => {
  "use strict";

  const SUPPORTED_EXTS = new Set([
    ".doc", ".docx", ".rtf", ".odt",
    ".ppt", ".pptx", ".odp",
    ".xls", ".xlsx", ".ods", ".csv",
    ".txt",
    ".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff",
    ".pdf"
  ]);

  const state = {
    queue: [],
    isConverting: false,
    mergedResult: null,
    engineInfo: null,
    lastFocusedBeforeModal: null
  };

  const el = {
    metaThemeColor: document.getElementById("meta-theme-color"),
    themeToggle: document.getElementById("theme-toggle"),
    themeLabel: document.getElementById("theme-toggle-label"),
    iconMoon: document.getElementById("theme-icon-moon"),
    iconSun: document.getElementById("theme-icon-sun"),

    engineIndicator: document.getElementById("engine-indicator"),
    engineStatusText: document.getElementById("engine-status-text"),
    engineDetailText: document.getElementById("engine-detail-text"),
    engineCapabilities: document.getElementById("engine-capabilities"),
    capOffice: document.getElementById("cap-office"),
    capImage: document.getElementById("cap-image"),
    capMerge: document.getElementById("cap-merge"),

    lanAccessBox: document.getElementById("lan-access-box"),
    lanUrlText: document.getElementById("lan-url-text"),
    lanFallbackText: document.getElementById("lan-fallback-text"),
    copyLanBtn: document.getElementById("copy-lan-btn"),

    globalAlert: document.getElementById("global-alert"),
    globalAlertTitle: document.getElementById("global-alert-title"),
    globalAlertMessage: document.getElementById("global-alert-message"),
    dismissAlertBtn: document.getElementById("dismiss-alert-btn"),

    dropzone: document.getElementById("dropzone"),
    fileInput: document.getElementById("file-input"),
    fileCounter: document.getElementById("file-counter"),
    clearListBtn: document.getElementById("clear-list-btn"),
    emptyState: document.getElementById("empty-state"),
    fileList: document.getElementById("file-list"),

    batchResults: document.getElementById("batch-results"),
    batchSummaryText: document.getElementById("batch-summary-text"),
    downloadZipBtn: document.getElementById("download-zip-btn"),
    downloadMergedLink: document.getElementById("download-merged-link"),
    previewMergedBtn: document.getElementById("preview-merged-btn"),

    convertForm: document.getElementById("convert-form"),
    optMerge: document.getElementById("opt-merge"),
    mergeNameWrapper: document.getElementById("merge-name-wrapper"),
    mergeFilename: document.getElementById("merge-filename"),
    optExcelFit: document.getElementById("opt-excel-fit"),
    convertBtn: document.getElementById("convert-btn"),

    progressWrapper: document.getElementById("progress-wrapper"),
    progressLabel: document.getElementById("progress-label"),
    progressCount: document.getElementById("progress-count"),
    progressBarContainer: document.getElementById("progress-bar-container"),
    progressFill: document.getElementById("progress-fill"),

    mobileActionBar: document.getElementById("mobile-action-bar"),
    mobileProgressRow: document.getElementById("mobile-progress-row"),
    mobileProgressLabel: document.getElementById("mobile-progress-label"),
    mobileProgressCount: document.getElementById("mobile-progress-count"),
    mobileConvertBtn: document.getElementById("mobile-convert-btn"),

    previewModal: document.getElementById("preview-modal"),
    previewModalTitle: document.getElementById("preview-modal-title"),
    modalOpenTab: document.getElementById("modal-open-tab"),
    modalDownloadLink: document.getElementById("modal-download-link"),
    modalCloseBtn: document.getElementById("modal-close-btn"),
    previewFrame: document.getElementById("preview-frame")
  };

  function isTouchMobileDevice() {
    const coarse = window.matchMedia && window.matchMedia("(pointer: coarse)").matches;
    const narrow = window.innerWidth <= 860;
    const uaMobile = /Android|iPhone|iPad|iPod/i.test(navigator.userAgent || "");
    return coarse || uaMobile || narrow;
  }

  function formatBytes(bytes) {
    if (!Number.isFinite(bytes) || bytes < 0) return "0 B";
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }

  function getExt(filename) {
    const idx = filename.lastIndexOf(".");
    return idx >= 0 ? filename.slice(idx).toLowerCase() : "";
  }

  function showAlert(title, message, level = "error") {
    el.globalAlertTitle.textContent = title;
    el.globalAlertMessage.textContent = message;
    el.globalAlert.setAttribute("data-level", level);
    el.globalAlert.hidden = false;
  }

  function hideAlert() {
    el.globalAlert.hidden = true;
  }

  function syncThemeUI() {
    const current = document.documentElement.getAttribute("data-theme") || "light";
    const isDark = current === "dark";
    el.themeToggle.setAttribute("aria-pressed", String(isDark));
    el.themeLabel.textContent = isDark ? "Mode terang" : "Mode gelap";
    el.iconMoon.hidden = isDark;
    el.iconSun.hidden = !isDark;
    if (el.metaThemeColor) {
      el.metaThemeColor.setAttribute("content", isDark ? "#141917" : "#F6F7F5");
    }
  }

  function toggleTheme() {
    const current = document.documentElement.getAttribute("data-theme") || "light";
    const next = current === "dark" ? "light" : "dark";
    document.documentElement.setAttribute("data-theme", next);
    try {
      localStorage.setItem("studiopdf-theme", next);
    } catch (_err) {
      // Abaikan jika penyimpanan lokal dinonaktifkan browser
    }
    syncThemeUI();
  }

  async function loadEngineStatus() {
    try {
      const res = await fetch("/api/status", { cache: "no-store" });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const data = await res.json();
      state.engineInfo = data;

      el.engineStatusText.textContent = `Mesin aktif: ${data.primary_office_engine}`;
      el.engineDetailText.textContent = data.detail;

      if (data.ms_office_ready || data.libreoffice_ready) {
        el.engineIndicator.setAttribute("data-state", "ready");
      } else {
        el.engineIndicator.setAttribute("data-state", "warning");
      }

      el.capOffice.textContent = data.primary_office_engine;
      if (data.img2pdf_installed) {
        el.capImage.textContent = "img2pdf (lossless)";
      } else if (data.pillow_installed) {
        el.capImage.textContent = "Pillow";
      } else {
        el.capImage.textContent = "Belum terpasang";
      }
      el.capMerge.textContent = data.pypdf_installed ? "Tersedia (pypdf)" : "Belum terpasang";
      el.engineCapabilities.hidden = false;

      if (!data.is_cloud && (data.mdns_url || data.lan_url)) {
        const primaryUrl = data.mdns_url || data.lan_url;
        el.lanUrlText.textContent = primaryUrl;
        if (data.mdns_url && data.lan_url) {
          el.lanFallbackText.textContent = `Cadangan jika Wi-Fi memblokir .local: ${data.lan_url}`;
          el.lanFallbackText.hidden = false;
        } else {
          el.lanFallbackText.hidden = true;
        }
        el.lanAccessBox.hidden = false;
      } else {
        el.lanAccessBox.hidden = true;
      }

      if (!data.pypdf_installed) {
        el.optMerge.disabled = true;
        el.optMerge.checked = false;
        el.mergeNameWrapper.hidden = true;
      }
    } catch (_err) {
      el.engineIndicator.setAttribute("data-state", "error");
      el.engineStatusText.textContent = "Server tidak terjangkau";
      el.engineDetailText.textContent = "Pastikan aplikasi Studio Pdf by Ardiggs sedang berjalan.";
      showAlert(
        "Koneksi ke server terputus",
        "Halaman tidak bisa menghubungi server. Pastikan aplikasi sedang berjalan di komputer atau server aktif.",
        "error"
      );
    }
  }

  async function copyLanAddress() {
    const url = el.lanUrlText.textContent.trim();
    if (!url) return;
    const prev = el.copyLanBtn.textContent;
    try {
      await navigator.clipboard.writeText(url);
      el.copyLanBtn.textContent = "Alamat disalin";
    } catch (_err) {
      el.copyLanBtn.textContent = "Salin manual";
    }
    setTimeout(() => {
      el.copyLanBtn.textContent = prev;
    }, 1800);
  }

  function addFiles(fileListObj) {
    hideAlert();
    const files = Array.from(fileListObj || []);
    if (!files.length) return;

    const rejected = [];
    for (const file of files) {
      const ext = getExt(file.name);
      if (!SUPPORTED_EXTS.has(ext)) {
        rejected.push(file.name);
        continue;
      }
      state.queue.push({
        uid: `${Date.now()}_${Math.random().toString(36).slice(2, 8)}`,
        file,
        name: file.name,
        ext: ext.replace(".", "").toUpperCase() || "FILE",
        size: file.size,
        status: "pending",
        message: "Siap dikonversi",
        result: null
      });
    }

    if (rejected.length) {
      showAlert(
        "Sebagian file dilewati",
        `Format file berikut belum didukung: ${rejected.join(", ")}.`,
        "warning"
      );
    }

    state.mergedResult = null;
    renderQueue();
  }

  function moveItem(index, delta) {
    if (state.isConverting) return;
    const target = index + delta;
    if (target < 0 || target >= state.queue.length) return;
    const [item] = state.queue.splice(index, 1);
    state.queue.splice(target, 0, item);
    state.mergedResult = null;
    renderQueue();
  }

  function removeItem(uid) {
    if (state.isConverting) return;
    state.queue = state.queue.filter((item) => item.uid !== uid);
    state.mergedResult = null;
    renderQueue();
  }

  async function clearQueue() {
    if (state.isConverting) return;
    state.queue = [];
    state.mergedResult = null;
    hideAlert();
    try {
      await fetch("/api/clear", { method: "POST", body: "{}" });
    } catch (_err) {
      // Tetap bersihkan tampilan lokal
    }
    renderQueue();
  }

  function openPreview(title, previewUrl, downloadUrl, pdfName) {
    if (isTouchMobileDevice()) {
      window.open(previewUrl, "_blank", "noopener");
      return;
    }
    state.lastFocusedBeforeModal = document.activeElement;
    el.previewModalTitle.textContent = title;
    el.modalOpenTab.href = previewUrl;
    el.modalDownloadLink.href = downloadUrl;
    el.modalDownloadLink.setAttribute("download", pdfName);
    el.previewFrame.src = previewUrl;
    el.previewModal.hidden = false;
    el.modalCloseBtn.focus();
  }

  function closePreview() {
    if (el.previewModal.hidden) return;
    el.previewModal.hidden = true;
    el.previewFrame.src = "about:blank";
    if (state.lastFocusedBeforeModal && typeof state.lastFocusedBeforeModal.focus === "function") {
      state.lastFocusedBeforeModal.focus();
    }
  }

  function renderQueue() {
    const count = state.queue.length;
    el.fileCounter.textContent = `${count} file`;
    el.clearListBtn.disabled = count === 0 || state.isConverting;
    el.convertBtn.disabled = count === 0 || state.isConverting;
    el.mobileConvertBtn.disabled = count === 0 || state.isConverting;
    el.mobileActionBar.hidden = count === 0;
    el.emptyState.hidden = count > 0;
    el.fileList.hidden = count === 0;

    if (!state.isConverting) {
      const label = count > 1 ? `Konversi ${count} file ke PDF` : "Konversi ke PDF";
      el.convertBtn.textContent = label;
      el.mobileConvertBtn.textContent = label;
    }

    el.fileList.innerHTML = "";

    state.queue.forEach((item, index) => {
      const li = document.createElement("li");
      li.className = "file-item";
      li.setAttribute("data-status", item.status);

      const mainDiv = document.createElement("div");
      mainDiv.className = "file-main";

      const tag = document.createElement("span");
      tag.className = "ext-tag";
      tag.textContent = item.ext;

      const info = document.createElement("div");
      info.className = "file-info";

      const nameP = document.createElement("p");
      nameP.className = "file-name";
      nameP.textContent = item.name;

      const metaP = document.createElement("p");
      metaP.className = "file-meta";
      if (item.result) {
        const pageInfo = item.result.pages ? `, ${item.result.pages} halaman` : "";
        metaP.textContent = `${formatBytes(item.size)} -> PDF ${formatBytes(item.result.size_bytes)}${pageInfo}`;
      } else {
        metaP.textContent = formatBytes(item.size);
      }

      const statusP = document.createElement("p");
      statusP.className = "file-status-msg";
      statusP.textContent = item.message;

      info.append(nameP, metaP, statusP);
      mainDiv.append(tag, info);

      const controls = document.createElement("div");
      controls.className = "file-controls";

      if (item.status === "done" && item.result) {
        const previewBtn = document.createElement("button");
        previewBtn.type = "button";
        previewBtn.className = "btn btn-secondary btn-compact";
        previewBtn.textContent = "Pratinjau";
        previewBtn.addEventListener("click", () => {
          openPreview(item.result.pdf_name, item.result.preview_url, item.result.download_url, item.result.pdf_name);
        });

        const downloadLink = document.createElement("a");
        downloadLink.className = "btn btn-primary btn-compact";
        downloadLink.href = item.result.download_url;
        downloadLink.setAttribute("download", item.result.pdf_name);
        downloadLink.textContent = "Unduh PDF";

        controls.append(previewBtn, downloadLink);
      }

      if (count > 1) {
        const upBtn = document.createElement("button");
        upBtn.type = "button";
        upBtn.className = "icon-btn";
        upBtn.textContent = "Naik";
        upBtn.setAttribute("aria-label", `Pindahkan ${item.name} ke atas`);
        upBtn.disabled = index === 0 || state.isConverting;
        upBtn.addEventListener("click", () => moveItem(index, -1));

        const downBtn = document.createElement("button");
        downBtn.type = "button";
        downBtn.className = "icon-btn";
        downBtn.textContent = "Turun";
        downBtn.setAttribute("aria-label", `Pindahkan ${item.name} ke bawah`);
        downBtn.disabled = index === count - 1 || state.isConverting;
        downBtn.addEventListener("click", () => moveItem(index, 1));

        controls.append(upBtn, downBtn);
      }

      const removeBtn = document.createElement("button");
      removeBtn.type = "button";
      removeBtn.className = "icon-btn";
      removeBtn.textContent = "Hapus";
      removeBtn.setAttribute("aria-label", `Hapus ${item.name} dari antrean`);
      removeBtn.disabled = state.isConverting;
      removeBtn.addEventListener("click", () => removeItem(item.uid));

      controls.append(removeBtn);
      li.append(mainDiv, controls);
      el.fileList.append(li);
    });

    renderBatchSummary();
  }

  function renderBatchSummary() {
    const doneItems = state.queue.filter((i) => i.status === "done" && i.result);
    if (doneItems.length === 0) {
      el.batchResults.hidden = true;
      return;
    }

    el.batchResults.hidden = false;
    el.downloadZipBtn.hidden = doneItems.length < 2;

    if (state.mergedResult) {
      el.downloadMergedLink.hidden = false;
      el.downloadMergedLink.href = state.mergedResult.download_url;
      el.downloadMergedLink.setAttribute("download", state.mergedResult.pdf_name);
      el.previewMergedBtn.hidden = false;
      const pagesText = state.mergedResult.pages ? ` (${state.mergedResult.pages} halaman)` : "";
      el.batchSummaryText.textContent = `${doneItems.length} file selesai dikonversi dan digabungkan menjadi ${state.mergedResult.pdf_name}${pagesText}.`;
    } else {
      el.downloadMergedLink.hidden = true;
      el.previewMergedBtn.hidden = true;
      el.batchSummaryText.textContent = `${doneItems.length} dari ${state.queue.length} file siap diunduh.`;
    }
  }

  function setProgress(current, total, label) {
    const pct = total > 0 ? Math.round((current / total) * 100) : 0;
    el.progressLabel.textContent = label;
    el.progressCount.textContent = `${current}/${total}`;
    el.progressFill.style.width = `${pct}%`;
    el.progressBarContainer.setAttribute("aria-valuenow", String(pct));

    el.mobileProgressLabel.textContent = label;
    el.mobileProgressCount.textContent = `${current}/${total}`;
  }

  async function runConversion(event) {
    if (event) event.preventDefault();
    if (state.isConverting || state.queue.length === 0) return;

    hideAlert();
    state.isConverting = true;
    state.mergedResult = null;
    el.progressWrapper.hidden = false;
    el.mobileProgressRow.hidden = false;
    el.convertBtn.textContent = "Sedang mengonversi...";
    el.mobileConvertBtn.textContent = "Sedang mengonversi...";
    renderQueue();

    const total = state.queue.length;
    let completed = 0;
    let failedCount = 0;
    const excelFit = el.optExcelFit.checked ? "true" : "false";

    for (const item of state.queue) {
      item.status = "converting";
      item.message = "Memproses dokumen...";
      item.result = null;
      setProgress(completed, total, `Mengonversi ${item.name}`);
      renderQueue();

      try {
        const res = await fetch("/api/convert", {
          method: "POST",
          headers: {
            "Content-Type": "application/octet-stream",
            "X-Filename": encodeURIComponent(item.name),
            "X-Excel-Fit": excelFit
          },
          body: item.file
        });
        const data = await res.json();
        if (!res.ok || !data.ok) {
          throw new Error(data.error || `Gagal mengonversi (HTTP ${res.status}).`);
        }
        item.status = "done";
        item.result = data;
        item.message = `Selesai via ${data.engine}`;
      } catch (err) {
        failedCount += 1;
        item.status = "error";
        item.message = err instanceof Error ? err.message : "Konversi gagal.";
      }

      completed += 1;
      setProgress(completed, total, completed === total ? "Konversi selesai" : "Melanjutkan antrean...");
      renderQueue();
    }

    const doneItems = state.queue.filter((i) => i.status === "done" && i.result);
    if (el.optMerge.checked && doneItems.length >= 2) {
      setProgress(total, total, "Menggabungkan semua halaman PDF...");
      try {
        const mergeRes = await fetch("/api/merge", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            file_ids: doneItems.map((i) => i.result.id),
            output_name: el.mergeFilename.value.trim() || "Gabungan_StudioPdf.pdf"
          })
        });
        const mergeData = await mergeRes.json();
        if (!mergeRes.ok || !mergeData.ok) {
          throw new Error(mergeData.error || "Penggabungan PDF gagal.");
        }
        state.mergedResult = mergeData;
      } catch (err) {
        showAlert(
          "Penggabungan PDF gagal",
          err instanceof Error ? err.message : "File satuan tetap tersedia untuk diunduh.",
          "error"
        );
      }
    } else if (el.optMerge.checked && doneItems.length === 1) {
      showAlert(
        "Penggabungan membutuhkan minimal dua file",
        "Hanya satu file yang berhasil dikonversi. File tersebut tetap bisa langsung diunduh.",
        "warning"
      );
    }

    if (failedCount > 0) {
      showAlert(
        `${failedCount} file gagal dikonversi`,
        "Periksa pesan kesalahan pada masing-masing baris file di daftar.",
        "error"
      );
    }

    state.isConverting = false;
    el.mobileProgressRow.hidden = true;
    renderQueue();
  }

  async function downloadAllZip() {
    const doneItems = state.queue.filter((i) => i.status === "done" && i.result);
    if (doneItems.length < 2) return;

    el.downloadZipBtn.disabled = true;
    const prevLabel = el.downloadZipBtn.textContent;
    el.downloadZipBtn.textContent = "Menyiapkan arsip...";

    try {
      const res = await fetch("/api/zip", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ file_ids: doneItems.map((i) => i.result.id) })
      });
      if (!res.ok) {
        const errData = await res.json().catch(() => ({}));
        throw new Error(errData.error || "Gagal membuat file ZIP.");
      }
      const blob = await res.blob();
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = "Hasil_Konversi_StudioPdf.zip";
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
    } catch (err) {
      showAlert("Unduh ZIP gagal", err instanceof Error ? err.message : "Terjadi kesalahan saat membuat arsip.", "error");
    } finally {
      el.downloadZipBtn.disabled = false;
      el.downloadZipBtn.textContent = prevLabel;
    }
  }

  el.themeToggle.addEventListener("click", toggleTheme);
  el.dismissAlertBtn.addEventListener("click", hideAlert);
  el.clearListBtn.addEventListener("click", clearQueue);
  el.convertForm.addEventListener("submit", runConversion);
  el.mobileConvertBtn.addEventListener("click", runConversion);
  el.downloadZipBtn.addEventListener("click", downloadAllZip);
  el.copyLanBtn.addEventListener("click", copyLanAddress);

  el.previewMergedBtn.addEventListener("click", () => {
    if (!state.mergedResult) return;
    openPreview(
      state.mergedResult.pdf_name,
      state.mergedResult.preview_url,
      state.mergedResult.download_url,
      state.mergedResult.pdf_name
    );
  });

  el.optMerge.addEventListener("change", () => {
    el.mergeNameWrapper.hidden = !el.optMerge.checked;
  });

  el.fileInput.addEventListener("change", (e) => {
    addFiles(e.target.files);
    el.fileInput.value = "";
  });

  ["dragenter", "dragover"].forEach((evtName) => {
    el.dropzone.addEventListener(evtName, (e) => {
      e.preventDefault();
      e.stopPropagation();
      el.dropzone.classList.add("is-dragover");
    });
  });

  ["dragleave", "drop"].forEach((evtName) => {
    el.dropzone.addEventListener(evtName, (e) => {
      e.preventDefault();
      e.stopPropagation();
      el.dropzone.classList.remove("is-dragover");
    });
  });

  el.dropzone.addEventListener("drop", (e) => {
    if (e.dataTransfer && e.dataTransfer.files) {
      addFiles(e.dataTransfer.files);
    }
  });

  el.modalCloseBtn.addEventListener("click", closePreview);
  el.previewModal.addEventListener("click", (e) => {
    if (e.target === el.previewModal) {
      closePreview();
    }
  });
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && !el.previewModal.hidden) {
      closePreview();
    }
  });

  syncThemeUI();
  renderQueue();
  loadEngineStatus();
})();
