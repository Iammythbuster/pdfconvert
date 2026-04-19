/* PaperFlow — client-side glue
 *
 * Three workflows live in the page at once; only one is visible at a time.
 *   - "single"  → word2pdf, pdf2word, excel2pdf, ppt2pdf
 *   - "merge"   → multi-file PDF combine with drag-to-reorder
 *   - "split"   → one PDF + custom page ranges OR every-page mode
 */
(function () {
    "use strict";

    // ----- Tool definitions ------------------------------------------------
    const TOOLS = {
        word2pdf:  { workflow: "single", exts: [".docx", ".doc"],                   hint: "Accepted: .docx, .doc",                icon: "📘", label: "Word→PDF" },
        pdf2word:  { workflow: "single", exts: [".pdf"],                            hint: "Accepted: .pdf",                       icon: "📕", label: "PDF→Word" },
        excel2pdf: { workflow: "single", exts: [".xlsx", ".xls", ".xlsm", ".xlsb", ".csv"], hint: "Accepted: .xlsx, .xls, .xlsm, .xlsb, .csv", icon: "📗", label: "Excel→PDF" },
        ppt2pdf:   { workflow: "single", exts: [".pptx", ".ppt", ".pptm"],          hint: "Accepted: .pptx, .ppt, .pptm",         icon: "📙", label: "PowerPoint→PDF" },
        merge:     { workflow: "merge",  exts: [".pdf"],                            hint: "Accepted: .pdf (pick 2+)",             icon: "📄", label: "Merge PDFs" },
        split:     { workflow: "split",  exts: [".pdf"],                            hint: "Accepted: .pdf",                       icon: "📕", label: "Split PDF" },
    };

    let currentTool = "word2pdf";

    // ----- DOM -------------------------------------------------------------
    const tiles = document.querySelectorAll(".tool-card");
    const workflows = {
        single: document.getElementById("workflow-single"),
        merge:  document.getElementById("workflow-merge"),
        split:  document.getElementById("workflow-split"),
    };

    // Single workflow
    const dz       = document.getElementById("dropzone");
    const fileInp  = document.getElementById("file-input");
    const fp       = document.getElementById("file-panel");
    const fpName   = document.getElementById("fp-name");
    const fpSize   = document.getElementById("fp-size");
    const fpIcon   = document.getElementById("fp-icon");
    const fpRemove = document.getElementById("fp-remove");
    const convertBtn = document.getElementById("convert-btn");
    const acceptHint = document.getElementById("dz-accept-hint");

    // Merge workflow
    const dzMerge   = document.getElementById("dropzone-merge");
    const fileInpM  = document.getElementById("file-input-merge");
    const mergeList = document.getElementById("merge-list");
    const mergeBtn  = document.getElementById("merge-btn");

    // Split workflow
    const dzSplit    = document.getElementById("dropzone-split");
    const fileInpS   = document.getElementById("file-input-split");
    const splitPanel = document.getElementById("split-panel");
    const splitName  = document.getElementById("split-name");
    const splitSize  = document.getElementById("split-size");
    const splitRemove= document.getElementById("split-remove");
    const splitRanges= document.getElementById("split-ranges");
    const splitBtn   = document.getElementById("split-btn");

    // Shared
    const resultPanel  = document.getElementById("result-panel");
    const downloadLink = document.getElementById("download-link");
    const restartBtn   = document.getElementById("restart-btn");
    const errorPanel   = document.getElementById("error-panel");
    const errMsg       = document.getElementById("err-msg");
    const errDismiss   = document.getElementById("err-dismiss");

    // Per-workflow state
    let singleFile = null;        // File
    let mergeFiles = [];          // File[]
    let splitFile  = null;        // File

    // ----- Tool selection --------------------------------------------------
    tiles.forEach(tile => {
        tile.addEventListener("click", () => {
            tiles.forEach(t => t.classList.remove("active"));
            tile.classList.add("active");
            switchTool(tile.dataset.tool);
        });
    });

    function switchTool(name) {
        currentTool = name;
        const tool = TOOLS[name];
        // hide all workflows, show the one for this tool
        Object.values(workflows).forEach(w => w.classList.add("hidden"));
        workflows[tool.workflow].classList.remove("hidden");
        // reset state
        hideResult(); hideError();
        clearSingle(); clearMerge(); clearSplit();
        if (tool.workflow === "single") {
            acceptHint.textContent = tool.hint;
            // restrict picker to the tool's accepted extensions
            fileInp.setAttribute("accept", tool.exts.join(","));
        }
    }

    // ----- Generic dropzone wiring ----------------------------------------
    function wireDropzone(zone, onFiles, multiple = false) {
        zone.addEventListener("click", () => {
            if (multiple) fileInpM.click();
            else if (zone === dzSplit) fileInpS.click();
            else fileInp.click();
        });
        zone.addEventListener("keydown", e => {
            if (e.key === "Enter" || e.key === " ") { e.preventDefault(); zone.click(); }
        });
        ["dragenter","dragover"].forEach(ev =>
            zone.addEventListener(ev, e => { e.preventDefault(); e.stopPropagation(); zone.classList.add("dragover"); }));
        ["dragleave","drop"].forEach(ev =>
            zone.addEventListener(ev, e => { e.preventDefault(); e.stopPropagation(); zone.classList.remove("dragover"); }));
        zone.addEventListener("drop", e => {
            const files = Array.from(e.dataTransfer.files || []);
            if (files.length) onFiles(multiple ? files : files.slice(0, 1));
        });
    }
    wireDropzone(dz,      files => handleSingle(files[0]));
    wireDropzone(dzMerge, files => addMergeFiles(files), true);
    wireDropzone(dzSplit, files => handleSplit(files[0]));

    fileInp.addEventListener("change",  e => { const f = e.target.files[0]; if (f) handleSingle(f); fileInp.value = ""; });
    fileInpM.addEventListener("change", e => { addMergeFiles(Array.from(e.target.files||[])); fileInpM.value = ""; });
    fileInpS.addEventListener("change", e => { const f = e.target.files[0]; if (f) handleSplit(f); fileInpS.value = ""; });

    // Block the browser from opening dropped files outside any zone
    window.addEventListener("dragover", e => e.preventDefault());
    window.addEventListener("drop",     e => e.preventDefault());

    // ====== Single workflow ===============================================
    function handleSingle(file) {
        hideError();
        if (!extAllowed(file.name, currentTool)) {
            return showError(`Wrong file type for ${TOOLS[currentTool].label}. Expected: ${TOOLS[currentTool].exts.join(", ")}`);
        }
        singleFile = file;
        fpName.textContent = file.name;
        fpSize.textContent = fmtBytes(file.size);
        fpIcon.textContent = TOOLS[currentTool].icon;
        fp.classList.remove("hidden");
        hideResult();
        fp.scrollIntoView({ behavior: "smooth", block: "center" });
    }
    function clearSingle() { singleFile = null; fp.classList.add("hidden"); }
    fpRemove.addEventListener("click", clearSingle);

    convertBtn.addEventListener("click", async () => {
        if (!singleFile) return;
        hideError();
        const fd = new FormData();
        fd.append("file", singleFile);
        fd.append("mode", currentTool);
        await runJob("/api/convert", fd, convertBtn, "Convert");
    });

    // ====== Merge workflow ================================================
    function addMergeFiles(files) {
        hideError();
        const fresh = files.filter(f => f.name.toLowerCase().endsWith(".pdf"));
        if (fresh.length !== files.length) {
            showError("Merge only accepts .pdf files. Non-PDFs were skipped.");
        }
        // Dedupe by name+size+lastModified to avoid the same file twice
        for (const f of fresh) {
            const key = `${f.name}|${f.size}|${f.lastModified}`;
            if (!mergeFiles.some(x => `${x.name}|${x.size}|${x.lastModified}` === key)) {
                mergeFiles.push(f);
            }
        }
        renderMergeList();
    }
    function clearMerge() {
        mergeFiles = [];
        renderMergeList();
    }
    function renderMergeList() {
        mergeList.innerHTML = "";
        mergeFiles.forEach((f, idx) => {
            const li = document.createElement("li");
            li.className = "merge-item";
            li.draggable = true;
            li.dataset.index = String(idx);
            li.innerHTML = `
                <span class="mi-handle" aria-hidden="true">⋮⋮</span>
                <span class="mi-num">${idx + 1}</span>
                <span class="mi-name" title="${escapeHtml(f.name)}">${escapeHtml(f.name)}</span>
                <span class="mi-size">${fmtBytes(f.size)}</span>
                <button class="mi-remove" title="Remove">✕</button>
            `;
            li.querySelector(".mi-remove").addEventListener("click", e => {
                e.stopPropagation();
                mergeFiles.splice(idx, 1);
                renderMergeList();
            });
            wireRowDrag(li);
            mergeList.appendChild(li);
        });
        mergeBtn.classList.toggle("hidden", mergeFiles.length < 2);
    }

    // Drag-to-reorder for merge list
    let dragSrcIdx = null;
    function wireRowDrag(li) {
        li.addEventListener("dragstart", e => {
            dragSrcIdx = Number(li.dataset.index);
            li.classList.add("dragging");
            e.dataTransfer.effectAllowed = "move";
            // Firefox needs data set for drag to start
            try { e.dataTransfer.setData("text/plain", String(dragSrcIdx)); } catch(_) {}
        });
        li.addEventListener("dragend", () => {
            li.classList.remove("dragging");
            mergeList.querySelectorAll(".drop-target").forEach(x => x.classList.remove("drop-target"));
        });
        li.addEventListener("dragover", e => {
            e.preventDefault();
            e.dataTransfer.dropEffect = "move";
            li.classList.add("drop-target");
        });
        li.addEventListener("dragleave", () => li.classList.remove("drop-target"));
        li.addEventListener("drop", e => {
            e.preventDefault();
            li.classList.remove("drop-target");
            const dst = Number(li.dataset.index);
            if (dragSrcIdx === null || dragSrcIdx === dst) return;
            const [moved] = mergeFiles.splice(dragSrcIdx, 1);
            mergeFiles.splice(dst, 0, moved);
            dragSrcIdx = null;
            renderMergeList();
        });
    }

    mergeBtn.addEventListener("click", async () => {
        if (mergeFiles.length < 2) return;
        hideError();
        const fd = new FormData();
        for (const f of mergeFiles) fd.append("files", f);
        await runJob("/api/merge", fd, mergeBtn, "Merge PDFs");
    });

    // ====== Split workflow ================================================
    function handleSplit(file) {
        hideError();
        if (!file.name.toLowerCase().endsWith(".pdf")) {
            return showError("Split requires a .pdf file.");
        }
        splitFile = file;
        splitName.textContent = file.name;
        splitSize.textContent = fmtBytes(file.size);
        splitPanel.classList.remove("hidden");
        hideResult();
        splitPanel.scrollIntoView({ behavior: "smooth", block: "center" });
    }
    function clearSplit() {
        splitFile = null;
        splitPanel.classList.add("hidden");
        splitRanges.value = "";
        const r = document.querySelector('input[name="split-mode"][value="ranges"]');
        if (r) r.checked = true;
        splitRanges.disabled = false;
    }
    splitRemove.addEventListener("click", clearSplit);

    document.querySelectorAll('input[name="split-mode"]').forEach(r => {
        r.addEventListener("change", () => {
            const ind = document.querySelector('input[name="split-mode"][value="individual"]').checked;
            splitRanges.disabled = ind;
            if (ind) splitRanges.value = "";
        });
    });

    splitBtn.addEventListener("click", async () => {
        if (!splitFile) return;
        hideError();
        const ind = document.querySelector('input[name="split-mode"][value="individual"]').checked;
        const ranges = splitRanges.value.trim();
        if (!ind && !ranges) return showError('Enter page ranges like "1-3, 5, 7-10".');
        const fd = new FormData();
        fd.append("file", splitFile);
        fd.append("individual", ind ? "true" : "false");
        fd.append("ranges", ranges);
        await runJob("/api/split", fd, splitBtn, "Split PDF");
    });

    // ====== Shared submit -------------------------------------------------
    async function runJob(url, fd, btn, label) {
        setLoading(btn, true, label);
        try {
            const res = await fetch(url, { method: "POST", body: fd });
            const data = await res.json().catch(() => ({}));
            if (!res.ok || !data.ok) throw new Error(data.error || `Server returned ${res.status}`);
            showResult(data);
        } catch (err) {
            showError(err.message || String(err));
        } finally {
            setLoading(btn, false, label);
        }
    }

    function showResult(data) {
        downloadLink.href     = `/download/${data.job_id}`;
        downloadLink.download = data.filename;
        document.getElementById("result-title").textContent = "Done";
        document.getElementById("result-sub").textContent =
            `${data.filename} · ${fmtBytes(data.size_bytes)}`;
        // Hide active workflow's input panels so result is clearly the focus
        fp.classList.add("hidden");
        splitPanel.classList.add("hidden");
        resultPanel.classList.remove("hidden");
        resultPanel.scrollIntoView({ behavior: "smooth", block: "center" });
        // Auto-trigger the download once
        setTimeout(() => downloadLink.click(), 350);
    }

    restartBtn.addEventListener("click", () => {
        hideResult();
        clearSingle(); clearMerge(); clearSplit();
        document.querySelector(".tool-card.active")?.scrollIntoView({ behavior: "smooth", block: "center" });
    });
    errDismiss.addEventListener("click", hideError);

    // ====== Helpers --------------------------------------------------------
    function setLoading(btn, on, label) {
        btn.classList.toggle("loading", on);
        btn.disabled = on;
        const t = btn.querySelector(".btn-text");
        if (t) t.textContent = on ? label.replace(/s?$/,"ing") : label; // "Convert"→"Converting", "Merge PDFs"→"Merging…"
    }
    function showError(msg) {
        errMsg.textContent = msg;
        errorPanel.classList.remove("hidden");
        errorPanel.scrollIntoView({ behavior: "smooth", block: "center" });
    }
    function hideError()  { errorPanel.classList.add("hidden"); }
    function hideResult() { resultPanel.classList.add("hidden"); }

    function extAllowed(name, tool) {
        const lower = name.toLowerCase();
        return TOOLS[tool].exts.some(e => lower.endsWith(e));
    }
    function fmtBytes(n) {
        if (!Number.isFinite(n)) return "—";
        const u = ["B","KB","MB","GB"]; let i = 0;
        while (n >= 1024 && i < u.length-1) { n /= 1024; i++; }
        return `${n.toFixed(n >= 10 || i === 0 ? 0 : 1)} ${u[i]}`;
    }
    function escapeHtml(s) {
        return s.replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
    }
})();
