/* PaperFlow — client-side glue */
(function () {
    "use strict";

    const dropzone     = document.getElementById("dropzone");
    const fileInput    = document.getElementById("file-input");
    const filePanel    = document.getElementById("file-panel");
    const fpName       = document.getElementById("fp-name");
    const fpSize       = document.getElementById("fp-size");
    const fpIcon       = document.getElementById("fp-icon");
    const fpRemove     = document.getElementById("fp-remove");
    const convertBtn   = document.getElementById("convert-btn");
    const resultPanel  = document.getElementById("result-panel");
    const downloadLink = document.getElementById("download-link");
    const restartBtn   = document.getElementById("restart-btn");
    const errorPanel   = document.getElementById("error-panel");
    const errMsg       = document.getElementById("err-msg");
    const errDismiss   = document.getElementById("err-dismiss");
    const acceptHint   = document.getElementById("dz-accept-hint");
    const modeButtons  = document.querySelectorAll(".mode-card");

    let mode = "word2pdf";          // current direction
    let selectedFile = null;        // File object

    const ACCEPT = {
        word2pdf: { exts: [".docx", ".doc"], hint: "Accepted: .docx, .doc" },
        pdf2word: { exts: [".pdf"],          hint: "Accepted: .pdf" },
    };

    // ---------- Mode picker ----------
    modeButtons.forEach(btn => {
        btn.addEventListener("click", () => {
            modeButtons.forEach(b => b.classList.remove("active"));
            btn.classList.add("active");
            mode = btn.dataset.mode;
            acceptHint.textContent = ACCEPT[mode].hint;
            // If a previously-selected file no longer matches, clear it.
            if (selectedFile && !extAllowed(selectedFile.name)) {
                clearFile();
            }
        });
    });

    // ---------- File picking ----------
    dropzone.addEventListener("click", () => fileInput.click());
    dropzone.addEventListener("keydown", (e) => {
        if (e.key === "Enter" || e.key === " ") { e.preventDefault(); fileInput.click(); }
    });
    fileInput.addEventListener("change", (e) => {
        const f = e.target.files && e.target.files[0];
        if (f) handleFile(f);
        // Reset value so picking the same file twice still fires change.
        fileInput.value = "";
    });

    // ---------- Drag & drop ----------
    ["dragenter", "dragover"].forEach(ev =>
        dropzone.addEventListener(ev, (e) => {
            e.preventDefault(); e.stopPropagation();
            dropzone.classList.add("dragover");
        })
    );
    ["dragleave", "drop"].forEach(ev =>
        dropzone.addEventListener(ev, (e) => {
            e.preventDefault(); e.stopPropagation();
            dropzone.classList.remove("dragover");
        })
    );
    dropzone.addEventListener("drop", (e) => {
        const f = e.dataTransfer.files && e.dataTransfer.files[0];
        if (f) handleFile(f);
    });

    // Block default browser behavior of opening dropped files outside the zone.
    window.addEventListener("dragover", (e) => e.preventDefault());
    window.addEventListener("drop",     (e) => e.preventDefault());

    // ---------- Remove / restart ----------
    fpRemove.addEventListener("click", clearFile);
    restartBtn.addEventListener("click", () => {
        resultPanel.classList.add("hidden");
        clearFile();
        dropzone.scrollIntoView({ behavior: "smooth", block: "center" });
    });
    errDismiss.addEventListener("click", () => errorPanel.classList.add("hidden"));

    // ---------- Convert ----------
    convertBtn.addEventListener("click", async () => {
        if (!selectedFile) return;
        hideError();

        const fd = new FormData();
        fd.append("file", selectedFile);
        fd.append("mode", mode);

        setLoading(true);
        try {
            const res  = await fetch("/api/convert", { method: "POST", body: fd });
            const data = await res.json().catch(() => ({}));

            if (!res.ok || !data.ok) {
                throw new Error(data.error || `Server returned ${res.status}`);
            }

            // Wire up the download URL and reveal the result panel.
            downloadLink.href     = `/download/${data.job_id}`;
            downloadLink.download = data.filename;
            document.getElementById("result-title").textContent = "Conversion complete";
            document.getElementById("result-sub").textContent =
                `${data.filename} · ${formatBytes(data.size_bytes)}`;

            filePanel.classList.add("hidden");
            resultPanel.classList.remove("hidden");
            resultPanel.scrollIntoView({ behavior: "smooth", block: "center" });

            // Auto-trigger the download once.
            setTimeout(() => downloadLink.click(), 350);
        } catch (err) {
            showError(err.message || String(err));
        } finally {
            setLoading(false);
        }
    });

    // ---------- Helpers ----------
    function handleFile(file) {
        hideError();
        if (!extAllowed(file.name)) {
            showError(`This file isn't supported in ${pretty(mode)} mode. Expected: ${ACCEPT[mode].exts.join(", ")}`);
            return;
        }
        selectedFile = file;
        fpName.textContent = file.name;
        fpSize.textContent = formatBytes(file.size);
        fpIcon.textContent = isPdf(file.name) ? "📕" : "📘";
        filePanel.classList.remove("hidden");
        resultPanel.classList.add("hidden");
        filePanel.scrollIntoView({ behavior: "smooth", block: "center" });
    }

    function clearFile() {
        selectedFile = null;
        filePanel.classList.add("hidden");
    }

    function extAllowed(name) {
        const lower = name.toLowerCase();
        return ACCEPT[mode].exts.some(ext => lower.endsWith(ext));
    }

    function isPdf(name) { return name.toLowerCase().endsWith(".pdf"); }
    function pretty(m)   { return m === "word2pdf" ? "Word→PDF" : "PDF→Word"; }

    function setLoading(on) {
        convertBtn.classList.toggle("loading", on);
        convertBtn.disabled = on;
        convertBtn.querySelector(".btn-text").textContent = on ? "Converting" : "Convert";
    }

    function showError(msg) {
        errMsg.textContent = msg;
        errorPanel.classList.remove("hidden");
        errorPanel.scrollIntoView({ behavior: "smooth", block: "center" });
    }
    function hideError() { errorPanel.classList.add("hidden"); }

    function formatBytes(n) {
        if (!Number.isFinite(n)) return "—";
        const u = ["B", "KB", "MB", "GB"];
        let i = 0;
        while (n >= 1024 && i < u.length - 1) { n /= 1024; i++; }
        return `${n.toFixed(n >= 10 || i === 0 ? 0 : 1)} ${u[i]}`;
    }
})();
