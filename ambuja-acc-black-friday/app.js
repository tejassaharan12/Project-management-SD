(() => {
  "use strict";

  const CFG = Object.assign(
    { apiUrl: "", apiHeaders: {}, offerEndsAt: "", maxFileMB: 10, resizeMaxPx: 2000 },
    window.CAMPAIGN_CONFIG || {}
  );

  const $ = (s, r = document) => r.querySelector(s);
  const $$ = (s, r = document) => Array.from(r.querySelectorAll(s));

  const form = $("#entry-form");
  const submitBtn = $("#submit");
  const statusEl = $("#form-status");
  const success = $("#success");
  const fileInput = $("#bill");
  const drop = $("#drop");
  const preview = $(".drop__preview", drop);
  const emptyState = $(".drop__empty", drop);
  const qty = $("#quantity");

  $("#year").textContent = new Date().getFullYear();

  /* ---------------- Countdown ---------------- */
  (function countdown() {
    const end = CFG.offerEndsAt ? new Date(CFG.offerEndsAt).getTime() : NaN;
    const box = $("#countdown");
    if (!box || Number.isNaN(end)) return;
    const cells = { d: $('[data-cd="d"]'), h: $('[data-cd="h"]'), m: $('[data-cd="m"]'), s: $('[data-cd="s"]') };
    const pad = (n) => String(n).padStart(2, "0");
    const tick = () => {
      const diff = end - Date.now();
      if (diff <= 0) { box.hidden = true; clearInterval(t); return; }
      const s = Math.floor(diff / 1000);
      cells.d.textContent = pad(Math.floor(s / 86400));
      cells.h.textContent = pad(Math.floor((s % 86400) / 3600));
      cells.m.textContent = pad(Math.floor((s % 3600) / 60));
      cells.s.textContent = pad(s % 60);
      box.hidden = false;
    };
    const t = setInterval(tick, 1000);
    tick();
  })();

  /* ---------------- Validation ---------------- */
  const rules = {
    name: (v) => {
      v = v.trim();
      if (!v) return "Please enter your name.";
      if (v.length < 2) return "Name looks too short.";
      if (!/^[\p{L} .'-]+$/u.test(v)) return "Use letters only.";
    },
    phone: (v) => {
      if (!v) return "Please enter your phone number.";
      if (!/^[6-9]\d{9}$/.test(v)) return "Enter a valid 10-digit Indian mobile number.";
    },
    product: (v) => { if (!v) return "Please select the product you purchased."; },
    quantity: (v) => {
      const n = Number(v);
      if (!v) return "Enter number of bags.";
      if (!Number.isInteger(n) || n < 1) return "Quantity must be at least 1.";
      if (n > 9999) return "Quantity looks too high.";
    },
    billNo: (v) => {
      v = v.trim();
      if (!v) return "Please enter your bill number.";
      if (!/^[A-Za-z0-9\-\/ #._]{2,40}$/.test(v)) return "Use letters, numbers, - or / only.";
    },
    bill: () => {
      if (!selectedFile) return "Please upload a photo of your bill.";
    },
    terms: (_, el) => { if (!el.checked) return "Please accept the Terms & Conditions."; },
  };

  function setError(name, msg) {
    const err = $(`.field__error[data-for="${name}"]`);
    const field = err && err.closest(".field");
    if (!err) return;
    err.textContent = msg || "";
    field.classList.toggle("is-invalid", !!msg);
    const input = form.elements[name];
    if (input && input.setAttribute) input.setAttribute("aria-invalid", msg ? "true" : "false");
  }

  function validate(name) {
    const el = form.elements[name];
    const msg = rules[name](el ? el.value : "", el);
    setError(name, msg);
    return !msg;
  }

  // Validate on blur, clear on input once touched
  Object.keys(rules).forEach((name) => {
    const el = form.elements[name];
    if (!el || name === "bill") return;
    el.addEventListener("blur", () => { el.dataset.touched = "1"; validate(name); });
    el.addEventListener(el.type === "checkbox" || el.tagName === "SELECT" ? "change" : "input", () => {
      if (el.dataset.touched || el.type === "checkbox" || el.tagName === "SELECT") validate(name);
    });
  });

  // Phone: digits only, strip +91/0 if pasted
  $("#phone").addEventListener("input", (e) => {
    let v = e.target.value.replace(/\D/g, "");
    if (v.length > 10 && v.startsWith("91")) v = v.slice(2);
    if (v.length > 10 && v.startsWith("0")) v = v.slice(1);
    e.target.value = v.slice(0, 10);
  });

  // Quantity stepper
  $$(".stepper__btn").forEach((b) =>
    b.addEventListener("click", () => {
      const n = Math.max(1, Math.min(9999, (parseInt(qty.value, 10) || 0) + Number(b.dataset.step)));
      qty.value = n;
      qty.dataset.touched = "1";
      validate("quantity");
    })
  );
  qty.addEventListener("input", () => { qty.value = qty.value.replace(/\D/g, "").slice(0, 4); });

  /* ---------------- File upload ---------------- */
  let selectedFile = null;
  const ACCEPT = /^(image\/(jpeg|png|webp|heic|heif)|application\/pdf)$/;
  const fmtSize = (b) => (b < 1024 * 1024 ? `${Math.round(b / 1024)} KB` : `${(b / 1024 / 1024).toFixed(1)} MB`);
  const PDF_ICON =
    "data:image/svg+xml;utf8," +
    encodeURIComponent('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="#f6c445" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="M14 3H6a1 1 0 00-1 1v16a1 1 0 001 1h12a1 1 0 001-1V8z"/><path d="M14 3v5h5"/><text x="12" y="17" font-size="5" text-anchor="middle" fill="#f6c445" stroke="none" font-family="sans-serif" font-weight="700">PDF</text></svg>');

  async function handleFile(file) {
    if (!file) return;
    const isHeic = /\.(heic|heif)$/i.test(file.name);
    if (!ACCEPT.test(file.type) && !isHeic) {
      setError("bill", "Unsupported file. Upload a JPG, PNG, WEBP or PDF.");
      return;
    }
    if (file.size > CFG.maxFileMB * 1024 * 1024) {
      setError("bill", `File is too large. Max ${CFG.maxFileMB} MB.`);
      return;
    }
    setError("bill", "");

    let out = file;
    if (/^image\/(jpeg|png|webp)$/.test(file.type) && CFG.resizeMaxPx > 0) {
      try { out = await downscale(file, CFG.resizeMaxPx); } catch (_) { out = file; }
    }
    selectedFile = out;

    const img = $("img", preview);
    if (out.type.startsWith("image/") && !isHeic) {
      if (img.dataset.url) URL.revokeObjectURL(img.dataset.url);
      img.dataset.url = URL.createObjectURL(out);
      img.src = img.dataset.url;
      img.classList.remove("is-pdf");
    } else {
      img.src = PDF_ICON;
      img.classList.add("is-pdf");
    }
    $(".drop__filename", preview).textContent = file.name;
    $(".drop__filesize", preview).textContent = fmtSize(out.size) + (out !== file ? " · optimised" : "");
    preview.hidden = false;
    emptyState.hidden = true;
    drop.classList.add("has-file");
  }

  function clearFile() {
    selectedFile = null;
    fileInput.value = "";
    const img = $("img", preview);
    if (img.dataset.url) { URL.revokeObjectURL(img.dataset.url); delete img.dataset.url; }
    img.removeAttribute("src");
    preview.hidden = true;
    emptyState.hidden = false;
    drop.classList.remove("has-file");
  }

  // Resize big phone photos before upload. Keeps text legible (JPEG q=0.85).
  function downscale(file, maxPx) {
    return new Promise((resolve, reject) => {
      const img = new Image();
      const url = URL.createObjectURL(file);
      img.onload = () => {
        URL.revokeObjectURL(url);
        const scale = Math.min(1, maxPx / Math.max(img.naturalWidth, img.naturalHeight));
        if (scale === 1 && file.size < 1.5 * 1024 * 1024) return resolve(file);
        const c = document.createElement("canvas");
        c.width = Math.round(img.naturalWidth * scale);
        c.height = Math.round(img.naturalHeight * scale);
        const ctx = c.getContext("2d");
        ctx.fillStyle = "#fff";
        ctx.fillRect(0, 0, c.width, c.height);
        ctx.drawImage(img, 0, 0, c.width, c.height);
        c.toBlob(
          (blob) => {
            if (!blob || blob.size >= file.size) return resolve(file);
            const name = file.name.replace(/\.\w+$/, "") + ".jpg";
            resolve(new File([blob], name, { type: "image/jpeg", lastModified: Date.now() }));
          },
          "image/jpeg",
          0.85
        );
      };
      img.onerror = () => { URL.revokeObjectURL(url); reject(new Error("decode")); };
      img.src = url;
    });
  }

  fileInput.addEventListener("change", () => handleFile(fileInput.files[0]));
  $(".drop__remove", drop).addEventListener("click", (e) => {
    e.preventDefault();
    e.stopPropagation();
    clearFile();
    fileInput.focus();
  });
  ["dragenter", "dragover"].forEach((ev) =>
    drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add("is-drag"); })
  );
  ["dragleave", "drop"].forEach((ev) =>
    drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove("is-drag"); })
  );
  drop.addEventListener("drop", (e) => handleFile(e.dataTransfer.files[0]));

  /* ---------------- Submit ---------------- */
  const makeRef = () => "BF" + Date.now().toString(36).toUpperCase().slice(-6) + Math.random().toString(36).slice(2, 5).toUpperCase();

  form.addEventListener("submit", async (e) => {
    e.preventDefault();
    statusEl.textContent = "";

    const results = Object.keys(rules).map((n) => [n, validate(n)]);
    const firstBad = results.find(([, ok]) => !ok);
    if (firstBad) {
      const el = form.elements[firstBad[0]];
      (el && el.focus ? el : fileInput).focus({ preventScroll: true });
      (el || drop).closest(".field").scrollIntoView({ behavior: "smooth", block: "center" });
      return;
    }
    if (form.elements.company.value) return; // honeypot

    const data = new FormData();
    data.append("name", form.elements.name.value.trim());
    data.append("phone", form.elements.phone.value);
    data.append("product", form.elements.product.value);
    data.append("quantity", form.elements.quantity.value);
    data.append("billNo", form.elements.billNo.value.trim());
    data.append("bill", selectedFile, selectedFile.name);
    data.append("submittedAt", new Date().toISOString());
    data.append("source", location.href);

    setLoading(true);
    try {
      let ref;
      if (CFG.apiUrl) {
        const res = await fetch(CFG.apiUrl, { method: "POST", body: data, headers: CFG.apiHeaders });
        const body = await res.json().catch(() => ({}));
        if (!res.ok) throw new Error(body.message || `Request failed (${res.status})`);
        ref = body.referenceId || body.id || makeRef();
      } else {
        await new Promise((r) => setTimeout(r, 1200)); // demo mode
        ref = makeRef();
        console.info("[demo] Entry payload:", Object.fromEntries(data.entries()));
      }
      showSuccess(ref);
    } catch (err) {
      statusEl.textContent = navigator.onLine
        ? `Couldn't submit: ${err.message}. Please try again.`
        : "You appear to be offline. Check your connection and try again.";
    } finally {
      setLoading(false);
    }
  });

  function setLoading(on) {
    submitBtn.disabled = on;
    submitBtn.classList.toggle("is-loading", on);
    $(".btn__label", submitBtn).textContent = on ? "Submitting…" : "Submit entry";
  }

  function showSuccess(ref) {
    $("[data-success-name]").textContent = form.elements.name.value.trim().split(" ")[0];
    $("[data-success-phone]").textContent = "+91 " + form.elements.phone.value.replace(/(\d{5})(\d{5})/, "$1 $2");
    $("[data-success-ref]").textContent = ref;
    form.hidden = true;
    success.hidden = false;
    success.focus({ preventScroll: true });
    success.closest(".card").scrollIntoView({ behavior: "smooth", block: "center" });
  }

  $("#another").addEventListener("click", () => {
    // Keep name + phone, reset purchase details
    ["product", "quantity", "billNo"].forEach((n) => { form.elements[n].value = ""; delete form.elements[n].dataset.touched; });
    clearFile();
    success.hidden = true;
    form.hidden = false;
    form.elements.product.focus();
  });

  /* ---------------- T&C link opens accordion ---------------- */
  $$("[data-open-terms]").forEach((b) =>
    b.addEventListener("click", (e) => {
      e.preventDefault();
      const acc = $(".accordion");
      acc.open = true;
      $("#terms-section").scrollIntoView({ behavior: "smooth", block: "start" });
    })
  );

  /* ---------------- Sticky mobile CTA ---------------- */
  const sticky = $("#sticky-cta");
  if ("IntersectionObserver" in window && sticky) {
    const hideWhen = [$("#participate"), $(".hero__cta")];
    const visible = new Set();
    const io = new IntersectionObserver((entries) => {
      entries.forEach((en) => (en.isIntersecting ? visible.add(en.target) : visible.delete(en.target)));
      sticky.classList.toggle("is-hidden", visible.size > 0);
    }, { threshold: 0.05 });
    hideWhen.forEach((el) => el && io.observe(el));
  }
})();
