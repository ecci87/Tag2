// Sample checks run in small batches after the grid is visible. Imported
// reports are explicitly marked as snapshots, separate from the live checks.
const checksMode = $("#sample-check-mode");
const checksFile = $("#sample-check-file");
const checksFilter = $("#sample-check-filter");
const checksPopover = $("#sample-check-details");
// A target belongs to this tab. Changing it starts a fresh editor session
// so delayed writes, history, and thumbnail caches cannot cross profiles.
checksMode.value = sessionStorage.getItem("tag2-target") || "";
const targetProfile = checksMode.value;
let checksSource = targetProfile;
state.maskEditor.latentDivider = ["zib", "zit"].includes(targetProfile) ? 8 : 16;
if (targetProfile === "mmh3i") state.maskEditor.latentBaseWidth = 1024;
$("#target-scope").textContent = targetProfile
  ? "Images inherit shared files until edited · Videos stay shared"
  : "Editing shared files";
// Selections live in this tab, never in the sample or in another user's session.
const captionVariants = new Map();
function profileFetch(resource, options) {
  const url = new URL(resource, location.href);
  if (targetProfile) url.searchParams.set("tag2_profile", targetProfile);
  if (captionVariants.size && /^\/api\/(?:caption|auto-caption|references|crop\/variant)/.test(url.pathname)) {
    const body = typeof options?.body === "string" ? JSON.parse(options.body) : {};
    const paths = body.paths || body.image_paths || body.media_paths ||
      [body.path || body.image_path || body.media_path || url.searchParams.get("path")];
    const chosen = paths.filter(path => captionVariants.has(path)).map(path => [path, captionVariants.get(path)]);
    if (chosen.length) {
      const headers = new Headers(options?.headers);
      headers.set("X-Tag2-Variants", encodeURIComponent(JSON.stringify(Object.fromEntries(chosen))));
      options = {...options, headers};
    }
  }
  return fetch(url, options);
}
checksMode.onchange = async () => {
  const next = checksMode.value;
  checksMode.value = targetProfile;
  if (state.maskEditor.active || state.cropDirty || state.saving || state.autoCaptioning ||
      state.captionDraftPaths.size || state.aiRegionPicker.loading || state.metadataSaving ||
      state.uploadQueueCurrentJob || state.uploadQueue.length || state.aiRegionPicker.currentJob) {
    showErrorToast("Finish pending edits and close the mask editor before switching targets.");
    return;
  }
  if (!await savePendingMetadataChangesBeforeContextChange()) return;
  sessionStorage.setItem("tag2-target", next);
  if (state.folder) sessionStorage.setItem("tag2-switch-folder", state.folder);
  if (state.selectedPaths.size === 1) sessionStorage.setItem("tag2-switch-image", [...state.selectedPaths][0]);
  location.reload();
};
const reportButton = $("#sample-report-btn");
let checksSnapshot = new Map();
let checksPending = new Set();
let checksWorker = null;
let checksTimer = 0;
let checksAnchor = null;
let checksPinned = false;

// Same six PDD levels as AI Toolkit's minimax_h3_schedule, without terminal zero.
const h3TrainingSigmas = [1, 0.9675236940383911, 0.8875485062599182, 0.75, 0.5327739119529724, 0.23200887441635132];

function allowedH3Levels(lo, hi) {
  const min = lo == null ? null : getMaskLatentNoiseWeights(lo).noiseScale;
  const max = hi == null ? null : getMaskLatentNoiseWeights(hi).noiseScale;
  const levels = h3TrainingSigmas.filter(s => (min == null || s + 1e-6 >= min) && (max == null || s - 1e-6 <= max));
  const target = min == null ? max : max == null ? min : (min + max) / 2;
  const nearest = h3TrainingSigmas.reduce((a,b) => Math.abs(a-target) <= Math.abs(b-target) ? a : b);
  const invalid = lo != null && hi != null && lo > hi;
  const active = invalid ? [] : levels.length ? levels : [nearest];
  return {levels, nearest, active, invalid, min, max};
}

// Min t and Max t are inclusive thresholds, not rounded timestep labels.
// The top sigma (1) is reachable only if Max t stays open.
const h3Thresholds = new Map();
function h3HeadBounds(i) {
  if (h3Thresholds.has(i)) return h3Thresholds.get(i);
  const sigma = h3TrainingSigmas[i];
  let minT = 999, maxT = 0;
  while (minT > 0 && getMaskLatentNoiseWeights(minT).noiseScale > sigma + 1e-6) minT--;
  while (maxT < 1000 && getMaskLatentNoiseWeights(maxT).noiseScale < sigma - 1e-6) maxT++;
  const bounds = {minT, maxT:maxT === 1000 ? null : maxT};
  h3Thresholds.set(i, bounds);
  return bounds;
}

function h3RangeForEditor() {
  const read = field => field.value === "" ? null : Number(field.value);
  return allowedH3Levels(read(metadataMinTInput), read(metadataMaxTInput));
}

function initHeadControls() {
  if (targetProfile !== "mmh3i") return;
  const first = $("#head-first"), last = $("#head-last");
  h3TrainingSigmas.forEach((sigma, i) => {
    const {minT, maxT} = h3HeadBounds(i);
    const label = "H" + i;
    for (const select of [first, last]) select.add(new Option(label, i));
    for (const id of ["head-range", "mask-head-picker"]) {
      const preview = id === "mask-head-picker";
      const chip = document.createElement(preview ? "button" : "span");
      chip.title = label + " · σ " + sigma.toFixed(5) + " · Min t ≤ " + minT +
        (maxT == null ? " · leave Max t blank" : " · Max t ≥ " + maxT) +
        (i ? " · H0 + offset H" + i : " · full noise");
      const value = document.createElement("small");
      value.textContent = sigma.toFixed(3);
      chip.append(label, value);
      if (preview) {
        chip.type = "button";
        chip.onclick = () => showH3NoiseLevel(i);
      }
      $("#" + id).append(chip);
    }
  });
  function setRange(a, b) {
    metadataMinTInput.value = b === 5 ? "" : h3HeadBounds(b).minT;
    metadataMaxTInput.value = a === 0 ? "" : h3HeadBounds(a).maxT;
    metadataMinTInput.dispatchEvent(new Event("input", {bubbles:true}));
    metadataMaxTInput.dispatchEvent(new Event("input", {bubbles:true}));
    updateProfileNoiseGuide();
  }
  first.onchange = () => setRange(+first.value, Math.max(+first.value, +last.value));
  last.onchange = () => setRange(Math.min(+first.value, +last.value), +last.value);
  $("#head-all").onclick = () => setRange(0, 5);
}
initHeadControls();

function updateTargetScope() {
  const img = state.selectedPaths.size === 1 && getMediaItem([...state.selectedPaths][0]);
  const overrides = img?.sampleCheck?.overrides;
  const scope = $("#target-scope");
  if (!targetProfile) scope.textContent = "Editing shared files";
  else if (img?.media_type === "video") scope.textContent = "Video annotations are shared";
  else if (!overrides) scope.textContent = "Images inherit shared files until edited · Videos stay shared";
  else if (!overrides.length) scope.textContent = "All annotations inherited · Save to override";
  else scope.textContent = "Overrides · " + overrides.join(", ") + (overrides.length < 3 ? " · Rest inherited" : "");
}

function updateProfileNoiseGuide() {
  updateTargetScope();
  const guide = $("#sample-noise-guide");
  guide.hidden = targetProfile !== "mmh3i" || state.selectedPaths.size !== 1 || getMediaItem([...state.selectedPaths][0])?.media_type !== "image";
  if (targetProfile === "mmh3i") updateH3PreviewGuide();
  if (guide.hidden) return;
  const {levels, nearest, active, invalid, min, max} = h3RangeForEditor();
  guide.classList.toggle("limited", levels.length < 2);
  $("#head-summary").textContent = invalid ? "Min t exceeds Max t" : levels.length
    ? "H3 · " + levels.length + " of 6 noise levels enabled"
    : "No match · fallback to H" + h3TrainingSigmas.indexOf(nearest);
  Array.from($("#head-range").children).forEach((el,i) =>
    el.classList.toggle("in-range", active.includes(h3TrainingSigmas[i])));
  const first = h3TrainingSigmas.indexOf(active[0]);
  const last = h3TrainingSigmas.indexOf(active[active.length - 1]);
  $("#head-first").selectedIndex = first;
  $("#head-last").selectedIndex = last;
  $("#head-next").textContent = levels.length < 2 ? "" :
    "Min t " + (h3HeadBounds(last).minT + 1) + " drops H" + last +
    " · Max t " + ((h3HeadBounds(first).maxT ?? 1000) - 1) + " drops H" + first;
  $("#head-bounds").textContent = "Min σ " + (min == null ? "open" : min.toFixed(4)) +
    " · Max σ " + (max == null ? "open" : max.toFixed(4));
  $("#head-note").textContent = "H0 is the base output. H1–H5 add offsets. Leave Max t blank for full noise.";
}

// Stable IDs match dataset_preflight.txt. A third value marks report-only checks.
const warningGroups = {
  "Noise and sampling": [
    ["noise-collapse", "Noise range collapse"], ["full-noise-excluded", "Full noise excluded"],
    ["clamped-timestep", "Noise bound out of range"], ["single-timestep", "Single timestep"],
    ["excluded-sample", "Excluded from training"], ["extreme-frequency", "Extreme sampling frequency"],
  ],
  "Masks": [
    ["constant-mask", "Single-color mask"], ["mask-size", "Mask size mismatch"], ["low-mask-contrast", "Low mask contrast"],
    ["mask-transparency", "Mask transparency"], ["unreadable-mask", "Unreadable mask"],
    ["shadowed-mask", "Competing masks"], ["mask-is-target", "Mask is also a target"],
    ["possible-mask-target", "Possible mask"], ["keyframe-masks", "Keyframe masks"],
    ["missing-mask", "Missing mask", true], ["near-empty-or-full", "Near-empty or full mask", true],
    ["shared-mask", "Shared mask", true], ["missing-alpha", "Missing alpha channel", true],
    ["unused-mask", "Unused mask", true], ["mask-buckets", "Mask without buckets", true],
  ],
  "Captions": [
    ["missing-caption", "Missing caption"], ["empty-caption", "Empty caption"], ["unreadable-caption", "Unreadable caption"],
    ["caption-encoding", "Caption encoding"], ["caption-choice", "Caption alternatives"],
    ["unused-dropout-caption", "Inactive dropout caption"], ["dropout-conflict", "Conflicting dropout fields", true],
    ["dropout-format", "Dropout caption format", true], ["unused-caption", "Unused caption", true],
  ],
  "Metadata": [
    ["invalid-metadata", "Invalid metadata"], ["metadata-name", "Misnamed metadata"],
    ["duplicate-key", "Duplicate metadata key"], ["unused-fields", "Unused fields"],
    ["unused-metadata", "Unused metadata", true], ["manifest-entry", "Invalid manifest entry", true],
  ],
  "Images and video": [
    ["unreadable-media", "Unreadable image"], ["wrong-format", "Wrong file extension"], ["skipped-format", "Unsupported format"],
    ["solid-image", "Single-color image"], ["image-mode", "Color conversion"], ["animated-image", "Animated image"],
    ["empty-video", "Empty video"], ["sample-unavailable", "Sample unavailable"],
    ["aspect-ratio", "Aspect ratio (separate AR badge)"],
    ["exif-rotation", "EXIF rotation", true], ["low-resolution", "Low resolution", true],
    ["video-timing", "Video timing", true], ["short-video", "Short video", true], ["duplicate-image", "Duplicate image", true],
    ["possibly-stale-latents", "Possibly stale latents", true], ["incomplete-check", "Incomplete check", true],
  ],
  "References": [
    ["invalid-reference", "Invalid reference"], ["picture-number", "Picture number"],
    ["missing-reference", "Missing reference", true], ["multiple-references", "Multiple references", true],
    ["self-reference", "Self-reference", true], ["shared-reference", "Shared reference", true],
    ["inpaint-alpha", "Missing inpaint alpha", true],
  ],
};
const warningCodes = new Map(Object.values(warningGroups).flat().map(([code, title]) => [title, code]));
let disabledWarnings = new Set();
const warningOptions = $("#warning-options");
const warningSearch = $("#warning-search");

function updateWarningSettings() {
  const query = warningSearch.value.trim().toLowerCase();
  const inputs = warningOptions.querySelectorAll("input");
  for (const section of warningOptions.children) {
    for (const label of section.querySelectorAll("label")) {
      label.hidden = ![section.firstChild.textContent, label.textContent, label.firstChild.value]
        .some(value => value.toLowerCase().includes(query));
    }
    section.hidden = !section.querySelector("label:not([hidden])");
  }
  $("#warning-count").textContent = Array.from(inputs).filter(input => input.checked).length + " of " + inputs.length + " enabled";
  $("#warnings-all").textContent = query ? "Enable matches" : "Enable all";
  $("#warnings-none").textContent = query ? "Disable matches" : "Disable all";
}

function fillWarningSettings() {
  warningSearch.value = "";
  warningOptions.replaceChildren();
  const known = new Set(warningCodes.values());
  const extra = new Map();
  for (const issues of checksSnapshot.values()) {
    for (const {code, title} of issues) if (!known.has(code)) extra.set(code, title);
  }
  for (const code of disabledWarnings) if (!known.has(code) && !extra.has(code)) extra.set(code, code);
  const groups = {...warningGroups};
  if (extra.size) groups["Other report warnings"] = Array.from(extra, ([code, title]) => [code, title, true]);
  for (const [group, entries] of Object.entries(groups)) {
    const section = document.createElement("section");
    const header = document.createElement("h4");
    header.textContent = group;
    section.append(header);
    for (const [code, title, reportOnly] of entries) {
      const label = document.createElement("label");
      const input = document.createElement("input");
      input.type = "checkbox";
      input.value = code;
      input.checked = !disabledWarnings.has(code);
      label.append(input, title);
      if (reportOnly) {
        const tag = document.createElement("small");
        tag.textContent = "TXT";
        label.append(tag);
      }
      section.append(label);
    }
    warningOptions.append(section);
  }
  updateWarningSettings();
  warningOptions.scrollTop = 0;
}
function readWarningSettings() {
  return Array.from(warningOptions.querySelectorAll("input:not(:checked)"), input => input.value);
}
function setMatchingWarnings(enabled) {
  for (const input of warningOptions.querySelectorAll("label:not([hidden]) input")) input.checked = enabled;
  updateWarningSettings();
}
warningOptions.onchange = updateWarningSettings;
warningSearch.oninput = updateWarningSettings;
$("#warnings-all").onclick = () => setMatchingWarnings(true);
$("#warnings-none").onclick = () => setMatchingWarnings(false);

function sampleIssues(image) {
  return allSampleIssues(image).filter(issue => !disabledWarnings.has(issue.code || warningCodes.get(issue.title)));
}

function allSampleIssues(image) {
  if (checksSource === "report") return checksSnapshot.get(image.path) || [];
  const result = image.sampleCheck;
  if (!result) return [];
  const issues = [...result.issues];
  if (image.media_type === "video" && image.has_mask) {
    issues.push({title: "Keyframe masks", message: "Weight uses a static .mask.png in AI Toolkit. Preserve has its own keyframes and requires train.preservation_teacher.", review: true});
  }
  const {min_t: lo, max_t: hi} = result;
  if (image.media_type !== "image" || result.excluded || (lo == null && hi == null)) return issues;
  if (checksSource !== "mmh3i") {
    if (lo === hi && ["zib", "zit"].includes(checksSource)) issues.push({
      title: "Single timestep", file: image.name + ".meta.json", review: true,
      message: "Min t and Max t are equal. Widen the range to train on more noise levels."
    });
    return issues;
  }
  const {levels, nearest} = allowedH3Levels(lo, hi);
  const file = image.name + ".meta.json";
  if (levels.length <= 1) {
    const sigma = levels[0] ?? nearest;
    const reason = levels.length ? "allows just one of six levels" : "matches no level, so training falls back to the nearest";
    issues.push({title: "Noise range collapse", file,
      message: `The range ${lo ?? "open"}–${hi ?? "open"} ${reason} (σ ${sigma.toFixed(5)}). Widen or clear the bounds.`});
  } else if (hi === 999) {
    issues.push({title: "Full noise excluded", file, review: true,
      message: "An explicit max_t of 999 excludes σ 1. Leave max_t blank to include full noise."});
  }
  return issues;
}

function closeSampleDetails() {
  checksAnchor?.setAttribute("aria-expanded", "false");
  checksAnchor = null;
  checksPinned = false;
  checksPopover.hidden = true;
}

function showSampleDetails(button, image, pinned) {
  closeSampleDetails();
  const issues = sampleIssues(image);
  if (!issues.length) return;
  checksAnchor = button;
  checksPinned = pinned;
  button.setAttribute("aria-expanded", "true");
  checksPopover.replaceChildren();
  function line(tag, text, cls = "") {
    const node = document.createElement(tag);
    node.className = cls;
    node.textContent = text;
    checksPopover.appendChild(node);
    return node;
  }
  const close = line("button", "×", "check-close");
  close.type = "button";
  close.setAttribute("aria-label", "Close details");
  close.onclick = closeSampleDetails;
  line("div", checksSource === "report" ? "AI Toolkit · Report snapshot" :
    checksSource === "mmh3i" && image.media_type === "image" ? "H3 Image · Live checks" : "Live checks", "check-source");
  line("strong", image.name, "check-name");
  for (const issue of issues.sort((a,b) => Number(!!a.review) - Number(!!b.review))) {
    line("div", issue.title, issue.review ? "check-title review" : "check-title");
    line("div", issue.message, "check-message");
    if (issue.file && issue.file !== image.name) line("div", issue.file, "check-filename");
  }
  const open = line("button", "Open sample", "check-open");
  if (checksSource !== "report" && issues.some(i => i.repair)) {
    const fix = line("button", "Fix this sample…", "check-open");
    fix.type = "button";
    fix.onclick = () => reviewSampleFixes([image]);
  }
  open.type = "button";
  open.onclick = async () => {
    closeSampleDetails();
    const index = state.images.indexOf(image);
    if (index < 0) return;
    await handleThumbClick(index, {});
    if (state.selectedPaths.has(image.path) && issues.some(i => i.file?.endsWith(".meta.json"))) {
      setActiveRightPanelTab("metadata");
    }
  };
  checksPopover.hidden = false;
  const rect = button.getBoundingClientRect();
  const {offsetWidth: w, offsetHeight: h} = checksPopover;
  const cellRect = button.closest(".thumb-cell").getBoundingClientRect();
  const left = cellRect.right + w + 16 <= innerWidth ? cellRect.right + 6 :
    Math.min(innerWidth - w - 8, Math.max(8, rect.left - w - 6));
  checksPopover.style.left = left + "px";
  checksPopover.style.top = Math.max(8, Math.min(rect.top - 10, innerHeight - h - 8)) + "px";
  if (pinned && button.matches(":focus-visible")) close.focus({preventScroll: true});
}

function syncSampleBadge(cell, image) {
  renderReferenceBadge(cell, image);
  const previous = cell.querySelector(".sample-warning");
  if (previous && previous === checksAnchor) closeSampleDetails();
  previous?.remove();
  const issues = sampleIssues(image);
  if (!issues.length) return;
  const review = issues.every(i => i.review);
  const badge = document.createElement("button");
  badge.type = "button";
  badge.className = "sample-warning" + (review ? " review" : "");
  badge.setAttribute("aria-label", image.name + " — " + issues.map(i => i.title).join(", "));
  badge.setAttribute("aria-expanded", "false");
  badge.setAttribute("aria-controls", checksPopover.id);
  badge.innerHTML = '<svg aria-hidden="true" viewBox="0 0 20 18"><path fill="currentColor" d="M8.4 1.5a1.85 1.85 0 0 1 3.2 0L19 14.3A1.8 1.8 0 0 1 17.4 17H2.6A1.8 1.8 0 0 1 1 14.3Z"/><path stroke="var(--badge-bg)" stroke-width="2" stroke-linecap="round" d="M10 6v4m0 3.3v.1"/></svg>';
  badge.append(String(issues.length));
  badge.onmouseenter = () => { if (!checksPinned) showSampleDetails(badge, image, false); };
  badge.onmouseleave = () => {
    setTimeout(() => {
      if (!checksPinned && checksAnchor === badge && !checksPopover.matches(":hover") && !badge.matches(":hover")) closeSampleDetails();
    }, 140);
  };
  badge.onclick = e => {
    e.stopPropagation();
    if (checksPinned && checksAnchor === badge) closeSampleDetails();
    else showSampleDetails(badge, image, true);
  };
  badge.ondblclick = e => e.stopPropagation();
  cell.appendChild(badge);
}

checksPopover.onmouseleave = () => { if (!checksPinned) closeSampleDetails(); };
document.addEventListener("pointerdown", e => {
  if (!checksPopover.contains(e.target) && !checksAnchor?.contains(e.target)) closeSampleDetails();
}, true);
document.addEventListener("keydown", e => {
  if (!checksAnchor) return;
  if (e.key === "Escape") {
    checksAnchor.focus({preventScroll: true});
    closeSampleDetails();
    e.stopPropagation();
  } else if (checksPopover.contains(e.target) || checksAnchor.contains(e.target)) {
    e.stopPropagation();
  }
}, true);
fileGridContainer.addEventListener("scroll", closeSampleDetails);
window.addEventListener("resize", closeSampleDetails);

function renderSampleFilter() {
  const count = state.images.filter(img => sampleIssues(img).length).length;
  const active = state.activeMetaFilters.issues;
  const pending = checksSource !== "report" && (checksWorker || checksPending.size);
  const fixable = checksSource !== "report" && state.images.some(img => sampleIssues(img).some(i => i.repair));
  $("#sample-fix-btn").hidden = !fixable;
  $("#sample-fix-btn").disabled = !!pending;
  checksFilter.textContent = pending && !count ? "Checking…" : count + " flagged";
  checksFilter.disabled = !active && !count;
  checksFilter.classList.toggle("active", active);
  checksFilter.setAttribute("aria-pressed", String(active));
  checksFilter.title = active ? "Show all samples" : "Show only samples with warnings or review notes";
}

const fixesDialog = $("#sample-fixes");
const fixesInfo = $("#sample-fix-info");
const fixesApply = $("#sample-fix-apply");
const fixesCancel = $("#sample-fix-cancel");
let applyingFixes = false;
$("#sample-fix-btn").onclick = () => reviewSampleFixes(state.images);
fixesCancel.onclick = () => fixesDialog.close();
fixesDialog.oncancel = event => { if (applyingFixes) event.preventDefault(); };
fixesDialog.addEventListener("keydown", event => event.stopPropagation());

async function requestSampleFixes(body) {
  const response = await profileFetch("/api/sample-checks/repair", {
    method:"POST", headers:{"Content-Type":"application/json"}, body:JSON.stringify(body)
  });
  const data = await response.json();
  if (!response.ok) throw new Error(typeof data.detail === "string" ? data.detail : "Could not check the selected files.");
  return data;
}

async function reviewSampleFixes(images) {
  closeSampleDetails();
  if (checksSource === "report" || fixesDialog.open || applyingFixes) return;
  if (state.maskEditor.active || state.cropDirty || state.autoCaptioning || state.saving || refBusy ||
      state.uploadQueueCurrentJob || state.aiRegionPicker.loading || state.aiRegionPicker.currentJob) {
    return showErrorToast("Finish pending edits and close the mask editor before repairing files.");
  }
  if (!await savePendingMetadataChangesBeforeContextChange()) return;
  for (const path of [...state.captionDraftPaths]) {
    if (!await flushVariantCaption(path)) return;
  }
  const fixes = {};
  for (const image of images) {
    const eligible = sampleIssues(image).map(i => i.repair).filter(Boolean);
    if (eligible.length) fixes[image.path] = eligible;
  }
  const paths = Object.keys(fixes);
  if (!paths.length) return;
  const folder = state.folder;
  const listing = $("#sample-fix-changes");
  listing.replaceChildren();
  fixesInfo.textContent = "Checking current files…";
  fixesApply.disabled = true;
  fixesDialog.showModal();
  const request = requestSampleFixes({paths, fixes});
  fixesDialog.preview = request;
  try {
    const plan = await request;
    if (!fixesDialog.open || fixesDialog.preview !== request) return;
    fixesInfo.textContent = (images === state.images ? "Entire folder" : "One sample") +
      " · " + plan.changes.length + (plan.changes.length === 1 ? " change" : " changes") +
      " · " + plan.skipped.length + " skipped";
    for (const [items, skipped] of [[plan.changes, false], [plan.skipped, true]]) {
      for (const item of items) {
        const row = document.createElement("div");
        row.textContent = (skipped ? "Skipped · " : "") + item;
        if (skipped) row.className = "skipped";
        listing.append(row);
      }
    }
    fixesApply.disabled = !plan.changes.length;
    fixesApply.onclick = async () => {
      if (applyingFixes || folder !== state.folder) return;
      applyingFixes = fixesApply.disabled = fixesCancel.disabled = true;
      const selected = [...state.selectedPaths];
      const preserveScrollTop = fileGridContainer.scrollTop;
      try {
        const result = await requestSampleFixes({paths, fixes, token:plan.token});
        fixesDialog.close();
        folderInput.value = folder;
        await loadFolder({preserveScrollTop});
        await selectUploadedImages(selected.map(path => result.renamed[path] || path), {preserveScrollTop});
        statusBar.textContent = "Repairs applied. Rechecking files…";
      } catch (error) {
        fixesInfo.textContent = error.message;
      } finally {
        applyingFixes = fixesCancel.disabled = false;
      }
    };
  } catch (error) {
    if (fixesDialog.preview === request) fixesInfo.textContent = error.message;
  }
}

checksFilter.onclick = () => {
  state.activeMetaFilters.issues = !state.activeMetaFilters.issues;
  applyFilterUiUpdate(state.activeMetaFilters.issues ? "Showing flagged samples" : "Sample filter cleared");
};

function resetSampleChecks() {
  closeSampleDetails();
  checksWorker?.abort();
  checksWorker = null;
  checksPending.clear();
  checksSnapshot.clear();
  checksSource = targetProfile;
  reportButton.title = "Load dataset-preflight.txt from AI Toolkit";
  reportButton.textContent = "Report…";
  state.activeMetaFilters.issues = false;
}

function queueSampleCheck(path) {
  if (!path) return;
  checksPending.add(path);
  if (!checksWorker) {
    clearTimeout(checksTimer);
    checksTimer = setTimeout(runSampleChecks, 80);
  }
}

async function runSampleChecks() {
  if (checksWorker || !checksPending.size) return;
  const worker = checksWorker = new AbortController();
  const byPath = new Map(state.images.map(image => [image.path, image]));
  renderSampleFilter();
  try {
    while (checksPending.size) {
      const paths = [];
      for (const path of checksPending) {
        checksPending.delete(path);
        if (!byPath.has(path)) byPath.set(path, getMediaItem(path));
        if (byPath.get(path)) paths.push(path);
        if (paths.length === 24) break;
      }
      if (!paths.length) continue;
      const response = await profileFetch("/api/sample-checks", {
        method: "POST", headers: {"Content-Type": "application/json"},
        body: JSON.stringify({paths}), signal: worker.signal,
      });
      if (!response.ok) throw new Error("HTTP " + response.status);
      const results = await response.json();
      if (worker.signal.aborted) return;
      for (const [path, result] of Object.entries(results)) {
        const image = byPath.get(path);
        if (!image || checksPending.has(path)) continue;
        image.sampleCheck = result;
        if (result.caption_path) image.caption_path = result.caption_path;
        if (checksSource === "report") continue;
        const cell = fileGrid.querySelector(`.thumb-cell[data-path="${CSS.escape(path)}"]`);
        if (cell) syncSampleBadge(cell, image);
      }
      updateTargetScope();
      renderSampleFilter();
    }
  } catch (error) {
    if (!worker.signal.aborted) showErrorToast("Sample checks incomplete. Reload the folder to retry. " + error.message);
  } finally {
    if (checksWorker === worker) {
      checksWorker = null;
      if (state.activeMetaFilters.issues || state.activeMetaFilters.references) refreshGridForActiveFilters();
      renderSampleFilter();
    }
  }
}

// Keep the report in the browser. Remote Linux and local Windows paths
// can have different roots, so match by filename and disambiguate by folder.
function parseSampleReport(text, images) {
  if (!/^Dataset preflight - /m.test(text)) throw new Error("Choose an AI Toolkit dataset-preflight.txt file.");
  const byName = new Map();
  for (const image of images) {
    const stem = image.name.replace(/\.[^.]+$/, "");
    for (const name of [image.name, image.name + ".meta.json", stem + ".txt", image.name + ".txt", image.name + ".mask.png",
      stem + ".mask.png", stem + ".meta.json", image.name + ".json"]) {
      if (!byName.has(name)) byName.set(name, []);
      byName.get(name).push(image);
    }
  }
  const normalized = value => value.replace(/\\/g,"/").split("/").filter(Boolean);
  const records = new Map();
  let section = null;
  let unmatched = 0;
  for (const row of text.split(/\r?\n/)) {
    const header = row.match(/^\[(WARNING|REVIEW)\] ([\w-]+) \(\d+\)$/);
    if (header) { section = header; continue; }
    if (!section || !row.includes("  |  ")) continue;
    const [path, ...rest] = row.split("  |  ");
    const message = rest.join("  |  ");
    const parts = normalized(path);
    if (parts.at(-3) === ".tag2") parts.splice(-3, 2);
    const file = parts.at(-1);
    // For external mask files the target appears in the explanation.
    const target = message.match(/(?:^For | for )(.+?\.(?:png|webp|jpe?g|mp4|mov|avi|mkv|webm|m4v))(?=,| \(|\. |$)/i);
    const matchParts = target && byName.has(normalized(target[1]).at(-1)) ? normalized(target[1]) : parts;
    const hits = byName.get(matchParts.at(-1)) || [];
    if (!hits.length) { unmatched++; continue; }
    for (const img of hits) {
      if (!records.has(img.path)) records.set(img.path, []);
      const code = section[2] === "unreadable-media" && /\.mask\./i.test(file) ? "unreadable-mask" : section[2];
      records.get(img.path).push({file, code, parent: matchParts.at(-2), message,
        title: section[2].replace(/-/g," ").replace(/^./, c => c.toUpperCase()), review: section[1] === "REVIEW"});
    }
  }
  const matched = new Map();
  for (const [path, issues] of records) {
    const parent = normalized(path).at(-2);
    const local = issues.filter(issue => issue.parent?.toLowerCase() === parent?.toLowerCase());
    const selected = local.length ? local : issues.filter(issue => !issue.parent);
    if (selected.length) matched.set(path, selected);
    unmatched += issues.length - selected.length;
  }
  return {matched, unmatched};
}

function clearSampleReport() {
  checksSource = checksMode.value;
  checksSnapshot.clear();
  reportButton.textContent = "Report…";
  reportButton.title = "Load dataset-preflight.txt from AI Toolkit";
  state.activeMetaFilters.issues = false;
  renderGrid({preserveScrollTop: fileGridContainer.scrollTop});
}

reportButton.onclick = () => {
  if (checksSource === "report") clearSampleReport();
  else if (state.images.length) checksFile.click();
  else showErrorToast("Load a media folder first.");
};
checksFile.onchange = async () => {
  const file = checksFile.files[0];
  checksFile.value = "";
  if (!file) return;
  const folder = state.folder;
  try {
    const text = await file.text();
    if (folder !== state.folder) return;
    const {matched, unmatched} = parseSampleReport(text, state.images);
    if (!matched.size) throw new Error("No sample findings match this folder. Check the folder name and filenames.");
    checksSnapshot = matched;
    checksSource = "report";
    reportButton.textContent = "Report ×";
    reportButton.title = "Static report snapshot. Click to return to live checks.";
    state.activeMetaFilters.issues = false;
    renderGrid({preserveScrollTop: fileGridContainer.scrollTop});
    statusBar.textContent = `Report snapshot · ${state.images.filter(image => sampleIssues(image).length).length} flagged · ${unmatched} dataset-level or unmatched entries`;
  } catch (error) {
    showErrorToast(error.message);
  }
};
