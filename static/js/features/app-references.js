// Only link images. Captions, masks and nested lists always belong to their own target.
const refsPanel = $("#refs"), refStrip = $("#ref-strip"), refDialog = $("#ref-dialog");
const refBody = $("#ref-body"), refFiles = $("#ref-files");
let referenceTarget = "", referenceData = null, refTicket = 0, refBusy = false;
const refJson = (method, body) => ({method, headers: {"Content-Type":"application/json"}, body: JSON.stringify(body)});
function refNode(tag, text, cls) {
  const node = document.createElement(tag);
  if (text) node.textContent = text;
  if (cls) node.className = cls;
  return node;
}
function refButton(label, title, action) {
  const btn = refNode("button", label);
  btn.type = "button";
  btn.title = title;
  btn.setAttribute("aria-label", title);
  btn.onclick = action;
  return btn;
}
function referenceMessage(message = "") {
  $(refDialog.open ? "#ref-feedback" : "#refs-status").textContent = message;
}
async function refApi(path, options) {
  const resp = await profileFetch("/api/references" + path, options);
  const data = await resp.json().catch(() => ({}));
  if (!resp.ok) throw new Error(typeof data.detail === "string" ? data.detail : "Could not update references");
  return data;
}
function selectedRefTarget() {
  const path = state.selectedPaths.size === 1 ? [...state.selectedPaths][0] : "";
  return /\.(png|jpe?g|webp)$/i.test(path) ? path : "";
}
async function refreshReferences(force = false) {
  const path = selectedRefTarget();
  if (path === referenceTarget && force !== true) return;
  const ticket = ++refTicket;
  if (path !== referenceTarget) refDialog.close();
  referenceTarget = path;
  referenceData = null;
  $("#variant-options").hidden = $("#variant-mode").hidden = true;
  $("#variants-title").textContent = "Variants";
  $("#variant-duplicate").disabled = true;
  refsPanel.hidden = !path;
  refStrip.replaceChildren();
  $("#refs-status").textContent = "";
  if (!path) return;
  try {
    const data = await refApi("?path=" + encodeURIComponent(path));
    if (ticket === refTicket) renderReferences(data);
  } catch (e) {
    if (ticket === refTicket) referenceMessage(e.message);
  }
}
function refThumb(row) {
  const img = refNode("img");
  img.alt = row.name;
  img.loading = "lazy";
  img.draggable = false;
  if (row.path) img.src = buildImageApiUrl("thumbnail", row.path, {size:256, revision:row.version || 0});
  return img;
}
function refNames() {
  return referenceData.items.map(row => row.name);
}

function renderSampleVariants(data) {
  const meta = data.metadata;
  const rows = [{id:"", weight:meta.variant_weight ?? 1, references:meta.references || []}, ...(meta.variants || [])];
  const mode = meta.variant_mode || "random";
  const list = $("#variant-list");
  list.replaceChildren();
  $("#variants-title").textContent = "Variants · " + rows.length;
  $("#variant-mode").hidden = $("#variant-options").hidden = rows.length === 1;
  $("#variant-mode").value = mode;
  $("#variant-mode").title = mode === "random" ? "Choose one variant per draw. Total target weight stays the same." :
    "Train each enabled variant as a separate sample.";
  if (rows.length === 1) return;
  const total = rows.reduce((sum, row) => sum + row.weight, 0);
  for (const [i,row] of rows.entries()) {
    const active = row.id === data.variant;
    const name = i ? "Variant " + (i + 1) : "Original";
    const button = refButton(name, name, () => {
      if (!active) changeVariant("select", row.id);
    });
    if (row.caption) button.title = row.caption;
    const n = row.references.length;
    button.append(refNode("small", row.weight === 0 ? "Off" : n ? n + (n === 1 ? " ref" : " refs") : "Text only"));
    button.setAttribute("aria-pressed", String(active));
    list.append(button);
    if (active) {
      $("#variant-remove").hidden = !row.id;
      $("#variant-weight").value = row.weight;
      $("#variant-share").textContent = row.weight === 0 ? "Excluded" : mode === "random"
        ? formatCaptionChoicePercentage(row.weight / total) + " of draws"
        : "Separate sample";
      $("#variant-share").title = "Before dataset filters and configuration overrides";
      requestAnimationFrame(() => {
        if (button.isConnected) button.scrollIntoView({block:"nearest", inline:"nearest"});
      });
    }
  }
}

function selectCaptionVariant(path, id) {
  if (id) captionVariants.set(path, id);
  else captionVariants.delete(path);
}

async function changeVariant(action, key = "", settings = {}) {
  const path = referenceTarget;
  if (!path || path !== selectedRefTarget() || !referenceData || refBusy) return;
  if (state.autoCaptioning || state.aiRegionPicker.loading || state.aiRegionPicker.currentJob) {
    return referenceMessage("Finish automatic captioning before switching variants.");
  }
  const before = captionVariants.get(path) || "";
  const oldData = referenceData;
  const ticket = ++refTicket;
  refBusy = refsPanel.inert = true;
  const editor = $("#captions-editor-panel");
  editor.inert = true;
  try {
    if (!await flushVariantCaption(path)) throw new Error("Save the caption before switching variants.");
    if (ticket !== refTicket || path !== selectedRefTarget()) return;
    let data;
    if (action === "select") {
      selectCaptionVariant(path, key);
      data = await refApi("?path=" + encodeURIComponent(path));
    } else {
      data = await refApi("/variants", refJson("POST", {path, action, ...settings}));
      queueSampleCheck(path);
    }
    selectCaptionVariant(path, data.variant);
    if (data.variant !== before && !await loadCaptionData(path)) {
      throw new Error("Could not load the caption. Reload the sample.");
    }
    if (ticket === refTicket && path === selectedRefTarget()) renderReferences(data);
  } catch (e) {
    if (action !== "delete") selectCaptionVariant(path, before);
    if (ticket === refTicket) {
      if (action === "delete") await refreshReferences(true);
      else renderReferences(oldData);
      referenceMessage(e.message);
    }
  } finally {
    refBusy = refsPanel.inert = editor.inert = false;
  }
}

$("#variant-duplicate").onclick = () => changeVariant("duplicate");
$("#variant-remove").onclick = () => {
  if (confirm("Delete this caption variant and its reference links? Target, masks and source images stay in place.")) {
    changeVariant("delete");
  }
};
$("#variant-mode").onchange = e => changeVariant("settings", "", {mode:e.target.value});
$("#variant-weight").onchange = e => {
  if (!e.target.value || !e.target.validity.valid) {
    renderSampleVariants(referenceData);
    return referenceMessage("Enter a nonnegative weight.");
  }
  changeVariant("settings", "", {weight:e.target.valueAsNumber});
};
function renderReferences(data) {
  referenceData = data;
  $("#variant-duplicate").disabled = false;
  renderSampleVariants(data);
  $("#refs-title").textContent = "References · " + data.items.length;
  $("#ref-compare").disabled = !data.items.length;
  refStrip.replaceChildren();
  for (const [i,row] of data.items.entries()) {
    const card = refNode("div", "", "ref-card");
    card.dataset.slot = i;
    card.draggable = true;
    card.ondragstart = e => {
      e.dataTransfer.setData("application/x-tag2-slot", String(i));
      e.dataTransfer.effectAllowed = "move";
    };
    const label = "Picture " + (i + 1);
    const preview = refButton("", label + " · " + row.name + " · Drag to reorder, drop a file to replace", () => compareReferences(i));
    if (row.error) {
      preview.textContent = "Missing";
      preview.title = row.error + " · " + row.name;
    } else preview.append(refThumb(row));
    const insert = refButton(label, "Insert <" + label + "> into caption", () => {
      if (freeText.disabled || !state.selectedPaths.has(referenceTarget)) return;
      freeText.focus();
      freeText.setRangeText("<" + label + ">", freeText.selectionStart, freeText.selectionEnd, "end");
      freeText.dispatchEvent(new Event("input", {bubbles:true}));
    });
    const remove = refButton("×", "Unlink " + label, () => {
      const names = refNames();
      names.splice(i, 1);
      changeRefs(names, i < names.length);
    });
    card.append(preview, insert, remove);
    refStrip.append(card);
  }
  const add = refButton(data.items.length ? "+ Add" : "+ Drop images or browse", "Copy files into .references", () => refFiles.click());
  add.className = "ref-drop";
  refStrip.append(add);
  referenceMessage(data.items.find(row => row.error)?.error);
}
async function changeRefs(names, renumber = false, uploads = null, slot = -1) {
  const path = referenceTarget;
  if (refBusy || !referenceData || !path || path !== selectedRefTarget()) return;
  const previous = refNames();
  refBusy = true;
  refsPanel.inert = true;
  try {
    referenceMessage(uploads ? "Copying…" : "Saving…");
    if (uploads) {
      const form = new FormData();
      form.append("path", path);
      for (const file of uploads) form.append("files", file);
      const result = await refApi("/import", {method:"POST", body:form});
      if (slot < 0) names.push(...result.names);
      else names.splice(slot, 1, ...result.names);
    }
    const result = await refApi("", refJson("PUT", {path, references:names, previous}));
    queueSampleCheck(path);
    if (referenceTarget !== path) return;
    ++refTicket;
    refDialog.close();
    renderReferences(result);
    if (renumber) referenceMessage("Order changed. Check picture numbers in the caption.");
  } catch (e) {
    if (referenceTarget === path) referenceMessage(e.message);
  } finally {
    refBusy = false;
    refsPanel.inert = false;
  }
}
refFiles.onchange = () => {
  const files = Array.from(refFiles.files);
  refFiles.value = "";
  if (files.length && referenceData) changeRefs(refNames(), false, files);
};
refsPanel.ondragover = e => {
  e.preventDefault();
  e.stopPropagation();
  refsPanel.classList.add("dragging");
};
refsPanel.ondragleave = e => {
  if (!refsPanel.contains(e.relatedTarget)) refsPanel.classList.remove("dragging");
};
refsPanel.ondrop = e => {
  e.stopPropagation();
  e.preventDefault();
  refsPanel.classList.remove("dragging");
  if (!referenceData) return;
  const dt = e.dataTransfer;
  const names = refNames();
  const from = dt.getData("application/x-tag2-slot");
  const source = dt.getData("application/x-tag2-source");
  const to = Number(e.target.closest(".ref-card")?.dataset.slot ?? -1);
  if (from !== "" && names[Number(from)]) {
    const [item] = names.splice(Number(from), 1);
    names.splice(to < 0 ? names.length : to, 0, item);
    changeRefs(names, true);
  } else if (source && getMediaItem(source)?.media_type === "image") {
    const name = getFileLabel(source);
    if (to < 0) names.push(name);
    else names[to] = name;
    changeRefs(names, to >= 0);
  } else if (dt.files.length) changeRefs(names, to >= 0, Array.from(dt.files), to);
};

function openRefDialog(title, mode) {
  if (!referenceData || refBusy) return false;
  refBody.replaceChildren();
  refDialog.className = mode;
  $("#ref-heading").textContent = title;
  $("#ref-feedback").textContent = "";
  refDialog.showModal();
  return true;
}
$("#ref-close").onclick = () => refDialog.close();
refDialog.addEventListener("keydown", e => e.stopPropagation());
$("#ref-library").onclick = () => {
  if (!openRefDialog("Reference library", "ref-library")) return;
  const tools = refNode("div", "", "refs-row");
  const search = refNode("input"), folder = refNode("input");
  search.placeholder = "Search images";
  folder.placeholder = "Optional external folder on server";
  const list = refNode("div", "", "ref-gallery");
  const selected = new Set();
  const add = refButton("Add selected", "Link selected files in click order", () => changeRefs([...refNames(), ...selected]));
  add.disabled = true;
  let seq = 0;
  async function load() {
    const ticket = ++seq;
    referenceMessage("Loading…");
    try {
      const rows = await refApi("/library?" + new URLSearchParams({path:referenceTarget, folder:folder.value.trim()}));
      if (ticket !== seq) return;
      referenceMessage(rows.length ? "Numbers show uses in this profile. External files stay linked." : "No files yet. Import images to populate this library.");
      list.replaceChildren();
      for (const row of rows) {
        const card = refButton("", row.name, () => {
          if (selected.has(row.name)) selected.delete(row.name);
          else selected.add(row.name);
          card.setAttribute("aria-pressed", String(selected.has(row.name)));
          add.textContent = "Add selected · " + selected.size;
          add.disabled = !selected.size;
        });
        card.setAttribute("aria-pressed", String(selected.has(row.name)));
        card.disabled = refNames().includes(row.name);
        card.append(refThumb(row), refNode("span", (row.count + "×  ") + getFileLabel(row.path)));
        list.append(card);
      }
      search.oninput();
    } catch (e) { referenceMessage(e.message); }
  }
  search.oninput = () => {
    for (const card of list.children) card.hidden = !card.title.toLowerCase().includes(search.value.toLowerCase());
  };
  tools.append(search, folder, refButton("Browse", "List server folder", load),
    refButton("Import", "Copy local images and link them", () => refFiles.click()), add);
  refBody.append(tools, list);
  load();
};

function compareReferences(focus = -1) {
  if (!openRefDialog("Compare · " + getFileLabel(referenceTarget), "ref-compare")) return;
  const panels = refNode("div", "", "ref-panels");
  function imagePanel(path, title, isTarget = false) {
    const panel = refNode("section");
    const toolbar = refNode("div", "", "refs-row");
    const viewport = refNode("div", "", "ref-viewport");
    const image = refNode("img");
    if (path) image.src = buildImageApiUrl("image", path);
    image.alt = title;
    const zoom = refNode("input");
    Object.assign(zoom, {type:"range", min:100, max:600, value:100, title:"Zoom"});
    zoom.oninput = () => image.style.width = image.style.height = zoom.value + "%";
    toolbar.append(refNode("strong", title), zoom);
    if (isTarget) {
      const select = refNode("select");
      select.add(new Option("Original", ""));
      const roles = getMediaItem(path)?.has_mask ? ["weight", ...referenceData.roles] : referenceData.roles;
      for (const role of roles) select.add(new Option(role + " mask", role));
      select.onchange = () => {
        image.src = select.value ? buildImageApiUrl("mask/image", path, {role:select.value, t:Date.now()}) : buildImageApiUrl("image", path);
      };
      toolbar.append(select);
    }
    viewport.append(image);
    panel.append(toolbar, viewport);
    panels.append(panel);
  }
  imagePanel(referenceTarget, "Target", true);
  for (const [i,row] of referenceData.items.entries()) {
    if (focus < 0 || focus === i) imagePanel(row.path, "Picture " + (i + 1));
  }
  refBody.append(panels, refNode("p", [...(state.captionCache[referenceTarget]?.enabled_sentences || []), freeText.value].filter(Boolean).join("\n")));
}
$("#ref-compare").onclick = () => compareReferences();

$("#crop-variant-btn").onclick = async () => {
  const path = state.previewPath;
  if (!path || path !== referenceTarget || !state.cropDirty || !state.cropDraft || isAiRegionPickerActive()) return;
  if (state.captionDraftPaths.size) return showErrorToast("Save the caption before creating a variant.");
  if (!await savePendingMetadataChangesBeforeContextChange()) return;
  if (state.previewPath !== path || !state.cropDraft || !openRefDialog("Save as variant", "ref-options")) return;
  const crop = buildCropPayload(state.cropDraft);
  const meta = ensureMetadataCache(path);
  const row = refNode("div", "", "refs-row");
  function field(label, value) {
    const wrap = refNode("label", label), input = refNode("input");
    input.value = value;
    wrap.append(input);
    row.append(wrap);
    return input;
  }
  const name = field("Filename", getDefaultDuplicateImageName(path));
  const scale = field("Variant scale", "");
  refBody.append(refNode("p", crop.w + " × " + crop.h + " px · " + (meta.split || "train") + " · " +
    (meta.origin_id || getFileLabel(path))), row);
  refBody.append(refNode("p", "Keeps the original and copies the caption and target masks. Review visibility and caption after cropping."));
  const aligned = referenceData.items.map(item => {
    const label = refNode("label"), input = refNode("input");
    input.type = "checkbox";
    label.append(input, " Crop aligned Picture " + item.index + " with target");
    refBody.append(label);
    return {name:item.name, input};
  });
  const create = refButton("Create variant", "Create a new sample", async () => {
    refBody.inert = true;
    try {
      const response = await profileFetch("/api/crop/variant", refJson("POST", {
        path, new_name:name.value, crop, scale_label:scale.value,
        aligned:aligned.filter(row => row.input.checked).map(row => row.name)
      }));
      const image = await response.json();
      if (!response.ok) throw new Error(image.detail || "Could not create variant");
      clearCropDraft();
      await loadMetadataData(path);
      refDialog.close();
      upsertMediaEntry(image);
      queueSampleCheck(image.path);
      await selectUploadedImages([image.path], {skipPendingContextSave:true, preserveScrollTop:fileGridContainer.scrollTop});
    } catch (e) { referenceMessage(e.message); }
    finally { refBody.inert = false; }
  });
  refBody.append(create);
};

function renderReferenceBadge(cell, image) {
  cell.querySelector(".ref-badge")?.remove();
  if (image.sampleCheck?.reference_count) {
    cell.append(refNode("span", "REF " + image.sampleCheck.reference_count, "ref-badge"));
  }
}
function syncReferenceFilter() {
  const active = !!state.activeMetaFilters.references;
  $("#ref-filter").classList.toggle("active", active);
  $("#ref-filter").setAttribute("aria-pressed", String(active));
}
$("#ref-filter").onclick = () => {
  state.activeMetaFilters.references = !state.activeMetaFilters.references;
  syncReferenceFilter();
  applyFilterUiUpdate("Reference filter updated");
};
