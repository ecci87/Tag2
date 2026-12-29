const state = {
  folder: "",
  images: [],            // [{name, path, size, mtime}, ...]
  imageCrops: {},        // path -> {x, y, w, h, ratio}
  imageVersions: {},     // path -> cache-busting token
  imageMaskVersions: {}, // path -> cache-busting token for image sidecar masks
  thumbnailDimensions: {}, // path -> {width, height}
  selectedPaths: new Set(),
  lastClickedIndex: -1,
  lastClickedPath: null,
  sections: [],          // [{name: "", captions: [...], groups: [{name: "Car", captions: [...]}]}, ...]
  // Per-image caption cache: path -> {enabled_captions: [...], free_text: ""}
  captionCache: {},
  captionDraftPaths: new Set(),
  metadataCache: {},     // path -> {seed, min_t, max_t, sampling_frequency, caption_dropout_enabled, caption_dropout_caption}
  metadataEditorBaseline: null,
  metadataEditorDirty: false,
  metadataSavePromise: null,
  activeSentenceFilters: new Map(),
  activeMetaFilters: {
    issues: false,
    aspectState: "any",
    maskState: "any",
    captionState: "any",
  },
  mediaSearchQuery: "",
  captionSearchQuery: "",
  captionSkipFilterActive: false,
  filterCaptionCacheKey: "",
  filterLoadingPromise: null,
  captionLibraryLoadingPromise: null,
  previewPath: null,
  previewMediaType: null,
  previewVideoMuted: false,
  previewVideoLastVolume: 1,
  previewVideoVolume: 1,
  videoTrainingPresets: [],
  videoTrainingProfileKey: "",
  videoTrainingProfile: null,
  videoMeta: {},         // path -> {width, height, duration}
  videoClipDrafts: {},   // path -> {startFraction, endFraction}
  videoTimelineCache: {}, // path -> [{timeSeconds, url}, ...]
  videoTimelineUi: {},   // path -> {zoom, offsetFraction}
  saving: false,
  metadataSaving: false,
  autoCaptioning: false,
  autoCaptionMode: null,
  autoCaptionAbortController: null,
  aiRegionPicker: {
    active: false,
    loading: false,
    abortController: null,
    queue: [],
    currentJob: null,
    completedJobs: 0,
    failedJobs: 0,
    totalJobs: 0,
  },
  cropAspectRatioLabels: ["4:3", "16:9", "3:4", "1:1", "9:16", "2:3", "3:2"],
  cropAspectRatios: [],
  maskLatentBaseWidthPresets: [512, 768, 1024, 1280],
  cropDraft: null,
  cropGuide: null,
  cropDirty: false,
  cropInteraction: null,
  maskEditor: {
    active: false,
    mode: null,
    batchMode: false,
    batchPendingPaths: [],
    batchBaseCanvases: {},
    historySessionPaths: [],
    selectionBeforePreviewSwitch: null,
    loading: false,
    saving: false,
    savePromise: null,
    pendingResume: null,
    resuming: false,
    dirty: false,
    switchingKeyframe: false,
    mediaType: null,
    frameIndex: null,
    requestedFrameIndex: null,
    sourceFrameIndex: null,
    videoSnapshotUrl: null,
    viewMode: "overlay",
    latentPreviewEnabled: false,
    latentBaseWidth: 512,
    latentDivider: 16,
    latentNoiseTimestep: 0,
    latentSignalPercent: 50,
    latentReductionPercent: 50,
    latentPreviewQueued: false,
    latentImageDirty: false,
    latentNoiseValues: null,
    latentNoiseWidth: 0,
    latentNoiseHeight: 0,
    latentBaseMaskCanvas: null,
    latentGridCanvas: null,
    latentSignalValues: null,
    latentSignalIntegral: null,
    latentSignalWidth: 0,
    latentSignalHeight: 0,
    latentSignalTotalValue: 0,
    history: [],
    historyIndex: -1,
    cleanHistoryIndex: -1,
    path: null,
    sourceWidth: 0,
    sourceHeight: 0,
    imageWidth: 0,
    imageHeight: 0,
    previewScaleX: 1,
    previewScaleY: 1,
    brushSizePercent: 6,
    brushValue: 100,
    brushColor: "#ff5a5a",
    brushCore: 30,
    brushSteepness: 8,
    signalProbeMode: false,
    signalProbeDragging: false,
    signalProbeAnchor: null,
    signalProbeRect: null,
    signalProbePercent: 0,
    signalProbeAreaPercent: 0,
    cursorClientX: null,
    cursorClientY: null,
    painting: false,
    lastPoint: null,
    imageBaseCanvas: null,
    baseCanvas: null,
    strokeBaseCanvas: null,
    strokeInfluenceValues: null,
    previewQueued: false,
    strokeRenderFrameId: 0,
    strokeDirtyTiles: null,
  },
  collapsedSections: {},
  collapsedGroups: {},
  httpsCertFile: "",
  httpsKeyFile: "",
  httpsPort: 8900,
  remoteHttpMode: "redirect-to-https",
  ffmpegPath: "",
  ffmpegThreads: 0,
  ffmpegHwaccel: "auto",
  processingReservedCores: 4,
  ollamaServer: "127.0.0.1",
  ollamaPort: 11434,
  ollamaTimeoutSeconds: 20,
  ollamaMaxOutputTokens: 64,
  ollamaModel: "llava",
  ollamaPromptTemplate: "You are verifying a caption for one media item. Reply with exactly one word: YES or NO. Reply YES only if the caption is clearly correct for the media. Reply NO if it is wrong, uncertain, too specific, or not clearly visible.\n\nCaption: {caption}\nAnswer:",
  ollamaGroupPromptTemplate: "You are selecting the single best caption for one media item from a numbered list. Reply with exactly one number from 1 to {count}. Pick the most likely correct caption for the media.\n\nGroup: {group_name}\n{options}\n\nAnswer:",
  ollamaEnableFreeText: true,
  ollamaFreeTextPromptTemplate: "You are improving a media caption file. The caption text below already covers known details and must not be repeated. Look at the media and return only notable, important visual details that are still missing. Return either NONE or one short line per missing detail, with no bullets or numbering.\n\nCurrent caption text:\n{caption_text}\n\nAnswer:",
  ollamaRegionSystemPromptTemplate: "You are describing a region in a larger source image. The provided crop comes from the '{region_location}'.\nThe current caption text is provided separately and already covers known details. Do not repeat details that are already covered there. Only add notable, missing details from this selected region.\nDescribe what is visible in the given region. Explicitly mention the actual location of the region in the description using natural wording such as '<thing> is visible in the {region_location}'. For multiple objects inside the given region, mention their positional relation.",
  comfyuiServer: "127.0.0.1",
  comfyuiPort: 8188,
  comfyuiWorkflowPath: "",
  comfyuiOutputFolder: "",
  comfyuiAutoPreviewEnabled: false,
  ollamaAvailableModels: [],
  modelLogLines: [],
  modelLogOpen: false,
  creatingFolder: false,
  cloning: false,
  moving: false,
  extractingFrame: false,
  duplicatingImage: false,
  moveDialog: {
    lastTargetFolder: "",
    autocomplete: {
      items: [],
      highlightedIndex: -1,
      visible: false,
      debounceTimer: 0,
      requestSeq: 0,
      abortController: null,
    },
  },
  promptPreview: {
    sourcePath: "",
    jobs: [],
    summary: {
      total: 0,
      spawned: 0,
      queued: 0,
      running: 0,
      completed: 0,
      failed: 0,
      latest_prompt_id: "",
      latest_output_path: "",
    },
    files: [],
    displayPath: "",
    cycleIndex: -1,
    lastFilesKey: "",
    loading: false,
  },
  showPromptPreviewThumbnails: false,
  showThumbnailMaskOverlays: false,
  folderAutocomplete: {
    items: [],
    highlightedIndex: -1,
    visible: false,
    debounceTimer: 0,
    requestSeq: 0,
    abortController: null,
  },
  aiProgress: {
    visible: false,
    scopeLabel: "",
    totalImages: 0,
    processedImages: 0,
    errors: 0,
    completedImages: 0,
    queuedItems: 0,
    enableFreeText: false,
    freeTextOnly: false,
    currentPath: "",
    currentMessage: "",
    currentStepIndex: 0,
    currentStepTotal: 0,
  },
  previewCaptionOverlayCollapsed: false,
  hideAddButtons: false,
  thumbSize: 160,
  uploading: false,
  thumbnailProgress: {
    visible: false,
    label: "",
    total: 0,
    completed: 0,
  },
  uploadQueue: [],
  uploadQueueCurrentJob: null,
  uploadQueueCompletedImages: 0,
  uploadQueueCompletedBytes: 0,
  uploadQueueFailedJobs: 0,
  uploadQueueLastSummary: "",
  videoJobs: {
    activeJob: null,
    queuedJobs: [],
    recentJobs: [],
    summary: { total: 0, completed: 0, failed: 0, queued: 0, running: 0 },
    seenFinishedIds: new Set(),
    batch: {
      active: false,
      total: 0,
      completed: 0,
      jobIds: new Set(),
    },
  },
  ui: {
    activeInlineEditor: null,
    activeRightPanelTab: "captions",
    renderFrameId: 0,
    pendingSentenceRender: false,
    pendingPreviewRender: false,
    videoJobPollTimer: null,
    promptPreviewPollTimer: null,
    suppressVideoClick: false,
    videoTimelineFetches: new Map(),
  },
};

const IMAGE_FILE_EXTENSIONS = new Set([".jpg", ".jpeg", ".png", ".gif", ".bmp", ".webp", ".tiff", ".tif"]);
const VIDEO_FILE_EXTENSIONS = new Set([".mp4", ".m4v", ".mov", ".webm", ".mkv", ".avi"]);
const MEDIA_FILE_EXTENSIONS = new Set([...IMAGE_FILE_EXTENSIONS, ...VIDEO_FILE_EXTENSIONS]);
let uploadJobCounter = 0;
let thumbnailProgressHideTimer = null;

// ===== DOM REFS =====
const $ = (s) => document.querySelector(s);
const folderInput = $("#folder-input");
const folderInputWrap = $("#folder-input-wrap");
const folderSuggestionsList = $("#folder-suggestions");
const loadBtn = $("#load-btn");
const newFolderBtn = $("#new-folder-btn");
const cloneFolderBtn = $("#clone-folder-btn");
const moveSelectedBtn = $("#move-selected-btn");
const settingsBtn = $("#settings-btn");
const thumbSlider = $("#thumb-size-slider");
const statusBar = $("#status-bar");
const thumbnailQueueStatus = $("#thumbnail-queue-status");
const thumbnailQueueText = $("#thumbnail-queue-text");
const thumbnailQueueProgressFill = $("#thumbnail-queue-progress-fill");
const uploadQueueStatus = $("#upload-queue-status");
const uploadQueueText = $("#upload-queue-text");
const uploadQueueProgressFill = $("#upload-queue-progress-fill");
const videoJobStatus = $("#video-job-status");
const videoJobText = $("#video-job-text");
const videoJobProgressFill = $("#video-job-progress-fill");
const fileCount = $("#file-count");
const filterArBtn = $("#filter-ar-btn");
const filterMaskBtn = $("#filter-mask-btn");
const filterTxtBtn = $("#filter-txt-btn");
const clearFiltersBtn = $("#clear-filters-btn");
const mediaSearchInput = $("#media-search-input");
const fileGrid = $("#file-grid");
const fileGridContainer = $("#file-grid-container");
const centerPanel = $("#center-panel");
const previewStage = $("#preview-stage");
const previewImg = $("#preview-img");
const previewVideo = $("#preview-video");
const previewImageEditCanvas = $("#preview-image-edit-canvas");
const previewMaskCanvas = $("#preview-mask-canvas");
const previewLatentImageCanvas = $("#preview-latent-image-canvas");
const previewLatentMaskCanvas = $("#preview-latent-mask-canvas");
const fileDropHint = $("#file-drop-hint");
const maskEditorPanel = $("#mask-editor-panel");
const maskEditorTitle = $("#mask-editor-title");
const maskEditorStatus = $("#mask-editor-status");
const maskBrushSizeInput = $("#mask-brush-size");
const maskBrushSizeLabel = $("#mask-brush-size-label");
const maskBrushValueInput = $("#mask-brush-value");
const maskBrushValueTitle = $("#mask-brush-value-title");
const maskBrushValueLabel = $("#mask-brush-value-label");
const maskBrushColorField = $("#mask-brush-color-field");
const maskBrushColorInput = $("#mask-brush-color");
const maskBrushColorLabel = $("#mask-brush-color-label");
const maskBrushCoreInput = $("#mask-brush-core");
const maskBrushCoreLabel = $("#mask-brush-core-label");
const maskBrushSteepnessInput = $("#mask-brush-steepness");
const maskBrushSteepnessLabel = $("#mask-brush-steepness-label");
const maskSignalProbeControls = $("#mask-signal-probe-controls");
const maskSignalProbeBtn = $("#mask-signal-probe-btn");
const maskSignalProbeLabel = $("#mask-signal-probe-label");
const maskLatentPreviewControls = $("#mask-latent-preview-controls");
const maskLatentBaseWidthInput = $("#mask-latent-base-width");
const maskLatentBaseWidthLabel = $("#mask-latent-base-width-label");
const maskLatentDividerInput = $("#mask-latent-divider");
const maskLatentDividerLabel = $("#mask-latent-divider-label");
const maskLatentNoiseInput = $("#mask-latent-noise");
const maskLatentNoiseLabel = $("#mask-latent-noise-label");
const maskLatentBaseSizeLabel = $("#mask-latent-base-size-label");
const maskLatentGridSizeLabel = $("#mask-latent-grid-size-label");
const maskLatentSignalLabel = $("#mask-latent-signal-label");
const maskLatentReductionLabel = $("#mask-latent-reduction-label");
const maskMiniPreview = $("#mask-mini-preview");
const maskSignalProbeRect = $("#mask-signal-probe-rect");
const maskSignalProbeRectLabel = $("#mask-signal-probe-rect-label");
const maskCursor = $("#mask-cursor");
const maskCursorValue = $("#mask-cursor-value");
const cropOverlay = $("#crop-overlay");
const cropGuideV = $("#crop-guide-v");
const cropGuideH = $("#crop-guide-h");
const cropBox = $("#crop-box");
const cropLabel = cropBox.querySelector(".crop-label");
const cropApplyBtn = $("#crop-apply-btn");
const cropCancelBtn = $("#crop-cancel-btn");
const cropRemoveBtn = $("#crop-remove-btn");
const previewActionBar = $("#preview-action-bar");
const imageDownloadBtn = $("#image-download-btn");
const duplicateImageBtn = $("#duplicate-image-btn");
const imageEditBtn = $("#image-edit-btn");
const promptPreviewBtn = $("#prompt-preview-btn");
const maskEditBtn = $("#mask-edit-btn");
const videoMaskAddBtn = $("#video-mask-add-btn");
const gifConvertBtn = $("#gif-convert-btn");
const maskActionBar = $("#mask-action-bar");
const maskApplyBtn = $("#mask-apply-btn");
const maskCancelBtn = $("#mask-cancel-btn");
const maskUndoBtn = $("#mask-undo-btn");
const maskRedoBtn = $("#mask-redo-btn");
const maskViewModeBtn = $("#mask-view-mode-btn");
const maskLatentPreviewBtn = $("#mask-latent-preview-btn");
const maskResetBtn = $("#mask-reset-btn");
const rotateControls = $("#rotate-controls");
const rotateLeftBtn = $("#rotate-left-btn");
const rotateRightBtn = $("#rotate-right-btn");
const flipHorizontalBtn = $("#flip-horizontal-btn");
const flipVerticalBtn = $("#flip-vertical-btn");
const videoEditPanel = $("#video-edit-panel");
const videoTrainingProfileLabel = $("#video-training-profile-label");
const videoTrainingGuidanceLabel = $("#video-training-guidance-label");
const videoPlayToggleBtn = $("#video-play-toggle-btn");
const videoMuteBtn = $("#video-mute-btn");
const videoVolumeSlider = $("#video-volume-slider");
const videoPlaybackLabel = $("#video-playback-label");
const videoClipBtn = $("#video-clip-btn");
const videoExtractFrameBtn = $("#video-extract-frame-btn");
const videoDownloadBtn = $("#video-download-btn");
const videoTimelineViewport = $("#video-timeline-viewport");
const videoTimeRangeLabel = $("#video-time-range-label");
const videoTimelineZoomLabel = $("#video-timeline-zoom-label");
const videoTimelineStrip = $("#video-timeline-strip");
const videoTimelineOverlay = $("#video-timeline-overlay");
const videoTimelineSelection = $("#video-timeline-selection");
const videoTimelineStartHandle = $("#video-timeline-start-handle");
const videoTimelineEndHandle = $("#video-timeline-end-handle");
const videoTimelinePlayhead = $("#video-timeline-playhead");
const previewPlaceholder = $("#preview-placeholder");
const previewInfo = $("#preview-info");
const previewCaptionOverlay = $("#preview-caption-overlay");
const previewCaptionToggle = $("#preview-caption-toggle");
const previewCaptionList = $("#preview-caption-list");
const sectionContainer = $("#section-container");
const rightPanelTabButtons = [...document.querySelectorAll(".right-panel-tab-btn")];
const rightPanelModePanels = [...document.querySelectorAll(".right-panel-mode-panel")];
const promptPreviewGridToggleBtn = $("#prompt-preview-grid-toggle-btn");
const thumbMaskOverlayToggleBtn = $("#thumb-mask-overlay-toggle-btn");
const captionsEditorPanel = $("#captions-editor-panel");
const captionsSection = $("#captions-section");
const rightHorizontalResize = $("#right-horizontal-resize");
const autoCaptionBtn = $("#auto-caption-btn");
const modelLogOpenBtn = $("#model-log-open-btn");
const captionSearchInput = $("#caption-search-input");
const captionSkipFilterBtn = $("#caption-skip-filter-btn");
const createPromptPreviewBtn = $("#create-prompt-preview-btn");
const autoFreeTextCheckbox = $("#auto-free-text-checkbox");
const autoPreviewCheckbox = $("#auto-preview-checkbox");
const addFreeTextNowBtn = $("#add-free-text-now-btn");
const addRegionFreeTextBtn = $("#add-region-free-text-btn");
const hideAddButtonsCheckbox = $("#hide-add-buttons-checkbox");
const freeTextSection = $("#freetext-section");
const freeTextEditor = $("#free-text-editor");
const freeTextHighlight = $("#free-text-highlight");
const freeText = $("#free-text");
const metadataEditorPanel = $("#metadata-editor-panel");
const metadataEditorSummary = $("#metadata-editor-summary");
const metadataEditorNote = $("#metadata-editor-note");
const metadataSeedInput = $("#metadata-seed-input");
const metadataSamplingFrequencyInput = $("#metadata-sampling-frequency-input");
const metadataMinTInput = $("#metadata-min-t-input");
const metadataMaxTInput = $("#metadata-max-t-input");
const metadataCaptionDropoutEditor = $("#metadata-caption-dropout-editor");
const metadataCaptionDropoutHighlight = $("#metadata-caption-dropout-highlight");
const metadataCaptionDropoutInput = $("#metadata-caption-dropout-input");
const metadataCaptionDropoutEnabledInput = $("#metadata-caption-dropout-enabled-input");
const metadataCancelBtn = $("#metadata-cancel-btn");
const metadataSaveBtn = $("#metadata-save-btn");
const multiInfo = $("#multi-info");
const aiProgressPanel = $("#ai-progress-panel");
const aiProgressSummary = $("#ai-progress-summary");
const aiProgressMetric = $("#ai-progress-metric");
const aiProgressOverallFill = $("#ai-progress-overall-fill");
const aiProgressCurrentLabel = $("#ai-progress-current-label");
const aiProgressCurrentMetric = $("#ai-progress-current-metric");
const aiProgressCurrentFill = $("#ai-progress-current-fill");
const modelLogOverlay = $("#model-log-overlay");
const modelLogDialog = $("#model-log-dialog");
const modelLog = $("#model-log");
const modelLogClearBtn = $("#model-log-clear-btn");
const modelLogCloseBtn = $("#model-log-close-btn");
const errorToast = $("#error-toast");
const errorToastMessage = $("#error-toast-message");
const errorToastClose = $("#error-toast-close");
const settingsModal = $("#settings-modal");
const moveSelectedModal = $("#move-selected-modal");
const moveSelectedDialog = $("#move-selected-dialog");
const moveSelectedForm = $("#move-selected-form");
const moveSelectedCloseBtn = $("#move-selected-close-btn");
const moveSelectedCancelBtn = $("#move-selected-cancel-btn");
const moveSelectedConfirmBtn = $("#move-selected-confirm-btn");
const moveSelectedSummary = $("#move-selected-summary");
const moveSelectedStatus = $("#move-selected-status");
const moveTargetFolderInputWrap = $("#move-target-folder-input-wrap");
const moveTargetFolderInput = $("#move-target-folder-input");
const moveTargetFolderSuggestions = $("#move-target-folder-suggestions");
const newFolderModal = $("#new-folder-modal");
const newFolderDialog = $("#new-folder-dialog");
const newFolderForm = $("#new-folder-form");
const newFolderCloseBtn = $("#new-folder-close-btn");
const newFolderCancelBtn = $("#new-folder-cancel-btn");
const newFolderConfirmBtn = $("#new-folder-confirm-btn");
const newFolderTitle = $("#new-folder-title");
const newFolderSummary = $("#new-folder-summary");
const newFolderInputLabel = $("#new-folder-input-label");
const newFolderInput = $("#new-folder-input");
const newFolderStatus = $("#new-folder-status");
const settingsForm = $("#settings-form");

const CAPTION_CHOICE_PATTERN = /\{([^{}]+)\}/g;

function escapeCaptionChoiceHtml(value) {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/\"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function normalizeCaptionChoiceWeight(value) {
  const numericWeight = Number(value);
  if (!Number.isFinite(numericWeight)) return 1;
  return numericWeight >= 0 ? numericWeight : 0;
}

function parseCaptionChoiceOption(optionText) {
  const rawText = String(optionText ?? "");
  const trimmedText = rawText.trim();
  const match = trimmedText.match(/^(.*?)(?:\s*:\s*([-+]?(?:\d+(?:\.\d+)?|\.\d+)))?$/);
  if (!match) {
    return {
      label: trimmedText,
      weight: 1,
      hasExplicitWeight: false,
    };
  }
  const label = String(match[1] ?? "").trim();
  const hasExplicitWeight = match[2] !== undefined;
  return {
    label,
    weight: hasExplicitWeight ? normalizeCaptionChoiceWeight(match[2]) : 1,
    hasExplicitWeight,
  };
}

function formatCaptionChoicePercentage(share) {
  if (!Number.isFinite(share)) return "0.0%";
  return `${(share * 100).toFixed(1)}%`;
}

function parseCaptionChoiceMatches(text) {
  const sourceText = String(text ?? "");
  const matches = [];
  CAPTION_CHOICE_PATTERN.lastIndex = 0;

  for (let rawMatch = CAPTION_CHOICE_PATTERN.exec(sourceText); rawMatch; rawMatch = CAPTION_CHOICE_PATTERN.exec(sourceText)) {
    const rawOptions = String(rawMatch[1] ?? "").split("|");
    if (rawOptions.length < 2) {
      continue;
    }
    const options = rawOptions.map(parseCaptionChoiceOption);
    const effectiveTotalWeight = options.reduce((sum, option) => sum + option.weight, 0);
    const totalWeight = effectiveTotalWeight > 0 ? effectiveTotalWeight : options.length;
    const normalizedOptions = options.map((option) => {
      const normalizedWeight = effectiveTotalWeight > 0 ? option.weight : 1;
      const probability = totalWeight > 0 ? normalizedWeight / totalWeight : 0;
      return {
        ...option,
        normalizedWeight,
        probability,
      };
    });
    const tooltipLines = ["Random choice"];
    normalizedOptions.forEach((option) => {
      const label = option.label || "(empty)";
      const weightSuffix = option.hasExplicitWeight ? `, weight ${option.weight}` : "";
      tooltipLines.push(`${formatCaptionChoicePercentage(option.probability)}  ${label}${weightSuffix}`);
    });
    matches.push({
      start: rawMatch.index,
      end: rawMatch.index + rawMatch[0].length,
      raw: rawMatch[0],
      options: normalizedOptions,
      tooltip: tooltipLines.join("\n"),
    });
  }

  return matches;
}

function buildCaptionChoiceTokenMarkup(choiceMatch, options = {}) {
  const {
    className = "caption-choice-token",
    dataAttributes = "",
  } = options;
  const classAttribute = className ? ` class="${escapeCaptionChoiceHtml(className)}"` : "";
  const tooltipAttribute = choiceMatch?.tooltip
    ? ` title="${escapeCaptionChoiceHtml(choiceMatch.tooltip).replace(/\n/g, "&#10;")}"`
    : "";
  return `<span${classAttribute}${tooltipAttribute}${dataAttributes}>${escapeCaptionChoiceHtml(choiceMatch?.raw || "")}</span>`;
}

function buildCaptionChoiceAwareMarkup(text, options = {}) {
  const {
    renderPlainText = (segment) => escapeCaptionChoiceHtml(segment),
    tokenClassName = "caption-choice-token",
    buildTokenDataAttributes = null,
    appendTrailingNewlineSentinel = false,
  } = options;
  const sourceText = String(text ?? "");
  const choiceMatches = parseCaptionChoiceMatches(sourceText);
  if (!choiceMatches.length) {
    let plainMarkup = renderPlainText(sourceText);
    if (appendTrailingNewlineSentinel && sourceText.endsWith("\n")) {
      plainMarkup += "&#8203;";
    }
    return {
      html: plainMarkup,
      hasChoices: false,
      matches: [],
    };
  }

  let html = "";
  let lastIndex = 0;
  choiceMatches.forEach((choiceMatch) => {
    html += renderPlainText(sourceText.slice(lastIndex, choiceMatch.start));
    const dataAttributes = typeof buildTokenDataAttributes === "function"
      ? buildTokenDataAttributes(choiceMatch)
      : "";
    html += buildCaptionChoiceTokenMarkup(choiceMatch, {
      className: tokenClassName,
      dataAttributes,
    });
    lastIndex = choiceMatch.end;
  });
  html += renderPlainText(sourceText.slice(lastIndex));
  if (appendTrailingNewlineSentinel && sourceText.endsWith("\n")) {
    html += "&#8203;";
  }

  return {
    html,
    hasChoices: true,
    matches: choiceMatches,
  };
}

function focusTextInputAtPosition(inputEl, position = null) {
  if (!inputEl) return;
  inputEl.focus();
  const resolvedPosition = Number.isFinite(position)
    ? Math.max(0, Math.min(String(inputEl.value || "").length, Number(position)))
    : String(inputEl.value || "").length;
  if (typeof inputEl.setSelectionRange === "function") {
    inputEl.setSelectionRange(resolvedPosition, resolvedPosition);
  }
}
const settingsCloseBtn = $("#settings-close-btn");
const settingsCancelBtn = $("#settings-cancel-btn");
const settingsSaveBtn = $("#settings-save-btn");
const settingsTabButtons = [...document.querySelectorAll(".settings-tab-btn")];
const settingsPanels = [...document.querySelectorAll(".settings-panel")];
const settingsServerInput = $("#settings-ollama-server");
const settingsPortInput = $("#settings-ollama-port");
const settingsTimeoutInput = $("#settings-ollama-timeout");
const settingsMaxOutputTokensInput = $("#settings-ollama-max-output-tokens");
const settingsModelInput = $("#settings-ollama-model");
const settingsRefreshModelsBtn = $("#settings-refresh-models-btn");
const settingsComfyuiServerInput = $("#settings-comfyui-server");
const settingsComfyuiPortInput = $("#settings-comfyui-port");
const settingsComfyuiWorkflowPathInput = $("#settings-comfyui-workflow-path");
const settingsComfyuiOutputFolderInput = $("#settings-comfyui-output-folder");
const settingsCropAspectRatiosInput = $("#settings-crop-aspect-ratios");
const settingsMaskLatentBaseWidthPresetsInput = $("#settings-mask-latent-base-width-presets");
const settingsHttpsCertInput = $("#settings-https-certfile");
const settingsHttpsKeyInput = $("#settings-https-keyfile");
const settingsHttpsPortInput = $("#settings-https-port");
const settingsRemoteHttpModeInput = $("#settings-remote-http-mode");
const settingsFfmpegPathInput = $("#settings-ffmpeg-path");
const settingsProcessingReservedCoresInput = $("#settings-processing-reserved-cores");
const settingsFfmpegThreadsInput = $("#settings-ffmpeg-threads");
const settingsFfmpegHwaccelInput = $("#settings-ffmpeg-hwaccel");
const settingsVideoProfileInput = $("#settings-video-profile");
const settingsVideoPresetsInput = $("#settings-video-presets");
const settingsVideoPresetsStatus = $("#settings-video-presets-status");
const settingsPromptInput = $("#settings-ollama-prompt");
const settingsGroupPromptInput = $("#settings-ollama-group-prompt");
const settingsAutoFreeTextEnabled = $("#settings-auto-free-text-enabled");
const settingsFreeTextPromptInput = $("#settings-ollama-free-text-prompt");
const settingsRegionSystemPromptInput = $("#settings-ollama-region-system-prompt");
const sentenceListElements = new Map();
let errorToastTimer = null;

function hideErrorToast() {
  if (errorToastTimer) {
    clearTimeout(errorToastTimer);
    errorToastTimer = null;
  }
  errorToast.classList.remove("visible");
}

function showErrorToast(message, options = {}) {
  const text = String(message || "Unexpected error").trim();
  if (!text) return;
  const { autoHideMs = 0 } = options;
  errorToastMessage.textContent = text;
  errorToast.classList.add("visible");
  if (errorToastTimer) clearTimeout(errorToastTimer);
  if (autoHideMs > 0) {
    errorToastTimer = window.setTimeout(() => {
      errorToast.classList.remove("visible");
      errorToastTimer = null;
    }, autoHideMs);
  }
}

errorToastClose.addEventListener("click", hideErrorToast);

window.addEventListener("error", (event) => {
  const message = event?.error?.message || event?.message || "Unexpected error";
  showErrorToast(message);
});

window.addEventListener("unhandledrejection", (event) => {
  const reason = event?.reason;
  const message = reason?.message || (typeof reason === "string" ? reason : "Unexpected async error");
  showErrorToast(message);
});

function makeUiId(prefix) {
  return `${prefix}-${Math.random().toString(36).slice(2, 10)}-${Date.now().toString(36)}`;
}

function createGenerateSparkleIcon() {
  const svgNs = "http://www.w3.org/2000/svg";
  const svg = document.createElementNS(svgNs, "svg");
  svg.setAttribute("viewBox", "0 0 24 24");
  svg.setAttribute("fill", "none");
  svg.setAttribute("aria-hidden", "true");
  svg.setAttribute("focusable", "false");

  const star = document.createElementNS(svgNs, "path");
  star.setAttribute("d", "M12 7.1L12.95 9.75L15.6 10.7L12.95 11.65L12 14.3L11.05 11.65L8.4 10.7L11.05 9.75L12 7.1Z");
  star.setAttribute("fill", "#d8b1ff");
  svg.appendChild(star);

  const sparkleA = document.createElementNS(svgNs, "path");
  sparkleA.setAttribute("d", "M16.7 6.1L17.1 7.25L18.25 7.65L17.1 8.05L16.7 9.2L16.3 8.05L15.15 7.65L16.3 7.25L16.7 6.1Z");
  sparkleA.setAttribute("fill", "#aff3ff");
  svg.appendChild(sparkleA);

  const sparkleB = document.createElementNS(svgNs, "path");
  sparkleB.setAttribute("d", "M8 14.75L8.45 16L9.7 16.45L8.45 16.9L8 18.15L7.55 16.9L6.3 16.45L7.55 16L8 14.75Z");
  sparkleB.setAttribute("fill", "#ffc4f0");
  svg.appendChild(sparkleB);

  return svg;
}

function createGenerateRegionPickerIcon() {
  const svgNs = "http://www.w3.org/2000/svg";
  const svg = document.createElementNS(svgNs, "svg");
  svg.setAttribute("viewBox", "0 0 24 24");
  svg.setAttribute("fill", "none");
  svg.setAttribute("aria-hidden", "true");
  svg.setAttribute("focusable", "false");

  const frame = document.createElementNS(svgNs, "path");
  frame.setAttribute("d", "M4.5 7.5V5.5H9.5M14.5 5.5H19.5V10.5M19.5 14.5V18.5H14.5M9.5 18.5H4.5V13.5");
  frame.setAttribute("stroke", "#9bf4ff");
  frame.setAttribute("stroke-width", "1.7");
  frame.setAttribute("stroke-linecap", "round");
  frame.setAttribute("stroke-linejoin", "round");
  svg.appendChild(frame);

  const arrow = document.createElementNS(svgNs, "path");
  arrow.setAttribute("d", "M11.7 4.2V12L14 9.9L16.3 15.6L18.2 14.8L15.9 9.1L19.4 9L11.7 4.2Z");
  arrow.setAttribute("fill", "#d8b1ff");
  svg.appendChild(arrow);

  const sparkle = document.createElementNS(svgNs, "path");
  sparkle.setAttribute("d", "M7.25 10.7L7.75 12.1L9.15 12.6L7.75 13.1L7.25 14.5L6.75 13.1L5.35 12.6L6.75 12.1L7.25 10.7Z");
  sparkle.setAttribute("fill", "#ffc4f0");
  svg.appendChild(sparkle);

  return svg;
}

function createFilterIcon() {
  const svgNs = "http://www.w3.org/2000/svg";
  const svg = document.createElementNS(svgNs, "svg");
  svg.setAttribute("viewBox", "0 0 24 24");
  svg.setAttribute("fill", "none");
  svg.setAttribute("aria-hidden", "true");
  svg.setAttribute("focusable", "false");

  const path = document.createElementNS(svgNs, "path");
  path.setAttribute("d", "M4 6H20L14 13V18L10 20V13L4 6Z");
  path.setAttribute("stroke", "currentColor");
  path.setAttribute("stroke-width", "1.8");
  path.setAttribute("stroke-linejoin", "round");
  path.setAttribute("stroke-linecap", "round");
  svg.appendChild(path);

  return svg;
}

function createAddPlusIcon() {
  const svgNs = "http://www.w3.org/2000/svg";
  const svg = document.createElementNS(svgNs, "svg");
  svg.setAttribute("viewBox", "0 0 10 10");
  svg.setAttribute("fill", "none");
  svg.setAttribute("aria-hidden", "true");
  svg.setAttribute("focusable", "false");
  svg.classList.add("add-btn-plus");

  const vertical = document.createElementNS(svgNs, "path");
  vertical.setAttribute("d", "M5 1.5V8.5");
  vertical.setAttribute("stroke", "currentColor");
  vertical.setAttribute("stroke-width", "1.6");
  vertical.setAttribute("stroke-linecap", "round");
  svg.appendChild(vertical);

  const horizontal = document.createElementNS(svgNs, "path");
  horizontal.setAttribute("d", "M1.5 5H8.5");
  horizontal.setAttribute("stroke", "currentColor");
  horizontal.setAttribute("stroke-width", "1.6");
  horizontal.setAttribute("stroke-linecap", "round");
  svg.appendChild(horizontal);

  return svg;
}

function initializeFilterButtons() {
  if (!clearFiltersBtn) return;
  clearFiltersBtn.replaceChildren(createFilterIcon());
}

function setGenerateButtonContent(button, label, options = {}) {
  if (!button) return;
  const { iconOnly = false, iconFactory = createGenerateSparkleIcon } = options;
  const buildIcon = typeof iconFactory === "function" ? iconFactory : createGenerateSparkleIcon;
  button.replaceChildren();

  if (iconOnly) {
    const icon = document.createElement("span");
    icon.className = "btn-icon";
    icon.appendChild(buildIcon());
    button.appendChild(icon);
  } else {
    const content = document.createElement("span");
    content.className = "btn-content";

    const icon = document.createElement("span");
    icon.className = "btn-icon";
    icon.appendChild(buildIcon());

    const labelSpan = document.createElement("span");
    labelSpan.className = "btn-label";
    labelSpan.textContent = label || "";

    content.appendChild(icon);
    content.appendChild(labelSpan);
    button.appendChild(content);
  }

  if (iconOnly && label) {
    button.setAttribute("aria-label", label);
  } else if (label) {
    button.removeAttribute("aria-label");
  }
}

