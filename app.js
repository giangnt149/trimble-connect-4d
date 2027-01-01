/* global TrimbleConnectWorkspace, XLSX */

const STORAGE_KEYS = {
  CONFIG: "tc4d_config_v1",
  SCHEDULE: "tc4d_schedule_v1",
  SCHEDULE_META: "tc4d_schedule_meta_v1"
};

const DEFAULT_CONFIG = {
  linkKeys: "PourNumber, POUR_NUMBER, Pour Number, CastUnit, CAST_UNIT_POS, Cast Unit, Ma_Khoi, Pour_ID, Block_ID",
  locationKeys: "Location, Vi_Tri, Ly_Trinh, Station, Zone, Layer, Level, Elevation, Phase, Grid",
  markKeys: "RebarPos, REBAR_POS, BarMark, Mark, Position, Pos, Tag, So_Hieu",
  sizeKeys: "Size, Diameter, NominalDiameter, BarSize, Duong_Kinh, Profile"
};

const DEMO_DATA = {
  "T1-DOT1": {
    block: {
      key: "T1-DOT1",
      source: "Tekla Structures (Pour)",
      name: "Bệ trụ T1 - Đợt đổ 1",
      ifcClass: "IfcFooting / Tekla Pour",
      location: "Trụ T1 | Km0+125.00 | Cao độ +1.50 đến +3.00",
      extra: "Bê tông C30 | V = 48.5 m3"
    },
    rebars: [
      { mark: "T1-B1", size: "Ø25", lengthMm: 6450, qty: 32, weightKg: 794.6, location: "Lớp dưới phương X (L1)" },
      { mark: "T1-B2", size: "Ø25", lengthMm: 5200, qty: 38, weightKg: 760.8, location: "Lớp dưới phương Y (L2)" },
      { mark: "T1-T1", size: "Ø20", lengthMm: 6400, qty: 28, weightKg: 442.6, location: "Lớp trên phương X (T1)" },
      { mark: "T1-C1", size: "Ø14", lengthMm: 1650, qty: 64, weightKg: 127.8, location: "Thép chống cắt / Chân vịt" },
      { mark: "T1-CH1", size: "Ø28", lengthMm: 3200, qty: 24, weightKg: 371.3, location: "Thép chờ thân trụ T1 (4 góc & chu vi)" }
    ]
  },
  "T1-DOT2": {
    block: {
      key: "T1-DOT2",
      source: "Tekla Structures (CastUnit)",
      name: "Thân trụ T1 - Đợt đổ 2",
      ifcClass: "IfcColumn",
      location: "Trụ T1 | Km0+125.00 | Cao độ +3.00 đến +7.50",
      extra: "Bê tông C35 | V = 22.4 m3"
    },
    rebars: [
      { mark: "TT-D1", size: "Ø28", lengthMm: 4950, qty: 24, weightKg: 574.4, location: "Thép chủ dọc chu vi thân trụ" },
      { mark: "TT-D2", size: "Ø12", lengthMm: 4200, qty: 30, weightKg: 111.9, location: "Đai bao ngoài a150" },
      { mark: "TT-D3", size: "Ø10", lengthMm: 1450, qty: 60, weightKg: 53.7, location: "Đai móc C liên kết lõi" }
    ]
  },
  "CONG-C1-K1": {
    block: {
      key: "CONG-C1-K1",
      source: "Civil 3D (Property Set) + Tekla (Rebar)",
      name: "Cống hộp đôi C1 - Đốt K1",
      ifcClass: "IfcBuildingElementProxy / Corridor Solid",
      location: "Lý trình Km0+340.00 | Cọc C14",
      extra: "Khẩu độ 2x(2.5x2.5m) | V = 18.9 m3"
    },
    rebars: [
      { mark: "CH-B1", size: "Ø16", lengthMm: 5600, qty: 22, weightKg: 194.7, location: "Bản đáy - Lớp dưới" },
      { mark: "CH-B2", size: "Ø16", lengthMm: 5600, qty: 22, weightKg: 194.7, location: "Bản nắp - Lớp trên" },
      { mark: "CH-V1", size: "Ø14", lengthMm: 2850, qty: 44, weightKg: 151.7, location: "Thành vách ngoài trái/phải" },
      { mark: "CH-N1", size: "Ø12", lengthMm: 1150, qty: 44, weightKg: 45.0, location: "Thép vút nách góc cống" }
    ]
  }
};

const state = {
  api: null,
  isDemo: false,
  config: loadConfig(),
  scheduleRows: [],
  currentKey: "",
  currentBlockSelection: [], // [{ modelId, objectRuntimeIds }]
  currentRebars: [],         // [{ mark, size, lengthMm, qty, weightKg, location, refs: [{ modelId, runtimeId }] }]
  rebarIndexByKey: null,     // Map<normalizedKey, Array<RebarRaw>>
  indexingPromise: null,
  highlightedRefs: [],
  xrayActive: false,
  debugEvents: []
};

// DOM Elements
const el = {
  connStatus: document.getElementById("connStatus"),
  standaloneBanner: document.getElementById("standaloneBanner"),
  btnEnableDemo: document.getElementById("btnEnableDemo"),
  demoBar: document.getElementById("demoBar"),
  demoSelect: document.getElementById("demoSelect"),
  btnReset3D: document.getElementById("btnReset3D"),
  btnToggleConfig: document.getElementById("btnToggleConfig"),
  configPanel: document.getElementById("configPanel"),
  btnCloseConfig: document.getElementById("btnCloseConfig"),
  btnSaveConfig: document.getElementById("btnSaveConfig"),
  btnResetConfig: document.getElementById("btnResetConfig"),
  btnRefreshCache: document.getElementById("btnRefreshCache"),
  cfgLinkKeys: document.getElementById("cfgLinkKeys"),
  cfgLocationKeys: document.getElementById("cfgLocationKeys"),
  cfgMarkKeys: document.getElementById("cfgMarkKeys"),
  cfgSizeKeys: document.getElementById("cfgSizeKeys"),
  fileSchedule: document.getElementById("fileSchedule"),
  scheduleMeta: document.getElementById("scheduleMeta"),
  selectedEmpty: document.getElementById("selectedEmpty"),
  selectedInfo: document.getElementById("selectedInfo"),
  lblBlockKey: document.getElementById("lblBlockKey"),
  lblBlockSource: document.getElementById("lblBlockSource"),
  lblObjName: document.getElementById("lblObjName"),
  lblObjClass: document.getElementById("lblObjClass"),
  lblObjLocation: document.getElementById("lblObjLocation"),
  lblObjExtra: document.getElementById("lblObjExtra"),
  btnRefreshSelection: document.getElementById("btnRefreshSelection"),
  btnXrayBlock: document.getElementById("btnXrayBlock"),
  btnHighlightAllRebar: document.getElementById("btnHighlightAllRebar"),
  scheduleCount: document.getElementById("scheduleCount"),
  scheduleEmpty: document.getElementById("scheduleEmpty"),
  scheduleTableWrap: document.getElementById("scheduleTableWrap"),
  scheduleBody: document.getElementById("scheduleBody"),
  rebarSummary: document.getElementById("rebarSummary"),
  rebarSearch: document.getElementById("rebarSearch"),
  rebarScanStatus: document.getElementById("rebarScanStatus"),
  rebarEmpty: document.getElementById("rebarEmpty"),
  rebarTableWrap: document.getElementById("rebarTableWrap"),
  rebarBody: document.getElementById("rebarBody"),
  debugProps: document.getElementById("debugProps")
};

// ---------------- INIT ----------------

window.addEventListener("DOMContentLoaded", async () => {
  bindUIEvents();
  populateConfigInputs();
  await initScheduleData();
  await initTrimbleConnection();
});

function bindUIEvents() {
  el.btnEnableDemo.addEventListener("click", enableDemoMode);
  el.demoSelect.addEventListener("change", () => {
    const key = el.demoSelect.value;
    if (key) renderDemoSelection(key);
    else clearSelectionView();
  });

  el.btnToggleConfig.addEventListener("click", () => {
    el.configPanel.classList.toggle("hidden");
  });
  el.btnCloseConfig.addEventListener("click", () => {
    el.configPanel.classList.add("hidden");
  });
  el.btnSaveConfig.addEventListener("click", () => {
    state.config = {
      linkKeys: el.cfgLinkKeys.value.trim() || DEFAULT_CONFIG.linkKeys,
      locationKeys: el.cfgLocationKeys.value.trim() || DEFAULT_CONFIG.locationKeys,
      markKeys: el.cfgMarkKeys.value.trim() || DEFAULT_CONFIG.markKeys,
      sizeKeys: el.cfgSizeKeys.value.trim() || DEFAULT_CONFIG.sizeKeys
    };
    localStorage.setItem(STORAGE_KEYS.CONFIG, JSON.stringify(state.config));
    state.rebarIndexByKey = null;
    el.configPanel.classList.add("hidden");
    if (state.api && !state.isDemo) {
      refreshCurrentSelectionFromViewer();
    }
  });
  el.btnResetConfig.addEventListener("click", () => {
    state.config = { ...DEFAULT_CONFIG };
    localStorage.removeItem(STORAGE_KEYS.CONFIG);
    populateConfigInputs();
  });
  el.btnRefreshCache.addEventListener("click", async () => {
    state.rebarIndexByKey = null;
    state.indexingPromise = null;
    if (state.api && !state.isDemo) {
      await ensureRebarIndex(true);
      await refreshCurrentSelectionFromViewer();
    }
  });

  el.fileSchedule.addEventListener("change", handleScheduleFileUpload);
  el.rebarSearch.addEventListener("input", () => renderRebarTable());

  el.btnReset3D.addEventListener("click", reset3DView);
  el.btnRefreshSelection?.addEventListener("click", refreshCurrentSelectionFromViewer);
  el.btnXrayBlock.addEventListener("click", toggleXrayBlock);
  el.btnHighlightAllRebar.addEventListener("click", highlightAllRebarsInBlock);
}

// ---------------- CONNECTION ----------------

async function initTrimbleConnection() {
  const isEmbedded = window.parent && window.parent !== window && typeof TrimbleConnectWorkspace !== "undefined";
  if (!isEmbedded) {
    setConnectionStatus("standalone", "Chưa nhúng trong Trimble Connect");
    el.standaloneBanner.classList.remove("hidden");
    return;
  }

  try {
    const connectPromise = TrimbleConnectWorkspace.connect(
      window.parent,
      (event, args) => {
        state.debugEvents.unshift({
          t: new Date().toLocaleTimeString(),
          event,
          args
        });
        if (state.debugEvents.length > 5) state.debugEvents.length = 5;

        if (event === "viewer.onSelectionChanged") {
          handleViewerSelectionEvent(args, event);
        } else if (event === "viewer.onPicked") {
          handleViewerPickedEvent(args);
        }
      },
      30000
    );

    // Timeout fallback nếu mở trong iframe khác không phải Trimble Connect
    const timeoutPromise = new Promise((_, reject) =>
      setTimeout(() => reject(new Error("Kết nối Trimble Connect quá thời gian chờ")), 8000)
    );

    state.api = await Promise.race([connectPromise, timeoutPromise]);
    setConnectionStatus("connected", "Đã kết nối Trimble Connect (v4)");
    el.standaloneBanner.classList.add("hidden");

    // Kiểm tra đối tượng đang chọn sẵn lúc mở panel
    await refreshCurrentSelectionFromViewer();
  } catch (err) {
    console.warn("Trimble Connect Workspace API error:", err);
    setConnectionStatus("error", "Không kết nối được Host");
    el.standaloneBanner.classList.remove("hidden");
  }
}

function setConnectionStatus(mode, text) {
  el.connStatus.textContent = text;
  el.connStatus.className = "status-pill";
  if (mode === "connected") el.connStatus.classList.add("status-connected");
  else if (mode === "demo") el.connStatus.classList.add("status-demo");
  else if (mode === "error" || mode === "standalone") el.connStatus.classList.add("status-error");
  else el.connStatus.classList.add("status-connecting");
}

function enableDemoMode() {
  state.isDemo = true;
  setConnectionStatus("demo", "Chế độ Demo (Offline)");
  el.standaloneBanner.classList.add("hidden");
  el.demoBar.classList.remove("hidden");
  el.demoSelect.value = "T1-DOT1";
  renderDemoSelection("T1-DOT1");
}

// ---------------- VIEWER SELECTION ----------------

function normalizeSelectionGroups(raw) {
  if (!raw) return [];

  let list = raw;
  if (!Array.isArray(list)) {
    list = raw.data || raw.selection || raw.selectedEntities || raw.modelObjectIds || (raw.modelId ? [raw] : []);
  }
  if (!Array.isArray(list) && list && typeof list === "object") {
    list = list.modelObjectIds || list.selection || list.selectedEntities || (list.modelId ? [list] : []);
  }
  if (!Array.isArray(list)) return [];

  return list
    .map((g) => {
      if (!g || !g.modelId) return null;
      const ids = g.objectRuntimeIds || g.entityIds || g.runtimeIds || g.ids || [];
      const numericIds = Array.isArray(ids) ? ids.filter((id) => id !== undefined && id !== null) : [];
      if (numericIds.length === 0) return null;
      return {
        modelId: g.modelId,
        objectRuntimeIds: numericIds,
        recursive: g.recursive
      };
    })
    .filter(Boolean);
}

async function refreshCurrentSelectionFromViewer() {
  if (!state.api) return;
  el.selectedEmpty.textContent = "Đang đọc lựa chọn từ Trimble Connect...";

  let rawSelection = null;
  let selectionErr = null;
  try {
    rawSelection = await state.api.viewer.getSelection();
  } catch (err) {
    selectionErr = String(err?.message || err);
    console.error("getSelection failed:", err);
  }

  const groups = normalizeSelectionGroups(rawSelection);
  if (groups.length > 0) {
    await processViewerSelection(groups, "getSelection()");
    return;
  }

  // Fallback: dùng getObjects({ selected: true }) trực tiếp từ ViewerAPI
  let rawSelectedObjects = null;
  let getObjectsErr = null;
  try {
    rawSelectedObjects = await state.api.viewer.getObjects({ selected: true });
    const groupsFromObjects = (rawSelectedObjects || [])
      .filter((m) => m && m.modelId && Array.isArray(m.objects) && m.objects.length > 0)
      .map((m) => ({
        modelId: m.modelId,
        objectRuntimeIds: m.objects.map((o) => o.id ?? o.runtimeId).filter((id) => id !== undefined),
        prefetchedObjects: m.objects
      }))
      .filter((g) => g.objectRuntimeIds.length > 0);

    if (groupsFromObjects.length > 0) {
      await processViewerSelection(groupsFromObjects, "getObjects({ selected: true })");
      return;
    }
  } catch (err2) {
    getObjectsErr = String(err2?.message || err2);
    console.error("getObjects({ selected: true }) failed:", err2);
  }

  clearSelectionView();
  el.selectedEmpty.textContent = "Hãy click chọn 1 khối bê tông (Tekla hoặc Civil 3D) trên mô hình 3D.";
  el.debugProps.textContent = safeJsonStringify({
    note: "Chưa nhận được đối tượng đang chọn từ Trimble Connect.",
    rawSelection,
    selectionErr,
    rawSelectedObjectsCount: Array.isArray(rawSelectedObjects) ? rawSelectedObjects.length : rawSelectedObjects,
    getObjectsErr,
    recentEvents: state.debugEvents
  });
}

async function handleViewerSelectionEvent(args, eventName = "viewer.onSelectionChanged") {
  const groups = normalizeSelectionGroups(args);
  if (groups.length > 0) {
    await processViewerSelection(groups, eventName);
    return;
  }

  // Một số phiên bản Trimble Connect chỉ báo sự kiện rỗng hoặc object lồng nhau; hỏi lại trực tiếp
  await refreshCurrentSelectionFromViewer();
}

async function handleViewerPickedEvent(args) {
  const detail = args?.data || args;
  if (!detail || !detail.modelId || detail.objectRuntimeId === undefined) return;
  setTimeout(async () => {
    if (!state.api || state.isDemo) return;
    try {
      const sel = await state.api.viewer.getSelection();
      const groups = normalizeSelectionGroups(sel);
      if (groups.length > 0) {
        await processViewerSelection(groups, "viewer.onPicked -> getSelection()");
      } else {
        await processViewerSelection(
          [{ modelId: detail.modelId, objectRuntimeIds: [detail.objectRuntimeId] }],
          "viewer.onPicked"
        );
      }
    } catch {
      await processViewerSelection(
        [{ modelId: detail.modelId, objectRuntimeIds: [detail.objectRuntimeId] }],
        "viewer.onPicked"
      );
    }
  }, 60);
}

async function processViewerSelection(selectionInput, sourceEvent = "selection") {
  const rawList = Array.isArray(selectionInput) ? selectionInput : [];
  const validGroups = normalizeSelectionGroups(selectionInput);
  if (validGroups.length === 0) {
    clearSelectionView();
    return;
  }

  state.currentBlockSelection = validGroups;
  const primaryGroup = validGroups[0];
  const primaryRuntimeId = primaryGroup.objectRuntimeIds[0];

  let objProps = rawList[0]?.prefetchedObjects?.[0] || null;
  let propError = null;

  if (!objProps) {
    try {
      const propsArr = await state.api.viewer.getObjectProperties(primaryGroup.modelId, [primaryRuntimeId]);
      objProps = propsArr?.[0] || null;
    } catch (err) {
      propError = String(err?.message || err);
      console.warn("getObjectProperties failed, trying getObjects fallback:", err);
    }
  }

  if (!objProps) {
    try {
      const objsRes = await state.api.viewer.getObjects({
        modelObjectIds: [{ modelId: primaryGroup.modelId, objectRuntimeIds: [primaryRuntimeId] }]
      });
      objProps = objsRes?.[0]?.objects?.[0] || null;
    } catch (err2) {
      propError = propError || String(err2?.message || err2);
      console.warn("getObjects fallback failed:", err2);
    }
  }

  if (!objProps) {
    objProps = {
      id: primaryRuntimeId,
      modelId: primaryGroup.modelId,
      class: "(Không có dữ liệu thuộc tính)",
      properties: []
    };
  }

  try {
    el.debugProps.textContent = safeJsonStringify(
      propError
        ? { _source: sourceEvent, _warning: propError, selection: validGroups, objProps }
        : { _source: sourceEvent, selection: validGroups, objProps }
    );

    const flatProps = flattenObjectProperties(objProps);
    const linkKey = findFirstPropValue(flatProps, splitKeys(state.config.linkKeys));
    const location = findFirstPropValue(flatProps, splitKeys(state.config.locationKeys));
    const objName =
      objProps.product?.name ||
      findFirstPropValue(flatProps, ["Name", "ObjectName", "PartName", "Ten_Khoi", "AssemblyName"]) ||
      `Object #${primaryRuntimeId}`;
    const ifcClass = objProps.class || findFirstPropValue(flatProps, ["IfcType", "Class", "Type"]) || "-";
    const volume = findFirstPropValue(flatProps, ["NetVolume", "Volume", "GrossVolume", "The_Tich"]);
    const material = findFirstPropValue(flatProps, ["Material", "ConcreteGrade", "Vat_Lieu"]);
    const sourceLabel = detectSource(flatProps, objProps);

    state.currentKey = linkKey || "";
    state.xrayActive = false;

    renderSelectedBlockCard({
      key: linkKey || "(Chưa gắn Mã khối)",
      source: sourceLabel,
      name: objName,
      ifcClass,
      location: location || "-",
      extra: [material, volume ? `V = ${volume}` : ""].filter(Boolean).join(" | ") || "-"
    });

    el.btnXrayBlock.disabled = false;
    el.btnHighlightAllRebar.disabled = !linkKey;

    if (linkKey) {
      renderScheduleTable(linkKey, flatProps);
      await loadAndRenderRebarsForKey(linkKey);
    } else {
      renderScheduleTable("", flatProps);
      state.currentRebars = [];
      renderRebarTable();
    }
  } catch (err) {
    console.error("Failed to inspect selected object:", err);
    el.debugProps.textContent = safeJsonStringify({
      _source: sourceEvent,
      selection: validGroups,
      renderError: String(err?.message || err)
    });
  }
}

// ---------------- REBAR INDEXING & MATCHING ----------------

async function ensureRebarIndex(forceRebuild = false) {
  if (!state.api) return new Map();
  if (state.rebarIndexByKey && !forceRebuild) return state.rebarIndexByKey;
  if (state.indexingPromise && !forceRebuild) return state.indexingPromise;

  state.indexingPromise = (async () => {
    const index = new Map();
    el.rebarScanStatus.textContent = "Đang lập chỉ mục cốt thép trên các mô hình đang mở...";

    try {
      const modelObjectsList = await state.api.viewer.getObjects();
      let totalObjs = 0;
      for (const m of modelObjectsList || []) {
        totalObjs += (m.objects || []).length;
      }

      let processed = 0;
      const BATCH_SIZE = 200;
      const linkKeyCandidates = splitKeys(state.config.linkKeys);
      const locationKeyCandidates = splitKeys(state.config.locationKeys);
      const markKeyCandidates = splitKeys(state.config.markKeys);
      const sizeKeyCandidates = splitKeys(state.config.sizeKeys);

      for (const m of modelObjectsList || []) {
        const modelId = m.modelId;
        const runtimeIds = (m.objects || []).map((o) => o.id ?? o.runtimeId).filter((id) => id !== undefined);

        for (let i = 0; i < runtimeIds.length; i += BATCH_SIZE) {
          const chunk = runtimeIds.slice(i, i + BATCH_SIZE);
          const propsList = await state.api.viewer.getObjectProperties(modelId, chunk);

          for (const obj of propsList || []) {
            const flat = flattenObjectProperties(obj);
            if (!isRebarObject(obj, flat)) continue;

            const linkVal = findFirstPropValue(flat, linkKeyCandidates);
            if (!linkVal) continue;

            const normKey = normalizeKey(linkVal);
            const mark = findFirstPropValue(flat, markKeyCandidates) || obj.product?.name || `#${obj.id}`;
            const size = findFirstPropValue(flat, sizeKeyCandidates) || "-";
            const lengthRaw = findFirstPropValue(flat, ["Length", "TotalLength", "BarLength", "Chieu_Dai"]);
            const weightRaw = findFirstPropValue(flat, ["Weight", "TotalWeight", "Mass", "Khoi_Luong"]);
            const location = findFirstPropValue(flat, locationKeyCandidates) || "-";

            if (!index.has(normKey)) index.set(normKey, []);
            index.get(normKey).push({
              modelId,
              runtimeId: obj.id ?? obj.runtimeId,
              mark: String(mark),
              size: formatDiameter(size),
              lengthMm: parseNumber(lengthRaw),
              weightKg: parseNumber(weightRaw),
              location: String(location)
            });
          }

          processed += chunk.length;
          el.rebarScanStatus.textContent = `Đang quét thép: ${processed}/${totalObjs} đối tượng...`;
        }
      }

      state.rebarIndexByKey = index;
      el.rebarScanStatus.textContent = `Đã lập chỉ mục xong (${index.size} mã khối có thép).`;
    } catch (err) {
      console.error("Rebar indexing error:", err);
      el.rebarScanStatus.textContent = "Lỗi khi quét danh sách thép từ Viewer.";
    } finally {
      state.indexingPromise = null;
    }

    return state.rebarIndexByKey || new Map();
  })();

  return state.indexingPromise;
}

async function loadAndRenderRebarsForKey(linkKey) {
  const index = await ensureRebarIndex(false);
  const rawList = index.get(normalizeKey(linkKey)) || [];
  state.currentRebars = groupRebars(rawList);
  renderRebarTable();
}

function groupRebars(rawList) {
  const groups = new Map();
  for (const item of rawList) {
    const groupKey = `${item.mark}||${item.size}||${item.lengthMm}||${item.location}`;
    if (!groups.has(groupKey)) {
      groups.set(groupKey, {
        mark: item.mark,
        size: item.size,
        lengthMm: item.lengthMm,
        qty: 0,
        weightKg: 0,
        location: item.location,
        refs: []
      });
    }
    const g = groups.get(groupKey);
    g.qty += 1;
    g.weightKg += item.weightKg || 0;
    g.refs.push({ modelId: item.modelId, runtimeId: item.runtimeId });
  }
  return Array.from(groups.values());
}

// ---------------- SCHEDULE LOADER ----------------

async function initScheduleData() {
  const saved = localStorage.getItem(STORAGE_KEYS.SCHEDULE);
  const savedMeta = localStorage.getItem(STORAGE_KEYS.SCHEDULE_META);
  if (saved) {
    try {
      state.scheduleRows = JSON.parse(saved);
      el.scheduleMeta.textContent = savedMeta || `Đã nạp ${state.scheduleRows.length} dòng tiến độ (đã lưu).`;
      return;
    } catch {
      localStorage.removeItem(STORAGE_KEYS.SCHEDULE);
    }
  }

  // Thử nạp file mẫu mặc định đi kèm thư mục
  try {
    const resp = await fetch("./Mau_TienDo_4D.csv");
    if (resp.ok) {
      const text = await resp.text();
      const rows = parseCsvText(text);
      state.scheduleRows = normalizeScheduleRows(rows);
      el.scheduleMeta.textContent = `Đang dùng file mẫu (${state.scheduleRows.length} đầu việc). Bạn có thể nạp file riêng.`;
    }
  } catch {
    // Bỏ qua khi mở bằng file://
  }
}

async function handleScheduleFileUpload(evt) {
  const file = evt.target.files?.[0];
  if (!file) return;

  try {
    const ext = file.name.split(".").pop().toLowerCase();
    let rawRows = [];

    if (ext === "json") {
      const text = await file.text();
      const parsed = JSON.parse(text);
      rawRows = Array.isArray(parsed) ? parsed : parsed.rows || [];
    } else if (ext === "csv") {
      const text = await file.text();
      rawRows = parseCsvText(text);
    } else if (typeof XLSX !== "undefined") {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: "array", cellDates: true });
      const firstSheet = wb.Sheets[wb.SheetNames[0]];
      rawRows = XLSX.utils.sheet_to_json(firstSheet, { defval: "" });
    } else {
      alert("Không tải được thư viện đọc Excel (SheetJS). Hãy lưu file dưới dạng CSV UTF-8 hoặc JSON.");
      return;
    }

    state.scheduleRows = normalizeScheduleRows(rawRows);
    const metaText = `${file.name} (${state.scheduleRows.length} đầu việc)`;
    el.scheduleMeta.textContent = metaText;
    localStorage.setItem(STORAGE_KEYS.SCHEDULE, JSON.stringify(state.scheduleRows));
    localStorage.setItem(STORAGE_KEYS.SCHEDULE_META, metaText);

    if (state.currentKey) {
      renderScheduleTable(state.currentKey, null);
    }
  } catch (err) {
    console.error(err);
    alert("Lỗi đọc file tiến độ: " + err.message);
  } finally {
    evt.target.value = "";
  }
}

function normalizeScheduleRows(rawRows) {
  return (rawRows || [])
    .map((r) => {
      const map = {};
      for (const [k, v] of Object.entries(r)) {
        map[normalizeKey(k)] = v;
      }
      const key =
        map.makhoi || map.pournumber || map.pourid || map.castunit || map.blockid || map.khoi || "";
      const taskId = map.macv || map.taskid || map.id || "";
      const taskName = map.tencongviec || map.congviec || map.taskname || map.name || "";
      const planStart = formatDateVal(map.kehoachbatdau || map.kehoachbd || map.planstart || map.start);
      const planEnd = formatDateVal(map.kehoachketthuc || map.kehoachkt || map.planend || map.end || map.finish);
      const actualStart = formatDateVal(map.thuctebatdau || map.thuctebd || map.actualstart);
      const actualEnd = formatDateVal(map.thucteketthuc || map.thuctekt || map.actualend);
      const progress = parseNumber(map.tiendo || map.hoanthanh || map.progress || map["%"] || 0);
      const status = String(map.trangthai || map.status || "").trim();
      const note = String(map.ghichu || map.note || "").trim();

      return {
        key: String(key).trim(),
        normKey: normalizeKey(key),
        taskId: String(taskId).trim(),
        taskName: String(taskName).trim(),
        planStart,
        planEnd,
        actualStart,
        actualEnd,
        progress: Math.max(0, Math.min(100, progress || 0)),
        status,
        note
      };
    })
    .filter((row) => row.normKey || row.taskName);
}

// ---------------- RENDERING ----------------

function renderDemoSelection(key) {
  const item = DEMO_DATA[key];
  if (!item) {
    clearSelectionView();
    return;
  }
  state.currentKey = item.block.key;
  state.currentBlockSelection = [];
  state.currentRebars = item.rebars.map((r) => ({ ...r, refs: [] }));

  renderSelectedBlockCard(item.block);
  el.btnXrayBlock.disabled = true;
  el.btnHighlightAllRebar.disabled = true;
  el.debugProps.textContent = JSON.stringify(item.block, null, 2);

  renderScheduleTable(item.block.key, null);
  renderRebarTable();
}

function clearSelectionView() {
  state.currentKey = "";
  state.currentBlockSelection = [];
  state.currentRebars = [];
  el.selectedEmpty.classList.remove("hidden");
  el.selectedInfo.classList.add("hidden");
  el.btnXrayBlock.disabled = true;
  el.btnHighlightAllRebar.disabled = true;
  el.debugProps.textContent = "Chưa chọn đối tượng nào.";
  renderScheduleTable("", null);
  renderRebarTable();
}

function renderSelectedBlockCard(info) {
  el.selectedEmpty.classList.add("hidden");
  el.selectedInfo.classList.remove("hidden");
  el.lblBlockKey.textContent = info.key;
  el.lblBlockSource.textContent = info.source;
  el.lblObjName.textContent = info.name;
  el.lblObjClass.textContent = info.ifcClass;
  el.lblObjLocation.textContent = info.location;
  el.lblObjExtra.textContent = info.extra;
}

function renderScheduleTable(key, flatModelProps) {
  const norm = normalizeKey(key);
  let matched = norm ? state.scheduleRows.filter((r) => r.normKey === norm) : [];

  // Fallback: nếu không có trong file Excel/CSV, kiểm tra thuộc tính tiến độ gắn sẵn trên mô hình
  if (matched.length === 0 && flatModelProps) {
    const taskName = findFirstPropValue(flatModelProps, ["Ten_Cong_Viec", "TaskName", "Task_Name"]);
    const planStart = findFirstPropValue(flatModelProps, ["Plan_Start", "KeHoach_BD", "StartDate"]);
    const planEnd = findFirstPropValue(flatModelProps, ["Plan_End", "KeHoach_KT", "EndDate"]);
    const status = findFirstPropValue(flatModelProps, ["Status", "TrangThai", "ProgressStatus"]);
    if (taskName || planStart || planEnd || status) {
      matched = [
        {
          key,
          taskId: findFirstPropValue(flatModelProps, ["Task_ID", "TaskId"]) || "-",
          taskName: taskName || "Công tác theo thuộc tính mô hình",
          planStart: planStart || "-",
          planEnd: planEnd || "-",
          actualStart: findFirstPropValue(flatModelProps, ["Actual_Start", "ThucTe_BD"]) || "-",
          actualEnd: findFirstPropValue(flatModelProps, ["Actual_End", "ThucTe_KT"]) || "-",
          progress: parseNumber(findFirstPropValue(flatModelProps, ["Progress", "TienDo"])) || 0,
          status: status || "-"
        }
      ];
    }
  }

  el.scheduleCount.textContent = `${matched.length} đầu việc`;
  el.scheduleBody.innerHTML = "";

  if (matched.length === 0) {
    el.scheduleEmpty.classList.remove("hidden");
    el.scheduleTableWrap.classList.add("hidden");
    return;
  }

  el.scheduleEmpty.classList.add("hidden");
  el.scheduleTableWrap.classList.remove("hidden");

  for (const row of matched) {
    const tr = document.createElement("tr");
    const stClass = classifyStatus(row.status, row.progress);
    tr.innerHTML = `
      <td><strong>${escapeHtml(row.taskId || "-")}</strong><br/><span>${escapeHtml(row.taskName)}</span></td>
      <td>${escapeHtml(row.planStart || "-")}<br/>&rarr; ${escapeHtml(row.planEnd || "-")}</td>
      <td>${escapeHtml(row.actualStart || "-")}<br/>&rarr; ${escapeHtml(row.actualEnd || "-")}</td>
      <td>
        <div class="prog-wrap">
          <div class="prog-bar"><div class="prog-fill" style="width:${row.progress}%"></div></div>
          <span>${row.progress}%</span>
        </div>
      </td>
      <td><span class="st-tag ${stClass}">${escapeHtml(row.status || "-")}</span></td>
    `;
    el.scheduleBody.appendChild(tr);
  }
}

function renderRebarTable() {
  const q = normalizeKey(el.rebarSearch.value);
  const filtered = state.currentRebars.filter((r) => {
    if (!q) return true;
    const hay = normalizeKey(`${r.mark} ${r.size} ${r.location}`);
    return hay.includes(q);
  });

  const totalQty = filtered.reduce((acc, r) => acc + (r.qty || 0), 0);
  const totalKg = filtered.reduce((acc, r) => acc + (r.weightKg || 0), 0);
  el.rebarSummary.textContent = `${totalQty} thanh | ${totalKg.toFixed(1)} kg`;
  el.rebarBody.innerHTML = "";

  if (filtered.length === 0) {
    el.rebarEmpty.classList.remove("hidden");
    el.rebarTableWrap.classList.add("hidden");
    return;
  }

  el.rebarEmpty.classList.add("hidden");
  el.rebarTableWrap.classList.remove("hidden");

  filtered.forEach((r) => {
    const tr = document.createElement("tr");
    tr.className = r.refs && r.refs.length > 0 ? "clickable" : "";
    tr.innerHTML = `
      <td><strong>${escapeHtml(r.mark)}</strong></td>
      <td>${escapeHtml(r.size)}</td>
      <td>${r.lengthMm ? Math.round(r.lengthMm) : "-"}</td>
      <td>${r.qty}</td>
      <td>${r.weightKg ? r.weightKg.toFixed(1) : "-"}</td>
      <td>${escapeHtml(r.location)}</td>
    `;

    if (r.refs && r.refs.length > 0) {
      tr.addEventListener("click", () => {
        document.querySelectorAll("#rebarBody tr.active-row").forEach((n) => n.classList.remove("active-row"));
        tr.classList.add("active-row");
        focusRebarIn3D(r.refs);
      });
    }
    el.rebarBody.appendChild(tr);
  });
}

// ---------------- 3D INTERACTIONS ----------------

async function toggleXrayBlock() {
  if (!state.api || state.currentBlockSelection.length === 0) return;
  state.xrayActive = !state.xrayActive;
  try {
    await state.api.viewer.setObjectState(
      { modelObjectIds: state.currentBlockSelection },
      { opacity: state.xrayActive ? 0.2 : 1.0 }
    );
    el.btnXrayBlock.textContent = state.xrayActive ? "Hiện đặc bê tông" : "Làm mờ bê tông";
  } catch (err) {
    console.error("toggleXrayBlock failed:", err);
  }
}

async function highlightAllRebarsInBlock() {
  if (!state.api || state.currentRebars.length === 0) return;
  const allRefs = state.currentRebars.flatMap((r) => r.refs || []);
  await focusRebarIn3D(allRefs, "#f59e0b");
}

async function focusRebarIn3D(refs, colorHex = "#ef4444") {
  if (!state.api || !refs || refs.length === 0) return;

  const grouped = groupRefsByModel(refs);
  try {
    // Khôi phục màu thanh thép đã highlight trước đó
    if (state.highlightedRefs.length > 0) {
      await state.api.viewer.setObjectState(
        { modelObjectIds: groupRefsByModel(state.highlightedRefs) },
        { color: "reset", opacity: 1.0 }
      );
    }

    // Làm mờ khối bê tông đang chọn để nhìn rõ thép bên trong
    if (state.currentBlockSelection.length > 0) {
      await state.api.viewer.setObjectState(
        { modelObjectIds: state.currentBlockSelection },
        { opacity: 0.2 }
      );
      state.xrayActive = true;
      el.btnXrayBlock.textContent = "Hiện đặc bê tông";
    }

    // Tô màu và chọn thanh thép
    await state.api.viewer.setObjectState(
      { modelObjectIds: grouped },
      { color: colorHex, opacity: 1.0, visible: true }
    );
    await state.api.viewer.setSelection({ modelObjectIds: grouped }, "set");
    await state.api.viewer.setCamera({ modelObjectIds: grouped });

    state.highlightedRefs = refs;
  } catch (err) {
    console.error("focusRebarIn3D failed:", err);
  }
}

async function reset3DView() {
  if (state.isDemo) {
    document.querySelectorAll("#rebarBody tr.active-row").forEach((n) => n.classList.remove("active-row"));
    return;
  }
  if (!state.api) return;
  try {
    await state.api.viewer.setObjectState(undefined, { color: "reset", opacity: 1.0, visible: true });
    await state.api.viewer.setSelection({ modelObjectIds: [] }, "set");
    state.highlightedRefs = [];
    state.xrayActive = false;
    el.btnXrayBlock.textContent = "Làm mờ bê tông";
    document.querySelectorAll("#rebarBody tr.active-row").forEach((n) => n.classList.remove("active-row"));
  } catch (err) {
    console.error("reset3DView failed:", err);
  }
}

// ---------------- HELPERS ----------------

function loadConfig() {
  try {
    const raw = localStorage.getItem(STORAGE_KEYS.CONFIG);
    return raw ? { ...DEFAULT_CONFIG, ...JSON.parse(raw) } : { ...DEFAULT_CONFIG };
  } catch {
    return { ...DEFAULT_CONFIG };
  }
}

function populateConfigInputs() {
  el.cfgLinkKeys.value = state.config.linkKeys;
  el.cfgLocationKeys.value = state.config.locationKeys;
  el.cfgMarkKeys.value = state.config.markKeys;
  el.cfgSizeKeys.value = state.config.sizeKeys;
}

function splitKeys(str) {
  return String(str || "")
    .split(",")
    .map((s) => s.trim())
    .filter(Boolean);
}

function normalizeKey(str) {
  return String(str || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/đ/g, "d")
    .replace(/Đ/g, "D")
    .toLowerCase()
    .replace(/[^a-z0-9]/g, "");
}

function flattenObjectProperties(objProps) {
  const flat = new Map();
  const sets = objProps?.properties || [];

  for (const item of sets) {
    if (Array.isArray(item.properties)) {
      const psetName = item.name || "";
      for (const prop of item.properties) {
        if (prop && prop.name !== undefined && prop.value !== undefined && prop.value !== "") {
          const nk = normalizeKey(prop.name);
          if (!flat.has(nk)) flat.set(nk, prop.value);
          if (psetName) flat.set(normalizeKey(`${psetName}.${prop.name}`), prop.value);
        }
      }
    } else if (item && item.name !== undefined && item.value !== undefined && item.value !== "") {
      const nk = normalizeKey(item.name);
      if (!flat.has(nk)) flat.set(nk, item.value);
    }
  }
  return flat;
}

function findFirstPropValue(flatMap, candidateNames) {
  for (const name of candidateNames) {
    const val = flatMap.get(normalizeKey(name));
    if (val !== undefined && val !== null && String(val).trim() !== "") {
      return String(val).trim();
    }
  }
  return "";
}

function isRebarObject(objProps, flatMap) {
  const cls = String(objProps?.class || "").toLowerCase();
  if (cls.includes("reinforcing") || cls.includes("rebar") || cls.includes("tendon")) {
    return true;
  }
  const typeVal = findFirstPropValue(flatMap, ["ObjectType", "Type", "IfcType"]).toLowerCase();
  if (typeVal.includes("reinforcing") || typeVal.includes("rebar")) {
    return true;
  }
  return Boolean(findFirstPropValue(flatMap, splitKeys(state.config.markKeys)));
}

function detectSource(flatMap, objProps) {
  const keys = Array.from(flatMap.keys()).join(" ");
  if (keys.includes("teklapour") || keys.includes("pournumber") || keys.includes("castunit")) {
    return "Tekla Structures";
  }
  if (keys.includes("corridor") || keys.includes("lytrinh") || keys.includes("civil3d")) {
    return "Civil 3D";
  }
  return objProps?.class || "IFC Model";
}

function groupRefsByModel(refs) {
  const byModel = new Map();
  for (const r of refs) {
    if (!byModel.has(r.modelId)) byModel.set(r.modelId, []);
    byModel.get(r.modelId).push(r.runtimeId);
  }
  return Array.from(byModel.entries()).map(([modelId, objectRuntimeIds]) => ({
    modelId,
    objectRuntimeIds
  }));
}

function parseNumber(val) {
  if (typeof val === "number") return Number.isFinite(val) ? val : 0;
  const cleaned = String(val || "").replace(/[^0-9.,-]/g, "").replace(",", ".");
  const n = parseFloat(cleaned);
  return Number.isFinite(n) ? n : 0;
}

function formatDiameter(val) {
  const s = String(val || "").trim();
  if (!s || s === "-") return "-";
  if (s.startsWith("Ø") || s.toUpperCase().startsWith("D")) return s;
  const n = parseNumber(s);
  return n > 0 ? `Ø${n}` : s;
}

function formatDateVal(val) {
  if (!val) return "";
  if (val instanceof Date && !isNaN(val)) {
    const d = String(val.getDate()).padStart(2, "0");
    const m = String(val.getMonth() + 1).padStart(2, "0");
    const y = val.getFullYear();
    return `${d}/${m}/${y}`;
  }
  return String(val).trim();
}

function classifyStatus(statusText, progress) {
  const s = normalizeKey(statusText);
  if (s.includes("cham") || s.includes("tre") || s.includes("delay") || s.includes("late")) return "st-late";
  if (s.includes("hoanthanh") || s.includes("xong") || s.includes("done") || progress >= 100) return "st-done";
  if (s.includes("dang") || s.includes("doing") || s.includes("progress") || progress > 0) return "st-doing";
  return "st-todo";
}

function parseCsvText(csvText) {
  const clean = csvText.replace(/^\uFEFF/, "");
  const lines = clean.split(/\r?\n/).filter((l) => l.trim() !== "");
  if (lines.length < 2) return [];

  const splitLine = (line) => {
    const out = [];
    let cur = "";
    let inQuotes = false;
    for (let i = 0; i < line.length; i++) {
      const ch = line[i];
      if (ch === '"') {
        if (inQuotes && line[i + 1] === '"') {
          cur += '"';
          i++;
        } else {
          inQuotes = !inQuotes;
        }
      } else if (ch === "," && !inQuotes) {
        out.push(cur);
        cur = "";
      } else {
        cur += ch;
      }
    }
    out.push(cur);
    return out.map((c) => c.trim());
  };

  const headers = splitLine(lines[0]);
  return lines.slice(1).map((line) => {
    const cols = splitLine(line);
    const obj = {};
    headers.forEach((h, idx) => {
      obj[h] = cols[idx] ?? "";
    });
    return obj;
  });
}

function safeJsonStringify(obj) {
  return JSON.stringify(
    obj,
    (_, val) => (typeof val === "bigint" ? val.toString() : val),
    2
  );
}

function escapeHtml(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}
