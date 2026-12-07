import { useEffect, useMemo, useRef, useState } from "react";
import { Workbook } from "@fortune-sheet/react";
import "@fortune-sheet/react/dist/index.css";
import "./sheet-excel.css";
import * as XLSX from "xlsx";
import {
  createUserWithEmailAndPassword,
  onAuthStateChanged,
  signInWithEmailAndPassword,
  signOut,
  updateProfile,
} from "firebase/auth";
import {
  addDoc,
  collection,
  deleteDoc,
  deleteField,
  doc,
  getDocs,
  limit,
  onSnapshot,
  or,
  orderBy,
  query,
  serverTimestamp,
  setDoc,
  Timestamp,
  updateDoc,
  where,
} from "firebase/firestore";
import { onDisconnect, onValue, ref, remove, set } from "firebase/database";
import { auth, db, rtdb } from "./firebase";

const BRAND_NAME = "СКАМ КОНТОРА";
const COLORS = ["#f59e0b", "#38bdf8", "#34d399", "#a78bfa", "#fb7185", "#2dd4bf"];

const ROLE_LABELS = {
  owner: "Владелец",
  admin: "Админ таблицы",
  editor: "Редактор",
  viewer: "Только просмотр",
};

const STYLE_KEYS = ["bg", "fc", "ff", "fs", "bl", "it", "cl", "un", "ht", "vt", "tb"];

const ui = {
  page: {
    minHeight: "100vh",
    background:
      "radial-gradient(circle at 15% 0%, rgba(245, 158, 11, 0.08), transparent 40%), radial-gradient(circle at 85% 10%, rgba(56, 189, 248, 0.07), transparent 45%), #090b10",
    color: "#f3f4f6",
    fontFamily:
      'Inter, -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif',
    boxSizing: "border-box",
  },
  container: {
    maxWidth: 1080,
    margin: "0 auto",
    padding: "32px 24px 56px",
  },
  header: {
    display: "flex",
    flexWrap: "wrap",
    gap: 16,
    alignItems: "center",
    justifyContent: "space-between",
    padding: "14px 24px",
    borderBottom: "1px solid rgba(255, 255, 255, 0.08)",
    background: "rgba(13, 17, 26, 0.88)",
    backdropFilter: "blur(14px)",
    position: "sticky",
    top: 0,
    zIndex: 20,
  },
  card: {
    background: "rgba(17, 22, 34, 0.88)",
    border: "1px solid rgba(255, 255, 255, 0.08)",
    borderRadius: 16,
    boxShadow: "0 20px 45px rgba(0, 0, 0, 0.45)",
  },
  input: {
    padding: "11px 14px",
    borderRadius: 10,
    border: "1px solid rgba(255, 255, 255, 0.14)",
    background: "#0d111a",
    color: "#f9fafb",
    fontSize: 14,
    outline: "none",
    boxSizing: "border-box",
  },
  select: {
    padding: "9px 12px",
    borderRadius: 10,
    border: "1px solid rgba(255, 255, 255, 0.14)",
    background: "#0d111a",
    color: "#f9fafb",
    fontSize: 13,
    outline: "none",
    cursor: "pointer",
  },
  btnPrimary: {
    padding: "11px 18px",
    borderRadius: 10,
    border: "none",
    background: "linear-gradient(135deg, #fbbf24 0%, #d97706 100%)",
    color: "#090b10",
    fontWeight: 700,
    fontSize: 14,
    cursor: "pointer",
    boxShadow: "0 8px 20px rgba(245, 158, 11, 0.25)",
    whiteSpace: "nowrap",
  },
  btnGhost: {
    padding: "9px 14px",
    borderRadius: 10,
    border: "1px solid rgba(255, 255, 255, 0.12)",
    background: "rgba(255, 255, 255, 0.04)",
    color: "#e5e7eb",
    fontWeight: 500,
    fontSize: 13,
    cursor: "pointer",
    whiteSpace: "nowrap",
  },
  btnAccentOutline: {
    padding: "9px 15px",
    borderRadius: 10,
    border: "1px solid rgba(251, 191, 36, 0.45)",
    background: "rgba(251, 191, 36, 0.12)",
    color: "#fcd34d",
    fontWeight: 600,
    fontSize: 13,
    cursor: "pointer",
    whiteSpace: "nowrap",
  },
  btnDanger: {
    padding: "8px 12px",
    borderRadius: 10,
    border: "1px solid rgba(248, 113, 113, 0.3)",
    background: "rgba(239, 68, 68, 0.12)",
    color: "#fca5a5",
    fontWeight: 600,
    fontSize: 12,
    cursor: "pointer",
    whiteSpace: "nowrap",
  },
};

function toColName(colIndex) {
  let name = "";
  let idx = colIndex;
  while (idx >= 0) {
    name = String.fromCharCode((idx % 26) + 65) + name;
    idx = Math.floor(idx / 26) - 1;
  }
  return name;
}

function formatCellRef(r, c) {
  if (typeof r !== "number" || typeof c !== "number" || r < 0 || c < 0) {
    return "—";
  }
  return `${toColName(c)}${r + 1}`;
}

function slugifyTitle(title) {
  return (
    String(title || "table")
      .trim()
      .toLowerCase()
      .replace(/\s+/g, "-")
      .replace(/[^a-zа-яё0-9_-]/gi, "")
      .slice(0, 60) || "table"
  );
}

function setSheetUrl(sheetId, title) {
  try {
    const url = new URL(window.location.href);
    if (sheetId) {
      url.searchParams.set("sheet", sheetId);
      url.searchParams.set("name", slugifyTitle(title));
      sessionStorage.setItem("activeSheetId", sheetId);
    } else {
      url.searchParams.delete("sheet");
      url.searchParams.delete("name");
      sessionStorage.removeItem("activeSheetId");
    }
    window.history.replaceState({}, "", url.toString());
  } catch {
    // ignore URL errors in restricted contexts
  }
}

function getInitialSheetIdFromUrlOrStorage() {
  try {
    const params = new URLSearchParams(window.location.search);
    return params.get("sheet") || sessionStorage.getItem("activeSheetId") || "";
  } catch {
    return "";
  }
}

function createDefaultSheets() {
  return [
    {
      name: "Лист 1",
      color: "",
      status: 1,
      order: 0,
      row: 50,
      column: 20,
      celldata: [],
    },
  ];
}

function sanitizeCellObject(val) {
  if (val === null || val === undefined) {
    return { v: "", m: "" };
  }
  if (typeof val === "object") {
    const rawV = val.v !== undefined && val.v !== null ? val.v : "";
    const safeV =
      typeof rawV === "number" || typeof rawV === "boolean" ? rawV : String(rawV);
    const safeM =
      val.m !== undefined && val.m !== null ? String(val.m) : String(safeV);

    const obj = { v: safeV, m: safeM };
    if (val.f) {
      const fStr = String(val.f).trim();
      if (fStr) obj.f = fStr.startsWith("=") ? fStr : `=${fStr}`;
    }

    STYLE_KEYS.forEach((k) => {
      if (val[k] !== undefined && val[k] !== null && val[k] !== "") {
        obj[k] = val[k];
      }
    });

    return obj;
  }

  const safeVal =
    typeof val === "number" || typeof val === "boolean" ? val : String(val);
  return { v: safeVal, m: String(safeVal) };
}

function hasMeaningfulCellData(cellObj) {
  if (!cellObj) return false;
  if (cellObj.f) return true;
  if (cellObj.v !== "" && cellObj.v !== null && cellObj.v !== undefined) return true;
  if (cellObj.m !== "" && cellObj.m !== null && cellObj.m !== undefined) return true;
  return STYLE_KEYS.some(
    (k) => cellObj[k] !== undefined && cellObj[k] !== null && cellObj[k] !== ""
  );
}

function sanitizeSheets(sheets) {
  if (!Array.isArray(sheets) || sheets.length === 0) {
    return createDefaultSheets();
  }

  return sheets.map((sheet, index) => {
    const cellMap = new Map();

    if (Array.isArray(sheet.celldata)) {
      sheet.celldata.forEach((item) => {
        if (!item || typeof item.r !== "number" || typeof item.c !== "number") return;
        const cleanCell = sanitizeCellObject(item.v);
        if (hasMeaningfulCellData(cleanCell)) {
          cellMap.set(`${item.r}:${item.c}`, { r: item.r, c: item.c, v: cleanCell });
        }
      });
    }

    if (Array.isArray(sheet.data)) {
      sheet.data.forEach((rowArr, r) => {
        if (!Array.isArray(rowArr)) return;
        rowArr.forEach((cellVal, c) => {
          if (cellVal === null || cellVal === undefined) return;
          const cleanCell = sanitizeCellObject(cellVal);
          if (hasMeaningfulCellData(cleanCell)) {
            cellMap.set(`${r}:${c}`, { r, c, v: cleanCell });
          } else {
            cellMap.delete(`${r}:${c}`);
          }
        });
      });
    }

    return {
      name: String(sheet.name || `Лист ${index + 1}`),
      color: String(sheet.color || ""),
      status: sheet.status === 1 ? 1 : index === 0 ? 1 : 0,
      order: typeof sheet.order === "number" ? sheet.order : index,
      row: Math.max(Number(sheet.row) || 50, 30),
      column: Math.max(Number(sheet.column) || 20, 15),
      celldata: Array.from(cellMap.values()),
    };
  });
}

function buildSheetSignature(sheets) {
  const clean = sanitizeSheets(sheets);
  return JSON.stringify(
    clean.map((s) => ({
      name: s.name,
      celldata: [...(s.celldata || [])]
        .sort((a, b) => (a.r !== b.r ? a.r - b.r : a.c - b.c))
        .map((item) => ({
          r: item.r,
          c: item.c,
          v: item.v,
        })),
    }))
  );
}

function getCellDisplayValue(cell) {
  if (!cell?.v) return "";
  if (cell.v.f) return String(cell.v.f);
  if (cell.v.m !== undefined && cell.v.m !== null && String(cell.v.m) !== "") {
    return String(cell.v.m);
  }
  if (cell.v.v !== undefined && cell.v.v !== null) {
    return String(cell.v.v);
  }
  return "";
}

function describeChangesBetweenSnapshots(prevSheets, nextSheets) {
  const prevMap = new Map();
  (prevSheets || []).forEach((s) => {
    (s.celldata || []).forEach((cell) => {
      prevMap.set(`${s.name}|${formatCellRef(cell.r, cell.c)}`, {
        val: getCellDisplayValue(cell),
        bg: cell.v?.bg || "",
      });
    });
  });

  const nextMap = new Map();
  (nextSheets || []).forEach((s) => {
    (s.celldata || []).forEach((cell) => {
      nextMap.set(`${s.name}|${formatCellRef(cell.r, cell.c)}`, {
        val: getCellDisplayValue(cell),
        bg: cell.v?.bg || "",
      });
    });
  });

  const details = [];
  const allKeys = new Set([...prevMap.keys(), ...nextMap.keys()]);

  allKeys.forEach((key) => {
    const before = prevMap.get(key) || { val: "", bg: "" };
    const after = nextMap.get(key) || { val: "", bg: "" };
    if (before.val === after.val && before.bg === after.bg) return;

    const [, cellRef] = key.split("|");
    if (before.val !== after.val) {
      if (!after.val && before.val) {
        details.push(`${cellRef}: удалено «${before.val}»`);
      } else if (!before.val && after.val) {
        details.push(`${cellRef}: «${after.val}»`);
      } else {
        details.push(`${cellRef}: «${before.val}» → «${after.val}»`);
      }
    } else if (before.bg !== after.bg) {
      details.push(`${cellRef}: заливка`);
    }
  });

  if (details.length === 0) return null;
  if (details.length <= 4) return details.join(", ");
  return `${details.slice(0, 4).join(", ")} (+${details.length - 4})`;
}

function formatLogTime(ts) {
  if (!ts) return "только что";
  const date = ts.toDate
    ? ts.toDate()
    : new Date(ts.seconds ? ts.seconds * 1000 : ts);
  return date.toLocaleString("ru-RU", {
    day: "2-digit",
    month: "2-digit",
    hour: "2-digit",
    minute: "2-digit",
  });
}

function parseExcelBuffer(arrayBuffer) {
  const workbook = XLSX.read(arrayBuffer, {
    type: "array",
    cellFormula: true,
    cellNF: true,
    cellText: true,
    cellStyles: true,
  });
  const sheetNames = workbook.SheetNames || [];
  if (sheetNames.length === 0) {
    return createDefaultSheets();
  }

  return sheetNames.map((sheetName, idx) => {
    const ws = workbook.Sheets[sheetName];
    const celldata = [];
    let maxR = 25;
    let maxC = 12;

    if (ws && ws["!ref"]) {
      const range = XLSX.utils.decode_range(ws["!ref"]);
      maxR = Math.max(maxR, range.e.r);
      maxC = Math.max(maxC, range.e.c);

      for (let r = range.s.r; r <= range.e.r; r += 1) {
        for (let c = range.s.c; c <= range.e.c; c += 1) {
          const addr = XLSX.utils.encode_cell({ r, c });
          const cell = ws[addr];
          if (!cell) continue;

          const hasFormula = Boolean(cell.f);
          const hasValue =
            cell.v !== undefined && cell.v !== null && String(cell.v) !== "";
          const rawFg = cell?.s?.fgColor?.rgb;
          const bgHex = rawFg
            ? `#${String(rawFg).replace(/^#/, "").slice(-6)}`
            : "";

          if (!hasFormula && !hasValue && !bgHex) continue;

          const rawVal = hasValue ? cell.v : "";
          const safeV =
            typeof rawVal === "number" || typeof rawVal === "boolean"
              ? rawVal
              : String(rawVal);
          const safeM =
            cell.w !== undefined && cell.w !== null ? String(cell.w) : String(safeV);

          const cellObj = { v: safeV, m: safeM };
          if (hasFormula) {
            const fStr = String(cell.f).trim();
            cellObj.f = fStr.startsWith("=") ? fStr : `=${fStr}`;
          }
          if (bgHex) {
            cellObj.bg = bgHex;
          }

          celldata.push({ r, c, v: cellObj });
        }
      }
    }

    return {
      name: String(sheetName || `Лист ${idx + 1}`),
      color: "",
      status: idx === 0 ? 1 : 0,
      order: idx,
      row: Math.max(maxR + 20, 50),
      column: Math.max(maxC + 10, 20),
      celldata,
    };
  });
}

function exportSheetsToExcel(sheets, title = "table") {
  const clean = sanitizeSheets(sheets);
  const wb = XLSX.utils.book_new();

  clean.forEach((sheet, idx) => {
    const aoa = [];
    for (const item of sheet.celldata || []) {
      if (!aoa[item.r]) aoa[item.r] = [];
      const val =
        item.v?.f ||
        (item.v?.v !== undefined && item.v?.v !== null ? item.v.v : item.v?.m ?? "");
      aoa[item.r][item.c] = val;
    }
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    const safeName = (sheet.name || `Лист ${idx + 1}`).slice(0, 31);
    XLSX.utils.book_append_sheet(wb, ws, safeName);
  });

  const cleanFileName = `${(title || "table").replace(/[\\/:*?"<>|]/g, "_")}.xlsx`;
  XLSX.writeFile(wb, cleanFileName);
}

export default function App() {
  const [user, setUser] = useState(null);
  const [userProfile, setUserProfile] = useState(null);
  const [authLoading, setAuthLoading] = useState(true);

  const [isRegister, setIsRegister] = useState(false);
  const [nameInput, setNameInput] = useState("");
  const [emailInput, setEmailInput] = useState("");
  const [passwordInput, setPasswordInput] = useState("");
  const [authError, setAuthError] = useState("");

  const initialSheetFromUrlRef = useRef(getInitialSheetIdFromUrlOrStorage());
  const restoredFromUrlRef = useRef(false);

  // "list" | "sheet" | "admin"
  const [viewMode, setViewMode] = useState("list");

  const [sheetsList, setSheetsList] = useState([]);
  const [allUsers, setAllUsers] = useState([]);
  const [activeSheetId, setActiveSheetId] = useState("");
  const [activeSheetDoc, setActiveSheetDoc] = useState(null);
  const [workbookData, setWorkbookData] = useState(createDefaultSheets());
  const [workbookKeyTick, setWorkbookKeyTick] = useState(0);

  const [newSheetTitle, setNewSheetTitle] = useState("");
  const [importingExcel, setImportingExcel] = useState(false);
  const [saveState, setSaveState] = useState("");

  // Редактирование названия в списке таблиц
  const [renamingSheetId, setRenamingSheetId] = useState("");
  const [renamingSheetValue, setRenamingSheetValue] = useState("");

  // Редактирование названия внутри открытой таблицы
  const [isRenamingInside, setIsRenamingInside] = useState(false);
  const [insideTitleValue, setInsideTitleValue] = useState("");
  const renameNoticeRef = useRef("");

  const [showMembersModal, setShowMembersModal] = useState(false);
  const [showHistoryDrawer, setShowHistoryDrawer] = useState(false);
  const [historyItems, setHistoryItems] = useState([]);
  const [revertingLogId, setRevertingLogId] = useState("");

  const [shareEmail, setShareEmail] = useState("");
  const [shareRole, setShareRole] = useState("editor");
  const [shareStatus, setShareStatus] = useState("");

  const [presenceMap, setPresenceMap] = useState({});
  const [activeCellRef, setActiveCellRef] = useState("A1");

  const saveTimerRef = useRef(null);
  const isSavingRef = useRef(false);
  const isApplyingRemoteRef = useRef(false);
  const sessionStartSheetsRef = useRef([]);
  const lastSavedSignatureRef = useRef("");
  const lastLoggedSignatureRef = useRef("");
  const currentSheetsRef = useRef([]);
  const excelInputRef = useRef(null);

  useEffect(() => {
    document.title =
      viewMode === "sheet" && activeSheetDoc?.title
        ? `${activeSheetDoc.title} — ${BRAND_NAME}`
        : BRAND_NAME;
  }, [viewMode, activeSheetDoc?.title]);

  const userColor = useMemo(() => {
    if (!user?.uid) return COLORS[0];
    let hash = 0;
    for (let i = 0; i < user.uid.length; i += 1) {
      hash = (hash + user.uid.charCodeAt(i)) % COLORS.length;
    }
    return COLORS[hash];
  }, [user?.uid]);

  const isGlobalAdmin = Boolean(userProfile?.isAdmin);

  useEffect(() => {
    const unsub = onAuthStateChanged(auth, async (currentUser) => {
      setUser(currentUser);
      setAuthLoading(false);

      if (currentUser) {
        const userRef = doc(db, "users", currentUser.uid);
        await setDoc(
          userRef,
          {
            uid: currentUser.uid,
            email: (currentUser.email || "").toLowerCase(),
            displayName:
              currentUser.displayName || currentUser.email?.split("@")[0] || "Участник",
            updatedAt: serverTimestamp(),
          },
          { merge: true }
        );
      } else {
        setUserProfile(null);
        setViewMode("list");
        setActiveSheetId("");
        setSheetUrl("");
      }
    });
    return () => unsub();
  }, []);

  useEffect(() => {
    if (!user) return;
    const unsub = onSnapshot(doc(db, "users", user.uid), (snap) => {
      if (snap.exists()) {
        setUserProfile({ id: snap.id, ...snap.data() });
      }
    });
    return () => unsub();
  }, [user]);

  useEffect(() => {
    if (!user) {
      setAllUsers([]);
      return;
    }
    const unsub = onSnapshot(collection(db, "users"), (snap) => {
      const list = snap.docs.map((d) => ({ id: d.id, ...d.data() }));
      list.sort((a, b) => (a.email || "").localeCompare(b.email || ""));
      setAllUsers(list);
    });
    return () => unsub();
  }, [user]);

  useEffect(() => {
    if (!user) {
      setSheetsList([]);
      return;
    }

    const q = isGlobalAdmin
      ? query(collection(db, "sheets"))
      : query(
          collection(db, "sheets"),
          or(
            where("ownerId", "==", user.uid),
            where(`roles.${user.uid}`, "in", ["admin", "editor", "viewer"])
          )
        );

    const unsub = onSnapshot(q, (snapshot) => {
      const items = snapshot.docs.map((d) => ({
        id: d.id,
        ...d.data(),
      }));
      items.sort((a, b) => (b.updatedAt?.seconds || 0) - (a.updatedAt?.seconds || 0));
      setSheetsList(items);
    });

    return () => unsub();
  }, [user, isGlobalAdmin]);

  useEffect(() => {
    if (!user || restoredFromUrlRef.current || sheetsList.length === 0) return;
    const targetId = initialSheetFromUrlRef.current;
    if (!targetId) {
      restoredFromUrlRef.current = true;
      return;
    }
    const found = sheetsList.find((item) => item.id === targetId);
    if (found) {
      restoredFromUrlRef.current = true;
      const cleanSheets = sanitizeSheets(found.sheets);
      const initialSig = buildSheetSignature(cleanSheets);
      isApplyingRemoteRef.current = true;
      setActiveSheetId(found.id);
      setActiveSheetDoc({ ...found, sheets: cleanSheets });
      setInsideTitleValue(found.title || "");
      setIsRenamingInside(false);
      renameNoticeRef.current = "";
      setWorkbookData(cleanSheets);
      currentSheetsRef.current = cleanSheets;
      sessionStartSheetsRef.current = cleanSheets;
      lastSavedSignatureRef.current = initialSig;
      lastLoggedSignatureRef.current = initialSig;
      setWorkbookKeyTick((t) => t + 1);
      setSheetUrl(found.id, found.title);
      setViewMode("sheet");
      setTimeout(() => {
        isApplyingRemoteRef.current = false;
      }, 120);
    }
  }, [user, sheetsList]);

  useEffect(() => {
    if (!user || !activeSheetId || viewMode !== "sheet") {
      setActiveSheetDoc(null);
      setHistoryItems([]);
      return;
    }

    const sheetRef = doc(db, "sheets", activeSheetId);
    const unsubSheet = onSnapshot(sheetRef, (snap) => {
      if (!snap.exists()) {
        setActiveSheetDoc(null);
        setSheetUrl("");
        setViewMode("list");
        return;
      }
      const data = { id: snap.id, ...snap.data() };
      setActiveSheetDoc(data);
      if (!isRenamingInside) {
        setInsideTitleValue(data.title || "");
      }
      setSheetUrl(data.id, data.title);

      const nextSheets = sanitizeSheets(data.sheets);
      const nextSig = buildSheetSignature(nextSheets);
      lastSavedSignatureRef.current = nextSig;

      if (!isSavingRef.current && data.lastUpdatedBy && data.lastUpdatedBy !== user.uid) {
        isApplyingRemoteRef.current = true;
        currentSheetsRef.current = nextSheets;
        sessionStartSheetsRef.current = nextSheets;
        lastLoggedSignatureRef.current = nextSig;
        setWorkbookData(nextSheets);
        setWorkbookKeyTick((t) => t + 1);
        setTimeout(() => {
          isApplyingRemoteRef.current = false;
        }, 120);
      }
    });

    const historyQuery = query(
      collection(db, "sheets", activeSheetId, "history"),
      orderBy("createdAt", "desc"),
      limit(30)
    );
    const unsubHistory = onSnapshot(historyQuery, (snap) => {
      setHistoryItems(snap.docs.map((d) => ({ id: d.id, ...d.data() })));
    });

    return () => {
      unsubSheet();
      unsubHistory();
    };
  }, [user, activeSheetId, viewMode, isRenamingInside]);

  useEffect(() => {
    if (!user || !activeSheetId || viewMode !== "sheet") {
      setPresenceMap({});
      return;
    }

    const roomRef = ref(rtdb, `presence/${activeSheetId}`);
    const myPresenceRef = ref(rtdb, `presence/${activeSheetId}/${user.uid}`);

    set(myPresenceRef, {
      uid: user.uid,
      name: user.displayName || user.email?.split("@")[0] || "Участник",
      email: user.email || "",
      color: userColor,
      activeCell: activeCellRef,
      onlineAt: Date.now(),
    });
    onDisconnect(myPresenceRef).remove();

    const unsub = onValue(roomRef, (snap) => {
      setPresenceMap(snap.val() || {});
    });

    return () => {
      unsub();
      remove(myPresenceRef).catch(() => {});
    };
  }, [user, activeSheetId, viewMode, userColor]);

  useEffect(() => {
    if (!user || !activeSheetId || viewMode !== "sheet") return;
    set(ref(rtdb, `presence/${activeSheetId}/${user.uid}/activeCell`), activeCellRef).catch(
      () => {}
    );
  }, [activeCellRef, user, activeSheetId, viewMode]);

  const currentUserSheetRole = useMemo(() => {
    if (!user || !activeSheetDoc) return null;
    if (activeSheetDoc.ownerId === user.uid) return "owner";
    if (isGlobalAdmin) return "admin";
    return activeSheetDoc.roles?.[user.uid] || null;
  }, [user, activeSheetDoc, isGlobalAdmin]);

  const canEdit = useMemo(() => {
    return ["owner", "admin", "editor"].includes(currentUserSheetRole);
  }, [currentUserSheetRole]);

  const canManageSheetMembers = useMemo(() => {
    return ["owner", "admin"].includes(currentUserSheetRole);
  }, [currentUserSheetRole]);

  const canRenameSheet = (sheetItem) => {
    if (!user || !sheetItem) return false;
    if (isGlobalAdmin || sheetItem.ownerId === user.uid) return true;
    return sheetItem.roles?.[user.uid] === "admin";
  };

  const recordExitSaveLog = async (sheetId, summaryText, snapshotSheets) => {
    if (!user || !sheetId || !summaryText) return;
    await addDoc(collection(db, "sheets", sheetId, "history"), {
      actorUid: user.uid,
      actorEmail: user.email || "Участник",
      actorName: user.displayName || user.email?.split("@")[0] || "Участник",
      summary: summaryText,
      snapshot: sanitizeSheets(snapshotSheets),
      createdAt: Timestamp.now(),
    });
  };

  const handleRenameSheet = async (sheetId, currentTitle, rawNextTitle) => {
    const trimmed = String(rawNextTitle || "").trim();
    if (!trimmed || trimmed === currentTitle) {
      setRenamingSheetId("");
      setIsRenamingInside(false);
      return;
    }

    await updateDoc(doc(db, "sheets", sheetId), {
      title: trimmed,
      lastUpdatedBy: user.uid,
      updatedAt: serverTimestamp(),
    });

    setSheetsList((prev) =>
      prev.map((item) => (item.id === sheetId ? { ...item, title: trimmed } : item))
    );

    if (activeSheetId === sheetId) {
      setActiveSheetDoc((prev) => (prev ? { ...prev, title: trimmed } : prev));
      setInsideTitleValue(trimmed);
      setSheetUrl(sheetId, trimmed);
      renameNoticeRef.current = `переименовано «${currentTitle}» → «${trimmed}»`;
    }

    setRenamingSheetId("");
    setIsRenamingInside(false);
  };

  const handleAuthSubmit = async (e) => {
    e.preventDefault();
    setAuthError("");
    try {
      if (isRegister) {
        const cred = await createUserWithEmailAndPassword(auth, emailInput.trim(), passwordInput);
        if (nameInput.trim()) {
          await updateProfile(cred.user, { displayName: nameInput.trim() });
        }
      } else {
        await signInWithEmailAndPassword(auth, emailInput.trim(), passwordInput);
      }
    } catch (err) {
      setAuthError(err.message || "Ошибка авторизации");
    }
  };

  const openSheet = (sheetObj) => {
    const cleanSheets = sanitizeSheets(sheetObj.sheets);
    const initialSig = buildSheetSignature(cleanSheets);
    isApplyingRemoteRef.current = true;
    setActiveSheetId(sheetObj.id);
    setActiveSheetDoc({ ...sheetObj, sheets: cleanSheets });
    setInsideTitleValue(sheetObj.title || "");
    setIsRenamingInside(false);
    renameNoticeRef.current = "";
    setWorkbookData(cleanSheets);
    currentSheetsRef.current = cleanSheets;
    sessionStartSheetsRef.current = cleanSheets;
    lastSavedSignatureRef.current = initialSig;
    lastLoggedSignatureRef.current = initialSig;
    setWorkbookKeyTick((t) => t + 1);
    setShareStatus("");
    setSaveState("");
    setShowMembersModal(false);
    setShowHistoryDrawer(false);
    setSheetUrl(sheetObj.id, sheetObj.title);
    setViewMode("sheet");
    setTimeout(() => {
      isApplyingRemoteRef.current = false;
    }, 120);
  };

  const handleCreateSheet = async (e) => {
    e.preventDefault();
    if (!user) return;
    const title = newSheetTitle.trim() || `Таблица ${sheetsList.length + 1}`;
    const initialSheets = createDefaultSheets();
    const payload = {
      title,
      ownerId: user.uid,
      ownerEmail: user.email || "",
      roles: { [user.uid]: "admin" },
      memberEmails: { [user.uid]: user.email || "" },
      sheets: initialSheets,
      lastUpdatedBy: user.uid,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    };
    const docRef = await addDoc(collection(db, "sheets"), payload);
    setNewSheetTitle("");
    openSheet({ id: docRef.id, ...payload, sheets: initialSheets });
  };

  const handleExcelUpload = async (e) => {
    const file = e.target.files?.[0];
    if (!file || !user) return;
    setImportingExcel(true);
    try {
      const buffer = await file.arrayBuffer();
      const parsedSheets = sanitizeSheets(parseExcelBuffer(buffer));
      const cleanTitle = file.name.replace(/\.(xlsx|xls|csv)$/i, "") || "Таблица из Excel";

      const payload = {
        title: cleanTitle,
        ownerId: user.uid,
        ownerEmail: user.email || "",
        roles: { [user.uid]: "admin" },
        memberEmails: { [user.uid]: user.email || "" },
        sheets: parsedSheets,
        lastUpdatedBy: user.uid,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      };

      const docRef = await addDoc(collection(db, "sheets"), payload);
      setSheetsList((prev) => [
        {
          id: docRef.id,
          ...payload,
          updatedAt: { seconds: Math.floor(Date.now() / 1000) },
        },
        ...prev.filter((item) => item.id !== docRef.id),
      ]);

      openSheet({ id: docRef.id, ...payload, sheets: parsedSheets });
    } catch (err) {
      alert(`Ошибка импорта Excel: ${err.message}`);
    } finally {
      setImportingExcel(false);
      e.target.value = "";
    }
  };

  const handleDeleteSheet = async (sheetId, title) => {
    if (!window.confirm(`Удалить таблицу «${title}»?`)) return;
    await deleteDoc(doc(db, "sheets", sheetId));
    setSheetsList((prev) => prev.filter((item) => item.id !== sheetId));
    if (activeSheetId === sheetId) {
      setActiveSheetId("");
      setSheetUrl("");
      setViewMode("list");
    }
  };

  const handleRevertToSnapshot = async (logEntry) => {
    if (!activeSheetId || !canEdit || !Array.isArray(logEntry.snapshot)) return;
    setRevertingLogId(logEntry.id);
    isSavingRef.current = true;
    try {
      const restoredSheets = sanitizeSheets(logEntry.snapshot);
      const restoredSig = buildSheetSignature(restoredSheets);

      await updateDoc(doc(db, "sheets", activeSheetId), {
        sheets: restoredSheets,
        lastUpdatedBy: user.uid,
        updatedAt: serverTimestamp(),
      });

      await recordExitSaveLog(
        activeSheetId,
        `Откат к ${formatLogTime(logEntry.createdAt)}`,
        restoredSheets
      );

      isApplyingRemoteRef.current = true;
      currentSheetsRef.current = restoredSheets;
      sessionStartSheetsRef.current = restoredSheets;
      lastSavedSignatureRef.current = restoredSig;
      lastLoggedSignatureRef.current = restoredSig;
      setWorkbookData(restoredSheets);
      setWorkbookKeyTick((t) => t + 1);
      setSaveState("Откат выполнен");
      setTimeout(() => {
        isApplyingRemoteRef.current = false;
      }, 120);
    } catch (err) {
      alert(`Ошибка отката: ${err.message}`);
    } finally {
      isSavingRef.current = false;
      setRevertingLogId("");
    }
  };

  const handleAddOrUpdateMember = async (targetUser, role) => {
    if (!activeSheetDoc || !canManageSheetMembers) return;
    await updateDoc(doc(db, "sheets", activeSheetDoc.id), {
      [`roles.${targetUser.uid}`]: role,
      [`memberEmails.${targetUser.uid}`]: targetUser.email,
      updatedAt: serverTimestamp(),
    });
    setShareStatus(`Права обновлены: ${targetUser.email} → ${ROLE_LABELS[role]}`);
  };

  const handleRemoveMember = async (targetUid) => {
    if (!activeSheetDoc || !canManageSheetMembers || targetUid === activeSheetDoc.ownerId) return;
    await updateDoc(doc(db, "sheets", activeSheetDoc.id), {
      [`roles.${targetUid}`]: deleteField(),
      [`memberEmails.${targetUid}`]: deleteField(),
      updatedAt: serverTimestamp(),
    });
  };

  const handleShareByEmail = async (e) => {
    e.preventDefault();
    setShareStatus("");
    if (!canManageSheetMembers || !activeSheetDoc) return;

    const targetEmail = shareEmail.trim().toLowerCase();
    if (!targetEmail) return;

    const foundUser = allUsers.find((u) => (u.email || "").toLowerCase() === targetEmail);
    if (!foundUser) {
      const q = query(collection(db, "users"), where("email", "==", targetEmail));
      const snap = await getDocs(q);
      if (snap.empty) {
        setShareStatus("Пользователь с таким email ещё не регистрировался.");
        return;
      }
      await handleAddOrUpdateMember(snap.docs[0].data(), shareRole);
    } else {
      await handleAddOrUpdateMember(foundUser, shareRole);
    }
    setShareEmail("");
  };

  const handleToggleGlobalAdmin = async (targetUser) => {
    if (!isGlobalAdmin || targetUser.uid === user.uid) return;
    await updateDoc(doc(db, "users", targetUser.uid), {
      isAdmin: !targetUser.isAdmin,
      updatedAt: serverTimestamp(),
    });
  };

  const syncSheetsSilently = async (rawSheets) => {
    if (!user || !activeSheetId || !canEdit || isApplyingRemoteRef.current) return;

    const cleanSheets = sanitizeSheets(rawSheets);
    const nextSig = buildSheetSignature(cleanSheets);

    if (nextSig === lastSavedSignatureRef.current) {
      setSaveState("Сохранено");
      return;
    }

    isSavingRef.current = true;
    try {
      await updateDoc(doc(db, "sheets", activeSheetId), {
        sheets: cleanSheets,
        lastUpdatedBy: user.uid,
        updatedAt: serverTimestamp(),
      });
      lastSavedSignatureRef.current = nextSig;
      setSaveState("Сохранено");
    } finally {
      isSavingRef.current = false;
    }
  };

  const flushSaveAndExitLog = async ({ reason = "выходе", advanceBaseline = false } = {}) => {
    if (saveTimerRef.current) {
      clearTimeout(saveTimerRef.current);
      saveTimerRef.current = null;
    }

    if (!user || !activeSheetId || !canEdit) return;

    const cleanFinal = sanitizeSheets(currentSheetsRef.current);
    const finalSig = buildSheetSignature(cleanFinal);
    const changesSummary = describeChangesBetweenSnapshots(
      sessionStartSheetsRef.current,
      cleanFinal
    );
    const renameSummary = renameNoticeRef.current;

    const combinedSummary = [renameSummary, changesSummary].filter(Boolean).join(", ");

    isSavingRef.current = true;
    try {
      if (finalSig !== lastSavedSignatureRef.current) {
        await updateDoc(doc(db, "sheets", activeSheetId), {
          sheets: cleanFinal,
          lastUpdatedBy: user.uid,
          updatedAt: serverTimestamp(),
        });
        lastSavedSignatureRef.current = finalSig;
        setSaveState("Сохранено");
      }

      if (combinedSummary) {
        lastLoggedSignatureRef.current = finalSig;
        renameNoticeRef.current = "";
        await recordExitSaveLog(
          activeSheetId,
          `Сохранено при ${reason}: ${combinedSummary}`,
          cleanFinal
        );
        if (advanceBaseline) {
          sessionStartSheetsRef.current = cleanFinal;
        }
      }
    } catch (err) {
      console.error(err);
    } finally {
      isSavingRef.current = false;
    }
  };

  useEffect(() => {
    if (!user || !activeSheetId || viewMode !== "sheet" || !canEdit) return;

    const handleBeforeUnload = () => {
      flushSaveAndExitLog({ reason: "закрытии вкладки" });
    };

    const handleVisibilityChange = () => {
      if (document.visibilityState === "hidden") {
        flushSaveAndExitLog({ reason: "закрытии/скрытии вкладки", advanceBaseline: true });
      }
    };

    window.addEventListener("beforeunload", handleBeforeUnload);
    window.addEventListener("pagehide", handleBeforeUnload);
    document.addEventListener("visibilitychange", handleVisibilityChange);

    return () => {
      window.removeEventListener("beforeunload", handleBeforeUnload);
      window.removeEventListener("pagehide", handleBeforeUnload);
      document.removeEventListener("visibilitychange", handleVisibilityChange);
    };
  }, [user, activeSheetId, viewMode, canEdit]);

  const handleWorkbookChange = (nextRawSheets) => {
    if (!user || !activeSheetId || !canEdit || isApplyingRemoteRef.current) return;

    currentSheetsRef.current = nextRawSheets;
    const nextSig = buildSheetSignature(nextRawSheets);
    if (nextSig === lastSavedSignatureRef.current) {
      return;
    }

    setSaveState("Сохранение...");
    if (saveTimerRef.current) {
      clearTimeout(saveTimerRef.current);
    }

    saveTimerRef.current = setTimeout(async () => {
      try {
        await syncSheetsSilently(currentSheetsRef.current);
      } catch (err) {
        console.error("Ошибка сохранения:", err);
        setSaveState("Ошибка сохранения");
      }
    }, 350);
  };

  const handleBackToList = async () => {
    await flushSaveAndExitLog({ reason: "выходе", advanceBaseline: true });
    setSheetUrl("");
    setViewMode("list");
  };

  if (authLoading) {
    return (
      <div style={{ ...ui.page, display: "flex", alignItems: "center", justifyContent: "center" }}>
        <span style={{ color: "#9ca3af", fontSize: 15 }}>Загрузка...</span>
      </div>
    );
  }

  if (!user) {
    return (
      <div
        style={{
          ...ui.page,
          display: "flex",
          alignItems: "center",
          justifyContent: "center",
          padding: 20,
        }}
      >
        <div style={{ ...ui.card, width: "100%", maxWidth: 420, padding: 32 }}>
          <div
            style={{
              fontSize: 11,
              letterSpacing: "0.14em",
              textTransform: "uppercase",
              color: "#fbbf24",
              fontWeight: 700,
              marginBottom: 8,
            }}
          >
            {BRAND_NAME}
          </div>
          <h2 style={{ margin: "0 0 20px", fontSize: 24, fontWeight: 700, color: "#f9fafb" }}>
            {isRegister ? "Создать аккаунт" : "Вход в систему"}
          </h2>

          <form onSubmit={handleAuthSubmit} style={{ display: "flex", flexDirection: "column", gap: 14 }}>
            {isRegister && (
              <input
                type="text"
                placeholder="Ваше имя"
                value={nameInput}
                onChange={(e) => setNameInput(e.target.value)}
                required
                style={ui.input}
              />
            )}
            <input
              type="email"
              placeholder="Email"
              value={emailInput}
              onChange={(e) => setEmailInput(e.target.value)}
              required
              style={ui.input}
            />
            <input
              type="password"
              placeholder="Пароль (от 6 символов)"
              value={passwordInput}
              onChange={(e) => setPasswordInput(e.target.value)}
              required
              style={ui.input}
            />
            {authError && (
              <div style={{ color: "#fca5a5", fontSize: 13, lineHeight: 1.4 }}>{authError}</div>
            )}
            <button type="submit" style={{ ...ui.btnPrimary, marginTop: 4 }}>
              {isRegister ? "Зарегистрироваться" : "Войти"}
            </button>
          </form>

          <button
            type="button"
            onClick={() => {
              setIsRegister((v) => !v);
              setAuthError("");
            }}
            style={{
              marginTop: 18,
              background: "none",
              border: "none",
              color: "#9ca3af",
              cursor: "pointer",
              padding: 0,
              fontSize: 13,
            }}
          >
            {isRegister ? "Уже есть аккаунт? Войти" : "Нет аккаунта? Зарегистрироваться"}
          </button>
        </div>
      </div>
    );
  }

  const renderTopNav = () => (
    <header style={ui.header}>
      <div style={{ display: "flex", alignItems: "center", gap: 12, flexWrap: "wrap" }}>
        <div style={{ display: "flex", alignItems: "center", gap: 8, marginRight: 8 }}>
          <span
            style={{
              width: 10,
              height: 10,
              borderRadius: "50%",
              background: "linear-gradient(135deg, #fbbf24, #d97706)",
              boxShadow: "0 0 12px rgba(251, 191, 36, 0.7)",
            }}
          />
          <strong style={{ fontSize: 17, letterSpacing: "0.02em", color: "#f9fafb" }}>
            {BRAND_NAME}
          </strong>
        </div>

        <button
          type="button"
          onClick={() => {
            setSheetUrl("");
            setViewMode("list");
          }}
          style={
            viewMode === "list"
              ? { ...ui.btnPrimary, padding: "8px 14px", fontSize: 13 }
              : { ...ui.btnGhost, padding: "8px 14px" }
          }
        >
          Таблицы ({sheetsList.length})
        </button>

        <button
          type="button"
          onClick={() => {
            setSheetUrl("");
            setViewMode("admin");
          }}
          style={
            viewMode === "admin"
              ? { ...ui.btnPrimary, padding: "8px 14px", fontSize: 13 }
              : { ...ui.btnGhost, padding: "8px 14px" }
          }
        >
          Участники и Админ-панель
        </button>
      </div>

      <div style={{ display: "flex", alignItems: "center", gap: 12, flexWrap: "wrap" }}>
        <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
          <span style={{ fontSize: 13, color: "#d1d5db", fontWeight: 500 }}>
            {userProfile?.displayName || user.email}
          </span>
          {isGlobalAdmin && (
            <span
              style={{
                padding: "3px 9px",
                borderRadius: 999,
                background: "rgba(251, 191, 36, 0.14)",
                border: "1px solid rgba(251, 191, 36, 0.45)",
                color: "#fbbf24",
                fontWeight: 700,
                fontSize: 11,
                letterSpacing: "0.06em",
              }}
            >
              ADMIN
            </span>
          )}
        </div>

        <button
          type="button"
          onClick={() => signOut(auth)}
          style={{ ...ui.btnGhost, padding: "7px 12px" }}
        >
          Выйти
        </button>
      </div>
    </header>
  );

  if (viewMode === "list") {
    return (
      <div style={ui.page}>
        {renderTopNav()}

        <main style={ui.container}>
          <div style={{ marginBottom: 24 }}>
            <div
              style={{
                fontSize: 11,
                letterSpacing: "0.14em",
                textTransform: "uppercase",
                color: "#fbbf24",
                fontWeight: 700,
                marginBottom: 6,
              }}
            >
              РАБОЧЕЕ ПРОСТРАНСТВО
            </div>
            <h1 style={{ margin: 0, fontSize: 28, fontWeight: 700, color: "#f9fafb" }}>
              Ваши таблицы
            </h1>
          </div>

          <div
            style={{
              ...ui.card,
              padding: 20,
              marginBottom: 28,
              display: "flex",
              flexWrap: "wrap",
              gap: 14,
              alignItems: "center",
              justifyContent: "space-between",
            }}
          >
            <form
              onSubmit={handleCreateSheet}
              style={{ display: "flex", gap: 10, flexWrap: "wrap", flex: 1, minWidth: 280 }}
            >
              <input
                type="text"
                placeholder="Название новой таблицы..."
                value={newSheetTitle}
                onChange={(e) => setNewSheetTitle(e.target.value)}
                style={{ ...ui.input, flex: 1, minWidth: 220 }}
              />
              <button type="submit" style={ui.btnPrimary}>
                + Создать таблицу
              </button>
            </form>

            <div>
              <input
                ref={excelInputRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                onChange={handleExcelUpload}
                style={{ display: "none" }}
              />
              <button
                type="button"
                disabled={importingExcel}
                onClick={() => excelInputRef.current?.click()}
                style={ui.btnAccentOutline}
              >
                {importingExcel ? "Импорт файла..." : "Загрузить Excel (.xlsx / .xls / .csv)"}
              </button>
            </div>
          </div>

          {sheetsList.length === 0 ? (
            <div
              style={{
                ...ui.card,
                padding: "48px 24px",
                textAlign: "center",
                color: "#9ca3af",
                fontSize: 15,
              }}
            >
              Таблиц пока нет. Создайте новую или загрузите файл Excel выше.
            </div>
          ) : (
            <div
              style={{
                display: "grid",
                gridTemplateColumns: "repeat(auto-fill, minmax(300px, 1fr))",
                gap: 18,
              }}
            >
              {sheetsList.map((item) => {
                const role =
                  item.ownerId === user.uid
                    ? "owner"
                    : isGlobalAdmin
                    ? "admin"
                    : item.roles?.[user.uid] || "viewer";
                const membersCount = Object.keys(item.roles || {}).length;
                const allowRename = canRenameSheet(item);
                const isEditingTitle = renamingSheetId === item.id;

                return (
                  <div
                    key={item.id}
                    style={{
                      ...ui.card,
                      padding: 20,
                      display: "flex",
                      flexDirection: "column",
                      justifyContent: "space-between",
                      gap: 18,
                    }}
                  >
                    <div>
                      <div
                        style={{
                          display: "flex",
                          alignItems: "center",
                          justifyContent: "space-between",
                          gap: 8,
                          marginBottom: 10,
                        }}
                      >
                        <span
                          style={{
                            fontSize: 11,
                            fontWeight: 600,
                            padding: "3px 9px",
                            borderRadius: 999,
                            background: "rgba(255, 255, 255, 0.06)",
                            color: "#fbbf24",
                          }}
                        >
                          {ROLE_LABELS[role] || role}
                        </span>
                        <span style={{ fontSize: 12, color: "#9ca3af" }}>
                          Участников: {membersCount}
                        </span>
                      </div>

                      {isEditingTitle ? (
                        <div style={{ display: "flex", flexDirection: "column", gap: 8, marginBottom: 8 }}>
                          <input
                            type="text"
                            value={renamingSheetValue}
                            autoFocus
                            onChange={(e) => setRenamingSheetValue(e.target.value)}
                            onKeyDown={(e) => {
                              if (e.key === "Enter") {
                                e.preventDefault();
                                handleRenameSheet(item.id, item.title, renamingSheetValue);
                              } else if (e.key === "Escape") {
                                setRenamingSheetId("");
                              }
                            }}
                            style={{ ...ui.input, padding: "8px 11px", fontSize: 14 }}
                          />
                          <div style={{ display: "flex", gap: 8 }}>
                            <button
                              type="button"
                              onClick={() =>
                                handleRenameSheet(item.id, item.title, renamingSheetValue)
                              }
                              style={{ ...ui.btnPrimary, padding: "6px 12px", fontSize: 12 }}
                            >
                              Сохранить
                            </button>
                            <button
                              type="button"
                              onClick={() => setRenamingSheetId("")}
                              style={{ ...ui.btnGhost, padding: "6px 10px", fontSize: 12 }}
                            >
                              Отмена
                            </button>
                          </div>
                        </div>
                      ) : (
                        <div
                          style={{
                            fontWeight: 700,
                            fontSize: 18,
                            color: "#f9fafb",
                            marginBottom: 6,
                            wordBreak: "break-word",
                          }}
                        >
                          {item.title}
                        </div>
                      )}

                      <div style={{ fontSize: 12, color: "#9ca3af" }}>
                        Владелец: {item.ownerEmail || "—"}
                      </div>
                    </div>

                    <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                      <button
                        type="button"
                        onClick={() => openSheet(item)}
                        style={{ ...ui.btnPrimary, flex: 1, padding: "10px 14px", fontSize: 13 }}
                      >
                        Открыть
                      </button>

                      {allowRename && !isEditingTitle && (
                        <button
                          type="button"
                          onClick={() => {
                            setRenamingSheetId(item.id);
                            setRenamingSheetValue(item.title || "");
                          }}
                          style={{ ...ui.btnGhost, padding: "8px 11px", fontSize: 12 }}
                        >
                          Переименовать
                        </button>
                      )}

                      {(item.ownerId === user.uid || isGlobalAdmin) && (
                        <button
                          type="button"
                          onClick={() => handleDeleteSheet(item.id, item.title)}
                          style={ui.btnDanger}
                        >
                          Удалить
                        </button>
                      )}
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </main>
      </div>
    );
  }

  if (viewMode === "admin") {
    return (
      <div style={ui.page}>
        {renderTopNav()}

        <main style={ui.container}>
          <div style={{ marginBottom: 24 }}>
            <div
              style={{
                fontSize: 11,
                letterSpacing: "0.14em",
                textTransform: "uppercase",
                color: "#fbbf24",
                fontWeight: 700,
                marginBottom: 6,
              }}
            >
              УПРАВЛЕНИЕ ДОСТУПОМ
            </div>
            <h1 style={{ margin: 0, fontSize: 28, fontWeight: 700, color: "#f9fafb" }}>
              Все участники ({allUsers.length})
            </h1>
          </div>

          <div style={{ ...ui.card, padding: 24, overflowX: "auto" }}>
            {!isGlobalAdmin && (
              <p style={{ marginTop: 0, marginBottom: 18, fontSize: 13, color: "#9ca3af" }}>
                Выдавать глобальные права администратора может пользователь со статусом ADMIN. Внутри
                своих таблиц вы можете назначать роли «Редактор», «Только просмотр» и «Админ таблицы».
              </p>
            )}

            <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 14 }}>
              <thead>
                <tr
                  style={{
                    textAlign: "left",
                    borderBottom: "1px solid rgba(255, 255, 255, 0.12)",
                    color: "#9ca3af",
                    fontSize: 12,
                    textTransform: "uppercase",
                    letterSpacing: "0.06em",
                  }}
                >
                  <th style={{ padding: "12px 10px" }}>Имя</th>
                  <th style={{ padding: "12px 10px" }}>Email</th>
                  <th style={{ padding: "12px 10px" }}>Статус</th>
                  {isGlobalAdmin && <th style={{ padding: "12px 10px" }}>Права</th>}
                </tr>
              </thead>
              <tbody>
                {allUsers.map((u) => (
                  <tr
                    key={u.uid}
                    style={{ borderBottom: "1px solid rgba(255, 255, 255, 0.06)" }}
                  >
                    <td style={{ padding: "14px 10px", fontWeight: 600, color: "#f9fafb" }}>
                      {u.displayName || "Без имени"}
                    </td>
                    <td style={{ padding: "14px 10px", color: "#d1d5db" }}>{u.email}</td>
                    <td style={{ padding: "14px 10px" }}>
                      {u.isAdmin ? (
                        <span
                          style={{
                            padding: "4px 10px",
                            borderRadius: 999,
                            background: "rgba(251, 191, 36, 0.14)",
                            border: "1px solid rgba(251, 191, 36, 0.4)",
                            color: "#fbbf24",
                            fontWeight: 700,
                            fontSize: 11,
                          }}
                        >
                          ADMIN
                        </span>
                      ) : (
                        <span style={{ color: "#9ca3af", fontSize: 13 }}>Участник</span>
                      )}
                    </td>
                    {isGlobalAdmin && (
                      <td style={{ padding: "14px 10px" }}>
                        {u.uid === user.uid ? (
                          <span style={{ fontSize: 12, color: "#6b7280" }}>Вы</span>
                        ) : (
                          <button
                            type="button"
                            onClick={() => handleToggleGlobalAdmin(u)}
                            style={u.isAdmin ? ui.btnDanger : ui.btnAccentOutline}
                          >
                            {u.isAdmin ? "Снять админку" : "Выдать админку"}
                          </button>
                        )}
                      </td>
                    )}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </main>
      </div>
    );
  }

  const onlineUsers = Object.values(presenceMap);
  const sheetRoleEntries = Object.entries(activeSheetDoc?.roles || {});
  const allowInsideRename = canRenameSheet(activeSheetDoc);

  return (
    <div
      style={{
        display: "flex",
        flexDirection: "column",
        height: "100vh",
        background: "#090b10",
        color: "#f9fafb",
        fontFamily:
          'Inter, -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif',
      }}
    >
      <header
        style={{
          display: "flex",
          flexWrap: "wrap",
          gap: 12,
          alignItems: "center",
          justifyContent: "space-between",
          padding: "10px 18px",
          borderBottom: "1px solid rgba(255, 255, 255, 0.08)",
          background: "#0d111a",
        }}
      >
        <div style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
          <button type="button" onClick={handleBackToList} style={ui.btnGhost}>
            ← К списку таблиц
          </button>

          {isRenamingInside ? (
            <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
              <input
                type="text"
                value={insideTitleValue}
                autoFocus
                onChange={(e) => setInsideTitleValue(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === "Enter") {
                    e.preventDefault();
                    handleRenameSheet(
                      activeSheetDoc.id,
                      activeSheetDoc.title,
                      insideTitleValue
                    );
                  } else if (e.key === "Escape") {
                    setIsRenamingInside(false);
                    setInsideTitleValue(activeSheetDoc.title || "");
                  }
                }}
                style={{ ...ui.input, padding: "6px 10px", fontSize: 14, width: 200 }}
              />
              <button
                type="button"
                onClick={() =>
                  handleRenameSheet(
                    activeSheetDoc.id,
                    activeSheetDoc.title,
                    insideTitleValue
                  )
                }
                style={{ ...ui.btnPrimary, padding: "6px 11px", fontSize: 12 }}
              >
                Ок
              </button>
              <button
                type="button"
                onClick={() => {
                  setIsRenamingInside(false);
                  setInsideTitleValue(activeSheetDoc.title || "");
                }}
                style={{ ...ui.btnGhost, padding: "6px 9px", fontSize: 12 }}
              >
                ✕
              </button>
            </div>
          ) : (
            <>
              <strong style={{ fontSize: 16, color: "#f9fafb" }}>
                {activeSheetDoc?.title || "Таблица"}
              </strong>
              {allowInsideRename && (
                <button
                  type="button"
                  onClick={() => {
                    setInsideTitleValue(activeSheetDoc?.title || "");
                    setIsRenamingInside(true);
                  }}
                  style={{ ...ui.btnGhost, padding: "5px 10px", fontSize: 12 }}
                >
                  Переименовать
                </button>
              )}
            </>
          )}

          <span
            style={{
              padding: "3px 10px",
              borderRadius: 999,
              background: canEdit ? "rgba(52, 211, 153, 0.14)" : "rgba(255, 255, 255, 0.07)",
              color: canEdit ? "#6ee7b7" : "#9ca3af",
              fontSize: 12,
              fontWeight: 600,
            }}
          >
            {ROLE_LABELS[currentUserSheetRole] || "Просмотр"}
          </span>

          {saveState && (
            <span style={{ fontSize: 12, color: "#fbbf24", fontWeight: 500 }}>
              {saveState}
            </span>
          )}
        </div>

        <div style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
          <span style={{ fontSize: 13, color: "#d1d5db" }}>
            Клетка: <strong style={{ color: "#fbbf24" }}>{activeCellRef}</strong>
          </span>

          <button
            type="button"
            onClick={() => {
              setShowHistoryDrawer((v) => !v);
              setShowMembersModal(false);
            }}
            style={
              showHistoryDrawer
                ? { ...ui.btnPrimary, padding: "9px 15px", fontSize: 13 }
                : ui.btnGhost
            }
          >
            История ({historyItems.length})
          </button>

          <button
            type="button"
            onClick={() => exportSheetsToExcel(currentSheetsRef.current, activeSheetDoc?.title)}
            style={ui.btnAccentOutline}
          >
            Экспорт .xlsx
          </button>

          <button
            type="button"
            onClick={() => {
              setShowMembersModal((v) => !v);
              setShowHistoryDrawer(false);
            }}
            style={{ ...ui.btnPrimary, padding: "9px 14px", fontSize: 13 }}
          >
            Участники и права ({sheetRoleEntries.length})
          </button>

          <button type="button" onClick={() => signOut(auth)} style={ui.btnGhost}>
            Выйти
          </button>
        </div>
      </header>

      <div
        style={{
          display: "flex",
          flexWrap: "wrap",
          gap: 10,
          alignItems: "center",
          padding: "8px 18px",
          borderBottom: "1px solid rgba(255, 255, 255, 0.08)",
          background: "#111622",
          fontSize: 13,
        }}
      >
        <span style={{ color: "#9ca3af", fontWeight: 600 }}>В сети ({onlineUsers.length}):</span>
        {onlineUsers.map((u) => (
          <span
            key={u.uid}
            style={{
              display: "inline-flex",
              alignItems: "center",
              gap: 7,
              padding: "3px 10px",
              borderRadius: 999,
              background: "rgba(255, 255, 255, 0.05)",
              border: `1px solid ${u.color || "#fbbf24"}`,
            }}
          >
            <span
              style={{
                width: 8,
                height: 8,
                borderRadius: "50%",
                background: u.color || "#34d399",
              }}
            />
            <span>{u.name}</span>
            <code style={{ color: "#fbbf24", fontWeight: 700 }}>{u.activeCell || "—"}</code>
          </span>
        ))}
      </div>

      {showHistoryDrawer && (
        <div
          style={{
            padding: "14px 20px",
            background: "#111622",
            borderBottom: "1px solid rgba(255, 255, 255, 0.1)",
            maxHeight: 260,
            overflowY: "auto",
          }}
        >
          <div style={{ maxWidth: 860, margin: "0 auto" }}>
            <div
              style={{
                display: "flex",
                justifyContent: "space-between",
                alignItems: "center",
                marginBottom: 12,
              }}
            >
              <strong style={{ fontSize: 14, color: "#f9fafb" }}>
                История сохранений «{activeSheetDoc?.title}»
              </strong>
              <button
                type="button"
                onClick={() => setShowHistoryDrawer(false)}
                style={{ ...ui.btnGhost, padding: "4px 10px" }}
              >
                ✕
              </button>
            </div>

            {historyItems.length === 0 ? (
              <div style={{ fontSize: 13, color: "#9ca3af" }}>
                Записей пока нет. Измените таблицу и выйдите или закройте вкладку — изменения запишутся сюда.
              </div>
            ) : (
              <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
                {historyItems.map((item, index) => (
                  <div
                    key={item.id}
                    style={{
                      display: "flex",
                      flexWrap: "wrap",
                      alignItems: "center",
                      justifyContent: "space-between",
                      gap: 10,
                      padding: "9px 14px",
                      background: "#0d111a",
                      borderRadius: 10,
                      border: "1px solid rgba(255, 255, 255, 0.07)",
                      fontSize: 13,
                    }}
                  >
                    <div style={{ flex: 1, minWidth: 220 }}>
                      <div style={{ color: "#f9fafb", fontWeight: 600 }}>
                        {item.actorName || item.actorEmail}{" "}
                        <span style={{ color: "#fbbf24", fontWeight: 500 }}>
                          • {formatLogTime(item.createdAt)}
                        </span>
                      </div>
                      <div style={{ color: "#d1d5db", fontSize: 12, marginTop: 2 }}>
                        {item.summary}
                      </div>
                    </div>

                    {canEdit && index > 0 && Array.isArray(item.snapshot) && (
                      <button
                        type="button"
                        disabled={revertingLogId === item.id}
                        onClick={() => handleRevertToSnapshot(item)}
                        style={ui.btnAccentOutline}
                      >
                        {revertingLogId === item.id ? "Откат..." : "Откатить"}
                      </button>
                    )}
                    {index === 0 && (
                      <span style={{ fontSize: 11, color: "#6ee7b7", fontWeight: 600 }}>
                        АКТУАЛЬНО
                      </span>
                    )}
                  </div>
                ))}
              </div>
            )}
          </div>
        </div>
      )}

      {showMembersModal && activeSheetDoc && (
        <div
          style={{
            padding: "16px 20px",
            background: "#111622",
            borderBottom: "1px solid rgba(255, 255, 255, 0.1)",
          }}
        >
          <div style={{ maxWidth: 860, margin: "0 auto" }}>
            <div
              style={{
                display: "flex",
                justifyContent: "space-between",
                alignItems: "center",
                marginBottom: 14,
              }}
            >
              <strong style={{ fontSize: 15 }}>
                Доступ к таблице «{activeSheetDoc.title}»
              </strong>
              <button
                type="button"
                onClick={() => setShowMembersModal(false)}
                style={{ ...ui.btnGhost, padding: "5px 10px" }}
              >
                ✕
              </button>
            </div>

            {canManageSheetMembers && (
              <form
                onSubmit={handleShareByEmail}
                style={{ display: "flex", flexWrap: "wrap", gap: 10, marginBottom: 14 }}
              >
                <input
                  type="email"
                  list="registered-users-emails"
                  placeholder="Email участника..."
                  value={shareEmail}
                  onChange={(e) => setShareEmail(e.target.value)}
                  style={{ ...ui.input, flex: 1, minWidth: 220, padding: "9px 12px" }}
                />
                <datalist id="registered-users-emails">
                  {allUsers.map((u) => (
                    <option key={u.uid} value={u.email}>
                      {u.displayName}
                    </option>
                  ))}
                </datalist>

                <select
                  value={shareRole}
                  onChange={(e) => setShareRole(e.target.value)}
                  style={ui.select}
                >
                  <option value="editor">Редактор</option>
                  <option value="viewer">Только просмотр</option>
                  <option value="admin">Админ таблицы</option>
                </select>

                <button type="submit" style={{ ...ui.btnPrimary, padding: "9px 16px", fontSize: 13 }}>
                  Сохранить доступ
                </button>

                {shareStatus && (
                  <span style={{ alignSelf: "center", fontSize: 13, color: "#6ee7b7" }}>
                    {shareStatus}
                  </span>
                )}
              </form>
            )}

            <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
              {sheetRoleEntries.map(([memberUid, roleValue]) => {
                const isOwner = memberUid === activeSheetDoc.ownerId;
                const email =
                  activeSheetDoc.memberEmails?.[memberUid] ||
                  allUsers.find((u) => u.uid === memberUid)?.email ||
                  memberUid;

                return (
                  <div
                    key={memberUid}
                    style={{
                      display: "flex",
                      flexWrap: "wrap",
                      alignItems: "center",
                      justifyContent: "space-between",
                      gap: 10,
                      padding: "10px 14px",
                      background: "#0d111a",
                      borderRadius: 10,
                      border: "1px solid rgba(255, 255, 255, 0.07)",
                      fontSize: 13,
                    }}
                  >
                    <strong style={{ color: "#f3f4f6" }}>{email}</strong>

                    <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                      {isOwner ? (
                        <span style={{ color: "#fbbf24", fontWeight: 700 }}>Владелец</span>
                      ) : canManageSheetMembers ? (
                        <>
                          <select
                            value={roleValue}
                            onChange={(e) =>
                              handleAddOrUpdateMember({ uid: memberUid, email }, e.target.value)
                            }
                            style={{ ...ui.select, padding: "6px 10px" }}
                          >
                            <option value="editor">Редактор</option>
                            <option value="viewer">Только просмотр</option>
                            <option value="admin">Админ таблицы</option>
                          </select>
                          <button
                            type="button"
                            onClick={() => handleRemoveMember(memberUid)}
                            style={ui.btnDanger}
                          >
                            Убрать
                          </button>
                        </>
                      ) : (
                        <span style={{ color: "#9ca3af" }}>
                          {ROLE_LABELS[roleValue] || roleValue}
                        </span>
                      )}
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        </div>
      )}

      <div style={{ flex: 1, minHeight: 0 }}>
        {activeSheetDoc && (
          <Workbook
            key={`${activeSheetDoc.id}-${workbookKeyTick}`}
            data={workbookData}
            allowEdit={canEdit}
            onChange={handleWorkbookChange}
            hooks={{
              afterSelectSeries: (_sheet, range) => {
                const first = Array.isArray(range) ? range[0] : null;
                const r = first?.row?.[0];
                const c = first?.column?.[0];
                if (typeof r === "number" && typeof c === "number") {
                  setActiveCellRef(formatCellRef(r, c));
                }
              },
            }}
          />
        )}
      </div>
    </div>
  );
}
