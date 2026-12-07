import { useEffect, useMemo, useRef, useState } from "react";
import { Workbook } from "@fortune-sheet/react";
import "@fortune-sheet/react/dist/index.css";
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
  onSnapshot,
  or,
  query,
  serverTimestamp,
  setDoc,
  updateDoc,
  where,
} from "firebase/firestore";
import { onDisconnect, onValue, ref, remove, set } from "firebase/database";
import { auth, db, rtdb } from "./firebase";

const COLORS = ["#2563eb", "#dc2626", "#16a34a", "#d97706", "#7c3aed", "#0891b2"];

const ROLE_LABELS = {
  owner: "Владелец",
  admin: "Админ таблицы",
  editor: "Редактор",
  viewer: "Только просмотр",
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

function createDefaultSheets() {
  return [
    {
      name: "Лист 1",
      color: "",
      status: 1,
      order: 0,
      row: 40,
      column: 18,
      celldata: [],
    },
  ];
}

function sanitizeSheetsForFirestore(sheets) {
  if (!Array.isArray(sheets) || sheets.length === 0) {
    return createDefaultSheets();
  }
  return sheets.map((sheet, index) => {
    let celldata = Array.isArray(sheet.celldata) ? sheet.celldata : [];
    if (celldata.length === 0 && Array.isArray(sheet.data)) {
      const extracted = [];
      sheet.data.forEach((rowArr, r) => {
        if (!Array.isArray(rowArr)) return;
        rowArr.forEach((cellVal, c) => {
          if (cellVal !== null && cellVal !== undefined && cellVal !== "") {
            extracted.push({
              r,
              c,
              v: typeof cellVal === "object" ? cellVal : { v: cellVal, m: String(cellVal) },
            });
          }
        });
      });
      celldata = extracted;
    }

    return {
      name: sheet.name || `Лист ${index + 1}`,
      color: sheet.color || "",
      status: index === 0 ? 1 : 0,
      order: typeof sheet.order === "number" ? sheet.order : index,
      row: Math.max(sheet.row || 40, 30),
      column: Math.max(sheet.column || 18, 15),
      celldata,
    };
  });
}

function parseExcelBufferToFortuneSheets(arrayBuffer) {
  const workbook = XLSX.read(arrayBuffer, { type: "array" });
  const sheetNames = workbook.SheetNames || [];
  if (sheetNames.length === 0) {
    return createDefaultSheets();
  }

  return sheetNames.map((sheetName, idx) => {
    const ws = workbook.Sheets[sheetName];
    const refRange = ws["!ref"] ? XLSX.utils.decode_range(ws["!ref"]) : { e: { r: 30, c: 15 } };
    const celldata = [];

    Object.keys(ws).forEach((key) => {
      if (key.startsWith("!")) return;
      const cell = ws[key];
      if (!cell || (cell.v === undefined && !cell.f)) return;
      const decoded = XLSX.utils.decode_cell(key);
      const cellObj = {
        v: cell.v ?? "",
        m: cell.w !== undefined ? String(cell.w) : String(cell.v ?? ""),
      };
      if (cell.f) {
        cellObj.f = cell.f.startsWith("=") ? cell.f : `=${cell.f}`;
      }
      celldata.push({
        r: decoded.r,
        c: decoded.c,
        v: cellObj,
      });
    });

    return {
      name: sheetName,
      color: "",
      status: idx === 0 ? 1 : 0,
      order: idx,
      row: Math.max(refRange.e.r + 15, 40),
      column: Math.max(refRange.e.c + 8, 18),
      celldata,
    };
  });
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

  // Навигация: "list" | "sheet" | "admin"
  const [viewMode, setViewMode] = useState("list");

  const [sheetsList, setSheetsList] = useState([]);
  const [allUsers, setAllUsers] = useState([]);
  const [activeSheetId, setActiveSheetId] = useState("");
  const [activeSheetDoc, setActiveSheetDoc] = useState(null);
  const [workbookData, setWorkbookData] = useState(createDefaultSheets());
  const [workbookKey, setWorkbookKey] = useState(0);

  const [newSheetTitle, setNewSheetTitle] = useState("");
  const [importingExcel, setImportingExcel] = useState(false);

  // Управление участниками и правами
  const [showMembersModal, setShowMembersModal] = useState(false);
  const [shareEmail, setShareEmail] = useState("");
  const [shareRole, setShareRole] = useState("editor");
  const [shareStatus, setShareStatus] = useState("");

  const [presenceMap, setPresenceMap] = useState({});
  const [activeCellRef, setActiveCellRef] = useState("A1");

  const saveTimerRef = useRef(null);
  const isRemoteUpdateRef = useRef(false);
  const excelInputRef = useRef(null);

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
      }
    });
    return () => unsub();
  }, []);

  // Подписка на профиль текущего пользователя (для отслеживания isAdmin)
  useEffect(() => {
    if (!user) return;
    const unsub = onSnapshot(doc(db, "users", user.uid), (snap) => {
      if (snap.exists()) {
        setUserProfile({ id: snap.id, ...snap.data() });
      }
    });
    return () => unsub();
  }, [user]);

  // Список всех зарегистрированных пользователей (для отображения имён и админ-панели)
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

  // Список доступных таблиц (для глобального админа — все таблицы, для остальных — свои и расшаренные)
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

  // Подписка на открытую таблицу
  useEffect(() => {
    if (!user || !activeSheetId || viewMode !== "sheet") {
      setActiveSheetDoc(null);
      return;
    }

    const sheetRef = doc(db, "sheets", activeSheetId);
    const unsub = onSnapshot(sheetRef, (snap) => {
      if (!snap.exists()) {
        setActiveSheetDoc(null);
        setViewMode("list");
        return;
      }
      const data = { id: snap.id, ...snap.data() };
      setActiveSheetDoc(data);

      const isFromSelf = data.lastUpdatedBy === user.uid;
      if (!isFromSelf || workbookKey === 0) {
        isRemoteUpdateRef.current = true;
        const nextSheets = sanitizeSheetsForFirestore(data.sheets);
        setWorkbookData(nextSheets);
        setWorkbookKey((k) => k + 1);
        setTimeout(() => {
          isRemoteUpdateRef.current = false;
        }, 120);
      }
    });

    return () => unsub();
  }, [user, activeSheetId, viewMode]);

  // Живой онлайн в активной таблице
  useEffect(() => {
    if (!user || !activeSheetId || viewMode !== "sheet") {
      setPresenceMap({});
      return;
    }

    const roomRef = ref(rtdb, `presence/${activeSheetId}`);
    const myPresenceRef = ref(rtdb, `presence/${activeSheetId}/${user.uid}`);

    const payload = {
      uid: user.uid,
      name: user.displayName || user.email?.split("@")[0] || "Участник",
      email: user.email || "",
      color: userColor,
      activeCell: activeCellRef,
      onlineAt: Date.now(),
    };

    set(myPresenceRef, payload);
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
    const cellRef = ref(rtdb, `presence/${activeSheetId}/${user.uid}/activeCell`);
    set(cellRef, activeCellRef).catch(() => {});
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
    setActiveSheetId(sheetObj.id);
    setActiveSheetDoc(sheetObj);
    setWorkbookData(sanitizeSheetsForFirestore(sheetObj.sheets));
    setWorkbookKey((k) => k + 1);
    setShareStatus("");
    setViewMode("sheet");
  };

  const handleCreateSheet = async (e) => {
    e.preventDefault();
    if (!user) return;
    const title = newSheetTitle.trim() || `Таблица ${sheetsList.length + 1}`;
    const initialSheets = sanitizeSheetsForFirestore(createDefaultSheets());
    const docRef = await addDoc(collection(db, "sheets"), {
      title,
      ownerId: user.uid,
      ownerEmail: user.email || "",
      roles: {
        [user.uid]: "admin",
      },
      memberEmails: {
        [user.uid]: user.email || "",
      },
      sheets: initialSheets,
      lastUpdatedBy: user.uid,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    });
    setNewSheetTitle("");
    openSheet({
      id: docRef.id,
      title,
      ownerId: user.uid,
      ownerEmail: user.email || "",
      roles: { [user.uid]: "admin" },
      memberEmails: { [user.uid]: user.email || "" },
      sheets: initialSheets,
    });
  };

  const handleExcelUpload = async (e) => {
    const file = e.target.files?.[0];
    if (!file || !user) return;
    setImportingExcel(true);
    try {
      const buffer = await file.arrayBuffer();
      const parsedSheets = sanitizeSheetsForFirestore(parseExcelBufferToFortuneSheets(buffer));
      const cleanTitle = file.name.replace(/\.(xlsx|xls|csv)$/i, "") || "Импорт из Excel";

      const docRef = await addDoc(collection(db, "sheets"), {
        title: cleanTitle,
        ownerId: user.uid,
        ownerEmail: user.email || "",
        roles: {
          [user.uid]: "admin",
        },
        memberEmails: {
          [user.uid]: user.email || "",
        },
        sheets: parsedSheets,
        lastUpdatedBy: user.uid,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });

      openSheet({
        id: docRef.id,
        title: cleanTitle,
        ownerId: user.uid,
        ownerEmail: user.email || "",
        roles: { [user.uid]: "admin" },
        memberEmails: { [user.uid]: user.email || "" },
        sheets: parsedSheets,
      });
    } catch (err) {
      alert(`Не удалось импортировать файл Excel: ${err.message}`);
    } finally {
      setImportingExcel(false);
      e.target.value = "";
    }
  };

  const handleDeleteSheet = async (sheetId, title) => {
    if (!window.confirm(`Удалить таблицу «${title}» без возможности восстановления?`)) return;
    await deleteDoc(doc(db, "sheets", sheetId));
    if (activeSheetId === sheetId) {
      setActiveSheetId("");
      setViewMode("list");
    }
  };

  const handleAddOrUpdateMember = async (targetUser, role) => {
    if (!activeSheetDoc || !canManageSheetMembers) return;
    await updateDoc(doc(db, "sheets", activeSheetDoc.id), {
      [`roles.${targetUser.uid}`]: role,
      [`memberEmails.${targetUser.uid}`]: targetUser.email,
      updatedAt: serverTimestamp(),
    });
    setShareStatus(`Права для ${targetUser.email}: ${ROLE_LABELS[role]}`);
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
        setShareStatus("Пользователь с таким email ещё не регистрировался на сайте.");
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

  const scheduleSaveSheets = (nextRawSheets) => {
    if (!user || !activeSheetId || !canEdit || isRemoteUpdateRef.current) return;

    if (saveTimerRef.current) {
      clearTimeout(saveTimerRef.current);
    }

    saveTimerRef.current = setTimeout(async () => {
      try {
        const cleanSheets = sanitizeSheetsForFirestore(nextRawSheets);
        await updateDoc(doc(db, "sheets", activeSheetId), {
          sheets: cleanSheets,
          lastUpdatedBy: user.uid,
          updatedAt: serverTimestamp(),
        });
      } catch (err) {
        console.error("Ошибка сохранения таблицы:", err);
      }
    }, 300);
  };

  if (authLoading) {
    return <div style={{ padding: 24, fontFamily: "sans-serif" }}>Загрузка...</div>;
  }

  if (!user) {
    return (
      <div
        style={{
          maxWidth: 400,
          margin: "80px auto",
          padding: 24,
          border: "1px solid #e5e7eb",
          borderRadius: 12,
          fontFamily: "sans-serif",
          background: "#fff",
        }}
      >
        <h2 style={{ marginTop: 0 }}>
          {isRegister ? "Регистрация в Live Sheets" : "Вход в Live Sheets"}
        </h2>

        <form onSubmit={handleAuthSubmit} style={{ display: "flex", flexDirection: "column", gap: 12 }}>
          {isRegister && (
            <input
              type="text"
              placeholder="Имя или ник"
              value={nameInput}
              onChange={(e) => setNameInput(e.target.value)}
              required
              style={{ padding: 10, borderRadius: 8, border: "1px solid #cbd5e1" }}
            />
          )}
          <input
            type="email"
            placeholder="Email"
            value={emailInput}
            onChange={(e) => setEmailInput(e.target.value)}
            required
            style={{ padding: 10, borderRadius: 8, border: "1px solid #cbd5e1" }}
          />
          <input
            type="password"
            placeholder="Пароль (от 6 символов)"
            value={passwordInput}
            onChange={(e) => setPasswordInput(e.target.value)}
            required
            style={{ padding: 10, borderRadius: 8, border: "1px solid #cbd5e1" }}
          />
          {authError && <div style={{ color: "#dc2626", fontSize: 13 }}>{authError}</div>}
          <button
            type="submit"
            style={{
              padding: 10,
              borderRadius: 8,
              border: "none",
              background: "#2563eb",
              color: "#fff",
              cursor: "pointer",
              fontWeight: 600,
            }}
          >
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
            marginTop: 14,
            background: "none",
            border: "none",
            color: "#2563eb",
            cursor: "pointer",
            padding: 0,
          }}
        >
          {isRegister ? "Уже есть аккаунт? Войти" : "Нет аккаунта? Зарегистрироваться"}
        </button>
      </div>
    );
  }

  // Верхняя навигационная шапка
  const renderTopNav = () => (
    <header
      style={{
        display: "flex",
        flexWrap: "wrap",
        gap: 12,
        alignItems: "center",
        justifyContent: "space-between",
        padding: "10px 18px",
        borderBottom: "1px solid #e2e8f0",
        background: "#f8fafc",
      }}
    >
      <div style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
        <strong style={{ fontSize: 16 }}>Live Sheets</strong>

        <button
          type="button"
          onClick={() => setViewMode("list")}
          style={{
            padding: "6px 12px",
            borderRadius: 6,
            border: "1px solid #cbd5e1",
            background: viewMode === "list" ? "#2563eb" : "#fff",
            color: viewMode === "list" ? "#fff" : "#0f172a",
            cursor: "pointer",
            fontWeight: 500,
          }}
        >
          Мои таблицы ({sheetsList.length})
        </button>

        <button
          type="button"
          onClick={() => setViewMode("admin")}
          style={{
            padding: "6px 12px",
            borderRadius: 6,
            border: "1px solid #cbd5e1",
            background: viewMode === "admin" ? "#2563eb" : "#fff",
            color: viewMode === "admin" ? "#fff" : "#0f172a",
            cursor: "pointer",
            fontWeight: 500,
          }}
        >
          Участники и Админ-панель
        </button>
      </div>

      <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
        <span style={{ fontSize: 13, color: "#334155" }}>
          {userProfile?.displayName || user.email}
          {isGlobalAdmin && (
            <span
              style={{
                marginLeft: 6,
                padding: "2px 6px",
                borderRadius: 4,
                background: "#fef3c7",
                color: "#92400e",
                fontWeight: 600,
                fontSize: 11,
              }}
            >
              ADMIN
            </span>
          )}
        </span>
        <button
          type="button"
          onClick={() => signOut(auth)}
          style={{
            padding: "6px 10px",
            borderRadius: 6,
            border: "1px solid #cbd5e1",
            background: "#fff",
            cursor: "pointer",
          }}
        >
          Выйти
        </button>
      </div>
    </header>
  );

  // ЭКРАН 1: СТАРТОВЫЙ СПИСОК ТАБЛИЦ + ЗАГРУЗКА EXCEL
  if (viewMode === "list") {
    return (
      <div style={{ minHeight: "100vh", background: "#f1f5f9", fontFamily: "sans-serif" }}>
        {renderTopNav()}

        <main style={{ maxWidth: 960, margin: "0 auto", padding: "28px 16px" }}>
          <div
            style={{
              display: "flex",
              flexWrap: "wrap",
              gap: 12,
              alignItems: "center",
              justifyContent: "space-between",
              marginBottom: 24,
              padding: 18,
              background: "#fff",
              borderRadius: 12,
              border: "1px solid #e2e8f0",
            }}
          >
            <form onSubmit={handleCreateSheet} style={{ display: "flex", gap: 8, flexWrap: "wrap", flex: 1 }}>
              <input
                type="text"
                placeholder="Название новой таблицы..."
                value={newSheetTitle}
                onChange={(e) => setNewSheetTitle(e.target.value)}
                style={{
                  flex: 1,
                  minWidth: 220,
                  padding: "9px 12px",
                  borderRadius: 8,
                  border: "1px solid #cbd5e1",
                }}
              />
              <button
                type="submit"
                style={{
                  padding: "9px 16px",
                  borderRadius: 8,
                  border: "none",
                  background: "#16a34a",
                  color: "#fff",
                  fontWeight: 600,
                  cursor: "pointer",
                }}
              >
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
                style={{
                  padding: "9px 16px",
                  borderRadius: 8,
                  border: "1px solid #2563eb",
                  background: "#eff6ff",
                  color: "#1d4ed8",
                  fontWeight: 600,
                  cursor: "pointer",
                }}
              >
                {importingExcel ? "Импорт файла..." : "Импорт из Excel (.xlsx / .xls)"}
              </button>
            </div>
          </div>

          <h3 style={{ margin: "0 0 14px", color: "#0f172a" }}>Доступные таблицы</h3>

          {sheetsList.length === 0 ? (
            <div
              style={{
                padding: 32,
                textAlign: "center",
                background: "#fff",
                borderRadius: 12,
                border: "1px solid #e2e8f0",
                color: "#64748b",
              }}
            >
              Пока нет ни одной таблицы. Создай новую или загрузи файл Excel сверху.
            </div>
          ) : (
            <div
              style={{
                display: "grid",
                gridTemplateColumns: "repeat(auto-fill, minmax(280px, 1fr))",
                gap: 14,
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

                return (
                  <div
                    key={item.id}
                    style={{
                      display: "flex",
                      flexDirection: "column",
                      justifyContent: "space-between",
                      padding: 16,
                      background: "#fff",
                      borderRadius: 12,
                      border: "1px solid #e2e8f0",
                      gap: 12,
                    }}
                  >
                    <div>
                      <div style={{ fontWeight: 700, fontSize: 16, marginBottom: 6 }}>
                        {item.title}
                      </div>
                      <div style={{ fontSize: 12, color: "#64748b" }}>
                        Владелец: {item.ownerEmail || "—"}
                      </div>
                      <div style={{ fontSize: 12, color: "#64748b", marginTop: 4 }}>
                        Твоя роль: <strong>{ROLE_LABELS[role] || role}</strong> • Участников:{" "}
                        {membersCount}
                      </div>
                    </div>

                    <div style={{ display: "flex", gap: 8 }}>
                      <button
                        type="button"
                        onClick={() => openSheet(item)}
                        style={{
                          flex: 1,
                          padding: "8px 12px",
                          borderRadius: 8,
                          border: "none",
                          background: "#2563eb",
                          color: "#fff",
                          fontWeight: 600,
                          cursor: "pointer",
                        }}
                      >
                        Открыть
                      </button>

                      {(item.ownerId === user.uid || isGlobalAdmin) && (
                        <button
                          type="button"
                          onClick={() => handleDeleteSheet(item.id, item.title)}
                          style={{
                            padding: "8px 10px",
                            borderRadius: 8,
                            border: "1px solid #fecaca",
                            background: "#fef2f2",
                            color: "#dc2626",
                            cursor: "pointer",
                          }}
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

  // ЭКРАН 2: СПИСОК ВСЕХ УЧАСТНИКОВ И АДМИН-ПАНЕЛЬ
  if (viewMode === "admin") {
    return (
      <div style={{ minHeight: "100vh", background: "#f1f5f9", fontFamily: "sans-serif" }}>
        {renderTopNav()}

        <main style={{ maxWidth: 960, margin: "0 auto", padding: "28px 16px" }}>
          <div
            style={{
              padding: 20,
              background: "#fff",
              borderRadius: 12,
              border: "1px solid #e2e8f0",
              marginBottom: 24,
            }}
          >
            <h2 style={{ marginTop: 0 }}>Все участники платформы ({allUsers.length})</h2>
            {!isGlobalAdmin && (
              <p style={{ fontSize: 13, color: "#64748b" }}>
                Выдавать глобальную админку может только пользователь со статусом ADMIN. Внутри
                своих таблиц ты можешь управлять правами участников через кнопку «Участники и права».
              </p>
            )}

            <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 14 }}>
              <thead>
                <tr style={{ textAlign: "left", borderBottom: "2px solid #e2e8f0" }}>
                  <th style={{ padding: "10px 8px" }}>Имя</th>
                  <th style={{ padding: "10px 8px" }}>Email</th>
                  <th style={{ padding: "10px 8px" }}>Глобальный статус</th>
                  {isGlobalAdmin && <th style={{ padding: "10px 8px" }}>Действие</th>}
                </tr>
              </thead>
              <tbody>
                {allUsers.map((u) => (
                  <tr key={u.uid} style={{ borderBottom: "1px solid #f1f5f9" }}>
                    <td style={{ padding: "10px 8px", fontWeight: 500 }}>
                      {u.displayName || "Без имени"}
                    </td>
                    <td style={{ padding: "10px 8px", color: "#475569" }}>{u.email}</td>
                    <td style={{ padding: "10px 8px" }}>
                      {u.isAdmin ? (
                        <span
                          style={{
                            padding: "3px 8px",
                            borderRadius: 6,
                            background: "#fef3c7",
                            color: "#92400e",
                            fontWeight: 600,
                            fontSize: 12,
                          }}
                        >
                          Администратор
                        </span>
                      ) : (
                        <span style={{ color: "#64748b", fontSize: 13 }}>Участник</span>
                      )}
                    </td>
                    {isGlobalAdmin && (
                      <td style={{ padding: "10px 8px" }}>
                        {u.uid === user.uid ? (
                          <span style={{ fontSize: 12, color: "#94a3b8" }}>Это вы</span>
                        ) : (
                          <button
                            type="button"
                            onClick={() => handleToggleGlobalAdmin(u)}
                            style={{
                              padding: "5px 10px",
                              borderRadius: 6,
                              border: "1px solid #cbd5e1",
                              background: u.isAdmin ? "#fef2f2" : "#eff6ff",
                              color: u.isAdmin ? "#dc2626" : "#1d4ed8",
                              cursor: "pointer",
                              fontSize: 12,
                              fontWeight: 600,
                            }}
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

  // ЭКРАН 3: РЕДАКТОР ОТКРЫТОЙ ТАБЛИЦЫ
  const onlineUsers = Object.values(presenceMap);
  const sheetRoleEntries = Object.entries(activeSheetDoc?.roles || {});

  return (
    <div style={{ display: "flex", flexDirection: "column", height: "100vh", fontFamily: "sans-serif" }}>
      <header
        style={{
          display: "flex",
          flexWrap: "wrap",
          gap: 12,
          alignItems: "center",
          justifyContent: "space-between",
          padding: "8px 16px",
          borderBottom: "1px solid #e2e8f0",
          background: "#f8fafc",
        }}
      >
        <div style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
          <button
            type="button"
            onClick={() => setViewMode("list")}
            style={{
              padding: "6px 10px",
              borderRadius: 6,
              border: "1px solid #cbd5e1",
              background: "#fff",
              cursor: "pointer",
              fontWeight: 600,
            }}
          >
            ← К списку таблиц
          </button>

          <strong style={{ fontSize: 16 }}>{activeSheetDoc?.title || "Таблица"}</strong>

          <span
            style={{
              padding: "3px 8px",
              borderRadius: 6,
              background: canEdit ? "#dcfce7" : "#f1f5f9",
              color: canEdit ? "#166534" : "#475569",
              fontSize: 12,
              fontWeight: 600,
            }}
          >
            {ROLE_LABELS[currentUserSheetRole] || "Просмотр"}
          </span>
        </div>

        <div style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
          <span style={{ fontSize: 13, color: "#334155" }}>
            Клетка: <strong>{activeCellRef}</strong>
          </span>

          <button
            type="button"
            onClick={() => setShowMembersModal((v) => !v)}
            style={{
              padding: "6px 12px",
              borderRadius: 6,
              border: "none",
              background: "#2563eb",
              color: "#fff",
              cursor: "pointer",
              fontWeight: 600,
            }}
          >
            Участники и права ({sheetRoleEntries.length})
          </button>

          <button
            type="button"
            onClick={() => signOut(auth)}
            style={{
              padding: "6px 10px",
              borderRadius: 6,
              border: "1px solid #cbd5e1",
              background: "#fff",
              cursor: "pointer",
            }}
          >
            Выйти
          </button>
        </div>
      </header>

      {/* Панель живого онлайна */}
      <div
        style={{
          display: "flex",
          flexWrap: "wrap",
          gap: 10,
          alignItems: "center",
          padding: "6px 16px",
          borderBottom: "1px solid #e2e8f0",
          background: "#fff",
          fontSize: 13,
        }}
      >
        <strong>В сети ({onlineUsers.length}):</strong>
        {onlineUsers.map((u) => (
          <span
            key={u.uid}
            style={{
              display: "inline-flex",
              alignItems: "center",
              gap: 6,
              padding: "2px 8px",
              borderRadius: 999,
              background: "#f1f5f9",
              border: `1px solid ${u.color || "#94a3b8"}`,
            }}
          >
            <span
              style={{
                width: 8,
                height: 8,
                borderRadius: "50%",
                background: u.color || "#16a34a",
              }}
            />
            <span>{u.name}</span>
            <code style={{ fontWeight: 700 }}>{u.activeCell || "—"}</code>
          </span>
        ))}
      </div>

      {/* Выдвижная панель управления участниками и их правами */}
      {showMembersModal && activeSheetDoc && (
        <div
          style={{
            padding: "14px 18px",
            background: "#f8fafc",
            borderBottom: "1px solid #cbd5e1",
          }}
        >
          <div style={{ maxWidth: 820, margin: "0 auto" }}>
            <div
              style={{
                display: "flex",
                justifyContent: "space-between",
                alignItems: "center",
                marginBottom: 10,
              }}
            >
              <strong>Участники таблицы «{activeSheetDoc.title}»</strong>
              <button
                type="button"
                onClick={() => setShowMembersModal(false)}
                style={{
                  background: "none",
                  border: "none",
                  cursor: "pointer",
                  fontSize: 16,
                }}
              >
                ✕
              </button>
            </div>

            {canManageSheetMembers && (
              <form
                onSubmit={handleShareByEmail}
                style={{ display: "flex", flexWrap: "wrap", gap: 8, marginBottom: 12 }}
              >
                <input
                  type="email"
                  list="registered-users-emails"
                  placeholder="Выберите или введите email участника..."
                  value={shareEmail}
                  onChange={(e) => setShareEmail(e.target.value)}
                  style={{
                    flex: 1,
                    minWidth: 220,
                    padding: "6px 10px",
                    borderRadius: 6,
                    border: "1px solid #cbd5e1",
                  }}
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
                  style={{ padding: "6px 10px", borderRadius: 6, border: "1px solid #cbd5e1" }}
                >
                  <option value="editor">Редактор</option>
                  <option value="viewer">Только просмотр</option>
                  <option value="admin">Админ таблицы</option>
                </select>

                <button
                  type="submit"
                  style={{
                    padding: "6px 14px",
                    borderRadius: 6,
                    border: "none",
                    background: "#16a34a",
                    color: "#fff",
                    fontWeight: 600,
                    cursor: "pointer",
                  }}
                >
                  Добавить / обновить
                </button>
                {shareStatus && (
                  <span style={{ alignSelf: "center", fontSize: 13, color: "#0f766e" }}>
                    {shareStatus}
                  </span>
                )}
              </form>
            )}

            <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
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
                      alignItems: "center",
                      justifyContent: "space-between",
                      padding: "6px 10px",
                      background: "#fff",
                      borderRadius: 6,
                      border: "1px solid #e2e8f0",
                      fontSize: 13,
                    }}
                  >
                    <span>
                      <strong>{email}</strong>
                    </span>

                    <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                      {isOwner ? (
                        <span style={{ color: "#1d4ed8", fontWeight: 600 }}>Владелец</span>
                      ) : canManageSheetMembers ? (
                        <>
                          <select
                            value={roleValue}
                            onChange={(e) =>
                              handleAddOrUpdateMember({ uid: memberUid, email }, e.target.value)
                            }
                            style={{
                              padding: "4px 8px",
                              borderRadius: 6,
                              border: "1px solid #cbd5e1",
                            }}
                          >
                            <option value="editor">Редактор</option>
                            <option value="viewer">Только просмотр</option>
                            <option value="admin">Админ таблицы</option>
                          </select>
                          <button
                            type="button"
                            onClick={() => handleRemoveMember(memberUid)}
                            style={{
                              padding: "4px 8px",
                              borderRadius: 6,
                              border: "1px solid #fecaca",
                              background: "#fef2f2",
                              color: "#dc2626",
                              cursor: "pointer",
                            }}
                          >
                            Убрать
                          </button>
                        </>
                      ) : (
                        <span>{ROLE_LABELS[roleValue] || roleValue}</span>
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
            key={`${activeSheetDoc.id}-${workbookKey}`}
            data={workbookData}
            allowEdit={canEdit}
            onChange={(nextData) => {
              setWorkbookData(nextData);
              scheduleSaveSheets(nextData);
            }}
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
