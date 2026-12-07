import { useEffect, useMemo, useRef, useState } from "react";
import { Workbook } from "@fortune-sheet/react";
import "@fortune-sheet/react/dist/index.css";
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

function createDefaultSheets(title = "Таблица 1") {
  return [
    {
      name: "Лист 1",
      color: "",
      status: 1,
      order: 0,
      row: 30,
      column: 15,
      celldata: [],
      data: Array.from({ length: 30 }, () => Array.from({ length: 15 }, () => null)),
    },
    {
      titleNote: title,
    } && {
      name: "Лист 2",
      color: "",
      status: 0,
      order: 1,
      row: 30,
      column: 15,
      celldata: [],
      data: Array.from({ length: 30 }, () => Array.from({ length: 15 }, () => null)),
    },
  ];
}

function sanitizeSheetsForFirestore(sheets) {
  if (!Array.isArray(sheets) || sheets.length === 0) {
    return createDefaultSheets();
  }
  return sheets.map((sheet, index) => ({
    name: sheet.name || `Лист ${index + 1}`,
    color: sheet.color || "",
    status: sheet.status ? 1 : 0,
    order: typeof sheet.order === "number" ? sheet.order : index,
    row: sheet.row || 30,
    column: sheet.column || 15,
    celldata: Array.isArray(sheet.celldata) ? sheet.celldata : [],
  }));
}

export default function App() {
  const [user, setUser] = useState(null);
  const [authLoading, setAuthLoading] = useState(true);

  const [isRegister, setIsRegister] = useState(false);
  const [nameInput, setNameInput] = useState("");
  const [emailInput, setEmailInput] = useState("");
  const [passwordInput, setPasswordInput] = useState("");
  const [authError, setAuthError] = useState("");

  const [sheetsList, setSheetsList] = useState([]);
  const [activeSheetId, setActiveSheetId] = useState("");
  const [activeSheetDoc, setActiveSheetDoc] = useState(null);
  const [workbookData, setWorkbookData] = useState(createDefaultSheets());
  const [workbookKey, setWorkbookKey] = useState(0);

  const [newSheetTitle, setNewSheetTitle] = useState("");
  const [shareEmail, setShareEmail] = useState("");
  const [shareRole, setShareRole] = useState("editor");
  const [shareStatus, setShareStatus] = useState("");

  const [presenceMap, setPresenceMap] = useState({});
  const [activeCellRef, setActiveCellRef] = useState("A1");

  const saveTimerRef = useRef(null);
  const isRemoteUpdateRef = useRef(false);

  const userColor = useMemo(() => {
    if (!user?.uid) return COLORS[0];
    let hash = 0;
    for (let i = 0; i < user.uid.length; i += 1) {
      hash = (hash + user.uid.charCodeAt(i)) % COLORS.length;
    }
    return COLORS[hash];
  }, [user?.uid]);

  useEffect(() => {
    const unsub = onAuthStateChanged(auth, async (currentUser) => {
      setUser(currentUser);
      setAuthLoading(false);

      if (currentUser) {
        await setDoc(
          doc(db, "users", currentUser.uid),
          {
            uid: currentUser.uid,
            email: (currentUser.email || "").toLowerCase(),
            displayName:
              currentUser.displayName || currentUser.email?.split("@")[0] || "Участник",
            updatedAt: serverTimestamp(),
          },
          { merge: true }
        );
      }
    });
    return () => unsub();
  }, []);

  useEffect(() => {
    if (!user) {
      setSheetsList([]);
      setActiveSheetId("");
      setActiveSheetDoc(null);
      return;
    }

    const q = query(
      collection(db, "sheets"),
      or(
        where("ownerId", "==", user.uid),
        where(`roles.${user.uid}`, "in", ["editor", "viewer"])
      )
    );

    const unsub = onSnapshot(q, (snapshot) => {
      const items = snapshot.docs.map((d) => ({
        id: d.id,
        ...d.data(),
      }));
      items.sort((a, b) => (b.updatedAt?.seconds || 0) - (a.updatedAt?.seconds || 0));
      setSheetsList(items);

      if (!activeSheetId && items.length > 0) {
        setActiveSheetId(items[0].id);
      } else if (activeSheetId && !items.some((item) => item.id === activeSheetId)) {
        setActiveSheetId(items[0]?.id || "");
      }
    });

    return () => unsub();
  }, [user, activeSheetId]);

  useEffect(() => {
    if (!user || !activeSheetId) {
      setActiveSheetDoc(null);
      return;
    }

    const sheetRef = doc(db, "sheets", activeSheetId);
    const unsub = onSnapshot(sheetRef, (snap) => {
      if (!snap.exists()) {
        setActiveSheetDoc(null);
        return;
      }
      const data = { id: snap.id, ...snap.data() };
      setActiveSheetDoc(data);

      const isFromSelf = data.lastUpdatedBy === user.uid;
      if (!isFromSelf) {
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
  }, [user, activeSheetId]);

  useEffect(() => {
    if (!user || !activeSheetId) {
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
  }, [user, activeSheetId, userColor]);

  useEffect(() => {
    if (!user || !activeSheetId) return;
    const cellRef = ref(rtdb, `presence/${activeSheetId}/${user.uid}/activeCell`);
    set(cellRef, activeCellRef).catch(() => {});
  }, [activeCellRef, user, activeSheetId]);

  const canEdit = useMemo(() => {
    if (!user || !activeSheetDoc) return false;
    return (
      activeSheetDoc.ownerId === user.uid ||
      activeSheetDoc.roles?.[user.uid] === "editor"
    );
  }, [user, activeSheetDoc]);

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

  const handleCreateSheet = async (e) => {
    e.preventDefault();
    if (!user) return;
    const title = newSheetTitle.trim() || `Таблица ${sheetsList.length + 1}`;
    const docRef = await addDoc(collection(db, "sheets"), {
      title,
      ownerId: user.uid,
      ownerEmail: user.email || "",
      roles: {
        [user.uid]: "editor",
      },
      memberEmails: {
        [user.uid]: user.email || "",
      },
      sheets: sanitizeSheetsForFirestore(createDefaultSheets(title)),
      lastUpdatedBy: user.uid,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    });
    setNewSheetTitle("");
    setActiveSheetId(docRef.id);
    setWorkbookData(createDefaultSheets(title));
    setWorkbookKey((k) => k + 1);
  };

  const handleShareAccess = async (e) => {
    e.preventDefault();
    setShareStatus("");
    if (!user || !activeSheetDoc || activeSheetDoc.ownerId !== user.uid) {
      setShareStatus("Выдавать доступ может только владелец таблицы.");
      return;
    }

    const targetEmail = shareEmail.trim().toLowerCase();
    if (!targetEmail) return;

    const q = query(collection(db, "users"), where("email", "==", targetEmail));
    const snap = await getDocs(q);
    if (snap.empty) {
      setShareStatus("Пользователь с таким email ещё не регистрировался на сайте.");
      return;
    }

    const targetUser = snap.docs[0].data();
    await updateDoc(doc(db, "sheets", activeSheetDoc.id), {
      [`roles.${targetUser.uid}`]: shareRole,
      [`memberEmails.${targetUser.uid}`]: targetUser.email,
      updatedAt: serverTimestamp(),
    });

    setShareEmail("");
    setShareStatus(`Доступ (${shareRole}) выдан для ${targetUser.email}`);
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

  const onlineUsers = Object.values(presenceMap);

  return (
    <div style={{ display: "flex", flexDirection: "column", height: "100vh", fontFamily: "sans-serif" }}>
      <header
        style={{
          display: "flex",
          flexWrap: "wrap",
          gap: 12,
          alignItems: "center",
          justifyContent: "space-between",
          padding: "10px 16px",
          borderBottom: "1px solid #e2e8f0",
          background: "#f8fafc",
        }}
      >
        <div style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
          <strong>Live Sheets</strong>

          <select
            value={activeSheetId}
            onChange={(e) => setActiveSheetId(e.target.value)}
            style={{ padding: "6px 10px", borderRadius: 6, border: "1px solid #cbd5e1" }}
          >
            {sheetsList.length === 0 && <option value="">Нет доступных таблиц</option>}
            {sheetsList.map((s) => (
              <option key={s.id} value={s.id}>
                {s.title}
              </option>
            ))}
          </select>

          <form onSubmit={handleCreateSheet} style={{ display: "flex", gap: 6 }}>
            <input
              type="text"
              placeholder="Новая таблица..."
              value={newSheetTitle}
              onChange={(e) => setNewSheetTitle(e.target.value)}
              style={{ padding: "6px 10px", borderRadius: 6, border: "1px solid #cbd5e1" }}
            />
            <button
              type="submit"
              style={{
                padding: "6px 12px",
                borderRadius: 6,
                border: "none",
                background: "#16a34a",
                color: "#fff",
                cursor: "pointer",
              }}
            >
              + Создать
            </button>
          </form>
        </div>

        <div style={{ display: "flex", alignItems: "center", gap: 12, flexWrap: "wrap" }}>
          <span style={{ fontSize: 13, color: "#334155" }}>
            {user.email} • Клетка: <strong>{activeCellRef}</strong>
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

      <div
        style={{
          display: "flex",
          flexWrap: "wrap",
          gap: 16,
          alignItems: "center",
          justifyContent: "space-between",
          padding: "8px 16px",
          borderBottom: "1px solid #e2e8f0",
          background: "#fff",
          fontSize: 13,
        }}
      >
        <div style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap" }}>
          <strong>В сети ({onlineUsers.length}):</strong>
          {onlineUsers.map((u) => (
            <span
              key={u.uid}
              style={{
                display: "inline-flex",
                alignItems: "center",
                gap: 6,
                padding: "3px 8px",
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

        {activeSheetDoc && activeSheetDoc.ownerId === user.uid && (
          <form onSubmit={handleShareAccess} style={{ display: "flex", alignItems: "center", gap: 6 }}>
            <input
              type="email"
              placeholder="Email участника..."
              value={shareEmail}
              onChange={(e) => setShareEmail(e.target.value)}
              style={{ padding: "4px 8px", borderRadius: 6, border: "1px solid #cbd5e1" }}
            />
            <select
              value={shareRole}
              onChange={(e) => setShareRole(e.target.value)}
              style={{ padding: "4px 8px", borderRadius: 6, border: "1px solid #cbd5e1" }}
            >
              <option value="editor">Редактор</option>
              <option value="viewer">Только просмотр</option>
            </select>
            <button
              type="submit"
              style={{
                padding: "4px 10px",
                borderRadius: 6,
                border: "none",
                background: "#2563eb",
                color: "#fff",
                cursor: "pointer",
              }}
            >
              Выдать доступ
            </button>
            {shareStatus && <span style={{ color: "#0f766e" }}>{shareStatus}</span>}
          </form>
        )}
      </div>

      <div style={{ flex: 1, minHeight: 0 }}>
        {activeSheetDoc ? (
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
        ) : (
          <div style={{ padding: 24, color: "#64748b" }}>
            Создай первую таблицу кнопкой <strong>+ Создать</strong> вверху или попроси владельца выдать доступ.
          </div>
        )}
      </div>
    </div>
  );
}
