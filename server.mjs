import { createServer } from "node:http";
import { copyFile, readFile, readdir, stat, unlink } from "node:fs/promises";
import { existsSync, mkdirSync } from "node:fs";
import { pbkdf2Sync, randomBytes, timingSafeEqual } from "node:crypto";
import { networkInterfaces } from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { DatabaseSync } from "node:sqlite";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const allowLan = process.env.ALLOW_LAN === "1";
const host = process.env.HOST || (allowLan ? "0.0.0.0" : "127.0.0.1");
const port = Number(process.env.PORT || 5173);
const dataDir = path.join(__dirname, "data");
const backupsDir = path.join(__dirname, "backups");
const distDir = path.join(__dirname, "dist");
const dbPath = process.env.GLASSES_FACTORY_DB || path.join(dataDir, "glasses-factory.sqlite");
const roles = ["admin", "manager", "warehouse", "purchase", "qc", "worker", "viewer"];

mkdirSync(dataDir, { recursive: true });
mkdirSync(backupsDir, { recursive: true });

const db = new DatabaseSync(dbPath);
db.exec(`
  CREATE TABLE IF NOT EXISTS app_state (
    key TEXT PRIMARY KEY,
    value TEXT NOT NULL,
    updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
  );

  CREATE TABLE IF NOT EXISTS users (
    id TEXT PRIMARY KEY,
    username TEXT NOT NULL UNIQUE,
    name TEXT NOT NULL,
    role TEXT NOT NULL CHECK(role IN ('admin', 'manager', 'warehouse', 'purchase', 'qc', 'worker', 'viewer')),
    password_hash TEXT NOT NULL,
    salt TEXT NOT NULL,
    active INTEGER NOT NULL DEFAULT 1,
    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
  );

  CREATE TABLE IF NOT EXISTS sessions (
    token TEXT PRIMARY KEY,
    user_id TEXT NOT NULL,
    expires_at TEXT NOT NULL,
    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY(user_id) REFERENCES users(id)
  );

  CREATE TABLE IF NOT EXISTS operation_logs (
    id TEXT PRIMARY KEY,
    user_id TEXT,
    user_name TEXT,
    action TEXT NOT NULL,
    module TEXT NOT NULL,
    target_id TEXT,
    target_name TEXT,
    before_data TEXT,
    after_data TEXT,
    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
  );
`);

function migrateUsersRoleConstraint() {
  const row = db.prepare("SELECT sql FROM sqlite_master WHERE type = 'table' AND name = 'users'").get();
  if (!row?.sql || row.sql.includes("'manager'")) return;
  db.exec("PRAGMA foreign_keys = OFF");
  db.exec("BEGIN");
  try {
    db.exec(`
      CREATE TABLE users_new (
        id TEXT PRIMARY KEY,
        username TEXT NOT NULL UNIQUE,
        name TEXT NOT NULL,
        role TEXT NOT NULL CHECK(role IN ('admin', 'manager', 'warehouse', 'purchase', 'qc', 'worker', 'viewer')),
        password_hash TEXT NOT NULL,
        salt TEXT NOT NULL,
        active INTEGER NOT NULL DEFAULT 1,
        created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
        updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
      );
      INSERT INTO users_new (id, username, name, role, password_hash, salt, active, created_at, updated_at)
      SELECT id, username, name,
        CASE role WHEN 'editor' THEN 'manager' WHEN 'viewer' THEN 'viewer' ELSE role END,
        password_hash, salt, active, created_at, updated_at
      FROM users;
      DROP TABLE users;
      ALTER TABLE users_new RENAME TO users;
    `);
    db.exec("COMMIT");
  } catch (error) {
    db.exec("ROLLBACK");
    throw error;
  } finally {
    db.exec("PRAGMA foreign_keys = ON");
  }
}

migrateUsersRoleConstraint();

const getStateStmt = db.prepare("SELECT key, value FROM app_state");
const upsertStateStmt = db.prepare(`
  INSERT INTO app_state (key, value, updated_at)
  VALUES (?, ?, CURRENT_TIMESTAMP)
  ON CONFLICT(key) DO UPDATE SET
    value = excluded.value,
    updated_at = CURRENT_TIMESTAMP
`);
const userCountStmt = db.prepare("SELECT COUNT(*) AS count FROM users");
const getUserByUsernameStmt = db.prepare("SELECT * FROM users WHERE username = ?");
const getUserByIdStmt = db.prepare("SELECT * FROM users WHERE id = ?");
const listUsersStmt = db.prepare("SELECT id, username, name, role, active, created_at, updated_at FROM users ORDER BY created_at ASC");
const createUserStmt = db.prepare("INSERT INTO users (id, username, name, role, password_hash, salt, active) VALUES (?, ?, ?, ?, ?, ?, ?)");
const updateUserStmt = db.prepare("UPDATE users SET name = ?, role = ?, active = ?, updated_at = CURRENT_TIMESTAMP WHERE id = ?");
const updatePasswordStmt = db.prepare("UPDATE users SET password_hash = ?, salt = ?, updated_at = CURRENT_TIMESTAMP WHERE id = ?");
const createSessionStmt = db.prepare("INSERT INTO sessions (token, user_id, expires_at) VALUES (?, ?, ?)");
const getSessionStmt = db.prepare(`
  SELECT sessions.token, sessions.expires_at, users.id, users.username, users.name, users.role, users.active
  FROM sessions
  JOIN users ON users.id = sessions.user_id
  WHERE sessions.token = ?
`);
const deleteSessionStmt = db.prepare("DELETE FROM sessions WHERE token = ?");
const cleanupSessionsStmt = db.prepare("DELETE FROM sessions WHERE expires_at <= datetime('now')");
const createOperationLogStmt = db.prepare(`
  INSERT INTO operation_logs (id, user_id, user_name, action, module, target_id, target_name, before_data, after_data)
  VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
`);
const listOperationLogsStmt = db.prepare(`
  SELECT id, user_id, user_name, action, module, target_id, target_name, before_data, after_data, created_at
  FROM operation_logs
  WHERE (? = '' OR date(created_at) >= date(?))
    AND (? = '' OR date(created_at) <= date(?))
    AND (? = '' OR user_name LIKE ? OR user_id LIKE ?)
    AND (? = '' OR module = ?)
    AND (? = '' OR action LIKE ? OR target_name LIKE ? OR target_id LIKE ?)
  ORDER BY datetime(created_at) DESC
  LIMIT 300
`);

const mimeTypes = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".svg": "image/svg+xml",
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".ico": "image/x-icon",
};

function sendJson(res, status, payload) {
  res.writeHead(status, {
    "content-type": "application/json; charset=utf-8",
    "cache-control": "no-store",
  });
  res.end(JSON.stringify(payload));
}

function sendAuthCookie(res, token, expiresAt) {
  const expires = new Date(expiresAt).toUTCString();
  res.setHeader("set-cookie", `gf_session=${token}; Path=/; HttpOnly; SameSite=Lax; Expires=${expires}`);
}

function clearAuthCookie(res) {
  res.setHeader("set-cookie", "gf_session=; Path=/; HttpOnly; SameSite=Lax; Max-Age=0");
}

async function readRequestJson(req) {
  const chunks = [];
  for await (const chunk of req) chunks.push(chunk);
  const raw = Buffer.concat(chunks).toString("utf8");
  return raw ? JSON.parse(raw) : {};
}

function loadState() {
  const state = {};
  for (const row of getStateStmt.all()) {
    try {
      state[row.key] = JSON.parse(row.value);
    } catch {
      state[row.key] = null;
    }
  }
  return state;
}

function saveState(payload) {
  const entries = Object.entries(payload || {});
  db.exec("BEGIN");
  try {
    for (const [key, value] of entries) {
      upsertStateStmt.run(key, JSON.stringify(value));
    }
    db.exec("COMMIT");
  } catch (error) {
    db.exec("ROLLBACK");
    throw error;
  }
}

function parseCookies(req) {
  return Object.fromEntries(String(req.headers.cookie || "").split(";").map((item) => {
    const [key, ...rest] = item.trim().split("=");
    return [key, decodeURIComponent(rest.join("=") || "")];
  }).filter(([key]) => key));
}

function publicUser(row) {
  if (!row) return null;
  return { id: row.id, username: row.username, name: row.name, role: row.role, active: Boolean(row.active) };
}

function hashPassword(password, salt = randomBytes(16).toString("hex")) {
  const hash = pbkdf2Sync(String(password), salt, 210000, 32, "sha256").toString("hex");
  return { hash, salt };
}

function verifyPassword(password, row) {
  const { hash } = hashPassword(password, row.salt);
  const expected = Buffer.from(row.password_hash, "hex");
  const actual = Buffer.from(hash, "hex");
  return expected.length === actual.length && timingSafeEqual(expected, actual);
}

function validateUserInput(body, requirePassword = true) {
  const username = String(body.username || "").trim();
  const name = String(body.name || username || "").trim();
  const role = roles.includes(body.role) ? body.role : "viewer";
  const password = String(body.password || "");
  if (!/^[A-Za-z0-9_.-]{3,32}$/.test(username)) throw new Error("账号需为3-32位字母、数字、点、下划线或短横线");
  if (!name) throw new Error("姓名不能为空");
  if (requirePassword && password.length < 6) throw new Error("密码至少6位");
  return { username, name, role, password };
}

function createUser(body, roleOverride) {
  const input = validateUserInput({ ...body, role: roleOverride || body.role });
  if (getUserByUsernameStmt.get(input.username)) throw new Error("账号已存在");
  const id = randomBytes(12).toString("hex");
  const { hash, salt } = hashPassword(input.password);
  createUserStmt.run(id, input.username, input.name, input.role, hash, salt, body.active === false ? 0 : 1);
  return publicUser(getUserByIdStmt.get(id));
}

function createSession(user, res) {
  cleanupSessionsStmt.run();
  const token = randomBytes(32).toString("hex");
  const expiresAt = new Date(Date.now() + 7 * 24 * 60 * 60 * 1000).toISOString();
  createSessionStmt.run(token, user.id, expiresAt);
  sendAuthCookie(res, token, expiresAt);
}

function getCurrentUser(req) {
  const token = parseCookies(req).gf_session;
  if (!token) return null;
  const session = getSessionStmt.get(token);
  if (!session || !session.active || new Date(session.expires_at).getTime() <= Date.now()) {
    if (session) deleteSessionStmt.run(token);
    return null;
  }
  return publicUser(session);
}

function requireUser(req, res) {
  const user = getCurrentUser(req);
  if (!user) {
    sendJson(res, 401, { ok: false, error: "请先登录", setupRequired: userCountStmt.get().count === 0 });
    return null;
  }
  return user;
}

function requireRole(user, roles, res) {
  if (!roles.includes(user.role)) {
    sendJson(res, 403, { ok: false, error: "没有权限执行此操作" });
    return false;
  }
  return true;
}

function jsonText(value) {
  if (value === undefined) return "";
  try {
    return JSON.stringify(value);
  } catch {
    return String(value);
  }
}

function createOperationLog(user, body) {
  const id = randomBytes(12).toString("hex");
  createOperationLogStmt.run(
    id,
    user?.id || "",
    user?.name || user?.username || "系统",
    String(body.action || "操作"),
    String(body.module || "系统"),
    String(body.targetId || body.target_id || ""),
    String(body.targetName || body.target_name || ""),
    jsonText(body.beforeData ?? body.before_data ?? ""),
    jsonText(body.afterData ?? body.after_data ?? "")
  );
  return id;
}

function getLanAddress() {
  for (const infos of Object.values(networkInterfaces())) {
    for (const info of infos || []) {
      if (info.family === "IPv4" && !info.internal) return info.address;
    }
  }
  return "本机局域网IP";
}

function localDateStamp(date = new Date()) {
  const pad = (value) => String(value).padStart(2, "0");
  return `${date.getFullYear()}${pad(date.getMonth() + 1)}${pad(date.getDate())}`;
}

function localDateTimeStamp(date = new Date()) {
  const pad = (value) => String(value).padStart(2, "0");
  return `${localDateStamp(date)}${pad(date.getHours())}${pad(date.getMinutes())}${pad(date.getSeconds())}`;
}

async function cleanupBackups() {
  const files = (await readdir(backupsDir).catch(() => []))
    .filter((name) => name.endsWith(".sqlite"))
    .sort()
    .reverse();
  await Promise.all(files.slice(30).map((name) => unlink(path.join(backupsDir, name)).catch(() => {})));
}

async function createBackup(reason = "manual") {
  mkdirSync(backupsDir, { recursive: true });
  const stamp = localDateTimeStamp();
  const target = path.join(backupsDir, `glasses-factory-${stamp}-${reason}.sqlite`);
  await copyFile(dbPath, target);
  await cleanupBackups();
  return target;
}

async function autoBackupToday() {
  const today = localDateStamp();
  const files = await readdir(backupsDir).catch(() => []);
  if (!files.some((name) => name.includes(today) && name.endsWith(".sqlite"))) {
    await createBackup("auto");
  } else {
    await cleanupBackups();
  }
}

async function serveStatic(req, res) {
  const url = new URL(req.url, `http://${req.headers.host}`);
  const decodedPath = decodeURIComponent(url.pathname);
  const safePath = path.normalize(decodedPath).replace(/^(\.\.[/\\])+/, "");
  let filePath = path.join(distDir, safePath === "/" ? "index.html" : safePath);

  try {
    const info = await stat(filePath);
    if (info.isDirectory()) filePath = path.join(filePath, "index.html");
  } catch {
    filePath = path.join(distDir, "index.html");
  }

  try {
    const body = await readFile(filePath);
    const ext = path.extname(filePath);
    res.writeHead(200, {
      "content-type": mimeTypes[ext] || "application/octet-stream",
      "cache-control": ext === ".html" ? "no-store" : "public, max-age=31536000, immutable",
    });
    res.end(body);
  } catch {
    res.writeHead(404, { "content-type": "text/plain; charset=utf-8" });
    res.end("Not found");
  }
}

if (!existsSync(path.join(distDir, "index.html"))) {
  console.error("dist/index.html 不存在，请先运行 npm run build。");
  process.exit(1);
}

const server = createServer(async (req, res) => {
  try {
    const url = new URL(req.url, `http://${req.headers.host}`);

    if (url.pathname === "/api/health") {
      sendJson(res, 200, { ok: true });
      return;
    }

    if (url.pathname === "/api/session" && req.method === "GET") {
      sendJson(res, 200, { ok: true, user: getCurrentUser(req), setupRequired: userCountStmt.get().count === 0 });
      return;
    }

    if (url.pathname === "/api/setup" && req.method === "POST") {
      if (userCountStmt.get().count > 0) {
        sendJson(res, 409, { ok: false, error: "管理员已创建" });
        return;
      }
      const body = await readRequestJson(req);
      const user = createUser({ ...body, role: "admin" }, "admin");
      createSession(user, res);
      sendJson(res, 200, { ok: true, user });
      return;
    }

    if (url.pathname === "/api/login" && req.method === "POST") {
      const body = await readRequestJson(req);
      const username = String(body.username || "").trim();
      const password = String(body.password || "");
      const row = getUserByUsernameStmt.get(username);
      if (!row || !row.active || !verifyPassword(password, row)) {
        sendJson(res, 401, { ok: false, error: "账号或密码不正确" });
        return;
      }
      const user = publicUser(row);
      createSession(user, res);
      sendJson(res, 200, { ok: true, user });
      return;
    }

    if (url.pathname === "/api/logout" && req.method === "POST") {
      const token = parseCookies(req).gf_session;
      if (token) deleteSessionStmt.run(token);
      clearAuthCookie(res);
      sendJson(res, 200, { ok: true });
      return;
    }

    if (url.pathname === "/api/users" && req.method === "GET") {
      const user = requireUser(req, res);
      if (!user || !requireRole(user, ["admin"], res)) return;
      sendJson(res, 200, { ok: true, users: listUsersStmt.all().map(publicUser) });
      return;
    }

    if (url.pathname === "/api/users" && req.method === "POST") {
      const user = requireUser(req, res);
      if (!user || !requireRole(user, ["admin"], res)) return;
      const body = await readRequestJson(req);
      const created = createUser(body);
      createOperationLog(user, { action: "新增用户", module: "用户管理", targetId: created.id, targetName: created.name, afterData: created });
      sendJson(res, 200, { ok: true, user: created });
      return;
    }

    if (url.pathname === "/api/users/update" && req.method === "POST") {
      const user = requireUser(req, res);
      if (!user || !requireRole(user, ["admin"], res)) return;
      const body = await readRequestJson(req);
      const target = getUserByIdStmt.get(String(body.id || ""));
      if (!target) {
        sendJson(res, 404, { ok: false, error: "用户不存在" });
        return;
      }
      const active = body.active === false ? 0 : 1;
      if (target.id === user.id && active === 0) {
        sendJson(res, 400, { ok: false, error: "不能停用当前登录账号" });
        return;
      }
      const role = roles.includes(body.role) ? body.role : target.role;
      const before = publicUser(target);
      updateUserStmt.run(String(body.name || target.name).trim() || target.name, role, active, target.id);
      if (body.password) {
        if (String(body.password).length < 6) throw new Error("密码至少6位");
        const { hash, salt } = hashPassword(body.password);
        updatePasswordStmt.run(hash, salt, target.id);
      }
      const updated = publicUser(getUserByIdStmt.get(target.id));
      if (before.active && !updated.active) {
        createOperationLog(user, { action: "停用用户", module: "用户管理", targetId: updated.id, targetName: updated.name, beforeData: before, afterData: updated });
      } else if (before.role !== updated.role) {
        createOperationLog(user, { action: "修改用户权限", module: "用户管理", targetId: updated.id, targetName: updated.name, beforeData: before, afterData: updated });
      } else {
        createOperationLog(user, { action: "编辑用户", module: "用户管理", targetId: updated.id, targetName: updated.name, beforeData: before, afterData: updated });
      }
      sendJson(res, 200, { ok: true, user: updated });
      return;
    }

    if (url.pathname === "/api/logs" && req.method === "GET") {
      const user = requireUser(req, res);
      if (!user || !requireRole(user, ["admin", "manager"], res)) return;
      const start = url.searchParams.get("start") || "";
      const end = url.searchParams.get("end") || "";
      const userKeyword = url.searchParams.get("user") || "";
      const moduleName = url.searchParams.get("module") || "";
      const keyword = url.searchParams.get("keyword") || "";
      const likeUser = `%${userKeyword}%`;
      const likeKeyword = `%${keyword}%`;
      const logs = listOperationLogsStmt.all(
        start, start,
        end, end,
        userKeyword, likeUser, likeUser,
        moduleName, moduleName,
        keyword, likeKeyword, likeKeyword, likeKeyword
      ).map((row) => ({
        ...row,
        before_data: row.before_data ? JSON.parse(row.before_data) : null,
        after_data: row.after_data ? JSON.parse(row.after_data) : null,
      }));
      sendJson(res, 200, { ok: true, logs });
      return;
    }

    if (url.pathname === "/api/logs" && req.method === "POST") {
      const user = requireUser(req, res);
      if (!user) return;
      const body = await readRequestJson(req);
      const id = createOperationLog(user, body);
      sendJson(res, 200, { ok: true, id });
      return;
    }

    if (url.pathname === "/api/backups" && req.method === "POST") {
      const user = requireUser(req, res);
      if (!user || !requireRole(user, ["admin"], res)) return;
      const file = await createBackup("manual");
      createOperationLog(user, { action: "手动备份", module: "系统设置", targetId: path.basename(file), targetName: path.basename(file), afterData: { file } });
      sendJson(res, 200, { ok: true, file });
      return;
    }

    if (url.pathname === "/api/state" && req.method === "GET") {
      const user = requireUser(req, res);
      if (!user) return;
      sendJson(res, 200, { ok: true, state: loadState(), dbPath });
      return;
    }

    if (url.pathname === "/api/state" && req.method === "POST") {
      const user = requireUser(req, res);
      if (!user || !requireRole(user, ["admin", "manager", "warehouse", "purchase", "qc", "worker"], res)) return;
      const body = await readRequestJson(req);
      saveState(body.state || {});
      sendJson(res, 200, { ok: true });
      return;
    }

    if (url.pathname.startsWith("/api/")) {
      sendJson(res, 404, { ok: false, error: "API not found" });
      return;
    }

    await serveStatic(req, res);
  } catch (error) {
    console.error(error);
    sendJson(res, 500, { ok: false, error: "Server error" });
  }
});

autoBackupToday().catch((error) => {
  console.warn("自动备份失败：", error);
});

server.listen(port, host, () => {
  const lanAddress = getLanAddress();
  console.log(`本机访问：http://127.0.0.1:${port}`);
  if (host === "0.0.0.0" || allowLan) {
    console.log(`局域网访问：http://${lanAddress}:${port}`);
  } else {
    console.log("局域网访问：默认关闭。如需开启，请用 ALLOW_LAN=1 启动。");
  }
  console.log(`SQLite 数据库: ${dbPath}`);
  console.log(`备份目录: ${backupsDir}`);
});

function shutdown() {
  server.close(() => {
    db.close();
    process.exit(0);
  });
}

process.on("SIGINT", shutdown);
process.on("SIGTERM", shutdown);
