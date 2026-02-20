/************************************************************
 * Ocampo's Warehouse Inventory System - Phase 2.2 (PDF Export Added)
 * AUTH + SIDEBAR + INVENTORY + REQUEST ITEMS + APPROVALS + HISTORY
 *
 * ✅ FILE: Code.gs (SINGLE FILE)
 *
 * SHEETS USED:
 *  - USERS (Email | PasswordHash | Salt | Role | Department)
 *  - DEPARTMENTS (Department list in Col A starting A2)
 *  - ITEMS_MASTER (A Code | B Name | C Category | D Department | E Stock | F Unit | G Status | H ImageURL)
 *  - TXN_LOG (Requests/Approvals/History)
 *
 * ROLES:
 *  - ADMIN: full access (can pick any department)
 *  - MANAGER: full access (can pick any department)
 *  - STAFF: restricted to their Department (set in USERS col E)
 *
 * REQUEST FLOW:
 *  - Requester selects SOURCE DEPARTMENT (where item comes from)
 *  - Select item (from that source dept)
 *  - Submit => row goes to TXN_LOG status = PENDING
 *  - Approver: users logged-in with department = SOURCE DEPARTMENT (or ADMIN/MANAGER)
 *    see pending requests & approve/reject
 *  - On approve: deduct from ITEMS_MASTER stock (source dept item)
 *  - Status moves to APPROVED/REJECTED, and stays in TXN_LOG as history
 *
 * ✅ NEW:
 *  - PDF Export (Inventory + History) via getPdfExport() (Base64 download)
 ************************************************************/

/*************** CONFIG ***************/
const SPREADSHEET_ID = "1ghNd7SY8GR8fMICm01mh6hTS7bu_4hS1l33ma3PhGTM";

const SHEET_ITEMS = "ITEMS_MASTER";
const SHEET_DEPTS = "DEPARTMENTS";
const SHEET_USERS = "USERS";
const SHEET_TXN  = "TXN_LOG";

const LOW_STOCK_THRESHOLD = 10;
const CODE_PAD = 4; // HR-0001, MIS-0001

const STRICT_DEPT_MATCH_ON_EDIT = true;

// Auth token TTL (seconds)
const AUTH_TOKEN_TTL_SECONDS = 60 * 60 * 8; // 8 hours

/*************** DEV USERS (RUN setupUsersOnce() ONE TIME) ***************/
const DEV_USERS = [
  { email: "admin@ocampos.com",   pass: "Admin123",   role: "ADMIN",   dept: "" },
  { email: "manager@ocampos.com", pass: "Manager123", role: "MANAGER", dept: "" },
  { email: "mis@ocampos.com",     pass: "Mis123",     role: "STAFF",   dept: "MIS" },
  { email: "hr@ocampos.com",      pass: "Hr123",      role: "STAFF",   dept: "HR" },

  // ⚠️ IMPORTANT:
  // make sure this EXACTLY matches what's in DEPARTMENTS sheet (ex: "STOCK MANAGEMENT")
  // If your real dept is "STOCK MANAGEMENT", change this line to dept:"STOCK MANAGEMENT"
  { email: "stock@ocampos.com", pass: "Sm123", role: "STAFF", dept: "STOCK" },

  { email: "mkt@ocampos.com",     pass: "Mkt123",     role: "STAFF",   dept: "MARKETING/CREATIVES" },
];

/**
 * Department → Code Prefix mapping (for item codes)
 */
const DEPT_PREFIX_MAP = {
  "HR": "HR",
  "MIS": "MIS",
  "ADMIN": "ADMIN",
  "AUDIT": "AUDIT",
  "ACCOUNTING": "ACC",
  "BILLING AND COLLECTION": "BILL",
  "BILLING & COLLECTION": "BILL",
  "STOCK CONTROLL": "STOCK",
  "MARKETING/CREATIVES": "MKT",
  "ONLINE": "ONL"
};

/************************************************************
 * WEB APP
 ************************************************************/
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile("UI")
    .setTitle("Ocampo's Warehouse Catalog");
}

/************************************************************
 * HELPERS (Spreadsheet)
 ************************************************************/
function _getSS() { return SpreadsheetApp.openById(SPREADSHEET_ID); }
function _statusFromQty(qty) { return Number(qty) <= LOW_STOCK_THRESHOLD ? "LOW" : "OK"; }

function _ensureAllSheets_(){
  _ensureUsersSheet_();
  _ensureTxnSheet_();
  // ITEMS_MASTER / DEPARTMENTS assumed existing (you already have them)
}

function getDeptPrefix(department) {
  const dept = String(department || "").trim();
  if (!dept) return "ITM";
  return DEPT_PREFIX_MAP[dept] || dept.replace(/[^A-Z0-9]/gi, "").toUpperCase().slice(0, 5) || "ITM";
}

function generateNextItemCodeForDept(department) {
  const ss = _getSS();
  const sh = ss.getSheetByName(SHEET_ITEMS);
  if (!sh) throw new Error("Missing sheet: ITEMS_MASTER");

  const prefix = getDeptPrefix(department);
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return `${prefix}-${String(1).padStart(CODE_PAD, "0")}`;

  const codes = sh.getRange(2, 1, lastRow - 1, 1).getValues().flat();
  let maxNum = 0;

  const re = new RegExp("^" + prefix.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") + "[-_]?0*([0-9]+)$", "i");
  codes.forEach(c => {
    const s = String(c || "").trim();
    const m = s.match(re);
    if (m && m[1]) maxNum = Math.max(maxNum, Number(m[1]));
  });

  return `${prefix}-${String(maxNum + 1).padStart(CODE_PAD, "0")}`;
}

function getItemByCode(code) {
  const ss = _getSS();
  const sh = ss.getSheetByName(SHEET_ITEMS);
  if (!sh) throw new Error("Missing sheet: ITEMS_MASTER");

  const target = String(code || "").trim();
  if (!target) throw new Error("Missing item code");

  const lastRow = sh.getLastRow();
  if (lastRow < 2) return null;

  const codes = sh.getRange(2, 1, lastRow - 1, 1).getValues().flat().map(v => String(v).trim());
  const idx = codes.indexOf(target);
  if (idx === -1) return null;

  const rowNumber = idx + 2;
  const rowValues = sh.getRange(rowNumber, 1, 1, 8).getValues()[0]; // A..H
  return { rowNumber, values: rowValues };
}

/************************************************************
 * AUTH (PasswordHash + Salt)
 ************************************************************/
function _sha256_(text) {
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8);
  return raw.map(b => ('0' + (b & 0xFF).toString(16)).slice(-2)).join('');
}
function _randHex_(len) {
  const bytes = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  return bytes.slice(0, len);
}

function _ensureUsersSheet_() {
  const ss = _getSS();
  let sh = ss.getSheetByName(SHEET_USERS);

  if (!sh) {
    sh = ss.insertSheet(SHEET_USERS);
    sh.getRange(1,1,1,5).setValues([["Email","PasswordHash","Salt","Role","Department"]]);
    return sh;
  }

  const header = sh.getRange(1,1,1, Math.max(5, sh.getLastColumn())).getValues()[0]
    .map(x => String(x||"").trim().toLowerCase());

  const isCorrect =
    header[0]==="email" && header[1]==="passwordhash" && header[2]==="salt" && header[3]==="role" && header[4]==="department";
  if (isCorrect) return sh;

  // old format: Email | Role | Department  => migrate by inserting PasswordHash + Salt
  const looksOld = header[0]==="email" && header[1]==="role" && header[2]==="department";
  if (looksOld) {
    sh.insertColumnsAfter(1, 2); // add B,C
    sh.getRange(1,1,1,5).setValues([["Email","PasswordHash","Salt","Role","Department"]]);
    return sh;
  }

  sh.getRange(1,1,1,5).setValues([["Email","PasswordHash","Salt","Role","Department"]]);
  return sh;
}

function _getUserSheet_(){ return _ensureUsersSheet_(); }

function _findUserByEmail_(email) {
  const sh = _getUserSheet_();
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return null;

  const rows = sh.getRange(2, 1, lastRow - 1, 5).getValues();
  const target = String(email || "").trim().toLowerCase();

  for (let i=0;i<rows.length;i++){
    const r = rows[i];
    const e = String(r[0] || "").trim().toLowerCase();
    if (e === target) {
      return {
        rowNumber: i + 2,
        email: e,
        hash: String(r[1] || ""),
        salt: String(r[2] || ""),
        role: String(r[3] || "STAFF"),
        department: String(r[4] || "")
      };
    }
  }
  return null;
}

function createUser(email, password, role, department) {
  const sh = _getUserSheet_();
  const e = String(email || "").trim().toLowerCase();
  const p = String(password || "").trim();
  if (!e || !p) throw new Error("Email and password required");
  if (_findUserByEmail_(e)) throw new Error("Email already exists: " + e);

  const salt = _randHex_(16);
  const hash = _sha256_(salt + ":" + p);
  sh.appendRow([e, hash, salt, role || "STAFF", department || ""]);
  return { success: true, email: e };
}

/**
 * ✅ RUN ONCE (seed initial users)
 */
function setupUsersOnce() {
  _ensureUsersSheet_();
  DEV_USERS.forEach(u => {
    const email = String(u.email || "").trim().toLowerCase();
    const pass  = String(u.pass || "").trim();
    if (!email || !pass) return;
    if (_findUserByEmail_(email)) return;
    createUser(email, pass, u.role || "STAFF", u.dept || "");
  });
  return { success: true, note: "USERS initialized. Try login now." };
}

function resetUserPassword(email, newPassword) {
  const sh = _getUserSheet_();
  const e = String(email || "").trim().toLowerCase();
  const user = _findUserByEmail_(e);
  if (!user) throw new Error("User not found: " + e);

  const salt = _randHex_(16);
  const hash = _sha256_(salt + ":" + String(newPassword || "").trim());
  sh.getRange(user.rowNumber, 2).setValue(hash);
  sh.getRange(user.rowNumber, 3).setValue(salt);
  return { success: true, email: e };
}

function login(email, password) {
  const e = String(email || "").trim().toLowerCase();
  const p = String(password || "").trim();
  if (!e || !p) throw new Error("Email and password required");

  const user = _findUserByEmail_(e);
  if (!user) throw new Error("Invalid email or password");

  if (!user.hash || !user.salt) throw new Error("Account is not initialized. Ask admin to run setupUsersOnce().");

  const calc = _sha256_(user.salt + ":" + p);
  if (calc !== user.hash) throw new Error("Invalid email or password");

  const token = _randHex_(48);
  const payload = { email: user.email, role: user.role || "STAFF", department: user.department || "", issuedAt: Date.now() };

  CacheService.getUserCache().put("AUTH_" + token, JSON.stringify(payload), AUTH_TOKEN_TTL_SECONDS);
  return { success: true, token, profile: payload };
}

function getSession(token) {
  const t = String(token || "").trim();
  if (!t) return null;
  const raw = CacheService.getUserCache().get("AUTH_" + t);
  if (!raw) return null;
  try { return JSON.parse(raw); } catch(e){ return null; }
}

function logout(token) {
  const t = String(token || "").trim();
  if (t) CacheService.getUserCache().remove("AUTH_" + t);
  return { success: true };
}

function _requireAuth_(token) {
  const session = getSession(token);
  if (!session) throw new Error("Unauthorized. Please login.");
  return session;
}

/************************************************************
 * DEPARTMENTS
 ************************************************************/
function getDepartments(token) {
  const session = _requireAuth_(token);

  // STAFF restricted dept -> only one
  if (session.department) return [session.department];

  const ss = _getSS();
  const sh = ss.getSheetByName(SHEET_DEPTS);
  if (!sh) throw new Error("Missing sheet: DEPARTMENTS");
  return sh.getRange("A2:A").getValues().flat().filter(v => String(v||"").trim());
}

function getDepartmentsForAll(){
  const ss = _getSS();
  const sh = ss.getSheetByName(SHEET_DEPTS);
  if (!sh) throw new Error("Missing sheet: DEPARTMENTS");
  return sh.getRange("A2:A").getValues().flat().filter(v => String(v||"").trim());
}

/************************************************************
 * INVENTORY APIs (protected)
 ************************************************************/
function getDepartmentItems(token, department) {
  const session = _requireAuth_(token);
  const dept = String(department || "").trim();
  if (!dept) throw new Error("Missing department");

  if (session.department && dept !== session.department) {
    throw new Error("Access denied. Your department is: " + session.department);
  }

  const ss = _getSS();
  const sh = ss.getSheetByName(SHEET_ITEMS);
  if (!sh) throw new Error("Missing sheet: ITEMS_MASTER");

  const rows = sh.getDataRange().getValues();

  return rows.slice(1)
    .filter(r => String(r[3]).trim() === dept)
    .map(r => ({
      code: String(r[0] || ""),
      name: String(r[1] || ""),
      category: String(r[2] || ""),
      department: String(r[3] || ""),
      stock: Number(r[4] || 0),
      image: String(r[7] || "")
    }));
}

function addItem(token, data) {
  const session = _requireAuth_(token);

  const ss = _getSS();
  const sh = ss.getSheetByName(SHEET_ITEMS);
  if (!sh) throw new Error("Missing sheet: ITEMS_MASTER");

  const name = String(data.name || "").trim();
  const category = String(data.category || "").trim();
  const department = String(data.department || "").trim();
  const image = String(data.image || "").trim();
  const stock = Number(data.stock || 0);

  if (!name || !department) throw new Error("Required: Item Name, Department");
  if (session.department && department !== session.department) throw new Error("Access denied. Your department is: " + session.department);

  const code = generateNextItemCodeForDept(department);
  const unit = "";
  const status = _statusFromQty(stock);

  sh.appendRow([code, name, category, department, stock, unit, status, image]);
  return { success: true, code };
}

function updateItem(token, data) {
  const session = _requireAuth_(token);

  const ss = _getSS();
  const sh = ss.getSheetByName(SHEET_ITEMS);
  if (!sh) throw new Error("Missing sheet: ITEMS_MASTER");

  const originalCode = String(data.originalCode || "").trim();
  const name = String(data.name || "").trim();
  const category = String(data.category || "").trim();
  const image = String(data.image || "").trim();
  const stock = Number(data.stock || 0);
  const viewDept = String(data.department || "").trim();

  if (!originalCode) throw new Error("Missing originalCode");
  if (!name) throw new Error("Required: Item Name");

  const found = getItemByCode(originalCode);
  if (!found) throw new Error("Item not found: " + originalCode);

  const rowNumber = found.rowNumber;
  const row = found.values;
  const realDept = String(row[3] || "").trim();

  if (session.department && realDept && realDept !== session.department) {
    throw new Error("Access denied. Your department is: " + session.department);
  }

  if (STRICT_DEPT_MATCH_ON_EDIT && viewDept && realDept && viewDept !== realDept) {
    throw new Error("Department mismatch. This item belongs to: " + realDept + " (You are viewing: " + viewDept + ")");
  }

  const departmentToSave = realDept || viewDept || "";
  const unit = "";
  const status = _statusFromQty(stock);

  sh.getRange(rowNumber, 1, 1, 8).setValues([[
    originalCode, name, category, departmentToSave, stock, unit, status, image
  ]]);

  return { success: true };
}

function deleteItem(token, code) {
  const session = _requireAuth_(token);

  const ss = _getSS();
  const sh = ss.getSheetByName(SHEET_ITEMS);
  if (!sh) throw new Error("Missing sheet: ITEMS_MASTER");

  const target = String(code || "").trim();
  if (!target) throw new Error("Missing code for delete");

  const found = getItemByCode(target);
  if (!found) throw new Error("Item not found: " + target);

  const realDept = String(found.values[3] || "").trim();
  if (session.department && realDept && realDept !== session.department) {
    throw new Error("Access denied. Your department is: " + session.department);
  }

  sh.deleteRow(found.rowNumber);
  return { success: true };
}

/************************************************************
 * TXN_LOG (Requests / Approvals / History)
 ************************************************************/

/**
 * ✅ TXN_LOG schema (Row 1 headers):
 * A RequestID
 * B RequesterEmail
 * C RequesterDept
 * D SourceDept
 * E ItemCode
 * F ItemName
 * G Qty
 * H Reason
 * I NeededDate   (yyyy-mm-dd)
 * J CreatedAtISO (auto now)
 * K Status       (PENDING / APPROVED / REJECTED)
 * L DecisionAtISO
 * M DecisionBy
 * N DecisionNote
 */
function _ensureTxnSheet_(){
  const ss = _getSS();
  let sh = ss.getSheetByName(SHEET_TXN);
  if (!sh){
    sh = ss.insertSheet(SHEET_TXN);
  }
  const wanted = ["RequestID","RequesterEmail","RequesterDept","SourceDept","ItemCode","ItemName","Qty","Reason","NeededDate","CreatedAtISO","Status","DecisionAtISO","DecisionBy","DecisionNote"];
  const current = sh.getRange(1,1,1,Math.max(1, sh.getLastColumn())).getValues()[0].map(v=>String(v||"").trim());
  const looksOk = wanted.every((h,i)=> (current[i]||"")===h);
  if (!looksOk){
    sh.clear();
    sh.getRange(1,1,1,wanted.length).setValues([wanted]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function _newRequestId_(){
  // Example: R-20260219-123045-AB12
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth()+1).padStart(2,'0');
  const d = String(now.getDate()).padStart(2,'0');
  const hh = String(now.getHours()).padStart(2,'0');
  const mm = String(now.getMinutes()).padStart(2,'0');
  const ss = String(now.getSeconds()).padStart(2,'0');
  const rand = _randHex_(4).toUpperCase();
  return `R-${y}${m}${d}-${hh}${mm}${ss}-${rand}`;
}

/**
 * ✅ For Request Items tab:
 * Get ALL depts the user can request FROM (source departments)
 */
function getRequestSourceDepartments(token){
  _requireAuth_(token);
  return getDepartmentsForAll();
}

/**
 * ✅ Dropdown items for a chosen source dept
 */
function getItemsForDeptDropdown(token, sourceDept){
  _requireAuth_(token);

  const dept = String(sourceDept||"").trim();
  if (!dept) throw new Error("Missing source department");

  const items = getDepartmentItemsAsAdmin(dept); // read-only list for dropdown
  return items.map(it => ({
    code: it.code,
    name: it.name,
    stock: it.stock
  }));
}

function getDepartmentItemsAsAdmin(dept){
  const ss = _getSS();
  const sh = ss.getSheetByName(SHEET_ITEMS);
  if (!sh) throw new Error("Missing sheet: ITEMS_MASTER");

  const rows = sh.getDataRange().getValues();
  return rows.slice(1)
    .filter(r => String(r[3]).trim() === dept)
    .map(r => ({
      code: String(r[0] || ""),
      name: String(r[1] || ""),
      category: String(r[2] || ""),
      department: String(r[3] || ""),
      stock: Number(r[4] || 0)
    }));
}

/**
 * ✅ Submit request
 * - CreatedAtISO is AUTO NOW
 * - NeededDate is from UI date picker
 */
function submitRequest(token, payload){
  const session = _requireAuth_(token);
  _ensureTxnSheet_();

  const requesterEmail = String(session.email||"").trim().toLowerCase();
  const requesterDept  = String(session.department||"").trim(); // blank for admin/manager

  const sourceDept = String(payload.sourceDept||"").trim();
  const itemCode   = String(payload.itemCode||"").trim();
  const qty        = Number(payload.qty||0);
  const reason     = String(payload.reason||"").trim();
  const neededDate = String(payload.neededDate||"").trim(); // yyyy-mm-dd

  if (!sourceDept) throw new Error("Select Source Department");
  if (!itemCode) throw new Error("Select Item");
  if (!qty || qty <= 0) throw new Error("Qty must be greater than 0");

  // lookup item name + stock
  const found = getItemByCode(itemCode);
  if (!found) throw new Error("Item not found: " + itemCode);

  const itemRow = found.values;
  const realDept = String(itemRow[3]||"").trim();
  const itemName = String(itemRow[1]||"").trim();
  const stock    = Number(itemRow[4]||0);

  if (realDept !== sourceDept){
    throw new Error("Item does not belong to selected Source Department.");
  }
  if (qty > stock){
    throw new Error("Not enough stock. Available: " + stock);
  }

  const requestId = _newRequestId_();
  const createdAtISO = new Date().toISOString();

  const sh = _getSS().getSheetByName(SHEET_TXN);
  sh.appendRow([
    requestId,
    requesterEmail,
    requesterDept || "(ADMIN/MANAGER)",
    sourceDept,
    itemCode,
    itemName,
    qty,
    reason,
    neededDate || "",
    createdAtISO,
    "PENDING",
    "",
    "",
    ""
  ]);

  return { success:true, requestId };
}

/**
 * ✅ "My Requests" table (requester side)
 */
function getMyRequests(token){
  const session = _requireAuth_(token);
  _ensureTxnSheet_();

  const myEmail = String(session.email||"").trim().toLowerCase();
  const sh = _getSS().getSheetByName(SHEET_TXN);
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];

  const data = sh.getRange(2,1,lastRow-1,14).getValues();
  const rows = data
    .filter(r => String(r[1]||"").trim().toLowerCase() === myEmail)
    .map(r => ({
      requestId: String(r[0]||""),
      requesterDept: String(r[2]||""),
      sourceDept: String(r[3]||""),
      item: String(r[5]||""),
      itemCode: String(r[4]||""),
      qty: Number(r[6]||0),
      status: String(r[10]||""),
      created: String(r[9]||""),
      neededDate: String(r[8]||"")
    }))
    .sort((a,b)=> (a.created < b.created ? 1 : -1));

  return rows;
}

/**
 * ✅ Approvals queue
 */
function getPendingApprovals(token){
  const session = _requireAuth_(token);
  _ensureTxnSheet_();

  const sh = _getSS().getSheetByName(SHEET_TXN);
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];

  const data = sh.getRange(2,1,lastRow-1,14).getValues();

  const isAdminLike = (String(session.role||"").toUpperCase() !== "STAFF");
  const myDept = String(session.department||"").trim();

  return data
    .filter(r => String(r[10]||"") === "PENDING")
    .filter(r => isAdminLike ? true : (String(r[3]||"").trim() === myDept))
    .map(r => ({
      requestId: String(r[0]||""),
      requesterEmail: String(r[1]||""),
      requesterDept: String(r[2]||""),
      sourceDept: String(r[3]||""),
      itemCode: String(r[4]||""),
      itemName: String(r[5]||""),
      qty: Number(r[6]||0),
      reason: String(r[7]||""),
      neededDate: String(r[8]||""),
      createdAt: String(r[9]||"")
    }))
    .sort((a,b)=> (a.createdAt < b.createdAt ? 1 : -1));
}

/**
 * ✅ Approve/Reject request
 */
function decideRequest(token, decisionPayload){
  const session = _requireAuth_(token);
  _ensureTxnSheet_();

  const requestId = String(decisionPayload.requestId||"").trim();
  const decision  = String(decisionPayload.decision||"").trim().toUpperCase(); // APPROVE / REJECT
  const note      = String(decisionPayload.note||"").trim();

  if (!requestId) throw new Error("Missing requestId");
  if (!["APPROVE","REJECT"].includes(decision)) throw new Error("Invalid decision");

  const sh = _getSS().getSheetByName(SHEET_TXN);
  const lastRow = sh.getLastRow();
  if (lastRow < 2) throw new Error("No requests yet.");

  const ids = sh.getRange(2,1,lastRow-1,1).getValues().flat().map(v=>String(v||"").trim());
  const idx = ids.indexOf(requestId);
  if (idx === -1) throw new Error("Request not found: " + requestId);
  const rowNumber = idx + 2;

  const row = sh.getRange(rowNumber,1,1,14).getValues()[0];
  const status = String(row[10]||"");
  const sourceDept = String(row[3]||"").trim();

  if (status !== "PENDING") throw new Error("Request is already " + status);

  // Permission check
  const isAdminLike = (String(session.role||"").toUpperCase() !== "STAFF");
  const myDept = String(session.department||"").trim();
  if (!isAdminLike && sourceDept !== myDept){
    throw new Error("Access denied. This request belongs to: " + sourceDept);
  }

  // If APPROVE, deduct stock
  if (decision === "APPROVE"){
    const itemCode = String(row[4]||"").trim();
    const qty = Number(row[6]||0);

    const found = getItemByCode(itemCode);
    if (!found) throw new Error("Item not found: " + itemCode);

    const itemValues = found.values;
    const itemDept = String(itemValues[3]||"").trim();
    const stock = Number(itemValues[4]||0);

    if (itemDept !== sourceDept){
      throw new Error("Item dept mismatch. Cannot approve.");
    }
    if (qty > stock){
      throw new Error("Not enough stock to approve. Available: " + stock);
    }

    const newStock = stock - qty;
    const newStatus = _statusFromQty(newStock);

    const ss = _getSS();
    const itemsSh = ss.getSheetByName(SHEET_ITEMS);
    itemsSh.getRange(found.rowNumber, 5).setValue(newStock);  // E Stock
    itemsSh.getRange(found.rowNumber, 7).setValue(newStatus); // G Status
  }

  // Update TXN_LOG decision columns
  const decisionAt = new Date().toISOString();
  const decisionBy = String(session.email||"").trim().toLowerCase();
  const newStatus = (decision === "APPROVE") ? "APPROVED" : "REJECTED";

  sh.getRange(rowNumber, 11).setValue(newStatus);
  sh.getRange(rowNumber, 12).setValue(decisionAt);
  sh.getRange(rowNumber, 13).setValue(decisionBy);
  sh.getRange(rowNumber, 14).setValue(note);

  return { success:true, requestId, status:newStatus };
}

/**
 * ✅ History (SECURE)
 * STAFF: only rows where requesterDept == myDept OR sourceDept == myDept  ✅ (no leakage)
 * ADMIN/MANAGER: all rows
 *
 * IMPORTANT: If STAFF has blank department => return [] to prevent leakage
 */
function getHistory(token){
  const session = _requireAuth_(token);
  _ensureTxnSheet_();

  const sh = _getSS().getSheetByName(SHEET_TXN);
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];

  const data = sh.getRange(2,1,lastRow-1,14).getValues();

  const role = String(session.role || "").trim().toUpperCase();
  const myDept = String(session.department || "").trim().toUpperCase();

  const rows = data
    .filter(r => {

      if (role !== "STAFF"){
        return true; // ADMIN / MANAGER
      }

      const requesterDept = String(r[2] || "").trim().toUpperCase();
      const sourceDept    = String(r[3] || "").trim().toUpperCase();

      // ✅ BOTH SIDES CAN SEE
      return requesterDept === myDept || sourceDept === myDept;
    })
    .map(r => ({
      requestId: r[0],
      requesterEmail: r[1],
      requesterDept: r[2],
      sourceDept: r[3],
      itemCode: r[4],
      itemName: r[5],
      qty: r[6],
      status: r[10],
      createdAt: r[9],
      decisionAt: r[11],
      decisionBy: r[12],
      note: r[13]
    }))
    .sort((a,b)=> (a.createdAt < b.createdAt ? 1 : -1));

  return rows;
}
/************************************************************
 * ✅ PDF EXPORT (Inventory + History)
 * - SAFE method: return base64 to browser, browser downloads.
 ************************************************************/
function getPdfExport(token, type, dept) {
  const session = _requireAuth_(token);

  type = String(type || "").trim().toLowerCase();
  dept = String(dept || "").trim();

  // STAFF can only export their own dept
  if (session.department && dept && dept !== session.department) {
    throw new Error("Access denied. Your department is: " + session.department);
  }

  const effectiveDept = dept || session.department || "";
  if (!effectiveDept) throw new Error("Missing department");

  let blob;
  if (type === "inventory") {
    blob = exportInventoryPdf(token, effectiveDept);
  } else if (type === "history") {
    blob = exportHistoryPdfFromTxn(token, effectiveDept);
  } else {
    throw new Error("Invalid export type. Use inventory or history.");
  }

  return {
    fileName: blob.getName(),
    mimeType: "application/pdf",
    base64: Utilities.base64Encode(blob.getBytes())
  };
}

function exportInventoryPdf(token, dept) {
  const session = _requireAuth_(token);

  if (session.department && dept !== session.department) {
    throw new Error("Access denied. Your department is: " + session.department);
  }

  const items = getDepartmentItems(token, dept) || [];
  const now = new Date();

  const html = _pdfHtml_({
    title: "Inventory Report",
    subtitle: "Department: " + dept,
    generatedAt: now,
    headers: ["Item Code", "Item Name", "Category", "Stock"],
    rows: items.map(it => [
      it.code,
      it.name,
      it.category,
      String(it.stock)
    ])
  });

  const blob = HtmlService.createHtmlOutput(html).getAs("application/pdf");
  blob.setName(`Inventory_${dept}_${_fmtDateFile_(now)}.pdf`);
  return blob;
}

function exportHistoryPdfFromTxn(token, dept) {
  const session = _requireAuth_(token);

  if (session.department && dept !== session.department) {
    throw new Error("Access denied. Your department is: " + session.department);
  }

  _ensureTxnSheet_();
  const sh = _getSS().getSheetByName(SHEET_TXN);

  const lastRow = sh.getLastRow();
  const tz = Session.getScriptTimeZone() || "Asia/Manila";

  let rows = [];
  if (lastRow >= 2) {
    const values = sh.getRange(2, 1, lastRow - 1, 14).getValues();

    rows = values
      .filter(r => {
        const role = String(session.role || "").trim().toUpperCase();

        if (role !== "STAFF") {
          // admin/manager: keep original behavior
          return String(r[2] || "").trim() === dept || String(r[3] || "").trim() === dept;
        }

        // ✅ staff: ONLY involved (requesterDept OR sourceDept)
        const requesterDept = String(r[2] || "").trim();
        const sourceDept    = String(r[3] || "").trim();
        return requesterDept === dept || sourceDept === dept;
      })
      .map(r => {
        const createdISO = String(r[9] || "");
        const status     = String(r[10] || "");
        const itemName   = String(r[5] || "");
        const itemCode   = String(r[4] || "");
        const qty        = Number(r[6] || 0);
        const fromDept   = String(r[2] || "");
        const sourceDept = String(r[3] || "");
        const requester  = String(r[1] || "");

        let when = createdISO;
        const d = new Date(createdISO);
        if (!isNaN(d.getTime())) {
          when = Utilities.formatDate(d, tz, "M-d-yy / h:mm a");
        }

        return [
          when,
          status,
          `${itemName} (${itemCode})`,
          String(qty),
          fromDept,
          sourceDept,
          requester
        ];
      })
      .sort((a,b)=> (a[0] < b[0] ? 1 : -1));
  }

  const now = new Date();
  const html = _pdfHtml_({
    title: "History Report",
    subtitle: "Department: " + dept,
    generatedAt: now,
    headers: ["Date/Time", "Status", "Item", "Qty", "From Dept", "Source Dept", "Requester"],
    rows
  });

  const blob = HtmlService.createHtmlOutput(html).getAs("application/pdf");
  blob.setName(`History_${dept}_${_fmtDateFile_(now)}.pdf`);
  return blob;
}

/**
 * ✅ Shared PDF HTML
 */
function _pdfHtml_({ title, subtitle, generatedAt, headers, rows }) {
  const tz = Session.getScriptTimeZone() || "Asia/Manila";
  const gen = Utilities.formatDate(generatedAt, tz, "M-d-yy / h:mm a");

  const th = (headers || []).map(h => `<th>${_escPdf_(h)}</th>`).join("");
  const tr = (rows || []).map(cols => {
    const tds = (cols || []).map(c => `<td>${_escPdf_(c)}</td>`).join("");
    return `<tr>${tds}</tr>`;
  }).join("");

  return `
  <html>
    <head>
      <meta charset="utf-8" />
      <style>
        body{ font-family: Arial, sans-serif; color:#0b1633; margin:24px; }
        .brand{ font-size:14px; color:#244a95; font-weight:900; margin-bottom:10px; }
        h1{ margin:0; font-size:20px; }
        .sub{ margin:6px 0 14px 0; color:#4a5a86; font-size:12px; }
        .meta{ font-size:11px; color:#6b7aa6; margin-bottom:14px; }
        table{ width:100%; border-collapse: collapse; }
        th{ text-align:left; font-size:11px; background:#f0f4ff; color:#223b77; padding:8px; }
        td{ font-size:11px; padding:8px; border-bottom:1px solid #e7eeff; }
        tr:nth-child(even) td{ background:#fbfcff; }
      </style>
    </head>
    <body>
      <div class="brand">OCAMPO'S WAREHOUSE CATALOG</div>
      <h1>${_escPdf_(title || "")}</h1>
      <div class="sub">${_escPdf_(subtitle || "")}</div>
      <div class="meta">Generated: ${_escPdf_(gen)}</div>

      <table>
        <thead><tr>${th}</tr></thead>
        <tbody>${tr}</tbody>
      </table>
    </body>
  </html>`;
}

function _fmtDateFile_(d){
  const tz = Session.getScriptTimeZone() || "Asia/Manila";
  return Utilities.formatDate(d, tz, "yyyyMMdd_HHmm");
}
function _escPdf_(s){
  return String(s ?? "")
    .replace(/&/g,"&amp;")
    .replace(/</g,"&lt;")
    .replace(/>/g,"&gt;")
    .replace(/"/g,"&quot;")
    .replace(/'/g,"&#39;");
}

/************************************************************
 * DEBUG (optional)
 ************************************************************/
function debugLastRequests(limit) {
  limit = Number(limit || 20);
  const ss = _getSS();
  const sh = ss.getSheetByName(SHEET_TXN);
  if (!sh) return { ok:false, error:"TXN_LOG sheet not found" };

  const lastRow = sh.getLastRow();
  if (lastRow < 2) return { ok:true, rows:[] };

  const start = Math.max(2, lastRow - limit + 1);
  const num = lastRow - start + 1;
  const rows = sh.getRange(start, 1, num, sh.getLastColumn()).getValues();
  return { ok:true, lastRow, rows };
}

/************************************************************
 * OPTIONAL: QUICK CHECK HELPER (run once if needed)
 * - lets you confirm what role/dept the session has
 ************************************************************/
function whoAmI(token){
  const session = _requireAuth_(token);
  return session;
}

function fixStockUser(){
  const user = _findUserByEmail_("stock@ocampos.com");
  const sh = _getUserSheet_();
  sh.getRange(user.rowNumber,4).setValue("STAFF");
  sh.getRange(user.rowNumber,5).setValue("STOCK MANAGEMENT");
  return "Stock user fixed";
}
