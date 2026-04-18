require("dotenv").config();

const express = require("express");
const fs = require("fs");
const path = require("path");
const os = require("os");
const mongoose = require("mongoose");
const XLSX = require("xlsx");
const multer = require("multer");
const crypto = require("crypto");

const app = express();
const PORT = Number(process.env.PORT || 3050);
const MONGO_URI = process.env.MONGO_URI || "mongodb://127.0.0.1:27017/itstudy";
const BASE_URL_ITSTUDY = "https://api.itstudy.uz";
const BASE_URL_TASHABBUS = "https://api.5tashabbus.uz";

const TEMPLATE_PATH = path.join(__dirname, "template", "template.xlsx");
const FIRST_TIME_COURSE_ID = Number(process.env.FIRST_TIME_COURSE_ID || 2252);
const FIRST_TIME_QUIZ_ID = Number(process.env.FIRST_TIME_QUIZ_ID || 306);
const FIRST_TIME_MODULE_ID = Number(process.env.FIRST_TIME_MODULE_ID || 2653);
const FIRST_TIME_GPM_ID = Number(process.env.FIRST_TIME_GPM_ID || 1966);
const FIRST_TIME_CERTIFICATE_TYPE = Number(process.env.FIRST_TIME_CERTIFICATE_TYPE || 30);

const upload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 100 * 1024 * 1024 }
});

app.use(express.json({ limit: "50mb" }));
app.use(express.static(path.join(__dirname, "public")));
app.use(express.urlencoded({ extended: true, limit: "50mb" }));

function autoDetectConcurrency() {
  if (process.env.CONCURRENT_LIMIT) {
    return Number(process.env.CONCURRENT_LIMIT);
  }
  const freeMem = os.freemem();
  const totalMem = os.totalmem();
  const cpuCount = os.cpus().length;
  const usableMem = Math.floor(freeMem * 0.80);
  const MEM_PER_WORKER = 80 * 1024 * 1024;

  const byRam = Math.floor(usableMem / MEM_PER_WORKER);
  const byCpu = cpuCount * 4;
  const concurrency = Math.max(20, Math.min(byRam, byCpu, 100));

  console.log(`[concurrency] CPUs: ${cpuCount}, Free RAM: ${(freeMem / 1024 / 1024).toFixed(0)}MB / ${(totalMem / 1024 / 1024).toFixed(0)}MB`);
  console.log(`[concurrency] byRam=${byRam}, byCpu=${byCpu} → CONCURRENCY=${concurrency}`);
  return concurrency;
}

const CONCURRENT_LIMIT = autoDetectConcurrency();

function createPool(concurrency) {
  let running = 0;
  const queue = [];

  function next() {
    if (queue.length === 0 || running >= concurrency) return;
    running++;
    const { fn, resolve, reject } = queue.shift();
    fn()
      .then(resolve)
      .catch(reject)
      .finally(() => { running--; next(); });
  }

  return function run(fn) {
    return new Promise((resolve, reject) => {
      queue.push({ fn, resolve, reject });
      next();
    });
  };
}

// ─── MODELS ───────────────────────────────────────────────────────────────────

const addressSchema = new mongoose.Schema({
  spRegionId: Number,
  spDistrictId: Number,
  regionStr: { type: String, trim: true },
  districtStr: { type: String, trim: true },
  workInsitution: { type: String, trim: true },
  workPosition: { type: String, trim: true },
  neighborhoodStr: { type: String, trim: true },
}, { _id: false });

const identitySchema = new mongoose.Schema({
  docType: { type: String, enum: ["passport", "metric"], default: "passport" },
  pinfl: { type: String, trim: true },
  birthDate: { type: Date, required: true },
  documentType: { type: Number, required: true, enum: [1, 2] },
  documentSeries: { type: String, required: true, uppercase: true, trim: true },
  documentNumber: { type: String, required: true, trim: true },
}, { _id: false });

const userSchema = new mongoose.Schema({
  username: { type: String, required: true, unique: true, trim: true, lowercase: true },
  passwordHash: { type: String, required: true },
  fullName: { type: String, trim: true },
  identity: { type: identitySchema, required: true },
  registeredAt: { type: Date },
  lastLoginAt: { type: Date },
  lastExternalTokenExpiresAt: { type: Date },
  profile: {
    userId: String,
    staffId: String,
    fullName: String,
    roles: [String],
  },
  address: { type: addressSchema, default: null },
  isDone: { type: Boolean, default: false, index: true },
  bulkMeta: {
    source: { type: String, trim: true },
    rowNumber: Number,
    lastBulkJobId: String,
  },
}, { timestamps: true });

const authSessionSchema = new mongoose.Schema({
  userId: { type: mongoose.Schema.Types.ObjectId, ref: "User", required: true, index: true },
  status: { type: String, enum: ["active", "revoked", "expired"], default: "active", index: true },
  internalAccessTokenHash: { type: String, required: true, unique: true },
  internalAccessExpiresAt: { type: Date, required: true, index: true },
  internalRefreshTokenHash: { type: String, required: true, unique: true },
  internalRefreshExpiresAt: { type: Date, required: true, index: true },
  refreshCounter: { type: Number, default: 0 },
  externalAccessToken: { type: String, default: "" },
  externalRefreshToken: { type: String, default: "" },
  externalAccessExpiresAt: { type: Date, required: true },
  externalClaims: { type: mongoose.Schema.Types.Mixed, default: null },
  lastUsedAt: { type: Date, default: Date.now },
}, { timestamps: true });

const stepSchema = new mongoose.Schema({
  label: { type: String, required: true, trim: true },
  status: { type: String, enum: ["pending", "running", "completed", "failed"], default: "pending" },
  message: { type: String, trim: true, default: "" },
  log: { type: String, trim: true, default: "" },
  at: { type: Date, default: Date.now },
}, { _id: false });

const automationJobSchema = new mongoose.Schema({
  type: { type: String, required: true, trim: true },
  status: { type: String, enum: ["queued", "running", "completed", "failed"], default: "queued", index: true },
  cleared: { type: Boolean, default: false, index: true },
  userId: { type: mongoose.Schema.Types.ObjectId, ref: "User", default: null, index: true },
  input: { type: mongoose.Schema.Types.Mixed, default: {} },
  summary: { type: String, trim: true, default: "" },
  steps: { type: [stepSchema], default: [] },
  result: { type: mongoose.Schema.Types.Mixed, default: null },
  error: { type: mongoose.Schema.Types.Mixed, default: null },
}, { timestamps: true });

const User = mongoose.model("User", userSchema);
const AuthSession = mongoose.model("AuthSession", authSessionSchema);
const AutomationJob = mongoose.model("AutomationJob", automationJobSchema);

// ─── HTTP SERVICE ─────────────────────────────────────────────────────────────

class HttpError extends Error {
  constructor(message, statusCode, details = null) {
    super(message);
    this.statusCode = statusCode;
    this.details = details;
  }
}

async function httpRequest(method, path, accessToken, body = null, options = {}) {
  const headers = {
    accept: "application/json",
    "accept-language": "uz-Latn-UZ",
    "content-type": "application/json",
    origin: "https://itstudy.uz",
    priority: "u=1, i",
    referer: "https://itstudy.uz/",
    "sec-ch-ua": "\"Chromium\";v=\"146\", \"Not-A.Brand\";v=\"24\", \"Google Chrome\";v=\"146\"",
    "sec-ch-ua-mobile": "?0",
    "sec-ch-ua-platform": "\"Linux\"",
    "sec-fetch-dest": "empty",
    "sec-fetch-mode": "cors",
    "sec-fetch-site": "same-site",
    "user-agent": "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/146.0.0.0 Safari/537.36",
  };

  if (accessToken) {
    headers.authorization = `Bearer ${accessToken}`;
  }

  const fetchOptions = { method, headers, credentials: options.credentials || "include" };

  if (body) {
    fetchOptions.body = JSON.stringify(body);
  }

  const response = await fetch(`${BASE_URL_ITSTUDY}${path}`, fetchOptions);

  if (response.status === 204) {
    return null;
  }

  const contentType = response.headers.get("content-type") || "";

  if (contentType.includes("application/octet-stream") || contentType.includes("application/pdf")) {
    return { _binary: true, status: response.status };
  }

  const text = await response.text();
  let data = null;

  try {
    data = text ? JSON.parse(text) : null;
  } catch {
    data = text;
  }

  if (!response.ok) {
    throw new HttpError(data?.message || `HTTP ${response.status}`, response.status, data);
  }

  return data;
}

// ─── ITSTUDY CLIENT ───────────────────────────────────────────────────────────

const itstudy = {
  async login({ username, password }) {
    const data = await httpRequest("POST", "/api/Account/Login", null, { username, password });
    if (!data) return { _notFound: true };
    if (!data?.token) return { _notFound: true };
    return data;
  },

  async checkUsernameExists(username) {
    return httpRequest("GET", `/api/Account/UserNameExists?username=${username}`, null);
  },

  async getPersonDataFromGcp({ birthDate, documentType, seria, number }) {
    return httpRequest("POST", "/api/Account/GetPersonDataFromGcp", null, {
      birthDate: birthDate instanceof Date ? birthDate.toISOString() : birthDate,
      documentType, seria, number,
    });
  },

  async registerWithPinfl({ pinfl, username, password }) {
    return httpRequest("POST", "/api/Account/RegisterUserFromGcp", null, { pinfl, username, password });
  },

  async getUserProfile(accessToken) {
    return httpRequest("GET", "/api/Account/UserProfile", accessToken);
  },

  async getRegions(accessToken) {
    return httpRequest("GET", "/api/SP/SpItemsList/Regions", accessToken);
  },

  async getDistricts(regionCode, accessToken) {
    return httpRequest("GET", `/api/SelectItem/GetSelectItemsByRoot/Districts/${regionCode}`, accessToken);
  },

  async updateAddress(address, accessToken) {
    return httpRequest("PUT", "/api/LMS/Staff/UpdateStaffAddress", accessToken, address, { credentials: "omit" });
  },

  async checkAddress(accessToken) {
    return httpRequest("GET", "/api/LMS/Staff/StaffCheckAddress", accessToken, null, { credentials: "omit" });
  },

  async getCourseById(courseId, accessToken) {
    return httpRequest("GET", `/api/LMS/Cours/GetCourseById?id=${courseId}`, accessToken);
  },

  async getCourseProgressInfo(courseId, accessToken) {
    return httpRequest("GET", `/api/LMS/CourseProgress/GetCourseProgressInfo?courseId=${courseId}`, accessToken);
  },

  async getCourseContentTree(courseId, accessToken) {
    return httpRequest("GET", `/api/LMS/CourseProgress/GetCourseContentTree?courseId=${courseId}`, accessToken);
  },

  async startCourse(courseId, accessToken) {
    return httpRequest("POST", `/api/LMS/CourseProgress/StartCourse?courseId=${courseId}`, accessToken);
  },

  async continueCourse(courseId, accessToken) {
    return httpRequest("POST", `/api/LMS/CourseProgress/ContinueCourse?courseId=${courseId}`, accessToken);
  },

  async getCourseProgressId(courseId, accessToken) {
    return httpRequest("GET", `/api/LMS/CourseProgress/GetCourseProgressId?courseId=${courseId}`, accessToken);
  },

  async startGeneralTask(courseId, moduleId, gpmId, accessToken) {
    return httpRequest("POST", `/api/LMS/CourseProgress/StartGeneralTask?courseId=${courseId}&moduleId=${moduleId}&gpmId=${gpmId}`, accessToken);
  },

  async getLessonById(lessonId, accessToken) {
    return httpRequest("GET", `/api/LMS/Lesson/GetLessonByIdContents?id=${lessonId}`, accessToken);
  },

  async getQuizMeta(quizId, accessToken) {
    return httpRequest("GET", `/api/LMS/QuizResult/GetQuizDataQuizResults?quizId=${quizId}`, accessToken);
  },

  async getQuizQuestions(quizId, accessToken) {
    return httpRequest("GET", `/api/LMS/QuizLevelQuestion/GetAllQuestionsByQuizId?quizId=${quizId}`, accessToken);
  },

  async submitQuiz(courseId, payload, accessToken) {
    return httpRequest("POST", `/api/LMS/QuizResult/CheckQuizAndSaveResult?courseId=${courseId}`, accessToken, payload);
  },

  async getAllNotifications(accessToken) {
    return httpRequest("GET", "/api/LMS/Notification/GetAllNotification", accessToken);
  },

  async getAllCourses(accessToken) {
    return httpRequest("GET", "/api/LMS/Cours/GetFilterAllCourses", accessToken);
  },

  async createOrGetCertificate(courseId, certificateType, accessToken) {
    return httpRequest("POST", `/api/LMS/Certificate/CreateOrGetCertificate?courseId=${courseId}&certificateType=${certificateType}`, accessToken);
  },
};

// ─── TASHABBUS CLIENT ─────────────────────────────────────────────────────────

const tashabbus = {
  async getAthleteInfo({ documentSeries, documentNumber, dateOfBirth, identityDocumentId = 2, lang = "uz_latn", initiativTypeId = 1 }) {
    const params = new URLSearchParams({
      DocumentSeries: documentSeries,
      DocumentNumber: documentNumber,
      DateOfBirth: dateOfBirth,
      identityDocumentId: String(identityDocumentId),
      lang,
      initiativTypeId: String(initiativTypeId),
    });

    const response = await fetch(`${BASE_URL_TASHABBUS}/Account/GetAthleteInfoForRegistration?${params.toString()}`, {
      method: "POST",
      headers: {
        accept: "application/json, text/plain, */*",
        "accept-language": "en,en-US;q=0.9,ru;q=0.8,uz;q=0.7",
        authorization: "Bearer null",
        "content-type": "application/x-www-form-urlencoded",
        priority: "u=1, i",
        "sec-ch-ua": "\"Chromium\";v=\"146\", \"Not-A.Brand\";v=\"24\", \"Google Chrome\";v=\"146\"",
        "sec-ch-ua-mobile": "?0",
        "sec-ch-ua-platform": "\"Linux\"",
        "sec-fetch-dest": "empty",
        "sec-fetch-mode": "cors",
        "sec-fetch-site": "same-site",
        "x-user-type-id": "1",
      },
      referrer: "https://5tashabbus.uz/",
      body: null,
      mode: "cors",
      credentials: "include"
    });

    const text = await response.text();
    let data = null;

    try {
      data = text ? JSON.parse(text) : null;
    } catch {
      data = text;
    }

    if (!response.ok) {
      throw new Error(data?.message || `HTTP ${response.status}`);
    }

    return data;
  },

  async getRegions() {
    const response = await fetch(`${BASE_URL_TASHABBUS}/SpRegion/GetSpRegionItems`, {
      method: "POST",
      headers: {
        accept: "application/json, text/plain, */*",
        "accept-language": "en,en-US;q=0.9,ru;q=0.8,uz;q=0.7",
        authorization: "Bearer null",
        "content-type": "application/x-www-form-urlencoded",
        "sec-fetch-dest": "empty",
        "sec-fetch-mode": "cors",
        "sec-fetch-site": "same-site",
        "x-user-type-id": "1",
      },
      referrer: "https://5tashabbus.uz/",
      credentials: "include"
    });

    const data = await response.json();
    return data?.items || data || [];
  },

  async getDistricts(regionId) {
    const params = new URLSearchParams({ id: String(regionId) });
    const response = await fetch(`${BASE_URL_TASHABBUS}/SpDistrict/GetSpDistrictItemsByRegionId?${params.toString()}`, {
      method: "POST",
      headers: {
        accept: "application/json, text/plain, */*",
        "accept-language": "en,en-US;q=0.9,ru;q=0.8,uz;q=0.7",
        authorization: "Bearer null",
        "content-type": "application/x-www-form-urlencoded",
        "sec-fetch-dest": "empty",
        "sec-fetch-mode": "cors",
        "sec-fetch-site": "same-site",
        "x-user-type-id": "1",
      },
      referrer: "https://5tashabbus.uz/",
      credentials: "include"
    });

    const data = await response.json();
    return data?.items || data || [];
  },

  async getMfy(districtId) {
    const params = new URLSearchParams({ id: String(districtId) });
    const response = await fetch(`${BASE_URL_TASHABBUS}/SpMfy/GetSpMfyItemsByDistrictId?${params.toString()}`, {
      method: "POST",
      headers: {
        accept: "application/json, text/plain, */*",
        "accept-language": "en,en-US;q=0.9,ru;q=0.8,uz;q=0.7",
        authorization: "Bearer null",
        "content-type": "application/x-www-form-urlencoded",
        "sec-fetch-dest": "empty",
        "sec-fetch-mode": "cors",
        "sec-fetch-site": "same-site",
        "x-user-type-id": "1",
      },
      referrer: "https://5tashabbus.uz/",
      credentials: "include"
    });

    const data = await response.json();
    return data?.items || data || [];
  },
};

// ─── HELPERS ─────────────────────────────────────────────────────────────────

function assert(condition, message) {
  if (!condition) throw new Error(message);
}

function hashValue(val) {
  return crypto.createHash("sha256").update(val).digest("hex");
}

function generateToken() {
  return crypto.randomBytes(32).toString("hex");
}

function sanitizeUser(u) {
  return {
    id: String(u._id),
    username: u.username,
    fullName: u.fullName,
    isDone: u.isDone,
    registeredAt: u.registeredAt,
  };
}

function sanitizeJob(j) {
  return {
    id: String(j._id),
    type: j.type,
    status: j.status,
    summary: j.summary,
    steps: j.steps?.map(s => ({ label: s.label, status: s.status, message: s.message, log: s.log, at: s.at })),
    result: j.result,
    done: j.result?.succeeded ?? 0,
    total: j.result?.total ?? j.input?.rowCount ?? 0,
    error: j.error,
    createdAt: j.createdAt,
    updatedAt: j.updatedAt,
    cleared: j.cleared,
  };
}

function generateUsername(fullName) {
  if (!fullName) return 'USER_' + String(Math.floor(Math.random() * 900) + 100);

  const cyrillicToLatin = {
    'А': 'A', 'Б': 'B', 'В': 'V', 'Г': 'G', 'Д': 'D', 'Е': 'E', 'Ё': 'YO', 'Ж': 'J', 'З': 'Z', 'И': 'I',
    'Й': 'Y', 'К': 'K', 'Л': 'L', 'М': 'M', 'Н': 'N', 'О': 'O', 'П': 'P', 'Р': 'R', 'С': 'S', 'Т': 'T',
    'У': 'U', 'Ф': 'F', 'Х': 'H', 'Ц': 'C', 'Ч': 'CH', 'Ш': 'SH', 'Щ': 'SH', 'Ъ': '', 'Ы': 'I', 'Ь': '',
    'Э': 'E', 'Ю': 'YU', 'Я': 'YA', 'Қ': 'Q', 'Ғ': 'G', 'Ҳ': 'H', 'Ҷ': 'J', 'Ў': 'O',
    'а': 'a', 'б': 'b', 'в': 'v', 'г': 'g', 'д': 'd', 'е': 'e', 'ё': 'yo', 'ж': 'j', 'з': 'z', 'и': 'i',
    'й': 'y', 'к': 'k', 'л': 'l', 'м': 'm', 'н': 'n', 'о': 'o', 'п': 'p', 'р': 'r', 'с': 's', 'т': 't',
    'у': 'u', 'ф': 'f', 'х': 'h', 'ц': 'c', 'ч': 'ch', 'ш': 'sh', 'щ': 'sh', 'ъ': '', 'ы': 'i', 'ь': '',
    'э': 'e', 'ю': 'yu', 'я': 'ya', 'қ': 'q', 'ғ': 'g', 'ҳ': 'h', 'ҷ': 'j', 'ў': 'o',
  };

  const toLatin = (str) => {
    return str.split('').map(c => cyrillicToLatin[c] || c).join('').replace(/[^a-zA-Z]/g, '');
  };

  const parts = fullName.trim().split(/\s+/);
  const lastName = toLatin(parts[0] || 'USER');
  const firstName = toLatin(parts[1] || 'NAME');

  return `${lastName}_${firstName}`;
}

function parseDateStr(str) {
  if (!str) return '';
  const m = String(str).match(/(\d{1,2})[\/\.](\d{1,2})[\/\.](\d{4})/);
  if (!m) return '';

  let p1 = parseInt(m[1]);
  let p2 = parseInt(m[2]);
  const year = m[3];

  let day, month;

  if (p1 > 12 && p2 <= 12) {
    day = p1;
    month = p2;
  } else if (p2 > 12 && p1 <= 12) {
    month = p1;
    day = p2;
  } else {
    day = p1;
    month = p2;
  }

  return year + '-' + month.toString().padStart(2, '0') + '-' + day.toString().padStart(2, '0');
}

// ─── JOB HELPERS ──────────────────────────────────────────────────────────────

async function createJob(type, input, summary) {
  const job = await AutomationJob.create({ type, input, summary, status: "running", steps: [] });
  if (!job) throw new Error("Failed to create job");
  return job;
}

async function pushJobStep(job, label, status, message, log) {
  if (!job || !job.steps) {
    console.error("[pushJobStep] Invalid job:", job);
    return;
  }
  const stepData = {
    label: String(label || 'unknown'),
    status: String(status || 'unknown'),
    message: String(message || ''),
    log: log ? String(log) : '',
    at: new Date()
  };
  job.steps.push(stepData);
  if (status === "running") job.status = "running";
  await job.save();
}

async function completeJob(job, result) {
  if (!job || !job.steps) {
    console.error("[completeJob] Invalid job:", job);
    return;
  }
  job.status = "completed";
  job.result = result;
  await job.save();
}

async function failJob(job, error) {
  if (!job || !job.steps) {
    console.error("[failJob] Invalid job:", job, "error:", error?.message);
    return;
  }
  job.status = "failed";
  job.error = { message: error?.message || String(error) };
  await job.save();
}

// ─── CORE LOGIC ───────────────────────────────────────────────────────────────

async function findOrCreateUser(username, password, identity) {
  let user = await User.findOne({ username });
  if (!user) {
    user = await User.create({
      username,
      passwordHash: hashValue(password),
      identity,
      registeredAt: null,
    });
  } else {
    user.passwordHash = hashValue(password);
    if (identity) user.identity = identity;
    await user.save();
  }
  return user;
}

async function loginAndSetup(user, password, job) {
  let loginData;

  try {
    loginData = await itstudy.login({ username: user.username, password });
  } catch (e) {
    console.log("[loginAndSetup] Login error:", e.message);
  }

  if (!loginData || loginData._notFound) {
    if (!user.identity) {
      throw new Error("identity required for auto-register");
    }

    console.log("[loginAndSetup] User not found (204), starting register...");

    const check = await itstudy.checkUsernameExists(user.username);
    console.log("[loginAndSetup] Username check result:", check);

    if (check?.result === true) {
      console.log("[loginAndSetup] Username exists (409), trying to login...");
      try {
        const loginData2 = await itstudy.login({ username: user.username, password });
        if (loginData2?.token) {
          console.log("[loginAndSetup] Login successful with existing user");
          return { token: loginData2.token, accessToken: loginData2.token };
        }
      } catch (loginErr) {
        console.log("[loginAndSetup] Login failed for existing user:", loginErr.message);
      }
      throw new Error("username exists but login failed");
    }

    console.log("[loginAndSetup] Getting PINFL from GCP...");
    const pinflData = await itstudy.getPersonDataFromGcp({
      birthDate: user.identity.birthDate,
      documentType: user.identity.documentType,
      seria: user.identity.documentSeries,
      number: user.identity.documentNumber,
    });

    const pinfl = pinflData?.result || pinflData;
    console.log("[loginAndSetup] PINFL result:", pinfl);

    if (!pinfl) {
      throw new Error("Failed to get PINFL from personal data");
    }

    await itstudy.registerWithPinfl({ pinfl, username: user.username, password });
    console.log("[loginAndSetup] Registered, now logging in...");

    loginData = await itstudy.login({ username: user.username, password });
  }

  if (!loginData || loginData._notFound || !loginData?.token) {
    throw new Error("Login failed - no token returned");
  }

  await pushJobStep(job, "login", "completed", "logged in");

  const token = generateToken();
  const refreshToken = generateToken();

  await AuthSession.deleteMany({ userId: user._id, status: "active" });

  await AuthSession.create({
    userId: user._id,
    status: "active",
    internalAccessTokenHash: hashValue(token),
    internalAccessExpiresAt: new Date(Date.now() + 15 * 60 * 1000),
    internalRefreshTokenHash: hashValue(refreshToken),
    internalRefreshExpiresAt: new Date(Date.now() + 30 * 24 * 60 * 60 * 1000),
    externalAccessToken: loginData.token,
    externalRefreshToken: loginData.refreshToken,
    externalAccessExpiresAt: new Date(loginData.expiration),
    externalClaims: {},
  });

  await pushJobStep(job, "session", "completed", "session created");
  return { token, refreshToken, accessToken: loginData.token };
}

async function runFirstTime(user, accessToken, job) {
  console.log("[runFirstTime] Starting for user:", user.username);

  let courseState = null;
  try {
    courseState = await itstudy.getCourseProgressInfo(FIRST_TIME_COURSE_ID, accessToken);
    console.log("[runFirstTime] Course state:", courseState);
    await pushJobStep(job, "check-state", "completed", `level: ${courseState?.courseProgressLevel || 0}`);
  } catch (e) {
    console.log("[runFirstTime] getCourseProgressInfo error:", e.message);
  }

  try {
    const courseRes = await itstudy.startCourse(FIRST_TIME_COURSE_ID, accessToken);
    console.log("[runFirstTime] startCourse result:", courseRes);
    await pushJobStep(job, "start-course", "completed", courseRes.item2 || "started");
  } catch (e) {
    console.log("[runFirstTime] startCourse error:", e.message);
    await pushJobStep(job, "start-course", "failed", e.message);
  }

  try {
    const taskRes = await itstudy.startGeneralTask(FIRST_TIME_COURSE_ID, FIRST_TIME_MODULE_ID, FIRST_TIME_GPM_ID, accessToken);
    console.log("[runFirstTime] startGeneralTask result:", taskRes);
    await pushJobStep(job, "start-quiz", "completed", taskRes.message || "started");
  } catch (e) {
    console.log("[runFirstTime] startGeneralTask error:", e.message);
    await pushJobStep(job, "start-quiz", "failed", e.message);
  }

  try {
    const [quizMeta, questions] = await Promise.all([
      itstudy.getQuizMeta(FIRST_TIME_QUIZ_ID, accessToken),
      itstudy.getQuizQuestions(FIRST_TIME_QUIZ_ID, accessToken),
    ]);
    console.log("[runFirstTime] Got", questions.length, "questions");
    await pushJobStep(job, "fetch-quiz", "completed", `${questions.length} questions`);

    const normalized = questions.flatMap(cat =>
      (cat.quizQuestionCategories || []).flatMap(cat2 =>
        (cat2.quizQuestions || []).map(q => ({
          id: q.id,
          text: q.quizQuestionText,
          isMultiple: q.isMultiple,
          answers: (q.quizQuestionAnswers || []).map(a => ({ id: a.id, text: a.answerText, isRight: a.isRight })),
        }))
      )
    );

    console.log("[runFirstTime] Normalized questions:", normalized.length);

    const CORRECT_ANSWERS = {
      "1658": 6205, "1661": 6215, "1650": 6172, "1651": 6178,
      "1664": 6227, "1660": 6213, "1667": 6240, "1657": 6199,
      "1654": 6189, "1666": 6237, "1656": 6195, "1648": 6164,
      "1662": 6221, "1655": 6191, "1663": 6223, "1659": 6208,
      "1649": 6168, "1652": 6181, "1665": 6233, "1653": 6185,
    };

    const payload = {
      quizId: FIRST_TIME_QUIZ_ID,
      usedTimeForQuizz: 3,
      quizQuestions: normalized.map(q => ({
        quizQuestionId: q.id,
        answers: q.answers.map(a => ({
          answerId: a.id,
          state: CORRECT_ANSWERS[String(q.id)] === a.id
        })),
      })),
    };

    console.log("[runFirstTime] Submitting quiz...");
    const result = await itstudy.submitQuiz(FIRST_TIME_COURSE_ID, payload, accessToken);
    console.log("[runFirstTime] submitQuiz result:", result);
    await pushJobStep(job, "submit-quiz", "completed", `score: ${result?.correctAnswerResult}%`);
  } catch (e) {
    console.log("[runFirstTime] Quiz error:", e.message);
    await pushJobStep(job, "fetch-quiz", "failed", e.message);
  }

  try {
    const certResult = await itstudy.createOrGetCertificate(FIRST_TIME_COURSE_ID, FIRST_TIME_CERTIFICATE_TYPE, accessToken);

    if (certResult && certResult._binary) {
      await pushJobStep(job, "certificate", "completed", "certificate PDF generated");
    } else {
      await pushJobStep(job, "certificate", "completed", "certificate ready");
    }
  } catch (certErr) {
    console.log("[runFirstTime] Certificate error:", certErr.message);
    await pushJobStep(job, "certificate", "failed", certErr.message);
  }

  try {
    const finalState = await itstudy.getCourseProgressInfo(FIRST_TIME_COURSE_ID, accessToken);
    console.log("[runFirstTime] Final course state:", finalState);
    await pushJobStep(job, "final-state", "completed", `level: ${finalState?.courseProgressLevel || 0}`);
  } catch (e) {
    console.log("[runFirstTime] Final state check error:", e.message);
  }

  user.isDone = true;
  await user.save();
  return true;
}

async function processRow(row, index) {
  console.log(`[processRow] Processing row ${index}:`, row.username);
  const job = await createJob("bulk-row", { rowNumber: index, username: row.username }, `Row ${index}: ${row.username}`);
  console.log(`[processRow] Job created:`, job?._id);

  if (!job) {
    return { success: false, rowNumber: index, username: row.username, error: "Failed to create job" };
  }

  try {
    const identity = {
      docType: (row.docType || "passport").toLowerCase(),
      birthDate: new Date(row.birthDate),
      documentSeries: (row.documentSeries || "").toUpperCase(),
      documentNumber: row.documentNumber,
      documentType: (row.docType || "passport").toLowerCase() === "metric" ? 2 : 1,
    };

    console.log(`[processRow] Creating user:`, row.username);
    const user = await findOrCreateUser(row.username, row.password, identity);
    job.userId = user._id;
    await job.save();

    console.log(`[processRow] Logging in user:`, row.username);
    const { token, accessToken } = await loginAndSetup(user, row.password, job);
    console.log(`[processRow] Running first time for:`, row.username);
    await runFirstTime(user, accessToken, job);

    await completeJob(job, { userId: String(user._id), token });
    return { success: true, rowNumber: index, username: row.username, userId: String(user._id) };
  } catch (e) {
    console.error(`[processRow] Error for ${row.username}:`, e.message);
    await failJob(job, e);
    return { success: false, rowNumber: index, username: row.username, error: e.message };
  }
}

async function runBulkImport(job, rows) {
  const results = { total: rows.length, succeeded: 0, failed: 0, rows: [] };
  const run = createPool(CONCURRENT_LIMIT);
  let processed = 0;
  let jobSaving = null;

  console.log(`[runBulkImport] Starting ${rows.length} rows with concurrency=${CONCURRENT_LIMIT}`);

  const tasks = rows.map((row, i) =>
    run(async () => {
      const r = await processRow(row, i);
      if (r.success) results.succeeded++;
      else results.failed++;
      results.rows.push(r);
      processed++;
      if (processed % 10 === 0 || processed === rows.length) {
        while (jobSaving) await jobSaving;
        jobSaving = (async () => {
          job.summary = `Processed ${processed}/${results.total}`;
          job.result = { ...results };
          if (job.steps?.length > 0) {
            job.steps[job.steps.length - 1].log = `${processed}/${results.total}`;
          }
          await job.save();
          console.log(`[runBulkImport] ${processed}/${results.total} done (ok=${results.succeeded} err=${results.failed})`);
        })();
      }
    })
  );

  await Promise.all(tasks);
  if (jobSaving) await jobSaving;

  job.status = "completed";
  job.summary = `Done: ${results.succeeded} success, ${results.failed} failed`;
  job.result = results;
  if (job.steps?.length > 0) {
    job.steps[job.steps.length - 1].log = `${results.total}/${results.total}`;
  }
  await job.save();
}

function loadTemplateRows() {
  const wb = XLSX.readFile(TEMPLATE_PATH);
  const sheet = wb.Sheets[wb.SheetNames[0]];
  return XLSX.utils.sheet_to_json(sheet);
}

async function runImportJob(job, rows) {
  try {
    await pushJobStep(job, "start", "running", `Processing ${rows.length} rows with concurrency=${CONCURRENT_LIMIT}`);

    let success = 0, failed = 0, skipped = 0;
    let processed = 0;
    const run = createPool(CONCURRENT_LIMIT);
    let progressSaving = null;

    const allUsers = await User.find({}).lean();
    const docMap = new Map();
    for (const u of allUsers) {
      if (u.identity?.documentNumber && u.identity?.documentSeries) {
        docMap.set(`${u.identity.documentSeries.toUpperCase()}_${u.identity.documentNumber}`, u);
      }
    }

    const rowDocMap = new Map();
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      if (r.documentNumber && r.documentSeries) {
        const key = `${r.documentSeries.toUpperCase()}_${r.documentNumber}`;
        if (!rowDocMap.has(key)) rowDocMap.set(key, []);
        rowDocMap.get(key).push(i);
      }
    }

    const tasks = rows.map((row, i) =>
      run(async () => {
        try {
          if (!row.username && row.fullName) {
            let baseUsername = generateUsername(row.fullName);
            let finalUsername = baseUsername;
            let counter = 1;
            while (counter <= 100) {
              const check = await itstudy.checkUsernameExists(finalUsername);
              if (check?.result === false) break;
              counter++;
              finalUsername = `${baseUsername}${counter}`;
            }
            row.username = finalUsername;
          }

          if (!row.password) row.password = "HAZILLASHMA";
          if (!row.docType) row.docType = "passport";

          if (row.documentNumber && row.documentSeries) {
            const key = `${(row.documentSeries || '').toUpperCase()}_${row.documentNumber}`;
            const existingUser = docMap.get(key);
            if (existingUser && existingUser.isDone) {
              console.log(`[import] SKIP ${row.username}: isDone=true`);
              skipped++;
              return;
            }
            const rowIndices = rowDocMap.get(key);
            if (rowIndices && rowIndices.length > 1 && rowIndices[0] !== i) {
              console.log(`[import] SKIP ${row.username}: duplicate in Excel`);
              skipped++;
              return;
            }
          }

          const docType = (row.docType || "passport").toLowerCase();
          const identity = {
            docType,
            documentType: docType === "metric" ? 2 : 1,
            birthDate: new Date(row.birthDate),
            documentSeries: (row.documentSeries || "").toUpperCase(),
            documentNumber: row.documentNumber,
          };

          const userJob = await createJob("import-row", { rowNumber: i + 1, username: row.username }, `Import ${row.username}`);
          const user = await findOrCreateUser(row.username, row.password, identity);
          userJob.userId = user._id;
          await userJob.save();

          const { token, accessToken } = await loginAndSetup(user, row.password, userJob);
          await runFirstTime(user, accessToken, userJob);

          await User.updateOne({ _id: user._id }, { isDone: true });
          await completeJob(userJob, { userId: String(user._id), token });
          success++;
        } catch (e) {
          failed++;
          console.log(`[import] ERROR row ${i + 1}:`, e.message);

          if (row.documentNumber && row.documentSeries) {
            const existingUser = await User.findOne({
              "identity.documentNumber": row.documentNumber,
              "identity.documentSeries": row.documentSeries.toUpperCase()
            });
            if (existingUser) {
              await User.updateOne({ _id: existingUser._id }, { isDone: true });
            }
          }
        }
        processed++;
        if (processed % 10 === 0 || processed === rows.length) {
          if (progressSaving) await progressSaving;
          progressSaving = (async () => {
            job.result = { succeeded: success, failed, skipped, total: rows.length };
            if (job.steps?.length > 0) {
              job.steps[job.steps.length - 1].log = `${processed}/${rows.length}`;
            }
            await job.save();
            console.log(`[import] ${processed}/${rows.length} done (ok=${success} err=${failed} skip=${skipped})`);
          })();
        }
      })
    );

    await Promise.all(tasks);
    if (progressSaving) await progressSaving;

    await pushJobStep(job, "complete", "completed", `Success: ${success}, Failed: ${failed}, Skipped: ${skipped}`);
    job.result = { succeeded: success, failed, skipped, total: rows.length };
    if (job.steps?.length > 0) {
      job.steps[job.steps.length - 1].log = `${rows.length}/${rows.length}`;
    }
    await job.save();
  } catch (e) {
    await failJob(job, e);
  }
}

async function runExportJob(job, unique, includeCleared) {
  try {
    await pushJobStep(job, "start", "running", "Fetching jobs from database");

    const filter = includeCleared ? {} : { cleared: { $ne: true } };
    const jobs = await AutomationJob.find(filter).sort({ createdAt: -1 }).lean();

    await pushJobStep(job, "jobs", "completed", `${jobs.length} jobs found`);

    const users = await User.find({}).lean();
    const userMap = {};
    for (const u of users) {
      userMap[String(u._id)] = u;
    }

    await pushJobStep(job, "users", "running", "Fetching user data and PINFL");

    let fetched = 0;
    for (const j of jobs) {
      const user = userMap[String(j.userId)];
      if (!user) continue;

      if (!user.identity?.pinfl || !user.fullName) {
        if (user.identity?.documentSeries && user.identity?.documentNumber && user.identity?.birthDate) {
          try {
            let dob;
            if (user.identity.birthDate instanceof Date) {
              const d = user.identity.birthDate;
              dob = `${String(d.getDate()).padStart(2, '0')}.${String(d.getMonth() + 1).padStart(2, '0')}.${d.getFullYear()}`;
            } else {
              const dateStr = String(user.identity.birthDate);
              const parts = dateStr.includes("T") ? dateStr.split("T")[0].split("-") : dateStr.split(/[\/\.]/);
              if (parts.length === 3) {
                dob = `${parts[2].padStart(2, '0')}.${parts[1].padStart(2, '0')}.${parts[0]}`;
              } else {
                dob = dateStr;
              }
            }

            const docTypeMap = { 1: 2, 2: 5 };
            const identityDocumentId = docTypeMap[user.identity?.documentType] || 2;

            const athleteData = await tashabbus.getAthleteInfo({
              documentSeries: user.identity.documentSeries,
              documentNumber: user.identity.documentNumber,
              dateOfBirth: dob,
              identityDocumentId: identityDocumentId,
            });

            if (athleteData?.result) {
              const updates = {};
              if (athleteData.result.pinfl && !user.identity?.pinfl) {
                updates["identity.pinfl"] = athleteData.result.pinfl;
              }
              if (athleteData.result.fullname && !user.fullName) {
                updates.fullName = athleteData.result.fullname;
              }
              if (Object.keys(updates).length > 0) {
                await User.updateOne({ _id: user._id }, updates);
              }
            }
            fetched++;
          } catch (e) {
            console.log(`[export-job] Failed to get PINFL for ${user.username}:`, e.message);
          }
        }
      }
    }

    await pushJobStep(job, "pinfl", "completed", `${fetched} PINFL fetched`);

    const data = jobs.map((j, idx) => {
      const user = userMap[String(j.userId)];
      const pinfl = user?.identity?.pinfl || "";
      const fullName = user?.fullName || "";

      const steps = j.steps || [];
      const getStepStatus = (label) => {
        const step = steps.find(s => s.label === label);
        return step?.status || "";
      };
      const getStepMessage = (label) => {
        const step = steps.find(s => s.label === label);
        return step?.message || "";
      };

      return {
        "#": idx + 1,
        "Job ID": String(j._id),
        "Full Name": fullName,
        "Username": user?.username || j.input?.username || "",
        "JSHSHIR (PINFL)": pinfl,
        "Status": j.status,
        "Type": j.type,
        "Cleared": j.cleared ? "Ha" : "Yo'q",
        "Created": j.createdAt ? new Date(j.createdAt).toLocaleString("uz-UZ") : "",
        "Login": getStepStatus("login"),
        "Session": getStepStatus("session"),
        "Course": getStepMessage("start-course") || getStepStatus("start-course"),
        "Quiz Score": getStepMessage("submit-quiz")?.replace("score: ", "") || "",
        "Certificate": getStepStatus("certificate"),
        "Final State": getStepMessage("final-state") || getStepStatus("final-state"),
        "Error": j.error?.message || "",
      };
    });

    if (unique) {
      const pinflGroups = {};
      for (const row of data) {
        const pinfl = row["JSHSHIR (PINFL)"] || "NO_PINFL";
        if (!pinflGroups[pinfl]) pinflGroups[pinfl] = [];
        pinflGroups[pinfl].push(row);
      }

      const uniqueRows = [];
      for (const rows of Object.values(pinflGroups)) {
        uniqueRows.push(rows[0]);
      }

      for (let i = 0; i < uniqueRows.length; i++) {
        uniqueRows[i]["#"] = i + 1;
      }

      const ws = XLSX.utils.json_to_sheet(uniqueRows);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, `Unique (${uniqueRows.length})`);

      job.result = { unique: true, rowCount: uniqueRows.length };
      await job.save();

      const buffer = XLSX.write(wb, { type: "buffer", bookType: "xlsx" });
      await completeJob(job, { unique: true, rowCount: uniqueRows.length, fileBase64: buffer.toString("base64") });
    } else {
      const pinflGroups = {};
      for (const row of data) {
        const pinfl = row["JSHSHIR (PINFL)"] || "NO_PINFL";
        if (!pinflGroups[pinfl]) pinflGroups[pinfl] = [];
        pinflGroups[pinfl].push(row);
      }

      const uniqueRows = [];
      const duplicateRows = [];

      for (const [pinfl, rows] of Object.entries(pinflGroups)) {
        if (pinfl === "NO_PINFL" || rows.length === 1) {
          for (const row of rows) {
            row["Duplicate"] = "Unique";
            uniqueRows.push(row);
          }
        } else {
          for (const row of rows) {
            row["Duplicate"] = `Duplicate (${rows.length} ta)`;
            duplicateRows.push(row);
          }
        }
      }

      for (let i = 0; i < uniqueRows.length; i++) uniqueRows[i]["#"] = i + 1;
      for (let i = 0; i < duplicateRows.length; i++) duplicateRows[i]["#"] = i + 1;

      const wsUnique = XLSX.utils.json_to_sheet(uniqueRows);
      const wsDuplicates = XLSX.utils.json_to_sheet(duplicateRows);

      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, wsUnique, `Unique (${uniqueRows.length})`);
      XLSX.utils.book_append_sheet(wb, wsDuplicates, `Duplicates (${duplicateRows.length})`);

      const buffer = XLSX.write(wb, { type: "buffer", bookType: "xlsx" });

      await completeJob(job, {
        unique: false,
        uniqueCount: uniqueRows.length,
        duplicateCount: duplicateRows.length,
        fileBase64: buffer.toString("base64")
      });
    }
  } catch (e) {
    await failJob(job, e);
  }
}

async function runStartupRegistration(job, users) {
  try {
    await pushJobStep(job, "start", "running", `Processing ${users.length} users with concurrency=${CONCURRENT_LIMIT}`);

    let success = 0, failed = 0;
    let processed = 0;
    const run = createPool(CONCURRENT_LIMIT);

    console.log(`[startup] Parallel processing ${users.length} users, concurrency=${CONCURRENT_LIMIT}`);

    const tasks = users.map((user) =>
      run(async () => {
        try {
          const userJob = await createJob("startup-user", { username: user.username }, `Register ${user.username}`);
          userJob.userId = user._id;
          await userJob.save();

          const { token, accessToken } = await loginAndSetup(user, null, userJob);
          await runFirstTime(user, accessToken, userJob);

          await User.updateOne({ _id: user._id }, { isDone: true });
          await completeJob(userJob, { userId: String(user._id), token });
          success++;
        } catch (e) {
          failed++;
          console.log(`[startup] ERROR ${user.username}:`, e.message);
          await User.updateOne({ _id: user._id }, { isDone: true });
        } finally {
          processed++;
          if (processed % 10 === 0 || processed === users.length) {
            await pushJobStep(job, "progress", "running", `${processed}/${users.length} (ok=${success} err=${failed})`);
            console.log(`[startup] ${processed}/${users.length} done`);
          }
        }
      })
    );

    await Promise.all(tasks);

    await pushJobStep(job, "complete", "completed", `Success: ${success}, Failed: ${failed}`);
    await completeJob(job, { success, failed });
  } catch (e) {
    await failJob(job, e);
  }
}

// ─── ROUTES ───────────────────────────────────────────────────────────────────

app.get("/", (_req, res) => {
  res.sendFile(path.join(__dirname, "public", "index.html"));
});

app.get("/health", async (_req, res) => {
  res.json({ ok: true, mongo: mongoose.connection.readyState, uptime: Math.round(process.uptime()) });
});

app.get("/api/jobs", async (req, res) => {
  const limit = Math.min(Math.max(Number(req.query.limit) || 100, 1), 1000);
  const includeCleared = req.query.includeCleared === 'true';
  const filter = includeCleared ? {} : { cleared: { $ne: true } };
  const jobs = await AutomationJob.find(filter).sort({ updatedAt: -1 }).limit(limit).lean();
  res.json({ jobs: jobs.map(sanitizeJob), count: jobs.length });
});

app.get("/api/jobs/all", async (req, res) => {
  const includeCleared = req.query.includeCleared !== 'false';
  const filter = includeCleared ? {} : { cleared: { $ne: true } };
  const jobs = await AutomationJob.find(filter).sort({ createdAt: -1 }).lean();
  res.json({ jobs: jobs.map(sanitizeJob), count: jobs.length });
});

app.get("/api/jobs/:jobId", async (req, res) => {
  const job = await AutomationJob.findById(req.params.jobId).lean();
  if (!job) return res.status(404).json({ error: "Job not found" });
  res.json({ job: sanitizeJob(job) });
});

app.post("/api/jobs/clear", async (_req, res) => {
  const result = await AutomationJob.deleteMany({});
  res.json({ message: "All jobs cleared", deletedCount: result.deletedCount });
});

app.post("/api/jobs/mark-cleared", async (_req, res) => {
  const result = await AutomationJob.updateMany(
    { status: { $in: ["completed", "failed"] }, cleared: { $ne: true } },
    { $set: { cleared: true } }
  );
  res.json({ message: `Marked ${result.modifiedCount} jobs as cleared` });
});

app.post("/api/bulk/start", async (req, res) => {
  const rows = loadTemplateRows();
  assert(rows.length > 0, "No rows in template");

  const job = await createJob("bulk-import", { rowCount: rows.length }, `Bulk import ${rows.length} rows`);

  runBulkImport(job, rows).catch(async (e) => { await failJob(job, e); });

  res.status(202).json({ message: "Bulk import started", jobId: String(job._id), rowCount: rows.length });
});

app.get("/api/template/download", (_req, res) => {
  res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
  res.setHeader("Content-Disposition", "attachment; filename=itstudy_template.xlsx");
  const wb = XLSX.readFile(TEMPLATE_PATH);
  const buffer = XLSX.write(wb, { type: "buffer", bookType: "xlsx" });
  res.send(buffer);
});

app.post("/api/import", upload.single("file"), async (req, res) => {
  try {
    let rows = [];

    if (req.body && req.body.rows && Array.isArray(req.body.rows)) {
      rows = req.body.rows;
    } else if (req.file) {
      const fileBuffer = req.file.buffer;
      const wb = XLSX.read(fileBuffer, { type: "buffer" });
      const sheet = wb.Sheets[wb.SheetNames[0]];
      rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });
    }

    if (!rows || rows.length === 0) {
      return res.status(400).json({ success: false, error: "No rows provided" });
    }

    const job = await createJob("import-excel", { rowCount: rows.length }, `Import ${rows.length} rows from Excel`);

    runImportJob(job, rows).catch(async (e) => {
      await failJob(job, e);
    });

    res.status(202).json({ success: true, message: "Import started", jobId: String(job._id), rowCount: rows.length });
  } catch (e) {
    res.status(500).json({ success: false, error: e.message });
  }
});

app.get("/api/import/status/:jobId", async (req, res) => {
  const job = await AutomationJob.findById(req.params.jobId);
  if (!job) return res.status(404).json({ error: "Job not found" });

  res.json({
    status: job.status,
    steps: job.steps,
    result: job.result,
    error: job.error
  });
});

app.post("/api/username/check", async (req, res) => {
  const { username } = req.body;
  assert(username, "username required");

  const exists = await itstudy.checkUsernameExists(username);
  res.json({ username, available: !exists?.result });
});

app.post("/api/bulk/row", async (req, res) => {
  const row = req.body;

  if (row.documentNumber && row.documentSeries) {
    const existingUser = await User.findOne({
      "identity.documentNumber": row.documentNumber,
      "identity.documentSeries": row.documentSeries.toUpperCase()
    });

    if (existingUser) {
      const lastJob = await AutomationJob.findOne({ userId: existingUser._id }).sort({ createdAt: -1 });
      const completedSteps = lastJob?.steps?.filter(s => s.status === 'completed').length || 0;

      if (completedSteps >= 9) {
        res.json({
          success: true,
          skipped: true,
          message: 'User already completed (9+ steps)',
          userId: String(existingUser._id),
          username: existingUser.username
        });
        return;
      }
    }
  }

  if (!row.username && row.fullName) {
    let baseUsername = generateUsername(row.fullName);
    let finalUsername = baseUsername;
    let counter = 1;

    while (counter <= 100) {
      const check = await itstudy.checkUsernameExists(finalUsername);
      if (check?.result === false) break;
      counter++;
      finalUsername = `${baseUsername}${counter}`;
    }

    row.username = finalUsername;
  }
  assert(row.username, "username required");
  assert(row.password, "password required");

  const job = await createJob("bulk-row", { username: row.username }, `Process ${row.username}`);

  try {
    const docType = (row.docType || "passport").toLowerCase();
    const identity = {
      docType: docType,
      documentType: docType === "metric" ? 2 : 1,
      birthDate: new Date(row.birthDate),
      documentSeries: (row.documentSeries || "").toUpperCase(),
      documentNumber: row.documentNumber,
    };

    const user = await findOrCreateUser(row.username, row.password, identity);
    job.userId = user._id;
    await job.save();

    const { token, accessToken } = await loginAndSetup(user, row.password, job);
    await runFirstTime(user, accessToken, job);

    await completeJob(job, { userId: String(user._id), token });
    res.json({ success: true, jobId: String(job._id), userId: String(user._id), token: token });
  } catch (e) {
    await failJob(job, e);
    const errorDetails = e.details ? JSON.stringify(e.details) : e.message;
    res.status(500).json({ success: false, jobId: String(job._id), error: e.message, details: errorDetails });
  }
});

app.post("/api/register", async (req, res, next) => {
  try {
    const { username, password, fullName, birthDate, docType, documentSeries, documentNumber } = req.body;
    assert(username, "username required");
    assert(password, "password required");
    assert(birthDate, "birthDate required");
    assert(documentSeries, "documentSeries required");
    assert(documentNumber, "documentNumber required");

    const docTypeVal = (docType || "passport").toLowerCase();
    const identity = {
      docType: docTypeVal,
      documentType: docTypeVal === "metric" ? 2 : 1,
      birthDate: new Date(birthDate),
      documentSeries: documentSeries.toUpperCase(),
      documentNumber,
      pinfl: null,
    };

    const job = await createJob("register", { username }, `Register ${username}`);
    const user = await findOrCreateUser(username, password, identity);
    job.userId = user._id;
    await job.save();

    const { token, accessToken } = await loginAndSetup(user, password, job);
    await runFirstTime(user, accessToken, job);

    await completeJob(job, { user: sanitizeUser(user) });
    res.json({ message: "Registered", user: sanitizeUser(user), token, jobId: String(job._id) });
  } catch (e) {
    next(e);
  }
});

app.post("/api/login", async (req, res, next) => {
  try {
    const { username, password } = req.body;
    assert(username, "username required");
    assert(password, "password required");

    const job = await createJob("login", { username }, `Login ${username}`);
    const user = await User.findOne({ username });
    assert(user, "User not found");

    const { token, accessToken } = await loginAndSetup(user, password, job);
    await runFirstTime(user, accessToken, job);

    await completeJob(job, { user: sanitizeUser(user) });
    res.json({ message: "Logged in", user: sanitizeUser(user), token, jobId: String(job._id) });
  } catch (e) {
    next(e);
  }
});

app.post("/api/jobs/export", async (req, res) => {
  try {
    const { unique, includeCleared } = req.body;
    const job = await createJob("export-excel", { unique, includeCleared }, `Export Excel (unique: ${unique})`);

    runExportJob(job, unique, includeCleared).catch(async (e) => {
      await failJob(job, e);
    });

    res.status(202).json({ success: true, message: "Export job started", jobId: String(job._id) });
  } catch (e) {
    res.status(500).json({ success: false, error: e.message });
  }
});

app.get("/api/jobs/export/status/:jobId", async (req, res) => {
  const job = await AutomationJob.findById(req.params.jobId);
  if (!job) return res.status(404).json({ error: "Job not found" });

  res.json({
    status: job.status,
    steps: job.steps,
    result: job.result,
    error: job.error
  });
});

app.get("/api/jobs/export/download/:jobId", async (req, res) => {
  const job = await AutomationJob.findById(req.params.jobId);
  if (!job) return res.status(404).json({ error: "Job not found" });

  if (job.status !== "completed" || !job.result?.fileBase64) {
    return res.status(400).json({ error: "Export not ready" });
  }

  const buffer = Buffer.from(job.result.fileBase64, "base64");
  res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
  res.setHeader("Content-Disposition", "attachment; filename=jobs_export.xlsx");
  res.send(buffer);
});

app.post("/api/users/fill-pinfl", async (req, res, next) => {
  try {
    const users = await User.find({}).lean();
    let updated = 0, failed = 0;
    const errors = [];

    for (const user of users) {
      if (user.identity?.pinfl && user.fullName) continue;

      if (!user.identity?.documentSeries || !user.identity?.documentNumber || !user.identity?.birthDate) {
        failed++;
        continue;
      }

      try {
        let dob;
        if (user.identity.birthDate instanceof Date) {
          const d = user.identity.birthDate;
          dob = `${String(d.getDate()).padStart(2, '0')}.${String(d.getMonth() + 1).padStart(2, '0')}.${d.getFullYear()}`;
        } else {
          const dateStr = String(user.identity.birthDate);
          const parts = dateStr.includes("T") ? dateStr.split("T")[0].split("-") : dateStr.split(/[\/\.]/);
          if (parts.length === 3) {
            dob = `${parts[2].padStart(2, '0')}.${parts[1].padStart(2, '0')}.${parts[0]}`;
          } else {
            dob = dateStr;
          }
        }

        const docTypeMap = { 1: 2, 2: 5 };
        const identityDocumentId = docTypeMap[user.identity?.documentType] || 2;

        const athleteData = await tashabbus.getAthleteInfo({
          documentSeries: user.identity.documentSeries,
          documentNumber: user.identity.documentNumber,
          dateOfBirth: dob,
          identityDocumentId: identityDocumentId,
        });

        if (athleteData?.result) {
          const updates = {};
          if (athleteData.result.pinfl && !user.identity?.pinfl) {
            updates["identity.pinfl"] = athleteData.result.pinfl;
          }
          if (athleteData.result.fullname && !user.fullName) {
            updates.fullName = athleteData.result.fullname;
          }
          if (Object.keys(updates).length > 0) {
            await User.updateOne({ _id: user._id }, updates);
            updated++;
            console.log(`[fill-pinfl] SUCCESS ${user.username}: PINFL=${updates["identity.pinfl"] || user.identity?.pinfl}, Name=${updates.fullName || user.fullName || '-'}`);
          } else {
            failed++;
          }
        } else {
          failed++;
          errors.push({ username: user.username, error: "No result in response" });
        }
      } catch (e) {
        console.log(`[fill-pinfl] ERROR for ${user.username}:`, e.message);
        failed++;
        errors.push({ username: user.username, error: e.message });
      }
    }

    res.json({ success: true, message: `Updated: ${updated}, Failed: ${failed}`, errors: errors.slice(0, 20) });
  } catch (e) {
    next(e);
  }
});

app.get("/api/tashabbus/regions", async (req, res, next) => {
  try {
    const regions = await tashabbus.getRegions();
    res.json({ success: true, regions });
  } catch (e) {
    next(e);
  }
});

app.get("/api/tashabbus/districts", async (req, res, next) => {
  try {
    const { regionId } = req.query;
    if (!regionId) return res.status(400).json({ error: "regionId required" });
    const districts = await tashabbus.getDistricts(regionId);
    res.json({ success: true, districts });
  } catch (e) {
    next(e);
  }
});

app.get("/api/tashabbus/mfy", async (req, res, next) => {
  try {
    const { districtId } = req.query;
    if (!districtId) return res.status(400).json({ error: "districtId required" });
    const mfys = await tashabbus.getMfy(districtId);
    res.json({ success: true, mfys });
  } catch (e) {
    next(e);
  }
});

app.post("/api/tashabbus/athlete", async (req, res, next) => {
  try {
    const { documentSeries, documentNumber, dateOfBirth, identityDocumentId, lang, initiativTypeId } = req.body;
    assert(documentSeries, "documentSeries required");
    assert(documentNumber, "documentNumber required");
    assert(dateOfBirth, "dateOfBirth required");

    const result = await tashabbus.getAthleteInfo({
      documentSeries,
      documentNumber,
      dateOfBirth,
      identityDocumentId,
      lang,
      initiativTypeId,
    });

    res.json({ success: true, data: result });
  } catch (e) {
    next(e);
  }
});

app.post("/api/users/set-address", async (req, res, next) => {
  try {
    const { username } = req.body;
    assert(username, "username required");

    const user = await User.findOne({ username });
    assert(user, "User not found");

    if (!user.identity?.documentSeries || !user.identity?.documentNumber || !user.identity?.birthDate) {
      return res.status(400).json({ error: "User has no document info for 5tashabbus" });
    }

    let dob;
    if (user.identity.birthDate instanceof Date) {
      const d = user.identity.birthDate;
      dob = `${String(d.getDate()).padStart(2, '0')}.${String(d.getMonth() + 1).padStart(2, '0')}.${d.getFullYear()}`;
    } else {
      const dateStr = String(user.identity.birthDate);
      const parts = dateStr.includes("T") ? dateStr.split("T")[0].split("-") : dateStr.split(/[\/\.]/);
      if (parts.length === 3) {
        dob = `${parts[2].padStart(2, '0')}.${parts[1].padStart(2, '0')}.${parts[0]}`;
      } else {
        dob = dateStr;
      }
    }

    const docTypeMap = { 1: 2, 2: 5 };
    const identityDocumentId = docTypeMap[user.identity?.documentType] || 2;

    const athleteData = await tashabbus.getAthleteInfo({
      documentSeries: user.identity.documentSeries,
      documentNumber: user.identity.documentNumber,
      dateOfBirth: dob,
      identityDocumentId: identityDocumentId,
    });

    const citizensInfo = athleteData?.result?.CitizensInfoTables?.find(c => c.ispermanentaddress);

    if (!citizensInfo) {
      return res.status(400).json({ error: "No permanent address found in 5tashabbus data" });
    }

    const oblastName = citizensInfo.oblastname?.replace(/\s*ВИЛОЯТИ$/i, '').trim().toLowerCase();
    const regionName = citizensInfo.regionname?.replace(/\s*tumani$/i, '').trim().toLowerCase();

    const itstudyRegions = await itstudy.getRegions();
    const regionMap = {};
    for (const r of itstudyRegions?.result || []) {
      const nameLower = (r.nameUz || r.nameRu || '').toLowerCase().replace(/ viloyati$/i, '');
      regionMap[nameLower] = r.id;
    }

    const itstudyRegionId = regionMap[oblastName];
    if (!itstudyRegionId) {
      return res.status(400).json({ error: `Region not found: ${oblastName}`, availableRegions: Object.keys(regionMap) });
    }

    const itstudyDistricts = await itstudy.getDistricts(itstudyRegionId, null);
    const districtMap = {};
    for (const d of itstudyDistricts?.result || []) {
      const nameLower = (d.nameUz || d.nameRu || '').toLowerCase().replace(/\s*tumani$/i, '').replace(/\s*shahri$/i, '');
      districtMap[nameLower] = d.id;
    }

    const itstudyDistrictId = districtMap[regionName];
    if (!itstudyDistrictId) {
      return res.status(400).json({ error: `District not found: ${regionName}`, availableDistricts: Object.keys(districtMap) });
    }

    const { token, accessToken } = await loginAndSetup(user, null, { steps: [], save: async function () { } });

    const addressPayload = {
      spRegionId: itstudyRegionId,
      spDistrictId: itstudyDistrictId,
      regionStr: citizensInfo.oblastname || '',
      districtStr: citizensInfo.regionname || '',
    };

    const addressResult = await itstudy.updateAddress(addressPayload, accessToken);

    await User.updateOne({ _id: user._id }, {
      "address.spRegionId": itstudyRegionId,
      "address.spDistrictId": itstudyDistrictId,
      "address.regionStr": citizensInfo.oblastname,
      "address.districtStr": citizensInfo.regionname,
    });

    res.json({
      success: true,
      message: "Address updated",
      itstudyRegionId,
      itstudyDistrictId,
      tashabbusData: {
        oblastname: citizensInfo.oblastname,
        regionname: citizensInfo.regionname,
        mfyid: citizensInfo.mfyid,
        mfyname: citizensInfo.mfyname,
      }
    });
  } catch (e) {
    next(e);
  }
});

app.post("/api/users/set-all-addresses", async (req, res, next) => {
  try {
    const users = await User.find({}).lean();
    let updated = 0, failed = 0;
    const errors = [];

    for (const user of users) {
      if (!user.identity?.documentSeries || !user.identity?.documentNumber || !user.identity?.birthDate) {
        failed++;
        continue;
      }

      try {
        let dob;
        if (user.identity.birthDate instanceof Date) {
          const d = user.identity.birthDate;
          dob = `${String(d.getDate()).padStart(2, '0')}.${String(d.getMonth() + 1).padStart(2, '0')}.${d.getFullYear()}`;
        } else {
          const dateStr = String(user.identity.birthDate);
          const parts = dateStr.includes("T") ? dateStr.split("T")[0].split("-") : dateStr.split(/[\/\.]/);
          if (parts.length === 3) {
            dob = `${parts[2].padStart(2, '0')}.${parts[1].padStart(2, '0')}.${parts[0]}`;
          } else {
            dob = dateStr;
          }
        }

        const docTypeMap = { 1: 2, 2: 5 };
        const identityDocumentId = docTypeMap[user.identity?.documentType] || 2;

        const athleteData = await tashabbus.getAthleteInfo({
          documentSeries: user.identity.documentSeries,
          documentNumber: user.identity.documentNumber,
          dateOfBirth: dob,
          identityDocumentId: identityDocumentId,
        });

        const citizensInfo = athleteData?.result?.CitizensInfoTables?.find(c => c.ispermanentaddress);
        if (!citizensInfo) {
          failed++;
          errors.push({ username: user.username, error: "No permanent address" });
          continue;
        }

        const oblastName = citizensInfo.oblastname?.replace(/\s*ВИЛОЯТИ$/i, '').trim().toLowerCase();
        const regionName = citizensInfo.regionname?.replace(/\s*tumani$/i, '').trim().toLowerCase();

        const itstudyRegions = await itstudy.getRegions();
        const regionMap = {};
        for (const r of itstudyRegions?.result || []) {
          const nameLower = (r.nameUz || r.nameRu || '').toLowerCase().replace(/ viloyati$/i, '');
          regionMap[nameLower] = r.id;
        }

        const itstudyRegionId = regionMap[oblastName];
        if (!itstudyRegionId) {
          failed++;
          errors.push({ username: user.username, error: `Region not found: ${oblastName}` });
          continue;
        }

        const itstudyDistricts = await itstudy.getDistricts(itstudyRegionId, null);
        const districtMap = {};
        for (const d of itstudyDistricts?.result || []) {
          const nameLower = (d.nameUz || d.nameRu || '').toLowerCase().replace(/\s*tumani$/i, '').replace(/\s*shahri$/i, '');
          districtMap[nameLower] = d.id;
        }

        const itstudyDistrictId = districtMap[regionName];
        if (!itstudyDistrictId) {
          failed++;
          errors.push({ username: user.username, error: `District not found: ${regionName}` });
          continue;
        }

        await User.updateOne({ _id: user._id }, {
          "address.spRegionId": itstudyRegionId,
          "address.spDistrictId": itstudyDistrictId,
          "address.regionStr": citizensInfo.oblastname,
          "address.districtStr": citizensInfo.regionname,
          "address.workInsitution": "ishsiz",
          "address.workPosition": "ishsiz",
          "address.neighborhoodStr": "ishsiz",
        });

        console.log(`[set-address] SAVED ${user.username}: ${citizensInfo.oblastname} / ${citizensInfo.regionname} (ITStudy IDs: region=${itstudyRegionId}, district=${itstudyDistrictId})`);

        updated++;
      } catch (e) {
        failed++;
        errors.push({ username: user.username, error: e.message });
        console.log(`[set-address] ERROR ${user.username}:`, e.message);
      }
    }

    res.json({ success: true, message: `Saved to DB: ${updated}, Failed: ${failed}`, errors: errors.slice(0, 20) });
  } catch (e) {
    next(e);
  }
});

// ─── ERROR HANDLER ────────────────────────────────────────────────────────────

app.use((e, _req, res, _next) => {
  res.status(e.statusCode || 500).json({ error: e.message, details: e.details || null });
});

// ─── STARTUP ──────────────────────────────────────────────────────────────────

mongoose.connect(MONGO_URI).then(async () => {
  console.log(`Automation app on http://localhost:${PORT}`);

  console.log("[startup] Checking for pending registrations...");

  try {
    const allUsers = await User.find({}).lean();
    console.log(`[startup] Total users in DB: ${allUsers.length}`);

    let markedDone = 0;
    for (const user of allUsers) {
      if (user.isDone) continue;

      const lastJob = await AutomationJob.findOne({ userId: user._id }).sort({ createdAt: -1 });
      const completedSteps = lastJob?.steps?.filter(s => s.status === 'completed').length || 0;

      console.log(`[startup] Checking ${user.username}: lastJob=${lastJob?._id}, status=${lastJob?.status}, steps=${lastJob?.steps?.length}, completed=${completedSteps}`);

      if (completedSteps >= 9) {
        await User.updateOne({ _id: user._id }, { isDone: true });
        markedDone++;
        console.log(`[startup] Marked done: ${user.username} (${completedSteps} steps)`);
      } else if (!lastJob) {
        console.log(`[startup] User has no jobs at all: ${user.username}`);
      }
    }
    console.log(`[startup] Marked ${markedDone} users as done`);

    const users = await User.find({ isDone: { $ne: true } }).lean();
    console.log(`[startup] Users not done: ${users.length}`);

    const uniqueUsers = [];

    for (const user of users) {
      console.log(`[startup] Checking ${user.username}: pinfl=${user.identity?.pinfl ? 'yes' : 'no'}, isDone=${user.isDone}`);

      if (!user.identity?.pinfl && user.identity?.documentSeries && user.identity?.documentNumber && user.identity?.birthDate) {
        try {
          let dob;
          if (user.identity.birthDate instanceof Date) {
            const d = user.identity.birthDate;
            dob = `${String(d.getDate()).padStart(2, '0')}.${String(d.getMonth() + 1).padStart(2, '0')}.${d.getFullYear()}`;
          } else {
            const dateStr = String(user.identity.birthDate);
            const parts = dateStr.includes("T") ? dateStr.split("T")[0].split("-") : dateStr.split(/[\/\.]/);
            if (parts.length === 3) {
              dob = `${parts[2].padStart(2, '0')}.${parts[1].padStart(2, '0')}.${parts[0]}`;
            } else {
              dob = dateStr;
            }
          }

          const docTypeMap = { 1: 2, 2: 5 };
          const identityDocumentId = docTypeMap[user.identity?.documentType] || 2;

          const athleteData = await tashabbus.getAthleteInfo({
            documentSeries: user.identity.documentSeries,
            documentNumber: user.identity.documentNumber,
            dateOfBirth: dob,
            identityDocumentId: identityDocumentId,
          });

          if (athleteData?.result?.pinfl) {
            await User.updateOne({ _id: user._id }, { "identity.pinfl": athleteData.result.pinfl, fullName: athleteData.result.fullname || user.fullName });
            user.identity.pinfl = athleteData.result.pinfl;
            console.log(`[startup]   -> Fetched PINFL: ${athleteData.result.pinfl}`);
          }
        } catch (e) {
          console.log(`[startup]   -> Failed to fetch PINFL: ${e.message}`);
        }
      }

      const lastJob = await AutomationJob.findOne({ userId: user._id }).sort({ createdAt: -1 });
      const completedSteps = lastJob?.steps?.filter(s => s.status === 'completed').length || 0;

      if (completedSteps >= 9) {
        await User.updateOne({ _id: user._id }, { isDone: true });
        console.log(`[startup]   -> Marked done (completed)`);
        continue;
      }

      uniqueUsers.push(user);
    }

    console.log(`[startup] Found ${uniqueUsers.length} unique users (not done)`);

    if (uniqueUsers.length > 0) {
      const job = await createJob("startup-registration", { count: uniqueUsers.length }, `Register ${uniqueUsers.length} unique users`);

      runStartupRegistration(job, uniqueUsers).catch(async (e) => {
        await failJob(job, e);
      });

      console.log(`[startup] Started job: ${job._id}`);
    }
  } catch (e) {
    console.error("[startup] Error:", e.message);
  }

  app.listen(PORT);
}).catch(e => { console.error(e); process.exit(1); });
