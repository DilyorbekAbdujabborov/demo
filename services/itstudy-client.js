const { request, HttpError } = require("./http");

async function login({ username, password }) {
  const data = await request("POST", "/api/Account/Login", null, {
    username,
    password,
  });

  if (!data) {
    return { _notFound: true };
  }

  if (!data?.token) {
    return { _notFound: true };
  }

  return data;
}

async function checkUsernameExists(username) {
  return request("GET", `/api/Account/UserNameExists?username=${username}`, null);
}

async function getPersonDataFromGcp({ birthDate, documentType, seria, number }) {
  return request("POST", "/api/Account/GetPersonDataFromGcp", null, {
    birthDate: birthDate instanceof Date ? birthDate.toISOString() : birthDate,
    documentType,
    seria,
    number,
  });
}

async function registerWithPinfl({ pinfl, username, password }) {
  return request("POST", "/api/Account/RegisterUserFromGcp", null, {
    pinfl,
    username,
    password,
  });
}

async function getUserProfile(accessToken) {
  return request("GET", "/api/Account/UserProfile", accessToken);
}

async function getRegions(accessToken) {
  return request("GET", "/api/SP/SpItemsList/Regions", accessToken);
}

async function getDistricts(regionCode, accessToken) {
  return request(
    "GET",
    `/api/SelectItem/GetSelectItemsByRoot/Districts/${regionCode}`,
    accessToken
  );
}

async function updateAddress(address, accessToken) {
  return request("PUT", "/api/LMS/Staff/UpdateStaffAddress", accessToken, address, { credentials: "include" });
}

async function checkAddress(accessToken) {
  return request("GET", "/api/LMS/Staff/StaffCheckAddress", accessToken, null, { credentials: "include" });
}

async function getCourseById(courseId, accessToken) {
  return request("GET", `/api/LMS/Cours/GetCourseById?id=${courseId}`, accessToken);
}

async function getCourseProgressInfo(courseId, accessToken) {
  return request(
    "GET",
    `/api/LMS/CourseProgress/GetCourseProgressInfo?courseId=${courseId}`,
    accessToken
  );
}

async function getCourseContentTree(courseId, accessToken) {
  return request(
    "GET",
    `/api/LMS/CourseProgress/GetCourseContentTree?courseId=${courseId}`,
    accessToken
  );
}

async function startCourse(courseId, accessToken) {
  return request(
    "POST",
    `/api/LMS/CourseProgress/StartCourse?courseId=${courseId}`,
    accessToken
  );
}

async function continueCourse(courseId, accessToken) {
  return request(
    "POST",
    `/api/LMS/CourseProgress/ContinueCourse?courseId=${courseId}`,
    accessToken
  );
}

async function getCourseProgressId(courseId, accessToken) {
  return request(
    "GET",
    `/api/LMS/CourseProgress/GetCourseProgressId?courseId=${courseId}`,
    accessToken
  );
}

async function startGeneralTask(courseId, moduleId, gpmId, accessToken) {
  return request(
    "POST",
    `/api/LMS/CourseProgress/StartGeneralTask?courseId=${courseId}&moduleId=${moduleId}&gpmId=${gpmId}`,
    accessToken
  );
}

async function getLessonById(lessonId, accessToken) {
  return request("GET", `/api/LMS/Lesson/GetLessonByIdContents?id=${lessonId}`, accessToken);
}

async function getQuizMeta(quizId, accessToken) {
  const result = await request(
    "GET",
    `/api/LMS/QuizResult/GetQuizDataQuizResults?quizId=${quizId}`,
    accessToken
  );
  if (!result || result.numberOfUserAttempt === 0) {
    return { passed: false, quizResults: [] };
  }
  const passed = result.quizResults?.some(r => r.passTestStatus === 1);
  return { passed, quizResults: result.quizResults || [], data: result };
}

async function getQuizQuestions(quizId, accessToken) {
  return request(
    "GET",
    `/api/LMS/QuizLevelQuestion/GetAllQuestionsByQuizId?quizId=${quizId}`,
    accessToken
  );
}

async function submitQuiz(courseId, payload, accessToken) {
  return request(
    "POST",
    `/api/LMS/QuizResult/CheckQuizAndSaveResult?courseId=${courseId}`,
    accessToken,
    payload
  );
}

async function getAllNotifications(accessToken) {
  return request("GET", "/api/LMS/Notification/GetAllNotification", accessToken);
}

async function getAllCourses(accessToken) {
  return request("GET", "/api/LMS/Cours/GetFilterAllCourses", accessToken);
}

async function createOrGetCertificate(courseId, certificateType, accessToken) {
  return request(
    "POST",
    `/api/LMS/Certificate/CreateOrGetCertificate?courseId=${courseId}&certificateType=${certificateType}`,
    accessToken,
    null,
    { accept: "application/octet-stream", credentials: "include" }
  );
}

async function getCertificatesByUserId(accessToken) {
  try {
    return request("GET", "/api/LMS/Certificate/GetCertificatesByUserId", accessToken);
  } catch (e) {
    if (e?.status === 204) return [];
    throw e;
  }
}

module.exports = {
  login,
  checkUsernameExists,
  getPersonDataFromGcp,
  registerWithPinfl,
  getUserProfile,
  getRegions,
  getDistricts,
  updateAddress,
  checkAddress,
  getCourseById,
  getCourseProgressInfo,
  getCourseContentTree,
  startCourse,
  continueCourse,
  getCourseProgressId,
  startGeneralTask,
  getLessonById,
  getQuizMeta,
  getQuizQuestions,
  submitQuiz,
  getAllNotifications,
  getAllCourses,
  createOrGetCertificate,
  getCertificatesByUserId,
  getQuizMeta,
};
