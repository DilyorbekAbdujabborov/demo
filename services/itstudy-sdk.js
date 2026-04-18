const https = require('https');
const fs = require('fs');

const ITSTUDY_BASE_URL = 'https://api.itstudy.uz';
const COURSE_ID = process.env.COURSE_ID || 2252;
const QUIZ_ID = process.env.QUIZ_ID || 306;
const CERTIFICATE_TYPE = process.env.CERTIFICATE_TYPE || 30;

function request(method, path, token, body = null) {
  return new Promise((resolve, reject) => {
    const url = new URL(path, ITSTUDY_BASE_URL);
    const options = {
      hostname: url.hostname,
      port: 443,
      path: url.pathname + url.search,
      method: method,
      headers: {
        'Accept': 'application/json',
        'Content-Type': 'application/json',
        'accept-language': 'uz-Latn-UZ',
      },
    };

    if (token) {
      options.headers['Authorization'] = 'Bearer ' + token;
    }

    if (body) {
      const bodyStr = JSON.stringify(body);
      options.headers['Content-Length'] = Buffer.byteLength(bodyStr);
    }

    const req = https.request(options, (res) => {
      let data = '';
      res.on('data', (chunk) => { data += chunk; });
      res.on('end', () => {
        if (res.statusCode === 204 || res.statusCode === 201) {
          resolve({ statusCode: res.statusCode, data: {} });
        } else if (res.statusCode >= 200 && res.statusCode < 300) {
          try {
            resolve({ statusCode: res.statusCode, data: JSON.parse(data) });
          } catch (e) {
            resolve({ statusCode: res.statusCode, data: data });
          }
        } else if (res.statusCode === 204) {
          resolve({ statusCode: res.statusCode, data: {} });
        } else if (res.statusCode === 409) {
          resolve({ statusCode: res.statusCode, data: { _exists: true } });
        } else if (res.statusCode === 404 || res.statusCode === 204) {
          resolve({ statusCode: res.statusCode, data: { _notFound: true } });
        } else {
          reject(new Error(`HTTP ${res.statusCode}: ${data.slice(0, 500)}`));
        }
      });
    });

    req.on('error', reject);
    if (body) {
      req.write(JSON.stringify(body));
    }
    req.end();
  });
}

function sleep(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}

const CORRECT_ANSWERS = {
  "1658": 6205, "1661": 6215, "1650": 6172, "1651": 6178,
  "1664": 6227, "1660": 6213, "1667": 6240, "1657": 6199,
  "1654": 6189, "1666": 6237, "1656": 6195, "1648": 6164,
  "1662": 6221, "1655": 6191, "1663": 6223, "1659": 6208,
  "1649": 6168, "1652": 6181, "1665": 6233, "1653": 6185,
};

class ItStudySDK {
  constructor() {
    this.token = null;
    this.data = {};
  }

  async login(username, password) {
    console.log(`[SDK] Login: ${username}`);
    const res = await request('POST', '/api/LMS/Staff/Login', null, {
      username,
      password,
      rememberMe: true,
    });

    if (res.statusCode === 200 && res.data?.token) {
      this.token = res.data.token;
      this.data = { username, ...res.data };
      console.log(`[SDK] Login success! Token: ${this.token.slice(0, 20)}...`);
      return { success: true, token: this.token, isNewUser: false };
    }

    if (res.statusCode === 404 || res.data?._notFound) {
      console.log(`[SDK] User not found (204), need to register`);
      return { success: false, needRegister: true };
    }

    throw new Error(`Login failed: ${res.statusCode}`);
  }

  async checkUsername(username) {
    console.log(`[SDK] Check username: ${username}`);
    const res = await request('GET', `/api/LMS/Staff/CheckUsernameExists?username=${encodeURIComponent(username)}`);
    
    if (res.statusCode === 404 || res.data?.result === false) {
      return { exists: false };
    }
    
    if (res.statusCode === 200 && res.data?.result === true) {
      return { exists: true };
    }
    
    return { exists: false };
  }

  async registerWithPinfl(pinfl, username, password) {
    console.log(`[SDK] Register with PINFL: ${pinfl}`);
    
    const res = await request('POST', '/api/LMS/Staff/RegisterWithPinfl', null, {
      pinfl,
      username,
      password,
    });

    if (res.statusCode === 200 || res.statusCode === 201) {
      console.log(`[SDK] Registered successfully`);
      return { success: true };
    }

    throw new Error(`Register failed: ${res.statusCode}`);
  }

  async startCourse() {
    if (!this.token) throw new Error('Not logged in');
    
    console.log(`[SDK] Start course ${COURSE_ID}`);
    const res = await request('POST', `/api/LMS/CourseProgress/StartCourse?courseId=${COURSE_ID}`, this.token);
    
    if (res.statusCode === 200 || res.statusCode === 201) {
      console.log(`[SDK] Course started`);
      return { success: true };
    }

    console.log(`[SDK] Start course result: ${res.statusCode}`);
    return { success: res.statusCode === 200 };
  }

  async fetchQuiz() {
    if (!this.token) throw new Error('Not logged in');
    
    console.log(`[SDK] Fetch quiz ${QUIZ_ID}`);
    const res = await request('GET', `/api/LMS/QuizLevelQuestion/GetAllQuestionsByQuizId?quizId=${QUIZ_ID}`, this.token);
    
    if (res.statusCode !== 200) {
      throw new Error('Failed to fetch quiz');
    }

    const questions = res.data;
    console.log(`[SDK] Got ${questions.length || 0} questions`);
    return questions;
  }

  async submitQuiz(questions) {
    if (!this.token) throw new Error('Not logged in');
    
    console.log(`[SDK] Submit quiz ${QUIZ_ID}`);
    
    const normalized = questions.flatMap(cat => 
      (cat.quizQuestionCategories || []).flatMap(cat2 =>
        (cat2.quizQuestions || []).map(q => ({
          id: q.id,
          answers: (q.quizQuestionAnswers || []).map(a => ({
            answerId: a.id,
            state: CORRECT_ANSWERS[String(q.id)] === a.id
          }))
        }))
      )
    );

    const payload = {
      quizId: QUIZ_ID,
      usedTimeForQuizz: 3,
      quizQuestions: normalized,
    };

    const res = await request('POST', `/api/LMS/QuizResult/CheckQuizAndSaveResult?courseId=${COURSE_ID}`, this.token, payload);
    
    console.log(`[SDK] Quiz submitted, status: ${res.statusCode}`);
    return res.data;
  }

  async getCertificate() {
    if (!this.token) throw new Error('Not logged in');
    
    console.log(`[SDK] Get certificate`);
    const res = await request('POST', `/api/LMS/Certificate/CreateOrGetCertificate?courseId=${COURSE_ID}&certificateType=${CERTIFICATE_TYPE}`, this.token);
    
    if (res.statusCode === 200 || res.statusCode === 201) {
      console.log(`[SDK] Certificate ready!`);
      return res.data;
    }

    return null;
  }

  async getQuizResult() {
    if (!this.token) throw new Error('Not logged in');
    
    const res = await request('GET', `/api/LMS/QuizResult/GetQuizDataQuizResults?quizId=${QUIZ_ID}`, this.token);
    
    if (res.statusCode !== 200) {
      return { passed: false };
    }

    const passed = res.data.quizResults?.some(r => r.passTestStatus === 1) || false;
    return { passed, data: res.data };
  }

  async run(documentData, birthDate, username, password = 'HAZILLASHMA') {
    const result = {
      username,
      success: false,
      steps: [],
      error: null,
    };

    try {
      // Step 1: Login
      result.steps.push({ step: 'login', status: 'running' });
      let loginRes = await this.login(username, password);
      
      if (loginRes.needRegister) {
        result.steps.push({ step: 'register', status: 'running' });
        
        // Get PINFL from document
        const pinfl = documentData.pinfl || this.extractPinfl(documentData);
        
        if (!pinfl) {
          throw new Error('PINFL required for registration');
        }

        const checkRes = await this.checkUsername(username);
        if (checkRes.exists) {
          // Try login again
          loginRes = await this.login(username, password);
          if (!loginRes.success) {
            throw new Error('User exists but login failed');
          }
        } else {
          await this.registerWithPinfl(pinfl, username, password);
          await sleep(500);
          loginRes = await this.login(username, password);
        }
        
        result.steps.push({ step: 'register', status: 'completed' });
      }
      
      result.steps.push({ step: 'login', status: 'completed' });

      // Check if already done
      const quizResult = await this.getQuizResult();
      if (quizResult.passed) {
        console.log(`[SDK] Already passed quiz`);
        result.steps.push({ step: 'quiz', status: 'skipped', message: 'already passed' });
        result.steps.push({ step: 'certificate', status: 'skipped', message: 'already has cert' });
        result.success = true;
        return result;
      }

      // Step 2: Start course
      result.steps.push({ step: 'start-course', status: 'running' });
      await this.startCourse();
      result.steps.push({ step: 'start-course', status: 'completed' });

      // Step 3: Fetch quiz
      result.steps.push({ step: 'fetch-quiz', status: 'running' });
      const questions = await this.fetchQuiz();
      result.steps.push({ step: 'fetch-quiz', status: 'completed', message: questions.length + ' questions' });

      // Step 4: Submit quiz
      result.steps.push({ step: 'submit-quiz', status: 'running' });
      await this.submitQuiz(questions);
      result.steps.push({ step: 'submit-quiz', status: 'completed' });

      // Step 5: Get certificate
      result.steps.push({ step: 'certificate', status: 'running' });
      await this.getCertificate();
      result.steps.push({ step: 'certificate', status: 'completed' });

      result.success = true;
      console.log(`[SDK] All steps completed for ${username}`);

    } catch (e) {
      result.error = e.message;
      result.steps.push({ step: 'error', status: 'failed', message: e.message });
      console.error(`[SDK] Error: ${e.message}`);
    }

    return result;
  }

  extractPinfl(docData) {
    if (!docData) return null;
    const pn = docData.pinfl || docData.PINFL || docData.jshshir;
    if (pn && String(pn).length === 14) return pn;
    
    if (docData.documentSeries && docData.documentNumber) {
      const series = String(docData.documentSeries).toUpperCase();
      const num = String(docData.documentNumber);
      return series + num;
    }
    
    return null;
  }
}

async function main() {
  const args = process.argv.slice(2);
  
  if (args.length < 1) {
    console.log('Usage: node itstudy-sdk.js <username> [password]');
    console.log('  Or: node itstudy-sdk.js --file <excel-file>');
    process.exit(1);
  }

  const sdk = new ItStudySDK();

  if (args[0] === '--file' && args[1]) {
    const XLSX = require('xlsx');
    const wb = XLSX.readFile(args[1]);
    const sheet = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(sheet);
    
    const results = [];
    
    for (let i = 0; i < rows.length; i++) {
      const row = rows[i];
      const username = row.username || row.Username || (row.fullName ? generateUsername(row.fullName) : null);
      const birthDate = row.birthDate || row.BirthDate || row.dateOfBirth;
      const password = row.password || row.Password || 'HAZILLASHMA';
      const documentData = {
        documentSeries: row.documentSeries || row.documentseries || row.seria,
        documentNumber: row.documentNumber || row.documentnumber || row.number,
        pinfl: row.pinfl || row.PINFL || row.jshshir,
      };
      
      if (!username || !documentData.documentSeries || !documentData.documentNumber) {
        console.log(`Row ${i+1}: Skip - missing data`);
        continue;
      }
      
      console.log(`\n[${i+1}/${rows.length}] Processing: ${username}`);
      
      const result = await sdk.run(documentData, birthDate, username, password);
      results.push({ row: i + 1, username, ...result });
      
      await sleep(1000);
    }
    
    fs.writeFileSync('results.json', JSON.stringify(results, null, 2));
    console.log(`\nDone! ${results.filter(r => r.success).length}/${results.length} succeeded`);
    
  } else {
    const username = args[0];
    const password = args[1] || 'HAZILLASHMA';
    
    const result = await sdk.run(
      { documentSeries: 'I-FR', documentNumber: '1234567' },
      '2000-01-01',
      username,
      password
    );
    
    console.log('\nResult:', JSON.stringify(result, null, 2));
    
    fs.writeFileSync('result.json', JSON.stringify(result, null, 2));
  }
}

function generateUsername(fullName) {
  if (!fullName) return 'user_' + Date.now();
  const cyrillicToLatin = {
    'А':'A','Б':'B','В':'V','Г':'G','Д':'D','Е':'E','Ё':'YO','Ж':'J','З':'Z','И':'I',
    'Й':'Y','К':'K','Л':'L','М':'M','Н':'N','О':'O','П':'P','Р':'R','С':'S','Т':'T',
    'У':'U','Ф':'F','Х':'H','Ц':'C','Ч':'CH','Ш':'SH','Щ':'SH','Ъ':'','Ы':'I','Ь':'',
    'Э':'E','Ю':'YU','Я':'YA','Қ':'Q','Ғ':'G','Ҳ':'H','Ҷ':'J','Ў':'O',
    'а':'a','б':'b','в':'v','г':'g','д':'d','е':'e','ё':'yo','ж':'j','з':'z','и':'i',
    'й':'y','к':'k','л':'l','м':'m','н':'n','о':'o','п':'p','р':'r','с':'s','т':'t',
    'у':'u','ф':'f','х':'h','ц':'c','ч':'ch','ш':'sh','щ':'sh','ъ':'','ы':'i','ь':'',
    'э':'e','ю':'yu','я':'ya','қ':'q','ғ':'g','ҳ':'h','ҷ':'j','ў':'o',
  };
  const toLatin = (s) => s.split('').map(c => cyrillicToLatin[c] || c).join('').replace(/[^a-z]/g, '');
  const parts = String(fullName).trim().split(/\s+/);
  return toLatin(parts[0]) + '_' + toLatin(parts[1] || 'user');
}

if (require.main === module) {
  main().catch(e => {
    console.error(e);
    process.exit(1);
  });
}

module.exports = { ItStudySDK, generateUsername };