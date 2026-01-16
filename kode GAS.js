// ============================================
// BACKEND HISTORY SYSTEM - Manga o Yonde
// Google Apps Script - VERSION TERBARU (FIXED)
// ============================================

// CONFIGURATION
const CONFIG = {
  SPREADSHEET_ID: "ID_SHEET_GOOGLE", // GANTI INI!
  SHEET_NAMES: {
    USERS: "users",
    HISTORY: "history",
  },
  SECURITY: {
    SESSION_EXPIRE_HOURS: 720, // 30 hari
    TOKEN_PREFIX: "MO-",
    ADMIN_PASSWORD: "MASUKKAN_PASS_KAMU", // Password untuk generate token
  },
  PAGINATION: {
    DEFAULT_PAGE_SIZE: 20,
    MAX_PAGE_SIZE: 50,
  },
};

// ============================================
// 1. UTILITY FUNCTIONS
// ============================================
function getSheetByName(name) {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  return ss.getSheetByName(name);
}

function generateSessionId() {
  return Utilities.getUuid();
}

// FIXED: Menghasilkan token dengan 8 karakter setelah MO-
function generateNewToken() {
  const chars = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"; // Hilangkan karakter ambigu (0, O, I, 1, L)
  let token = CONFIG.SECURITY.TOKEN_PREFIX; // "MO-"

  // FIXED: Generate 8 karakter (total 11 karakter: MO- + 8)
  for (let i = 0; i < 8; i++) {
    token += chars.charAt(Math.floor(Math.random() * chars.length));
  }

  return token; // Contoh: MO-ABCD1234 (11 karakter total)
}

// FIXED: Validasi format token yang benar
function isValidTokenFormat(token) {
  // Format: MO- + 8 karakter alfanumerik uppercase = 11 karakter total
  if (!token) return false;
  if (!token.startsWith(CONFIG.SECURITY.TOKEN_PREFIX)) return false;
  if (token.length !== 11) return false; // FIXED: 11 karakter, bukan 12

  const suffix = token.substring(3); // Bagian setelah "MO-"
  const validChars = /^[A-Z0-9]{8}$/; // 8 karakter alfanumerik uppercase

  return validChars.test(suffix);
}

function isSessionValid(lastLogin) {
  if (!lastLogin) return false;

  const expireMs = CONFIG.SECURITY.SESSION_EXPIRE_HOURS * 60 * 60 * 1000;
  return new Date() - new Date(lastLogin) < expireMs;
}

// ============================================
// 2. USER MANAGEMENT
// ============================================
function findUserByToken(token) {
  const sheet = getSheetByName(CONFIG.SHEET_NAMES.USERS);
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    // Lewati header baris 1
    if (data[i][0] === token) {
      // Kolom token (indeks 0)
      return {
        row: i + 1,
        token: data[i][0] || "",
        sessionId: data[i][1] || "",
        createdAt: data[i][2] || "",
        lastLogin: data[i][3] || "",
        userAgent: data[i][4] || "",
        status: data[i][5] || "pending",
      };
    }
  }
  return null;
}

function findUserBySession(sessionId) {
  if (!sessionId) return null;

  const sheet = getSheetByName(CONFIG.SHEET_NAMES.USERS);
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][1] === sessionId) {
      return {
        row: i + 1,
        token: data[i][0] || "",
        sessionId: data[i][1] || "",
        lastLogin: data[i][3] || "",
        status: data[i][5] || "pending",
      };
    }
  }
  return null;
}

function createOrUpdateUser(token, userAgent) {
  const sheet = getSheetByName(CONFIG.SHEET_NAMES.USERS);
  const user = findUserByToken(token);
  const now = new Date().toISOString();

  if (user) {
    // Update existing user
    const sessionId = generateSessionId();

    // Update ke spreadsheet
    sheet.getRange(user.row, 2).setValue(sessionId); // sessionId
    sheet.getRange(user.row, 4).setValue(now); // lastLogin
    sheet.getRange(user.row, 5).setValue(userAgent); // userAgent
    sheet.getRange(user.row, 6).setValue("active"); // status

    return {
      status: "success",
      message: "Login berhasil",
      sessionId: sessionId,
      token: token,
    };
  } else {
    // Create new user
    const sessionId = generateSessionId();
    const newRow = [
      token, // token (kolom A)
      sessionId, // sessionId (kolom B)
      now, // createdAt (kolom C)
      now, // lastLogin (kolom D)
      userAgent, // userAgent (kolom E)
      "active", // status (kolom F)
    ];

    sheet.appendRow(newRow);

    return {
      status: "success",
      message: "Login berhasil (pengguna baru)",
      sessionId: sessionId,
      token: token,
    };
  }
}

// ============================================
// 3. HISTORY MANAGEMENT
// ============================================
function logHistoryView(sessionId, postTitle, postUrl, chapterLabel) {
  try {
    if (!sessionId || !postTitle || !postUrl) {
      return { status: "error", message: "Parameter tidak lengkap" };
    }

    const user = findUserBySession(sessionId);
    if (!user || user.status !== "active") {
      return { status: "error", message: "Sesi tidak valid atau tidak aktif" };
    }

    // Check for duplicate views in last 5 minutes
    const sheet = getSheetByName(CONFIG.SHEET_NAMES.HISTORY);
    const data = sheet.getDataRange().getValues();
    const fiveMinutesAgo = new Date(Date.now() - 5 * 60 * 1000).toISOString();

    // Check last 50 entries for duplicates
    const startIndex = Math.max(1, data.length - 50);
    for (let i = startIndex; i < data.length; i++) {
      if (
        data[i][0] === sessionId &&
        data[i][3] === postUrl &&
        new Date(data[i][4]) > new Date(fiveMinutesAgo)
      ) {
        return { status: "success", message: "View sudah dicatat sebelumnya" };
      }
    }

    // Log new view
    const newRow = [
      sessionId,
      postTitle.substring(0, 200), // Limit title length
      postUrl,
      chapterLabel || "Unknown Chapter",
      new Date().toISOString(),
    ];

    sheet.appendRow(newRow);

    return {
      status: "success",
      message: "History berhasil dicatat",
      data: {
        title: postTitle,
        url: postUrl,
        chapter: chapterLabel || "Unknown Chapter",
        time: newRow[4],
      },
    };
  } catch (error) {
    console.error("Error logging history:", error);
    return {
      status: "error",
      message: "Gagal mencatat history: " + error.message,
    };
  }
}

function getUserHistory(
  sessionId,
  page = 1,
  pageSize = CONFIG.PAGINATION.DEFAULT_PAGE_SIZE
) {
  try {
    if (!sessionId) {
      return { status: "error", message: "Session ID diperlukan" };
    }

    const user = findUserBySession(sessionId);
    if (!user) {
      return { status: "error", message: "Sesi tidak valid" };
    }

    // Validate pagination params
    page = Math.max(1, parseInt(page)) || 1;
    pageSize = Math.min(
      CONFIG.PAGINATION.MAX_PAGE_SIZE,
      Math.max(5, parseInt(pageSize) || CONFIG.PAGINATION.DEFAULT_PAGE_SIZE)
    );

    const sheet = getSheetByName(CONFIG.SHEET_NAMES.HISTORY);
    const data = sheet.getDataRange().getValues();

    // Filter by sessionId and sort by date (newest first)
    const userHistory = [];
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === sessionId) {
        userHistory.push({
          title: data[i][1] || "",
          url: data[i][2] || "",
          chapter: data[i][3] || "Chapter",
          time: data[i][4] || new Date().toISOString(),
        });
      }
    }

    // Sort by time (newest first)
    userHistory.sort((a, b) => new Date(b.time) - new Date(a.time));

    // Calculate pagination
    const totalItems = userHistory.length;
    const totalPages = Math.ceil(totalItems / pageSize) || 1;
    const startIndex = (page - 1) * pageSize;
    const endIndex = Math.min(startIndex + pageSize, totalItems);

    const paginatedHistory = userHistory.slice(startIndex, endIndex);

    return {
      status: "success",
      data: paginatedHistory,
      pagination: {
        currentPage: page,
        pageSize: pageSize,
        totalItems: totalItems,
        totalPages: totalPages,
        hasNextPage: endIndex < totalItems,
        hasPrevPage: page > 1,
      },
    };
  } catch (error) {
    console.error("Error getting history:", error);
    return {
      status: "error",
      message: "Gagal mengambil history: " + error.message,
    };
  }
}

function deleteHistoryItem(sessionId, targetUrl) {
  try {
    if (!sessionId || !targetUrl) {
      return { status: "error", message: "Parameter tidak lengkap" };
    }

    const user = findUserBySession(sessionId);
    if (!user) {
      return { status: "error", message: "Sesi tidak valid" };
    }

    const sheet = getSheetByName(CONFIG.SHEET_NAMES.HISTORY);
    const data = sheet.getDataRange().getValues();
    let deleted = false;

    // Find and delete matching rows (from bottom to avoid index issues)
    for (let i = data.length - 1; i >= 1; i--) {
      if (data[i][0] === sessionId && data[i][2] === targetUrl) {
        sheet.deleteRow(i + 1);
        deleted = true;
      }
    }

    if (deleted) {
      return { status: "success", message: "History berhasil dihapus" };
    } else {
      return { status: "error", message: "Item tidak ditemukan" };
    }
  } catch (error) {
    console.error("Error deleting history:", error);
    return { status: "error", message: "Gagal menghapus history" };
  }
}

// ============================================
// 4. TOKEN GENERATOR FUNCTIONS (FIXED)
// ============================================
function generateToken(password) {
  // Verify admin password
  if (password !== CONFIG.SECURITY.ADMIN_PASSWORD) {
    return {
      status: "error",
      message: "Password admin salah!",
    };
  }

  // Generate unique token with max attempts
  let token;
  let attempts = 0;
  const maxAttempts = 20;

  do {
    token = generateNewToken();
    attempts++;
  } while (findUserByToken(token) !== null && attempts < maxAttempts);

  if (attempts >= maxAttempts) {
    return {
      status: "error",
      message:
        "Gagal membuat token unik setelah " + maxAttempts + " percobaan.",
    };
  }

  // FIXED: Langsung tambahkan ke spreadsheet dengan status 'pending'
  const sheet = getSheetByName(CONFIG.SHEET_NAMES.USERS);
  const now = new Date().toISOString();

  // Double check token doesn't exist
  if (findUserByToken(token) === null) {
    const newRow = [
      token, // token
      "", // sessionId (empty until first login)
      now, // createdAt
      "", // lastLogin (empty)
      "Admin Generated", // userAgent
      "pending", // status: will become 'active' on first login
    ];

    sheet.appendRow(newRow);

    return {
      status: "success",
      message: "Token berhasil dibuat dan ditambahkan ke database",
      token: token,
      note: "Token status: pending (akan aktif saat login pertama di halaman History)",
    };
  } else {
    return {
      status: "error",
      message: "Token sudah ada di database",
    };
  }
}

function listAllTokens(password) {
  if (password !== CONFIG.SECURITY.ADMIN_PASSWORD) {
    return { status: "error", message: "Unauthorized" };
  }

  const sheet = getSheetByName(CONFIG.SHEET_NAMES.USERS);
  const data = sheet.getDataRange().getValues();
  const tokens = [];

  for (let i = 1; i < data.length; i++) {
    tokens.push({
      token: data[i][0] || "",
      status: data[i][5] || "unknown",
      createdAt: data[i][2] || "",
      lastLogin: data[i][3] || "",
      sessionId: data[i][1] || "",
    });
  }

  return {
    status: "success",
    count: tokens.length,
    tokens: tokens,
  };
}

// ============================================
// 5. MAIN API ENDPOINT (doGet) - FIXED
// ============================================
function doGet(e) {
  const action = e.parameter.action;
  let output = { status: "error", message: "Aksi tidak valid" };

  // Special case for HTML UI
  if (!action || action === "ui") {
    try {
      return HtmlService.createHtmlOutputFromFile("TokenGeneratorUI")
        .setTitle("MOY Token Generator")
        .addMetaTag("viewport", "width=device-width, initial-scale=1");
    } catch (error) {
      // Fallback simple UI if HTML file not found
      return HtmlService.createHtmlOutput(
        "<h1>MOY Token Generator</h1>" +
          '<p>File UI tidak ditemukan. Pastikan file "TokenGeneratorUI.html" sudah dibuat.</p>' +
          "<p>Untuk API, gunakan parameter: ?action=generate_token&password=...</p>"
      ).setTitle("MOY Token Generator");
    }
  }

  // Enable CORS for API requests
  const corsHeaders = {
    "Content-Type": "application/json",
    "Access-Control-Allow-Origin": "*",
  };

  try {
    switch (action) {
      case "login":
        const token = (e.parameter.token || "").trim().toUpperCase();
        const userAgent = e.parameter.userAgent || "unknown";

        // FIXED: Use the correct validation function
        if (!isValidTokenFormat(token)) {
          output = {
            status: "error",
            message: `Format token tidak valid. Token harus seperti: ${CONFIG.SECURITY.TOKEN_PREFIX}ABC123XY (11 karakter total)`,
          };
        } else {
          output = createOrUpdateUser(token, userAgent);
        }
        break;

      case "log_view":
        const logSessionId = e.parameter.sessionId;
        const postTitle = e.parameter.postTitle;
        const postUrl = e.parameter.postUrl;
        const chapterLabel = e.parameter.chapterLabel || "Unknown Chapter";

        if (!logSessionId || !postTitle || !postUrl) {
          output.message = "Parameter tidak lengkap";
        } else {
          output = logHistoryView(
            logSessionId,
            postTitle,
            postUrl,
            chapterLabel
          );
        }
        break;

      case "get_history":
        const historySessionId = e.parameter.sessionId;
        const page = e.parameter.page || 1;
        const pageSize =
          e.parameter.pageSize || CONFIG.PAGINATION.DEFAULT_PAGE_SIZE;

        if (!historySessionId) {
          output.message = "Session ID diperlukan";
        } else {
          output = getUserHistory(historySessionId, page, pageSize);
        }
        break;

      case "delete_history":
        const delSessionId = e.parameter.sessionId;
        const targetUrl = e.parameter.targetUrl;

        if (!delSessionId || !targetUrl) {
          output.message = "Parameter tidak lengkap";
        } else {
          output = deleteHistoryItem(delSessionId, targetUrl);
        }
        break;

      case "generate_token":
        const password = e.parameter.password;
        if (!password) {
          output.message = "Password diperlukan";
        } else {
          output = generateToken(password);
        }
        break;

      case "list_tokens":
        const listPassword = e.parameter.password;
        if (!listPassword) {
          output.message = "Password diperlukan";
        } else {
          output = listAllTokens(listPassword);
        }
        break;

      case "health_check":
        output = {
          status: "success",
          message: "MOY History API is running",
          timestamp: new Date().toISOString(),
          version: "2.1-fixed",
          config: {
            tokenFormat: `${CONFIG.SECURITY.TOKEN_PREFIX} + 8 karakter`,
            totalLength: "11 karakter",
            maxPageSize: CONFIG.PAGINATION.MAX_PAGE_SIZE,
            sessionExpireHours: CONFIG.SECURITY.SESSION_EXPIRE_HOURS,
          },
        };
        break;

      default:
        output.message =
          "Aksi tidak dikenali. Gunakan: login, log_view, get_history, delete_history, generate_token, list_tokens, health_check";
    }
  } catch (error) {
    console.error("API Error:", error);
    output = {
      status: "error",
      message: "Server error: " + error.message,
      stack: error.stack,
    };
  }

  // ... (kode sebelumnya tetap sama)

  // Check if this is a JSONP request
  const callback = e.parameter.callback;

  if (callback) {
    // JSONP response (Untuk Frontend Blogger yang baru)
    const jsonpResponse = `${callback}(${JSON.stringify(output)})`;
    return ContentService.createTextOutput(jsonpResponse).setMimeType(
      ContentService.MimeType.JAVASCRIPT
    );
  } else {
    // Regular JSON response (Untuk debug manual di browser)
    // HAPUS .setHeaders(corsHeaders) DARI SINI
    return ContentService.createTextOutput(JSON.stringify(output)).setMimeType(
      ContentService.MimeType.JSON
    );
  }
}

// ============================================
// 6. ADMIN FUNCTIONS (Run manually in GAS editor)
// ============================================
function cleanupExpiredSessions() {
  const sheet = getSheetByName(CONFIG.SHEET_NAMES.USERS);
  const data = sheet.getDataRange().getValues();
  let expiredCount = 0;
  let inactiveCount = 0;

  for (let i = data.length - 1; i >= 1; i--) {
    const lastLogin = data[i][3];
    const status = data[i][5];

    // Mark expired sessions
    if (lastLogin && !isSessionValid(lastLogin) && status === "active") {
      sheet.getRange(i + 1, 6).setValue("expired");
      expiredCount++;
    }

    // Cleanup old pending tokens (older than 7 days)
    if (status === "pending") {
      const createdAt = data[i][2];
      if (createdAt) {
        const createdDate = new Date(createdAt);
        const sevenDaysAgo = new Date(Date.now() - 7 * 24 * 60 * 60 * 1000);

        if (createdDate < sevenDaysAgo) {
          sheet.deleteRow(i + 1);
          inactiveCount++;
        }
      }
    }
  }

  console.log(
    `Cleaned up: ${expiredCount} expired sessions, ${inactiveCount} inactive pending tokens`
  );
  return { expired: expiredCount, inactive: inactiveCount };
}

function resetUserToken(token) {
  if (!isValidTokenFormat(token)) {
    return "Format token tidak valid";
  }

  const user = findUserByToken(token);
  if (!user) {
    return "Token tidak ditemukan di database";
  }

  const sheet = getSheetByName(CONFIG.SHEET_NAMES.USERS);
  const newSessionId = generateSessionId();
  const now = new Date().toISOString();

  sheet.getRange(user.row, 2).setValue(newSessionId); // sessionId
  sheet.getRange(user.row, 4).setValue(now); // lastLogin
  sheet.getRange(user.row, 6).setValue("active"); // status

  return {
    success: true,
    message: `Token ${token} berhasil direset`,
    newSessionId: newSessionId,
    resetTime: now,
  };
}

function testTokenGeneration() {
  console.log("Testing token generation...");

  // Test 1: Generate 5 tokens
  console.log("\n=== Generating 5 test tokens ===");
  for (let i = 0; i < 5; i++) {
    const token = generateNewToken();
    console.log(
      `${i + 1}. ${token} (Length: ${
        token.length
      }) - Valid: ${isValidTokenFormat(token)}`
    );
  }

  // Test 2: Check existing tokens
  console.log("\n=== Checking existing tokens ===");
  const testTokens = [
    "MO-ABCD1234", // Valid: 8 chars after MO-
    "MO-JS57CUM6", // Invalid: 9 chars after MO-
    "MO-12345678", // Valid: 8 numbers
    "MO-ABC", // Invalid: too short
    "MO-ABCDEFGHIJKLMNOP", // Invalid: too long
  ];

  testTokens.forEach((token) => {
    console.log(
      `${token}: Length=${token.length}, Valid=${isValidTokenFormat(token)}`
    );
  });

  return "Test completed. Check View -> Logs";
}

// ============================================
// 7. MANUAL TOKEN CREATION (for testing)
// ============================================
function createManualToken() {
  // Create a test token manually
  const token = generateNewToken();
  const sheet = getSheetByName(CONFIG.SHEET_NAMES.USERS);
  const now = new Date().toISOString();

  const newRow = [token, "", now, "", "Manual Creation", "pending"];

  sheet.appendRow(newRow);

  console.log(`Manual token created: ${token}`);
  console.log("Token will be activated on first login");

  return {
    token: token,
    note: "Add this token to your spreadsheet and test login",
    length: token.length,
    isValid: isValidTokenFormat(token),
  };
}
