// Google Drive + Google Sheets adapter for Character Collection Room.
// The OAuth Client ID is public in a browser app; never put a Client Secret here.
const GOOGLE_CLIENT_ID = '1005843650437-r0lh9ppu8l68ldlqk7keoslmql3jj697.apps.googleusercontent.com'
const DRIVE_API = 'https://www.googleapis.com/drive/v3'
const DRIVE_UPLOAD_API = 'https://www.googleapis.com/upload/drive/v3'
const SHEETS_API = 'https://sheets.googleapis.com/v4/spreadsheets'
const PROFILE_API = 'https://www.googleapis.com/oauth2/v3/userinfo'
const APP_PROPERTY_KEY = 'characterCollectionRoom'
const APP_PROPERTY_VALUE = 'personal-media-library-v1'
const SHEET_NAME = 'Characters'
// Store each character in a small set of broad JSON categories rather than splitting one JSON blob across many cells.
const HEADERS = ['id', 'title', 'basic_info_json', 'attributes_skills_json', 'story_items_json', 'extra_json', 'images_json', 'updated_at', 'created_at']
const RECYCLE_SHEET_NAME = '回收桶'
const DELETED_ROWS_SHEET_NAME = '刪除列號'
// 使用英文分頁名稱 Characters，避免非英文分頁名稱造成範圍解析疑慮。
const sheetRange = (cells) => `${SHEET_NAME}!${cells}`
// 將整個 A1 範圍編碼為 URL path segment，並額外編碼 ! 等保留字元。
const encodeSheetRange = (range) => encodeURIComponent(range).replace(/[!'()*]/g, char => `%${char.charCodeAt(0).toString(16).toUpperCase()}`)

let accessToken = null
let currentProfile = null

const TOKEN_STORAGE_KEY = 'ccr_google_access_token'
const TOKEN_EXPIRY_KEY = 'ccr_google_access_token_expiry'

function readCachedAccessToken() {
  try {
    const token = localStorage.getItem(TOKEN_STORAGE_KEY)
    const expiresAt = Number(localStorage.getItem(TOKEN_EXPIRY_KEY) || 0)
    if (token && expiresAt > Date.now() + 60_000) {
      accessToken = token
      return token
    }
    localStorage.removeItem(TOKEN_STORAGE_KEY)
    localStorage.removeItem(TOKEN_EXPIRY_KEY)
  } catch { /* storage may be unavailable */ }
  return null
}

function clearCachedAccessToken() {
  try {
    localStorage.removeItem(TOKEN_STORAGE_KEY)
    localStorage.removeItem(TOKEN_EXPIRY_KEY)
  } catch { /* storage may be unavailable */ }
}
let rootFolderId = null
let spreadsheetId = null
let imageFolderId = null
let spreadsheetReady = false
let tokenClient = null
let scriptPromise = null
const imageObjectUrls = new Set()
const resolvedImageUrlCache = new Map()

// 圖片快取只供畫面預覽使用；角色清單與圖片正式內容仍以 Google Sheets / Drive 為準。
// IndexedDB 適合儲存圖片 Blob，容量也遠高於 localStorage。
const IMAGE_CACHE_DB_NAME = 'character-room-drive-image-cache-v1'
const IMAGE_CACHE_STORE_NAME = 'images'
const IMAGE_CACHE_MAX_BYTES = 160 * 1024 * 1024
const IMAGE_CACHE_MAX_ENTRIES = 250
let imageCacheDbPromise = null

function openImageCacheDb() {
  if (typeof indexedDB === 'undefined') return Promise.resolve(null)
  if (imageCacheDbPromise) return imageCacheDbPromise
  imageCacheDbPromise = new Promise(resolve => {
    let request
    try {
      request = indexedDB.open(IMAGE_CACHE_DB_NAME, 1)
    } catch {
      resolve(null)
      return
    }
    request.onupgradeneeded = () => {
      const db = request.result
      if (!db.objectStoreNames.contains(IMAGE_CACHE_STORE_NAME)) {
        const store = db.createObjectStore(IMAGE_CACHE_STORE_NAME, { keyPath: 'key' })
        store.createIndex('lastUsed', 'lastUsed', { unique: false })
      }
    }
    request.onsuccess = () => {
      const db = request.result
      db.onversionchange = () => db.close()
      resolve(db)
    }
    request.onerror = () => resolve(null)
    request.onblocked = () => resolve(null)
  }).catch(() => null)
  return imageCacheDbPromise
}

function getImageCacheAccount() {
  let email = String(currentProfile?.email || '').trim().toLowerCase()
  if (!email) {
    try { email = String(localStorage.getItem('ccr_google_account_email') || '').trim().toLowerCase() } catch { /* 本機儲存可能不可用 */ }
  }
  return email || 'current-account'
}

function getImageCacheKey(fileId) {
  return `${getImageCacheAccount()}::${String(fileId || '')}`
}

async function readCachedImageBlob(fileId) {
  const db = await openImageCacheDb()
  if (!db) return null
  const key = getImageCacheKey(fileId)
  return new Promise(resolve => {
    let cachedBlob = null
    try {
      const tx = db.transaction(IMAGE_CACHE_STORE_NAME, 'readwrite')
      const store = tx.objectStore(IMAGE_CACHE_STORE_NAME)
      const request = store.get(key)
      request.onsuccess = () => {
        const record = request.result
        if (record?.blob && typeof record.blob.size === 'number' && record.blob.size > 0) {
          cachedBlob = record.blob
          try { store.put({ ...record, lastUsed: Date.now() }) } catch { /* 更新使用時間失敗不影響讀取 */ }
        }
      }
      tx.oncomplete = () => resolve(cachedBlob)
      tx.onerror = () => resolve(cachedBlob)
      tx.onabort = () => resolve(cachedBlob)
    } catch {
      resolve(null)
    }
  })
}

async function trimImageCache() {
  const db = await openImageCacheDb()
  if (!db) return
  const records = await new Promise(resolve => {
    const found = []
    try {
      const tx = db.transaction(IMAGE_CACHE_STORE_NAME, 'readonly')
      const request = tx.objectStore(IMAGE_CACHE_STORE_NAME).openCursor()
      request.onsuccess = () => {
        const cursor = request.result
        if (!cursor) return
        const record = cursor.value || {}
        found.push({ key: record.key, size: Number(record.size || record.blob?.size || 0), lastUsed: Number(record.lastUsed || record.savedAt || 0) })
        cursor.continue()
      }
      tx.oncomplete = () => resolve(found)
      tx.onerror = () => resolve(found)
      tx.onabort = () => resolve(found)
    } catch {
      resolve(found)
    }
  })
  let totalBytes = records.reduce((sum, item) => sum + item.size, 0)
  const oldestFirst = records.slice().sort((a, b) => a.lastUsed - b.lastUsed)
  const removeKeys = []
  while (oldestFirst.length && (totalBytes > IMAGE_CACHE_MAX_BYTES || records.length - removeKeys.length > IMAGE_CACHE_MAX_ENTRIES)) {
    const oldest = oldestFirst.shift()
    removeKeys.push(oldest.key)
    totalBytes -= oldest.size
  }
  if (!removeKeys.length) return
  await new Promise(resolve => {
    try {
      const tx = db.transaction(IMAGE_CACHE_STORE_NAME, 'readwrite')
      const store = tx.objectStore(IMAGE_CACHE_STORE_NAME)
      removeKeys.forEach(key => store.delete(key))
      tx.oncomplete = () => resolve()
      tx.onerror = () => resolve()
      tx.onabort = () => resolve()
    } catch {
      resolve()
    }
  })
}

async function storeCachedImageBlob(fileId, blob) {
  if (!blob || typeof blob.size !== 'number' || blob.size <= 0) return
  const db = await openImageCacheDb()
  if (!db) return
  const now = Date.now()
  const record = {
    key: getImageCacheKey(fileId),
    fileId: String(fileId),
    account: getImageCacheAccount(),
    blob,
    size: blob.size,
    savedAt: now,
    lastUsed: now,
  }
  const saved = await new Promise(resolve => {
    try {
      const tx = db.transaction(IMAGE_CACHE_STORE_NAME, 'readwrite')
      tx.objectStore(IMAGE_CACHE_STORE_NAME).put(record)
      tx.oncomplete = () => resolve(true)
      tx.onerror = () => resolve(false)
      tx.onabort = () => resolve(false)
    } catch {
      resolve(false)
    }
  })
  if (saved) await trimImageCache()
}

async function deleteCachedImageBlob(fileId) {
  const key = getImageCacheKey(fileId)
  // 不立刻 revoke 已經掛在畫面上的 Object URL；只阻止後續重用並清除持久快取。
  resolvedImageUrlCache.delete(key)
  const db = await openImageCacheDb()
  if (!db) return
  await new Promise(resolve => {
    try {
      const tx = db.transaction(IMAGE_CACHE_STORE_NAME, 'readwrite')
      tx.objectStore(IMAGE_CACHE_STORE_NAME).delete(key)
      tx.oncomplete = () => resolve()
      tx.onerror = () => resolve()
      tx.onabort = () => resolve()
    } catch {
      resolve()
    }
  })
}

function loadGoogleIdentityScript() {
  if (window.google?.accounts?.oauth2) return Promise.resolve()
  if (scriptPromise) return scriptPromise
  scriptPromise = new Promise((resolve, reject) => {
    const existing = document.querySelector('script[data-google-identity="true"]')
    if (existing) {
      existing.addEventListener('load', resolve, { once: true })
      existing.addEventListener('error', () => reject(new Error('無法載入 Google 登入服務，請檢查網路連線。')), { once: true })
      return
    }
    const script = document.createElement('script')
    script.src = 'https://accounts.google.com/gsi/client'
    script.async = true
    script.defer = true
    script.dataset.googleIdentity = 'true'
    script.onload = resolve
    script.onerror = () => reject(new Error('無法載入 Google 登入服務，請檢查網路連線。'))
    document.head.appendChild(script)
  })
  return scriptPromise
}

function requestAccessToken({ silent = false } = {}) {
  return new Promise((resolve, reject) => {
    if (!GOOGLE_CLIENT_ID || GOOGLE_CLIENT_ID.startsWith('PASTE_')) {
      reject(new Error('尚未設定 Google OAuth Client ID。請在 src/lib/googleDrive.js 最上方，將 GOOGLE_CLIENT_ID 替換成 Google Cloud 建立的「Web application」用戶端 ID。'))
      return
    }
    const rememberedEmail = localStorage.getItem('ccr_google_account_email') || ''
    tokenClient = window.google.accounts.oauth2.initTokenClient({
      client_id: GOOGLE_CLIENT_ID,
      ...(rememberedEmail ? { hint: rememberedEmail } : {}),
      scope: [
        'openid',
        'email',
        'profile',
        'https://www.googleapis.com/auth/drive.file',
        'https://www.googleapis.com/auth/drive.metadata.readonly',
        'https://www.googleapis.com/auth/spreadsheets',
      ].join(' '),
      callback: response => {
        if (response?.error) {
          reject(new Error(`Google 授權失敗：${response.error_description || response.error}`))
          return
        }
        if (!response?.access_token) {
          reject(new Error('Google 沒有回傳授權 Token，請再試一次。'))
          return
        }
        accessToken = response.access_token
        try {
          localStorage.setItem(TOKEN_STORAGE_KEY, response.access_token)
          localStorage.setItem(TOKEN_EXPIRY_KEY, String(Date.now() + (Number(response.expires_in) || 3600) * 1000))
        } catch { /* storage may be unavailable */ }
        resolve(response)
      },
      error_callback: error => reject(new Error(`Google 登入視窗無法開啟：${error?.message || error?.type || '請允許彈出視窗後重試。'}`)),
    })
    // Reuse the previously authorized Google account when possible. Google may still
    // require an interaction if its session or consent has expired.
    tokenClient.requestAccessToken({ prompt: silent ? '' : 'consent select_account' })
  })
}

function requireToken() {
  if (!accessToken) throw new Error('Google 登入狀態已失效，請重新登入。')
  return accessToken
}

async function apiFetch(url, options = {}) {
  const headers = new Headers(options.headers || {})
  headers.set('Authorization', `Bearer ${requireToken()}`)
  let response
  let lastNetworkError = null
  // Retry short network interruptions / Google API throttling with backoff.
  for (let attempt = 0; attempt < 3; attempt++) {
    try {
      response = await fetch(url, { ...options, headers })
      if (response.status !== 429 && response.status < 500) break
      if (attempt < 2) await new Promise(resolve => setTimeout(resolve, 400 * (attempt + 1)))
    } catch (error) {
      lastNetworkError = error
      if (attempt < 2) await new Promise(resolve => setTimeout(resolve, 400 * (attempt + 1)))
    }
  }
  if (!response) throw new Error(`無法連線至 Google API：${lastNetworkError?.message || '網路連線失敗'}。已自動重試 3 次，請稍後再試。`)
  if (!response.ok) {
    let detail = ''
    try {
      const body = await response.json()
      detail = body?.error?.message || body?.error_description || JSON.stringify(body?.error || body) || ''
    } catch { /* response may not be JSON */ }
    if (response.status === 401) {
      accessToken = null
      throw new Error('Google 授權已過期，請重新登入後再試。')
    }
    if (response.status === 403 && /SERVICE_DISABLED|has not been used|disabled/i.test(detail)) {
      throw new Error('Google Sheets API 或 Google Drive API 尚未啟用。請到 Google Cloud Console → APIs & Services → Library，確認 Google Sheets API 與 Google Drive API 都已啟用。')
    }
    if (response.status === 403 && /scope|permission|insufficient|caller does not have permission/i.test(detail)) {
      if (url.startsWith(DRIVE_API)) {
        throw new Error('Google Drive 權限不足，無法讀取文件名稱或刪除圖片。請確認目前登入帳號有權存取該檔案，OAuth 授權包含 drive.metadata.readonly（讀取名稱）及 drive.file（管理本應用程式建立的圖片），然後重新登入並同意授權。原始訊息：' + detail)
      }
      throw new Error('Google 權限不足，無法讀寫角色文字。請確認 OAuth 要求包含 https://www.googleapis.com/auth/spreadsheets，並重新登入、在授權畫面同意新增權限。原始訊息：' + detail)
    }
    throw new Error(detail || `Google API 請求失敗（${response.status}）。`)
  }
  if (response.status === 204) return null
  const contentType = response.headers.get('content-type') || ''
  if (contentType.includes('application/json')) return response.json()
  return response
}

async function listAppFiles(propertyValue, mimeType) {
  const q = `appProperties has { key='${APP_PROPERTY_KEY}' and value='${propertyValue}' } and trashed=false${mimeType ? ` and mimeType='${mimeType}'` : ''}`
  const url = new URL(`${DRIVE_API}/files`)
  url.searchParams.set('q', q)
  url.searchParams.set('pageSize', '100')
  url.searchParams.set('fields', 'files(id,name,mimeType,parents)')
  const result = await apiFetch(url)
  return result.files || []
}

async function createDriveFolder(name, propertyValue, parentId = null) {
  const metadata = {
    name,
    mimeType: 'application/vnd.google-apps.folder',
    appProperties: { [APP_PROPERTY_KEY]: propertyValue },
  }
  if (parentId) metadata.parents = [parentId]
  return apiFetch(`${DRIVE_API}/files?fields=id,name,mimeType,parents`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(metadata),
  })
}

async function ensureRootFolder() {
  if (rootFolderId) return rootFolderId
  const found = await listAppFiles('root-folder', 'application/vnd.google-apps.folder')
  if (found.length) {
    rootFolderId = found[0].id
    return rootFolderId
  }
  const created = await createDriveFolder('角色收藏室', 'root-folder')
  rootFolderId = created.id
  return rootFolderId
}

// Put files created by earlier versions into the new top-level library folder.
async function ensureFileInsideFolder(file, parentId) {
  if (!file?.id || !parentId) return file
  const parents = Array.isArray(file.parents) ? file.parents : []
  if (parents.includes(parentId)) return file
  const url = new URL(`${DRIVE_API}/files/${encodeURIComponent(file.id)}`)
  url.searchParams.set('addParents', parentId)
  const removeParents = parents.filter(id => id !== parentId)
  if (removeParents.length) url.searchParams.set('removeParents', removeParents.join(','))
  url.searchParams.set('fields', 'id,name,mimeType,parents')
  return apiFetch(url, { method: 'PATCH' })
}

async function ensureImageFolder() {
  if (imageFolderId) return imageFolderId
  const rootId = await ensureRootFolder()
  const found = await listAppFiles('images', 'application/vnd.google-apps.folder')
  if (found.length) {
    const nested = await ensureFileInsideFolder(found[0], rootId)
    imageFolderId = nested.id
    return imageFolderId
  }
  const created = await createDriveFolder('圖片', 'images', rootId)
  imageFolderId = created.id
  return imageFolderId
}

async function ensureAuxSheet(title, headers) {
  const metadata = await apiFetch(`${SHEETS_API}/${spreadsheetId}?fields=sheets(properties(sheetId,title))`)
  const sheets = metadata.sheets || []
  const found = sheets.find(item => item.properties?.title === title)
  if (!found) {
    const result = await apiFetch(`${SHEETS_API}/${spreadsheetId}:batchUpdate`, {
      method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ requests: [{ addSheet: { properties: { title } } }] }),
    })
    if (result?.replies?.[0]?.addSheet?.properties?.sheetId == null) throw new Error(`無法建立「${title}」工作表。`)
  }
  // 每次檢查時同步欄名，讓先前建立的四欄 DeletedRows 也補上 reuse_status。
  const lastColumn = String.fromCharCode(64 + headers.length)
  await apiFetch(`${SHEETS_API}/${spreadsheetId}/values/${encodeSheetRange(`${title}!A1:${lastColumn}1`)}?valueInputOption=RAW`, {
    method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ values: [headers] }),
  })
}
async function appendAuxRow(title, values) {
  await ensureAuxSheet(title, title === RECYCLE_SHEET_NAME
    ? ['deleted_at','original_row','id','title','character_json','created_at','updated_at','state']
    : ['deleted_at','deleted_row','id','title','reuse_status'])
  const range = `${title}!A:Z`
  return apiFetch(`${SHEETS_API}/${spreadsheetId}/values/${encodeSheetRange(range)}:append?valueInputOption=RAW&insertDataOption=INSERT_ROWS`, {
    method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ values: [values] }),
  })
}

async function pruneExpiredRecycleRows(id = spreadsheetId) {
  if (!id) return
  const metadata = await apiFetch(`${SHEETS_API}/${id}?fields=sheets(properties(sheetId,title))`)
  const recycle = (metadata.sheets || []).find(item => item.properties?.title === RECYCLE_SHEET_NAME)
  if (!recycle) return
  const result = await apiFetch(`${SHEETS_API}/${id}/values/${encodeSheetRange(`${RECYCLE_SHEET_NAME}!A1:H`)}`)
  const rows = result.values || []
  const cutoff = Date.now() - 30 * 24 * 60 * 60 * 1000
  const expired = []
  for (let i = 1; i < rows.length; i++) {
    const row = rows[i] || []
    const deletedAt = Date.parse(String(row[0] || ''))
    const state = String(row[7] || '').trim().toLowerCase()
    if (Number.isFinite(deletedAt) && deletedAt < cutoff && state !== 'restored') {
      try { await deleteCharacterImages({ content: JSON.parse(String(row[4] || '{}')) }) } catch { /* 即使 JSON 損壞也清理回收桶列 */ }
      expired.push(i)
    }
  }
  // Google Sheets 的 rowIndex 為 0 起算，從底部往上刪，避免列號位移。
  if (expired.length) await apiFetch(`${SHEETS_API}/${id}:batchUpdate`, {
    method: 'POST', headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ requests: expired.sort((a,b)=>b-a).map(index => ({ deleteDimension: { range: { sheetId: recycle.properties.sheetId, dimension: 'ROWS', startIndex: index, endIndex: index + 1 } } })) }),
  })
}

async function ensureSheetTab() {
  const metadata = await apiFetch(`${SHEETS_API}/${spreadsheetId}?fields=sheets(properties(sheetId,title))`)
  const sheets = metadata.sheets || []
  const target = sheets.find(item => item.properties?.title === SHEET_NAME)
  if (target) return target.properties.sheetId

  // Keep the user's existing default tab untouched. Create a separate English tab
  // so all app reads/writes use a predictable ASCII-only A1 range.
  const result = await apiFetch(`${SHEETS_API}/${spreadsheetId}:batchUpdate`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ requests: [{ addSheet: { properties: { title: SHEET_NAME } } }] }),
  })
  const createdSheetId = result?.replies?.[0]?.addSheet?.properties?.sheetId
  if (createdSheetId == null) {
    throw new Error(`Google API 沒有成功建立「${SHEET_NAME}」分頁，請確認這份試算表可編輯後重試。`)
  }
  return createdSheetId
}

async function findSpreadsheetByNameInFolder(folderId) {
  // Files created by Apps Script or older app versions may not have our private appProperties marker.
  const q = `'${folderId}' in parents and name = '角色資料' and mimeType = 'application/vnd.google-apps.spreadsheet' and trashed = false`
  const url = new URL(`${DRIVE_API}/files`)
  url.searchParams.set('q', q)
  url.searchParams.set('pageSize', '100')
  url.searchParams.set('orderBy', 'createdTime')
  url.searchParams.set('fields', 'files(id,name,mimeType,parents,appProperties,webViewLink,createdTime)')
  const result = await apiFetch(url)
  return result.files || []
}

async function markSpreadsheet(fileId, rootId) {
  const driveMeta = await apiFetch(`${DRIVE_API}/files/${encodeURIComponent(fileId)}?fields=id,name,mimeType,parents,appProperties`)
  const patchUrl = new URL(`${DRIVE_API}/files/${encodeURIComponent(fileId)}`)
  if (!(driveMeta.parents || []).includes(rootId)) patchUrl.searchParams.set('addParents', rootId)
  patchUrl.searchParams.set('fields', 'id,name,mimeType,parents,appProperties,webViewLink')
  return apiFetch(patchUrl, {
    method: 'PATCH',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ appProperties: { ...(driveMeta.appProperties || {}), [APP_PROPERTY_KEY]: 'spreadsheet' } }),
  })
}

async function ensureSpreadsheet() {
  if (spreadsheetId && spreadsheetReady) return spreadsheetId
  const rootId = await ensureRootFolder()
  if (!spreadsheetId) {
    // Prefer the expected spreadsheet already inside this app's folder, so the
    // file being written is the same one the user opens in Drive.
    const named = await findSpreadsheetByNameInFolder(rootId)
    const marked = await listAppFiles('spreadsheet', 'application/vnd.google-apps.spreadsheet')
    if (named.length) {
      spreadsheetId = named[0].id
      await markSpreadsheet(spreadsheetId, rootId)
    } else if (marked.length) {
      const nested = await ensureFileInsideFolder(marked[0], rootId)
      spreadsheetId = nested.id
      await markSpreadsheet(spreadsheetId, rootId)
    } else {
      const created = await apiFetch(SHEETS_API, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          properties: { title: '角色資料' },
          sheets: [{ properties: { title: SHEET_NAME } }],
        }),
      })
      if (!created?.spreadsheetId) throw new Error('Google Sheets API 沒有回傳試算表 ID。')
      spreadsheetId = created.spreadsheetId
      await markSpreadsheet(spreadsheetId, rootId)
    }
    console.info('[Character Collection Room] Google Sheets target:', `https://docs.google.com/spreadsheets/d/${spreadsheetId}/edit`)
  }

  await ensureSheetTab()
  // 建立回收桶與刪除列號分頁，不必等到第一次刪除角色才出現。
  await ensureAuxSheet(RECYCLE_SHEET_NAME, ['deleted_at','original_row','id','title','character_json','created_at','updated_at','state'])
  await ensureAuxSheet(DELETED_ROWS_SHEET_NAME, ['deleted_at','deleted_row','id','title','reuse_status'])
  await pruneExpiredRecycleRows(spreadsheetId)
  // Clear legacy split-JSON headers K:AA while preserving the old row data for backward-compatible reads.
  const range = sheetRange('A1:AA1')
  await apiFetch(`${SHEETS_API}/${spreadsheetId}/values/${encodeSheetRange(range)}?valueInputOption=RAW`, {
    method: 'PUT',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ values: [[...HEADERS, ...Array(27 - HEADERS.length).fill('')]] }),
  })
  spreadsheetReady = true
  return spreadsheetId
}

export async function signInWithGoogle({ silent = false } = {}) {
  await loadGoogleIdentityScript()

  // On refresh, reuse a still-valid token first. If it has expired or been revoked,
  // silently ask Google for a replacement without forcing account selection/consent.
  if (silent && !readCachedAccessToken()) {
    await requestAccessToken({ silent: true })
  } else if (!silent) {
    await requestAccessToken({ silent: false })
  }

  try {
    currentProfile = await apiFetch(PROFILE_API)
  } catch (error) {
    if (!silent) throw error
    // A cached token may have expired/revoked. Clear it and make one quiet renewal
    // attempt; Google can still require a user gesture if its session has expired.
    clearCachedAccessToken()
    accessToken = null
    await requestAccessToken({ silent: true })
    currentProfile = await apiFetch(PROFILE_API)
  }

  if (currentProfile?.email) {
    try { localStorage.setItem('ccr_google_account_email', currentProfile.email) } catch { /* storage may be unavailable */ }
  }
  // Keep authentication/bridge startup independent from Drive folder and
  // Sheets initialization. Data APIs will discover/create resources lazily.
  // A temporary Drive failure during refresh must not prevent the page bridge.
  return currentProfile
}

export async function signOutGoogle() {
  const token = accessToken
  try { localStorage.removeItem('ccr_google_account_email') } catch { /* storage may be unavailable */ }
  clearCachedAccessToken()
  accessToken = null
  currentProfile = null
  rootFolderId = null
  spreadsheetId = null
  spreadsheetReady = false
  imageFolderId = null
  imageObjectUrls.forEach(url => URL.revokeObjectURL(url))
  imageObjectUrls.clear()
  resolvedImageUrlCache.clear()
  if (token && window.google?.accounts?.oauth2?.revoke) {
    await new Promise(resolve => window.google.accounts.oauth2.revoke(token, () => resolve()))
  }
}

function isDataImage(value) {
  return typeof value === 'string' && /^data:image\//i.test(value)
}

function dataUrlToBlob(dataUrl) {
  const [header, encoded] = dataUrl.split(',', 2)
  const mime = header.match(/data:([^;]+)/)?.[1] || 'image/jpeg'
  const binary = atob(encoded)
  const bytes = new Uint8Array(binary.length)
  for (let i = 0; i < binary.length; i += 1) bytes[i] = binary.charCodeAt(i)
  return new Blob([bytes], { type: mime })
}

function extensionFor(blob) {
  const type = blob.type.toLowerCase()
  if (type.includes('png')) return 'png'
  if (type.includes('webp')) return 'webp'
  if (type.includes('gif')) return 'gif'
  return 'jpg'
}

async function uploadImage(dataUrl, characterId, index) {
  const folderId = await ensureImageFolder()
  const blob = dataUrlToBlob(dataUrl)
  const name = `${String(characterId).replace(/[^a-zA-Z0-9_-]/g, '_')}-${Date.now()}-${index}.${extensionFor(blob)}`
  const boundary = `character-room-${Date.now()}-${Math.random().toString(16).slice(2)}`
  const metadata = {
    name,
    mimeType: blob.type || 'image/jpeg',
    parents: [folderId],
    appProperties: { [APP_PROPERTY_KEY]: 'image' },
  }
  const body = new Blob([
    `--${boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n`,
    JSON.stringify(metadata),
    `\r\n--${boundary}\r\nContent-Type: ${blob.type || 'image/jpeg'}\r\n\r\n`,
    blob,
    `\r\n--${boundary}--`,
  ])
  const uploaded = await apiFetch(`${DRIVE_UPLOAD_API}/files?uploadType=multipart&fields=id,name,parents`, {
    method: 'POST',
    headers: { 'Content-Type': `multipart/related; boundary=${boundary}` },
    body,
  })
  if (!uploaded?.id) throw new Error(`圖片「${name}」上傳後沒有取得檔案 ID。`)
  return `drive://${uploaded.id}`
}

async function resolveImage(value) {
  if (typeof value !== 'string' || !value.startsWith('drive://')) return value
  const id = value.slice('drive://'.length)
  const key = getImageCacheKey(id)

  // 同一個登入階段先重用記憶體中的 Object URL；重新進入頁面時則讀取 IndexedDB。
  const memoryUrl = resolvedImageUrlCache.get(key)
  if (memoryUrl) return memoryUrl

  let blob = await readCachedImageBlob(id)
  if (!blob) {
    const response = await apiFetch(`${DRIVE_API}/files/${encodeURIComponent(id)}?alt=media`)
    blob = await response.blob()
    // 圖片下載成功才存進本機快取。快取失敗不會影響雲端讀取或圖片顯示。
    await storeCachedImageBlob(id, blob)
  }
  const url = URL.createObjectURL(blob)
  imageObjectUrls.add(url)
  resolvedImageUrlCache.set(key, url)
  return url
}

export async function resolveDriveImage(value) {
  return resolveImage(value)
}

function extractDriveFileId(value) {
  const raw = String(value || '').trim()
  if (!raw) return ''
  try {
    const url = new URL(raw)
    if (!['docs.google.com', 'drive.google.com'].includes(url.hostname.toLowerCase())) return ''
    const pathMatch = url.pathname.match(/\/d\/([a-zA-Z0-9_-]+)/)
    return pathMatch?.[1] || url.searchParams.get('id') || ''
  } catch { return '' }
}

export async function getDriveFileInfo(value) {
  const id = extractDriveFileId(value)
  if (!id) throw new Error('這不是可辨識的 Google 文件／試算表連結。')
  const file = await apiFetch(`${DRIVE_API}/files/${encodeURIComponent(id)}?fields=id,name,mimeType,webViewLink,trashed`)
  if (file?.trashed) throw new Error('這個 Google 文件已移至垃圾桶。')
  if (!String(file?.name || '').trim()) throw new Error('Google Drive API 沒有回傳文件名稱，請確認檔案權限與 API 回應。')
  return { id: file.id, name: file.name, mimeType: file.mimeType || '', url: file.webViewLink || String(value).trim() }
}

const CATEGORY_FIELDS = {
  basic: ['id', 'legacyId', 'name', 'alias', 'work', 'type', 'system', 'occupation', 'age', 'gender', 'player', 'nationality', 'birthplace', 'residence', 'sourceUrl', 'sourceSpreadsheetUrl', 'documentLinks', 'status', 'favorite', 'tags', 'notes'],
  // 屬性與技能一起寫入 skills_json；讀取整列時不必多拆一欄 JSON。
  attributes: [],
  skills: ['attributes', 'skills'],
  // 背景故事、經歷與持有物品／武器一起寫入 story_json；Google Sheets 每列本來就整列讀取，拆欄沒有讀取效益。
  story: ['description', 'backstory', 'personality', 'beliefs', 'importantPeople', 'importantPlaces', 'injuries', 'phobias', 'possessions', 'treasuredPossessions', 'story', 'history', 'items', 'weapons', 'weapon', 'equipment', 'inventory', 'cash', 'money', 'currency', 'belongings', 'carriedItems', 'itemsAndWeapons', 'items_weapons'],
  items: [],
  images: ['images', 'imageUrl', 'imageUrls', 'photos', 'gallery'],
}
const isIsoTimestamp = value => typeof value === 'string' && /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}/.test(value)

// Preserve ordinary Google Sheets source links and related document links. Remove only duplicate raw cell dumps; known oversized character-card source URLs are cleaned below.
// Keep meaningful fields, including unknown/custom fields and the parsed raw character object.
function cleanForStorage(value, key = '') {
  if (/^(rawSourceCells|raw_source_cells|_cloudImageMap)$/i.test(key)) return undefined
  if (typeof value === 'string') {
    // Remove this known oversized character-card URL even if it was embedded in raw JSON text.
    const withoutSourceLink = value.replace(/https?:\/\/character\.hktrpg\.com[^\s\"'<>]*/gi, '')
    const trimmed = withoutSourceLink.trim()
    if (/^https?:\/\/\S+$/i.test(trimmed)) {
      try {
        const parsed = new URL(trimmed)
        if (parsed.hostname.toLowerCase() === 'character.hktrpg.com') return undefined
      } catch { /* retain malformed URL-like text as ordinary text */ }
    }
    return withoutSourceLink
  }
  if (Array.isArray(value)) return value.map(item => cleanForStorage(item)).filter(item => item !== undefined)
  if (value && typeof value === 'object') {
    const result = {}
    for (const [childKey, childValue] of Object.entries(value)) {
      const cleaned = cleanForStorage(childValue, childKey)
      if (cleaned !== undefined) result[childKey] = cleaned
    }
    return result
  }
  return value
}

function partitionCharacter(character) {
  const cleaned = cleanForStorage(character) || {}
  const parts = { basic: {}, attributesSkills: {}, storyItems: {}, extra: {}, images: {} }
  const assigned = new Set()
  for (const [category, fields] of Object.entries(CATEGORY_FIELDS)) {
    const partKey = category === 'basic' ? 'basic' : category === 'attributes' || category === 'skills' ? 'attributesSkills' : category === 'story' || category === 'items' ? 'storyItems' : category
    for (const field of fields) {
      if (Object.prototype.hasOwnProperty.call(cleaned, field)) {
        parts[partKey][field] = cleaned[field]
        assigned.add(field)
      }
    }
  }
  for (const [key, value] of Object.entries(cleaned)) {
    if (assigned.has(key) || key === 'rawSourceCells' || key === '_cloudImageMap' || key === 'createdAt' || key === 'updatedAt' || key === 'cloudDbId') continue
    if (/(image|portrait|photo|gallery)/i.test(key)) parts.images[key] = value
    else parts.extra[key] = value
  }
  return [parts.basic, parts.attributesSkills, parts.storyItems, parts.extra, parts.images].map(part => JSON.stringify(part))
}

function combineCategoryCells(row) {
  const parsed = {}
  const invalid = {}
  const newSchema = isIsoTimestamp(String(row[7] || ''))
  const layout = newSchema
    ? [{ name: 'basic', index: 2 }, { name: 'attributesSkills', index: 3 }, { name: 'storyItems', index: 4 }, { name: 'extra', index: 5 }, { name: 'images', index: 6 }]
    : [{ name: 'basic', index: 2 }, { name: 'attributes', index: 3 }, { name: 'skills', index: 4 }, { name: 'story', index: 5 }, { name: 'items', index: 6 }, { name: 'extra', index: 7 }, { name: 'images', index: 8 }]
  for (const { name, index } of layout) {
    const raw = String(row[index] || '')
    if (!raw) { parsed[name] = {}; continue }
    try {
      const value = JSON.parse(raw)
      parsed[name] = value && typeof value === 'object' && !Array.isArray(value) ? value : {}
    } catch {
      parsed[name] = {}
      invalid[`${name}_json_unparsed`] = raw
    }
  }
  const combined = { ...parsed.basic, ...parsed.attributes, ...parsed.skills, ...parsed.attributesSkills, ...parsed.story, ...parsed.items, ...parsed.storyItems, ...parsed.extra, ...parsed.images }
  if (Object.keys(invalid).length) combined._unparsedCloudColumns = invalid
  return combined
}

async function prepareCharacter(character) {
  const copy = structuredClone(character || {})
  // 新資料庫只使用 images；不再讀取或轉換 portraitUrl / originalImageUrl。
  const currentImages = Array.isArray(copy.images) ? copy.images : []
  copy.images = [...new Set(currentImages.filter(value => typeof value === 'string' && value.trim()))]
  delete copy.portraitUrl
  delete copy.originalImageUrl
  const legacyId = String(copy.id || copy.legacyId || `CHR-${Date.now()}`)
  copy.legacyId = legacyId
  const imageMap = copy._cloudImageMap || {}
  // 同一個 data URL 在本次儲存中只上傳一次。
  const pendingImageUploads = new Map()
  const preserveOrUpload = async (value, index) => {
    if (typeof value !== 'string') return value
    if (imageMap[value]) return `drive://${imageMap[value].replace(/^drive:\/\//, '')}`
    if (value.startsWith('drive://')) return value
    if (isDataImage(value)) {
      if (!pendingImageUploads.has(value)) pendingImageUploads.set(value, uploadImage(value, legacyId, index))
      return pendingImageUploads.get(value)
    }
    return value
  }
  // images 是唯一正式圖片欄位；先去除重複連結再上傳。
  const sourceImages = Array.isArray(copy.images) ? copy.images : []
  const uniqueImages = []
  const seenImageValues = new Set()
  for (const image of sourceImages) {
    const key = typeof image === 'string' ? image.trim() : image
    if (!key || seenImageValues.has(key)) continue
    seenImageValues.add(key)
    uniqueImages.push(image)
  }
  copy.images = await Promise.all(uniqueImages.map((image, index) => preserveOrUpload(image, index)))
  delete copy._cloudImageMap
  return copy
}

async function hydrateCharacter(row) {
  const character = { ...(row.content || {}) }
  // 只帶入雲端圖片 ID，不在開啟角色頁時一次下載全部圖片；畫面顯示時會按需讀取本機快取。
  character.images = [...new Set((Array.isArray(character.images) ? character.images : []).filter(value => typeof value === 'string' && value.trim()))]
  delete character.portraitUrl
  delete character.originalImageUrl
  character.id = character.legacyId || row.id
  character.cloudDbId = row.rowNumber
  character.name = character.name || row.title || '未命名角色'
  // 儲存時沿用既有 Drive ID；不因為使用本機圖片快取而重新上傳。
  const imageMap = {}
  character.images.forEach(value => {
    if (typeof value === 'string' && value.startsWith('drive://')) imageMap[value] = value.slice('drive://'.length)
  })
  character._cloudImageMap = imageMap
  return character
}

async function getDefaultSheetId() {
  const id = await ensureSpreadsheet()
  const metadata = await apiFetch(`${SHEETS_API}/${id}?fields=sheets(properties(sheetId,title))`)
  const sheet = (metadata.sheets || []).find(item => item.properties?.title === SHEET_NAME)
  if (!sheet) throw new Error(`找不到試算表工作表「${SHEET_NAME}」。`)
  return sheet.properties.sheetId
}

async function readRows() {
  const id = await ensureSpreadsheet()
  const result = await apiFetch(`${SHEETS_API}/${id}/values/${encodeSheetRange(sheetRange('A1:AA'))}`)
  const values = result.values || []
  return values.slice(1).map((row, index) => {
    let content = {}
    let updatedAt = ''
    let createdAt = ''
    if (isIsoTimestamp(String(row[7] || ''))) {
      content = combineCategoryCells(row)
      updatedAt = row[7] || ''
      createdAt = row[8] || ''
    } else if (isIsoTimestamp(String(row[9] || ''))) {
      // 相容舊版七個 JSON 欄位的格式。
      content = combineCategoryCells(row)
      updatedAt = row[9] || ''
      createdAt = row[10] || ''
    } else if (isIsoTimestamp(String(row[26] || ''))) {
      const jsonText = row.slice(2, 26).join('') || '{}'
      try { content = JSON.parse(jsonText) } catch { content = {} }
      updatedAt = row[26] || ''
    } else if (isIsoTimestamp(String(row[3] || ''))) {
      try { content = JSON.parse(String(row[2] || '{}')) } catch { content = {} }
      updatedAt = row[3] || ''
    } else {
      try { content = JSON.parse(String(row[2] || '{}')) } catch { content = {} }
    }
    return {
      rowNumber: index + 2,
      id: String(row[0] || ''),
      title: row[1] || '未命名角色',
      content: { ...(cleanForStorage(content) || {}), ...(createdAt ? { createdAt } : {}), ...(updatedAt ? { updatedAt } : {}) },
      updatedAt,
    }
  }).filter(row => row.id)
}

export async function listCharacters(options = {}) {
  await ensureSpreadsheet()
  const rows = await readRows()
  const hydrateId = String(options?.hydrateId || '')
  // 清單只讀取文字與 Drive ID；圖片縮圖由 legacy 畫面依可見範圍按需載入，Blob 會持久快取於 IndexedDB。
  return Promise.all(rows.map(row => {
    if (hydrateId && (row.id === hydrateId || row.content?.legacyId === hydrateId || row.content?.id === hydrateId)) return hydrateCharacter(row)
    const character = { ...(row.content || {}) }
    character.id = character.legacyId || row.id
    character.cloudDbId = row.rowNumber
    character.name = character.name || row.title || '未命名角色'
    return character
  }))
}

async function claimReusableDeletedRow(id) {
  const range = `${DELETED_ROWS_SHEET_NAME}!A1:E`
  const result = await apiFetch(`${SHEETS_API}/${id}/values/${encodeSheetRange(range)}`)
  const rows = result.values || []
  for (let i = 1; i < rows.length; i++) {
    const row = rows[i] || []
    const originalRow = Number(row[1])
    const status = String(row[4] || '').trim().toLowerCase()
    if (originalRow >= 2 && !status) return originalRow
  }
  return 0
}

async function removeDeletedRowRecord(id, originalRow) {
  const result = await apiFetch(`${SHEETS_API}/${id}/values/${encodeSheetRange(`${DELETED_ROWS_SHEET_NAME}!A1:E`)}`)
  const rows = result.values || []
  const index = rows.findIndex((row, i) => i > 0 && Number(row?.[1]) === Number(originalRow))
  if (index < 1) return
  const metadata = await apiFetch(`${SHEETS_API}/${id}?fields=sheets(properties(sheetId,title))`)
  const tab = (metadata.sheets || []).find(item => item.properties?.title === DELETED_ROWS_SHEET_NAME)
  if (!tab) return
  await apiFetch(`${SHEETS_API}/${id}:batchUpdate`, {
    method: 'POST', headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ requests: [{ deleteDimension: { range: { sheetId: tab.properties.sheetId, dimension: 'ROWS', startIndex: index, endIndex: index + 1 } } }] }),
  })
}
async function saveOne(character) {
  const prepared = await prepareCharacter(character)
  const forceAppend = !!prepared._forceAppend
  delete prepared._forceAppend
  const legacyId = String(prepared.legacyId || prepared.id || `CHR-${Date.now()}`)
  const id = await ensureSpreadsheet()
  const categories = partitionCharacter(prepared)
  const categoryNames = ['basic_info_json', 'attributes_skills_json', 'story_items_json', 'extra_json', 'images_json']
  const oversized = categories.findIndex(value => value.length > 49000)
  if (oversized >= 0) throw new Error(`角色「${prepared.name || '未命名角色'}」的「${categoryNames[oversized]}」有 ${categories[oversized].length.toLocaleString()} 個字元，接近 Google Sheets 每格 50,000 字元上限。這次尚未寫入角色資料。`)
  const createdAt = String(prepared.createdAt || new Date().toISOString())
  const now = new Date().toISOString()
  const values = [[legacyId, String(prepared.name || '未命名角色'), ...categories, now, createdAt, ...Array(18).fill('')]]
  let rowNumber = Number(prepared.cloudDbId) || 0
  let existing = null
  let writeResult
  try {
    if (rowNumber >= 2) {
      const oldRange = sheetRange(`A${rowNumber}:AA${rowNumber}`)
      const oldResult = await apiFetch(`${SHEETS_API}/${id}/values/${encodeSheetRange(oldRange)}`)
      const oldValues = oldResult.values?.[0] || []
      if (String(oldValues[0] || '') === legacyId) {
        existing = { rowNumber, id: String(oldValues[0]), title: oldValues[1] || '', content: cleanForStorage(combineCategoryCells(oldValues)) || {}, _rawValues: oldValues }
      } else rowNumber = 0
    }
    if (existing) {
      const oldRowValues = existing._rawValues || []
      const isNewSchema = isIsoTimestamp(String(oldRowValues[7] || ''))
      const oldCreatedAt = isNewSchema ? String(oldRowValues[8] || createdAt) : String(oldRowValues[10] || existing.content?.createdAt || createdAt)
      const oldUpdatedAt = isNewSchema ? String(oldRowValues[7] || '') : String(oldRowValues[9] || existing.content?.updatedAt || '')
      const comparable = value => {
        const copy = { ...(cleanForStorage(value) || {}) }
        for (const key of ['updatedAt', 'createdAt', 'cloudDbId', '_cloudImageMap']) delete copy[key]
        const sort = v => Array.isArray(v) ? v.map(sort) : v && typeof v === 'object' ? Object.fromEntries(Object.keys(v).sort().map(k => [k, sort(v[k])])) : v
        return JSON.stringify(sort(copy))
      }
      const contentChanged = comparable(existing.content) !== comparable(prepared)
      values[0][7] = contentChanged ? now : (oldUpdatedAt || now)
      values[0][8] = oldCreatedAt
      if (!isNewSchema) {
        // 舊格式在編輯時遷移成合併欄位格式，保留建立日期與未變更時的更新日期。
        writeResult = await apiFetch(`${SHEETS_API}/${id}/values/${encodeSheetRange(sheetRange(`A${rowNumber}:AA${rowNumber}`))}?valueInputOption=RAW`, {
          method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ values }),
        })
      } else {
        const columnLetters = ['B', 'C', 'D', 'E', 'F', 'G', 'H']
        const changedData = []
        for (let index = 1; index <= 6; index++) {
          if (String(values[0][index] ?? '') !== String(oldRowValues[index] ?? '')) changedData.push({ range: sheetRange(`${columnLetters[index - 1]}${rowNumber}`), values: [[values[0][index]]] })
        }
        if (contentChanged) changedData.push({ range: sheetRange(`H${rowNumber}`), values: [[values[0][7]]] })
        if (changedData.length) {
          writeResult = await apiFetch(`${SHEETS_API}/${id}/values:batchUpdate`, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ valueInputOption: 'RAW', data: changedData }) })
        } else writeResult = { updates: { updatedRows: 0, updatedRange: `${SHEET_NAME}!A${rowNumber}:I${rowNumber}` } }
      }
    } else {
      rowNumber = forceAppend ? 0 : await claimReusableDeletedRow(id)
      if (rowNumber >= 2) {
        writeResult = await apiFetch(`${SHEETS_API}/${id}/values/${encodeSheetRange(sheetRange(`A${rowNumber}:AA${rowNumber}`))}?valueInputOption=RAW`, {
          method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ values }),
        })
      } else {
        writeResult = await apiFetch(`${SHEETS_API}/${id}/values/${encodeSheetRange(sheetRange('A:AA'))}:append?valueInputOption=RAW&insertDataOption=INSERT_ROWS`, {
          method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ values }),
        })
        const updatedRange = String(writeResult?.updates?.updatedRange || '')
        const match = updatedRange.match(/![A-Z]+(\d+):/i)
        rowNumber = match ? Number(match[1]) : 0
      }
      if (!rowNumber || (Number(writeResult?.updates?.updatedRows || 0) < 1 && !writeResult?.updatedRange)) throw new Error('Google Sheets 未回傳有效的新增資料列，請重新載入角色清單確認是否已新增，避免重複點擊再次建立。')
    }
  } catch (error) {
    throw new Error(`Google 試算表寫入失敗。圖片可能已上傳，但角色文字尚未儲存。${error?.message ? ` Google API 回覆：${error.message}` : ''}`)
  }
  const noContentChange = !!existing && isIsoTimestamp(String(existing._rawValues?.[7] || '')) && values[0].slice(0, 7).every((value, index) => String(value ?? '') === String(existing._rawValues?.[index] ?? ''))
  const verifyRange = sheetRange(`A${rowNumber}:I${rowNumber}`)
  const verifyResult = noContentChange ? { values: [existing._rawValues] } : await apiFetch(`${SHEETS_API}/${id}/values/${encodeSheetRange(verifyRange)}`)
  const verifiedValues = verifyResult.values?.[0] || []
  if (String(verifiedValues[0] || '') !== legacyId) {
    const targetUrl = `https://docs.google.com/spreadsheets/d/${id}/edit`
    throw new Error(`Google API 回報寫入範圍「${writeResult?.updates?.updatedRange || '未知範圍'}」，但重新讀取時找不到角色 ID「${legacyId}」。本次實際使用的試算表是：${targetUrl}，分頁「${SHEET_NAME}」。`)
  }
  if (!existing && !forceAppend && rowNumber >= 2) await removeDeletedRowRecord(id, rowNumber)
  const confirmed = { rowNumber, id: legacyId, title: verifiedValues[1] || '未命名角色', content: cleanForStorage(combineCategoryCells(verifiedValues)) || {}, updatedAt: verifiedValues[7] || '' }
  if (!confirmed.content || Object.keys(confirmed.content).length === 0) throw new Error(`試算表中找到角色 ID「${legacyId}」，但角色 JSON 分類欄位是空的。`)
  let imageCleanupWarning = ''
  if (existing) {
    const previousImageIds = collectDriveImageIds(existing.content)
    const currentImageIds = collectDriveImageIds(confirmed.content)
    const removableImageIds = [...previousImageIds].filter(fileId => !currentImageIds.has(fileId))
    const cleanupResults = await Promise.allSettled(removableImageIds.map(fileId => apiFetch(`${DRIVE_API}/files/${encodeURIComponent(fileId)}`, { method: 'DELETE' })))
    await Promise.all(removableImageIds.map(fileId => deleteCachedImageBlob(fileId)))
    const failures = cleanupResults.filter(result => result.status === 'rejected')
    if (failures.length) imageCleanupWarning = `角色資料已保存，但有 ${failures.length} 張已移除的圖片未能從 Google Drive 刪除。請確認 Drive 權限。`
  }
  const savedCharacter = { ...prepared, id: prepared.legacyId || legacyId, cloudDbId: rowNumber, name: prepared.name || confirmed.title, createdAt: prepared.createdAt || existing?.content?.createdAt || createdAt, updatedAt: confirmed.updatedAt }
  return { ok: true, id: legacyId, character: savedCharacter, ...(imageCleanupWarning ? { warning: imageCleanupWarning } : {}) }
}

function collectDriveImageIds(value, ids = new Set()) {
  if (typeof value === 'string') {
    const match = value.match(/^drive:\/\/([^\s"'<>\],}]+)/)
    if (match) ids.add(match[1])
  } else if (Array.isArray(value)) {
    value.forEach(item => collectDriveImageIds(item, ids))
  } else if (value && typeof value === 'object') {
    Object.values(value).forEach(item => collectDriveImageIds(item, ids))
  }
  return ids
}

async function deleteCharacterImages(deletedRow) {
  // 新資料庫不跨角色共用圖片，因此刪除角色時可直接清理該角色引用的圖片。
  // 多張圖片並行刪除，避免逐張等待網路回應；失敗仍會回報，不會假裝已刪除。
  const candidateIds = [...collectDriveImageIds(deletedRow?.content)]
  if (!candidateIds.length) return { deleted: 0, warning: '' }
  const results = await Promise.allSettled(candidateIds.map(async fileId => {
    try {
      return await apiFetch(`${DRIVE_API}/files/${encodeURIComponent(fileId)}`, { method: 'DELETE' })
    } finally {
      // 即使 Drive 刪除要求失敗，角色已從清單移除，也不要繼續保留未引用的預覽快取。
      await deleteCachedImageBlob(fileId)
    }
  }))
  const deleted = results.filter(result => result.status === 'fulfilled').length
  const failures = results.length - deleted
  return {
    deleted,
    warning: failures ? `角色已刪除，但有 ${failures} 張圖片未能從 Google Drive 刪除。可稍後手動清理。` : '',
  }
}

export async function syncCharacters(action, payload, currentCharacters = []) {
  await ensureSpreadsheet()
  if (action === 'delete') {
    const legacyId = String(payload?.id || '')
    // 清單中的 cloudDbId 是實際資料列，優先使用它；只有缺少列號時才退回掃描。
    const localMatch = currentCharacters.find(item => String(item.id) === legacyId || String(item.legacyId || '') === legacyId)
    let rowNumber = Number(localMatch?.cloudDbId) || 0
    let row = null
    if (rowNumber >= 2) {
      const range = sheetRange(`A${rowNumber}:K${rowNumber}`)
      const result = await apiFetch(`${SHEETS_API}/${spreadsheetId}/values/${encodeSheetRange(range)}`)
      const values = result.values?.[0] || []
      if (String(values[0] || '') === legacyId) {
        row = { rowNumber, id: legacyId, title: values[1] || '', content: { ...(cleanForStorage(combineCategoryCells(values)) || {}), ...((isIsoTimestamp(String(values[7] || '')) ? values[8] : values[10]) ? { createdAt: isIsoTimestamp(String(values[7] || '')) ? values[8] : values[10] } : {}), ...((isIsoTimestamp(String(values[7] || '')) ? values[7] : values[9]) ? { updatedAt: isIsoTimestamp(String(values[7] || '')) ? values[7] : values[9] } : {}) } }
      }
    }
    if (!row) {
      const rows = await readRows()
      row = rows.find(item => item.id === legacyId || item.content?.legacyId === legacyId || item.content?.id === legacyId)
    }
    if (!row) return { ok: true, deletedImages: 0 }
    // 先將完整角色資料與原列號放入回收桶、另記錄刪除列號，再清空角色列。
    // 圖片保留至回收桶清理期限，避免回收期間角色圖片失效。
    const deletedAt = new Date().toISOString()
    await appendAuxRow(RECYCLE_SHEET_NAME, [deletedAt, row.rowNumber, row.id, row.title,
      JSON.stringify({ ...(row.content || {}), id: row.id, name: row.title, cloudDbId: row.rowNumber }),
      row.content?.createdAt || '', row.content?.updatedAt || deletedAt, ''])
    await appendAuxRow(DELETED_ROWS_SHEET_NAME, [deletedAt, row.rowNumber, row.id, row.title, ''])
    // 清空該列而非刪除整個 row，避免其餘角色的 cloudDbId 全部位移。
    const clearRange = sheetRange(`A${row.rowNumber}:AA${row.rowNumber}`)
    await apiFetch(`${SHEETS_API}/${spreadsheetId}/values/${encodeSheetRange(clearRange)}:clear`, {
      method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({}),
    })
    return { ok: true, deletedImages: 0, warning: '角色已移至回收桶；圖片保留以供復原。' }
  }
  if (action === 'listRecycleBin') {
    await pruneExpiredRecycleRows(spreadsheetId)
    const result = await apiFetch(`${SHEETS_API}/${spreadsheetId}/values/${encodeSheetRange(`${RECYCLE_SHEET_NAME}!A1:H`)}`)
    const rows = result.values || []
    return rows.slice(1).map((row, index) => {
      let character = {}
      try { character = JSON.parse(String(row[4] || '{}')) } catch { character = {} }
      return { recycleRowNumber: index + 2, deletedAt: String(row[0] || ''), originalRow: Number(row[1] || 0), id: String(row[2] || ''), title: String(row[3] || character.name || '未命名角色'), character }
    }).filter(item => item.id)
  }
  if (action === 'permanentDelete') {
    const wantedId = String(payload?.id || '')
    const recycleRowNumber = Number(payload?.recycleRowNumber) || 0
    const result = await apiFetch(`${SHEETS_API}/${spreadsheetId}/values/${encodeSheetRange(`${RECYCLE_SHEET_NAME}!A1:H`)}`)
    const rows = result.values || []
    let index = -1, row = null
    for (let i = 1; i < rows.length; i++) {
      const candidate = rows[i] || []
      if (recycleRowNumber && i + 1 !== recycleRowNumber) continue
      if (wantedId && String(candidate[2] || '') !== wantedId) continue
      index = i; row = candidate; break
    }
    if (index < 1 || !row) throw new Error('回收桶中找不到要永久刪除的角色。')
    let content = {}
    try { content = JSON.parse(String(row[4] || '{}')) } catch { /* still remove damaged entry */ }
    const cleanup = await deleteCharacterImages({ content })
    const metadata = await apiFetch(`${SHEETS_API}/${spreadsheetId}?fields=sheets(properties(sheetId,title))`)
    const tab = (metadata.sheets || []).find(item => item.properties?.title === RECYCLE_SHEET_NAME)
    if (tab) await apiFetch(`${SHEETS_API}/${spreadsheetId}:batchUpdate`, {
      method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ requests: [{ deleteDimension: { range: { sheetId: tab.properties.sheetId, dimension: 'ROWS', startIndex: index, endIndex: index + 1 } } }] }),
    })
    return { ok: true, deletedImages: cleanup.deleted, warning: cleanup.warning || '已永久刪除回收桶資料與其圖片。' }
  }
  if (action === 'restore') {
    const recycleRowNumber = Number(payload?.recycleRowNumber) || 0
    const wantedId = String(payload?.id || '')
    const result = await apiFetch(`${SHEETS_API}/${spreadsheetId}/values/${encodeSheetRange(`${RECYCLE_SHEET_NAME}!A1:H`)}`)
    const rows = result.values || []
    let index = -1
    for (let i = 1; i < rows.length; i++) {
      const row = rows[i] || []
      if (recycleRowNumber && i + 1 !== recycleRowNumber) continue
      if (wantedId && String(row[2] || '') !== wantedId) continue
      if (String(row[7] || '').trim().toLowerCase() === 'restored') continue
      index = i; break
    }
    if (index < 1) throw new Error('回收桶中找不到要復原的角色，或該角色已經復原。')
    const recycleRow = rows[index] || []
    let restored
    try { restored = JSON.parse(String(recycleRow[4] || '{}')) } catch { throw new Error('回收桶內的角色 JSON 損壞，無法安全復原。') }
    restored.id = restored.legacyId || recycleRow[2]
    restored.name = restored.name || recycleRow[3] || '未命名角色'
    delete restored.cloudDbId
    restored._forceAppend = true
    const saved = await saveOne(restored)
    const metadata = await apiFetch(`${SHEETS_API}/${spreadsheetId}?fields=sheets(properties(sheetId,title))`)
    const tab = (metadata.sheets || []).find(item => item.properties?.title === RECYCLE_SHEET_NAME)
    if (tab) await apiFetch(`${SHEETS_API}/${spreadsheetId}:batchUpdate`, {
      method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ requests: [{ deleteDimension: { range: { sheetId: tab.properties.sheetId, dimension: 'ROWS', startIndex: index, endIndex: index + 1 } } }] }),
    })
    return { ok: true, restored: saved.character, warning: '角色已復原至角色清單底部。' }
  }
  if (action === 'import' && Array.isArray(payload)) {
    const results = []
    for (const character of payload) results.push(await saveOne(character))
    return { ok: true, count: results.length }
  }
  const character = payload?.name ? payload : currentCharacters.find(item => String(item.id) === String(payload?.id))
  if (!character) throw new Error('找不到要同步的角色資料，請重新開啟角色編輯頁。')
  return saveOne(character)
}
