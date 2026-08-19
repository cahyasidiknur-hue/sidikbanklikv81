/**
 * Server-side Google Sheets bridge for authoritative banking transaction logs.
 *
 * v9.2.28: transfer logging is performed from the server after the database
 * transaction is committed, then retried on transient logger failures. The
 * Apps Script logger de-duplicates by reference/direction/account, so a retry
 * cannot create duplicate MUTASI rows.
 */

type TransferLogPayload = {
  reference: string
  type: 'TRANSFER'
  fromAccount: string
  toAccount: string
  amount: number
  balance: number
  toBalance?: number | null
  status: string
  fee: number
  description?: string
  transferType: string
  bankCode?: string
  method?: string
}

type TransferLogResult = {
  success: boolean
  status?: number
  error?: string
}

function getGoogleScriptUrl(): string {
  return String(process.env.GOOGLE_SCRIPT_URL || '')
    .trim()
    .replace(/^['"]|['"]$/g, '')
    .replace(/^GOOGLE_SCRIPT_URL\s*=\s*/i, '')
    .trim()
}

function isValidGoogleScriptUrl(url: string): boolean {
  return /^https:\/\/script\.google\.com\/macros\/s\/[^/]+\/exec(?:\?.*)?$/.test(url)
}

function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms))
}


export type GoogleServiceStatus = {
  success: boolean
  serviceCode?: string
  service?: string
  status?: string
  enabled?: boolean
  message?: string
  error?: string
}

/** Read the authoritative SERVICE STATUS from Google Apps Script.
 * Used BEFORE a transfer is committed so Google Sheet maintenance cannot be
 * bypassed by the Netlify database transaction path.
 */
export async function getGoogleServiceStatus(serviceCode: string): Promise<GoogleServiceStatus> {
  const base = getGoogleScriptUrl()
  if (!base) return { success: false, error: 'GOOGLE_SCRIPT_URL not configured' }
  if (!isValidGoogleScriptUrl(base)) return { success: false, error: 'Invalid GOOGLE_SCRIPT_URL' }

  try {
    const url = new URL(base)
    url.searchParams.set('action', 'service-status')
    url.searchParams.set('_ts', String(Date.now()))
    const controller = new AbortController()
    const timer = setTimeout(() => controller.abort(), 5000)
    try {
      const response = await fetch(url, { method: 'GET', cache: 'no-store', headers: { 'Accept': 'application/json', 'Cache-Control': 'no-cache' }, signal: controller.signal })
      const text = await response.text()
      let payload: any = {}
      try { payload = JSON.parse(text) } catch { payload = {} }
      if (!response.ok || payload?.success === false) {
        return { success: false, error: String(payload?.error || text || `HTTP ${response.status}`) }
      }
      const wanted = String(serviceCode || '').trim().toUpperCase()
      const services = Array.isArray(payload?.services) ? payload.services : []
      const found = services.find((item: any) => String(item?.code || '').trim().toUpperCase() === wanted)
      if (!found) return { success: false, error: `Service ${wanted} tidak ditemukan di Google Sheet` }
      return {
        success: true,
        serviceCode: wanted,
        service: String(found.service || wanted),
        status: String(found.status || 'NORMAL').toUpperCase(),
        enabled: ['TRUE', '1', 'YES', 'ON', 'ENABLED'].includes(String(found.enabled).trim().toUpperCase()),
        message: String(found.message || 'Layanan tersedia'),
      }
    } finally {
      clearTimeout(timer)
    }
  } catch (error) {
    return { success: false, error: String(error) }
  }
}


export async function getAllGoogleServiceStatuses(): Promise<Record<string, GoogleServiceStatus>> {
  const base = getGoogleScriptUrl()
  if (!base) throw new Error('GOOGLE_SCRIPT_URL not configured')
  if (!isValidGoogleScriptUrl(base)) throw new Error('Invalid GOOGLE_SCRIPT_URL')
  const url = new URL(base)
  url.searchParams.set('action', 'service-status')
  url.searchParams.set('_ts', String(Date.now()))
  const response = await fetch(url, { method: 'GET', cache: 'no-store', headers: { Accept: 'application/json', 'Cache-Control': 'no-cache' } })
  const payload: any = await response.json().catch(() => ({}))
  if (!response.ok || payload?.success === false) throw new Error(String(payload?.error || `HTTP ${response.status}`))
  const map: Record<string, GoogleServiceStatus> = {}
  for (const item of Array.isArray(payload?.services) ? payload.services : []) {
    const code = String(item?.code || '').trim().toUpperCase()
    if (code !== 'BI_FAST') continue
    const status = String(item?.status || 'UNKNOWN').trim().toUpperCase()
    map[code] = {
      success: true,
      serviceCode: code,
      service: String(item?.service || code),
      status,
      enabled: ['TRUE','1','YES','ON','ENABLED'].includes(String(item?.enabled).trim().toUpperCase()),
      message: String(item?.message || 'Layanan tersedia'),
    }
  }
  return map
}

export async function logTransferToGoogleSheet(
  data: TransferLogPayload,
): Promise<TransferLogResult> {
  const url = getGoogleScriptUrl()
  if (!url) {
    console.warn('[Google Sheets][TRANSFER] skipped: GOOGLE_SCRIPT_URL is not configured')
    return { success: false, error: 'GOOGLE_SCRIPT_URL not configured' }
  }

  if (!isValidGoogleScriptUrl(url)) {
    console.error('[Google Sheets][TRANSFER] invalid GOOGLE_SCRIPT_URL')
    return { success: false, error: 'Invalid GOOGLE_SCRIPT_URL' }
  }

  const payload = {
    ...data,
    event: 'TRANSFER',
    type: 'TRANSFER',
    createdAt: new Date().toISOString(),
    source: 'SIDIKBank-v9.2.28',
  }

  let lastError = ''

  for (let attempt = 0; attempt < 5; attempt++) {
    try {
      const response = await fetch(url, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(payload),
      })
      const text = await response.text()

      let result: any = {}
      try { result = JSON.parse(text) } catch { result = { raw: text } }

      const success = response.ok && result?.success !== false
      if (success) {
        console.log('[Google Sheets][TRANSFER] stored', {
          reference: data.reference,
          status: data.status,
          attempt: attempt + 1,
        })
        return { success: true, status: response.status }
      }

      lastError = String(
        result?.error ||
        result?.googleResponse?.error ||
        result?.googleResponse ||
        text ||
        `HTTP ${response.status}`,
      )

      const retryable =
        response.status === 408 ||
        response.status === 429 ||
        response.status >= 500 ||
        /busy|lock|timeout|temporar|failed to fetch|network/i.test(lastError)

      if (!retryable || attempt === 4) break
    } catch (error) {
      lastError = String(error)
      if (attempt === 4) break
    }

    await sleep(Math.min(8000, 800 * Math.pow(2, attempt)) + Math.floor(Math.random() * 350))
  }

  console.error('[Google Sheets][TRANSFER] failed after retries', {
    reference: data.reference,
    error: lastError,
  })
  return { success: false, error: lastError || 'Google Sheets transfer logging failed' }
}
