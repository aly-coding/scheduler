import type { Config } from '@netlify/functions'
import { google } from 'googleapis'

const TIMEZONE = 'America/Los_Angeles'
const WORKING_START = 9   // 9 AM PT
const WORKING_END = 17    // 5 PM PT
const WORKING_DAYS = new Set([1, 2, 3, 4, 5])
const SLOT_INTERVAL = 30  // minutes
const MIN_NOTICE_HOURS = 24
const MAX_DAYS_AHEAD = 30
const YOUR_NAME = 'Aly Owens'
const SCHOOL_NAME = 'Upskills Academy'

const SESSION_TYPES: Record<string, { label: string; duration: number }> = {
  discovery: { label: 'Discovery Call', duration: 20 },
  coaching: { label: '1:1 Coaching Session', duration: 60 },
}

function getCalendarClient() {
  const json = Netlify.env.get('GOOGLE_SERVICE_ACCOUNT_JSON')
  if (!json) throw new Error('GOOGLE_SERVICE_ACCOUNT_JSON is not configured')
  const credentials = JSON.parse(json)
  const auth = new google.auth.GoogleAuth({
    credentials,
    scopes: ['https://www.googleapis.com/auth/calendar'],
  })
  return google.calendar({ version: 'v3', auth })
}

function getCalendarId(): string {
  return Netlify.env.get('GOOGLE_CALENDAR_ID') || 'Alyona.owens@gmail.com'
}

// Convert a wall-clock PT time to the correct UTC Date
function ptWallToUTC(year: number, month: number, day: number, hours: number, minutes: number): Date {
  const base = new Date(Date.UTC(year, month - 1, day, hours, minutes, 0))
  const fmt = new Intl.DateTimeFormat('en-CA', {
    timeZone: TIMEZONE,
    year: 'numeric', month: '2-digit', day: '2-digit',
    hour: '2-digit', minute: '2-digit', hour12: false,
  })
  const parts = fmt.formatToParts(base)
  const get = (type: string) => parseInt(parts.find(p => p.type === type)!.value)
  const ptUTC = Date.UTC(get('year'), get('month') - 1, get('day'), get('hour'), get('minute'))
  return new Date(base.getTime() + (base.getTime() - ptUTC))
}

function formatTimePT(date: Date): string {
  return date.toLocaleString('en-US', {
    timeZone: TIMEZONE,
    hour: 'numeric', minute: '2-digit', hour12: true,
  })
}

function pad(n: number): string {
  return String(n).padStart(2, '0')
}

type BusySlot = { s: number; e: number }

function hasSlot(y: number, m: number, d: number, duration: number, busy: BusySlot[], minTime: number): boolean {
  for (let mins = WORKING_START * 60; mins + duration <= WORKING_END * 60; mins += SLOT_INTERVAL) {
    const ss = ptWallToUTC(y, m, d, Math.floor(mins / 60), mins % 60)
    const se = new Date(ss.getTime() + duration * 60000)
    if (ss.getTime() < minTime) continue
    if (!busy.some(b => ss.getTime() < b.e && se.getTime() > b.s)) return true
  }
  return false
}

async function handleAvailability(url: URL): Promise<Response> {
  const year = parseInt(url.searchParams.get('year') || '')
  const month = parseInt(url.searchParams.get('month') || '')
  const duration = parseInt(url.searchParams.get('duration') || '30')

  if (!year || !month) {
    return Response.json({ error: 'Missing year or month' }, { status: 400 })
  }

  const cal = getCalendarClient()
  const calId = getCalendarId()

  const startOfMonth = new Date(year, month - 1, 1)
  const endOfMonth = new Date(year, month, 0, 23, 59, 59)

  const res = await cal.events.list({
    calendarId: calId,
    timeMin: startOfMonth.toISOString(),
    timeMax: endOfMonth.toISOString(),
    singleEvents: true,
    orderBy: 'startTime',
  })

  const events = res.data.items || []
  const busy: BusySlot[] = events
    .filter(ev => ev.start?.dateTime)
    .map(ev => ({
      s: new Date(ev.start!.dateTime!).getTime(),
      e: new Date(ev.end!.dateTime!).getTime(),
    }))

  const now = new Date()
  const minTime = now.getTime() + MIN_NOTICE_HOURS * 3600000
  const maxTime = now.getTime() + MAX_DAYS_AHEAD * 86400000
  const daysInMonth = new Date(year, month, 0).getDate()
  const dates: string[] = []

  for (let d = 1; d <= daysInMonth; d++) {
    const date = new Date(year, month - 1, d)
    if (!WORKING_DAYS.has(date.getDay())) continue
    if (date.getTime() > maxTime) break
    if (hasSlot(year, month, d, duration, busy, minTime)) {
      dates.push(`${year}-${pad(month)}-${pad(d)}`)
    }
  }

  return Response.json({ dates })
}

async function handleSlots(url: URL): Promise<Response> {
  const dateStr = url.searchParams.get('date') || ''
  const duration = parseInt(url.searchParams.get('duration') || '30')

  if (!dateStr) {
    return Response.json({ error: 'Missing date' }, { status: 400 })
  }

  const [y, m, d] = dateStr.split('-').map(Number)
  const cal = getCalendarClient()
  const calId = getCalendarId()

  const dayStart = ptWallToUTC(y, m, d, 0, 0)
  const dayEnd = new Date(dayStart.getTime() + 86400000)

  const res = await cal.events.list({
    calendarId: calId,
    timeMin: dayStart.toISOString(),
    timeMax: dayEnd.toISOString(),
    singleEvents: true,
    orderBy: 'startTime',
  })

  const events = res.data.items || []
  const busy: BusySlot[] = events
    .filter(ev => ev.start?.dateTime)
    .map(ev => ({
      s: new Date(ev.start!.dateTime!).getTime(),
      e: new Date(ev.end!.dateTime!).getTime(),
    }))

  const minTime = new Date().getTime() + MIN_NOTICE_HOURS * 3600000
  const slots: { start: string; end: string; startISO: string }[] = []

  for (let mins = WORKING_START * 60; mins + duration <= WORKING_END * 60; mins += SLOT_INTERVAL) {
    const ss = ptWallToUTC(y, m, d, Math.floor(mins / 60), mins % 60)
    const se = new Date(ss.getTime() + duration * 60000)
    if (ss.getTime() < minTime) continue
    if (busy.some(b => ss.getTime() < b.e && se.getTime() > b.s)) continue
    slots.push({
      start: formatTimePT(ss),
      end: formatTimePT(se),
      startISO: ss.toISOString(),
    })
  }

  return Response.json({ slots })
}

async function handleBook(req: Request): Promise<Response> {
  const body = await req.json()
  const { name, email, notes, sessionType, startISO } = body

  if (!name || !email || !sessionType || !startISO) {
    return Response.json({ error: 'Missing required fields' }, { status: 400 })
  }

  const session = SESSION_TYPES[sessionType]
  if (!session) {
    return Response.json({ error: 'Invalid session type' }, { status: 400 })
  }

  const cal = getCalendarClient()
  const calId = getCalendarId()

  const startTime = new Date(startISO)
  const endTime = new Date(startTime.getTime() + session.duration * 60000)

  await cal.events.insert({
    calendarId: calId,
    sendUpdates: 'all',
    requestBody: {
      summary: `${session.label} — ${name}`,
      start: { dateTime: startTime.toISOString(), timeZone: TIMEZONE },
      end: { dateTime: endTime.toISOString(), timeZone: TIMEZONE },
      description: `Session: ${session.label}\nGuest: ${name} <${email}>${notes ? '\n\nNotes:\n' + notes : ''}`,
      attendees: [{ email, displayName: name }],
      reminders: { useDefault: true },
    },
  })

  return Response.json({ success: true })
}

function demoDates(year: number, month: number): Response {
  const now = new Date()
  const dates: string[] = []
  for (let i = 1; dates.length < 6; i++) {
    const d = new Date(now.getTime() + i * 86400000)
    if (d.getFullYear() === year && d.getMonth() + 1 === month && WORKING_DAYS.has(d.getDay())) {
      dates.push(`${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`)
    }
    if (i > 60) break
  }
  return Response.json({ dates, demo: true })
}

function demoSlots(): Response {
  return Response.json({
    slots: [
      { start: '9:00 AM', end: '9:20 AM', startISO: '' },
      { start: '9:30 AM', end: '9:50 AM', startISO: '' },
      { start: '10:00 AM', end: '10:20 AM', startISO: '' },
      { start: '2:00 PM', end: '2:20 PM', startISO: '' },
    ],
    demo: true,
  })
}

export default async function handler(req: Request): Promise<Response> {
  const url = new URL(req.url)
  const action = url.searchParams.get('action')

  const isDemo = !Netlify.env.get('GOOGLE_SERVICE_ACCOUNT_JSON')

  try {
    if (action === 'availability') {
      if (isDemo) return demoDates(parseInt(url.searchParams.get('year') || '0'), parseInt(url.searchParams.get('month') || '0'))
      return await handleAvailability(url)
    }

    if (action === 'slots') {
      if (isDemo) return demoSlots()
      return await handleSlots(url)
    }

    if (action === 'book' && req.method === 'POST') {
      if (isDemo) return Response.json({ success: true, demo: true })
      return await handleBook(req)
    }

    return Response.json({ error: 'Unknown action' }, { status: 400 })
  } catch (err) {
    console.error('Calendar API error:', err)
    return Response.json({ error: (err as Error).message }, { status: 500 })
  }
}

export const config: Config = {
  path: '/api/calendar',
}
