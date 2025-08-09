import React, { useEffect, useMemo, useRef, useState } from 'react'
import { Area, AreaChart, CartesianGrid, Legend, ResponsiveContainer, Tooltip as RTooltip, XAxis, YAxis, Line, LineChart } from 'recharts'
import * as XLSX from 'xlsx'

/**
 * Factory Utilities Dashboard — v2 (Categories + KPIs + Auto-rotate)
 *
 * 변경점
 * - 상단 카테고리 탭: 요약 / 전기 / 수도 / 가스(LPG, LN2)
 * - 계절 평균(봄/여름/가을/겨울), 당해 평균, 이번달·올해 예상 사용량/금액
 * - CO2 배출량(계수 입력식) 계산
 * - 안성시 일죽면 날씨/습도 패널(수동 입력 + 추후 API 연결 자리)
 * - 10분 미사용 시 자동 화면 로테이션(기본: 60초 유지, 전환간격 20초)
 * - 배경/타이포 개선
 *
 * 주의: 한전 요금/수도 단가, CO2 계수, 날씨 API는 실제 연동 전까지 수동입력
 * 추후: 공공/KEPCO API, 기상청/오픈웨더 연동 가능 (서버 없는 경우 프록시 필요)
 */

// ---------------------- 유틸 ----------------------
const uid = () => Math.random().toString(36).slice(2, 9)
const fmtDateKey = (d) => {
  const dt = new Date(d)
  const y = dt.getFullYear()
  const m = String(dt.getMonth() + 1).padStart(2, '0')
  const day = String(dt.getDate()).padStart(2, '0')
  return `${y}-${m}-${day}`
}
const startOfMonth = (d = new Date()) => new Date(d.getFullYear(), d.getMonth(), 1)
const endOfMonth = (d = new Date()) => new Date(d.getFullYear(), d.getMonth() + 1, 0)
const daysBetween = (a, b) => Math.ceil((b - a) / (1000 * 60 * 60 * 24)) + 1

// 계절 구분: 봄(3~5), 여름(6~8), 가을(9~11), 겨울(12~2)
const seasonOf = (month) => {
  if ([3, 4, 5].includes(month)) return 'spring'
  if ([6, 7, 8].includes(month)) return 'summer'
  if ([9, 10, 11].includes(month)) return 'fall'
  return 'winter'
}
const SEASON_LABEL = { spring: '봄', summer: '여름', fall: '가을', winter: '겨울' }

// ---------------------- 초기 상태 ----------------------
const LS_KEY = 'factory-utilities-dashboard-v2'
const defaultMeters = [
  { id: uid(), name: 'Main Power', type: 'electricity', unit: 'kWh', active: true, price: 110, co2Factor: 0.466 }, // 가격: 원/단위, CO2: kg/kWh 예시
  { id: uid(), name: 'City Water', type: 'water', unit: 'm³', active: true, price: 800, co2Factor: 0 },
  { id: uid(), name: 'LPG', type: 'gas', unit: 'Nm³', active: true, price: 2500, co2Factor: 2.95 }, // kg CO2 / Nm³ 예시
  { id: uid(), name: 'LN2', type: 'gas', unit: 'Nm³', active: true, price: 1200, co2Factor: 0 }, // 액체질소 사용 시 Scope에 따라 0 처리 가능
]

// ---------------------- 메인 컴포넌트 ----------------------
export default function App() {
  const [state, setState] = useState(() => {
    try {
      const raw = localStorage.getItem(LS_KEY)
      if (raw) return JSON.parse(raw)
    } catch {}
    return {
      preferredTime: '06:00',
      meters: defaultMeters,
      readings: [], // {id, meterId, date, value, note}
      weather: { location: '경기도 안성시 일죽면', tempC: '', humidity: '' },
      rotate: { idleMin: 10, dwellSec: 60, advanceSec: 20, enabled: true },
    }
  })

  useEffect(() => localStorage.setItem(LS_KEY, JSON.stringify(state)), [state])

  const metersById = useMemo(
    () => Object.fromEntries(state.meters.map((m) => [m.id, m])),
    [state.meters]
  )

  // meter별 일자 정렬
  const seriesByMeter = useMemo(() => {
    const by = {}
    for (const r of state.readings) {
      ;(by[r.meterId] ||= []).push(r)
    }
    for (const k of Object.keys(by)) by[k].sort((a, b) => new Date(a.date) - new Date(b.date))
    return by
  }, [state.readings])

  const withUsageByMeter = useMemo(() => {
    const out = {}
    for (const [id, arr] of Object.entries(seriesByMeter)) {
      const enhanced = []
      for (let i = 0; i < arr.length; i++) {
        const prev = i > 0 ? arr[i - 1] : null
        const curr = arr[i]
        const usage = prev ? Math.max(0, curr.value - prev.value) : 0
        enhanced.push({ ...curr, usage })
      }
      out[id] = enhanced
    }
    return out
  }, [seriesByMeter])

  // 날짜별 총합 usage
  const totalsByDate = useMemo(() => {
    const map = {}
    for (const [mid, arr] of Object.entries(withUsageByMeter)) {
      const meter = metersById[mid]
      if (!meter || !meter.active) continue
      for (const r of arr) {
        const k = fmtDateKey(r.date)
        map[k] = map[k] || { date: k, usage: 0 }
        map[k].usage += r.usage || 0
      }
    }
    return Object.values(map).sort((a, b) => new Date(a.date) - new Date(b.date))
  }, [withUsageByMeter, metersById])

  // 요약 지표
  const kpi = useMemo(() => summarizeAll(state, withUsageByMeter, metersById), [state, withUsageByMeter, metersById])

  // ---------------------- 입력 핸들러 ----------------------
  const [form, setForm] = useState({})
  const addReading = () => {
    const meterId = form.meterId
    const dateKey = form.date || fmtDateKey(new Date())
    const time = form.time || state.preferredTime || '06:00'
    const value = Number(form.value)
    if (!meterId || !Number.isFinite(value)) return alert('미터, 날짜, 숫자값이 필요합니다.')
    const date = new Date(`${dateKey} ${time}`)
    setState((s) => ({ ...s, readings: [...s.readings, { id: uid(), meterId, date: date.toISOString(), value, note: form.note || '' }] }))
    setForm({})
  }
  const removeReading = (id) => setState((s) => ({ ...s, readings: s.readings.filter((r) => r.id !== id) }))
  const addMeter = () => setState((s) => ({ ...s, meters: [...s.meters, { id: uid(), name: 'New Meter', type: 'electricity', unit: 'kWh', active: true, price: 0, co2Factor: 0 }] }))
  const removeMeter = (id) =>
    setState((s) => ({ ...s, meters: s.meters.filter((m) => m.id !== id), readings: s.readings.filter((r) => r.meterId !== id) }))
  const updateMeter = (id, patch) => setState((s) => ({ ...s, meters: s.meters.map((m) => (m.id === id ? { ...m, ...patch } : m)) }))

  // 엑셀 입출력
  const exportTemplate = () => {
    const rows = [
      { Date: fmtDateKey(new Date()), Time: state.preferredTime, Meter: 'Main Power', Type: 'electricity', Unit: 'kWh', Value: 12345, Note: 'example' },
      { Date: fmtDateKey(new Date()), Time: state.preferredTime, Meter: 'City Water', Type: 'water', Unit: 'm³', Value: 987, Note: 'example' },
    ]
    const ws = XLSX.utils.json_to_sheet(rows)
    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, ws, 'Template')
    const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' })
    downloadBlob(new Blob([wbout], { type: 'application/octet-stream' }), 'Utilities_Template.xlsx')
  }
  const exportAll = () => {
    const rows = state.readings.map((r) => {
      const m = metersById[r.meterId] || {}
      return { Date: fmtDateKey(r.date), Time: new Date(r.date).toTimeString().slice(0, 8), Meter: m.name || r.meterId, Type: m.type || '', Unit: m.unit || '', Value: r.value, Note: r.note || '' }
    })
    const ws = XLSX.utils.json_to_sheet(rows)
    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, ws, 'Readings')
    const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' })
    downloadBlob(new Blob([wbout], { type: 'application/octet-stream' }), `Utilities_Readings_${Date.now()}.xlsx`)
  }
  const importExcel = (file) => {
    const reader = new FileReader()
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result)
        const wb = XLSX.read(data, { type: 'array' })
        const sheet = wb.Sheets[wb.SheetNames[0]]
        const json = XLSX.utils.sheet_to_json(sheet, { defval: '' })
        const currentByName = Object.fromEntries(state.meters.map((m) => [m.name, m]))
        const newMeters = []
        const newReadings = []
        for (const row of json) {
          const name = String(row.Meter || '').trim()
          if (!name) continue
          let meterId = currentByName[name]?.id
          if (!meterId) {
            const t = String(row.Type || 'electricity').toLowerCase()
            const unit = row.Unit ? String(row.Unit) : 'kWh'
            const m = { id: uid(), name, type: t, unit, active: true, price: 0, co2Factor: 0 }
            newMeters.push(m)
            meterId = m.id
          }
          const dateStr = `${row.Date || ''} ${row.Time || '06:00:00'}`.trim()
          const value = Number(row.Value)
          if (!Number.isFinite(value)) continue
          newReadings.push({ id: uid(), meterId, date: new Date(dateStr).toISOString(), value, note: String(row.Note || '') })
        }
        setState((s) => ({ ...s, meters: [...s.meters, ...newMeters], readings: [...s.readings, ...newReadings] }))
        alert('Import complete')
      } catch (err) {
        console.error(err)
        alert('Import failed. Check file format.')
      }
    }
    reader.readAsArrayBuffer(file)
  }

  // ---------------------- 자동 화면 로테이션 ----------------------
  const [tab, setTab] = useState('summary') // summary | electricity | water | gas
  const idleRef = useRef(Date.now())
  const rotRef = useRef(null)
  useEffect(() => {
    const bump = () => (idleRef.current = Date.now())
    window.addEventListener('mousemove', bump)
    window.addEventListener('keydown', bump)
    const tick = () => {
      if (!state.rotate.enabled) return
      const idleMs = Date.now() - idleRef.current
      if (idleMs > state.rotate.idleMin * 60 * 1000) {
        // idle 넘어가면 주기적으로 탭 전환
        if (!rotRef.current) {
          rotRef.current = setInterval(() => {
            setTab((cur) => nextTab(cur))
          }, state.rotate.dwellSec * 1000)
        }
      } else if (rotRef.current) {
        clearInterval(rotRef.current)
        rotRef.current = null
      }
    }
    const id = setInterval(tick, 1000)
    return () => {
      window.removeEventListener('mousemove', bump)
      window.removeEventListener('keydown', bump)
      clearInterval(id)
      if (rotRef.current) clearInterval(rotRef.current)
    }
  }, [state.rotate])

  // ---------------------- 렌더 ----------------------
  return (
    <div style={styles.appBg}>
      <div style={styles.container}>
        <Header state={state} setState={setState} exportAll={exportAll} exportTemplate={exportTemplate} importExcel={importExcel} />

        <Tabs value={tab} onChange={setTab} />

        {tab === 'summary' && <Summary totalsByDate={totalsByDate} kpi={kpi} />}
        {tab === 'electricity' && <CategoryPanel label="전기" meters={state.meters.filter((m) => m.type === 'electricity')} withUsageByMeter={withUsageByMeter} metersById={metersById} kpi={kpi} />}
        {tab === 'water' && <CategoryPanel label="수도" meters={state.meters.filter((m) => m.type === 'water')} withUsageByMeter={withUsageByMeter} metersById={metersById} kpi={kpi} />}
        {tab === 'gas' && (
          <CategoryPanel label="가스(LPG, LN2)" meters={state.meters.filter((m) => m.type === 'gas')} withUsageByMeter={withUsageByMeter} metersById={metersById} kpi={kpi} />
        )}

        <div style={{ display: 'grid', gap: 16, gridTemplateColumns: '1fr 1fr', marginTop: 16 }}>
          <WeatherPanel weather={state.weather} onChange={(w) => setState((s) => ({ ...s, weather: { ...s.weather, ...w } }))} />
          <ConfigPanel meters={state.meters} updateMeter={updateMeter} addMeter={addMeter} removeMeter={removeMeter} rotate={state.rotate} setRotate={(r) => setState((s) => ({ ...s, rotate: { ...s.rotate, ...r } }))} />
        </div>

        <div style={styles.card}>
          <h3 style={styles.cardTitle}>검침 입력</h3>
          <div style={{ padding: 12, display: 'grid', gap: 12 }}>
            <div>
              <div style={styles.label}>Meter</div>
              <select value={form.meterId || ''} onChange={(e) => setForm((f) => ({ ...f, meterId: e.target.value }))} style={styles.input}>
                <option value="" disabled>
                  선택
                </option>
                {state.meters.map((m) => (
                  <option key={m.id} value={m.id}>
                    {m.name} · {m.type} ({m.unit})
                  </option>
                ))}
              </select>
            </div>
            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12 }}>
              <div>
                <div style={styles.label}>Date</div>
                <input type="date" value={form.date || fmtDateKey(new Date())} onChange={(e) => setForm((f) => ({ ...f, date: e.target.value }))} style={styles.input} />
              </div>
              <div>
                <div style={styles.label}>Time</div>
                <input type="time" value={form.time || state.preferredTime} onChange={(e) => setForm((f) => ({ ...f, time: e.target.value }))} style={styles.input} />
              </div>
            </div>
            <div>
              <div style={styles.label}>Reading</div>
              <input placeholder="12345" value={form.value || ''} onChange={(e) => setForm((f) => ({ ...f, value: e.target.value }))} style={styles.input} />
            </div>
            <div>
              <div style={styles.label}>Note</div>
              <input placeholder="optional" value={form.note || ''} onChange={(e) => setForm((f) => ({ ...f, note: e.target.value }))} style={styles.input} />
            </div>
            <div>
              <button style={styles.btn} onClick={addReading}>
                ➕ 추가
              </button>
            </div>
          </div>
        </div>

        <div style={styles.card}>
          <h3 style={styles.cardTitle}>최근 입력</h3>
          <div style={{ padding: 12, overflowX: 'auto' }}>
            <table style={styles.table}>
              <thead>
                <tr>
                  <th>일시</th>
                  <th>미터</th>
                  <th>값</th>
                  <th>사용량</th>
                  <th>단위</th>
                  <th>비고</th>
                  <th></th>
                </tr>
              </thead>
              <tbody>
                {[...state.readings]
                  .sort((a, b) => new Date(b.date) - new Date(a.date))
                  .slice(0, 100)
                  .map((r) => {
                    const m = metersById[r.meterId]
                    const arr = withUsageByMeter[r.meterId] || []
                    const idx = arr.findIndex((x) => x.id === r.id)
                    const usage = idx >= 0 ? arr[idx].usage : 0
                    return (
                      <tr key={r.id}>
                        <td>{new Date(r.date).toLocaleString()}</td>
                        <td>{m?.name || r.meterId}</td>
                        <td>{r.value}</td>
                        <td>{usage.toFixed(2)}</td>
                        <td>{m?.unit || ''}</td>
                        <td>{r.note}</td>
                        <td>
                          <button style={styles.btnGhost} onClick={() => removeReading(r.id)}>
                            🗑️
                          </button>
                        </td>
                      </tr>
                    )
                  })}
              </tbody>
            </table>
          </div>
        </div>

        <footer style={{ color: '#64748b', fontSize: 12, margin: '16px 0 40px' }}>
          템플릿 컬럼: <b>Date, Time, Meter, Type, Unit, Value, Note</b>. 데이터는 브라우저에 저장됩니다. 정기적으로 Export 하세요.
        </footer>
      </div>
    </div>
  )
}

// ---------------------- 컴포넌트들 ----------------------
function Header({ state, setState, exportAll, exportTemplate, importExcel }) {
  return (
    <div style={styles.header}>
      <div>
        <h1 style={styles.h1}>Factory Utilities Dashboard</h1>
        <div style={{ color: '#64748b', fontSize: 13 }}>
          매일 {state.preferredTime} 검침 · 전기/수도/가스 추세/예측/비용/CO₂
        </div>
      </div>
      <div style={{ display: 'flex', gap: 8 }}>
        <button style={styles.btnGhost} onClick={exportTemplate}>
          📄 템플릿
        </button>
        <label style={styles.btnGhost}>
          📤 Import
          <input type="file" accept=".xlsx,.xls,.csv" style={{ display: 'none' }} onChange={(e) => e.target.files?.[0] && importExcel(e.target.files[0])} />
        </label>
        <button style={styles.btn} onClick={exportAll}>
          ⬇️ Export
        </button>
      </div>
    </div>
  )
}

function Tabs({ value, onChange }) {
  const tabs = [
    { id: 'summary', label: '요약' },
    { id: 'electricity', label: '전기' },
    { id: 'water', label: '수도' },
    { id: 'gas', label: '가스 (LPG/LN2)' },
  ]
  return (
    <div style={styles.tabs}>
      {tabs.map((t) => (
        <button key={t.id} style={value === t.id ? styles.tabActive : styles.tab} onClick={() => onChange(t.id)}>
          {t.label}
        </button>
      ))}
    </div>
  )
}

function Summary({ totalsByDate, kpi }) {
  return (
    <div style={{ display: 'grid', gridTemplateColumns: '1fr 2fr', gap: 16 }}>
      <div style={styles.card}>
        <h3 style={styles.cardTitle}>오늘/평균/예상</h3>
        <div style={{ padding: 12, display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12 }}>
          <KPI label="오늘 총사용" value={kpi.total.today} suffix="" />
          <KPI label="전일대비" value={kpi.total.dodPct} suffix="%" color={kpi.total.dodPct >= 0 ? '#ef4444' : '#10b981'} />
          <KPI label="당해 평균" value={kpi.total.ytdAvg} />
          <KPI label="이번달 예상사용" value={kpi.total.monthForecast.usage} />
          <KPI label="이번달 예상금액" value={kpi.total.monthForecast.cost} prefix="₩" />
          <KPI label="올해 예상금액" value={kpi.total.yearForecast.cost} prefix="₩" />
        </div>
      </div>

      <div style={styles.card}>
        <h3 style={styles.cardTitle}>총 사용량 추세</h3>
        <div style={{ height: 260, padding: '0 8px 8px' }}>
          <ResponsiveContainer width="100%" height="100%">
            <AreaChart data={totalsByDate} margin={{ top: 6, right: 12, left: 0, bottom: 0 }}>
              <defs>
                <linearGradient id="g1" x1="0" y1="0" x2="0" y2="1">
                  <stop offset="5%" stopColor="#2563eb" stopOpacity={0.35} />
                  <stop offset="95%" stopColor="#2563eb" stopOpacity={0} />
                </linearGradient>
              </defs>
              <CartesianGrid strokeDasharray="3 3" />
              <XAxis dataKey="date" />
              <YAxis />
              <RTooltip />
              <Legend />
              <Area type="monotone" dataKey="usage" name="Total" stroke="#2563eb" fillOpacity={1} fill="url(#g1)" />
            </AreaChart>
          </ResponsiveContainer>
        </div>
      </div>

      <div style={styles.card}>
        <h3 style={styles.cardTitle}>계절 평균</h3>
        <div style={{ padding: 12, display: 'grid', gridTemplateColumns: 'repeat(4,1fr)', gap: 12 }}>
          {(['spring', 'summer', 'fall', 'winter'] as const).map((s) => (
            <KPI key={s} label={`${SEASON_LABEL[s]} 평균`} value={kpi.total.seasonAvg[s]} />
          ))}
        </div>
      </div>

      <div style={styles.card}>
        <h3 style={styles.cardTitle}>CO₂ 배출 (추정)</h3>
        <div style={{ padding: 12, display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12 }}>
          <KPI label="전기 CO₂" value={kpi.co2.electricity} suffix=" kg" />
          <KPI label="가스 CO₂" value={kpi.co2.gas} suffix=" kg" />
          <KPI label="총 CO₂(YTD)" value={kpi.co2.total} suffix=" kg" />
          <KPI label="이번달 예상 CO₂" value={kpi.co2.monthForecast} suffix=" kg" />
        </div>
      </div>
    </div>
  )
}

function CategoryPanel({ label, meters, withUsageByMeter, metersById, kpi }) {
  return (
    <div style={{ display: 'grid', gap: 16 }}>
      <div style={styles.card}>
        <h3 style={styles.cardTitle}>{label} — 평균/예상</h3>
        <div style={{ padding: 12, display: 'grid', gridTemplateColumns: 'repeat(6,1fr)', gap: 12 }}>
          <KPI label="당해 평균" value={sumAvg(meters, kpi, 'ytdAvgByType')} />
          <KPI label="봄 평균" value={sumAvg(meters, kpi, 'seasonAvgByType', 'spring')} />
          <KPI label="여름 평균" value={sumAvg(meters, kpi, 'seasonAvgByType', 'summer')} />
          <KPI label="가을 평균" value={sumAvg(meters, kpi, 'seasonAvgByType', 'fall')} />
          <KPI label="겨울 평균" value={sumAvg(meters, kpi, 'seasonAvgByType', 'winter')} />
          <KPI label="이번달 예상금액" value={sumCost(meters, kpi.monthForecastByType)} prefix="₩" />
        </div>
      </div>

      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 16 }}>
        {meters.map((m) => {
          const data = (withUsageByMeter[m.id] || []).map((r) => ({ date: fmtDateKey(r.date), usage: r.usage, value: r.value }))
          const kk = kpi.byMeter[m.id] || { monthForecast: { usage: 0, cost: 0 } }
          return (
            <div key={m.id} style={styles.card}>
              <h3 style={styles.cardTitle}>
                {m.name} · {m.unit} (예상: {formatNumber(kk.monthForecast.usage)} / ₩{formatNumber(kk.monthForecast.cost)})
              </h3>
              <div style={{ height: 240, padding: '0 8px 8px' }}>
                <ResponsiveContainer width="100%" height="100%">
                  <LineChart data={data} margin={{ top: 6, right: 12, left: 0, bottom: 0 }}>
                    <CartesianGrid strokeDasharray="3 3" />
                    <XAxis dataKey="date" />
                    <YAxis />
                    <RTooltip />
                    <Legend />
                    <Line type="monotone" dataKey="usage" name="일 사용량" stroke="#10b981" dot={false} />
                    <Line type="monotone" dataKey="value" name="누적값" stroke="#6366f1" dot={false} />
                  </LineChart>
                </ResponsiveContainer>
              </div>
            </div>
          )
        })}
      </div>
    </div>
  )
}

function WeatherPanel({ weather, onChange }) {
  return (
    <div style={styles.card}>
      <h3 style={styles.cardTitle}>날씨/습도 (경기도 안성시 일죽면)</h3>
      <div style={{ padding: 12, display: 'grid', gridTemplateColumns: '1fr 1fr 1fr', gap: 12 }}>
        <div>
          <div style={styles.label}>위치</div>
          <input style={styles.input} value={weather.location} onChange={(e) => onChange({ location: e.target.value })} />
        </div>
        <div>
          <div style={styles.label}>기온(°C)</div>
          <input style={styles.input} value={weather.tempC} onChange={(e) => onChange({ tempC: e.target.value })} />
        </div>
        <div>
          <div style={styles.label}>습도(%)</div>
          <input style={styles.input} value={weather.humidity} onChange={(e) => onChange({ humidity: e.target.value })} />
        </div>
      </div>
      <div style={{ padding: '0 12px 12px', color: '#64748b', fontSize: 12 }}>※ 추후 기상 API 연동 가능 (현재는 수동 입력)</div>
    </div>
  )
}

function ConfigPanel({ meters, updateMeter, addMeter, removeMeter, rotate, setRotate }) {
  return (
    <div style={styles.card}>
      <h3 style={styles.cardTitle}>설정 (단가/CO₂/로테이션)</h3>
      <div style={{ padding: 12, display: 'grid', gap: 12 }}>
        {meters.map((m) => (
          <div key={m.id} style={{ border: '1px solid #e5e7eb', borderRadius: 10, padding: 12, display: 'grid', gridTemplateColumns: '1fr 1fr 1fr 1fr 1fr', gap: 8 }}>
            <b>{m.name}</b>
            <div>
              <div style={styles.label}>타입</div>
              <select value={m.type} onChange={(e) => updateMeter(m.id, { type: e.target.value })} style={styles.input}>
                <option value="electricity">electricity</option>
                <option value="water">water</option>
                <option value="gas">gas</option>
              </select>
            </div>
            <div>
              <div style={styles.label}>단위</div>
              <input value={m.unit} onChange={(e) => updateMeter(m.id, { unit: e.target.value })} style={styles.input} />
            </div>
            <div>
              <div style={styles.label}>단가(원/{m.unit})</div>
              <input value={m.price} onChange={(e) => updateMeter(m.id, { price: Number(e.target.value) || 0 })} style={styles.input} />
            </div>
            <div>
              <div style={styles.label}>CO₂(kg/{m.unit})</div>
              <input value={m.co2Factor} onChange={(e) => updateMeter(m.id, { co2Factor: Number(e.target.value) || 0 })} style={styles.input} />
            </div>
            <div style={{ gridColumn: '1 / -1', display: 'flex', gap: 8, alignItems: 'center' }}>
              <label style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
                <input type="checkbox" checked={!!m.active} onChange={(e) => updateMeter(m.id, { active: e.target.checked })} /> Active
              </label>
              <button style={styles.btnGhost} onClick={() => removeMeter(m.id)}>
                🗑️ 삭제
              </button>
            </div>
          </div>
        ))}
        <button style={styles.btn} onClick={addMeter}>
          ➕ 미터 추가
        </button>

        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3,1fr)', gap: 12 }}>
          <div>
            <div style={styles.label}>자동 로테이션 (미사용 분)</div>
            <input style={styles.input} value={rotate.idleMin} onChange={(e) => setRotate({ idleMin: Number(e.target.value) || 0 })} />
          </div>
          <div>
            <div style={styles.label}>화면 유지(초)</div>
            <input style={styles.input} value={rotate.dwellSec} onChange={(e) => setRotate({ dwellSec: Number(e.target.value) || 60 })} />
          </div>
          <div>
            <div style={styles.label}>전환 간격(초)</div>
            <input style={styles.input} value={rotate.advanceSec} onChange={(e) => setRotate({ advanceSec: Number(e.target.value) || 20 })} />
          </div>
          <label style={{ gridColumn: '1 / -1', display: 'flex', gap: 8, alignItems: 'center' }}>
            <input type="checkbox" checked={rotate.enabled} onChange={(e) => setRotate({ enabled: e.target.checked })} /> 자동 로테이션 사용
          </label>
        </div>
      </div>
    </div>
  )
}

function KPI({ label, value, prefix = '', suffix = '' , color }) {
  return (
    <div>
      <div style={styles.kpiLabel}>{label}</div>
      <div style={{ ...styles.kpiValue, color }}>{prefix}{formatNumber(value)}{suffix}</div>
    </div>
  )
}

// ---------------------- 계산 로직 ----------------------
function summarizeAll(state, withUsageByMeter, metersById) {
  const todayKey = fmtDateKey(new Date())
  // byMeter usage map
  const byMeterStats = {}
  let totalToday = 0
  let totalPrev = 0
  let totalYtdSum = 0
  let totalYtdDays = 0
  const seasonAccum = { spring: 0, summer: 0, fall: 0, winter: 0 }
  const seasonDays = { spring: 0, summer: 0, fall: 0, winter: 0 }

  // iterate days
  // Build daily totals per meter and for totals
  const allDatesSet = new Set()
  for (const arr of Object.values(withUsageByMeter)) for (const r of arr) allDatesSet.add(fmtDateKey(r.date))
  const allDates = [...allDatesSet].sort((a, b) => new Date(a) - new Date(b))

  const dailyTotal = {}
  for (const date of allDates) dailyTotal[date] = 0
  for (const [mid, arr] of Object.entries(withUsageByMeter)) {
    const m = metersById[mid]
    const daily = {}
    for (const r of arr) {
      const k = fmtDateKey(r.date)
      daily[k] = (daily[k] || 0) + (r.usage || 0)
      dailyTotal[k] += r.usage || 0
    }
    byMeterStats[mid] = { daily }
  }

  // today / prev
  const prevKey = allDates.length > 1 ? allDates[allDates.length - 2] : todayKey
  totalToday = dailyTotal[todayKey] || 0
  totalPrev = dailyTotal[prevKey] || 0

  // YTD and seasons
  const y = new Date().getFullYear()
  const from = new Date(y, 0, 1)
  const to = new Date()
  for (const d of Object.keys(dailyTotal)) {
    const dt = new Date(d)
    if (dt >= from && dt <= to) {
      totalYtdSum += dailyTotal[d]
      totalYtdDays += 1
      const s = seasonOf(dt.getMonth() + 1)
      seasonAccum[s] += dailyTotal[d]
      seasonDays[s] += 1
    }
  }

  const ytdAvg = totalYtdDays ? totalYtdSum / totalYtdDays : 0
  const seasonAvg = Object.fromEntries(Object.keys(seasonAccum).map((s) => [s, seasonDays[s] ? seasonAccum[s] / seasonDays[s] : 0]))

  // Forecasts (단순): 이번달 = 최근 7일 평균 × (월 전체 일수), 올해 = YTD 일평균 × 365
  const last7 = lastNDays(dailyTotal, 7)
  const last7Avg = last7.n ? last7.sum / last7.n : 0
  const now = new Date()
  const daysInMonth = endOfMonth(now).getDate()
  const monthForecastUsage = last7Avg * daysInMonth
  const yearForecastUsage = ytdAvg * 365

  // 비용/CO2
  const costByMeterMonth = {}
  const costByMeterYear = {}
  const co2ByMeterMonth = {}
  const co2ByMeterYtd = {}
  const byMeterDetail = {}

  for (const [mid, stat] of Object.entries(byMeterStats)) {
    const m = metersById[mid]
    if (!m) continue
    const daily = stat.daily
    const last7m = lastNDays(daily, 7)
    const l7Avg = last7m.n ? last7m.sum / last7m.n : 0
    const mUsageForecast = l7Avg * daysInMonth
    const yUsageForecast = ytdAvg * 365 // 동일 로직으로 단순화
    const mCost = mUsageForecast * (m.price || 0)
    const yCost = yUsageForecast * (m.price || 0)
    const mCo2 = mUsageForecast * (m.co2Factor || 0)
    const ytdCo2 = sumInRange(daily, new Date(y, 0, 1), new Date()) * (m.co2Factor || 0)

    costByMeterMonth[mid] = mCost
    costByMeterYear[mid] = yCost
    co2ByMeterMonth[mid] = mCo2
    co2ByMeterYtd[mid] = ytdCo2

    byMeterDetail[mid] = {
      monthForecast: { usage: mUsageForecast, cost: mCost },
      yearForecast: { usage: yUsageForecast, cost: yCost },
    }
  }

  const totalMonthCost = Object.values(costByMeterMonth).reduce((a, b) => a + b, 0)
  const totalYearCost = Object.values(costByMeterYear).reduce((a, b) => a + b, 0)
  const co2Electricity = sumType('electricity', state.meters, co2ByMeterYtd)
  const co2Gas = sumType('gas', state.meters, co2ByMeterYtd)
  const co2MonthForecast = Object.values(co2ByMeterMonth).reduce((a, b) => a + b, 0)

  // 타입별 요약(평균/예상)
  const ytdAvgByType = typeAverages(state, dailyTotal, withUsageByMeter, metersById, 'ytd')
  const seasonAvgByType = {
    spring: typeAverages(state, dailyTotal, withUsageByMeter, metersById, 'spring'),
    summer: typeAverages(state, dailyTotal, withUsageByMeter, metersById, 'summer'),
    fall: typeAverages(state, dailyTotal, withUsageByMeter, metersById, 'fall'),
    winter: typeAverages(state, dailyTotal, withUsageByMeter, metersById, 'winter'),
  }
  const monthForecastByType = typeCostForecast(state, withUsageByMeter, metersById, daysInMonth)

  return {
    total: {
      today: totalToday,
      dodPct: totalPrev ? ((totalToday - totalPrev) / totalPrev) * 100 : 0,
      ytdAvg,
      seasonAvg,
      monthForecast: { usage: monthForecastUsage, cost: totalMonthCost },
      yearForecast: { usage: yearForecastUsage, cost: totalYearCost },
    },
    co2: { electricity: co2Electricity, gas: co2Gas, total: co2Electricity + co2Gas, monthForecast: co2MonthForecast },
    byMeter: byMeterDetail,
    ytdAvgByType,
    seasonAvgByType,
    monthForecastByType,
  }
}

function lastNDays(mapDaily, n) {
  const keys = Object.keys(mapDaily).sort((a, b) => new Date(a) - new Date(b))
  const tail = keys.slice(-n)
  const sum = tail.reduce((a, k) => a + (mapDaily[k] || 0), 0)
  return { sum, n: tail.length }
}
function sumInRange(mapDaily, from, to) {
  let sum = 0
  for (const [k, v] of Object.entries(mapDaily)) {
    const dt = new Date(k)
    if (dt >= from && dt <= to) sum += v || 0
  }
  return sum
}
function sumType(type, meters, valueByMeterId) {
  return meters.filter((m) => m.type === type).reduce((acc, m) => acc + (valueByMeterId[m.id] || 0), 0)
}
function typeAverages(state, dailyTotal, withUsageByMeter, metersById, mode) {
  const byType = { electricity: 0, water: 0, gas: 0 }
  const byTypeDays = { electricity: 0, water: 0, gas: 0 }
  const from = new Date(new Date().getFullYear(), 0, 1)
  const to = new Date()
  for (const [mid, arr] of Object.entries(withUsageByMeter)) {
    const m = metersById[mid]
    if (!m || !m.active) continue
    const daily = {}
    for (const r of arr) {
      const k = fmtDateKey(r.date)
      daily[k] = (daily[k] || 0) + (r.usage || 0)
    }
    for (const [k, v] of Object.entries(daily)) {
      const dt = new Date(k)
      const month = dt.getMonth() + 1
      const season = seasonOf(month)
      const inMode =
        mode === 'ytd' ? dt >= from && dt <= to : mode === season
      if (inMode) {
        byType[m.type] += v
        byTypeDays[m.type] += 1
      }
    }
  }
  return Object.fromEntries(
    Object.entries(byType).map(([t, sum]) => [t, byTypeDays[t] ? sum / byTypeDays[t] : 0])
  )
}
function typeCostForecast(state, withUsageByMeter, metersById, daysInMonth) {
  const out = { electricity: 0, water: 0, gas: 0 }
  for (const [mid, arr] of Object.entries(withUsageByMeter)) {
    const m = metersById[mid]
    if (!m || !m.active) continue
    // last 7 days avg
    const daily = {}
    for (const r of arr) {
      const k = fmtDateKey(r.date)
      daily[k] = (daily[k] || 0) + (r.usage || 0)
    }
    const l7 = lastNDays(daily, 7)
    const usageForecast = (l7.n ? l7.sum / l7.n : 0) * daysInMonth
    out[m.type] += usageForecast * (m.price || 0)
  }
  return out
}

function sumAvg(meters, kpi, key, subkey) {
  if (key === 'ytdAvgByType') {
    const types = new Set(meters.map((m) => m.type))
    return [...types].reduce((a, t) => a + (kpi.ytdAvgByType[t] || 0), 0)
  }
  if (key === 'seasonAvgByType') {
    const types = new Set(meters.map((m) => m.type))
    return [...types].reduce((a, t) => a + ((kpi.seasonAvgByType[subkey] || {})[t] || 0), 0)
  }
  return 0
}
function sumCost(meters, costByType) {
  const types = new Set(meters.map((m) => m.type))
  return [...types].reduce((a, t) => a + (costByType[t] || 0), 0)
}

// ---------------------- 스타일 & 헬퍼 ----------------------
const styles = {
  appBg: {
    minHeight: '100vh',
    background: 'radial-gradient(1000px 600px at 10% -10%, #e0f2fe 0%, transparent 60%), radial-gradient(1200px 800px at 110% 10%, #ede9fe 0%, transparent 60%), linear-gradient(180deg, #f8fafc, #ffffff)'
  },
  container: { maxWidth: 1200, margin: '0 auto', padding: 16 },
  header: { display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 12 },
  h1: { margin: 0, fontSize: 24, fontWeight: 800 },
  tabs: { display: 'flex', gap: 8, margin: '8px 0 16px' },
  tab: { padding: '8px 12px', border: '1px solid #e5e7eb', background: '#fff', borderRadius: 10, cursor: 'pointer' },
  tabActive: { padding: '8px 12px', border: '1px solid #2563eb', background: '#eff6ff', color: '#1d4ed8', borderRadius: 10, cursor: 'pointer', fontWeight: 700 },
  card: { background: '#fff', border: '1px solid #e5e7eb', borderRadius: 14, boxShadow: '0 5px 15px rgba(0,0,0,.04)', marginBottom: 16 },
  cardTitle: { margin: 0, padding: '12px 14px', borderBottom: '1px solid #e5e7eb', fontSize: 14 },
  label: { fontSize: 12, color: '#64748b', marginBottom: 4 },
  input: { width: '100%', padding: '8px 10px', border: '1px solid #e5e7eb', borderRadius: 10 },
  btn: { background: '#2563eb', color: '#fff', border: '1px solid #2563eb', borderRadius: 10, padding: '8px 12px', cursor: 'pointer', fontWeight: 700 },
  btnGhost: { background: '#fff', color: '#0f172a', border: '1px solid #e5e7eb', borderRadius: 10, padding: '8px 12px', cursor: 'pointer' },
  table: { width: '100%', borderCollapse: 'collapse', fontSize: 13 },
  kpiLabel: { fontSize: 12, color: '#64748b' },
  kpiValue: { fontSize: 20, fontWeight: 800 },
}

function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob)
  const a = document.createElement('a')
  a.href = url
  a.download = filename
  a.click()
  URL.revokeObjectURL(url)
}

function formatNumber(v) {
  if (v == null || isNaN(v)) return '-'
  return Math.round(v).toLocaleString()
}

function nextTab(cur) {
  const order = ['summary', 'electricity', 'water', 'gas']
  const idx = order.indexOf(cur)
  return order[(idx + 1) % order.length]
}
