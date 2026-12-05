import { useMemo, useState } from 'react'
import * as XLSX from 'xlsx'
import jsPDF from 'jspdf'
import autoTable from 'jspdf-autotable'
import logo from './assets/mca-logo.png'
import './styles.css'

/* ---------- secure randomness ---------- */
const rnd = n => { const a = new Uint32Array(1), lim = Math.floor(2 ** 32 / n) * n; do crypto.getRandomValues(a); while (a[0] >= lim); return a[0] % n }
const shuffle = arr => { const a = [...arr]; for (let i = a.length - 1; i > 0; i--) { const j = rnd(i + 1); [a[i], a[j]] = [a[j], a[i]] } return a }
const str = v => String(v ?? '').trim()
const cnt = v => { const c = parseInt(v); return Number.isFinite(c) && c >= 0 ? c : null }
const groupBy = (rows, f) => rows.reduce((o, r) => ((o[f(r)] ||= []).push(r), o), {})

/* ---------- allocation rules ---------- */
function plan(n, fac) {
  const warn = [], out = fac.map(() => 0), fixed = fac.map(f => cnt(f.count))
  const sum = fixed.reduce((a, c) => a + (c || 0), 0)
  if (sum > n) warn.push(`Entered faculty counts (${sum}) exceed available students (${n}).`)
  let left = n
  fixed.forEach((c, i) => { if (c !== null) { out[i] = Math.min(c, left); left -= out[i] } })
  const blanks = fixed.map((c, i) => (c === null ? i : -1)).filter(i => i >= 0)
  if (blanks.length) {
    const b = Math.floor(left / blanks.length), x = left % blanks.length
    blanks.forEach((i, k) => (out[i] = b + (k < x ? 1 : 0))) // difference never more than 1
  } else if (left > 0) warn.push(`Insufficient capacity: ${left} student(s) would stay unallocated.`)
  return { counts: out, warn }
}

function allocate(valid, faculty, mode) {
  const groups = mode === 'section' ? Object.values(groupBy(valid, s => s.sheet)) : [valid]
  const warn = [], map = {}
  groups.forEach(g => {
    const st = shuffle(g), fa = shuffle(faculty), p = plan(st.length, fa)
    p.warn.forEach(w => warn.push((mode === 'section' ? g[0].sheet + ': ' : '') + w))
    let k = 0
    fa.forEach((f, i) => { st.slice(k, k + p.counts[i]).forEach(s => (map[s.id] = f.name)); k += p.counts[i] })
  })
  const rows = valid.map(s => ({ ...s, faculty: map[s.id] || '' }))
  const un = rows.filter(r => !r.faculty).length
  if (un) warn.push(`${un} student(s) are unallocated.`)
  return { rows, warn }
}

/* ---------- Excel reading ---------- */
function readStudents(wb) {
  const rows = []
  wb.SheetNames.forEach(sh => {
    const ws = wb.Sheets[sh]; if (!ws['!ref']) return
    const rg = XLSX.utils.decode_range(ws['!ref'])
    const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' })
    const h = aoa.findIndex(r => r.some(c => /roll/i.test(c))); if (h < 0) return
    const head = aoa[h].map(c => str(c).toLowerCase())
    const roll = head.findIndex(x => /roll/.test(x))
    const name = head.findIndex(x => /name/.test(x) && !/faculty/.test(x))
    let fac = head.findIndex(x => /faculty/.test(x)), add = false
    if (fac < 0) { fac = head.length; add = true }
    aoa.slice(h + 1).forEach((r, i) => {
      const s = { sheet: sh, r: rg.s.r + h + 1 + i, h: rg.s.r + h, fac: rg.s.c + fac, add, roll: str(r[roll]), name: str(r[name]) }
      if (s.roll || s.name) rows.push(s) // blank rows ignored
    })
  })
  const seen = {}
  rows.forEach(s => { if (s.roll) seen[s.roll] = (seen[s.roll] || 0) + 1 })
  rows.forEach((s, i) => { s.id = i; s.issues = [!s.name && 'Missing name', !s.roll && 'Missing roll number', s.roll && seen[s.roll] > 1 && 'Duplicate roll number'].filter(Boolean) })
  return rows
}
const readFile = f => new Promise(res => { const r = new FileReader(); r.onload = e => res(XLSX.read(e.target.result, { type: 'array' })); r.readAsArrayBuffer(f) })

/* ---------- export helpers ---------- */
const HEAD = ['S.No.', 'Roll Number', 'Student Name', 'Section', 'Allocated Faculty']
const toAoa = rows => [HEAD, ...rows.map((r, i) => [i + 1, r.roll, r.name, r.sheet, r.faculty || 'Unallocated'])]
const book = groups => {
  const wb = XLSX.utils.book_new(), used = new Set()
  Object.entries(groups).forEach(([k, rows]) => {
    const b = k.replace(/[\\/?*[\]:]/g, '').slice(0, 28) || 'Sheet'; let n = b, i = 1
    while (used.has(n)) n = b + '_' + i++
    used.add(n); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(toAoa(rows)), n)
  })
  return wb
}

export default function App() {
  const [wb, setWb] = useState(null), [file, setFile] = useState(''), [students, setStudents] = useState([])
  const [excl, setExcl] = useState(true), [mode, setMode] = useState('section')
  const [faculty, setFaculty] = useState([{ id: 1, name: '', count: '' }])
  const [result, setResult] = useState(null), [spin, setSpin] = useState('')
  const [q, setQ] = useState(''), [fs, setFs] = useState(''), [ff, setFf] = useState('')

  const valid = useMemo(() => students.filter(s => !excl || !s.issues.length), [students, excl])
  const facList = useMemo(() => faculty.filter(f => f.name.trim()).map(f => ({ ...f, name: f.name.trim() })), [faculty])
  const secAll = groupBy(students, s => s.sheet), secValid = groupBy(valid, s => s.sheet)
  const bad = students.filter(s => s.issues.length)
  const preview = useMemo(() => {
    if (!valid.length || !facList.length) return []
    const gs = mode === 'section' ? Object.entries(secValid) : [['', valid]]
    return gs.flatMap(([k, g]) => plan(g.length, facList).warn.map(w => (k ? k + ': ' : '') + w))
  }, [valid, facList, mode])

  const onStudents = async e => {
    const f = e.target.files[0]; if (!f) return
    const w = await readFile(f); setWb(w); setFile(f.name); setStudents(readStudents(w)); setResult(null)
  }
  const onFaculty = async e => {
    const f = e.target.files[0]; if (!f) return
    const w = await readFile(f), aoa = XLSX.utils.sheet_to_json(w.Sheets[w.SheetNames[0]], { header: 1, defval: '' })
    const h = aoa.findIndex(r => r.some(c => /faculty/i.test(c))); if (h < 0) return alert('"Faculty Name" column not found.')
    const head = aoa[h].map(c => str(c).toLowerCase()), n = head.findIndex(x => /faculty/.test(x)), c = head.findIndex(x => /count/.test(x))
    setFaculty(aoa.slice(h + 1).filter(r => str(r[n])).map((r, i) => ({ id: Date.now() + i, name: str(r[n]), count: c >= 0 ? str(r[c]) : '' })))
  }
  const upd = (id, k, v) => setFaculty(fa => fa.map(f => (f.id === id ? { ...f, [k]: v } : f)))

  const start = () => {
    if (!valid.length || !facList.length) return alert('Upload the student file and add at least one faculty member.')
    if (result && !confirm('Replace the existing result with a new lottery?')) return
    setSpin('Drawing…')
    const t = setInterval(() => setSpin(valid[rnd(valid.length)].name + '  →  ' + facList[rnd(facList.length)].name), 80)
    setTimeout(() => { clearInterval(t); setResult(allocate(valid, facList, mode)); setSpin('') }, 2200)
  }
  const reset = () => { if (confirm('Clear everything and start again?')) { setWb(null); setFile(''); setStudents([]); setResult(null); setFaculty([{ id: 1, name: '', count: '' }]) } }

  const rows = result?.rows || []
  const shown = rows.filter(r => (!q || (r.roll + r.name).toLowerCase().includes(q.toLowerCase())) && (!fs || r.sheet === fs) && (!ff || (r.faculty || 'Unallocated') === ff))
  const facSum = Object.entries(groupBy(rows, r => r.faculty || 'Unallocated')).map(([k, v]) => [k, v.length])

  const dl = {
    all: () => XLSX.writeFile(book({ Result: rows }), 'MCA_Lottery_Result.xlsx'),
    sec: () => XLSX.writeFile(book(groupBy(rows, r => r.sheet)), 'MCA_Sectionwise.xlsx'),
    fac: () => XLSX.writeFile(book(groupBy(rows, r => r.faculty || 'Unallocated')), 'MCA_Facultywise.xlsx'),
    orig: () => {
      const by = Object.fromEntries(rows.map(r => [r.id, r.faculty]))
      students.forEach(s => {
        const ws = wb.Sheets[s.sheet]
        if (s.add) ws[XLSX.utils.encode_cell({ r: s.h, c: s.fac })] = { t: 's', v: 'Faculty Name' }
        ws[XLSX.utils.encode_cell({ r: s.r, c: s.fac })] = { t: 's', v: by[s.id] || '' }
        const rg = XLSX.utils.decode_range(ws['!ref']); rg.e.c = Math.max(rg.e.c, s.fac); rg.e.r = Math.max(rg.e.r, s.r)
        ws['!ref'] = XLSX.utils.encode_range(rg)
      })
      XLSX.writeFile(wb, file.replace(/\.\w+$/, '') + '_Allocated.xlsx')
    },
    pdf: () => {
      const d = new jsPDF(), hs = { fillColor: [234, 88, 12] }
      d.setFontSize(14); d.text('MCA Department, IIPS DAVV', 14, 14)
      d.setFontSize(11); d.text('Project Faculty Lottery Allocation', 14, 21)
      autoTable(d, { startY: 27, head: [HEAD], body: toAoa(rows).slice(1), headStyles: hs, styles: { fontSize: 9 } })
      autoTable(d, { head: [['Faculty', 'Students']], body: facSum, headStyles: hs })
      d.save('MCA_Lottery_Result.pdf')
    },
  }

  return (
    <div className="wrap">
      <header>
        <img className="logo" src={logo} alt="MCA IIPS DAVV logo" />
        <h1>MCA Department, IIPS DAVV</h1>
        <p>Project Faculty Lottery Allocation System</p>
        <div className="c"><a href="mailto:mcaprojects@iips.edu.in">mcaprojects@iips.edu.in</a><a href="mailto:mca@iips.edu.in">mca@iips.edu.in</a></div>
      </header>

      <section className="card no-print">
        <h2>1. Upload student file</h2>
        <input type="file" accept=".xlsx,.xls,.csv" onChange={onStudents} />
        <p style={{ fontSize: 13, marginTop: 6 }}>Columns: S.No. | Roll Number | Name | Faculty Name. Each sheet is treated as a section. Data stays in your browser.</p>
        {students.length > 0 && (<>
          <div className="stats" style={{ marginTop: 10 }}>
            {Object.entries(secAll).map(([k, v]) => <div className="stat" key={k}><b>{v.length}</b>{k}</div>)}
          </div>
          {bad.length > 0 && (<>
            <div className="warn">{bad.length} row(s) have problems (highlighted below).
              <label style={{ marginLeft: 10 }}><input type="checkbox" checked={excl} onChange={e => setExcl(e.target.checked)} /> Exclude them from allocation</label></div>
            <div className="tw"><table><thead><tr><th>Section</th><th>Roll</th><th>Name</th><th>Problem</th></tr></thead>
              <tbody>{bad.map(s => <tr className="bad" key={s.id}><td>{s.sheet}</td><td>{s.roll || '—'}</td><td>{s.name || '—'}</td><td>{s.issues.join(', ')}</td></tr>)}</tbody></table></div>
          </>)}
        </>)}
      </section>

      <section className="card no-print">
        <h2>2. Faculty details</h2>
        {faculty.map(f => (
          <div className="row fac" key={f.id}>
            <input placeholder="Faculty name" value={f.name} onChange={e => upd(f.id, 'name', e.target.value)} />
            <input className="n" type="number" min="0" placeholder="Count (optional)" value={f.count} onChange={e => upd(f.id, 'count', e.target.value)} />
            <button className="g" onClick={() => setFaculty(fa => (fa.length > 1 ? fa.filter(x => x.id !== f.id) : fa))}>Remove</button>
          </div>
        ))}
        <button onClick={() => setFaculty(fa => [...fa, { id: Date.now(), name: '', count: '' }])}>+ Add Faculty</button>
        <p style={{ fontSize: 13, margin: '12px 0 4px' }}>Or upload a faculty file (S.No. | Faculty Name | Count):</p>
        <input type="file" accept=".xlsx,.xls,.csv" onChange={onFaculty} />
      </section>

      <section className="card no-print">
        <h2>3. Allocation</h2>
        <div className="tabs">
          <label><input type="radio" checked={mode === 'section'} onChange={() => setMode('section')} /> Section-wise</label>
          <label><input type="radio" checked={mode === 'combined'} onChange={() => setMode('combined')} /> Combined</label>
        </div>
        <p style={{ fontSize: 13, margin: '4px 0 10px' }}>Faculty counts (if entered) apply to each section in section-wise mode.</p>
        <div className="stats">
          <div className="stat"><b>{students.length}</b>Total students</div>
          <div className="stat"><b>{valid.length}</b>Valid students</div>
          <div className="stat"><b>{facList.length}</b>Faculty</div>
        </div>
        <p style={{ fontSize: 13, marginTop: 8 }}>Entered counts: {facList.map(f => `${f.name}: ${cnt(f.count) ?? 'auto'}`).join(' · ') || '—'}</p>
        {preview.map((w, i) => <div className="warn" key={i}>⚠ {w}</div>)}
        <button className="big" onClick={start}>🎲 Start Lottery Allocation</button>
        <div className="row"><button className="g" onClick={start} disabled={!result}>Run Again</button><button className="g" onClick={reset}>Reset</button></div>
      </section>

      {result && (
        <section className="card">
          <h2>Results</h2>
          {result.warn.map((w, i) => <div className="warn" key={i}>⚠ {w}</div>)}
          <div className="row no-print">
            <input placeholder="Search roll / name" value={q} onChange={e => setQ(e.target.value)} />
            <select value={fs} onChange={e => setFs(e.target.value)}><option value="">All sections</option>{Object.keys(secValid).map(k => <option key={k}>{k}</option>)}</select>
            <select value={ff} onChange={e => setFf(e.target.value)}><option value="">All faculty</option>{facSum.map(([k]) => <option key={k}>{k}</option>)}</select>
          </div>
          <div className="stats">
            {Object.entries(groupBy(rows, r => r.sheet)).map(([k, v]) => <div className="stat" key={k}><b>{v.length}</b>{k}</div>)}
          </div>
          <h2 style={{ marginTop: 14 }}>Faculty workload</h2>
          <div className="tw"><table><thead><tr><th>Faculty</th><th>Students</th></tr></thead><tbody>{facSum.map(([k, v]) => <tr key={k}><td>{k}</td><td>{v}</td></tr>)}</tbody></table></div>
          <h2 style={{ marginTop: 14 }}>Allocation list ({shown.length})</h2>
          <div className="tw"><table><thead><tr>{HEAD.map(h => <th key={h}>{h}</th>)}</tr></thead>
            <tbody>{shown.map((r, i) => <tr key={r.id}><td>{i + 1}</td><td>{r.roll}</td><td>{r.name}</td><td>{r.sheet}</td><td>{r.faculty || 'Unallocated'}</td></tr>)}</tbody></table></div>
          <div className="row no-print" style={{ marginTop: 12 }}>
            <button onClick={dl.all}>Download Complete Excel</button>
            <button onClick={dl.sec}>Download Section-wise Excel</button>
            <button onClick={dl.fac}>Download Faculty-wise Lists</button>
            <button onClick={dl.pdf}>Download PDF</button>
            <button onClick={dl.orig}>Download Updated Original Workbook</button>
            <button className="g" onClick={() => window.print()}>Print</button>
          </div>
        </section>
      )}

      <footer>© 2026 MCA Dept, IIPS DAVV. All Rights Reserved.</footer>

      {spin && <div className="over"><div><h3>Lottery in progress…</h3><p>{spin}</p></div></div>}
    </div>
  )
}
