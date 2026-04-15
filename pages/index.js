import { useState, useEffect, useRef } from 'react'
import * as XLSX from 'xlsx'
import Head from 'next/head'

const KEY_CAT = 'plomberie_cat_v4'
const KEY_AOS = 'plomberie_aos_v4'

const DEFAULT_CAT = [
  { id: 1, desig: "Tube cuivre 22x1", unite: "ml", prix: 18.50, type: "materiau" },
  { id: 2, desig: "Tube cuivre 16x1", unite: "ml", prix: 14.20, type: "materiau" },
  { id: 3, desig: "Tube PER 16mm", unite: "ml", prix: 6.80, type: "materiau" },
  { id: 4, desig: "Robinet arrêt 22mm", unite: "u", prix: 12.00, type: "materiau" },
  { id: 5, desig: "Robinet arrêt 15mm", unite: "u", prix: 8.50, type: "materiau" },
  { id: 6, desig: "WC suspendu pack complet", unite: "u", prix: 420.00, type: "materiau" },
  { id: 7, desig: "Bâti-support universel", unite: "u", prix: 185.00, type: "materiau" },
  { id: 8, desig: "Lavabo céramique 60cm", unite: "u", prix: 95.00, type: "materiau" },
  { id: 9, desig: "Receveur extra-plat 80x80", unite: "u", prix: 220.00, type: "materiau" },
  { id: 10, desig: "Chauffe-eau 200L", unite: "u", prix: 650.00, type: "materiau" },
  { id: 11, desig: "Pompe de relevage", unite: "u", prix: 340.00, type: "materiau" },
  { id: 12, desig: "Siphon de sol", unite: "u", prix: 45.00, type: "materiau" },
  { id: 13, desig: "Main d'œuvre plombier", unite: "h", prix: 55.00, type: "mo" },
  { id: 14, desig: "Main d'œuvre aide-plombier", unite: "h", prix: 38.00, type: "mo" },
  { id: 15, desig: "Pose WC suspendu", unite: "u", prix: 280.00, type: "mo" },
  { id: 16, desig: "Pose lavabo", unite: "u", prix: 120.00, type: "mo" },
  { id: 17, desig: "Pose douche complète", unite: "u", prix: 320.00, type: "mo" },
]

function parseDPGF(file) {
  return new Promise((resolve) => {
    const reader = new FileReader()
    reader.onload = (e) => {
      const wb = XLSX.read(e.target.result, { type: 'array' })
      const ws = wb.Sheets[wb.SheetNames[0]]
      const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' })
      let headerRow = -1, colMap = {}
      for (let i = 0; i < Math.min(rows.length, 10); i++) {
        const r = rows[i].map(c => String(c).toLowerCase().trim())
        const di = r.findIndex(c => c.includes('désign') || c.includes('design') || c.includes('libellé') || c.includes('description'))
        if (di >= 0) {
          headerRow = i; colMap.desig = di
          colMap.unite = r.findIndex(c => c.includes('unité') || c.includes('unite') || c === 'u')
          colMap.qte = r.findIndex(c => c.includes('qté') || c.includes('quantité') || c.includes('quantite'))
          colMap.pu = r.findIndex(c => c.includes('prix u') || c.includes('unitaire') || c.includes('p.u'))
          colMap.total = r.findIndex(c => c.includes('total') || c.includes('montant'))
          break
        }
      }
      if (headerRow < 0) { headerRow = 0; colMap = { desig: 0, unite: 1, qte: 2, pu: 3, total: 4 } }
      const lignes = []
      for (let i = headerRow + 1; i < rows.length; i++) {
        const r = rows[i]
        const d = String(r[colMap.desig] || '').trim()
        if (!d || d.length < 3) continue
        lignes.push({
          desig: d,
          unite: String(r[colMap.unite >= 0 ? colMap.unite : 1] || '').trim(),
          qte: parseFloat(r[colMap.qte >= 0 ? colMap.qte : 2]) || null,
          pu: parseFloat(r[colMap.pu >= 0 ? colMap.pu : 3]) || null,
          total: parseFloat(r[colMap.total >= 0 ? colMap.total : 4]) || null,
          statut: 'importé'
        })
      }
      resolve(lignes)
    }
    reader.readAsArrayBuffer(file)
  })
}

function parseOrganilog(file) {
  return new Promise((resolve) => {
    const reader = new FileReader()
    reader.onload = (e) => {
      const wb = XLSX.read(e.target.result, { type: 'array' })
      const ws = wb.Sheets[wb.SheetNames[0]]
      const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' })
      let headerRow = -1, cols = {}
      for (let i = 0; i < Math.min(rows.length, 5); i++) {
        const r = rows[i].map(c => String(c).toLowerCase().trim())
        const libIdx = r.findIndex(c => c.includes('libellé') || c.includes('libelle') || c.includes('désignation') || c.includes('designation') || c === 'article')
        if (libIdx >= 0) {
          headerRow = i; cols.lib = libIdx
          const puIdx = r.findIndex(c => c.includes('prix unitaire'))
          const paIdx = r.findIndex(c => c.includes("prix d'achat") || c.includes('prix achat'))
          const pIdx = r.findIndex(c => c.includes('prix') && !c.includes('%'))
          cols.pu = puIdx >= 0 ? puIdx : paIdx >= 0 ? paIdx : pIdx
          const uIdx = r.findIndex(c => c === 'unité' || c === 'unite' || c === 'u')
          cols.unite = uIdx >= 0 ? uIdx : -1
          const tIdx = r.findIndex(c => c.includes('type') || c.includes('activit'))
          cols.type = tIdx >= 0 ? tIdx : -1
          break
        }
      }
      if (headerRow < 0) { headerRow = 0; cols = { lib: 1, pu: 10, unite: -1, type: 0 } }
      const parsed = []
      rows.slice(headerRow + 1).forEach(r => {
        const lib = String(r[cols.lib] || '').trim()
        if (!lib || lib.length < 2) return
        const raw = String(r[cols.pu] || '').replace(',', '.').replace(/[^\d.]/g, '')
        const prix = parseFloat(raw) || 0
        const unite = cols.unite >= 0 ? String(r[cols.unite] || '').trim() : 'u'
        const typeRaw = cols.type >= 0 ? String(r[cols.type] || '').toLowerCase() : ''
        const type = typeRaw.includes('main') || typeRaw.includes(' mo') ? 'mo' : 'materiau'
        parsed.push({ desig: lib, prix, unite: unite || 'u', type })
      })
      resolve({ parsed, cols, headerRow })
    }
    reader.readAsArrayBuffer(file)
  })
}

function DropZone({ label, hint, accept, onFile, done, filename }) {
  const [dragging, setDragging] = useState(false)
  const inputRef = useRef()

  const handleDrop = (e) => {
    e.preventDefault(); setDragging(false)
    const f = e.dataTransfer.files[0]
    if (f) onFile(f)
  }

  return (
    <div>
      {label && <div style={{ fontSize: 12, fontWeight: 500, color: 'var(--c-text-muted)', marginBottom: 6 }}>{label}</div>}
      <div
        onClick={() => inputRef.current.click()}
        onDragOver={(e) => { e.preventDefault(); setDragging(true) }}
        onDragLeave={() => setDragging(false)}
        onDrop={handleDrop}
        style={{
          border: `2px dashed ${done ? '#1d9e75' : dragging ? '#534AB7' : '#ccc'}`,
          borderStyle: done ? 'solid' : 'dashed',
          borderRadius: 8, padding: '24px 16px', textAlign: 'center', cursor: 'pointer',
          background: done ? '#e1f5ee' : dragging ? '#eeedfe' : 'transparent',
          transition: 'all .2s'
        }}
      >
        <input ref={inputRef} type="file" accept={accept} style={{ display: 'none' }} onChange={e => e.target.files[0] && onFile(e.target.files[0])} />
        <div style={{ fontSize: 13, fontWeight: 500, color: done ? '#0f6e56' : dragging ? '#534AB7' : 'inherit', marginBottom: 2 }}>
          {done ? `✓ ${filename}` : dragging ? 'Déposer ici' : hint}
        </div>
        {!done && <div style={{ fontSize: 12, color: '#888' }}>{accept}</div>}
      </div>
    </div>
  )
}

function Badge({ statut }) {
  const map = {
    'ia-haute': { bg: '#e1f5ee', color: '#0f6e56', label: 'IA ✓' },
    'ia-moyenne': { bg: '#e6f1fb', color: '#185fa5', label: 'IA ~' },
    'ia-basse': { bg: '#faeeda', color: '#854f0b', label: 'IA ?' },
    'importé': { bg: '#f1efe8', color: '#5f5e5a', label: 'Original' },
    'complété': { bg: '#e1f5ee', color: '#0f6e56', label: 'Complété' },
    'en cours': { bg: '#faeeda', color: '#854f0b', label: 'En cours' },
  }
  const s = map[statut] || map['importé']
  return <span style={{ fontSize: 11, padding: '2px 8px', borderRadius: 20, fontWeight: 500, background: s.bg, color: s.color }}>{s.label}</span>
}

export default function App() {
  const [screen, setScreen] = useState('ao')
  const [catalogue, setCatalogue] = useState([])
  const [aos, setAos] = useState([])
  const [currentAO, setCurrentAO] = useState(null)

  // Nouvel AO state
  const [aoNom, setAoNom] = useState('')
  const [dpgfFile, setDpgfFile] = useState(null)
  const [cctpFile, setCctpFile] = useState(null)

  // Complétion state
  const [thinking, setThinking] = useState(false)
  const [logs, setLogs] = useState([])
  const [progress, setProgress] = useState(0)
  const [thinkMsg, setThinkMsg] = useState('')

  // Catalogue state
  const [searchPrix, setSearchPrix] = useState('')
  const [showAddForm, setShowAddForm] = useState(false)
  const [newDesig, setNewDesig] = useState('')
  const [newUnite, setNewUnite] = useState('')
  const [newPrix, setNewPrix] = useState('')
  const [newType, setNewType] = useState('materiau')
  const [orgPreview, setOrgPreview] = useState(null)
  const [catAlert, setCatAlert] = useState(null)

  useEffect(() => {
    try {
      const p = localStorage.getItem(KEY_CAT)
      const a = localStorage.getItem(KEY_AOS)
      setCatalogue(p ? JSON.parse(p) : DEFAULT_CAT)
      setAos(a ? JSON.parse(a) : [])
    } catch { setCatalogue(DEFAULT_CAT) }
  }, [])

  const saveCat = (cat) => { setCatalogue(cat); try { localStorage.setItem(KEY_CAT, JSON.stringify(cat)) } catch {} }
  const saveAos = (list) => { setAos(list); try { localStorage.setItem(KEY_AOS, JSON.stringify(list)) } catch {} }

  const addLog = (msg) => setLogs(l => [...l, msg])

  const lancerCompletion = async () => {
    if (!aoNom.trim()) { alert('Donnez un nom à l\'affaire'); return }
    if (!dpgfFile) { alert('Importez le DPGF Excel'); return }

    const lignes = await parseDPGF(dpgfFile)
    if (!lignes.length) { alert('Aucune ligne détectée dans le DPGF'); return }

    const ao = { id: Date.now(), nom: aoNom, date: new Date().toLocaleDateString('fr-FR'), statut: 'en cours', total: null, lignes: [], fiches: [] }
    const newAos = [ao, ...aos]
    saveAos(newAos)
    setCurrentAO(ao)
    setScreen('completion')
    setThinking(true)
    setLogs([])
    setProgress(5)
    setThinkMsg('Lecture du DPGF…')

    addLog(`> ${lignes.length} lignes détectées`)
    setProgress(15)

    const catStr = catalogue.slice(0, 80).map(p => `${p.desig}|${p.unite}|${p.prix}€`).join('\n')
    addLog(`> Catalogue : ${catalogue.length} articles`)
    setProgress(25)

    const BATCH = 60
    const allResults = []

    for (let start = 0; start < lignes.length; start += BATCH) {
      const batch = lignes.slice(start, start + BATCH)
      const batchStr = batch.map((l, i) => `${start + i}|${l.desig}|${l.unite || '?'}|${l.qte || '?'}|${l.pu || '?'}`).join('\n')

      setThinkMsg(`Lot ${Math.floor(start / BATCH) + 1} / ${Math.ceil(lignes.length / BATCH)} en cours…`)
      addLog(`> Envoi lot ${Math.floor(start / BATCH) + 1} (${batch.length} lignes)…`)

      const formData = new FormData()
      formData.append('lignes', batchStr)
      formData.append('catalogue', catStr)
      formData.append('batchStart', String(start))
      if (cctpFile && start === 0) formData.append('cctp', cctpFile)

      try {
        const resp = await fetch('/api/complete', { method: 'POST', body: formData })
        if (!resp.ok) { const e = await resp.json(); addLog(`> Erreur: ${e.error}`); break }
        const result = await resp.json()
        allResults.push(result)
        addLog(`> Lot ${Math.floor(start / BATCH) + 1} OK`)
        setProgress(25 + Math.round(70 * (start + BATCH) / lignes.length))
      } catch (err) {
        addLog(`> Erreur réseau: ${err.message}`); break
      }
    }

    // Appliquer les résultats
    allResults.forEach(result => {
      ;(result.lignes || []).forEach(r => {
        const l = lignes[r.idx]; if (!l) return
        if (!l.unite || l.unite === '?') l.unite = r.unite
        if (!l.qte) l.qte = r.qte
        if (!l.pu) l.pu = r.pu
        l.total = (l.qte || 0) * (l.pu || 0)
        l.statut = r.confiance === 'haute' ? 'ia-haute' : r.confiance === 'moyenne' ? 'ia-moyenne' : 'ia-basse'
      })
      if (result.fiches && !ao.fiches.length) ao.fiches = result.fiches
    })

    ao.lignes = lignes
    ao.statut = 'complété'
    ao.total = lignes.reduce((s, l) => s + (l.total || 0), 0)
    const updated = newAos.map(a => a.id === ao.id ? ao : a)
    saveAos(updated)
    setCurrentAO({ ...ao })
    setProgress(100)
    addLog(`> Terminé ! Total : ${ao.total.toLocaleString('fr-FR', { style: 'currency', currency: 'EUR' })}`)
    setThinkMsg('Complétion terminée !')
    setTimeout(() => setThinking(false), 800)
  }

  const exportDPGF = () => {
    if (!currentAO?.lignes) return
    const rows = [['Désignation', 'Unité', 'Quantité', 'Prix unitaire HT', 'Total HT', 'Statut']]
    currentAO.lignes.forEach(l => rows.push([l.desig, l.unite || '', l.qte || '', l.pu || '', l.total || '', l.statut]))
    const ws = XLSX.utils.aoa_to_sheet(rows)
    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, ws, 'DPGF')
    XLSX.writeFile(wb, `DPGF_${currentAO.nom.replace(/\s+/g, '_')}.xlsx`)
  }

  const handleOrgFile = async (file) => {
    const { parsed, cols } = await parseOrganilog(file)
    setOrgPreview({ parsed, cols, sample: parsed.slice(0, 5) })
  }

  const confirmOrg = () => {
    if (!orgPreview) return
    let added = 0, updated = 0
    const newCat = [...catalogue]
    orgPreview.parsed.forEach(p => {
      if (!p.desig) return
      const ex = newCat.find(x => x.desig.toLowerCase() === p.desig.toLowerCase())
      if (ex) { ex.prix = p.prix || ex.prix; updated++ }
      else { newCat.push({ id: Date.now() + added, desig: p.desig, unite: p.unite || 'u', prix: p.prix || 0, type: p.type }); added++ }
    })
    saveCat(newCat)
    setOrgPreview(null)
    setCatAlert(`✓ Import réussi — ${added} nouveaux articles, ${updated} mis à jour`)
    setTimeout(() => setCatAlert(null), 4000)
  }

  const addPrix = () => {
    if (!newDesig || !newUnite || !newPrix) { alert('Remplissez tous les champs'); return }
    saveCat([...catalogue, { id: Date.now(), desig: newDesig, unite: newUnite, prix: parseFloat(newPrix), type: newType }])
    setNewDesig(''); setNewUnite(''); setNewPrix('')
    setShowAddForm(false)
  }

  const deletePrix = (id) => { if (confirm('Supprimer ?')) saveCat(catalogue.filter(p => p.id !== id)) }

  const genererFiche = async (nom, setLoading) => {
    setLoading(true)
    try {
      const resp = await fetch('/api/fiche', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ nom }) })
      const data = await resp.json()
      alert(`Fiche technique — ${nom}\n\n${data.fiche}`)
    } catch (e) { alert('Erreur: ' + e.message) }
    setLoading(false)
  }

  const filteredCat = catalogue.filter(p => p.desig.toLowerCase().includes(searchPrix.toLowerCase()))

  const navItems = [
    { id: 'ao', label: 'Appels d\'offre' },
    { id: 'completion', label: 'Complétion DPGF' },
    { id: 'catalogue', label: 'Catalogue prix' },
    { id: 'fiches', label: 'Fiches techniques' },
  ]

  const s = { // styles communs
    card: { background: '#fff', border: '0.5px solid #e5e5e5', borderRadius: 8, padding: '14px 16px', marginBottom: 12 },
    btn: { padding: '7px 14px', borderRadius: 8, border: '0.5px solid #ccc', background: 'transparent', cursor: 'pointer', fontSize: 13, fontFamily: 'inherit' },
    btnPrimary: { padding: '7px 14px', borderRadius: 8, border: 'none', background: '#e6f1fb', color: '#185fa5', cursor: 'pointer', fontSize: 13, fontFamily: 'inherit', fontWeight: 500 },
    btnSuccess: { padding: '7px 14px', borderRadius: 8, border: 'none', background: '#e1f5ee', color: '#0f6e56', cursor: 'pointer', fontSize: 13, fontFamily: 'inherit', fontWeight: 500 },
    input: { padding: '7px 10px', border: '0.5px solid #ccc', borderRadius: 8, fontSize: 13, fontFamily: 'inherit', width: '100%' },
    th: { textAlign: 'left', padding: '8px 10px', fontSize: 11, fontWeight: 500, color: '#888', textTransform: 'uppercase', letterSpacing: '.04em', borderBottom: '0.5px solid #eee', background: '#f9f9f7' },
    td: { padding: '9px 10px', borderBottom: '0.5px solid #f0f0f0', fontSize: 13 },
  }

  return (
    <>
      <Head>
        <title>Plomberie Pro — Appels d'offre</title>
        <meta name="viewport" content="width=device-width,initial-scale=1" />
      </Head>
      <div style={{ display: 'grid', gridTemplateColumns: '200px 1fr', minHeight: '100vh', fontFamily: 'system-ui, sans-serif' }}>
        {/* Sidebar */}
        <nav style={{ background: '#f9f9f7', borderRight: '0.5px solid #e5e5e5', padding: '20px 0' }}>
          <div style={{ fontSize: 11, fontWeight: 600, color: '#888', textTransform: 'uppercase', letterSpacing: '.08em', padding: '0 16px 12px' }}>Plomberie Pro</div>
          {navItems.map(item => (
            <button key={item.id} onClick={() => setScreen(item.id)} style={{
              display: 'block', width: '100%', textAlign: 'left', padding: '9px 16px',
              fontSize: 13, background: 'none', border: 'none', cursor: 'pointer',
              borderLeft: `2px solid ${screen === item.id ? '#534AB7' : 'transparent'}`,
              color: screen === item.id ? '#1a1a1a' : '#666',
              fontWeight: screen === item.id ? 500 : 400,
              fontFamily: 'inherit'
            }}>
              {item.label}
            </button>
          ))}
        </nav>

        {/* Main */}
        <main style={{ padding: 28, background: '#fff', overflowY: 'auto' }}>

          {/* ===== LISTE AO ===== */}
          {screen === 'ao' && (
            <div>
              <h2 style={{ fontSize: 18, fontWeight: 500, marginBottom: 4 }}>Appels d'offre</h2>
              <p style={{ fontSize: 13, color: '#888', marginBottom: 20 }}>{aos.length} AO · {aos.filter(a => a.statut !== 'complété').length} en cours</p>
              <button style={s.btnPrimary} onClick={() => { setAoNom(''); setDpgfFile(null); setCctpFile(null); setScreen('nouveau') }}>+ Nouvel appel d'offre</button>
              {!aos.length ? (
                <div style={{ textAlign: 'center', padding: '60px 20px', color: '#aaa', marginTop: 20 }}>
                  <div style={{ fontSize: 40, marginBottom: 8 }}>📁</div>
                  <div style={{ fontWeight: 500 }}>Aucun appel d'offre</div>
                </div>
              ) : (
                <div style={{ marginTop: 16, border: '0.5px solid #e5e5e5', borderRadius: 8, overflow: 'hidden' }}>
                  <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: 13 }}>
                    <thead><tr>
                      <th style={s.th}>Affaire</th><th style={s.th}>Date</th><th style={s.th}>Statut</th><th style={s.th}>Total HT</th><th style={s.th}></th>
                    </tr></thead>
                    <tbody>
                      {aos.map(ao => (
                        <tr key={ao.id} style={{ cursor: 'pointer' }} onClick={() => { setCurrentAO(ao); setScreen('completion') }}>
                          <td style={{ ...s.td, fontWeight: 500 }}>{ao.nom}</td>
                          <td style={{ ...s.td, color: '#888' }}>{ao.date}</td>
                          <td style={s.td}><Badge statut={ao.statut} /></td>
                          <td style={s.td}>{ao.total ? ao.total.toLocaleString('fr-FR', { style: 'currency', currency: 'EUR' }) : '—'}</td>
                          <td style={s.td}><button style={{ ...s.btn, fontSize: 12, padding: '4px 10px' }}>Ouvrir</button></td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              )}
            </div>
          )}

          {/* ===== NOUVEL AO ===== */}
          {screen === 'nouveau' && (
            <div>
              <h2 style={{ fontSize: 18, fontWeight: 500, marginBottom: 4 }}>Nouvel appel d'offre</h2>
              <p style={{ fontSize: 13, color: '#888', marginBottom: 20 }}>Glissez vos documents ou cliquez pour les sélectionner</p>
              <div style={s.card}>
                <label style={{ fontSize: 13, fontWeight: 500, display: 'block', marginBottom: 6 }}>Nom de l'affaire</label>
                <input style={s.input} value={aoNom} onChange={e => setAoNom(e.target.value)} placeholder="ex: Résidence Les Acacias – Lot plomberie" />
              </div>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12, marginBottom: 16 }}>
                <DropZone label="DPGF Excel" hint="Glisser le DPGF ici" accept=".xlsx, .xls" onFile={f => setDpgfFile(f)} done={!!dpgfFile} filename={dpgfFile?.name} />
                <DropZone label="CCTP PDF (optionnel)" hint="Glisser le CCTP ici" accept=".pdf" onFile={f => setCctpFile(f)} done={!!cctpFile} filename={cctpFile?.name} />
              </div>
              <div style={{ display: 'flex', gap: 8 }}>
                <button style={s.btn} onClick={() => setScreen('ao')}>Annuler</button>
                <button style={s.btnPrimary} onClick={lancerCompletion}>Lancer la complétion IA</button>
              </div>
            </div>
          )}

          {/* ===== COMPLETION ===== */}
          {screen === 'completion' && (
            <div>
              <h2 style={{ fontSize: 18, fontWeight: 500, marginBottom: 4 }}>{currentAO?.nom || 'Complétion DPGF'}</h2>
              <p style={{ fontSize: 13, color: '#888', marginBottom: 20 }}>{currentAO?.date || 'Sélectionnez un AO'}</p>

              {thinking && (
                <div>
                  <div style={{ display: 'flex', alignItems: 'center', gap: 10, padding: 14, background: '#e6f1fb', borderRadius: 8, marginBottom: 12, fontSize: 13, color: '#185fa5' }}>
                    <div style={{ display: 'flex', gap: 4 }}>
                      {[0, 1, 2].map(i => <span key={i} style={{ width: 6, height: 6, borderRadius: '50%', background: '#185fa5', animation: `pulse 1.2s ${i * 0.2}s ease-in-out infinite`, display: 'inline-block' }} />)}
                    </div>
                    <span>{thinkMsg}</span>
                  </div>
                  <div style={{ background: '#f9f9f7', borderRadius: 8, padding: 12, fontSize: 12, color: '#888', lineHeight: 1.8, maxHeight: 120, overflowY: 'auto', marginBottom: 12, fontFamily: 'monospace' }}>
                    {logs.map((l, i) => <div key={i}>{l}</div>)}
                  </div>
                  <div style={{ height: 6, background: '#eee', borderRadius: 3, overflow: 'hidden', marginBottom: 16 }}>
                    <div style={{ height: '100%', background: '#534AB7', borderRadius: 3, width: `${progress}%`, transition: 'width .4s' }} />
                  </div>
                </div>
              )}

              {!thinking && currentAO?.lignes?.length > 0 && (
                <div>
                  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3,1fr)', gap: 8, marginBottom: 16 }}>
                    {[
                      { label: 'Lignes complétées', val: `${currentAO.lignes.filter(l => l.qte && l.pu).length} / ${currentAO.lignes.length}` },
                      { label: 'Confiance haute', val: currentAO.lignes.length ? `${Math.round(currentAO.lignes.filter(l => l.statut === 'ia-haute').length / currentAO.lignes.length * 100)}%` : '—' },
                      { label: 'Total estimé HT', val: currentAO.total ? currentAO.total.toLocaleString('fr-FR', { maximumFractionDigits: 0 }) + ' €' : '—' },
                    ].map(m => (
                      <div key={m.label} style={{ background: '#f9f9f7', borderRadius: 8, padding: 12 }}>
                        <div style={{ fontSize: 11, color: '#888', marginBottom: 2 }}>{m.label}</div>
                        <div style={{ fontSize: 22, fontWeight: 500 }}>{m.val}</div>
                      </div>
                    ))}
                  </div>
                  <div style={{ display: 'flex', gap: 8, marginBottom: 16 }}>
                    <button style={s.btnSuccess} onClick={exportDPGF}>Télécharger DPGF Excel</button>
                    <button style={s.btn} onClick={() => setScreen('fiches')}>Fiches techniques</button>
                  </div>
                  <div style={{ border: '0.5px solid #e5e5e5', borderRadius: 8, overflow: 'auto' }}>
                    <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: 13 }}>
                      <thead><tr>
                        <th style={s.th}>Désignation</th><th style={s.th}>Unité</th><th style={s.th}>Qté</th><th style={s.th}>Prix unit. HT</th><th style={s.th}>Total HT</th><th style={s.th}>Statut</th>
                      </tr></thead>
                      <tbody>
                        {currentAO.lignes.map((l, i) => (
                          <tr key={i}><td style={s.td}>{l.desig}</td><td style={s.td}>{l.unite || '—'}</td><td style={s.td}>{l.qte ?? '—'}</td><td style={s.td}>{l.pu != null ? l.pu.toFixed(2) + ' €' : '—'}</td><td style={s.td}>{l.total ? l.total.toLocaleString('fr-FR', { maximumFractionDigits: 0 }) + ' €' : '—'}</td><td style={s.td}><Badge statut={l.statut} /></td></tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}

              {!thinking && !currentAO?.lignes?.length && (
                <div style={{ textAlign: 'center', padding: '60px 20px', color: '#aaa' }}>
                  <div style={{ fontSize: 40, marginBottom: 8 }}>📋</div>
                  <div style={{ fontWeight: 500, marginBottom: 4 }}>Aucun AO sélectionné</div>
                  <button style={{ ...s.btnPrimary, marginTop: 12 }} onClick={() => setScreen('ao')}>Voir les AO</button>
                </div>
              )}
            </div>
          )}

          {/* ===== CATALOGUE ===== */}
          {screen === 'catalogue' && (
            <div>
              <h2 style={{ fontSize: 18, fontWeight: 500, marginBottom: 4 }}>Catalogue de prix</h2>
              <p style={{ fontSize: 13, color: '#888', marginBottom: 20 }}>Sauvegardé automatiquement · {catalogue.length} articles</p>

              {catAlert && <div style={{ padding: '10px 14px', background: '#e1f5ee', color: '#0f6e56', borderRadius: 8, marginBottom: 12, fontSize: 13 }}>{catAlert}</div>}

              <div style={{ marginBottom: 16 }}>
                <div style={{ fontSize: 13, fontWeight: 500, marginBottom: 8 }}>Import Organilog</div>
                {!orgPreview ? (
                  <DropZone hint="Glisser l'export Organilog ici" accept=".xlsx, .xls" onFile={handleOrgFile} done={false} />
                ) : (
                  <div style={s.card}>
                    <div style={{ fontSize: 13, fontWeight: 500, marginBottom: 8 }}>{orgPreview.parsed.length} articles détectés — aperçu :</div>
                    <div style={{ padding: '8px 12px', background: '#e6f1fb', borderRadius: 6, fontSize: 12, color: '#185fa5', marginBottom: 8 }}>
                      Colonne libellé : {orgPreview.cols.lib + 1} · Colonne prix : {orgPreview.cols.pu + 1}
                    </div>
                    <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: 12 }}>
                      <thead><tr><th style={s.th}>Libellé</th><th style={s.th}>Prix HT</th><th style={s.th}>Unité</th></tr></thead>
                      <tbody>
                        {orgPreview.sample.map((p, i) => (
                          <tr key={i}><td style={s.td}>{p.desig}</td><td style={s.td}>{p.prix > 0 ? p.prix.toFixed(2) + ' €' : '—'}</td><td style={s.td}>{p.unite}</td></tr>
                        ))}
                      </tbody>
                    </table>
                    {orgPreview.parsed.length > 5 && <p style={{ fontSize: 12, color: '#888', marginTop: 6 }}>…et {orgPreview.parsed.length - 5} autres articles</p>}
                    <div style={{ display: 'flex', gap: 8, marginTop: 12 }}>
                      <button style={s.btnPrimary} onClick={confirmOrg}>Confirmer l'import</button>
                      <button style={s.btn} onClick={() => setOrgPreview(null)}>Annuler</button>
                    </div>
                  </div>
                )}
              </div>

              <div style={{ display: 'flex', gap: 8, marginBottom: 12, alignItems: 'center' }}>
                <input style={{ ...s.input, maxWidth: 220 }} placeholder="Rechercher…" value={searchPrix} onChange={e => setSearchPrix(e.target.value)} />
                <button style={s.btn} onClick={() => setShowAddForm(!showAddForm)}>+ Ajouter</button>
              </div>

              {showAddForm && (
                <div style={{ ...s.card, marginBottom: 12 }}>
                  <div style={{ display: 'grid', gridTemplateColumns: '2fr 1fr 1fr 1fr 70px', gap: 8, alignItems: 'end' }}>
                    {[
                      { label: 'Désignation', val: newDesig, set: setNewDesig, ph: 'Tube cuivre 22x1' },
                      { label: 'Unité', val: newUnite, set: setNewUnite, ph: 'ml / u / h' },
                      { label: 'Prix HT (€)', val: newPrix, set: setNewPrix, ph: '0.00', type: 'number' },
                    ].map(f => (
                      <div key={f.label}><label style={{ fontSize: 12, color: '#888', display: 'block', marginBottom: 4 }}>{f.label}</label><input style={s.input} type={f.type || 'text'} value={f.val} onChange={e => f.set(e.target.value)} placeholder={f.ph} /></div>
                    ))}
                    <div><label style={{ fontSize: 12, color: '#888', display: 'block', marginBottom: 4 }}>Type</label><select style={s.input} value={newType} onChange={e => setNewType(e.target.value)}><option value="materiau">Matériau</option><option value="mo">Main d'œuvre</option></select></div>
                    <button style={{ ...s.btnPrimary, height: 36, marginTop: 20 }} onClick={addPrix}>OK</button>
                  </div>
                </div>
              )}

              <div style={{ border: '0.5px solid #e5e5e5', borderRadius: 8, overflow: 'hidden' }}>
                <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: 13 }}>
                  <thead><tr><th style={s.th}>Désignation</th><th style={s.th}>Type</th><th style={s.th}>Unité</th><th style={s.th}>Prix HT</th><th style={s.th}></th></tr></thead>
                  <tbody>
                    {filteredCat.length ? filteredCat.map(p => (
                      <tr key={p.id}>
                        <td style={s.td}>{p.desig}</td>
                        <td style={s.td}><span style={{ fontSize: 11, padding: '1px 7px', borderRadius: 20, border: '0.5px solid #ddd', color: '#888' }}>{p.type === 'mo' ? 'Main d\'œuvre' : 'Matériau'}</span></td>
                        <td style={s.td}>{p.unite}</td>
                        <td style={s.td}>{p.prix.toFixed(2)} €</td>
                        <td style={s.td}><button style={{ ...s.btn, fontSize: 11, padding: '3px 8px', color: '#c00' }} onClick={() => deletePrix(p.id)}>Suppr.</button></td>
                      </tr>
                    )) : <tr><td colSpan={5} style={{ ...s.td, textAlign: 'center', color: '#aaa', padding: 20 }}>Aucun article</td></tr>}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* ===== FICHES ===== */}
          {screen === 'fiches' && (
            <div>
              <h2 style={{ fontSize: 18, fontWeight: 500, marginBottom: 4 }}>Fiches techniques</h2>
              <p style={{ fontSize: 13, color: '#888', marginBottom: 20 }}>
                {currentAO?.fiches?.length ? `${currentAO.fiches.length} fiches · ${currentAO.nom}` : 'Générées depuis le CCTP'}
              </p>
              {!currentAO?.fiches?.length ? (
                <div style={{ textAlign: 'center', padding: '60px 20px', color: '#aaa' }}>
                  <div style={{ fontSize: 40, marginBottom: 8 }}>📄</div>
                  <div style={{ fontWeight: 500 }}>Aucune fiche</div>
                  <div style={{ fontSize: 13 }}>Lancez une complétion pour générer les fiches</div>
                </div>
              ) : (
                <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(200px,1fr))', gap: 10 }}>
                  {currentAO.fiches.map(f => <FicheCard key={f} nom={f} onGenerate={genererFiche} cardStyle={s.card} btnStyle={s.btn} />)}
                </div>
              )}
            </div>
          )}
        </main>
      </div>

      <style>{`
        @keyframes pulse { 0%,80%,100%{opacity:.3;transform:scale(.8)} 40%{opacity:1;transform:scale(1)} }
        * { box-sizing: border-box; }
        body { margin: 0; }
      `}</style>
    </>
  )
}

function FicheCard({ nom, onGenerate, cardStyle, btnStyle }) {
  const [loading, setLoading] = useState(false)
  return (
    <div style={cardStyle}>
      <div style={{ fontSize: 13, fontWeight: 500, marginBottom: 4 }}>{nom}</div>
      <div style={{ fontSize: 12, color: '#888', marginBottom: 10 }}>Équipement technique</div>
      <button style={{ ...btnStyle, fontSize: 12, padding: '4px 10px', width: '100%' }} disabled={loading} onClick={() => onGenerate(nom, setLoading)}>
        {loading ? 'Génération…' : 'Générer fiche ↗'}
      </button>
    </div>
  )
}
