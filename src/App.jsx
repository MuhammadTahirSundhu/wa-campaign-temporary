import { useState, useRef, useCallback, useEffect } from 'react'
import Papa from 'papaparse'
import * as XLSX from 'xlsx'

// ── helpers ─────────────────────────────────────────────────────────────────
const randomDelay = () => 3000 + Math.random() * 2000   // 3 – 5 s
const sleep = ms => new Promise(r => setTimeout(r, ms))
const fmt  = n  => String(n).padStart(2, '0')

// ── tiny icon components ─────────────────────────────────────────────────────
const Icon = ({ d, size = 16, color = 'currentColor' }) => (
  <svg width={size} height={size} viewBox="0 0 24 24" fill="none"
    stroke={color} strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
    <path d={d} />
  </svg>
)

const STATUS_META = {
  pending: { label: 'Pending',  color: '#3d5560',  dot: '#3d5560'  },
  sending: { label: 'Sending…', color: '#f59e0b',  dot: '#f59e0b'  },
  sent:    { label: 'Sent ✓',   color: '#25d366',  dot: '#25d366'  },
  failed:  { label: 'Failed',   color: '#ef4444',  dot: '#ef4444'  },
}

// ── sub-components ───────────────────────────────────────────────────────────

function Pill({ status }) {
  const m = STATUS_META[status] || STATUS_META.pending
  return (
    <span style={{
      display: 'inline-flex', alignItems: 'center', gap: 5,
      padding: '2px 10px', borderRadius: 99,
      background: m.color + '18', border: `1px solid ${m.color}40`,
      color: m.color, fontSize: 11, fontWeight: 500, letterSpacing: '0.04em',
      fontFamily: 'var(--font-mono)',
    }}>
      <span style={{
        width: 6, height: 6, borderRadius: '50%', background: m.color,
        boxShadow: status === 'sending' ? `0 0 6px ${m.color}` : 'none',
        animation: status === 'sending' ? 'pulse 1s infinite' : 'none',
      }} />
      {m.label}
    </span>
  )
}

function DropZone({ onFile }) {
  const [over, setOver] = useState(false)
  const ref = useRef()

  const handle = f => {
    if (!f) return
    const ext = f.name.split('.').pop().toLowerCase()
    if (!['csv','xlsx','xls'].includes(ext)) { alert('Please upload a CSV or Excel file.'); return }
    onFile(f)
  }

  return (
    <div
      onDragOver={e => { e.preventDefault(); setOver(true) }}
      onDragLeave={() => setOver(false)}
      onDrop={e => { e.preventDefault(); setOver(false); handle(e.dataTransfer.files[0]) }}
      onClick={() => ref.current.click()}
      style={{
        border: `2px dashed ${over ? 'var(--green)' : 'var(--border2)'}`,
        borderRadius: 12, padding: '48px 32px', textAlign: 'center',
        cursor: 'pointer', transition: 'all .2s',
        background: over ? 'var(--green-glow)' : 'var(--surface)',
        color: over ? 'var(--green)' : 'var(--text-dim)',
      }}>
      <input ref={ref} type="file" accept=".csv,.xlsx,.xls" style={{ display: 'none' }}
        onChange={e => handle(e.target.files[0])} />
      <div style={{ fontSize: 32, marginBottom: 12 }}>📂</div>
      <div style={{ fontFamily: 'var(--font-display)', fontSize: 15, fontWeight: 600, marginBottom: 6 }}>
        Drop your contacts file here
      </div>
      <div style={{ fontSize: 12, color: 'var(--text-muted)' }}>
        Supports .csv &nbsp;·&nbsp; .xlsx &nbsp;·&nbsp; .xls &nbsp;&nbsp;— requires <code style={{color:'var(--green)'}}>Name</code> and <code style={{color:'var(--green)'}}>Contact</code> columns
      </div>
    </div>
  )
}

function ContactsTable({ contacts }) {
  return (
    <div style={{ overflowX: 'auto', borderRadius: 10, border: '1px solid var(--border)' }}>
      <table style={{ width: '100%', borderCollapse: 'collapse' }}>
        <thead>
          <tr style={{ background: 'var(--surface2)', borderBottom: '1px solid var(--border)' }}>
            <th style={th}>#</th>
            <th style={th}>Name</th>
            <th style={th}>Contact</th>
          </tr>
        </thead>
        <tbody>
          {contacts.map((c, i) => (
            <tr key={c._id} style={{ borderBottom: '1px solid var(--border)', transition: 'background .15s' }}
              onMouseEnter={e => e.currentTarget.style.background = 'var(--surface2)'}
              onMouseLeave={e => e.currentTarget.style.background = 'transparent'}>
              <td style={{ ...td, color: 'var(--text-muted)', width: 40 }}>{fmt(i + 1)}</td>
              <td style={td}>{c.Name || c.name || '—'}</td>
              <td style={{ ...td, color: 'var(--green)', fontFamily: 'var(--font-mono)' }}>
                {c.Contact || c.contact || c.phone || '—'}
              </td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  )
}

const th = { padding: '10px 16px', textAlign: 'left', fontSize: 11, fontWeight: 600, color: 'var(--text-muted)', letterSpacing: '0.08em', textTransform: 'uppercase' }
const td = { padding: '10px 16px', fontSize: 13, color: 'var(--text)' }

// ── Campaign Panel ────────────────────────────────────────────────────────────
function CampaignPanel({ contacts, webhookUrl }) {
  const [name, setName]               = useState('')
  const [selected, setSelected]       = useState([])
  const [results, setResults]         = useState([])   // { _id, contact, status }
  const [phase, setPhase]             = useState('idle') // idle | running | done
  const [countdown, setCountdown]     = useState(null)  // seconds till next send
  const [currentIdx, setCurrentIdx]   = useState(null)
  const abortRef                      = useRef(false)
  const timerRef                      = useRef(null)

  const toggleSelect = id => {
    setSelected(prev => prev.includes(id) ? prev.filter(x => x !== id) : [...prev, id])
  }
  const selectAll   = () => setSelected(contacts.map(c => c._id))
  const selectNone  = () => setSelected([])

  const sentCount   = results.filter(r => r.status === 'sent').length
  const failCount   = results.filter(r => r.status === 'failed').length
  const total       = results.length

  const startCampaign = async () => {
    if (!name.trim()) { alert('Enter a campaign name.'); return }
    if (selected.length === 0) { alert('Select at least one contact.'); return }
    if (selected.length > 5) { 
      alert('⚠️ Sending more than 5 messages at once is currently restricted. Please select 5 or fewer contacts.'); 
      return 
    }
    if (!webhookUrl.trim()) { alert('Set the n8n Webhook URL first (top of page).'); return }

    abortRef.current = false
    setPhase('running')
    setCurrentIdx(null)
    setCountdown(null)

    const list = selected.map(id => ({
      _id: id,
      contact: contacts.find(c => c._id === id),
      status: 'pending',
    }))
    setResults(list)

    for (let i = 0; i < list.length; i++) {
      if (abortRef.current) break

      const item = list[i]
      setCurrentIdx(i)

      // Mark as sending
      setResults(prev => prev.map(r => r._id === item._id ? { ...r, status: 'sending' } : r))

      try {
        const res  = await fetch(webhookUrl.trim(), {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            campaign: name.trim(),
            name:    item.contact.Name    || item.contact.name    || '',
            contact: item.contact.Contact || item.contact.contact || item.contact.phone || '',
          }),
        })
        const json = await res.json()
        
        // Handle various response formats (object, array, or nested in 'item')
        const raw = json?.item ? json.item : json
        const data = Array.isArray(raw) ? raw[0] : raw
        const msg = data?.messages?.[0]
        
        const ok = json?.message === 'accepted' || 
                   data?.message === 'accepted' || 
                   msg?.message_status === 'accepted' ||
                   msg?.id // If we got a message ID, it's usually a success
        
        setResults(prev => prev.map(r => r._id === item._id ? { 
          ...r, 
          status: ok ? 'sent' : 'failed',
          msgId: msg?.id 
        } : r))
      } catch (err) {
        console.error('Send error:', err)
        setResults(prev => prev.map(r => r._id === item._id ? { ...r, status: 'failed' } : r))
      }

      // Countdown delay between sends (except after last)
      if (i < list.length - 1 && !abortRef.current) {
        const delay = randomDelay()                        // ms
        let remaining = Math.ceil(delay / 1000)
        setCountdown(remaining)

        await new Promise(resolve => {
          const tick = setInterval(() => {
            remaining -= 1
            setCountdown(remaining > 0 ? remaining : null)
            if (remaining <= 0) { clearInterval(tick); resolve() }
          }, 1000)
          timerRef.current = tick
        })
      }
    }

    setCurrentIdx(null)
    setCountdown(null)
    setPhase('done')
  }

  const reset = () => { setPhase('idle'); setResults([]); setName(''); setSelected([]) }

  if (contacts.length === 0) {
    return (
      <div style={{ textAlign: 'center', padding: '60px 20px', color: 'var(--text-muted)' }}>
        <div style={{ fontSize: 28, marginBottom: 10 }}>⬆</div>
        Upload contacts first to create a campaign.
      </div>
    )
  }

  return (
    <div style={{ display: 'flex', gap: 24, flexWrap: 'wrap' }}>
      {/* Left: form */}
      <div style={{ flex: '1 1 320px', display: 'flex', flexDirection: 'column', gap: 20 }}>
        <Card title="Campaign Details">
          <label style={labelStyle}>Campaign Name</label>
          <input
            value={name} onChange={e => setName(e.target.value)}
            placeholder="e.g. Eid Promo 2025"
            disabled={phase === 'running'}
            style={inputStyle} />
        </Card>

        <Card title={`Select Contacts (${selected.length} / ${contacts.length})`}
          subtitle={selected.length > 5 ? "Limit: Max 5 contacts" : ""}
          action={
            <div style={{ display: 'flex', gap: 8 }}>
              <TinyBtn onClick={selectAll}>All</TinyBtn>
              <TinyBtn onClick={selectNone}>None</TinyBtn>
            </div>
          }>
          <div style={{ maxHeight: 300, overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: 2 }}>
            {contacts.map(c => {
              const checked = selected.includes(c._id)
              return (
                <label key={c._id} style={{
                  display: 'flex', alignItems: 'center', gap: 10,
                  padding: '8px 10px', borderRadius: 7, cursor: 'pointer',
                  background: checked ? 'var(--green-glow)' : 'transparent',
                  border: `1px solid ${checked ? 'var(--green)40' : 'transparent'}`,
                  transition: 'all .15s',
                }}>
                  <input type="checkbox" checked={checked}
                    onChange={() => toggleSelect(c._id)} disabled={phase === 'running'}
                    style={{ accentColor: 'var(--green)', width: 14, height: 14 }} />
                  <span style={{ flex: 1, fontSize: 13 }}>{c.Name || c.name}</span>
                  <span style={{ color: 'var(--text-muted)', fontSize: 11 }}>
                    {c.Contact || c.contact || c.phone}
                  </span>
                </label>
              )
            })}
          </div>
        </Card>

        {phase === 'idle' && (
          <button 
            onClick={startCampaign} 
            disabled={selected.length > 5}
            style={{ 
              ...sendBtnStyle, 
              opacity: selected.length > 5 ? 0.5 : 1,
              cursor: selected.length > 5 ? 'not-allowed' : 'pointer',
              filter: selected.length > 5 ? 'grayscale(1)' : 'none'
            }}>
            <span>⚡</span> Send Campaign to {selected.length} Contact{selected.length !== 1 ? 's' : ''}
          </button>
        )}
        {phase === 'done' && (
          <button onClick={reset} style={{ ...sendBtnStyle, background: 'var(--surface2)', color: 'var(--text)', border: '1px solid var(--border2)' }}>
            ↺ &nbsp;New Campaign
          </button>
        )}
      </div>

      {/* Right: live results */}
      {results.length > 0 && (
        <div style={{ flex: '1 1 340px', display: 'flex', flexDirection: 'column', gap: 16 }}>
          {/* Progress bar */}
          <Card title="Live Progress">
            <div style={{ display: 'flex', gap: 16, marginBottom: 14, flexWrap: 'wrap' }}>
              <Stat label="Total" value={total} color="var(--text)" />
              <Stat label="Sent"  value={sentCount} color="var(--green)" />
              <Stat label="Failed" value={failCount} color="var(--red)" />
              <Stat label="Remaining" value={total - sentCount - failCount} color="var(--amber)" />
            </div>
            <div style={{ height: 8, background: 'var(--border)', borderRadius: 99, overflow: 'hidden' }}>
              <div style={{
                height: '100%', borderRadius: 99,
                width: `${total ? ((sentCount + failCount) / total) * 100 : 0}%`,
                background: `linear-gradient(90deg, var(--green), var(--green-dim))`,
                transition: 'width .4s ease',
                boxShadow: '0 0 8px var(--green)',
              }} />
            </div>
            <div style={{ marginTop: 10, fontSize: 12, color: 'var(--text-muted)' }}>
              {phase === 'running' && countdown !== null && (
                <span style={{ color: 'var(--amber)' }}>
                  ⏱ Next message in {countdown}s &nbsp;(rate-limit protection)
                </span>
              )}
              {phase === 'done' && <span style={{ color: 'var(--green)' }}>✓ Campaign complete!</span>}
            </div>
          </Card>

          {/* Per-contact status list */}
          <Card title="Message Log">
            <div style={{ display: 'flex', flexDirection: 'column', gap: 6, maxHeight: 360, overflowY: 'auto' }}>
              {results.map((r, i) => (
                <div key={r._id} style={{
                  display: 'flex', alignItems: 'center', gap: 10,
                  padding: '8px 12px', borderRadius: 8,
                  background: currentIdx === i ? 'var(--green-glow)' : 'var(--surface)',
                  border: `1px solid ${currentIdx === i ? 'var(--green)40' : 'var(--border)'}`,
                  transition: 'all .2s',
                }}>
                  <span style={{ color: 'var(--text-muted)', fontSize: 11, width: 20 }}>{fmt(i + 1)}</span>
                  <div style={{ flex: 1 }}>
                    <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
                      <span style={{ fontSize: 13 }}>{r.contact?.Name || r.contact?.name}</span>
                      {r.msgId && (
                        <span title={r.msgId} style={{ 
                          fontSize: 9, color: 'var(--text-muted)', background: 'var(--surface2)', 
                          padding: '1px 5px', borderRadius: 4, fontFamily: 'var(--font-mono)',
                          border: '1px solid var(--border)'
                        }}>
                          ID: {r.msgId.split('.').pop().slice(-8)}
                        </span>
                      )}
                    </div>
                    <div style={{ fontSize: 11, color: 'var(--text-muted)' }}>
                      {r.contact?.Contact || r.contact?.contact || r.contact?.phone}
                    </div>
                  </div>
                  <Pill status={r.status} />
                </div>
              ))}
            </div>
          </Card>
        </div>
      )}
    </div>
  )
}

// ── tiny helpers ─────────────────────────────────────────────────────────────
function Card({ title, subtitle, children, action }) {
  return (
    <div style={{
      background: 'var(--surface)', border: '1px solid var(--border)',
      borderRadius: 12, padding: 20,
    }}>
      <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginBottom: 14 }}>
        <div>
          <div style={{ fontFamily: 'var(--font-display)', fontSize: 13, fontWeight: 700, color: 'var(--text-dim)', letterSpacing: '0.06em', textTransform: 'uppercase' }}>
            {title}
          </div>
          {subtitle && <div style={{ fontSize: 10, color: 'var(--red)', marginTop: 4, fontWeight: 600 }}>{subtitle}</div>}
        </div>
        {action}
      </div>
      {children}
    </div>
  )
}

function Stat({ label, value, color }) {
  return (
    <div style={{ textAlign: 'center' }}>
      <div style={{ fontSize: 22, fontWeight: 700, fontFamily: 'var(--font-display)', color }}>{value}</div>
      <div style={{ fontSize: 10, color: 'var(--text-muted)', textTransform: 'uppercase', letterSpacing: '0.06em' }}>{label}</div>
    </div>
  )
}

function TinyBtn({ onClick, children }) {
  return (
    <button onClick={onClick} style={{
      padding: '3px 10px', borderRadius: 6, border: '1px solid var(--border2)',
      background: 'transparent', color: 'var(--text-dim)', cursor: 'pointer',
      fontSize: 11, fontFamily: 'var(--font-mono)',
    }}>
      {children}
    </button>
  )
}

const labelStyle = { display: 'block', fontSize: 11, color: 'var(--text-muted)', marginBottom: 6, letterSpacing: '0.06em', textTransform: 'uppercase' }
const inputStyle = {
  width: '100%', padding: '10px 14px', borderRadius: 8,
  background: 'var(--surface2)', border: '1px solid var(--border2)',
  color: 'var(--text)', fontFamily: 'var(--font-mono)', fontSize: 13,
  outline: 'none', transition: 'border .2s',
}
const sendBtnStyle = {
  padding: '14px 24px', borderRadius: 10, border: 'none',
  background: 'var(--green)', color: '#000',
  fontFamily: 'var(--font-display)', fontSize: 14, fontWeight: 700,
  cursor: 'pointer', display: 'flex', alignItems: 'center', gap: 8,
  justifyContent: 'center', boxShadow: '0 0 20px var(--green-glow)',
  transition: 'opacity .2s',
}

// ── ROOT APP ─────────────────────────────────────────────────────────────────
export default function App() {
  const [contacts, setContacts] = useState([])
  const [tab, setTab]           = useState('contacts')
  const [webhookUrl, setWebhookUrl] = useState('')
  const [webhookOpen, setWebhookOpen] = useState(true)

  const handleFile = useCallback(file => {
    const ext = file.name.split('.').pop().toLowerCase()
    if (ext === 'csv') {
      Papa.parse(file, {
        header: true, skipEmptyLines: true,
        complete: r => setContacts(r.data.map((row, i) => ({ ...row, _id: i }))),
      })
    } else {
      const reader = new FileReader()
      reader.onload = e => {
        const wb   = XLSX.read(e.target.result, { type: 'binary' })
        const ws   = wb.Sheets[wb.SheetNames[0]]
        const data = XLSX.utils.sheet_to_json(ws)
        setContacts(data.map((row, i) => ({ ...row, _id: i })))
      }
      reader.readAsBinaryString(file)
    }
    setTab('contacts')
  }, [])

  const tabStyle = active => ({
    padding: '8px 20px', borderRadius: 8, border: 'none', cursor: 'pointer',
    fontFamily: 'var(--font-mono)', fontSize: 12, fontWeight: 500,
    background: active ? 'var(--green)' : 'transparent',
    color: active ? '#000' : 'var(--text-dim)',
    transition: 'all .2s',
  })

  return (
    <div style={{ minHeight: '100vh', padding: '0 0 60px' }}>
      {/* Header */}
      <header style={{
        borderBottom: '1px solid var(--border)',
        background: 'var(--surface)',
        padding: '0 32px',
        display: 'flex', alignItems: 'center', gap: 20,
        position: 'sticky', top: 0, zIndex: 100,
        backdropFilter: 'blur(12px)',
      }}>
        <div style={{ padding: '16px 0', display: 'flex', alignItems: 'center', gap: 12 }}>
          <div style={{
            width: 34, height: 34, borderRadius: 8,
            background: 'var(--green)', display: 'flex', alignItems: 'center', justifyContent: 'center',
            fontSize: 18, boxShadow: '0 0 12px var(--green-glow)',
          }}>💬</div>
          <div>
            <div style={{ fontFamily: 'var(--font-display)', fontSize: 15, fontWeight: 800, letterSpacing: '-0.02em' }}>
              WA Campaign
            </div>
            <div style={{ fontSize: 10, color: 'var(--text-muted)', letterSpacing: '0.06em' }}>
              BULK MESSAGE SENDER
            </div>
          </div>
        </div>

        <div style={{ flex: 1 }} />

        {/* Tabs */}
        <div style={{ display: 'flex', gap: 4, background: 'var(--surface2)', borderRadius: 10, padding: 4, border: '1px solid var(--border)' }}>
          <button style={tabStyle(tab === 'contacts')} onClick={() => setTab('contacts')}>
            📋 Contacts {contacts.length > 0 && `(${contacts.length})`}
          </button>
          <button style={tabStyle(tab === 'campaign')} onClick={() => setTab('campaign')}>
            ⚡ Campaign
          </button>
        </div>
      </header>

      <main style={{ maxWidth: 1100, margin: '0 auto', padding: '32px 24px', display: 'flex', flexDirection: 'column', gap: 24 }}>

        {/* Webhook URL config */}
        <div style={{
          background: 'var(--surface)', border: '1px solid var(--border)', borderRadius: 12,
          overflow: 'hidden',
        }}>
          <button
            onClick={() => setWebhookOpen(o => !o)}
            style={{
              width: '100%', padding: '14px 20px', background: 'transparent', border: 'none',
              display: 'flex', alignItems: 'center', gap: 10, cursor: 'pointer',
              color: 'var(--text-dim)',
            }}>
            <span style={{ fontSize: 14 }}>🔗</span>
            <span style={{ fontFamily: 'var(--font-display)', fontSize: 12, fontWeight: 700, textTransform: 'uppercase', letterSpacing: '0.06em' }}>
              n8n Webhook Configuration
            </span>
            {webhookUrl && <span style={{ marginLeft: 8, fontSize: 10, color: 'var(--green)' }}>● Connected</span>}
            <span style={{ marginLeft: 'auto', color: 'var(--text-muted)', fontSize: 12 }}>{webhookOpen ? '▲' : '▼'}</span>
          </button>
          {webhookOpen && (
            <div style={{ padding: '0 20px 16px', borderTop: '1px solid var(--border)' }}>
              <div style={{ paddingTop: 14, display: 'flex', gap: 10, alignItems: 'center' }}>
                <input
                  value={webhookUrl}
                  onChange={e => setWebhookUrl(e.target.value)}
                  placeholder="https://your-n8n-instance.com/webhook/xxxx-xxxx"
                  style={{ ...inputStyle, flex: 1 }}
                />
                {webhookUrl && (
                  <span style={{ color: 'var(--green)', fontSize: 20 }}>✓</span>
                )}
              </div>
              <div style={{ fontSize: 11, color: 'var(--text-muted)', marginTop: 8 }}>
                Paste your n8n Webhook URL. Supports standard JSON responses or WhatsApp API format: <code style={{color:'var(--green)'}}>{'{"message": "accepted"}'}</code> or <code style={{color:'var(--green)'}}>{'[{"messages":[{"id":"...","message_status":"accepted"}]}]'}</code>.
              </div>
            </div>
          )}
        </div>

        {/* Contacts tab */}
        {tab === 'contacts' && (
          <div style={{ display: 'flex', flexDirection: 'column', gap: 20 }}>
            <DropZone onFile={handleFile} />
            {contacts.length > 0 && (
              <Card title={`Contact List — ${contacts.length} records`}
                action={
                  <button onClick={() => setContacts([])}
                    style={{ ...inputStyle, width: 'auto', padding: '4px 12px', cursor: 'pointer', fontSize: 11, color: 'var(--red)', borderColor: 'var(--red)30' }}>
                    Clear
                  </button>
                }>
                <ContactsTable contacts={contacts} />
              </Card>
            )}
          </div>
        )}

        {/* Campaign tab */}
        {tab === 'campaign' && (
          <CampaignPanel contacts={contacts} webhookUrl={webhookUrl} />
        )}
      </main>

      <style>{`
        @keyframes pulse {
          0%, 100% { opacity: 1; }
          50% { opacity: 0.3; }
        }
        input:focus { border-color: var(--green) !important; box-shadow: 0 0 0 2px var(--green-glow); }
        button:hover { opacity: 0.85; }
      `}</style>
    </div>
  )
}
