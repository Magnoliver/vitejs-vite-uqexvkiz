// @ts-ignore
import { useState, useCallback, useRef, useEffect } from 'react';
// @ts-ignore
import * as XLSX from 'xlsx';
// @ts-ignore
import {
  BarChart,
  Bar,
  XAxis,
  YAxis,
  Tooltip,
  ResponsiveContainer,
  Cell,
  LineChart,
  Line,
  CartesianGrid,
  PieChart,
  Pie,
} from 'recharts';

/* ═══════════════════════════════════════════════════════════
   CLIENT DATABASE — edit this to add/remove clients & passwords
   Each client has: id, name, password, color, logo emoji
   ═══════════════════════════════════════════════════════════ */
const CLIENTS = [
  {
    id: 'Ophelia',
    name: 'Ophelia',
    password: 'senha1',
    color: '#3B82F6',
    logo: '🏢',
  },
  {
    id: 'Dani',
    name: 'Dani',
    password: 'senha2',
    color: '#10B981',
    logo: '🏪',
  },
  {
    id: 'Julia',
    name: 'Julia',
    password: 'senha3',
    color: '#F59E0B',
    logo: '🏬',
  },
];

/* ═══════════════════════════════════════════════════════════
   THEME
   ═══════════════════════════════════════════════════════════ */
const T = {
  bg: '#060810',
  surface: '#0C0F1A',
  card: '#101422',
  border: '#1A2035',
  borderHi: '#263050',
  text: '#EEF2FF',
  textMid: '#6B7A99',
  textDim: '#2E3A55',
  green: '#10B981',
  greenLo: 'rgba(16,185,129,0.12)',
  red: '#F43F5E',
  redLo: 'rgba(244,63,94,0.12)',
  yellow: '#F59E0B',
  yellowLo: 'rgba(245,158,11,0.10)',
  cyan: '#06B6D4',
  cyanLo: 'rgba(6,182,212,0.10)',
  purple: '#8B5CF6',
  purpleLo: 'rgba(139,92,246,0.10)',
};

/* ═══════════════════════════════════════════════════════════
   FORMATTERS
   ═══════════════════════════════════════════════════════════ */
const fmt = {
  brl: (v) =>
    v == null
      ? '—'
      : `R$\u00A0${Number(v).toLocaleString('pt-BR', {
          minimumFractionDigits: 2,
          maximumFractionDigits: 2,
        })}`,
  brlS: (v) => {
    if (v == null) return '—';
    if (v >= 1000) return `R$${(v / 1000).toFixed(1)}k`;
    return `R$${Number(v).toFixed(0)}`;
  },
  pct: (v) => (v == null ? '—' : `${Number(v).toFixed(2)}%`),
  pctS: (v) => (v == null ? '—' : `${Number(v).toFixed(1)}%`),
  num: (v) => (v == null ? '—' : Number(v).toLocaleString('pt-BR')),
  numS: (v) => {
    if (v == null) return '—';
    if (v >= 1000000) return `${(v / 1000000).toFixed(1)}M`;
    if (v >= 1000) return `${(v / 1000).toFixed(1)}k`;
    return String(Math.round(v));
  },
  x: (v) => (v == null ? '—' : `${Number(v).toFixed(2)}x`),
  clean: (v) => {
    if (v == null || v === '' || v === '-') return null;
    const n = parseFloat(
      String(v)
        .replace(/[^\d.,-]/g, '')
        .replace(',', '.')
    );
    return isNaN(n) ? null : n;
  },
};

/* ═══════════════════════════════════════════════════════════
   COLUMN MAP (Meta Ads export PT + EN)
   ═══════════════════════════════════════════════════════════ */
const COL_MAP = {
  'nome da campanha': 'campaign',
  'campaign name': 'campaign',
  'nome do conjunto de anúncios': 'adset',
  'ad set name': 'adset',
  'nome do anúncio': 'ad',
  'ad name': 'ad',
  'valor usado (brl)': 'spend',
  'valor gasto (brl)': 'spend',
  'amount spent (brl)': 'spend',
  'amount spent': 'spend',
  'valor usado': 'spend',
  investimento: 'spend',
  spend: 'spend',
  'valor gasto': 'spend',
  impressões: 'impressions',
  impressions: 'impressions',
  'cliques no link': 'clicks',
  'link clicks': 'clicks',
  'cliques (todos)': 'clicks',
  'clicks (all)': 'clicks',
  cliques: 'clicks',
  'ctr (taxa de cliques no link)': 'ctr',
  'ctr (link click-through rate)': 'ctr',
  'ctr (todos)': 'ctr',
  ctr: 'ctr',
  'cpm (custo por 1.000 impressões)': 'cpm',
  'cpm (cost per 1,000 impressions)': 'cpm',
  cpm: 'cpm',
  'cpc (custo por clique no link)': 'cpc',
  'cpc (cost per link click)': 'cpc',
  'cpc (todos)': 'cpc',
  cpc: 'cpc',
  alcance: 'reach',
  reach: 'reach',
  frequência: 'frequency',
  frequency: 'frequency',
  leads: 'leads',
  resultados: 'results',
  results: 'results',
  'cadastros de lead': 'leads',
  lead: 'leads',
  'valor de conversão de compras': 'revenue',
  'purchase roas (return on ad spend)': 'roas_raw',
  'roas de compra (retorno do investimento em anúncios)': 'roas_raw',
  roas: 'roas_raw',
  compras: 'purchases',
  purchases: 'purchases',
  'custo por lead': 'cpl',
  'cost per lead': 'cpl',
  'custo por resultado': 'cpa',
  'cost per result': 'cpa',
  'período de tempo': 'date',
  'reporting starts': 'date',
  data: 'date',
};

const normKey = (s) => s.trim().toLowerCase().replace(/\s+/g, ' ');

function buildHeaderMap(headers) {
  const m = {};
  headers.forEach((h) => {
    const k = COL_MAP[normKey(h)];
    if (k) m[h] = k;
  });
  return m;
}

function processRows(raw) {
  const hMap = buildHeaderMap(Object.keys(raw[0] || {}));
  return raw
    .map((r) => {
      const o = {};
      for (const [col, key] of Object.entries(hMap)) o[key] = r[col];
      o.name = o.ad || o.adset || o.campaign || '—';
      [
        'spend',
        'impressions',
        'clicks',
        'ctr',
        'cpm',
        'cpc',
        'reach',
        'frequency',
        'leads',
        'results',
        'revenue',
        'roas_raw',
        'purchases',
        'cpl',
        'cpa',
      ].forEach((f) => {
        if (o[f] !== undefined) o[f] = fmt.clean(o[f]);
      });
      if (!o.roas && o.roas_raw) o.roas = o.roas_raw;
      if (!o.roas && o.revenue && o.spend) o.roas = o.revenue / o.spend;
      if (!o.roi && o.revenue && o.spend)
        o.roi = ((o.revenue - o.spend) / o.spend) * 100;
      if (!o.cpl && o.leads && o.spend) o.cpl = o.spend / o.leads;
      if (!o.cpa && (o.purchases || o.results) && o.spend)
        o.cpa = o.spend / (o.purchases || o.results);
      o.connectRate =
        o.ctr ??
        (o.clicks && o.impressions ? (o.clicks / o.impressions) * 100 : null);
      o.results = o.results || o.purchases || o.leads || null;
      return o;
    })
    .filter((r) => r.spend != null || r.impressions != null);
}

function aggregate(rows) {
  const s = (k) => rows.reduce((a, r) => a + (r[k] || 0), 0);
  const spend = s('spend'),
    impressions = s('impressions'),
    clicks = s('clicks'),
    leads = s('leads'),
    purchases = s('purchases'),
    revenue = s('revenue'),
    reach = s('reach'),
    results = s('results');
  return {
    spend,
    impressions,
    clicks,
    reach,
    leads: leads || null,
    purchases: purchases || null,
    revenue: revenue || null,
    results: results || null,
    ctr: impressions ? (clicks / impressions) * 100 : null,
    cpm: impressions ? (spend / impressions) * 1000 : null,
    cpc: clicks ? spend / clicks : null,
    roas: revenue && spend ? revenue / spend : null,
    roi: revenue && spend ? ((revenue - spend) / spend) * 100 : null,
    cpl: leads && spend ? spend / leads : null,
    cpa:
      (purchases || results) && spend ? spend / (purchases || results) : null,
    frequency: reach ? impressions / reach : null,
    connectRate: impressions ? (clicks / impressions) * 100 : null,
  };
}

/* ═══════════════════════════════════════════════════════════
   EMPTY DATA TEMPLATE
   ═══════════════════════════════════════════════════════════ */
const EMPTY_ROW = () => ({
  name: '',
  spend: '',
  impressions: '',
  clicks: '',
  ctr: '',
  cpm: '',
  cpc: '',
  reach: '',
  frequency: '',
  leads: '',
  results: '',
  revenue: '',
  cpl: '',
  cpa: '',
});

/* ═══════════════════════════════════════════════════════════
   COMPONENTS
   ═══════════════════════════════════════════════════════════ */

function KpiCard({ label, value, sub, icon, accent, good, hi, lo, raw }) {
  const getColor = () => {
    if (!good || raw == null || hi == null || lo == null)
      return accent || T.textMid;
    if (good === 'high')
      return raw >= hi ? T.green : raw < lo ? T.red : T.yellow;
    return raw <= lo ? T.green : raw > hi ? T.red : T.yellow;
  };
  const c = getColor();
  return (
    <div
      style={{
        background: T.card,
        border: `1px solid ${T.border}`,
        borderRadius: 14,
        padding: '18px 20px',
        position: 'relative',
        overflow: 'hidden',
        transition: 'border-color .2s',
      }}
    >
      <div
        style={{
          position: 'absolute',
          inset: 0,
          background: `radial-gradient(ellipse at top left,${c}08,transparent 65%)`,
          pointerEvents: 'none',
        }}
      />
      <div
        style={{
          position: 'absolute',
          top: 0,
          left: 0,
          right: 0,
          height: 2,
          background: c,
          opacity: 0.7,
        }}
      />
      <div
        style={{
          display: 'flex',
          justifyContent: 'space-between',
          alignItems: 'center',
          marginBottom: 8,
        }}
      >
        <span
          style={{
            fontSize: 9,
            fontWeight: 700,
            letterSpacing: '.1em',
            color: T.textMid,
            textTransform: 'uppercase',
          }}
        >
          {label}
        </span>
        <span style={{ fontSize: 14, opacity: 0.4 }}>{icon}</span>
      </div>
      <div
        style={{
          fontSize: 22,
          fontWeight: 800,
          color: T.text,
          letterSpacing: '-.03em',
          lineHeight: 1,
        }}
      >
        {value}
      </div>
      {sub && (
        <div style={{ fontSize: 11, color: T.textMid, marginTop: 5 }}>
          {sub}
        </div>
      )}
    </div>
  );
}

function MiniBar({ value, max, color }) {
  const pct = max ? Math.min((value / max) * 100, 100) : 0;
  return (
    <div
      style={{ height: 2, background: T.border, borderRadius: 2, marginTop: 5 }}
    >
      <div
        style={{
          height: '100%',
          width: `${pct}%`,
          background: color || '#3B82F6',
          borderRadius: 2,
        }}
      />
    </div>
  );
}

function ColorVal({ v, fmtFn, good, hi, lo }) {
  if (v == null) return <span style={{ color: T.textDim }}>—</span>;
  let c = T.textMid;
  if (good && hi != null && lo != null)
    c =
      good === 'high'
        ? v >= hi
          ? T.green
          : v < lo
          ? T.red
          : T.yellow
        : v <= lo
        ? T.green
        : v > hi
        ? T.red
        : T.yellow;
  return <span style={{ color: c, fontWeight: 600 }}>{fmtFn(v)}</span>;
}

const CustomTooltip = ({ active, payload, label, fmtFn }) => {
  if (!active || !payload?.length) return null;
  return (
    <div
      style={{
        background: T.surface,
        border: `1px solid ${T.borderHi}`,
        borderRadius: 10,
        padding: '10px 14px',
        fontSize: 12,
      }}
    >
      <div
        style={{
          color: T.textMid,
          marginBottom: 3,
          fontWeight: 600,
          maxWidth: 180,
          wordBreak: 'break-word',
        }}
      >
        {payload[0]?.payload?.fullName || label}
      </div>
      <div
        style={{
          color: payload[0]?.color || '#fff',
          fontWeight: 700,
          fontSize: 14,
        }}
      >
        {fmtFn ? fmtFn(payload[0]?.value) : payload[0]?.value}
      </div>
    </div>
  );
};

/* ── CHART METRICS ── */
const CHART_METRICS = [
  { key: 'spend', label: 'Valor Gasto', fmtFn: fmt.brlS, color: '#3B82F6' },
  {
    key: 'roas',
    label: 'ROAS',
    fmtFn: (v) => `${Number(v).toFixed(2)}x`,
    color: T.green,
  },
  {
    key: 'roi',
    label: 'ROI (%)',
    fmtFn: (v) => `${Number(v).toFixed(1)}%`,
    color: '#A3E635',
  },
  { key: 'impressions', label: 'Impressões', fmtFn: fmt.numS, color: T.purple },
  { key: 'clicks', label: 'Cliques', fmtFn: fmt.numS, color: T.cyan },
  { key: 'ctr', label: 'CTR', fmtFn: fmt.pctS, color: T.yellow },
  { key: 'cpm', label: 'CPM', fmtFn: fmt.brlS, color: '#EC4899' },
  { key: 'cpc', label: 'CPC', fmtFn: fmt.brlS, color: '#F97316' },
  { key: 'leads', label: 'Leads', fmtFn: fmt.numS, color: T.green },
  { key: 'results', label: 'Resultados', fmtFn: fmt.numS, color: T.cyan },
  { key: 'cpl', label: 'CPL', fmtFn: fmt.brlS, color: '#14B8A6' },
  { key: 'cpa', label: 'CPA', fmtFn: fmt.brlS, color: '#A78BFA' },
  { key: 'revenue', label: 'Receita', fmtFn: fmt.brlS, color: '#34D399' },
];

/* ═══════════════════════════════════════════════════════════
   LOGIN SCREEN
   ═══════════════════════════════════════════════════════════ */
function LoginScreen({ onLogin }) {
  const [selected, setSelected] = useState(null);
  const [password, setPassword] = useState('');
  const [error, setError] = useState('');
  const [shake, setShake] = useState(false);

  const attempt = () => {
    if (!selected) {
      setError('Selecione um cliente.');
      return;
    }
    const client = CLIENTS.find((c) => c.id === selected);
    if (client && password === client.password) {
      onLogin(client);
    } else {
      setError('Senha incorreta. Tente novamente.');
      setShake(true);
      setTimeout(() => setShake(false), 500);
      setPassword('');
    }
  };

  return (
    <div
      style={{
        minHeight: '100vh',
        background: T.bg,
        display: 'flex',
        alignItems: 'center',
        justifyContent: 'center',
        padding: 24,
      }}
    >
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Outfit:wght@400;500;600;700;800;900&family=JetBrains+Mono:wght@400;500&display=swap');
        *{box-sizing:border-box;margin:0;padding:0;}
        body{background:${T.bg};}
        @keyframes shake{0%,100%{transform:translateX(0)}20%,60%{transform:translateX(-8px)}40%,80%{transform:translateX(8px)}}
        @keyframes fadeUp{from{opacity:0;transform:translateY(20px)}to{opacity:1;transform:translateY(0)}}
        .login-box{animation:fadeUp .5s ease forwards;}
        .client-card:hover{border-color:#3B82F6!important;background:rgba(59,130,246,0.08)!important;}
        input:focus{outline:none;}
      `}</style>

      {/* background grid */}
      <div
        style={{
          position: 'fixed',
          inset: 0,
          backgroundImage: `linear-gradient(${T.border} 1px,transparent 1px),linear-gradient(90deg,${T.border} 1px,transparent 1px)`,
          backgroundSize: '60px 60px',
          opacity: 0.3,
          pointerEvents: 'none',
        }}
      />
      <div
        style={{
          position: 'fixed',
          inset: 0,
          background: `radial-gradient(ellipse at 50% 0%,rgba(59,130,246,0.15),transparent 70%)`,
          pointerEvents: 'none',
        }}
      />

      <div
        className="login-box"
        style={{
          width: '100%',
          maxWidth: 440,
          position: 'relative',
          zIndex: 1,
        }}
      >
        {/* Logo */}
        <div style={{ textAlign: 'center', marginBottom: 36 }}>
          <div
            style={{
              width: 56,
              height: 56,
              borderRadius: 16,
              background: 'linear-gradient(135deg,#1877F2,#3B82F6)',
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'center',
              fontSize: 26,
              fontWeight: 900,
              color: '#fff',
              margin: '0 auto 16px',
            }}
          >
            f
          </div>
          <div
            style={{
              fontSize: 22,
              fontWeight: 800,
              color: T.text,
              letterSpacing: '-.02em',
            }}
          >
            Performance Dashboard
          </div>
          <div style={{ fontSize: 13, color: T.textMid, marginTop: 4 }}>
            Acesse com suas credenciais
          </div>
        </div>

        <div
          style={{
            background: T.card,
            border: `1px solid ${T.border}`,
            borderRadius: 20,
            padding: 32,
            animation: shake ? 'shake .4s ease' : undefined,
          }}
        >
          {/* Client selector */}
          <div style={{ marginBottom: 20 }}>
            <div
              style={{
                fontSize: 11,
                fontWeight: 700,
                color: T.textMid,
                letterSpacing: '.08em',
                textTransform: 'uppercase',
                marginBottom: 10,
              }}
            >
              Selecione seu perfil
            </div>
            <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
              {CLIENTS.map((c) => (
                <div
                  key={c.id}
                  className="client-card"
                  onClick={() => {
                    setSelected(c.id);
                    setError('');
                  }}
                  style={{
                    display: 'flex',
                    alignItems: 'center',
                    gap: 12,
                    padding: '12px 14px',
                    borderRadius: 10,
                    border: `1px solid ${
                      selected === c.id ? c.color : T.border
                    }`,
                    background: selected === c.id ? `${c.color}12` : T.surface,
                    cursor: 'pointer',
                    transition: 'all .15s',
                  }}
                >
                  <div
                    style={{
                      width: 34,
                      height: 34,
                      borderRadius: 9,
                      background: `${c.color}20`,
                      border: `1px solid ${c.color}40`,
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'center',
                      fontSize: 16,
                      flexShrink: 0,
                    }}
                  >
                    {c.logo}
                  </div>
                  <div
                    style={{
                      fontSize: 14,
                      fontWeight: 600,
                      color: selected === c.id ? T.text : T.textMid,
                    }}
                  >
                    {c.name}
                  </div>
                  {selected === c.id && (
                    <div
                      style={{
                        marginLeft: 'auto',
                        width: 8,
                        height: 8,
                        borderRadius: '50%',
                        background: c.color,
                      }}
                    />
                  )}
                </div>
              ))}
            </div>
          </div>

          {/* Password */}
          <div style={{ marginBottom: 20 }}>
            <div
              style={{
                fontSize: 11,
                fontWeight: 700,
                color: T.textMid,
                letterSpacing: '.08em',
                textTransform: 'uppercase',
                marginBottom: 8,
              }}
            >
              Senha de acesso
            </div>
            <input
              type="password"
              value={password}
              onChange={(e) => {
                setPassword(e.target.value);
                setError('');
              }}
              onKeyDown={(e) => e.key === 'Enter' && attempt()}
              placeholder="••••••••"
              style={{
                width: '100%',
                padding: '11px 14px',
                borderRadius: 10,
                background: T.surface,
                border: `1px solid ${error ? T.red : T.border}`,
                color: T.text,
                fontSize: 14,
                fontFamily: 'JetBrains Mono',
              }}
            />
          </div>

          {error && (
            <div
              style={{
                marginBottom: 16,
                fontSize: 12,
                color: T.red,
                padding: '9px 12px',
                background: T.redLo,
                borderRadius: 8,
                border: `1px solid ${T.red}40`,
              }}
            >
              ⚠ {error}
            </div>
          )}

          <button
            onClick={attempt}
            style={{
              width: '100%',
              padding: '12px',
              borderRadius: 10,
              background: `linear-gradient(135deg,#1877F2,#3B82F6)`,
              border: 'none',
              color: '#fff',
              fontSize: 14,
              fontWeight: 700,
              cursor: 'pointer',
              letterSpacing: '.02em',
            }}
          >
            Acessar Dashboard →
          </button>
        </div>

        <div
          style={{
            textAlign: 'center',
            marginTop: 20,
            fontSize: 11,
            color: T.textDim,
          }}
        >
          Acesso restrito · Dados confidenciais
        </div>
      </div>
    </div>
  );
}

/* ═══════════════════════════════════════════════════════════
   MANUAL ENTRY MODAL
   ═══════════════════════════════════════════════════════════ */
function ManualEntryModal({ onSave, onClose, existing }) {
  const [rows, setRows] = useState(
    existing?.length ? existing.map((r) => ({ ...r })) : [EMPTY_ROW()]
  );

  const update = (i, field, val) => {
    const next = [...rows];
    next[i] = { ...next[i], [field]: val };
    setRows(next);
  };

  const addRow = () => setRows([...rows, EMPTY_ROW()]);
  const removeRow = (i) => setRows(rows.filter((_, idx) => idx !== i));

  const save = () => {
    const processed = processRows(
      rows.map((r) => ({
        'nome da campanha': r.name || 'Campanha',
        'valor usado (brl)': r.spend,
        impressões: r.impressions,
        'cliques no link': r.clicks,
        ctr: r.ctr,
        cpm: r.cpm,
        cpc: r.cpc,
        alcance: r.reach,
        frequência: r.frequency,
        leads: r.leads,
        resultados: r.results,
        'valor de conversão de compras': r.revenue,
        'custo por lead': r.cpl,
        'custo por resultado': r.cpa,
      }))
    );
    onSave(processed, rows);
    onClose();
  };

  const fields = [
    { key: 'name', label: 'Campanha/Nome', w: 160 },
    { key: 'spend', label: 'Valor Gasto (R$)', w: 130 },
    { key: 'impressions', label: 'Impressões', w: 110 },
    { key: 'clicks', label: 'Cliques', w: 90 },
    { key: 'ctr', label: 'CTR (%)', w: 80 },
    { key: 'cpm', label: 'CPM', w: 90 },
    { key: 'cpc', label: 'CPC', w: 90 },
    { key: 'reach', label: 'Alcance', w: 90 },
    { key: 'leads', label: 'Leads', w: 80 },
    { key: 'results', label: 'Resultados', w: 100 },
    { key: 'revenue', label: 'Receita (R$)', w: 110 },
    { key: 'cpl', label: 'CPL', w: 80 },
    { key: 'cpa', label: 'CPA', w: 80 },
  ];

  return (
    <div
      style={{
        position: 'fixed',
        inset: 0,
        background: 'rgba(0,0,0,.7)',
        backdropFilter: 'blur(4px)',
        zIndex: 200,
        display: 'flex',
        alignItems: 'center',
        justifyContent: 'center',
        padding: 16,
      }}
    >
      <div
        style={{
          background: T.card,
          border: `1px solid ${T.border}`,
          borderRadius: 18,
          width: '100%',
          maxWidth: 900,
          maxHeight: '90vh',
          display: 'flex',
          flexDirection: 'column',
        }}
      >
        <div
          style={{
            padding: '18px 22px',
            borderBottom: `1px solid ${T.border}`,
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'space-between',
          }}
        >
          <div style={{ fontSize: 15, fontWeight: 700 }}>
            ✏️ Inserção Manual de Dados
          </div>
          <button
            onClick={onClose}
            style={{
              background: 'none',
              border: 'none',
              color: T.textMid,
              fontSize: 20,
              cursor: 'pointer',
              lineHeight: 1,
            }}
          >
            ✕
          </button>
        </div>
        <div
          style={{
            overflowX: 'auto',
            overflowY: 'auto',
            flex: 1,
            padding: '16px 22px',
          }}
        >
          <table style={{ borderCollapse: 'collapse', width: 'max-content' }}>
            <thead>
              <tr>
                {fields.map((f) => (
                  <th
                    key={f.key}
                    style={{
                      padding: '6px 10px',
                      fontSize: 10,
                      fontWeight: 700,
                      color: T.textMid,
                      textTransform: 'uppercase',
                      letterSpacing: '.06em',
                      whiteSpace: 'nowrap',
                      textAlign: 'left',
                      minWidth: f.w,
                    }}
                  >
                    {f.label}
                  </th>
                ))}
                <th style={{ width: 36 }}></th>
              </tr>
            </thead>
            <tbody>
              {rows.map((row, i) => (
                <tr key={i}>
                  {fields.map((f) => (
                    <td key={f.key} style={{ padding: '4px 6px' }}>
                      <input
                        value={row[f.key] || ''}
                        onChange={(e) => update(i, f.key, e.target.value)}
                        placeholder={f.key === 'name' ? 'Nome…' : '0'}
                        style={{
                          width: f.w - 12,
                          padding: '7px 10px',
                          background: T.surface,
                          border: `1px solid ${T.border}`,
                          borderRadius: 7,
                          color: T.text,
                          fontSize: 12,
                          fontFamily:
                            f.key === 'name' ? 'inherit' : 'JetBrains Mono',
                        }}
                      />
                    </td>
                  ))}
                  <td style={{ padding: '4px 6px' }}>
                    <button
                      onClick={() => removeRow(i)}
                      style={{
                        background: 'none',
                        border: 'none',
                        color: T.red,
                        cursor: 'pointer',
                        fontSize: 16,
                        opacity: 0.6,
                        padding: '4px',
                      }}
                    >
                      ✕
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        <div
          style={{
            padding: '14px 22px',
            borderTop: `1px solid ${T.border}`,
            display: 'flex',
            gap: 10,
            justifyContent: 'space-between',
          }}
        >
          <button
            onClick={addRow}
            style={{
              padding: '8px 18px',
              borderRadius: 9,
              border: `1px solid ${T.borderHi}`,
              background: 'transparent',
              color: T.textMid,
              fontSize: 12,
              fontWeight: 600,
              cursor: 'pointer',
            }}
          >
            + Adicionar linha
          </button>
          <div style={{ display: 'flex', gap: 8 }}>
            <button
              onClick={onClose}
              style={{
                padding: '8px 18px',
                borderRadius: 9,
                border: `1px solid ${T.border}`,
                background: 'transparent',
                color: T.textMid,
                fontSize: 12,
                fontWeight: 600,
                cursor: 'pointer',
              }}
            >
              Cancelar
            </button>
            <button
              onClick={save}
              style={{
                padding: '8px 22px',
                borderRadius: 9,
                border: 'none',
                background: 'linear-gradient(135deg,#1877F2,#3B82F6)',
                color: '#fff',
                fontSize: 12,
                fontWeight: 700,
                cursor: 'pointer',
              }}
            >
              💾 Salvar dados
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}

/* ═══════════════════════════════════════════════════════════
   MAIN DASHBOARD
   ═══════════════════════════════════════════════════════════ */
function Dashboard({ client, onLogout }) {
  const [rows, setRows] = useState([]);
  const [rawManual, setRawManual] = useState([]);
  const [summary, setSummary] = useState(null);
  const [fileName, setFileName] = useState(null);
  const [error, setError] = useState(null);
  const [sortKey, setSortKey] = useState('spend');
  const [sortDir, setSortDir] = useState('desc');
  const [search, setSearch] = useState('');
  const [chartMetric, setChartMetric] = useState('spend');
  const [chartTopN, setChartTopN] = useState(10);
  const [viewMode, setViewMode] = useState('both');
  const [showManual, setShowManual] = useState(false);
  const fileRef = useRef();

  const loadRows = useCallback((processed) => {
    setRows(processed);
    setSummary(aggregate(processed));
  }, []);

  const parseFile = useCallback(
    (file) => {
      setError(null);
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const wb = XLSX.read(new Uint8Array(e.target.result), {
            type: 'array',
          });
          const raw = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], {
            defval: '',
          });
          if (!raw.length) throw new Error('Planilha vazia.');
          const processed = processRows(raw);
          if (!processed.length)
            throw new Error(
              'Nenhuma linha válida encontrada. Verifique o formato do arquivo.'
            );
          loadRows(processed);
          setFileName(file.name);
          setRawManual([]);
        } catch (err) {
          setError(err.message);
        }
      };
      reader.readAsArrayBuffer(file);
    },
    [loadRows]
  );

  const reset = () => {
    setRows([]);
    setSummary(null);
    setFileName(null);
    setError(null);
    setRawManual([]);
  };
  const toggleSort = (k) => {
    if (sortKey === k) setSortDir((d) => (d === 'desc' ? 'asc' : 'desc'));
    else {
      setSortKey(k);
      setSortDir('desc');
    }
  };

  const filtered = [...rows]
    .filter(
      (r) => !search || r.name.toLowerCase().includes(search.toLowerCase())
    )
    .sort((a, b) => {
      const av = a[sortKey] ?? -Infinity,
        bv = b[sortKey] ?? -Infinity;
      return sortDir === 'desc' ? bv - av : av - bv;
    });

  const maxSpend = Math.max(...rows.map((r) => r.spend || 0), 1);

  const metaMeta =
    CHART_METRICS.find((m) => m.key === chartMetric) || CHART_METRICS[0];
  const chartData = [...rows]
    .filter((r) => r[chartMetric] != null)
    .sort((a, b) => (b[chartMetric] || 0) - (a[chartMetric] || 0))
    .slice(0, chartTopN)
    .map((r) => ({
      name: r.name.length > 24 ? r.name.slice(0, 24) + '…' : r.name,
      fullName: r.name,
      value: r[chartMetric],
    }));

  const availMetrics = CHART_METRICS.filter((m) =>
    rows.some((r) => r[m.key] != null)
  );

  const Th = ({ k, children, left }) => (
    <th
      onClick={() => toggleSort(k)}
      style={{
        padding: '8px 12px',
        fontSize: 9,
        fontWeight: 700,
        letterSpacing: '.08em',
        textTransform: 'uppercase',
        cursor: 'pointer',
        userSelect: 'none',
        textAlign: left ? 'left' : 'right',
        color: sortKey === k ? client.color : T.textDim,
        whiteSpace: 'nowrap',
      }}
    >
      {children}
      {sortKey === k ? (sortDir === 'desc' ? ' ↓' : ' ↑') : ''}
    </th>
  );

  return (
    <div
      style={{
        minHeight: '100vh',
        background: T.bg,
        color: T.text,
        fontFamily: "'Outfit','Helvetica Neue',sans-serif",
      }}
    >
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Outfit:wght@400;500;600;700;800;900&family=JetBrains+Mono:wght@400;500&display=swap');
        *{box-sizing:border-box;margin:0;padding:0;}
        ::-webkit-scrollbar{width:5px;height:5px;}
        ::-webkit-scrollbar-track{background:${T.bg};}
        ::-webkit-scrollbar-thumb{background:${T.border};border-radius:3px;}
        tbody tr:hover td{background:rgba(255,255,255,0.015);}
        button:hover{opacity:.85;}
        select option{background:#1A2035;}
        input:focus{outline:none;}
      `}</style>

      {/* ── HEADER ── */}
      <div
        style={{
          background: T.surface,
          borderBottom: `1px solid ${T.border}`,
          padding: '0 28px',
          height: 56,
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
          position: 'sticky',
          top: 0,
          zIndex: 50,
        }}
      >
        <div style={{ display: 'flex', alignItems: 'center', gap: 12 }}>
          <div
            style={{
              width: 32,
              height: 32,
              borderRadius: 8,
              background: `linear-gradient(135deg,#1877F2,${client.color})`,
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'center',
              fontSize: 15,
              fontWeight: 900,
              color: '#fff',
            }}
          >
            {client.logo}
          </div>
          <div>
            <div
              style={{ fontSize: 14, fontWeight: 800, letterSpacing: '-.02em' }}
            >
              {client.name} — Performance Dashboard
            </div>
            {fileName && (
              <div
                style={{
                  fontSize: 10,
                  color: T.textMid,
                  fontFamily: 'JetBrains Mono',
                }}
              >
                {fileName}
              </div>
            )}
          </div>
        </div>
        <div style={{ display: 'flex', gap: 8, alignItems: 'center' }}>
          {rows.length > 0 && (
            <>
              <div style={{ display: 'flex', gap: 4 }}>
                {[
                  { v: 'both', l: 'Gráfico + Tabela' },
                  { v: 'chart', l: 'Gráfico' },
                  { v: 'table', l: 'Tabela' },
                ].map((o) => (
                  <button
                    key={o.v}
                    onClick={() => setViewMode(o.v)}
                    style={{
                      padding: '4px 10px',
                      fontSize: 11,
                      fontWeight: 600,
                      borderRadius: 6,
                      cursor: 'pointer',
                      border: `1px solid ${
                        viewMode === o.v ? client.color : T.border
                      }`,
                      background:
                        viewMode === o.v ? `${client.color}18` : 'transparent',
                      color: viewMode === o.v ? client.color : T.textMid,
                    }}
                  >
                    {o.l}
                  </button>
                ))}
              </div>
              <button
                onClick={reset}
                style={{
                  padding: '5px 12px',
                  fontSize: 11,
                  fontWeight: 600,
                  borderRadius: 7,
                  border: `1px solid ${T.border}`,
                  background: 'transparent',
                  color: T.textMid,
                  cursor: 'pointer',
                }}
              >
                ↩ Limpar
              </button>
            </>
          )}
          <button
            onClick={onLogout}
            style={{
              padding: '5px 12px',
              fontSize: 11,
              fontWeight: 600,
              borderRadius: 7,
              border: `1px solid ${T.border}`,
              background: 'transparent',
              color: T.textMid,
              cursor: 'pointer',
            }}
          >
            Sair
          </button>
        </div>
      </div>

      <div
        style={{ maxWidth: 1400, margin: '0 auto', padding: '28px 24px 60px' }}
      >
        {/* ── NO DATA STATE ── */}
        {!rows.length && (
          <div>
            {error && (
              <div
                style={{
                  marginBottom: 16,
                  padding: '13px 17px',
                  borderRadius: 11,
                  background: T.redLo,
                  border: `1px solid ${T.red}`,
                  color: T.red,
                  fontSize: 13,
                }}
              >
                ⚠ {error}
              </div>
            )}

            <div
              style={{
                display: 'grid',
                gridTemplateColumns: '1fr 1fr',
                gap: 16,
                maxWidth: 680,
                margin: '60px auto 0',
              }}
            >
              {/* Upload card */}
              <div
                onDragOver={(e) => {
                  e.preventDefault();
                }}
                onDrop={(e) => {
                  e.preventDefault();
                  const f = e.dataTransfer.files[0];
                  if (f) parseFile(f);
                }}
                onClick={() => fileRef.current.click()}
                style={{
                  background: T.card,
                  border: `2px dashed ${T.borderHi}`,
                  borderRadius: 16,
                  padding: '36px 24px',
                  textAlign: 'center',
                  cursor: 'pointer',
                  transition: 'all .2s',
                }}
              >
                <input
                  ref={fileRef}
                  type="file"
                  accept=".csv,.xlsx,.xls"
                  style={{ display: 'none' }}
                  onChange={(e) => parseFile(e.target.files[0])}
                />
                <div style={{ fontSize: 36, marginBottom: 12 }}>📂</div>
                <div style={{ fontSize: 15, fontWeight: 700, marginBottom: 6 }}>
                  Upload de Planilha
                </div>
                <div
                  style={{ fontSize: 12, color: T.textMid, marginBottom: 16 }}
                >
                  Arraste ou clique para importar
                  <br />
                  <span style={{ color: T.textDim }}>CSV · XLSX · XLS</span>
                </div>
                <div
                  style={{
                    display: 'inline-flex',
                    padding: '8px 18px',
                    borderRadius: 8,
                    background: `${client.color}20`,
                    border: `1px solid ${client.color}60`,
                    color: client.color,
                    fontSize: 12,
                    fontWeight: 700,
                  }}
                >
                  ⬆ Selecionar arquivo
                </div>
              </div>

              {/* Manual entry card */}
              <div
                onClick={() => setShowManual(true)}
                style={{
                  background: T.card,
                  border: `2px dashed ${T.borderHi}`,
                  borderRadius: 16,
                  padding: '36px 24px',
                  textAlign: 'center',
                  cursor: 'pointer',
                  transition: 'all .2s',
                }}
              >
                <div style={{ fontSize: 36, marginBottom: 12 }}>✏️</div>
                <div style={{ fontSize: 15, fontWeight: 700, marginBottom: 6 }}>
                  Inserção Manual
                </div>
                <div
                  style={{ fontSize: 12, color: T.textMid, marginBottom: 16 }}
                >
                  Digite os dados
                  <br />
                  diretamente no dashboard
                </div>
                <div
                  style={{
                    display: 'inline-flex',
                    padding: '8px 18px',
                    borderRadius: 8,
                    background: `${client.color}20`,
                    border: `1px solid ${client.color}60`,
                    color: client.color,
                    fontSize: 12,
                    fontWeight: 700,
                  }}
                >
                  ✏️ Inserir dados
                </div>
              </div>
            </div>

            <div
              style={{
                maxWidth: 680,
                margin: '20px auto 0',
                padding: '14px 18px',
                borderRadius: 11,
                background: T.surface,
                border: `1px solid ${T.border}`,
                fontSize: 12,
                color: T.textMid,
                lineHeight: 1.8,
              }}
            >
              <strong style={{ color: client.color }}>
                Como exportar do Meta Ads Manager:
              </strong>
              <br />
              Gerenciador de Anúncios → selecione campanhas →{' '}
              <strong style={{ color: T.text }}>
                Exportar → Exportar dados da tabela → CSV
              </strong>
            </div>
          </div>
        )}

        {/* ── DASHBOARD ── */}
        {rows.length > 0 && summary && (
          <>
            {/* EDIT BUTTONS */}
            <div
              style={{
                display: 'flex',
                gap: 8,
                marginBottom: 20,
                justifyContent: 'flex-end',
              }}
            >
              <button
                onClick={() => fileRef.current.click()}
                style={{
                  padding: '7px 14px',
                  fontSize: 12,
                  fontWeight: 600,
                  borderRadius: 8,
                  border: `1px solid ${T.border}`,
                  background: 'transparent',
                  color: T.textMid,
                  cursor: 'pointer',
                }}
              >
                📂 Trocar arquivo
              </button>
              <button
                onClick={() => setShowManual(true)}
                style={{
                  padding: '7px 14px',
                  fontSize: 12,
                  fontWeight: 600,
                  borderRadius: 8,
                  border: `1px solid ${client.color}60`,
                  background: `${client.color}12`,
                  color: client.color,
                  cursor: 'pointer',
                }}
              >
                ✏️ Editar dados manualmente
              </button>
              <input
                ref={fileRef}
                type="file"
                accept=".csv,.xlsx,.xls"
                style={{ display: 'none' }}
                onChange={(e) => parseFile(e.target.files[0])}
              />
            </div>

            {/* KPIs */}
            <div
              style={{
                display: 'grid',
                gridTemplateColumns: 'repeat(auto-fill,minmax(150px,1fr))',
                gap: 11,
                marginBottom: 24,
              }}
            >
              <KpiCard
                label="Valor Gasto"
                value={fmt.brl(summary.spend)}
                icon="💰"
                accent={client.color}
              />
              <KpiCard
                label="ROAS"
                value={fmt.x(summary.roas)}
                icon="📈"
                accent={client.color}
                raw={summary.roas}
                good="high"
                hi={3}
                lo={1}
              />
              <KpiCard
                label="ROI"
                value={summary.roi != null ? `${summary.roi.toFixed(1)}%` : '—'}
                icon="📊"
                accent={client.color}
                raw={summary.roi}
                good="high"
                hi={100}
                lo={0}
              />
              <KpiCard
                label="CTR"
                value={fmt.pct(summary.ctr)}
                icon="🎯"
                accent={T.yellow}
                raw={summary.ctr}
                good="high"
                hi={2}
                lo={0.5}
              />
              <KpiCard
                label="CPC"
                value={fmt.brl(summary.cpc)}
                icon="🖱"
                accent={T.purple}
              />
              <KpiCard
                label="CPM"
                value={fmt.brl(summary.cpm)}
                icon="👁"
                accent={T.purple}
              />
              <KpiCard
                label="Cliques"
                value={fmt.num(summary.clicks)}
                icon="👆"
                accent={T.cyan}
              />
              <KpiCard
                label="Impressões"
                value={fmt.numS(summary.impressions)}
                icon="📢"
                accent={T.textMid}
              />
              <KpiCard
                label="Alcance"
                value={fmt.numS(summary.reach)}
                icon="🌐"
                accent={T.textMid}
              />
              <KpiCard
                label="Frequência"
                value={summary.frequency ? summary.frequency.toFixed(2) : '—'}
                icon="🔁"
                accent={T.textMid}
              />
              {summary.leads != null && (
                <KpiCard
                  label="Leads"
                  value={fmt.num(summary.leads)}
                  icon="✉️"
                  accent={T.green}
                />
              )}
              {summary.results != null && (
                <KpiCard
                  label="Resultados"
                  value={fmt.num(summary.results)}
                  icon="🏆"
                  accent={T.green}
                />
              )}
              {summary.cpl != null && (
                <KpiCard
                  label="CPL"
                  value={fmt.brl(summary.cpl)}
                  icon="💬"
                  accent={T.green}
                />
              )}
              {summary.cpa != null && (
                <KpiCard
                  label="CPA"
                  value={fmt.brl(summary.cpa)}
                  icon="🏷"
                  accent={T.cyan}
                />
              )}
              {summary.revenue != null && (
                <KpiCard
                  label="Receita"
                  value={fmt.brl(summary.revenue)}
                  icon="💵"
                  accent={T.green}
                />
              )}
            </div>

            {/* CHART */}
            {(viewMode === 'both' || viewMode === 'chart') && (
              <div
                style={{
                  background: T.card,
                  border: `1px solid ${T.border}`,
                  borderRadius: 16,
                  padding: '20px 24px',
                  marginBottom: 20,
                }}
              >
                <div
                  style={{
                    display: 'flex',
                    alignItems: 'center',
                    justifyContent: 'space-between',
                    flexWrap: 'wrap',
                    gap: 10,
                    marginBottom: 20,
                  }}
                >
                  <div style={{ fontSize: 13, fontWeight: 700 }}>
                    📊 Análise Visual
                  </div>
                  <div
                    style={{
                      display: 'flex',
                      gap: 8,
                      flexWrap: 'wrap',
                      alignItems: 'center',
                    }}
                  >
                    <div style={{ display: 'flex', gap: 4 }}>
                      {[5, 10, 20].map((n) => (
                        <button
                          key={n}
                          onClick={() => setChartTopN(n)}
                          style={{
                            padding: '3px 10px',
                            fontSize: 11,
                            fontWeight: 600,
                            borderRadius: 5,
                            cursor: 'pointer',
                            border: `1px solid ${
                              chartTopN === n ? client.color : T.border
                            }`,
                            background:
                              chartTopN === n
                                ? `${client.color}18`
                                : 'transparent',
                            color: chartTopN === n ? client.color : T.textMid,
                          }}
                        >
                          Top {n}
                        </button>
                      ))}
                    </div>
                    <select
                      value={chartMetric}
                      onChange={(e) => setChartMetric(e.target.value)}
                      style={{
                        padding: '5px 10px',
                        fontSize: 12,
                        fontWeight: 600,
                        borderRadius: 7,
                        border: `1px solid ${T.borderHi}`,
                        background: T.surface,
                        color: T.text,
                        fontFamily: 'Outfit',
                        cursor: 'pointer',
                      }}
                    >
                      {availMetrics.map((m) => (
                        <option key={m.key} value={m.key}>
                          {m.label}
                        </option>
                      ))}
                    </select>
                  </div>
                </div>
                {chartData.length === 0 ? (
                  <div
                    style={{
                      textAlign: 'center',
                      padding: '40px 0',
                      color: T.textDim,
                      fontSize: 13,
                    }}
                  >
                    Nenhum dado para esta métrica
                  </div>
                ) : (
                  <ResponsiveContainer
                    width="100%"
                    height={Math.max(200, chartData.length * 36)}
                  >
                    <BarChart
                      data={chartData}
                      layout="vertical"
                      margin={{ top: 0, right: 60, left: 4, bottom: 0 }}
                    >
                      <CartesianGrid
                        horizontal={false}
                        strokeDasharray="3 3"
                        stroke={T.border}
                      />
                      <XAxis
                        type="number"
                        dataKey="value"
                        tick={{ fill: T.textDim, fontSize: 10 }}
                        tickFormatter={metaMeta.fmtFn}
                        axisLine={{ stroke: T.border }}
                        tickLine={false}
                      />
                      <YAxis
                        type="category"
                        dataKey="name"
                        width={170}
                        tick={{ fill: T.textMid, fontSize: 11 }}
                        axisLine={false}
                        tickLine={false}
                      />
                      <Tooltip
                        content={<CustomTooltip fmtFn={metaMeta.fmtFn} />}
                        cursor={{ fill: 'rgba(255,255,255,0.03)' }}
                      />
                      <Bar
                        dataKey="value"
                        radius={[0, 6, 6, 0]}
                        maxBarSize={26}
                      >
                        {chartData.map((_, i) => (
                          <Cell
                            key={i}
                            fill={metaMeta.color}
                            fillOpacity={1 - i * 0.03}
                          />
                        ))}
                      </Bar>
                    </BarChart>
                  </ResponsiveContainer>
                )}
              </div>
            )}

            {/* TABLE */}
            {(viewMode === 'both' || viewMode === 'table') && (
              <div
                style={{
                  background: T.card,
                  border: `1px solid ${T.border}`,
                  borderRadius: 16,
                  overflow: 'hidden',
                }}
              >
                <div
                  style={{
                    padding: '13px 18px',
                    borderBottom: `1px solid ${T.border}`,
                    display: 'flex',
                    alignItems: 'center',
                    justifyContent: 'space-between',
                    gap: 12,
                    flexWrap: 'wrap',
                  }}
                >
                  <div style={{ fontSize: 13, fontWeight: 700 }}>
                    Detalhamento —{' '}
                    <span style={{ color: client.color }}>
                      {filtered.length}
                    </span>{' '}
                    linhas
                  </div>
                  <input
                    value={search}
                    onChange={(e) => setSearch(e.target.value)}
                    placeholder="🔍 Buscar…"
                    style={{
                      padding: '6px 12px',
                      borderRadius: 7,
                      fontSize: 12,
                      background: T.surface,
                      border: `1px solid ${T.border}`,
                      color: T.text,
                      width: 200,
                      fontFamily: 'Outfit',
                    }}
                  />
                </div>
                <div style={{ overflowX: 'auto' }}>
                  <table style={{ width: '100%', borderCollapse: 'collapse' }}>
                    <thead style={{ background: T.surface }}>
                      <tr>
                        <Th k="name" left>
                          Nome
                        </Th>
                        <Th k="spend">Valor Gasto</Th>
                        <Th k="roas">ROAS</Th>
                        <Th k="roi">ROI</Th>
                        <Th k="impressions">Impressões</Th>
                        <Th k="clicks">Cliques</Th>
                        <Th k="ctr">CTR</Th>
                        <Th k="cpm">CPM</Th>
                        <Th k="cpc">CPC</Th>
                        <Th k="reach">Alcance</Th>
                        <Th k="results">Resultados</Th>
                        <Th k="leads">Leads</Th>
                        <Th k="cpl">CPL</Th>
                        <Th k="cpa">CPA</Th>
                        <Th k="revenue">Receita</Th>
                      </tr>
                    </thead>
                    <tbody>
                      {filtered.map((row, i) => (
                        <tr
                          key={i}
                          style={{ borderBottom: `1px solid ${T.border}` }}
                        >
                          <td
                            style={{
                              padding: '9px 12px',
                              maxWidth: 200,
                              minWidth: 140,
                            }}
                          >
                            <div
                              style={{
                                overflow: 'hidden',
                                textOverflow: 'ellipsis',
                                whiteSpace: 'nowrap',
                                fontSize: 12,
                                color: T.text,
                                fontWeight: 500,
                              }}
                              title={row.name}
                            >
                              {row.name}
                            </div>
                            <MiniBar
                              value={row.spend || 0}
                              max={maxSpend}
                              color={client.color}
                            />
                          </td>
                          <td
                            style={{
                              padding: '9px 12px',
                              textAlign: 'right',
                              fontSize: 12,
                              color: T.text,
                              fontWeight: 600,
                              whiteSpace: 'nowrap',
                            }}
                          >
                            {fmt.brl(row.spend)}
                          </td>
                          <td
                            style={{
                              padding: '9px 12px',
                              textAlign: 'right',
                              whiteSpace: 'nowrap',
                            }}
                          >
                            <ColorVal
                              v={row.roas}
                              fmtFn={fmt.x}
                              good="high"
                              hi={3}
                              lo={1}
                            />
                          </td>
                          <td
                            style={{
                              padding: '9px 12px',
                              textAlign: 'right',
                              whiteSpace: 'nowrap',
                            }}
                          >
                            <ColorVal
                              v={row.roi}
                              fmtFn={(v) => `${v.toFixed(1)}%`}
                              good="high"
                              hi={100}
                              lo={0}
                            />
                          </td>
                          <td
                            style={{
                              padding: '9px 12px',
                              textAlign: 'right',
                              fontSize: 12,
                              color: T.textMid,
                              whiteSpace: 'nowrap',
                            }}
                          >
                            {fmt.numS(row.impressions)}
                          </td>
                          <td
                            style={{
                              padding: '9px 12px',
                              textAlign: 'right',
                              fontSize: 12,
                              color: T.textMid,
                              whiteSpace: 'nowrap',
                            }}
                          >
                            {fmt.numS(row.clicks)}
                          </td>
                          <td
                            style={{
                              padding: '9px 12px',
                              textAlign: 'right',
                              whiteSpace: 'nowrap',
                            }}
                          >
                            <ColorVal
                              v={row.ctr}
                              fmtFn={fmt.pct}
                              good="high"
                              hi={2}
                              lo={0.5}
                            />
                          </td>
                          <td
                            style={{
                              padding: '9px 12px',
                              textAlign: 'right',
                              fontSize: 12,
                              color: T.textMid,
                              whiteSpace: 'nowrap',
                            }}
                          >
                            {fmt.brl(row.cpm)}
                          </td>
                          <td
                            style={{
                              padding: '9px 12px',
                              textAlign: 'right',
                              fontSize: 12,
                              color: T.textMid,
                              whiteSpace: 'nowrap',
                            }}
                          >
                            {fmt.brl(row.cpc)}
                          </td>
                          <td
                            style={{
                              padding: '9px 12px',
                              textAlign: 'right',
                              fontSize: 12,
                              color: T.textMid,
                              whiteSpace: 'nowrap',
                            }}
                          >
                            {fmt.numS(row.reach)}
                          </td>
                          <td
                            style={{
                              padding: '9px 12px',
                              textAlign: 'right',
                              fontSize: 12,
                              color: T.textMid,
                              whiteSpace: 'nowrap',
                            }}
                          >
                            {fmt.num(row.results)}
                          </td>
                          <td
                            style={{
                              padding: '9px 12px',
                              textAlign: 'right',
                              fontSize: 12,
                              color: T.textMid,
                              whiteSpace: 'nowrap',
                            }}
                          >
                            {fmt.num(row.leads)}
                          </td>
                          <td
                            style={{
                              padding: '9px 12px',
                              textAlign: 'right',
                              fontSize: 12,
                              color: T.textMid,
                              whiteSpace: 'nowrap',
                            }}
                          >
                            {fmt.brl(row.cpl)}
                          </td>
                          <td
                            style={{
                              padding: '9px 12px',
                              textAlign: 'right',
                              fontSize: 12,
                              color: T.textMid,
                              whiteSpace: 'nowrap',
                            }}
                          >
                            {fmt.brl(row.cpa)}
                          </td>
                          <td
                            style={{
                              padding: '9px 12px',
                              textAlign: 'right',
                              fontSize: 12,
                              color: T.textMid,
                              whiteSpace: 'nowrap',
                            }}
                          >
                            {fmt.brl(row.revenue)}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            )}
          </>
        )}
      </div>

      {/* MANUAL MODAL */}
      {showManual && (
        <ManualEntryModal
          existing={rawManual}
          onSave={(processed, raw) => {
            loadRows(processed);
            setRawManual(raw);
            setFileName(null);
          }}
          onClose={() => setShowManual(false)}
        />
      )}
    </div>
  );
}

/* ═══════════════════════════════════════════════════════════
   ROOT APP
   ═══════════════════════════════════════════════════════════ */
export default function App() {
  const [client, setClient] = useState(null);
  if (!client) return <LoginScreen onLogin={setClient} />;
  return <Dashboard client={client} onLogout={() => setClient(null)} />;
}
