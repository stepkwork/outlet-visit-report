import { useEffect, useMemo, useState, type FormEvent } from 'react';
import { ArrowDownToLine, Check, ChevronDown, ClipboardList, FileText, MapPin, Minus, Plus, Printer, Search, Trash2 } from 'lucide-react';
import templateUrl from './assets/Outlet_Visit_Feedback_Template.xlsx?url';
import { buildVisitWorkbook } from './lib/visit-workbook';

const BRANDS = [
  'TOSHIBA', 'LG', 'PANASONIC', 'SAMSUNG', 'HAIER', 'MIDEA', 'HISENSE',
  'SHARP', 'HITACHI', 'TCL', 'KHIND', 'FABER', 'ELBA', 'PENSONIC',
  'SKYWORTH', 'ELECTROLUX', 'CHIQ', 'BEKO', 'MORGAN', 'ISONIC', 'ECOZY', 'HITEC',
  'AIWA', 'TEKA', 'BOSCH', 'SPEEDQUEEN', 'CORNELL',
];
const CATEGORIES = ['SD', '2D', 'MD', 'SBS', 'CF', 'FFC', 'FLW', 'FLD', 'FLWD', 'TLW', 'TT'];
const DISPLAY_CATEGORIES = CATEGORIES.filter((category) => category !== 'FFC');
const CATEGORY_TITLES: Record<string, string> = {
  SD: 'Single Door', '2D': '2 Door', MD: 'Multi Door', SBS: 'Side by Side',
  CF: 'Chest Freezer', FFC: 'FFC', FLW: 'Front Load Washer',
  FLD: 'Front Load Dryer', FLWD: 'Washer Dryer', TLW: 'Top Load Washer', TT: 'Twin Tub',
};
const CATEGORY_LAYOUT = [
  { key: 'REF', title: 'REF', categories: ['SD', '2D', 'SBS', 'MD', 'CF'] },
  { key: 'FFC', title: 'FFC', categories: [] as string[] },
  { key: 'LAD', title: '', categories: ['FLW', 'FLD', 'FLWD', 'TLW', 'TT'] },
];
const ENTRY_MODE_KEY = 'outlet-visit-counter:entry-mode-v1';
const SAVED_KEY = 'outlet-visit-counter:saved-v1';
const DRAFT_KEY = 'outlet-visit-counter:draft-v1';
const CUSTOM_BRANDS_KEY = 'outlet-visit-counter:custom-brands-v1';

type VisitFields = {
  managerName: string;
  shopName: string;
  visitDate: string;
  outletCount: string;
  outletVisitAddress: string;
};
type Visit = VisitFields & {
  id: string;
  savedAt: string;
  counts: Record<string, Record<string, number>>;
  topBrands?: string[];
};
const today = () => {
  const date = new Date();
  const localDate = new Date(date.getTime() - date.getTimezoneOffset() * 60_000);
  return localDate.toISOString().slice(0, 10);
};
const blankCounts = (brands: string[] = BRANDS) => Object.fromEntries(brands.map((brand) => [brand, Object.fromEntries(CATEGORIES.map((category) => [category, 0]))]));
const blankTopBrands = () => ['', '', ''];
const blankFields = (): VisitFields => ({ managerName: '', shopName: '', visitDate: today(), outletCount: '', outletVisitAddress: '' });
const blankDraft = () => ({ fields: blankFields(), counts: blankCounts(), topBrands: blankTopBrands() });
function normalizeCustomBrands(value: unknown): string[] {
  if (!Array.isArray(value)) return [];
  const seen = new Set(BRANDS.map((brand) => brand.toLowerCase()));
  const normalized: string[] = [];
  for (const entry of value) {
    if (typeof entry !== 'string') continue;
    const brand = entry.trim().replace(/\s+/g, ' ').toUpperCase();
    const key = brand.toLowerCase();
    if (!brand || brand.length > 50 || seen.has(key)) continue;
    seen.add(key);
    normalized.push(brand);
  }
  return normalized;
}
function normalizeTopBrands(value: unknown, brands: string[] = BRANDS): string[] {
  const seen = new Set<string>();
  return Array.from({ length: 3 }, (_, index) => {
    const candidate = Array.isArray(value) ? value[index] : '';
    if (typeof candidate !== 'string' || !brands.includes(candidate) || seen.has(candidate)) return '';
    seen.add(candidate);
    return candidate;
  });
}
function readStored<T>(key: string, fallback: T): T {
  try {
    const value = localStorage.getItem(key);
    return value ? JSON.parse(value) as T : fallback;
  } catch {
    return fallback;
  }
}
function safeFilePart(value: string) {
  return (value || 'outlet-visit').trim().replace(/[^a-z0-9]+/gi, '-').replace(/^-|-$/g, '').toLowerCase();
}

function App() {
  const [customBrands, setCustomBrands] = useState<string[]>(() =>
    normalizeCustomBrands(readStored(CUSTOM_BRANDS_KEY, [])),
  );
  const allBrands = useMemo(() => [...BRANDS, ...customBrands], [customBrands]);
  const initialDraft = useMemo(() => readStored(DRAFT_KEY, blankDraft()), []);
  const [fields, setFields] = useState<VisitFields>(() => ({ ...blankFields(), ...initialDraft.fields }));
  const [brandInput, setBrandInput] = useState('');
  const [counts, setCounts] = useState<Record<string, Record<string, number>>>(() => {
    const defaults = blankCounts(allBrands);
    Object.entries(initialDraft.counts || {}).forEach(([brand, row]) => {
      if (defaults[brand]) Object.entries(row).forEach(([category, value]) => {
        if (CATEGORIES.includes(category)) defaults[brand][category] = Math.max(0, Number(value) || 0);
      });
    });
    return defaults;
  });
  const [topBrands, setTopBrands] = useState<string[]>(() => normalizeTopBrands(initialDraft.topBrands, allBrands));
  const [entryMode, setEntryMode] = useState<'category' | 'matrix'>(() => readStored(ENTRY_MODE_KEY, 'category'));
  const [expandedBrands, setExpandedBrands] = useState<string[]>([]);
  const [savedVisits, setSavedVisits] = useState<Visit[]>(() => readStored(SAVED_KEY, []));
  const [selectedId, setSelectedId] = useState<string | null>(null);
  const [query, setQuery] = useState('');
  const [toast, setToast] = useState('');
  const [mobileSavedOpen, setMobileSavedOpen] = useState(false);
  const [deleteTarget, setDeleteTarget] = useState<string | null>(null);
  const [lastSavedAt, setLastSavedAt] = useState('');

  useEffect(() => {
    try {
      localStorage.setItem(DRAFT_KEY, JSON.stringify({ fields, counts, topBrands }));
      setLastSavedAt(new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' }));
    } catch {
      setToast('Could not save draft on this device');
    }
  }, [fields, counts, topBrands]);
  useEffect(() => {
    try { localStorage.setItem(SAVED_KEY, JSON.stringify(savedVisits)); }
    catch { showToast('Storage is full. Export or remove a saved visit.'); }
  }, [savedVisits]);
  useEffect(() => {
    try { localStorage.setItem(ENTRY_MODE_KEY, JSON.stringify(entryMode)); } catch { /* preference only */ }
  }, [entryMode]);
  useEffect(() => {
    if (!toast) return;
    const timer = window.setTimeout(() => setToast(''), 2200);
    return () => window.clearTimeout(timer);
  }, [toast]);

  function showToast(message: string) {
    setToast(message);
  }
  function updateField<K extends keyof VisitFields>(key: K, value: VisitFields[K]) {
    setFields((current) => ({ ...current, [key]: value }));
  }
  function addBrand(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    const brand = brandInput.trim().replace(/\s+/g, ' ').toUpperCase();
    if (!brand) {
      showToast('Enter a brand name first');
      return;
    }
    if (allBrands.some((item) => item.toLowerCase() === brand.toLowerCase())) {
      showToast(`${brand} is already in the list`);
      return;
    }
    const nextBrands = [...customBrands, brand];
    try {
      localStorage.setItem(CUSTOM_BRANDS_KEY, JSON.stringify(nextBrands));
    } catch {
      showToast('Could not save this brand on this device');
      return;
    }
    setCustomBrands(nextBrands);
    setCounts((current) => ({
      ...current,
      [brand]: current[brand] ?? Object.fromEntries(CATEGORIES.map((category) => [category, 0])),
    }));
    setBrandInput('');
    setQuery('');
    showToast(`${brand} added and saved on this device`);
  }
  function changeCount(brand: string, category: string, amount: number) {
    setCounts((current) => ({
      ...current,
      [brand]: { ...current[brand], [category]: Math.max(0, (current[brand]?.[category] || 0) + amount) },
    }));
  }
  function changeTopBrand(rank: number, brand: string) {
    setTopBrands((current) => current.map((selected, index) => index === rank ? brand : selected));
  }
  function toggleBrand(brand: string) {
    setExpandedBrands((current) => current.includes(brand)
      ? current.filter((item) => item !== brand)
      : [...current, brand]);
  }
  function saveVisit() {
    const record: Visit = {
      ...fields,
      id: selectedId || `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
      savedAt: new Date().toISOString(),
      counts: JSON.parse(JSON.stringify(counts)),
      topBrands: [...topBrands],
    };
    setSavedVisits((current) => selectedId
      ? current.map((visit) => visit.id === selectedId ? record : visit)
      : [record, ...current]);
    setSelectedId(record.id);
    showToast(selectedId ? 'Visit updated and saved' : 'Visit saved on this device');
  }
  function loadVisit(visit: Visit) {
    setFields({ managerName: visit.managerName, shopName: visit.shopName, visitDate: visit.visitDate, outletCount: visit.outletCount, outletVisitAddress: visit.outletVisitAddress });
    const next = blankCounts(allBrands);
    Object.entries(visit.counts || {}).forEach(([brand, row]) => {
      if (next[brand]) Object.entries(row).forEach(([category, value]) => {
        if (CATEGORIES.includes(category)) next[brand][category] = Math.max(0, Number(value) || 0);
      });
    });
    setCounts(next);
    setTopBrands(normalizeTopBrands(visit.topBrands, allBrands));
    setExpandedBrands([]);
    setSelectedId(visit.id);
    showToast(`Opened ${visit.shopName || 'saved visit'}`);
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }
  function startNewVisit() {
    setFields(blankFields());
    setCounts(blankCounts(allBrands));
    setTopBrands(blankTopBrands());
    setExpandedBrands([]);
    setSelectedId(null);
    showToast('New visit started');
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }
  async function exportVisit(visit: Visit) {
    try {
      const templateResponse = await fetch(templateUrl);
      if (!templateResponse.ok) throw new Error('The Excel template could not be loaded.');
      const templateBytes = await templateResponse.arrayBuffer();
      const workbookBytes = await buildVisitWorkbook(templateBytes, visit, allBrands, CATEGORIES);
      const workbookBuffer = new ArrayBuffer(workbookBytes.byteLength);
      new Uint8Array(workbookBuffer).set(workbookBytes);
      const blob = new Blob([workbookBuffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = `${safeFilePart(visit.shopName)}-${visit.visitDate || 'visit'}.xlsx`;
      document.body.appendChild(link);
      link.click();
      link.remove();
      window.setTimeout(() => URL.revokeObjectURL(url), 1000);
      showToast('Excel workbook downloaded');
    } catch {
      showToast('Could not create the Excel workbook. Please try again.');
    }
  }
  function generateExcel() {
    const saved = selectedId ? savedVisits.find((item) => item.id === selectedId) : undefined;
    void exportVisit({ ...fields, id: saved?.id ?? 'draft', savedAt: saved?.savedAt ?? new Date().toISOString(), counts, topBrands });
  }
  function printCurrent() {
    window.print();
  }
  const visibleBrands = allBrands.filter((brand) => brand.toLowerCase().includes(query.trim().toLowerCase()));
  const totalUnits = useMemo(() => allBrands.reduce(
    (sum, brand) => sum + DISPLAY_CATEGORIES.reduce((subtotal, category) => subtotal + (counts[brand]?.[category] ?? 0), 0),
    0,
  ), [allBrands, counts]);
  const populatedBrands = useMemo(() => allBrands.filter(
    (brand) => DISPLAY_CATEGORIES.some((category) => (counts[brand]?.[category] ?? 0) > 0),
  ).length, [allBrands, counts]);
  const isEditingSaved = Boolean(selectedId);

  return (
    <div className="app-shell">
      <header className="topbar">
        <div className="brand-lockup">
          <div className="brand-mark"><ClipboardList size={18} strokeWidth={1.8} /></div>
          <div><div className="brand-name">Outlet Visit Counter</div><div className="brand-kicker">Field inventory / MY</div></div>
        </div>
        <div className="top-meta">
          <span className="sync-dot" />
          <span>Saved locally</span>
          <button className="secondary-button new-visit" type="button" onClick={startNewVisit}><Plus size={14} /> New visit</button>
        </div>
      </header>

      <main className="page-wrap">
        <div className="page-heading">
          <div>
            <div className="eyebrow">Field record / {fields.visitDate || today()}</div>
            <h1>{fields.shopName || 'Outlet visit'}</h1>
            <p>Record the display, one count at a time.</p>
          </div>
          <div className="draft-status"><span className="draft-indicator" />{isEditingSaved ? 'Editing saved visit' : `Draft saved${lastSavedAt ? ` at ${lastSavedAt}` : ''}`}</div>
        </div>

        <div className="workspace">
          <div className="main-column">
            <section className="panel visit-panel" aria-labelledby="visit-details-heading">
              <div className="section-head">
                <div className="section-title"><span className="section-number">01</span><h2 id="visit-details-heading">Visit details</h2></div>
                <span className="section-note">Saved automatically as a draft</span>
              </div>
              <div className="fields-grid">
                <div className="field">
                  <label htmlFor="managerName">Manager name</label>
                  <input id="managerName" value={fields.managerName} onChange={(event) => updateField('managerName', event.target.value)} placeholder="Name of manager" autoComplete="name" />
                </div>
                <div className="field">
                  <label htmlFor="shopName">Shop name</label>
                  <input id="shopName" value={fields.shopName} onChange={(event) => updateField('shopName', event.target.value)} placeholder="Outlet / retailer" />
                </div>
                <div className="field">
                  <label htmlFor="visitDate">Visit date</label>
                  <input id="visitDate" type="date" value={fields.visitDate} onChange={(event) => updateField('visitDate', event.target.value)} />
                </div>
                <div className="field">
                  <label htmlFor="outletCount">Outlet count</label>
                  <input id="outletCount" type="number" min="0" inputMode="numeric" value={fields.outletCount} onChange={(event) => updateField('outletCount', event.target.value)} placeholder="0" />
                </div>
                <div className="field address">
                  <label htmlFor="outletVisitAddress">Outlet visit address</label>
                  <textarea id="outletVisitAddress" rows={1} value={fields.outletVisitAddress} onChange={(event) => updateField('outletVisitAddress', event.target.value)} placeholder="Street, town, or outlet location" />
                </div>
              </div>
            </section>

            <section className="panel inventory-panel" aria-labelledby="inventory-heading">
              <div className="inventory-heading">
                <div className="inventory-title">
                  <div className="section-title"><span className="section-number">02</span><h2 id="inventory-heading">Display count</h2></div>
                  <p>Tap + or − as you check each brand. Counts stay on this device.</p>
                </div>
                <div className="totals">
                  <div className="total-block"><div className="total-num">{totalUnits}</div><div className="total-caption">Units counted</div></div>
                  <div className="total-block"><div className="total-num">{populatedBrands}<span style={{ fontSize: 12, color: '#829087' }}> / {allBrands.length}</span></div><div className="total-caption">Brands seen</div></div>
                </div>
                <div className="search-wrap">
                  <Search size={14} />
                  <input className="search-input" type="search" aria-label="Find a brand" placeholder="Find a brand" value={query} onChange={(event) => setQuery(event.target.value)} />
                </div>
              </div>
              <form className="add-brand-row" onSubmit={addBrand}>
                <div className="add-brand-heading">
                  <label htmlFor="newBrand">Add a brand</label>
                  <span>Saved on this device</span>
                </div>
                <div className="add-brand-controls">
                  <input
                    id="newBrand"
                    type="text"
                    maxLength={50}
                    autoComplete="off"
                    value={brandInput}
                    onChange={(event) => setBrandInput(event.target.value)}
                    placeholder="Enter a brand name"
                  />
                  <button type="submit"><Plus size={15} /> Add brand</button>
                </div>
              </form>
              <div className="print-only print-meta">
                <strong>{fields.shopName || 'Outlet visit'}</strong> · {fields.visitDate} · Manager: {fields.managerName || '—'} · Address: {fields.outletVisitAddress || '—'} · Outlet count: {fields.outletCount || '—'}
              </div>
              <div className="mode-switch" role="group" aria-label="Entry style">
                <button type="button" className={entryMode === 'category' ? 'active' : ''} aria-pressed={entryMode === 'category'} onClick={() => setEntryMode('category')}>Category buttons</button>
                <button type="button" className={entryMode === 'matrix' ? 'active' : ''} aria-pressed={entryMode === 'matrix'} onClick={() => setEntryMode('matrix')}>Brand table</button>
              </div>
              {entryMode === 'category' && <div className="category-entry">
                {CATEGORY_LAYOUT.map((group) => <div className="category-group" key={group.key}>
                  <h3 className="category-heading">{group.title}</h3>
                  {group.categories.map((category) => <div className="category-block" key={category}>
                    <h4 className="category-name">{category}<span>{CATEGORY_TITLES[category]}</span></h4>
                    <div className="brand-button-row">
                      {visibleBrands.map((brand) => {
                        const value = counts[brand]?.[category] ?? 0;
                        return <span className={`brand-press${value > 0 ? ' has-count' : ''}`} key={brand}>
                          <button type="button" className="brand-press-main" aria-label={`Add one ${brand} ${category}`} onClick={() => changeCount(brand, category, 1)}>
                            {brand}{value > 0 && <b>{value}</b>}
                          </button>
                          {value > 0 && <button type="button" className="brand-press-minus" aria-label={`Remove one ${brand} ${category}`} onClick={() => changeCount(brand, category, -1)}><Minus size={12} /></button>}
                        </span>;
                      })}
                      {visibleBrands.length === 0 && <div className="matrix-empty">No brand matches “{query}”.</div>}
                    </div>
                  </div>)}
                </div>)}
              </div>}
              {entryMode === 'matrix' && <>
              <div className="matrix-scroll">
                <table className="matrix">
                  <thead><tr>
                    <th scope="col">BRAND</th>
                    {DISPLAY_CATEGORIES.map((category) => <th scope="col" key={category} title={CATEGORY_TITLES[category]}>{category}</th>)}
                  </tr></thead>
                  <tbody>
                    {visibleBrands.map((brand) => (
                      <tr key={brand}>
                        <td><div className="brand-cell"><span className="brand-index">{String(allBrands.indexOf(brand) + 1).padStart(2, '0')}</span><span className="brand-label">{brand}</span></div></td>
                        {DISPLAY_CATEGORIES.map((category) => {
                          const value = counts[brand]?.[category] ?? 0;
                          return <td key={category}>
                            <div className="count-control">
                              <button type="button" aria-label={`Decrease ${brand} ${category}${value === 0 ? ' (zero)' : ''}`} title={`Decrease ${brand} ${CATEGORY_TITLES[category]}`} disabled={value === 0} onClick={() => changeCount(brand, category, -1)}><Minus size={13} /></button>
                              <span className="count-value" aria-live="polite">{value}</span>
                              <button type="button" aria-label={`Increase ${brand} ${category}`} title={`Increase ${brand} ${CATEGORY_TITLES[category]}`} onClick={() => changeCount(brand, category, 1)}><Plus size={13} /></button>
                            </div>
                          </td>;
                        })}
                      </tr>
                    ))}
                    {visibleBrands.length === 0 && <tr><td colSpan={DISPLAY_CATEGORIES.length + 1}><div className="matrix-empty">No brand matches “{query}”.</div></td></tr>}
                  </tbody>
                </table>
              </div>
              <div className="brand-card-list" aria-label="Display counts by brand">
                {visibleBrands.map((brand) => {
                  const isExpanded = expandedBrands.includes(brand);
                  const brandTotal = DISPLAY_CATEGORIES.reduce((sum, category) => sum + (counts[brand]?.[category] ?? 0), 0);
                  const brandId = `brand-counts-${allBrands.indexOf(brand)}`;
                  return <article className={`brand-card${isExpanded ? ' expanded' : ''}`} key={brand}>
                    <button
                      className="brand-card-toggle"
                      type="button"
                      aria-expanded={isExpanded}
                      aria-controls={isExpanded ? brandId : undefined}
                      onClick={() => toggleBrand(brand)}
                    >
                      <span className="brand-cell">
                        <span className="brand-index">{String(allBrands.indexOf(brand) + 1).padStart(2, '0')}</span>
                        <span className="brand-label">{brand}</span>
                      </span>
                      <span className="brand-card-summary">{brandTotal ? `${brandTotal} ${brandTotal === 1 ? 'unit' : 'units'}` : 'Tap to count'}</span>
                      <ChevronDown className="brand-card-chevron" size={17} />
                    </button>
                    {isExpanded && <div className="mobile-count-grid" id={brandId}>
                      {DISPLAY_CATEGORIES.map((category) => {
                        const value = counts[brand]?.[category] ?? 0;
                        return <div className="mobile-count-cell" key={category}>
                          <div className="mobile-count-name"><strong>{category}</strong><span>{CATEGORY_TITLES[category]}</span></div>
                          <div className="count-control">
                            <button type="button" aria-label={`Decrease ${brand} ${category}${value === 0 ? ' (zero)' : ''}`} disabled={value === 0} onClick={() => changeCount(brand, category, -1)}><Minus size={16} /></button>
                            <span className="count-value" aria-live="polite">{value}</span>
                            <button type="button" aria-label={`Increase ${brand} ${category}`} onClick={() => changeCount(brand, category, 1)}><Plus size={16} /></button>
                          </div>
                        </div>;
                      })}
                    </div>}
                  </article>;
                })}
                {visibleBrands.length === 0 && <div className="brand-card-empty">No brand matches “{query}”.</div>}
              </div>
              </>}
            </section>
            <section className="panel top-brands-panel" aria-labelledby="top-brands-heading">
              <div className="section-head">
                <div className="section-title"><span className="section-number">03</span><h2 id="top-brands-heading">Top 3 brands in this outlet</h2></div>
                <span className="section-note">Choose each brand once</span>
              </div>
              <div className="top-brand-grid">
                {topBrands.map((brand, rank) => (
                  <div className="top-brand-slot" key={rank}>
                    <span className="top-brand-rank">{String(rank + 1).padStart(2, '0')}</span>
                    <div className="field">
                      <label htmlFor={`top-brand-${rank + 1}`}>Rank {rank + 1}</label>
                      <select
                        id={`top-brand-${rank + 1}`}
                        className="top-brand-select"
                        value={brand}
                        onChange={(event) => changeTopBrand(rank, event.target.value)}
                      >
                        <option value="">Select a brand</option>
                        {allBrands.map((option) => (
                          <option
                            key={option}
                            value={option}
                            disabled={topBrands.some((selected, index) => index !== rank && selected === option)}
                          >
                            {option}
                          </option>
                        ))}
                      </select>
                    </div>
                  </div>
                ))}
              </div>
            </section>
            <div className="generate-submit">
              <button type="button" className="secondary-button" onClick={generateExcel}><ArrowDownToLine size={14} /> Generate</button>
              <button type="button" className="save-button" onClick={saveVisit}><FileText size={16} />{isEditingSaved ? 'Submit update' : 'Submit'}</button>
            </div>
          </div>

          <aside className="sidebar">
            <section className="save-card">
              <div className="save-card-top"><h3>{isEditingSaved ? 'Update this visit' : 'Ready to save?'}</h3><span className="save-status"><Check size={12} style={{ verticalAlign: '-2px' }} /> On device</span></div>
              <button type="button" className="save-button" onClick={saveVisit}><FileText size={16} />{isEditingSaved ? 'Update saved visit' : 'Save visit record'}</button>
              <div className="draft-actions">
                <button type="button" className="secondary-button" style={{ flex: 1 }} onClick={printCurrent}><Printer size={13} /> Print sheet</button>
                <button type="button" className="secondary-button" style={{ flex: 1 }} onClick={generateExcel}><ArrowDownToLine size={13} /> Export Excel</button>
              </div>
              <p className="save-hint">Your working draft is saved automatically.</p>
            </section>
            <button className="mobile-saved-toggle" type="button" onClick={() => setMobileSavedOpen((open) => !open)} aria-expanded={mobileSavedOpen}>
              <span>Saved visits · {savedVisits.length}</span><ChevronDown size={16} style={{ transform: mobileSavedOpen ? 'rotate(180deg)' : undefined, transition: 'transform .16s' }} />
            </button>
            <section className={`panel side-panel${mobileSavedOpen ? ' mobile-open' : ''}`}>
              <div className="side-heading"><h3>Saved visits</h3><span className="saved-badge">{savedVisits.length}</span></div>
              <div className="visit-list">
                {savedVisits.length === 0
                  ? <div className="empty-saved"><div className="empty-icon"><MapPin size={16} /></div>Saved outlet visits will appear here.<br />Your records stay on this device.</div>
                  : savedVisits.map((visit) => (
                    <div className="visit-item" key={visit.id}>
                      <div className="visit-main" role="button" tabIndex={0} onClick={() => loadVisit(visit)} onKeyDown={(event) => { if (event.key === 'Enter' || event.key === ' ') loadVisit(visit); }}>
                        <div className="visit-shop">{visit.shopName || 'Untitled outlet'}</div>
                        <div className="visit-meta">{visit.visitDate || 'No date'} · {visit.managerName || 'No manager'}</div>
                      </div>
                      <div className="visit-actions">
                        <button type="button" className="icon-button" title="Export this visit as an Excel workbook" aria-label={`Export ${visit.shopName || 'visit'} as Excel workbook`} onClick={() => void exportVisit(visit)}><ArrowDownToLine size={14} /></button>
                        <button type="button" className="icon-button danger" title="Delete saved visit" aria-label={`Delete ${visit.shopName || 'visit'}`} onClick={() => setDeleteTarget(visit.id)}><Trash2 size={14} /></button>
                      </div>
                    </div>
                  ))}
              </div>
            </section>
          </aside>
        </div>
      </main>

      <div className={`toast-message${toast ? ' visible' : ''}`} role="status" aria-live="polite">{toast}</div>
      {deleteTarget && <div className="confirm-overlay" role="presentation" onMouseDown={(event) => { if (event.target === event.currentTarget) setDeleteTarget(null); }}>
        <div className="confirm-box" role="dialog" aria-modal="true" aria-labelledby="delete-heading">
          <h3 id="delete-heading">Delete this visit?</h3>
          <p>This saved record will be removed from this device. This cannot be undone.</p>
          <div className="confirm-actions">
            <button type="button" onClick={() => setDeleteTarget(null)}>Keep visit</button>
            <button type="button" className="delete-confirm" onClick={() => { setSavedVisits((current) => current.filter((visit) => visit.id !== deleteTarget)); if (selectedId === deleteTarget) startNewVisit(); setDeleteTarget(null); showToast('Saved visit deleted'); }}>Delete record</button>
          </div>
        </div>
      </div>}
    </div>
  );
}

export default App;
