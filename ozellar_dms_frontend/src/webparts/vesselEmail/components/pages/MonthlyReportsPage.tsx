import * as React from 'react';
import * as ReactDOM from 'react-dom';
import { Icon } from '@fluentui/react/lib/Icon';
import type VesselEmail from '../VesselEmail';
import { DmsPageHeader, DmsEmptyState, DmsLoadingState } from '../dmsDesignSystem';
import { CustomDropdown, CustomDropdownOption } from '../CustomDropdown';
import { VESSEL_TYPES } from '../constants';

// Monthly Reports: recurring per-vessel report types, applicability, upload + auto-matching, and a
// per-vessel x per-type status matrix with "needs attention" (missing / due soon) surfaced.
// Backend: app/monthly_reports_api.py. Styles: styles/pages/_monthly-reports.scss

type Tab = 'dashboard' | 'settings';
type CellStatus = 'received' | 'pending_review' | 'due_soon' | 'missing' | 'not_yet_due';
type Scope = 'all_ships' | 'ship_type' | 'vessel';
type MatrixLevel = 'mandatory' | 'optional' | 'none';

interface ReportType {
  id: number; name: string; description: string | null; due_day: number; keywords: string | null; is_active: boolean;
}

interface ApplicabilityRule {
  id: number; report_type_id: number; report_type_name: string | null; scope: Scope;
  ship_type: string | null; vessel_id: number | null; vessel_name: string | null; is_required: boolean;
}

interface Submission {
  id: number; vessel_id: number | null; vessel_name: string | null;
  report_type_id: number | null; report_type_name: string | null;
  period_year: number; period_month: number; period_label: string | null;
  filename: string | null; sharepoint_file_url: string | null;
  match_method: string; match_confidence: 'high' | 'low' | 'manual';
  approval_status: 'pending' | 'approved' | 'rejected'; approved_by: string | null;
  rejection_reason: string | null; upload_batch_id: string | null; uploaded_by: string | null;
  status: string; needs_review: boolean; created_at: string | null;
  upload_error?: string | null;
}

interface MatrixCell { report_type_id: number; report_type_name: string; status: CellStatus; submission_id: number | null }
interface VesselRow { vessel_id: number; name: string; vessel_type: string | null; required: number; cells: MatrixCell[]; missing: number }
interface StatusMatrix {
  period: string; period_label: string;
  kpis: { vessels: number; received: number; pending_review: number; missing: number; due_soon: number; not_yet_due: number };
  by_vessel: VesselRow[]; gaps: VesselRow[];
}

interface VesselOption { vessel_id: number; name: string }

async function readError(res: Response): Promise<{ message: string; errors: string[] }> {
  try {
    const body = await res.json();
    const d = body?.detail;
    if (d && typeof d === 'object') return { message: d.message || 'Request failed', errors: d.errors || [] };
    return { message: typeof d === 'string' ? d : `Request failed (${res.status})`, errors: [] };
  } catch {
    return { message: `Request failed (${res.status})`, errors: [] };
  }
}

function shiftMonth(year: number, month: number, delta: number): { year: number; month: number } {
  const total = year * 12 + (month - 1) + delta;
  return { year: Math.floor(total / 12), month: (total % 12) + 1 };
}

const MONTH_NAMES = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
function monthLabel(year: number, month: number): string {
  return `${MONTH_NAMES[month - 1]} ${year}`;
}

const STATUS_LABEL: Record<CellStatus, string> = {
  received: 'Received', pending_review: 'Pending review', due_soon: 'Due soon',
  missing: 'Missing', not_yet_due: 'Not yet due',
};
const STATUS_ICON: Record<CellStatus, string> = {
  received: 'CompletedSolid', pending_review: 'Clock', due_soon: 'Warning',
  missing: 'StatusErrorFull', not_yet_due: 'CircleRing',
};

function StatusBadge({ status }: { status: CellStatus }): React.ReactElement {
  return (
    <span className={`mr-badge mr-badge--${status}`} title={STATUS_LABEL[status]}>
      <Icon iconName={STATUS_ICON[status]} />
    </span>
  );
}

// Same overlay/card shape as the other modals in this app (e.g. CreateCertificateTypeModal) -
// a two-step "+ Add" button then a focused dialog, instead of an always-open inline form row.
function ModalShell({ title, onClose, width = 480, children }: {
  title: string; onClose: () => void; width?: number; children: React.ReactNode;
}): React.ReactElement {
  return ReactDOM.createPortal(
    <div className="mr-modal-overlay" onClick={onClose}>
      <div className="mr-modal" style={{ maxWidth: width }} onClick={e => e.stopPropagation()}>
        <div className="mr-modal__head">
          <span className="mr-modal__title">{title}</span>
          <button type="button" className="mr-modal__close" onClick={onClose} aria-label="Close"><Icon iconName="Cancel" /></button>
        </div>
        <div className="mr-modal__body">{children}</div>
      </div>
    </div>,
    document.body
  );
}

export function MonthlyReportsPage({ host }: { host: VesselEmail }): React.ReactElement {
  const isAdmin = host._isAdmin();
  const [tab, setTab] = React.useState<Tab>('dashboard');
  const [showUpload, setShowUpload] = React.useState(false);
  const [refreshSignal, setRefreshSignal] = React.useState(0);

  const today = new Date();
  const [period, setPeriod] = React.useState<{ year: number; month: number }>({ year: today.getFullYear(), month: today.getMonth() + 1 });
  const goPeriod = (delta: number): void => setPeriod(p => shiftMonth(p.year, p.month, delta));

  const getFormDataHeaders = React.useCallback((): Record<string, string> => {
    const h: Record<string, string> = {};
    const base = host._headers();
    for (const [k, v] of Object.entries(base)) {
      if (k.toLowerCase() !== 'content-type' && v) h[k] = v;
    }
    return h;
  }, [host]);

  // ── Shared reference data ──────────────────────────────────────────────
  const [vessels, setVessels] = React.useState<VesselOption[]>([]);
  const [shipTypes, setShipTypes] = React.useState<string[]>([]);
  const [types, setTypes] = React.useState<ReportType[]>([]);

  const loadReferenceData = React.useCallback(async () => {
    try {
      const [regRes, optRes, typeRes] = await Promise.all([
        fetch(`${host._base()}/api/ship-register`, { headers: host._headers(), cache: 'no-store' }),
        fetch(`${host._base()}/api/ship-register/options`, { headers: host._headers(), cache: 'no-store' }),
        fetch(`${host._base()}/api/monthly-reports/types?include_inactive=true`, { headers: host._headers(), cache: 'no-store' }),
      ]);
      if (regRes.ok) {
        const items = ((await regRes.json()).items || []) as Array<{ vessel_id: number; name: string }>;
        setVessels(items.map(i => ({ vessel_id: i.vessel_id, name: i.name })));
      }
      if (optRes.ok) {
        // Ship Register's own ship_types master list is commonly empty (nobody's seeded it yet) -
        // Certificate Master falls back to the same fixed list for exactly this reason.
        const fetched = ((await optRes.json()).ship_types || []) as string[];
        setShipTypes(fetched.length > 0 ? fetched : VESSEL_TYPES);
      }
      if (typeRes.ok) setTypes(((await typeRes.json()).items || []) as ReportType[]);
    } catch { /* non-fatal: dropdowns stay empty, tabs still load their own data */ }
  }, [host]);

  React.useEffect(() => { void loadReferenceData(); }, [loadReferenceData]);

  const vesselOptions: CustomDropdownOption[] = vessels.map(v => ({ key: v.vessel_id, text: v.name }));
  const activeTypeOptions: CustomDropdownOption[] = types.filter(t => t.is_active).map(t => ({ key: t.id, text: t.name }));
  const shipTypeOptions: CustomDropdownOption[] = shipTypes.map(s => ({ key: s, text: s }));

  // ── Report Master (types + applicability), owned here so the one "+ Add" action can
  // live at the top of the page, next to the title, like Certificate Master's toolbar ──
  const [rules, setRules] = React.useState<ApplicabilityRule[]>([]);
  const [rulesLoading, setRulesLoading] = React.useState(true);
  const [settingsError, setSettingsError] = React.useState('');
  const [showAddType, setShowAddType] = React.useState(false);
  const [newTypeName, setNewTypeName] = React.useState('');
  const [newTypeDueDay, setNewTypeDueDay] = React.useState(10);
  const [newTypeKeywords, setNewTypeKeywords] = React.useState('');
  const [newScope, setNewScope] = React.useState<Scope>('all_ships');
  const [newShipType, setNewShipType] = React.useState<string | null>(null);
  const [newVesselId, setNewVesselId] = React.useState<number | null>(null);
  const [newRequired, setNewRequired] = React.useState(true);
  const [savingType, setSavingType] = React.useState(false);

  const loadRules = React.useCallback(async () => {
    setRulesLoading(true); setSettingsError('');
    try {
      const res = await fetch(`${host._base()}/api/monthly-reports/applicability`, { headers: host._headers(), cache: 'no-store' });
      if (!res.ok) throw new Error((await readError(res)).message);
      setRules((await res.json()).items || []);
    } catch (e) {
      setSettingsError((e as Error).message);
    } finally {
      setRulesLoading(false);
    }
  }, [host]);
  React.useEffect(() => { void loadRules(); }, [loadRules]);

  const resetAddTypeForm = (): void => {
    setNewTypeName(''); setNewTypeKeywords(''); setNewTypeDueDay(10);
    setNewScope('all_ships'); setNewShipType(null); setNewVesselId(null); setNewRequired(true);
  };

  // One combined action - create the report type and its applicability rule together,
  // instead of two separate "add type" / "add rule" steps.
  const addReportType = async (): Promise<void> => {
    if (!newTypeName.trim()) { setSettingsError('Name is required.'); return; }
    if (newScope === 'ship_type' && !newShipType) { setSettingsError('Choose a ship type.'); return; }
    if (newScope === 'vessel' && !newVesselId) { setSettingsError('Choose a vessel.'); return; }
    setSavingType(true); setSettingsError('');
    try {
      const typeRes = await fetch(`${host._base()}/api/monthly-reports/types`, {
        method: 'POST', headers: host._headers(),
        body: JSON.stringify({ name: newTypeName.trim(), due_day: newTypeDueDay, keywords: newTypeKeywords.trim() || null }),
      });
      if (!typeRes.ok) throw new Error((await readError(typeRes)).message);
      const newType = await typeRes.json();
      const ruleRes = await fetch(`${host._base()}/api/monthly-reports/mapping`, {
        method: 'POST', headers: host._headers(),
        body: JSON.stringify({
          rules: [{
            report_type_id: newType.id, scope: newScope,
            ship_type: newScope === 'ship_type' ? newShipType : null,
            vessel_id: newScope === 'vessel' ? newVesselId : null,
            is_required: newRequired, remove: false,
          }],
        }),
      });
      if (!ruleRes.ok) throw new Error((await readError(ruleRes)).message);
      resetAddTypeForm();
      setShowAddType(false);
      await Promise.all([loadReferenceData(), loadRules()]);
    } catch (e) {
      setSettingsError((e as Error).message);
    } finally {
      setSavingType(false);
    }
  };

  const toggleTypeActive = async (t: ReportType): Promise<void> => {
    try {
      const res = await fetch(`${host._base()}/api/monthly-reports/types/${t.id}`, {
        method: 'PATCH', headers: host._headers(), body: JSON.stringify({ is_active: !t.is_active }),
      });
      if (!res.ok) throw new Error((await readError(res)).message);
      await loadReferenceData();
    } catch (e) {
      setSettingsError((e as Error).message);
    }
  };

  // ── Applicability matrix (report type x ship type), same click-to-cycle + batched
  // save/discard interaction as Certificate Master's matrix ──────────────────────────
  const [reportSearch, setReportSearch] = React.useState('');
  const [matrixLevels, setMatrixLevels] = React.useState<Record<string, MatrixLevel>>({});
  const [initialMatrixLevels, setInitialMatrixLevels] = React.useState<Record<string, MatrixLevel>>({});
  const [savingMatrix, setSavingMatrix] = React.useState(false);

  React.useEffect(() => {
    const levels: Record<string, MatrixLevel> = {};
    for (const t of types) {
      const allRule = rules.find(r => r.report_type_id === t.id && r.scope === 'all_ships');
      const allLevel: MatrixLevel = allRule ? (allRule.is_required ? 'mandatory' : 'optional') : 'none';
      for (const st of shipTypes) {
        const stRule = rules.find(r => r.report_type_id === t.id && r.scope === 'ship_type'
          && (r.ship_type || '').toLowerCase() === st.toLowerCase());
        levels[`${t.id}:${st}`] = stRule ? (stRule.is_required ? 'mandatory' : 'optional') : allLevel;
      }
    }
    setMatrixLevels(levels);
    setInitialMatrixLevels(levels);
  }, [types, rules, shipTypes]);

  const hasMatrixChanges = Object.keys(matrixLevels).some(k => matrixLevels[k] !== initialMatrixLevels[k]);
  const changedCellCount = Object.keys(matrixLevels).filter(k => matrixLevels[k] !== initialMatrixLevels[k]).length;

  const toggleCell = (typeId: number, shipType: string): void => {
    const key = `${typeId}:${shipType}`;
    const current = matrixLevels[key] || 'none';
    const next: MatrixLevel = current === 'mandatory' ? 'optional' : current === 'optional' ? 'none' : 'mandatory';
    setMatrixLevels(prev => ({ ...prev, [key]: next }));
  };

  const discardMatrixChanges = (): void => setMatrixLevels({ ...initialMatrixLevels });

  const saveMatrixChanges = async (): Promise<void> => {
    setSavingMatrix(true); setSettingsError('');
    try {
      const payload = Object.keys(matrixLevels)
        .filter(key => matrixLevels[key] !== initialMatrixLevels[key])
        .map(key => {
          const [typeIdStr, shipType] = key.split(':');
          const level = matrixLevels[key];
          return {
            report_type_id: Number(typeIdStr), scope: 'ship_type' as const, ship_type: shipType,
            is_required: level === 'mandatory', remove: level === 'none',
          };
        });
      if (payload.length === 0) return;
      const res = await fetch(`${host._base()}/api/monthly-reports/mapping`, {
        method: 'POST', headers: host._headers(), body: JSON.stringify({ rules: payload }),
      });
      if (!res.ok) throw new Error((await readError(res)).message);
      await loadRules();
    } catch (e) {
      setSettingsError((e as Error).message);
    } finally {
      setSavingMatrix(false);
    }
  };

  const filteredTypes = types.filter(t => {
    const needle = reportSearch.trim().toLowerCase();
    if (!needle) return true;
    return t.name.toLowerCase().includes(needle) || (t.keywords || '').toLowerCase().includes(needle);
  });

  return (
    <div className="mr-page">
      <DmsPageHeader title="Monthly Reports" subtitle="Track each vessel's recurring monthly reports, upload a batch, and see what's missing.">
        <button type="button" className="sa-btn sa-btn--primary" onClick={() => setShowUpload(true)}>
          <Icon iconName="CloudUpload" /> Upload Reports
        </button>
        <button type="button" className="sa-btn sa-btn--ghost" title="Refresh" aria-label="Refresh" onClick={() => void loadReferenceData()}>
          <Icon iconName="Refresh" />
        </button>
      </DmsPageHeader>

      <div className="mr-tabs">
        <div className="mr-tabs__buttons">
          <button type="button" className={`mr-tab ${tab === 'dashboard' ? 'mr-tab--active' : ''}`} onClick={() => setTab('dashboard')}>
            <Icon iconName="ViewAll" /> Dashboard
          </button>
          {isAdmin && (
            <button type="button" className={`mr-tab ${tab === 'settings' ? 'mr-tab--active' : ''}`} onClick={() => setTab('settings')}>
              <Icon iconName="Album" /> Report Master
            </button>
          )}
        </div>
        {tab === 'dashboard' && (
          <div className="mr-period">
            <button type="button" className="sa-btn sa-btn--ghost" aria-label="Previous month" onClick={() => goPeriod(-1)}><Icon iconName="ChevronLeft" /></button>
            <span className="mr-period__label">{monthLabel(period.year, period.month)}</span>
            <button type="button" className="sa-btn sa-btn--ghost" aria-label="Next month" onClick={() => goPeriod(1)}><Icon iconName="ChevronRight" /></button>
          </div>
        )}
      </div>

      {tab === 'dashboard' && (
        <DashboardTab host={host} period={period} vesselOptions={vesselOptions} typeOptions={activeTypeOptions} refreshSignal={refreshSignal} />
      )}
      {tab === 'settings' && isAdmin && (
        <>
          {/* Toolbar: search + "+ Add report type", same row/position as Certificate Master's toolbar */}
          <div className="mr-toolbar">
            <div className="mr-toolbar__search">
              <Icon iconName="Search" />
              <input type="text" placeholder="Search report types…" value={reportSearch}
                    onChange={e => setReportSearch(e.target.value)} />
            </div>
            <button type="button" className="sa-btn sa-btn--primary" onClick={() => setShowAddType(true)}>
              <Icon iconName="Add" /> Create Report Type
            </button>
          </div>
          <SettingsTab types={filteredTypes} shipTypes={shipTypes} matrixLevels={matrixLevels}
            onToggleCell={toggleCell} onToggleType={toggleTypeActive} loading={rulesLoading} error={settingsError} />
          {hasMatrixChanges && (
            <div className="mr-unsaved">
              <div className="mr-unsaved__text">
                <Icon iconName="Edit" />
                <div>
                  <div className="mr-unsaved__title">Unsaved Matrix Changes</div>
                  <div className="mr-unsaved__sub">{changedCellCount} {changedCellCount === 1 ? 'rule' : 'rules'} modified. Click Save to persist.</div>
                </div>
              </div>
              <div className="mr-unsaved__actions">
                <button type="button" className="sa-btn sa-btn--ghost" disabled={savingMatrix} onClick={discardMatrixChanges}>Discard</button>
                <button type="button" className="sa-btn sa-btn--primary" disabled={savingMatrix} onClick={() => void saveMatrixChanges()}>
                  <Icon iconName={savingMatrix ? 'Sync' : 'Save'} /> {savingMatrix ? 'Saving…' : 'Save Changes'}
                </button>
              </div>
            </div>
          )}
        </>
      )}

      {showAddType && (
        <ModalShell title="Add report type" onClose={() => setShowAddType(false)}>
          <div className="mr-form-field">
            <label>Name</label>
            <input type="text" placeholder="e.g. Fuel Consumption Report" value={newTypeName}
                  onChange={e => setNewTypeName(e.target.value)} className="mr-input mr-input--block" autoFocus />
          </div>
          <div className="mr-form-field">
            <label>Due day <small className="mr-muted">(day of the following month)</small></label>
            <input type="number" min={1} max={28} value={newTypeDueDay} onChange={e => setNewTypeDueDay(Number(e.target.value))} className="mr-num" />
          </div>
          <div className="mr-form-field">
            <label>Keywords <small className="mr-muted">(comma separated, used to auto-match uploads)</small></label>
            <input type="text" placeholder="fuel, consumption, bunker" value={newTypeKeywords}
                  onChange={e => setNewTypeKeywords(e.target.value)} className="mr-input mr-input--block" />
          </div>
          <div className="mr-form-field">
            <label>Applies to</label>
            <select className="mr-input mr-input--block" value={newScope} onChange={e => setNewScope(e.target.value as Scope)}>
              <option value="all_ships">All ships</option>
              <option value="ship_type">Ship type</option>
              <option value="vessel">Vessel</option>
            </select>
          </div>
          {newScope === 'ship_type' && (
            <div className="mr-form-field">
              <label>Ship type</label>
              <CustomDropdown placeholder="Choose a ship type" options={shipTypeOptions} selectedKey={newShipType ?? undefined}
                onChange={k => setNewShipType(String(k))} width="100%" />
            </div>
          )}
          {newScope === 'vessel' && (
            <div className="mr-form-field">
              <label>Vessel</label>
              <CustomDropdown placeholder="Choose a vessel" options={vesselOptions} selectedKey={newVesselId ?? undefined}
                onChange={k => setNewVesselId(Number(k))} width="100%" />
            </div>
          )}
          <label className="mr-checkbox"><input type="checkbox" checked={newRequired} onChange={e => setNewRequired(e.target.checked)} /> Required</label>
          {settingsError && <div className="mr-error"><Icon iconName="ErrorBadge" /> {settingsError}</div>}
          <div className="mr-modal__actions">
            <button type="button" className="sa-btn sa-btn--ghost" onClick={() => setShowAddType(false)}>Cancel</button>
            <button type="button" className="sa-btn sa-btn--primary" disabled={savingType || !newTypeName.trim()} onClick={() => void addReportType()}>
              {savingType ? 'Saving…' : 'Add report type'}
            </button>
          </div>
        </ModalShell>
      )}

      {showUpload && (
        <UploadModal host={host} getFormDataHeaders={getFormDataHeaders} vesselOptions={vesselOptions}
          onClose={() => setShowUpload(false)} onUploaded={() => setRefreshSignal(s => s + 1)} />
      )}
    </div>
  );
}

// ── Upload modal ─────────────────────────────────────────────────────────────

function UploadModal({ host, getFormDataHeaders, vesselOptions, onClose, onUploaded }: {
  host: VesselEmail; getFormDataHeaders: () => Record<string, string>;
  vesselOptions: CustomDropdownOption[]; onClose: () => void; onUploaded: () => void;
}): React.ReactElement {
  const [files, setFiles] = React.useState<File[]>([]);
  const [vesselHint, setVesselHint] = React.useState<number | null>(null);
  const [uploading, setUploading] = React.useState(false);
  const [uploadError, setUploadError] = React.useState('');
  const [results, setResults] = React.useState<Submission[]>([]);

  const onPickFiles = (e: React.ChangeEvent<HTMLInputElement>): void => {
    setFiles(e.target.files ? Array.from(e.target.files) : []);
  };

  const doUpload = async (): Promise<void> => {
    if (files.length === 0) return;
    setUploading(true); setUploadError('');
    try {
      const fd = new FormData();
      for (const f of files) fd.append('files', f);
      if (vesselHint) fd.append('vessel_id', String(vesselHint));
      const res = await fetch(`${host._base()}/api/monthly-reports/upload`, { method: 'POST', headers: getFormDataHeaders(), body: fd });
      if (!res.ok) throw new Error((await readError(res)).message);
      const body = await res.json();
      setResults((body.items || []) as Submission[]);
      setFiles([]);
      onUploaded();
    } catch (e) {
      setUploadError((e as Error).message);
    } finally {
      setUploading(false);
    }
  };

  return (
    <ModalShell title="Upload monthly reports" onClose={onClose} width={620}>
      <div className="mr-upload">
        <div className="mr-field mr-field--grow">
          <label className="mr-field__label">Files</label>
          <input type="file" multiple onChange={onPickFiles}
                accept=".pdf,.doc,.docx,.xls,.xlsx,.png,.jpg,.jpeg" className="mr-upload__input" />
        </div>
        <div className="mr-field mr-field--grow">
          <CustomDropdown label="Vessel hint (optional)" placeholder="Only used if a file's own content/filename can't resolve a vessel"
            options={vesselOptions} selectedKey={vesselHint ?? undefined}
            onChange={k => setVesselHint(Number(k))} width="100%" />
        </div>
      </div>
      {uploadError && <div className="mr-error"><Icon iconName="ErrorBadge" /> {uploadError}</div>}

      {results.length > 0 && (
        <div className="mr-results">
          {results.map(r => (
            <div key={r.id} className="mr-result-row">
              <Icon iconName={r.needs_review ? 'Warning' : 'CompletedSolid'} className={r.needs_review ? 'fd-ic fd-ic--warn' : 'fd-ic fd-ic--ok'} />
              <span className="mr-result-row__text">
                <span>{r.filename}</span>
                <small>{r.vessel_name || 'Unresolved vessel'} · {r.report_type_name || 'Unresolved type'} · {r.period_label}</small>
              </span>
              <span className={`mr-pill mr-pill--${r.match_confidence}`}>{r.match_confidence}</span>
              {r.sharepoint_file_url ? (
                <a href={r.sharepoint_file_url} target="_blank" rel="noopener noreferrer" title="Open in SharePoint" className="mr-file-link">
                  <Icon iconName="OpenInNewWindow" />
                </a>
              ) : r.upload_error ? (
                <span className="mr-error-inline" title={r.upload_error}><Icon iconName="Info" /></span>
              ) : null}
            </div>
          ))}
        </div>
      )}
      <div className="mr-modal__actions">
        <button type="button" className="sa-btn sa-btn--ghost" onClick={onClose}>Close</button>
        <button type="button" className="sa-btn sa-btn--primary" disabled={files.length === 0 || uploading} onClick={() => void doUpload()}>
          <Icon iconName="CloudUpload" /> {uploading ? 'Uploading…' : `Upload ${files.length ? `(${files.length})` : ''}`}
        </button>
      </div>
    </ModalShell>
  );
}

// ── Dashboard tab ──────────────────────────────────────────────────────────

function DashboardTab({ host, period, vesselOptions, typeOptions, refreshSignal }: {
  host: VesselEmail; period: { year: number; month: number };
  vesselOptions: CustomDropdownOption[]; typeOptions: CustomDropdownOption[]; refreshSignal: number;
}): React.ReactElement {
  const [data, setData] = React.useState<StatusMatrix | null>(null);
  const [loading, setLoading] = React.useState(true);
  const [error, setError] = React.useState('');

  const load = React.useCallback(async () => {
    setLoading(true); setError('');
    try {
      const key = `${period.year}-${String(period.month).padStart(2, '0')}`;
      const res = await fetch(`${host._base()}/api/monthly-reports/status?period=${key}`, { headers: host._headers(), cache: 'no-store' });
      if (!res.ok) throw new Error((await readError(res)).message);
      setData(await res.json());
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setLoading(false);
    }
  }, [host, period, refreshSignal]);
  React.useEffect(() => { void load(); }, [load]);

  const isAdmin = host._isAdmin();
  const [queue, setQueue] = React.useState<Submission[]>([]);
  const [queueLoading, setQueueLoading] = React.useState(true);
  const [queueError, setQueueError] = React.useState('');
  const [busyId, setBusyId] = React.useState<number | null>(null);
  const [edits, setEdits] = React.useState<Record<number, { vessel_id?: number; report_type_id?: number; period_year?: number; period_month?: number }>>({});

  const loadQueue = React.useCallback(async () => {
    setQueueLoading(true); setQueueError('');
    try {
      const res = await fetch(`${host._base()}/api/monthly-reports/submissions?needs_review=true`, { headers: host._headers(), cache: 'no-store' });
      if (!res.ok) throw new Error((await readError(res)).message);
      setQueue((await res.json()).items || []);
    } catch (e) {
      setQueueError((e as Error).message);
    } finally {
      setQueueLoading(false);
    }
  }, [host, refreshSignal]);
  React.useEffect(() => { void loadQueue(); }, [loadQueue]);

  const setEdit = (id: number, patch: Partial<{ vessel_id?: number; report_type_id?: number; period_year?: number; period_month?: number }>): void => {
    setEdits(prev => ({ ...prev, [id]: { ...prev[id], ...patch } }));
  };

  const saveResolve = async (s: Submission): Promise<void> => {
    const e = edits[s.id];
    if (!e) return;
    setBusyId(s.id);
    try {
      const res = await fetch(`${host._base()}/api/monthly-reports/submissions/${s.id}`, {
        method: 'PATCH', headers: host._headers(), body: JSON.stringify(e),
      });
      if (!res.ok) throw new Error((await readError(res)).message);
      setEdits(prev => { const n = { ...prev }; delete n[s.id]; return n; });
      void loadQueue();
    } catch (e2) {
      setQueueError((e2 as Error).message);
    } finally {
      setBusyId(null);
    }
  };

  const approve = async (s: Submission): Promise<void> => {
    setBusyId(s.id);
    try {
      const res = await fetch(`${host._base()}/api/monthly-reports/submissions/${s.id}/approve`, { method: 'POST', headers: host._headers() });
      if (!res.ok) throw new Error((await readError(res)).message);
      void loadQueue();
    } catch (e) {
      setQueueError((e as Error).message);
    } finally {
      setBusyId(null);
    }
  };

  const reject = async (s: Submission): Promise<void> => {
    const reason = window.prompt('Reason for rejecting this submission (optional):') || '';
    setBusyId(s.id);
    try {
      const res = await fetch(`${host._base()}/api/monthly-reports/submissions/${s.id}/reject`, {
        method: 'POST', headers: host._headers(), body: JSON.stringify({ reason }),
      });
      if (!res.ok) throw new Error((await readError(res)).message);
      void loadQueue();
    } catch (e) {
      setQueueError((e as Error).message);
    } finally {
      setBusyId(null);
    }
  };

  if (loading && !data) return <DmsLoadingState label="Loading status…" />;
  if (!data) {
    return (
      <div className="mr-empty-wrap">
        <DmsEmptyState icon="ErrorBadge" tone="danger" title={error || 'Status unavailable.'}>
          <button type="button" className="sa-btn sa-btn--secondary" onClick={() => void load()}>Try again</button>
        </DmsEmptyState>
      </div>
    );
  }

  const columnMap = new Map<number, string>();
  for (const row of data.by_vessel) for (const c of row.cells) columnMap.set(c.report_type_id, c.report_type_name);
  const columns = Array.from(columnMap.entries()).sort((a, b) => a[1].localeCompare(b[1]));

  const k = data.kpis;
  const tiles: Array<{ icon: string; tone: string; value: number; label: string }> = [
    { icon: 'Ferry', tone: 'accent', value: k.vessels, label: 'Vessels' },
    { icon: 'CompletedSolid', tone: 'ok', value: k.received, label: 'Received' },
    { icon: 'Clock', tone: 'accent', value: k.pending_review, label: 'Pending review' },
    { icon: 'Warning', tone: 'warn', value: k.due_soon, label: 'Due soon' },
    { icon: 'StatusErrorFull', tone: k.missing ? 'bad' : 'ok', value: k.missing, label: 'Missing' },
  ];

  return (
    <div className="mr-dash">
      <div className="fd-tiles">
        {tiles.map(t => (
          <div key={t.label} className={`fd-tile fd-tile--${t.tone}`}>
            <span className="fd-tile__icon"><Icon iconName={t.icon} /></span>
            <span className="fd-tile__text"><b>{t.value}</b><small>{t.label}</small></span>
          </div>
        ))}
      </div>

      <section className="fd-card">
        <header className="fd-card__head">
          <Icon iconName="GridViewMedium" className="fd-ic" />
          <span className="fd-card__title">Status matrix</span>
          <span className="fd-card__note">{data.period_label}</span>
        </header>
        {data.by_vessel.length === 0 ? (
          <div className="fd-empty"><Icon iconName="Ferry" className="fd-ic" /> No vessels with applicable monthly reports yet - set this up in Settings.</div>
        ) : columns.length === 0 ? (
          <div className="fd-empty"><Icon iconName="Info" className="fd-ic" /> No report types are mapped to any vessel yet - set this up in Settings.</div>
        ) : (
          <div className="mr-matrix-wrap">
            <table className="mr-matrix">
              <thead>
                <tr>
                  <th className="mr-matrix__vessel">Vessel</th>
                  {columns.map(([id, name]) => <th key={id} title={name}>{name}</th>)}
                </tr>
              </thead>
              <tbody>
                {data.by_vessel.map(row => {
                  const byType = new Map(row.cells.map(c => [c.report_type_id, c]));
                  return (
                    <tr key={row.vessel_id}>
                      <td className="mr-matrix__vessel">{row.name}<small>{row.vessel_type || ''}</small></td>
                      {columns.map(([id]) => {
                        const cell = byType.get(id);
                        return <td key={id} className="mr-matrix__cell">{cell ? <StatusBadge status={cell.status} /> : <span className="mr-muted">-</span>}</td>;
                      })}
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </section>

      <section className="fd-card">
        <header className="fd-card__head">
          <Icon iconName="Flag" className="fd-ic fd-ic--bad" />
          <span className="fd-card__title">Needs attention</span>
          <span className="fd-card__note">vessels with a missing report</span>
        </header>
        {data.gaps.length === 0 ? (
          <div className="fd-empty"><Icon iconName="CompletedSolid" className="fd-ic fd-ic--ok" /> Every applicable report is received or not yet due.</div>
        ) : data.gaps.map(g => (
          <div key={g.vessel_id} className="fd-row fd-row--tight">
            <span className="fd-row__text"><span>{g.name}</span>
              <small>{g.cells.filter(c => c.status === 'missing').map(c => c.report_type_name).join(', ')}</small>
            </span>
            <span className="fd-pill fd-pill--bad">{g.missing} missing</span>
          </div>
        ))}
      </section>

      <section className="fd-card">
        <header className="fd-card__head">
          <Icon iconName="Warning" className="fd-ic fd-ic--warn" />
          <span className="fd-card__title">Review queue</span>
          <span className="fd-card__note">{queue.length} item{queue.length === 1 ? '' : 's'} need{queue.length === 1 ? 's' : ''} a vessel, type or approval</span>
        </header>
        {queueError && <div className="mr-error"><Icon iconName="ErrorBadge" /> {queueError}</div>}
        {queueLoading ? <DmsLoadingState label="Loading…" /> : queue.length === 0 ? (
          <div className="fd-empty"><Icon iconName="CompletedSolid" className="fd-ic fd-ic--ok" /> Nothing waiting for review.</div>
        ) : queue.map(s => {
          const e = edits[s.id] || {};
          const resolved = (e.vessel_id ?? s.vessel_id) && (e.report_type_id ?? s.report_type_id);
          return (
            <div key={s.id} className="mr-review-row">
              <div className="mr-review-row__top">
                <span className="mr-review-row__name">{s.filename}</span>
                <span className={`mr-pill mr-pill--${s.match_confidence}`}>{s.match_confidence}</span>
                {s.sharepoint_file_url && (
                  <a href={s.sharepoint_file_url} target="_blank" rel="noopener noreferrer" title="Open in SharePoint" className="mr-file-link">
                    <Icon iconName="OpenInNewWindow" />
                  </a>
                )}
              </div>
              <div className="mr-review-row__fields">
                <CustomDropdown placeholder="Vessel" options={vesselOptions} selectedKey={e.vessel_id ?? s.vessel_id ?? undefined}
                  onChange={k => setEdit(s.id, { vessel_id: Number(k) })} width={200} />
                <CustomDropdown placeholder="Report type" options={typeOptions} selectedKey={e.report_type_id ?? s.report_type_id ?? undefined}
                  onChange={k => setEdit(s.id, { report_type_id: Number(k) })} width={220} />
                <input type="number" className="mr-num" min={2000} max={2099} value={e.period_year ?? s.period_year}
                      onChange={ev => setEdit(s.id, { period_year: Number(ev.target.value) })} title="Year" />
                <input type="number" className="mr-num" min={1} max={12} value={e.period_month ?? s.period_month}
                      onChange={ev => setEdit(s.id, { period_month: Number(ev.target.value) })} title="Month" />
                <button type="button" className="sa-btn sa-btn--secondary" disabled={busyId === s.id || !edits[s.id]}
                        onClick={() => void saveResolve(s)}>Save</button>
                {isAdmin && (
                  <>
                    <button type="button" className="sa-btn sa-btn--primary" disabled={!resolved || busyId === s.id}
                            onClick={() => void approve(s)}>Approve</button>
                    <button type="button" className="sa-btn sa-btn--ghost" disabled={busyId === s.id}
                            onClick={() => void reject(s)}>Reject</button>
                  </>
                )}
              </div>
            </div>
          );
        })}
      </section>
    </div>
  );
}

// ── Report Master tab (admin) ───────────────────────────────────────────────
// Applicability Matrix, same shape as Certificate Master: rows = report types, columns = ship
// types, cells click-cycle Mandatory -> Conditional -> Exempt (batched, saved via the floating
// "Unsaved Matrix Changes" card in the parent).

const CELL_LABEL: Record<MatrixLevel, string> = { mandatory: '✓', optional: 'C', none: '—' };
const CELL_TOOLTIP: Record<MatrixLevel, string> = {
  mandatory: 'Mandatory requirement. Click to make Conditional.',
  optional: 'Conditional / trade-specific. Click to make Exempt.',
  none: 'Not applicable / exempt. Click to make Mandatory.',
};

function SettingsTab({ types, shipTypes, matrixLevels, onToggleCell, onToggleType, loading, error }: {
  types: ReportType[]; shipTypes: string[]; matrixLevels: Record<string, MatrixLevel>;
  onToggleCell: (typeId: number, shipType: string) => void; onToggleType: (t: ReportType) => void;
  loading: boolean; error: string;
}): React.ReactElement {
  const requiredCountFor = (shipType: string): number =>
    types.filter(t => matrixLevels[`${t.id}:${shipType}`] === 'mandatory').length;

  return (
    <div className="mr-dash">
      {error && <div className="mr-error"><Icon iconName="ErrorBadge" /> {error}</div>}

      <div className="mr-legend">
        <span className="mr-legend__label">Legend:</span>
        <span className="mr-legend__item"><span className="mr-cell mr-cell--mandatory">✓</span> Mandatory (Required)</span>
        <span className="mr-legend__item"><span className="mr-cell mr-cell--optional">C</span> Conditional (Optional / Trade-specific)</span>
        <span className="mr-legend__item"><span className="mr-cell mr-cell--none">—</span> Exempt (Not Applicable)</span>
        <span className="mr-legend__count">{shipTypes.length} Ship Types</span>
      </div>

      <div className="fd-card mr-matrix-card">
        {loading ? <DmsLoadingState label="Loading…" /> : types.length === 0 ? (
          <div className="fd-empty"><Icon iconName="Info" className="fd-ic" /> No report types found - use "Create Report Type" above.</div>
        ) : shipTypes.length === 0 ? (
          <div className="fd-empty"><Icon iconName="Info" className="fd-ic" /> No ship types configured in Ship Register yet.</div>
        ) : (
          <div className="mr-matrix-wrap">
            <table className="mr-master-matrix">
              <thead>
                <tr>
                  <th className="mr-master-matrix__name-col">
                    <div>Report Type</div>
                    <small className="mr-muted">Due day · keywords</small>
                  </th>
                  {shipTypes.map(st => (
                    <th key={st}>
                      <div>{st}</div>
                      <small className="mr-muted">{requiredCountFor(st)} Req</small>
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                <tr className="mr-master-matrix__group">
                  <td colSpan={shipTypes.length + 1}>
                    <Icon iconName="ReportDocument" /> MONTHLY REPORT TYPES <span className="mr-master-matrix__count">{types.length}</span>
                  </td>
                </tr>
                {types.map(t => (
                  <tr key={t.id}>
                    <td className="mr-master-matrix__name-col">
                      <div className="mr-master-matrix__row">
                        <div className="mr-master-matrix__name">
                          <div className="mr-master-matrix__title" title={t.name}>{t.name}</div>
                          <div className="mr-master-matrix__sub">
                            <span>Due by day {t.due_day}</span><span>•</span><span>{t.keywords || 'no keywords'}</span>
                          </div>
                        </div>
                        <button type="button" className={`mr-toggle ${t.is_active ? 'mr-toggle--on' : ''}`} onClick={() => onToggleType(t)}>
                          {t.is_active ? 'Active' : 'Inactive'}
                        </button>
                      </div>
                    </td>
                    {shipTypes.map(st => {
                      const level = matrixLevels[`${t.id}:${st}`] || 'none';
                      return (
                        <td key={st}>
                          <button type="button" className={`mr-cell mr-cell--${level}`} title={CELL_TOOLTIP[level]}
                                  onClick={() => onToggleCell(t.id, st)}>
                            {CELL_LABEL[level]}
                          </button>
                        </td>
                      );
                    })}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
}
