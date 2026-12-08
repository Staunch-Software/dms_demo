import * as React from 'react';
import * as ReactDOM from 'react-dom';
import { Icon } from '@fluentui/react/lib/Icon';
import type VesselEmail from '../VesselEmail';
import { DmsPageHeader, DmsEmptyState, DmsLoadingState, DMS_FONT_DISPLAY } from '../dmsDesignSystem';
import { CustomDropdown, CustomDropdownOption } from '../CustomDropdown';
import { VESSEL_TYPES } from '../constants';

// Monthly Reports: recurring per-vessel report types, applicability, upload + auto-matching, and a
// per-vessel x per-type status matrix with "needs attention" (missing / due soon) surfaced.
// Backend: app/monthly_reports_api.py. Styles: styles/pages/_monthly-reports.scss

type Tab = 'dashboard' | 'submissions' | 'settings';
type CellStatus = 'received' | 'pending_review' | 'due_soon' | 'missing' | 'not_yet_due';
type Scope = 'all_ships' | 'ship_type' | 'vessel';
type MatrixLevel = 'mandatory' | 'optional' | 'none';
type SubmissionFilter = 'all' | 'pending' | 'needs_review' | 'approved' | 'rejected';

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
  filename: string | null; sharepoint_item_id: string | null; sharepoint_file_url: string | null;
  match_method: string; match_confidence: 'high' | 'low' | 'manual';
  approval_status: 'pending' | 'approved' | 'rejected'; approved_by: string | null;
  approved_at?: string | null;
  rejection_reason: string | null; upload_batch_id: string | null; uploaded_by: string | null;
  status: string; needs_review: boolean; created_at: string | null;
  upload_error?: string | null;
}

type DocxBlock =
  | { type: 'heading' | 'paragraph'; text: string }
  | { type: 'table'; rows: string[][] };

type PreviewPayload =
  | { kind: 'pdf'; filename: string }
  | { kind: 'image'; filename: string }
  | { kind: 'sheets'; filename: string; sheets: Array<{ name: string; rows: string[][] }> }
  | { kind: 'docx'; filename: string; blocks: DocxBlock[] }
  | { kind: 'text'; filename: string; text: string }
  | { kind: 'binary'; filename: string };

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

function StatusBadge({ status, onClick }: { status: CellStatus; onClick?: () => void }): React.ReactElement {
  if (onClick) {
    const actionLabel = status === 'pending_review'
      ? `${STATUS_LABEL[status]} — click to view & review report`
      : `${STATUS_LABEL[status]} — click to view report`;
    return (
      <button type="button" className={`mr-badge mr-badge--${status} mr-badge--clickable`}
              title={actionLabel} aria-label={actionLabel} onClick={onClick}>
        <Icon iconName={STATUS_ICON[status]} />
      </button>
    );
  }
  return (
    <span className={`mr-badge mr-badge--${status}`} title={STATUS_LABEL[status]}>
      <Icon iconName={STATUS_ICON[status]} />
    </span>
  );
}

const APPROVAL_LABEL: Record<Submission['approval_status'], string> = {
  pending: 'Pending review',
  approved: 'Approved',
  rejected: 'Rejected',
};

// Same overlay/card shape as the other modals in this app (e.g. CreateCertificateTypeModal) -
// a two-step "+ Add" button then a focused dialog, instead of an always-open inline form row.
function ModalShell({ title, onClose, width = 480, children }: {
  title: string; onClose: () => void; width?: number; children: React.ReactNode;
}): React.ReactElement {
  return ReactDOM.createPortal(
    // Portaled straight to document.body, outside the app's own container, so it doesn't inherit
    // the app's font the way everything else on the page does - every other modal here
    // (e.g. CreateCertificateTypeModal) sets this explicitly for exactly that reason.
    <div className="mr-modal-overlay" style={{ fontFamily: DMS_FONT_DISPLAY }} onClick={onClose}>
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
  const [selectedSubmissionId, setSelectedSubmissionId] = React.useState<number | null>(null);
  const [submissionFilter, setSubmissionFilter] = React.useState<SubmissionFilter>('all');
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
        <button type="button" className="sa-btn sa-btn--ghost" title="Refresh" aria-label="Refresh"
                onClick={() => { void loadReferenceData(); setRefreshSignal(s => s + 1); }}>
          <Icon iconName="Refresh" />
        </button>
      </DmsPageHeader>

      <div className="mr-tabs">
        <div className="mr-tabs__buttons">
          <button type="button" className={`mr-tab ${tab === 'dashboard' ? 'mr-tab--active' : ''}`} onClick={() => setTab('dashboard')}>
            <Icon iconName="ViewAll" /> Dashboard
          </button>
          <button type="button" className={`mr-tab ${tab === 'submissions' ? 'mr-tab--active' : ''}`} onClick={() => setTab('submissions')}>
            <Icon iconName="PageList" /> Submissions &amp; Review
          </button>
          {isAdmin && (
            <button type="button" className={`mr-tab ${tab === 'settings' ? 'mr-tab--active' : ''}`} onClick={() => setTab('settings')}>
              <Icon iconName="Album" /> Report Master
            </button>
          )}
        </div>
        {(tab === 'dashboard' || tab === 'submissions') && (
          <div className="mr-period">
            <button type="button" className="sa-btn sa-btn--ghost" aria-label="Previous month" onClick={() => goPeriod(-1)}><Icon iconName="ChevronLeft" /></button>
            <span className="mr-period__label">{monthLabel(period.year, period.month)}</span>
            <button type="button" className="sa-btn sa-btn--ghost" aria-label="Next month" onClick={() => goPeriod(1)}><Icon iconName="ChevronRight" /></button>
          </div>
        )}
      </div>

      {tab === 'dashboard' && (
        <DashboardTab host={host} period={period} refreshSignal={refreshSignal}
          onOpenSubmission={id => setSelectedSubmissionId(id)}
          onOpenSubmissions={filter => { setSubmissionFilter(filter); setTab('submissions'); }} />
      )}
      {tab === 'submissions' && (
        <SubmissionsTab host={host} period={period} refreshSignal={refreshSignal} isAdmin={isAdmin}
          filter={submissionFilter} onFilterChange={setSubmissionFilter}
          onOpenSubmission={id => setSelectedSubmissionId(id)}
          onChanged={() => setRefreshSignal(s => s + 1)} />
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
          onClose={() => setShowUpload(false)}
          onOpenSubmission={id => { setShowUpload(false); setSelectedSubmissionId(id); }}
          onUploaded={() => setRefreshSignal(s => s + 1)} />
      )}

      {selectedSubmissionId !== null && (
        <SubmissionViewerModal host={host} submissionId={selectedSubmissionId} isAdmin={isAdmin}
          vessels={vessels} types={types}
          onClose={() => setSelectedSubmissionId(null)}
          onChanged={() => setRefreshSignal(s => s + 1)} />
      )}
    </div>
  );
}

// ── Upload modal ─────────────────────────────────────────────────────────────

function UploadModal({ host, getFormDataHeaders, vesselOptions, onClose, onOpenSubmission, onUploaded }: {
  host: VesselEmail; getFormDataHeaders: () => Record<string, string>;
  vesselOptions: CustomDropdownOption[]; onClose: () => void;
  onOpenSubmission: (id: number) => void; onUploaded: () => void;
}): React.ReactElement {
  const [files, setFiles] = React.useState<File[]>([]);
  const [vesselHint, setVesselHint] = React.useState<number | null>(null);
  const [uploading, setUploading] = React.useState(false);
  const [uploadError, setUploadError] = React.useState('');
  const [results, setResults] = React.useState<Submission[]>([]);
  const fileInputRef = React.useRef<HTMLInputElement>(null);

  const onPickFiles = (e: React.ChangeEvent<HTMLInputElement>): void => {
    setFiles(e.target.files ? Array.from(e.target.files) : []);
  };

  const filesLabel = files.length === 0 ? 'No files chosen'
    : files.length === 1 ? files[0].name
    : `${files.length} files selected`;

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
          <div className="mr-filepicker">
            <button type="button" className="mr-filepicker__btn" onClick={() => fileInputRef.current?.click()}>
              <Icon iconName="Upload" /> Choose Files
            </button>
            <span className="mr-filepicker__text" title={files.map(f => f.name).join(', ') || undefined}>{filesLabel}</span>
            <input ref={fileInputRef} type="file" multiple onChange={onPickFiles}
                  accept=".pdf,.doc,.docx,.xls,.xlsx,.png,.jpg,.jpeg" className="mr-filepicker__input" tabIndex={-1} />
          </div>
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
              <button type="button" className="sa-btn sa-btn--ghost mr-btn-compact" onClick={() => onOpenSubmission(r.id)}
                      title="View & review uploaded report">
                <Icon iconName="View" /> View
              </button>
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

function DashboardTab({ host, period, refreshSignal, onOpenSubmission, onOpenSubmissions }: {
  host: VesselEmail; period: { year: number; month: number }; refreshSignal: number;
  onOpenSubmission: (submissionId: number) => void;
  onOpenSubmissions: (filter: SubmissionFilter) => void;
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
  const tiles: Array<{ icon: string; tone: string; value: number; label: string; filter?: SubmissionFilter }> = [
    { icon: 'Ferry', tone: 'accent', value: k.vessels, label: 'Vessels' },
    { icon: 'CompletedSolid', tone: 'ok', value: k.received, label: 'Received', filter: 'approved' },
    { icon: 'Clock', tone: 'accent', value: k.pending_review, label: 'Pending review', filter: 'pending' },
    { icon: 'Warning', tone: 'warn', value: k.due_soon, label: 'Due soon' },
    { icon: 'StatusErrorFull', tone: k.missing ? 'bad' : 'ok', value: k.missing, label: 'Missing' },
  ];

  return (
    <div className="mr-dash">
      <div className="fd-tiles">
        {tiles.map(t => (
          <div key={t.label}
               className={`fd-tile fd-tile--${t.tone}${t.filter ? ' mr-tile--clickable' : ''}`}
               role={t.filter ? 'button' : undefined}
               tabIndex={t.filter ? 0 : undefined}
               title={t.filter ? `View ${t.label.toLowerCase()} reports` : undefined}
               onClick={t.filter ? () => onOpenSubmissions(t.filter as SubmissionFilter) : undefined}
               onKeyDown={t.filter ? e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); onOpenSubmissions(t.filter as SubmissionFilter); } } : undefined}>
            <span className="fd-tile__icon"><Icon iconName={t.icon} /></span>
            <span className="fd-tile__text"><b>{t.value}</b><small>{t.label}</small></span>
          </div>
        ))}
      </div>

      <section className="fd-card">
        <header className="fd-card__head">
          <Icon iconName="GridViewMedium" className="fd-ic" />
          <span className="fd-card__title">Status matrix</span>
          <span className="fd-card__note">{data.period_label} · click a submitted icon to open &amp; review</span>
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
                        return (
                          <td key={id} className="mr-matrix__cell">
                            {cell ? (
                              <StatusBadge status={cell.status}
                                onClick={cell.submission_id ? () => onOpenSubmission(cell.submission_id as number) : undefined} />
                            ) : <span className="mr-muted">-</span>}
                          </td>
                        );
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
    </div>
  );
}

// ── Submissions & Review tab ────────────────────────────────────────────────

function SubmissionsTab({ host, period, refreshSignal, isAdmin, filter, onFilterChange, onOpenSubmission, onChanged }: {
  host: VesselEmail; period: { year: number; month: number }; refreshSignal: number; isAdmin: boolean;
  filter: SubmissionFilter; onFilterChange: (f: SubmissionFilter) => void;
  onOpenSubmission: (submissionId: number) => void; onChanged: () => void;
}): React.ReactElement {
  const [items, setItems] = React.useState<Submission[]>([]);
  const [loading, setLoading] = React.useState(true);
  const [error, setError] = React.useState('');
  const [busyId, setBusyId] = React.useState<number | null>(null);

  const load = React.useCallback(async () => {
    setLoading(true); setError('');
    try {
      const qs = `period_year=${period.year}&period_month=${period.month}`;
      const res = await fetch(`${host._base()}/api/monthly-reports/submissions?${qs}`, { headers: host._headers(), cache: 'no-store' });
      if (!res.ok) throw new Error((await readError(res)).message);
      setItems(((await res.json()).items || []) as Submission[]);
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setLoading(false);
    }
  }, [host, period, refreshSignal]);
  React.useEffect(() => { void load(); }, [load]);

  const quickApprove = async (id: number): Promise<void> => {
    setBusyId(id); setError('');
    try {
      const res = await fetch(`${host._base()}/api/monthly-reports/submissions/${id}/approve`, {
        method: 'POST', headers: host._headers(),
      });
      if (!res.ok) throw new Error((await readError(res)).message);
      onChanged();
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setBusyId(null);
    }
  };

  const counts = {
    all: items.length,
    pending: items.filter(i => i.approval_status === 'pending').length,
    needs_review: items.filter(i => i.needs_review).length,
    approved: items.filter(i => i.approval_status === 'approved').length,
    rejected: items.filter(i => i.approval_status === 'rejected').length,
  };

  const visible = items.filter(i => {
    if (filter === 'pending') return i.approval_status === 'pending';
    if (filter === 'needs_review') return i.needs_review;
    if (filter === 'approved') return i.approval_status === 'approved';
    if (filter === 'rejected') return i.approval_status === 'rejected';
    return true;
  });

  const filters: Array<{ key: SubmissionFilter; label: string; count: number }> = [
    { key: 'all', label: 'All', count: counts.all },
    { key: 'pending', label: 'Pending review', count: counts.pending },
    { key: 'needs_review', label: 'Needs match fix', count: counts.needs_review },
    { key: 'approved', label: 'Approved', count: counts.approved },
    { key: 'rejected', label: 'Rejected', count: counts.rejected },
  ];

  return (
    <div className="mr-dash">
      <div className="mr-sub-filters">
        {filters.map(f => (
          <button key={f.key} type="button"
                  className={`mr-filter-chip ${filter === f.key ? 'mr-filter-chip--active' : ''}`}
                  onClick={() => onFilterChange(f.key)}>
            <span>{f.label}</span>
            <span className="mr-filter-chip__count">{f.count}</span>
          </button>
        ))}
      </div>

      {error && <div className="mr-error"><Icon iconName="ErrorBadge" /> {error}</div>}

      <div className="fd-card mr-matrix-card">
        {loading && items.length === 0 ? (
          <DmsLoadingState label="Loading uploaded reports…" />
        ) : visible.length === 0 ? (
          <div className="fd-empty">
            <Icon iconName="PageList" className="fd-ic" /> No uploaded reports match this filter for {monthLabel(period.year, period.month)}.
          </div>
        ) : (
          <div className="mr-matrix-wrap">
            <table className="mr-sub-table">
              <thead>
                <tr>
                  <th>File</th>
                  <th>Vessel</th>
                  <th>Report Type</th>
                  <th>Match</th>
                  <th>Status</th>
                  <th>Uploaded</th>
                  <th className="mr-sub-table__actions-col">Actions</th>
                </tr>
              </thead>
              <tbody>
                {visible.map(s => (
                  <tr key={s.id}>
                    <td>
                      <button type="button" className="mr-link-btn" onClick={() => onOpenSubmission(s.id)} title="Open report preview">
                        <Icon iconName="Document" /> {s.filename || `Submission #${s.id}`}
                      </button>
                    </td>
                    <td>{s.vessel_name || <span className="mr-warn-text">Unresolved</span>}</td>
                    <td>{s.report_type_name || <span className="mr-warn-text">Unresolved</span>}</td>
                    <td>
                      <span className={`mr-pill mr-pill--${s.match_confidence}`}>{s.match_confidence}</span>
                    </td>
                    <td>
                      <span className={`mr-approval mr-approval--${s.approval_status}`}>
                        {APPROVAL_LABEL[s.approval_status]}
                      </span>
                    </td>
                    <td className="mr-muted">{s.created_at ? new Date(s.created_at).toLocaleDateString() : '-'}</td>
                    <td className="mr-sub-table__actions-col">
                      <div className="mr-sub-actions">
                        <button type="button" className="sa-btn sa-btn--secondary mr-btn-compact" onClick={() => onOpenSubmission(s.id)}>
                          <Icon iconName="View" /> View
                        </button>
                        {isAdmin && s.approval_status === 'pending' && s.vessel_id && s.report_type_id && (
                          <button type="button" className="sa-btn sa-btn--primary mr-btn-compact"
                                  disabled={busyId === s.id} onClick={() => void quickApprove(s.id)}>
                            <Icon iconName="CheckMark" /> {busyId === s.id ? 'Saving…' : 'Approve'}
                          </button>
                        )}
                      </div>
                    </td>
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

// ── Report Viewer & Review Modal ────────────────────────────────────────────

function SubmissionViewerModal({ host, submissionId, isAdmin, vessels, types, onClose, onChanged }: {
  host: VesselEmail; submissionId: number; isAdmin: boolean;
  vessels: VesselOption[]; types: ReportType[];
  onClose: () => void; onChanged: () => void;
}): React.ReactElement {
  const [sub, setSub] = React.useState<Submission | null>(null);
  const [preview, setPreview] = React.useState<PreviewPayload | null>(null);
  const [blobUrl, setBlobUrl] = React.useState<string | null>(null);
  const [activeSheet, setActiveSheet] = React.useState(0);
  const [loading, setLoading] = React.useState(true);
  const [previewError, setPreviewError] = React.useState('');
  const [actionError, setActionError] = React.useState('');
  const [busy, setBusy] = React.useState(false);

  const [rejectOpen, setRejectOpen] = React.useState(false);
  const [rejectReason, setRejectReason] = React.useState('');

  const [editingMatch, setEditingMatch] = React.useState(false);
  const [editVesselId, setEditVesselId] = React.useState<number | undefined>(undefined);
  const [editTypeId, setEditTypeId] = React.useState<number | undefined>(undefined);
  const [editYear, setEditYear] = React.useState<number>(new Date().getFullYear());
  const [editMonth, setEditMonth] = React.useState<number>(new Date().getMonth() + 1);

  const loadAll = React.useCallback(async () => {
    setLoading(true); setPreviewError(''); setActionError('');
    try {
      const res = await fetch(`${host._base()}/api/monthly-reports/submissions/${submissionId}`, {
        headers: host._headers(), cache: 'no-store',
      });
      if (!res.ok) throw new Error((await readError(res)).message);
      const data = (await res.json()) as Submission;
      setSub(data);
      setEditVesselId(data.vessel_id ?? undefined);
      setEditTypeId(data.report_type_id ?? undefined);
      setEditYear(data.period_year);
      setEditMonth(data.period_month);
      setEditingMatch(data.needs_review);

      if (!data.sharepoint_item_id) {
        setPreview(null);
        setPreviewError('This submission has no stored SharePoint file attached yet.');
        return;
      }

      const prevRes = await fetch(`${host._base()}/api/monthly-reports/submissions/${submissionId}/preview`, {
        headers: host._headers(), cache: 'no-store',
      });
      if (!prevRes.ok) {
        setPreview(null);
        setPreviewError((await readError(prevRes)).message);
        return;
      }
      const prev = (await prevRes.json()) as PreviewPayload;
      setPreview(prev);
      setActiveSheet(0);

      if (prev.kind === 'pdf' || prev.kind === 'image') {
        const fileRes = await fetch(`${host._base()}/api/monthly-reports/submissions/${submissionId}/file`, {
          headers: host._headers(), cache: 'no-store',
        });
        if (!fileRes.ok) {
          setPreviewError((await readError(fileRes)).message);
          return;
        }
        const blob = await fileRes.blob();
        const url = URL.createObjectURL(blob);
        setBlobUrl(prevUrl => {
          if (prevUrl) URL.revokeObjectURL(prevUrl);
          return url;
        });
      }
    } catch (e) {
      setPreviewError((e as Error).message);
    } finally {
      setLoading(false);
    }
  }, [host, submissionId]);

  React.useEffect(() => {
    void loadAll();
  }, [loadAll]);

  React.useEffect(() => {
    return () => {
      if (blobUrl) URL.revokeObjectURL(blobUrl);
    };
  }, [blobUrl]);

  const downloadFile = async (): Promise<void> => {
    if (!sub) return;
    setActionError('');
    try {
      let url = blobUrl;
      let shouldRevoke = false;
      if (!url) {
        const res = await fetch(`${host._base()}/api/monthly-reports/submissions/${sub.id}/file`, {
          headers: host._headers(),
        });
        if (!res.ok) throw new Error((await readError(res)).message);
        const blob = await res.blob();
        url = URL.createObjectURL(blob);
        shouldRevoke = true;
      }
      const a = document.createElement('a');
      a.href = url;
      a.download = sub.filename || `monthly-report-${sub.id}`;
      document.body.appendChild(a);
      a.click();
      a.remove();
      if (shouldRevoke) URL.revokeObjectURL(url);
    } catch (e) {
      setActionError((e as Error).message);
    }
  };

  const saveMatchFix = async (): Promise<void> => {
    if (!sub) return;
    setBusy(true); setActionError('');
    try {
      const res = await fetch(`${host._base()}/api/monthly-reports/submissions/${sub.id}`, {
        method: 'PATCH',
        headers: host._headers(),
        body: JSON.stringify({
          vessel_id: editVesselId ?? null,
          report_type_id: editTypeId ?? null,
          period_year: editYear,
          period_month: editMonth,
        }),
      });
      if (!res.ok) throw new Error((await readError(res)).message);
      const updated = (await res.json()) as Submission;
      setSub(updated);
      setEditingMatch(false);
      onChanged();
    } catch (e) {
      setActionError((e as Error).message);
    } finally {
      setBusy(false);
    }
  };

  const approve = async (): Promise<void> => {
    if (!sub) return;
    setBusy(true); setActionError('');
    try {
      const res = await fetch(`${host._base()}/api/monthly-reports/submissions/${sub.id}/approve`, {
        method: 'POST', headers: host._headers(),
      });
      if (!res.ok) throw new Error((await readError(res)).message);
      const updated = (await res.json()) as Submission;
      setSub(updated);
      setRejectOpen(false);
      onChanged();
    } catch (e) {
      setActionError((e as Error).message);
    } finally {
      setBusy(false);
    }
  };

  const reject = async (): Promise<void> => {
    if (!sub) return;
    setBusy(true); setActionError('');
    try {
      const res = await fetch(`${host._base()}/api/monthly-reports/submissions/${sub.id}/reject`, {
        method: 'POST',
        headers: host._headers(),
        body: JSON.stringify({ reason: rejectReason.trim() || null }),
      });
      if (!res.ok) throw new Error((await readError(res)).message);
      const updated = (await res.json()) as Submission;
      setSub(updated);
      setRejectOpen(false);
      onChanged();
    } catch (e) {
      setActionError((e as Error).message);
    } finally {
      setBusy(false);
    }
  };

  const vesselOptions: CustomDropdownOption[] = vessels.map(v => ({ key: v.vessel_id, text: v.name }));
  const typeOptions: CustomDropdownOption[] = types.map(t => ({ key: t.id, text: t.name }));

  return (
    <ModalShell title={sub ? (sub.filename || `Monthly Report #${sub.id}`) : 'Loading report…'} onClose={onClose} width={960}>
      {loading && !sub ? (
        <DmsLoadingState label="Loading report…" />
      ) : sub ? (
        <div className="mr-viewer">
          <div className="mr-viewer__meta">
            <div className="mr-viewer__meta-item">
              <small>Vessel</small>
              <strong>{sub.vessel_name || 'Unresolved vessel'}</strong>
            </div>
            <div className="mr-viewer__meta-item">
              <small>Report Type</small>
              <strong>{sub.report_type_name || 'Unresolved type'}</strong>
            </div>
            <div className="mr-viewer__meta-item">
              <small>Period</small>
              <strong>{sub.period_label || `${sub.period_year}-${sub.period_month}`}</strong>
            </div>
            <div className="mr-viewer__meta-item">
              <small>Match</small>
              <span>
                <span className={`mr-pill mr-pill--${sub.match_confidence}`}>{sub.match_confidence}</span>
                <span className="mr-muted"> · {sub.match_method}</span>
              </span>
            </div>
            <div className="mr-viewer__meta-item">
              <small>Review Status</small>
              <span className={`mr-approval mr-approval--${sub.approval_status}`}>
                {APPROVAL_LABEL[sub.approval_status]}
              </span>
            </div>
            <button type="button" className="sa-btn sa-btn--ghost mr-btn-compact" onClick={() => setEditingMatch(v => !v)}>
              <Icon iconName="Edit" /> {editingMatch ? 'Hide match edit' : 'Edit match'}
            </button>
          </div>

          {sub.rejection_reason && (
            <div className="mr-error">
              <Icon iconName="ErrorBadge" /> Rejection reason: {sub.rejection_reason}
            </div>
          )}

          {editingMatch && (
            <div className="mr-viewer__edit-match">
              <div className="mr-field">
                <label className="mr-field__label">Vessel</label>
                <CustomDropdown placeholder="Select vessel" options={vesselOptions} selectedKey={editVesselId}
                  onChange={k => setEditVesselId(Number(k))} width="100%" />
              </div>
              <div className="mr-field">
                <label className="mr-field__label">Report Type</label>
                <CustomDropdown placeholder="Select report type" options={typeOptions} selectedKey={editTypeId}
                  onChange={k => setEditTypeId(Number(k))} width="100%" />
              </div>
              <div className="mr-field mr-field--narrow">
                <label className="mr-field__label">Year</label>
                <input type="number" className="mr-input" value={editYear} min={2000} max={2099}
                  onChange={e => setEditYear(Number(e.target.value))} />
              </div>
              <div className="mr-field mr-field--narrow">
                <label className="mr-field__label">Month</label>
                <input type="number" className="mr-input" value={editMonth} min={1} max={12}
                  onChange={e => setEditMonth(Number(e.target.value))} />
              </div>
              <button type="button" className="sa-btn sa-btn--primary mr-btn-compact" disabled={busy} onClick={() => void saveMatchFix()}>
                <Icon iconName="Save" /> Save Match
              </button>
            </div>
          )}

          {actionError && <div className="mr-error"><Icon iconName="ErrorBadge" /> {actionError}</div>}

          <div className="mr-viewer__preview">
            {loading ? (
              <DmsLoadingState label="Rendering report preview…" />
            ) : previewError ? (
              <div className="mr-viewer__fallback">
                <Icon iconName="Info" />
                <div>
                  <strong>Preview unavailable</strong>
                  <p>{previewError}</p>
                </div>
              </div>
            ) : preview?.kind === 'pdf' && blobUrl ? (
              <iframe src={`${blobUrl}#toolbar=1&navpanes=0`} title={sub.filename || 'Report PDF'} className="mr-viewer__iframe" />
            ) : preview?.kind === 'image' && blobUrl ? (
              <div className="mr-viewer__img-wrap">
                <img src={blobUrl} alt={sub.filename || 'Report image'} />
              </div>
            ) : preview?.kind === 'sheets' ? (
              <div className="mr-viewer__sheets">
                {preview.sheets.length > 1 && (
                  <div className="mr-viewer__sheet-tabs">
                    {preview.sheets.map((sh, idx) => (
                      <button key={sh.name} type="button"
                              className={`mr-filter-chip ${activeSheet === idx ? 'mr-filter-chip--active' : ''}`}
                              onClick={() => setActiveSheet(idx)}>
                        {sh.name}
                      </button>
                    ))}
                  </div>
                )}
                {preview.sheets[activeSheet] && (
                  <div className="mr-viewer__sheet-scroll">
                    <table className="mr-viewer__table">
                      <tbody>
                        {preview.sheets[activeSheet].rows.map((row, rIdx) => (
                          <tr key={rIdx} className={rIdx === 0 ? 'mr-viewer__table-banner' : undefined}>
                            {row.map((cell, cIdx) => <td key={cIdx}>{cell}</td>)}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            ) : preview?.kind === 'docx' ? (
              <div className="mr-viewer__docx">
                {preview.blocks.map((b, idx) => b.type === 'table' ? (
                  <div key={idx} className="mr-viewer__sheet-scroll">
                    <table className="mr-viewer__table">
                      <tbody>
                        {b.rows.map((row, rIdx) => (
                          <tr key={rIdx}>
                            {row.map((cell, cIdx) => <td key={cIdx}>{cell}</td>)}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                ) : b.type === 'heading' ? (
                  <h4 key={idx} className="mr-viewer__docx-h">{b.text}</h4>
                ) : (
                  <p key={idx} className="mr-viewer__docx-p">{b.text}</p>
                ))}
              </div>
            ) : preview?.kind === 'text' ? (
              <pre className="mr-viewer__pre">{preview.text}</pre>
            ) : (
              <div className="mr-viewer__fallback">
                <Icon iconName="Document" />
                <div>
                  <strong>{sub.filename || 'Uploaded Report'}</strong>
                  <p>Inline preview is not available for this file type. Use Download or Open in SharePoint below.</p>
                </div>
              </div>
            )}
          </div>

          {rejectOpen && isAdmin && (
            <div className="mr-viewer__reject-box">
              <input type="text" className="mr-input mr-input--block" placeholder="Reason for rejection (optional)"
                value={rejectReason} onChange={e => setRejectReason(e.target.value)} />
              <button type="button" className="sa-btn sa-btn--danger mr-btn-compact" disabled={busy} onClick={() => void reject()}>
                Confirm Reject
              </button>
              <button type="button" className="sa-btn sa-btn--ghost mr-btn-compact" onClick={() => setRejectOpen(false)}>
                Cancel
              </button>
            </div>
          )}

          <div className="mr-viewer__footer">
            <div className="mr-viewer__footer-left">
              {sub.sharepoint_item_id && (
                <button type="button" className="sa-btn sa-btn--secondary" onClick={() => void downloadFile()}>
                  <Icon iconName="Download" /> Download
                </button>
              )}
              {sub.sharepoint_file_url && (
                <a href={sub.sharepoint_file_url} target="_blank" rel="noopener noreferrer" className="sa-btn sa-btn--ghost">
                  <Icon iconName="OpenInNewWindow" /> Open in SharePoint
                </a>
              )}
            </div>
            <div className="mr-viewer__footer-right">
              {isAdmin && (
                <>
                  {sub.approval_status !== 'rejected' && (
                    <button type="button" className="sa-btn sa-btn--ghost" disabled={busy} onClick={() => setRejectOpen(v => !v)}>
                      <Icon iconName="Cancel" /> Reject
                    </button>
                  )}
                  {sub.approval_status !== 'approved' && (
                    <button type="button" className="sa-btn sa-btn--primary"
                            disabled={busy || !sub.vessel_id || !sub.report_type_id}
                            title={!sub.vessel_id || !sub.report_type_id ? 'Resolve vessel and report type first' : 'Mark report as Received'}
                            onClick={() => void approve()}>
                      <Icon iconName="CompletedSolid" /> {busy ? 'Saving…' : 'Approve'}
                    </button>
                  )}
                </>
              )}
              <button type="button" className="sa-btn sa-btn--ghost" onClick={onClose}>Close</button>
            </div>
          </div>
        </div>
      ) : (
        <div className="mr-error"><Icon iconName="ErrorBadge" /> {previewError || 'Submission not found.'}</div>
      )}
    </ModalShell>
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
                {types.map(t => {
                  const subText = `Due by day ${t.due_day} • ${t.keywords || 'no keywords'}`;
                  return (
                  <tr key={t.id}>
                    <td className="mr-master-matrix__name-col">
                      <div className="mr-master-matrix__row">
                        <div className="mr-master-matrix__name">
                          <div className="mr-master-matrix__title" title={t.name}>{t.name}</div>
                          <div className="mr-master-matrix__sub" title={subText}>{subText}</div>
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
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
}
