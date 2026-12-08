import * as React from 'react';
import * as ReactDOM from 'react-dom';
import { Icon } from '@fluentui/react/lib/Icon';
import type VesselEmail from '../VesselEmail';
import { clay } from '../clayTheme';
import { DmsSelect } from '../DmsSelect';
import {
  dmsBtn, dmsControlStyle, DMS_FONT_DISPLAY,
} from '../dmsDesignSystem';
import { isMobileWidth } from '../responsive';

export interface RequiredDocumentsModalProps {
  host: VesselEmail;
  isOpen: boolean;
  onClose: () => void;
}

interface RuleRow {
  id?: number;
  required_document_master_id: number;
  scope: 'all_ships' | 'ship_type' | 'vessel';
  ship_type?: string | null;
  vessel_id?: number | null;
  is_required: boolean;
  remove?: boolean;
}

interface DocRow {
  id: number;
  name: string;
  category?: string | null;
  keywords?: string | null;
  is_active: boolean;
}

type ScopeMode = 'all_ships' | 'ship_type' | 'vessel';

const ctrl = (): React.CSSProperties => ({ ...dmsControlStyle(), height: 36, fontSize: 13.5, padding: '0 10px', width: '100%', boxSizing: 'border-box' });
const FIELD_LABEL: React.CSSProperties = { fontSize: 12.5, fontWeight: 700, color: 'var(--vdms-text-muted)' };

function scopeSummary(rules: RuleRow[]): string {
  if (rules.some(r => r.scope === 'all_ships')) return 'All ships';
  const types = rules.filter(r => r.scope === 'ship_type').map(r => r.ship_type).filter(Boolean);
  const vessels = rules.filter(r => r.scope === 'vessel');
  const parts: string[] = [];
  if (types.length) parts.push(types.length === 1 ? types[0] as string : `${types.length} ship types`);
  if (vessels.length) parts.push(vessels.length === 1 ? '1 vessel' : `${vessels.length} vessels`);
  return parts.length ? parts.join(' + ') : 'Not applicable to any ship yet';
}

/** Inline editor for one document's scope (All ships / Ship Type(s) / Vessel(s)), shared by the
 * "add new document" row and each existing document's "Manage ships" row. */
function ScopeEditor({
  shipTypes, vessels, initialRules, onSave, onCancel, saving,
}: {
  shipTypes: string[];
  vessels: Array<{ id: number; name: string }>;
  initialRules: RuleRow[];
  onSave: (rules: RuleRow[]) => void;
  onCancel: () => void;
  saving: boolean;
}): React.ReactElement {
  const initialMode: ScopeMode = initialRules.some(r => r.scope === 'all_ships')
    ? 'all_ships'
    : initialRules.some(r => r.scope === 'vessel') ? 'vessel'
      : initialRules.some(r => r.scope === 'ship_type') ? 'ship_type' : 'all_ships';
  const [mode, setMode] = React.useState<ScopeMode>(initialMode);
  const [pickedTypes, setPickedTypes] = React.useState<Record<string, boolean>>(() => {
    const m: Record<string, boolean> = {};
    initialRules.filter(r => r.scope === 'ship_type' && r.ship_type).forEach(r => { m[r.ship_type as string] = true; });
    return m;
  });
  const [pickedVessels, setPickedVessels] = React.useState<Record<number, boolean>>(() => {
    const m: Record<number, boolean> = {};
    initialRules.filter(r => r.scope === 'vessel' && r.vessel_id != null).forEach(r => { m[r.vessel_id as number] = true; });
    return m;
  });

  const build = (): RuleRow[] => {
    const masterId = initialRules[0].required_document_master_id;
    const out: RuleRow[] = [];
    const hadAllShips = initialRules.some(r => r.scope === 'all_ships');
    const hadTypes = new Set(initialRules.filter(r => r.scope === 'ship_type').map(r => r.ship_type));
    const hadVessels = new Set(initialRules.filter(r => r.scope === 'vessel').map(r => r.vessel_id));

    if (mode === 'all_ships') {
      out.push({ required_document_master_id: masterId, scope: 'all_ships', is_required: true });
    } else if (hadAllShips) {
      out.push({ required_document_master_id: masterId, scope: 'all_ships', is_required: true, remove: true });
    }
    if (mode === 'ship_type') {
      shipTypes.forEach(t => {
        if (pickedTypes[t]) out.push({ required_document_master_id: masterId, scope: 'ship_type', ship_type: t, is_required: true });
      });
    }
    hadTypes.forEach(t => {
      if (!t) return;
      if (mode !== 'ship_type' || !pickedTypes[t]) {
        out.push({ required_document_master_id: masterId, scope: 'ship_type', ship_type: t, is_required: true, remove: true });
      }
    });
    if (mode === 'vessel') {
      vessels.forEach(v => {
        if (pickedVessels[v.id]) out.push({ required_document_master_id: masterId, scope: 'vessel', vessel_id: v.id, is_required: true });
      });
    }
    hadVessels.forEach(id => {
      if (id == null) return;
      if (mode !== 'vessel' || !pickedVessels[id]) {
        out.push({ required_document_master_id: masterId, scope: 'vessel', vessel_id: id, is_required: true, remove: true });
      }
    });
    return out;
  };

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 8, padding: 10, borderRadius: 8, background: 'var(--vdms-surface-alt)', border: '1px solid var(--vdms-line)' }}>
      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, 1fr)', gap: 6 }}>
        {([
          { key: 'all_ships', label: 'All ships' },
          { key: 'ship_type', label: 'Ship type(s)' },
          { key: 'vessel', label: 'Specific vessel(s)' },
        ] as Array<{ key: ScopeMode; label: string }>).map(opt => (
          <button key={opt.key} type="button" onClick={() => setMode(opt.key)}
            style={{
              padding: '6px 4px', borderRadius: 6, fontSize: 12.5, fontWeight: 700, cursor: 'pointer', textAlign: 'center',
              border: mode === opt.key ? `2px solid ${clay.accent}` : '1px solid var(--vdms-line)',
              background: mode === opt.key ? clay.accentSoft : 'var(--vdms-surface)',
              color: mode === opt.key ? clay.accent : 'var(--vdms-text)',
            }}>
            {opt.label}
          </button>
        ))}
      </div>
      {mode === 'ship_type' && (
        <div style={{ display: 'flex', flexWrap: 'wrap', gap: 6 }}>
          {shipTypes.length === 0 && <span style={{ fontSize: 12.5, color: 'var(--vdms-text-muted)' }}>No ship types configured.</span>}
          {shipTypes.map(t => (
            <label key={t} style={{ display: 'flex', alignItems: 'center', gap: 5, fontSize: 12.5, padding: '4px 8px', borderRadius: 14, border: '1px solid var(--vdms-line)', cursor: 'pointer' }}>
              <input type="checkbox" checked={!!pickedTypes[t]} onChange={e => setPickedTypes(prev => ({ ...prev, [t]: e.target.checked }))} />
              {t}
            </label>
          ))}
        </div>
      )}
      {mode === 'vessel' && (
        <div style={{ display: 'flex', flexWrap: 'wrap', gap: 6, maxHeight: 140, overflowY: 'auto' }}>
          {vessels.length === 0 && <span style={{ fontSize: 12.5, color: 'var(--vdms-text-muted)' }}>No vessels found.</span>}
          {vessels.map(v => (
            <label key={v.id} style={{ display: 'flex', alignItems: 'center', gap: 5, fontSize: 12.5, padding: '4px 8px', borderRadius: 14, border: '1px solid var(--vdms-line)', cursor: 'pointer' }}>
              <input type="checkbox" checked={!!pickedVessels[v.id]} onChange={e => setPickedVessels(prev => ({ ...prev, [v.id]: e.target.checked }))} />
              {v.name}
            </label>
          ))}
        </div>
      )}
      <div style={{ display: 'flex', justifyContent: 'flex-end', gap: 8 }}>
        <button type="button" onClick={onCancel} disabled={saving} style={{ ...dmsBtn('secondary'), height: 32, padding: '0 14px', fontSize: 12.5 }}>Cancel</button>
        <button type="button" onClick={() => onSave(build())} disabled={saving} style={{ ...dmsBtn('primary', !saving), height: 32, padding: '0 16px', fontSize: 12.5 }}>
          {saving ? 'Saving...' : 'Save'}
        </button>
      </div>
    </div>
  );
}

export function RequiredDocumentsModal({ host, isOpen, onClose }: RequiredDocumentsModalProps): React.ReactElement | null {
  const [loading, setLoading] = React.useState<boolean>(true);
  const [error, setError] = React.useState<string>('');
  const [docs, setDocs] = React.useState<DocRow[]>([]);
  const [rules, setRules] = React.useState<RuleRow[]>([]);
  const [categories, setCategories] = React.useState<string[]>([]);
  const [shipTypes, setShipTypes] = React.useState<string[]>([]);
  const [editingId, setEditingId] = React.useState<number | 'new' | null>(null);
  const [saving, setSaving] = React.useState<boolean>(false);

  // New-document form fields
  const [newName, setNewName] = React.useState<string>('');
  const [newCategory, setNewCategory] = React.useState<string>('');
  const [newKeywords, setNewKeywords] = React.useState<string>('');

  const vessels: Array<{ id: number; name: string }> = (host.state.vessels || []).map((v: any) => ({ id: Number(v.id), name: v.name }));

  const load = React.useCallback(async () => {
    setLoading(true);
    setError('');
    try {
      const [docsRes, rulesRes, tagRes, optionsRes] = await Promise.all([
        fetch(`${host._base()}/api/required-documents/types?include_inactive=true`, { headers: host._headers() }),
        fetch(`${host._base()}/api/required-documents/applicability`, { headers: host._headers() }),
        fetch(`${host._base()}/api/tag-config/active`, { headers: host._headers() }),
        fetch(`${host._base()}/api/ship-register/options`, { headers: host._headers() }),
      ]);
      if (!docsRes.ok) throw new Error('Failed to load required documents');
      const docsJson = await docsRes.json();
      const rulesJson = rulesRes.ok ? await rulesRes.json() : { items: [] };
      const tagJson = tagRes.ok ? await tagRes.json() : { tree: [] };
      const optionsJson = optionsRes.ok ? await optionsRes.json() : { ship_types: [] };
      setDocs(docsJson.items || []);
      setRules(rulesJson.items || []);
      const cats = ((tagJson.tree || []) as Array<{ level: string; name: string }>)
        .filter(t => t.level === 'category')
        .map(t => t.name);
      setCategories(Array.from(new Set(cats)).sort());
      setShipTypes(optionsJson.ship_types || []);
    } catch (e: any) {
      setError(e?.message || 'Failed to load required documents');
    } finally {
      setLoading(false);
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [host]);

  React.useEffect(() => {
    if (isOpen) {
      load();
      setEditingId(null);
      setNewName(''); setNewCategory(''); setNewKeywords('');
    }
  }, [isOpen, load]);

  if (!isOpen) return null;
  const isMobile = isMobileWidth(host.state.windowWidth || (typeof window !== 'undefined' ? window.innerWidth : 1024));

  const rulesFor = (docId: number): RuleRow[] => rules.filter(r => r.required_document_master_id === docId);

  const saveScope = async (docId: number, rulesToSave: RuleRow[]): Promise<void> => {
    setSaving(true);
    setError('');
    try {
      const res = await fetch(`${host._base()}/api/required-documents/mapping`, {
        method: 'POST',
        headers: { ...host._headers(), 'Content-Type': 'application/json' },
        body: JSON.stringify({ rules: rulesToSave }),
      });
      if (!res.ok) {
        const data = await res.json().catch(() => ({}));
        throw new Error(data?.detail || 'Failed to save applicability');
      }
      setEditingId(null);
      await load();
    } catch (e: any) {
      setError(e?.message || 'Failed to save applicability');
    } finally {
      setSaving(false);
    }
  };

  const addDocument = async (): Promise<void> => {
    const name = newName.trim();
    if (!name) { setError('Please enter a document name.'); return; }
    setSaving(true);
    setError('');
    try {
      const res = await fetch(`${host._base()}/api/required-documents/types`, {
        method: 'POST',
        headers: { ...host._headers(), 'Content-Type': 'application/json' },
        body: JSON.stringify({ name, category: newCategory || null, keywords: newKeywords.trim() || null }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data?.detail || 'Failed to add document');
      setNewName(''); setNewCategory(''); setNewKeywords('');
      await load();
    } catch (e: any) {
      setError(e?.message || 'Failed to add document');
    } finally {
      setSaving(false);
    }
  };

  const toggleActive = async (doc: DocRow): Promise<void> => {
    setSaving(true);
    try {
      await fetch(`${host._base()}/api/required-documents/types/${doc.id}`, {
        method: 'PATCH',
        headers: { ...host._headers(), 'Content-Type': 'application/json' },
        body: JSON.stringify({ is_active: !doc.is_active }),
      });
      await load();
    } catch (e: any) {
      setError(e?.message || 'Failed to update document');
    } finally {
      setSaving(false);
    }
  };

  const content = (
    <div style={{ position: 'fixed', inset: 0, zIndex: 100020, background: 'rgba(10, 22, 38, 0.65)', display: 'flex', alignItems: 'center', justifyContent: 'center', padding: isMobile ? 12 : 20 }} onClick={onClose}>
      <div
        style={{
          width: '100%', maxWidth: isMobile ? '95vw' : 820, maxHeight: '92vh', display: 'flex', flexDirection: 'column',
          fontFamily: DMS_FONT_DISPLAY, background: 'var(--vdms-surface)', borderRadius: 14, border: '1px solid var(--vdms-line)',
          boxShadow: '0 20px 50px rgba(0, 0, 0, 0.35)', overflow: 'hidden',
        }}
        onClick={e => e.stopPropagation()}
      >
        <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', padding: isMobile ? '12px 18px' : '14px 24px', borderBottom: '1px solid var(--vdms-line)' }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: 12 }}>
            <span style={{ width: 36, height: 36, display: 'flex', alignItems: 'center', justifyContent: 'center', borderRadius: 10, background: clay.accentSoft, color: clay.accent }}>
              <Icon iconName="CheckList" style={{ fontSize: 18 }} />
            </span>
            <div>
              <h2 style={{ margin: 0, fontSize: isMobile ? 16 : 18, fontFamily: DMS_FONT_DISPLAY, letterSpacing: '-0.02em', color: 'var(--vdms-text)' }}>Required Documents</h2>
              <p style={{ margin: 0, fontSize: 12.5, color: 'var(--vdms-text-muted)' }}>Set which documents each vessel must have on file, and how uploads are matched.</p>
            </div>
          </div>
          <button type="button" onClick={onClose} aria-label="Close" style={{ border: 'none', background: 'transparent', cursor: 'pointer', borderRadius: 6, padding: 6 }}>
            <Icon iconName="Cancel" />
          </button>
        </div>

        <div style={{ overflowY: 'auto', padding: isMobile ? '12px 18px' : '16px 24px', display: 'flex', flexDirection: 'column', gap: 14 }}>
          {error && (
            <div style={{ display: 'flex', alignItems: 'center', gap: 8, padding: '8px 12px', borderRadius: 8, background: clay.pillDangerBg, color: clay.pillDangerText, fontSize: 13 }}>
              <Icon iconName="ErrorBadge" /><span>{error}</span>
            </div>
          )}

          {/* Add new document */}
          <div style={{ display: 'flex', flexDirection: 'column', gap: 8, padding: 12, borderRadius: 10, border: `1px dashed ${clay.accent}66`, background: clay.accentSoft }}>
            <label style={FIELD_LABEL}>Add a required document</label>
            <div style={{ display: 'grid', gridTemplateColumns: isMobile ? '1fr' : '1.4fr 1fr 1.2fr auto', gap: 8 }}>
              <input type="text" value={newName} onChange={e => setNewName(e.target.value)} placeholder="e.g. Crew List" style={ctrl()} />
              <DmsSelect
                value={newCategory}
                placeholder="Category"
                options={categories.map(c => ({ value: c, label: c }))}
                onChange={setNewCategory}
              />
              <input type="text" value={newKeywords} onChange={e => setNewKeywords(e.target.value)} placeholder="Match keywords (comma-separated, optional)" style={ctrl()} />
              <button type="button" onClick={addDocument} disabled={saving} style={{ ...dmsBtn('primary', !saving), height: 36, padding: '0 16px', fontSize: 13 }}>
                <Icon iconName="Add" /> Add
              </button>
            </div>
            <span style={{ fontSize: 11.5, color: 'var(--vdms-text-muted)' }}>
              A vessel's upload counts for this document when its filename contains the document name or one of these keywords.
            </span>
          </div>

          {/* Existing documents */}
          {loading ? (
            <div style={{ padding: 24, textAlign: 'center', color: 'var(--vdms-text-muted)' }}>Loading...</div>
          ) : docs.length === 0 ? (
            <div style={{ padding: 24, textAlign: 'center', color: 'var(--vdms-text-muted)' }}>No required documents yet. Add one above.</div>
          ) : (
            <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
              {docs.map(doc => {
                const docRules = rulesFor(doc.id);
                return (
                  <div key={doc.id} style={{ border: '1px solid var(--vdms-line)', borderRadius: 10, padding: 10, opacity: doc.is_active ? 1 : 0.55 }}>
                    <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 10, flexWrap: 'wrap' }}>
                      <div style={{ display: 'flex', alignItems: 'center', gap: 8, minWidth: 0 }}>
                        <strong style={{ fontSize: 13.5, color: 'var(--vdms-text)' }}>{doc.name}</strong>
                        {doc.category && (
                          <span style={{ fontSize: 11, fontWeight: 700, padding: '2px 8px', borderRadius: 10, background: clay.accentSoft, color: clay.accent }}>{doc.category}</span>
                        )}
                        {!doc.is_active && <span style={{ fontSize: 11, color: 'var(--vdms-text-muted)' }}>(inactive)</span>}
                      </div>
                      <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
                        <span style={{ fontSize: 12, color: 'var(--vdms-text-muted)' }}>{scopeSummary(docRules)}</span>
                        <button type="button" onClick={() => setEditingId(editingId === doc.id ? null : doc.id)} style={{ ...dmsBtn('secondary'), height: 28, padding: '0 10px', fontSize: 12 }}>
                          {editingId === doc.id ? 'Close' : 'Manage ships'}
                        </button>
                        <button type="button" onClick={() => toggleActive(doc)} disabled={saving} style={{ ...dmsBtn('secondary'), height: 28, padding: '0 10px', fontSize: 12 }}>
                          {doc.is_active ? 'Deactivate' : 'Activate'}
                        </button>
                      </div>
                    </div>
                    {doc.keywords && (
                      <div style={{ marginTop: 4, fontSize: 11.5, color: 'var(--vdms-text-muted)' }}>Keywords: {doc.keywords}</div>
                    )}
                    {editingId === doc.id && (
                      <div style={{ marginTop: 10 }}>
                        <ScopeEditor
                          shipTypes={shipTypes}
                          vessels={vessels}
                          initialRules={docRules.length ? docRules : [{ required_document_master_id: doc.id, scope: 'all_ships', is_required: true }]}
                          onCancel={() => setEditingId(null)}
                          saving={saving}
                          onSave={rulesToSave => saveScope(doc.id, rulesToSave)}
                        />
                      </div>
                    )}
                  </div>
                );
              })}
            </div>
          )}
        </div>
      </div>
    </div>
  );

  return ReactDOM.createPortal(content, document.body);
}
