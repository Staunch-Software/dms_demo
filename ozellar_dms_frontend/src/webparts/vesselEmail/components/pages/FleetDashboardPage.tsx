import * as React from 'react';
import { Icon } from '@fluentui/react/lib/Icon';
import type VesselEmail from '../VesselEmail';
import { DmsLoadingState } from '../dmsDesignSystem';

// Home dashboard for the registered (Ship Register) fleet: certificate and service agreement expiry.
// Backend: app/fleet_dashboard_api.py. Styles: styles/pages/_fleet-dashboard.scss

interface Action {
  kind: 'certificate' | 'agreement';
  id: number;
  title: string;
  subtitle: string;
  expiry_date: string;
  days_left: number;
}

interface ShipRow {
  vessel_id: number;
  name: string;
  imo: string | null;
  vessel_type: string | null;
  required: number;
  uploaded: number;
  optional: number;
  expired: number;
  due_soon: number;
}

interface Summary {
  today: string;
  kpis: {
    ships: number;
    certificates_required: number;
    certificates_uploaded: number;
    compliance_pct: number | null;
    due_30: number;
    expired: number;
    contracts: number;
  };
  actions: Action[];
  actions_total: number;
  by_ship: ShipRow[];
  agreements: {
    total: number;
    active: number;
    expiring: number;
    expired: number;
    pending_approval: number;
    auto_renew_soon: number;
  };
  next_90_days: Array<{ month: string; label: string; count: number }>;
  gaps: Array<{ certificate_master_id: number; name: string; missing: number; applies_to: number }>;
}

type ActionFilter = 'all' | 'expired' | 'due';
type ShipSort = 'urgent' | 'name' | 'coverage';

const SMALL_WORDS = new Set(['of', 'and', 'for', 'in', 'on', 'the', 'to', 'or', 'with', 'by']);
const ACRONYMS = new Set([
  'ISSC', 'MSMD', 'IMO', 'IOPP', 'IAPP', 'IEEC', 'ISPP', 'ISM', 'MLC', 'DOC',
  'SMC', 'AFS', 'BWM', 'SOLAS', 'MARPOL', 'EIAPP', 'CLC', 'BCC', 'WRC', 'IHM',
  'CSR', 'SEEMP', 'SOC', 'SAFCON', 'SAFEQ', 'SAFRAD', 'ILLC', 'ITC', 'GMP',
]);

function formatCertTitle(raw: string): string {
  const trimmed = (raw || '').trim();
  if (!trimmed) return '';
  const letters = trimmed.replace(/[^a-zA-Z]/g, '');
  if (!letters || letters !== letters.toUpperCase()) return trimmed;

  return trimmed
    .split(/\s+/)
    .map((word, idx) => {
      const stripped = word.replace(/^[([{]+|[)\]}.,:;]+$/g, '');
      const upper = stripped.toUpperCase();
      if (ACRONYMS.has(upper)) return word.toUpperCase();
      const lower = word.toLowerCase();
      if (idx > 0 && SMALL_WORDS.has(lower)) return lower;
      return lower.replace(/[a-z]/, c => c.toUpperCase());
    })
    .join(' ');
}

const fmtDate = (iso: string): string => {
  const d = new Date(iso);
  return isNaN(d.getTime())
    ? iso
    : d.toLocaleDateString('en-GB', { weekday: 'long', day: '2-digit', month: 'short', year: 'numeric' });
};

const fmtShortDate = (iso: string): string => {
  const d = new Date(iso);
  return isNaN(d.getTime())
    ? iso
    : d.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' });
};

const fmtMonthYear = (monthKey: string, fallbackLabel: string): string => {
  const m = /^(\d{4})-(\d{2})$/.exec(monthKey || '');
  if (!m) return fallbackLabel;
  const d = new Date(Number(m[1]), Number(m[2]) - 1, 1);
  return isNaN(d.getTime())
    ? fallbackLabel
    : d.toLocaleDateString('en-GB', { month: 'short', year: 'numeric' });
};

function daysPill(days: number): { text: string; tone: 'bad' | 'warn' | 'muted' } {
  if (days < 0) return { text: `Expired ${-days}d`, tone: 'bad' };
  if (days === 0) return { text: 'Expires today', tone: 'bad' };
  return { text: `${days}d left`, tone: days <= 30 ? 'warn' : 'muted' };
}

function Card(props: {
  icon: string;
  tone?: 'accent' | 'ok' | 'warn' | 'bad';
  title: string;
  subtitle?: string;
  right?: React.ReactNode;
  children: React.ReactNode;
  className?: string;
}): React.ReactElement {
  return (
    <section className={`fd-card ${props.className || ''}`}>
      <header className="fd-card__head">
        <span className={`fd-card__badge fd-card__badge--${props.tone || 'accent'}`}>
          <Icon iconName={props.icon} />
        </span>
        <div className="fd-card__titles">
          <h2 className="fd-card__title">{props.title}</h2>
          {props.subtitle && <p className="fd-card__sub">{props.subtitle}</p>}
        </div>
        {props.right && <div className="fd-card__right">{props.right}</div>}
      </header>
      {props.children}
    </section>
  );
}

export function FleetDashboardPage({ host }: { host: VesselEmail }): React.ReactElement {
  const [data, setData] = React.useState<Summary | null>(null);
  const [error, setError] = React.useState('');
  const [loading, setLoading] = React.useState(true);
  const [actionFilter, setActionFilter] = React.useState<ActionFilter>('all');
  const [shipSort, setShipSort] = React.useState<ShipSort>('urgent');

  const load = React.useCallback(async () => {
    setLoading(true);
    setError('');
    try {
      const res = await fetch(`${host._base()}/api/fleet-dashboard`, {
        headers: host._headers(),
        cache: 'no-store',
      });
      if (!res.ok) throw new Error(`Couldn't load the dashboard (${res.status}).`);
      setData(await res.json());
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setLoading(false);
    }
  }, [host]);

  React.useEffect(() => {
    void load();
  }, [load]);

  const go = (view: 'certificates' | 'service_agreements' | 'ship_register'): void => {
    void host._goToView(view);
  };

  if (loading && !data) return <DmsLoadingState label="Loading dashboard…" />;

  if (!data) {
    return (
      <div className="fd-page">
        <div className="fd-alert">
          <Icon iconName="ErrorBadge" />
          <span>{error || 'Dashboard unavailable.'}</span>
          <button type="button" className="sa-btn sa-btn--secondary" onClick={() => void load()}>
            Try again
          </button>
        </div>
      </div>
    );
  }

  const k = data.kpis;
  const ag = data.agreements;
  const compliance = k.compliance_pct;
  const compPct = compliance === null ? 0 : Math.max(0, Math.min(100, compliance));
  const compTone: 'accent' | 'ok' | 'warn' | 'bad' =
    compliance === null ? 'accent' : compliance >= 90 ? 'ok' : compliance >= 50 ? 'warn' : 'bad';
  const missingCerts = Math.max(0, k.certificates_required - k.certificates_uploaded);

  // SVG donut geometry (r = 15.5, circumference ≈ 97.389)
  const radius = 15.5;
  const circumference = 2 * Math.PI * radius;
  const dashFilled = (compPct / 100) * circumference;

  const greeting = (() => {
    const h = new Date().getHours();
    return h < 12 ? 'Good morning' : h < 17 ? 'Good afternoon' : 'Good evening';
  })();
  const firstName = String(host.props.userDisplayName || '').trim().split(/\s+/)[0];

  const expiredCount = data.actions.filter(a => a.days_left < 0).length;
  const due30Count = data.actions.filter(a => a.days_left >= 0 && a.days_left <= 30).length;
  const urgentCount = expiredCount + due30Count;

  const filteredActions = data.actions.filter(a => {
    if (actionFilter === 'expired') return a.days_left < 0;
    if (actionFilter === 'due') return a.days_left >= 0 && a.days_left <= 30;
    return true;
  });

  const sortedShips = [...data.by_ship].sort((a, b) => {
    if (shipSort === 'name') return a.name.localeCompare(b.name);
    if (shipSort === 'coverage') {
      const pa = a.required ? a.uploaded / a.required : 1;
      const pb = b.required ? b.uploaded / b.required : 1;
      return pa - pb || a.name.localeCompare(b.name);
    }
    // 'urgent': expired first, then due_soon, then lowest coverage
    if (b.expired !== a.expired) return b.expired - a.expired;
    if (b.due_soon !== a.due_soon) return b.due_soon - a.due_soon;
    const pa = a.required ? a.uploaded / a.required : 1;
    const pb = b.required ? b.uploaded / b.required : 1;
    return pa - pb || a.name.localeCompare(b.name);
  });

  const totalExpiring90 = data.next_90_days.reduce((sum, m) => sum + m.count, 0);
  const maxMonthScale = Math.max(4, ...data.next_90_days.map(m => m.count));

  const kpiCards: Array<{
    key: string;
    icon: string;
    tone: 'accent' | 'ok' | 'warn' | 'bad';
    value: string;
    label: string;
    hint: string;
    view: 'certificates' | 'service_agreements' | 'ship_register';
  }> = [
    {
      key: 'ships',
      icon: 'Ferry',
      tone: 'accent',
      value: String(k.ships),
      label: 'Ships',
      hint: k.ships === 1 ? '1 registered vessel' : `${k.ships} registered vessels`,
      view: 'ship_register',
    },
    {
      key: 'expired',
      icon: 'StatusErrorFull',
      tone: k.expired ? 'bad' : 'ok',
      value: String(k.expired),
      label: 'Expired',
      hint: k.expired ? 'Needs immediate renewal' : 'No overdue items',
      view: 'certificates',
    },
    {
      key: 'due',
      icon: 'Clock',
      tone: k.due_30 ? 'warn' : 'ok',
      value: String(k.due_30),
      label: 'Due in 30 days',
      hint: k.due_30 ? 'Expiring this month' : 'Nothing due soon',
      view: 'certificates',
    },
    {
      key: 'contracts',
      icon: 'TextDocument',
      tone: ag.pending_approval > 0 ? 'warn' : 'accent',
      value: String(k.contracts),
      label: 'Contracts',
      hint: ag.pending_approval > 0
        ? `${ag.pending_approval} waiting approval`
        : `${ag.active} active`,
      view: 'service_agreements',
    },
  ];

  const agTotalBar = Math.max(1, ag.active + ag.expiring + ag.expired + ag.pending_approval);

  return (
    <div className="fd-page">
      {/* Header & Quick Actions */}
      <div className="fd-top">
        <div className="fd-top__text">
          <div className="fd-top__hello">
            {greeting}{firstName ? `, ${firstName}` : ''}
          </div>
          <div className="fd-top__meta">
            <span className={`fd-status-dot fd-status-dot--${urgentCount > 0 ? 'warn' : 'ok'}`} />
            <span>{fmtDate(data.today)}</span>
            <span className="fd-sep">·</span>
            <span>
              {urgentCount > 0
                ? `${urgentCount} urgent item${urgentCount === 1 ? '' : 's'} need attention`
                : 'Fleet compliance is up to date'}
            </span>
            {ag.pending_approval > 0 && (
              <>
                <span className="fd-sep">·</span>
                <span>{ag.pending_approval} contract{ag.pending_approval === 1 ? '' : 's'} awaiting approval</span>
              </>
            )}
          </div>
        </div>
        <div className="fd-top__actions">
          <button type="button" className="fd-action-btn" onClick={() => go('certificates')}>
            <Icon iconName="Certificate" />
            <span>Certificates</span>
          </button>
          <button
            type="button"
            className="fd-icon-btn"
            title="Refresh dashboard"
            aria-label="Refresh dashboard"
            onClick={() => void load()}
          >
            <Icon iconName="Refresh" className={loading ? 'fd-spin' : ''} />
          </button>
        </div>
      </div>

      {/* Hero KPI Row: Fleet Compliance Ring + 4 Clean Stat Cards */}
      <div className="fd-kpi-row">
        <button
          type="button"
          className={`fd-hero-card fd-hero-card--${compTone}`}
          onClick={() => go('certificates')}
          title="Open Certificates"
        >
          <div className="fd-ring-wrap" aria-hidden="true">
            <svg viewBox="0 0 36 36" className="fd-ring">
              <circle cx="18" cy="18" r={radius} className="fd-ring__track" />
              {compliance !== null && (
                <circle
                  cx="18"
                  cy="18"
                  r={radius}
                  className={`fd-ring__fill fd-ring__fill--${compTone}`}
                  strokeDasharray={`${dashFilled} ${circumference}`}
                />
              )}
            </svg>
            <span className="fd-ring__val">
              {compliance === null ? '—' : `${compliance}%`}
            </span>
          </div>
          <div className="fd-hero-card__body">
            <span className="fd-hero-card__eyebrow">Fleet Compliance</span>
            <strong className="fd-hero-card__main">
              {k.certificates_required
                ? `${k.certificates_uploaded} of ${k.certificates_required} uploaded`
                : 'No required certificates'}
            </strong>
            <span className="fd-hero-card__sub">
              {k.certificates_required
                ? missingCerts > 0
                  ? `${missingCerts} required certificate${missingCerts === 1 ? '' : 's'} missing`
                  : 'All required certificates uploaded'
                : 'Configure applicability in Certificate Master'}
            </span>
          </div>
          <Icon iconName="ChevronRight" className="fd-hero-card__chev" />
        </button>

        <div className="fd-tiles">
          {kpiCards.map(t => (
            <button
              key={t.key}
              type="button"
              className="fd-tile"
              onClick={() => go(t.view)}
            >
              <div className="fd-tile__head">
                <span className="fd-tile__label">{t.label}</span>
                <span className={`fd-tile__badge fd-tile__badge--${t.tone}`}>
                  <Icon iconName={t.icon} />
                </span>
              </div>
              <b className={`fd-tile__val fd-tile__val--${t.tone}`}>{t.value}</b>
              <small className="fd-tile__hint">{t.hint}</small>
            </button>
          ))}
        </div>
      </div>

      {/* Main 2-Row × 2-Column Bento Grid:
          Row 1: Action Needed + Service Agreements share exact row height
          Row 2: Certificates by Ship aligns top & bottom with Expiring + Biggest Gaps */}
      <div className="fd-grid">
        {/* Row 1 Left: Action Needed */}
        <Card
          icon="Warning"
          tone={expiredCount > 0 ? 'bad' : 'warn'}
          title="Action needed"
          className="fd-card--stretch"
          subtitle={
            data.actions_total > data.actions.length
              ? `Top ${data.actions.length} of ${data.actions_total} items in next 90 days`
              : 'Certificates & contracts in the next 90 days'
          }
          right={
            data.actions.length > 0 ? (
              <div className="fd-seg" role="tablist" aria-label="Filter urgent items">
                <button
                  type="button"
                  role="tab"
                  aria-selected={actionFilter === 'all'}
                  className={`fd-seg__btn ${actionFilter === 'all' ? 'is-active' : ''}`}
                  onClick={() => setActionFilter('all')}
                >
                  All ({data.actions.length})
                </button>
                <button
                  type="button"
                  role="tab"
                  aria-selected={actionFilter === 'expired'}
                  className={`fd-seg__btn ${actionFilter === 'expired' ? 'is-active' : ''}`}
                  onClick={() => setActionFilter('expired')}
                >
                  Expired ({expiredCount})
                </button>
                <button
                  type="button"
                  role="tab"
                  aria-selected={actionFilter === 'due'}
                  className={`fd-seg__btn ${actionFilter === 'due' ? 'is-active' : ''}`}
                  onClick={() => setActionFilter('due')}
                >
                  ≤30d ({due30Count})
                </button>
              </div>
            ) : undefined
          }
        >
          {data.actions.length === 0 ? (
            <div className="fd-empty">
              <span className="fd-empty__ic fd-empty__ic--ok">
                <Icon iconName="CompletedSolid" />
              </span>
              <div>
                <strong>All clear for the next 90 days</strong>
                <span>No certificates or service agreements are expired or expiring soon.</span>
              </div>
            </div>
          ) : filteredActions.length === 0 ? (
            <div className="fd-empty fd-empty--compact">
              <Icon iconName="Filter" />
              <span>No items match this filter.</span>
            </div>
          ) : (
            <div className="fd-list fd-list--fill">
              {filteredActions.map(a => {
                const p = daysPill(a.days_left);
                return (
                  <button
                    key={`${a.kind}-${a.id}`}
                    type="button"
                    className="fd-row"
                    onClick={() => go(a.kind === 'certificate' ? 'certificates' : 'service_agreements')}
                  >
                    <span className={`fd-row__dot fd-row__dot--${p.tone}`} aria-hidden="true" />
                    <span className="fd-row__icwrap">
                      <Icon iconName={a.kind === 'certificate' ? 'Certificate' : 'TextDocument'} />
                    </span>
                    <span className="fd-row__text">
                      <span className="fd-row__title">{formatCertTitle(a.title)}</span>
                      <small className="fd-row__sub">
                        {a.subtitle} · {a.kind === 'certificate' ? 'Certificate' : 'Agreement'} · {fmtShortDate(a.expiry_date)}
                      </small>
                    </span>
                    <span className={`fd-pill fd-pill--${p.tone}`}>{p.text}</span>
                    <Icon iconName="ChevronRight" className="fd-row__chev" />
                  </button>
                );
              })}
            </div>
          )}
        </Card>

        {/* Row 1 Right: Service Agreements (same height as Action Needed) */}
        <Card
          icon="TextDocument"
          tone="accent"
          title="Service agreements"
          className="fd-card--stretch"
          subtitle={ag.total ? `${ag.total} tracked contract${ag.total === 1 ? '' : 's'}` : 'Contract lifecycle overview'}
          right={
            <button type="button" className="fd-link" onClick={() => go('service_agreements')}>
              Open <Icon iconName="ChevronRight" />
            </button>
          }
        >
          <div className="fd-ag-body">
            <div className="fd-trio">
              <div className="fd-trio__cell">
                <b className="fd-t--ok">{ag.active}</b>
                <small>Active</small>
              </div>
              <div className="fd-trio__cell">
                <b className="fd-t--warn">{ag.expiring}</b>
                <small>In notice</small>
              </div>
              <div className="fd-trio__cell">
                <b className="fd-t--bad">{ag.expired}</b>
                <small>Expired</small>
              </div>
            </div>

            {ag.total > 0 && (
              <div className="fd-ag-bar" aria-hidden="true">
                <span className="fd-bar__ok" style={{ width: `${(ag.active / agTotalBar) * 100}%` }} />
                <span className="fd-bar__warn" style={{ width: `${(ag.expiring / agTotalBar) * 100}%` }} />
                <span className="fd-bar__bad" style={{ width: `${(ag.expired / agTotalBar) * 100}%` }} />
                <span className="fd-bar__pending" style={{ width: `${(ag.pending_approval / agTotalBar) * 100}%` }} />
              </div>
            )}

            <div className="fd-mini-lines">
              <button type="button" className="fd-line fd-line--click" onClick={() => go('service_agreements')}>
                <Icon iconName="UserFollowed" />
                <span>Waiting for approval</span>
                <b className={`fd-pill ${ag.pending_approval > 0 ? 'fd-pill--warn' : 'fd-pill--muted'}`}>
                  {ag.pending_approval}
                </b>
              </button>
              <button type="button" className="fd-line fd-line--click" onClick={() => go('service_agreements')}>
                <Icon iconName="Sync" />
                <span>Auto-renewing in 30 days</span>
                <b className="fd-pill fd-pill--muted">{ag.auto_renew_soon}</b>
              </button>
            </div>
          </div>
        </Card>

        {/* Row 2 Left: Certificates by Ship */}
        <Card
          icon="Shield"
          tone="ok"
          title="Certificates by ship"
          className="fd-card--stretch"
          subtitle="Uploaded vs required per registered vessel"
          right={
            data.by_ship.length > 1 ? (
              <div className="fd-seg" role="tablist" aria-label="Sort ships">
                <button
                  type="button"
                  role="tab"
                  aria-selected={shipSort === 'urgent'}
                  className={`fd-seg__btn ${shipSort === 'urgent' ? 'is-active' : ''}`}
                  onClick={() => setShipSort('urgent')}
                >
                  Urgency
                </button>
                <button
                  type="button"
                  role="tab"
                  aria-selected={shipSort === 'coverage'}
                  className={`fd-seg__btn ${shipSort === 'coverage' ? 'is-active' : ''}`}
                  onClick={() => setShipSort('coverage')}
                >
                  Coverage
                </button>
                <button
                  type="button"
                  role="tab"
                  aria-selected={shipSort === 'name'}
                  className={`fd-seg__btn ${shipSort === 'name' ? 'is-active' : ''}`}
                  onClick={() => setShipSort('name')}
                >
                  A–Z
                </button>
              </div>
            ) : undefined
          }
        >
          {data.by_ship.length === 0 ? (
            <div className="fd-empty">
              <span className="fd-empty__ic">
                <Icon iconName="Ferry" />
              </span>
              <div>
                <strong>No registered ships yet</strong>
                <span>Register ships in Ship Register to track their certificate compliance.</span>
              </div>
            </div>
          ) : (
            <>
              <div className="fd-ships-list">
                {sortedShips.map(s => {
                  const pct = s.required ? Math.round((s.uploaded / s.required) * 100) : 0;
                  const validCount = Math.max(0, s.uploaded - s.expired - s.due_soon);
                  const okPct = s.required ? (validCount / s.required) * 100 : 0;
                  const duePct = s.required ? (s.due_soon / s.required) * 100 : 0;
                  const expPct = s.required ? (s.expired / s.required) * 100 : 0;

                  return (
                    <button
                      key={s.vessel_id}
                      type="button"
                      className="fd-ship"
                      onClick={() => go('certificates')}
                      title={`${s.uploaded} of ${s.required} required uploaded · ${s.due_soon} due in 30 days · ${s.expired} expired`}
                    >
                      <span className="fd-ship__info">
                        <span className="fd-ship__name">{s.name}</span>
                        <small className="fd-ship__meta">
                          {s.vessel_type || 'Vessel'}
                          {s.imo ? ` · IMO ${s.imo}` : ''}
                        </small>
                      </span>

                      <span className="fd-ship__track">
                        <span className="fd-bar">
                          <span className="fd-bar__ok" style={{ width: `${okPct}%` }} />
                          <span className="fd-bar__warn" style={{ width: `${duePct}%` }} />
                          <span className="fd-bar__bad" style={{ width: `${expPct}%` }} />
                        </span>
                        {(s.expired > 0 || s.due_soon > 0) && (
                          <span className="fd-ship__flags">
                            {s.expired > 0 && <span className="fd-flag fd-flag--bad">{s.expired} exp</span>}
                            {s.due_soon > 0 && <span className="fd-flag fd-flag--warn">{s.due_soon} due</span>}
                          </span>
                        )}
                      </span>

                      <span className="fd-ship__nums">
                        <b>{s.uploaded}/{s.required}</b>
                        <small>{pct}%</small>
                      </span>
                    </button>
                  );
                })}
              </div>
              <div className="fd-legend">
                <span><i className="fd-dot fd-dot--ok" /> Valid</span>
                <span><i className="fd-dot fd-dot--warn" /> Due ≤30d</span>
                <span><i className="fd-dot fd-dot--bad" /> Expired</span>
                <span className="fd-legend__missing"><i className="fd-dot fd-dot--missing" /> Missing</span>
              </div>
            </>
          )}
        </Card>

        {/* Row 2 Right Stack: Expiring in Next 90 Days + Biggest Gaps */}
        <div className="fd-col">
          <Card
            icon="Calendar"
            tone="warn"
            title="Expiring in next 90 days"
            subtitle="Monthly renewal forecast"
            right={
              <span className="fd-pill fd-pill--muted">
                {totalExpiring90} total
              </span>
            }
          >
            <div className="fd-horizon">
              {data.next_90_days.map(m => {
                const widthPct = m.count > 0 ? Math.max(10, Math.round((m.count / maxMonthScale) * 100)) : 0;
                return (
                  <div key={m.month} className={`fd-horizon__row ${m.count === 0 ? 'is-zero' : ''}`}>
                    <span className="fd-horizon__month">{fmtMonthYear(m.month, m.label)}</span>
                    <span className="fd-horizon__track">
                      {m.count > 0 && (
                        <span className="fd-horizon__fill" style={{ width: `${widthPct}%` }} />
                      )}
                    </span>
                    <span className="fd-horizon__count">{m.count}</span>
                  </div>
                );
              })}
            </div>
          </Card>

          <Card
            icon="Flag"
            tone="bad"
            title="Biggest gaps"
            subtitle="Required certificates not yet uploaded"
            right={
              data.gaps.length > 0 ? (
                <button type="button" className="fd-link" onClick={() => go('certificates')}>
                  Resolve <Icon iconName="ChevronRight" />
                </button>
              ) : undefined
            }
          >
            {data.gaps.length === 0 ? (
              <div className="fd-empty fd-empty--compact">
                <Icon iconName="CompletedSolid" className="fd-ic--ok" />
                <span>Every required certificate is uploaded.</span>
              </div>
            ) : (
              <>
                <div className="fd-list fd-gaps-list">
                  {data.gaps.map(g => {
                    const allMissing = g.missing === g.applies_to;
                    const gapPct = g.applies_to ? Math.round((g.missing / g.applies_to) * 100) : 0;
                    return (
                      <button
                        key={g.certificate_master_id}
                        type="button"
                        className="fd-gap"
                        onClick={() => go('certificates')}
                      >
                        <div className="fd-gap__top">
                          <span className="fd-gap__name">{formatCertTitle(g.name)}</span>
                          <span className={`fd-pill fd-pill--${allMissing ? 'bad' : 'warn'}`}>
                            {g.missing} of {g.applies_to} ships
                          </span>
                        </div>
                        <span className="fd-gap__track">
                          <span
                            className={`fd-gap__fill fd-gap__fill--${allMissing ? 'bad' : 'warn'}`}
                            style={{ width: `${gapPct}%` }}
                          />
                        </span>
                      </button>
                    );
                  })}
                </div>
                <div className="fd-card__foot">
                  <span>
                    {missingCerts > 0
                      ? `${missingCerts} total required certificate${missingCerts === 1 ? '' : 's'} missing`
                      : 'Top missing certificate types'}
                  </span>
                  <button type="button" className="fd-link" onClick={() => go('certificates')}>
                    Upload certificates <Icon iconName="ChevronRight" />
                  </button>
                </div>
              </>
            )}
          </Card>
        </div>
      </div>
    </div>
  );
}
