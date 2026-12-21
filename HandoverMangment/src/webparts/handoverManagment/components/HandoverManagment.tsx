import * as React from 'react';
import styles from './HandoverManagment.module.scss';
import type { IHandoverManagmentProps, IApartment, DivideMode } from './IHandoverManagmentProps';
import { BuildingService, IStatusConfig } from '../services/BuildingService';
import { ComboBox, IComboBoxOption, IComboBox } from '@fluentui/react/lib/ComboBox';
import { Spinner, SpinnerSize } from '@fluentui/react/lib/Spinner';
import { Icon } from '@fluentui/react/lib/Icon';
import ApartmentDetailsModal from './ApartmentDetailsModal';

const DEFAULT_SALE_STATUSES = ['פנויה', 'מכורה', 'בעלים', 'הולד'];
const DEFAULT_FINISH_STATUSES = ['גמר מינימלי', 'גמר מלא סטנדרט', 'גמר מלא טיוב תכנון', 'דירת שיווק'];
const DEFAULT_HANDOVER_STATUSES = ['זומן לטרום', 'טרום מסירה', 'טרום מסירה מהנדס', 'מסירת חזקה', 'מסירת חזקה מהנדס'];

type TabKey = 'towers' | 'summary' | 'handoverStatus' | 'typeBreakdown';

const HANDOVER_ICONS: Record<string, string> = {
  'זומן לטרום': '📅',
  'טרום מסירה': '🔑',
  'טרום מסירה מהנדס': '📋',
  'מסירת חזקה': '🏠',
  'מסירת חזקה מהנדס': '✔️'
};

// Direction columns order (right-to-left visually, but in DOM left-to-right)
const DIRECTION_ORDER = ['ימין', 'פנימי ימני', 'פנימי שמאלי', 'שמאל'];

// Room groups order for type breakdown
const ROOM_ORDER = [2, 3, 4, 5, 6];

interface IHandoverManagmentState {
  apartments: IApartment[];
  lists: IComboBoxOption[];
  selectedList: string;
  divideMode: DivideMode;
  statusConfig: IStatusConfig;
  availableFields: Set<string>;
  loading: boolean;
  error: string;
  activeTab: TabKey;
  selectedApartment: IApartment | null;
}

export default class HandoverManagment extends React.Component<IHandoverManagmentProps, IHandoverManagmentState> {
  private _service: BuildingService;

  constructor(props: IHandoverManagmentProps) {
    super(props);
    this._service = new BuildingService(props.spHttpClient, props.siteUrl);
    this.state = {
      apartments: [],
      lists: [],
      selectedList: props.listName,
      divideMode: 'Buildings',
      statusConfig: {},
      availableFields: new Set<string>(),
      loading: true,
      error: '',
      activeTab: 'towers',
      selectedApartment: null
    };
  }

  public componentDidMount(): void {
    this._loadLists();
  }

  public componentDidUpdate(prevProps: IHandoverManagmentProps): void {
    if (prevProps.siteUrl !== this.props.siteUrl || prevProps.listName !== this.props.listName) {
      this._service = new BuildingService(this.props.spHttpClient, this.props.siteUrl);
      this.setState({ selectedList: this.props.listName }, () => this._loadLists());
    }
  }

  private _loadLists(): void {
    this._service.getLists()
      .then(lists => {
        const options: IComboBoxOption[] = lists.map(l => ({
          key: l.Title,
          text: l.Title
        }));
        const divideMode = this._service.getDivideMode(this.state.selectedList);
        const statusConfig = this._service.getStatusConfig(this.state.selectedList);
        this.setState({ lists: options, divideMode, statusConfig }, () => this._loadApartments());
      })
      .catch(err => {
        this.setState({ error: `שגיאה בטעינת רשימות: ${err.message}`, loading: false });
      });
  }

  private _loadApartments(): void {
    const { selectedList } = this.state;
    if (!selectedList) {
      this.setState({ loading: false });
      return;
    }

    this.setState({ loading: true, error: '' });
    Promise.all([
      this._service.getApartments(selectedList),
      this._service.getAvailableFields(selectedList)
    ])
      .then(([apartments, availableFields]) => {
        apartments.sort((a, b) => a.apartmentNumber - b.apartmentNumber);
        this.setState({ apartments, availableFields, loading: false });
      })
      .catch(err => {
        this.setState({ error: `שגיאה בטעינת דירות: ${err.message}`, loading: false });
      });
  }

  private _getSaleStatuses(): string[] {
    return this.state.statusConfig.sale || DEFAULT_SALE_STATUSES;
  }

  private _getFinishStatuses(): string[] {
    return this.state.statusConfig.finish || DEFAULT_FINISH_STATUSES;
  }

  private _getHandoverStatuses(): string[] {
    return this.state.statusConfig.handover || DEFAULT_HANDOVER_STATUSES;
  }

  private _hasSaleStatus(): boolean {
    // If msrAppStatus field doesn't exist in the list, no sale status
    if (this.state.availableFields.size > 0 && !this.state.availableFields.has('msrAppStatus')) return false;
    const cfg = this.state.statusConfig;
    // If StatusManagement is empty (no categories defined), show all defaults
    return !cfg.sale && !cfg.finish && !cfg.handover || !!cfg.sale;
  }

  private _hasFinishStatus(): boolean {
    if (this.state.availableFields.size > 0 && !this.state.availableFields.has('FinishStatus')) return false;
    const cfg = this.state.statusConfig;
    return !cfg.sale && !cfg.finish && !cfg.handover || !!cfg.finish;
  }

  private _hasHandoverStatus(): boolean {
    if (this.state.availableFields.size > 0 && !this.state.availableFields.has('HandoverStatus')) return false;
    const cfg = this.state.statusConfig;
    return !cfg.sale && !cfg.finish && !cfg.handover || !!cfg.handover;
  }

  private _hasField(fieldName: string): boolean {
    return this.state.availableFields.size === 0 || this.state.availableFields.has(fieldName);
  }

  private _getApartmentColor(apt: IApartment): string {
    if (!this._hasSaleStatus()) return '#BDBDBD';
    return this.props.saleColors[apt.saleStatus] || this.props.saleColors['_default'] || '#BDBDBD';
  }

  private _getFinishOutline(apt: IApartment): string | undefined {
    if (!this._hasFinishStatus()) return undefined;
    const color = this.props.finishColors[apt.finishStatus];
    return color ? `3px solid ${color}` : undefined;
  }

  private _buildTooltip(apt: IApartment): string {
    const lines: string[] = [`דירה ${apt.apartmentNumber}`];
    if (this._hasField('ApartmentType') && apt.apartmentType) lines.push(`טיפוס: ${apt.apartmentType}`);
    if (this._hasField('Rooms') && apt.rooms) lines.push(`חדרים: ${apt.rooms}`);
    if (this._hasField('Standard') && apt.standard) lines.push(`סוג: ${apt.standard}`);
    if (this._hasSaleStatus() && apt.saleStatus) lines.push(`מכירה: ${apt.saleStatus}`);
    if (this._hasHandoverStatus() && apt.handoverStatus) lines.push(`מסירה: ${apt.handoverStatus}`);
    if (this._hasFinishStatus() && apt.finishStatus) lines.push(`גמר: ${apt.finishStatus}`);
    return lines.join('\n');
  }

  private _onListChange = (_event: React.FormEvent<IComboBox>, option?: IComboBoxOption): void => {
    if (option) {
      const listName = option.key as string;
      const divideMode = this._service.getDivideMode(listName);
      const statusConfig = this._service.getStatusConfig(listName);
      this.setState({ selectedList: listName, divideMode, statusConfig, availableFields: new Set<string>() }, () => this._loadApartments());
    }
  }

  private _onApartmentClick(apartment: IApartment): void {
    this.setState({ selectedApartment: apartment });
  }

  private _onModalDismiss = (): void => {
    this.setState({ selectedApartment: null });
  }

  private _groupByFloor(apartments: IApartment[]): Map<number, IApartment[]> {
    const floors = new Map<number, IApartment[]>();
    apartments.forEach(apt => {
      if (!floors.has(apt.floor)) {
        floors.set(apt.floor, []);
      }
      floors.get(apt.floor)!.push(apt);
    });
    return floors;
  }

  private _groupByTower(apartments: IApartment[]): { south: IApartment[]; north: IApartment[]; middle: IApartment[]; unknown: IApartment[] } {
    const south: IApartment[] = [];
    const north: IApartment[] = [];
    const middle: IApartment[] = [];
    const unknown: IApartment[] = [];

    apartments.forEach(apt => {
      if (apt.tower === 'דרומי') {
        south.push(apt);
      } else if (apt.tower === 'צפוני') {
        north.push(apt);
      } else if (apt.tower === 'אמצע') {
        middle.push(apt);
      } else {
        unknown.push(apt);
      }
    });

    return { south, north, middle, unknown };
  }


  private _buildDynamicSummary(apts: IApartment[], saleStatuses: string[]): {
    types: string[];
    counts: Record<string, Record<string, number>>;
    totals: Record<string, number>;
  } {
    const typesSet: Record<string, boolean> = {};
    const counts: Record<string, Record<string, number>> = {};

    apts.forEach(function(apt) {
      if (apt.isPublicUnit) return;
      var type = apt.apartmentType || '—';
      typesSet[type] = true;
      if (!counts[type]) {
        var c: Record<string, number> = { _total: 0 };
        saleStatuses.forEach(function(s) { c[s] = 0; });
        counts[type] = c;
      }
      counts[type]._total++;
      if (apt.saleStatus && counts[type][apt.saleStatus] !== undefined) {
        counts[type][apt.saleStatus]++;
      }
    });

    var types = Object.keys(typesSet);
    types.sort();

    var totals: Record<string, number> = { _total: 0 };
    saleStatuses.forEach(function(s) { totals[s] = 0; });
    types.forEach(function(t) {
      var c = counts[t];
      if (!c) return;
      totals._total += c._total;
      saleStatuses.forEach(function(s) { totals[s] += (c[s] || 0); });
    });

    return { types: types, counts: counts, totals: totals };
  }

  private _renderSummaryTable(apartments: IApartment[]): React.ReactElement {
    const divideMode = this._getEffectiveDivideMode();
    const saleStatuses = this._hasSaleStatus() ? this._getSaleStatuses() : [];
    const colCount = saleStatuses.length + 1; // +1 for total

    if (divideMode !== 'Buildings') {
      return this._renderSimpleSummaryTable(apartments);
    }

    const nonPublic = apartments.filter(function(a) { return !a.isPublicUnit; });
    const towers = this._groupByTower(nonPublic);
    const southData = this._buildDynamicSummary(towers.south, saleStatuses);
    const northData = this._buildDynamicSummary(towers.north, saleStatuses);

    // Merge types from both towers
    const typesSet: Record<string, boolean> = {};
    southData.types.forEach(function(t) { typesSet[t] = true; });
    northData.types.forEach(function(t) { typesSet[t] = true; });
    const types = Object.keys(typesSet);
    types.sort();

    const emptyRow: Record<string, number> = { _total: 0 };
    saleStatuses.forEach(function(s) { emptyRow[s] = 0; });

    return (
      <div className={styles.summarySection}>
        <h3 className={styles.summaryTitle}>סיכום מלאי דירות</h3>
        <div className={styles.summaryTableWrapper}>
          <table className={styles.summaryTable}>
            <thead>
              <tr>
                <th colSpan={colCount + 1} className={styles.thSouth}>מגדל דרומי</th>
                <th className={styles.thProject}>כל הפרויקט</th>
                <th colSpan={colCount + 1} className={styles.thNorth}>מגדל צפוני</th>
              </tr>
              <tr>
                <th className={styles.thType}>טיפוס</th>
                {saleStatuses.map(function(s) { return <th key={s} className={styles.thTotal}>{s}</th>; })}
                <th className={styles.thTotal}>{'סה"כ'}</th>
                <th className={styles.thProject}>{'סה"כ'}</th>
                <th className={styles.thTotal}>{'סה"כ'}</th>
                {saleStatuses.slice().reverse().map(function(s) { return <th key={s} className={styles.thTotal}>{s}</th>; })}
                <th className={styles.thType}>טיפוס</th>
              </tr>
            </thead>
            <tbody>
              {types.map(function(type) {
                var sr = southData.counts[type] || emptyRow;
                var nr = northData.counts[type] || emptyRow;
                var projectTotal = (sr._total || 0) + (nr._total || 0);
                return (
                  <tr key={type}>
                    <td className={styles.tdType}>{type}</td>
                    {saleStatuses.map(function(s) { return <td key={s} className={styles.tdTotal}>{sr[s] || ''}</td>; })}
                    <td className={styles.tdTotal}>{sr._total || 0}</td>
                    <td className={styles.tdProject}>{projectTotal}</td>
                    <td className={styles.tdTotal}>{nr._total || 0}</td>
                    {saleStatuses.slice().reverse().map(function(s) { return <td key={s} className={styles.tdTotal}>{nr[s] || ''}</td>; })}
                    <td className={styles.tdType}>{type}</td>
                  </tr>
                );
              })}
            </tbody>
            <tfoot>
              <tr className={styles.totalRow}>
                <td className={styles.tdType}>{'סה"כ'}</td>
                {saleStatuses.map(function(s) { return <td key={s} className={styles.tdTotal}>{southData.totals[s] || 0}</td>; })}
                <td className={styles.tdTotal}>{southData.totals._total || 0}</td>
                <td className={styles.tdProject}>{(southData.totals._total || 0) + (northData.totals._total || 0)}</td>
                <td className={styles.tdTotal}>{northData.totals._total || 0}</td>
                {saleStatuses.slice().reverse().map(function(s) { return <td key={s} className={styles.tdTotal}>{northData.totals[s] || 0}</td>; })}
                <td className={styles.tdType}>{'סה"כ'}</td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>
    );
  }

  private _renderSimpleSummaryTable(apartments: IApartment[]): React.ReactElement {
    const saleStatuses = this._hasSaleStatus() ? this._getSaleStatuses() : [];
    const nonPublic = apartments.filter(function(a) { return !a.isPublicUnit; });
    const data = this._buildDynamicSummary(nonPublic, saleStatuses);

    const emptyRow: Record<string, number> = { _total: 0 };
    saleStatuses.forEach(function(s) { emptyRow[s] = 0; });

    return (
      <div className={styles.summarySection}>
        <h3 className={styles.summaryTitle}>סיכום מלאי דירות</h3>
        <div className={styles.summaryTableWrapper}>
          <table className={styles.summaryTable}>
            <thead>
              <tr>
                <th className={styles.thType}>טיפוס</th>
                {saleStatuses.map(function(s) { return <th key={s} className={styles.thTotal}>{s}</th>; })}
                <th className={styles.thTotal}>{'סה"כ'}</th>
              </tr>
            </thead>
            <tbody>
              {data.types.map(function(type) {
                var r = data.counts[type] || emptyRow;
                return (
                  <tr key={type}>
                    <td className={styles.tdType}>{type}</td>
                    {saleStatuses.map(function(s) { return <td key={s} className={styles.tdTotal}>{r[s] || ''}</td>; })}
                    <td className={styles.tdTotal}>{r._total || 0}</td>
                  </tr>
                );
              })}
            </tbody>
            <tfoot>
              <tr className={styles.totalRow}>
                <td className={styles.tdType}>{'סה"כ'}</td>
                {saleStatuses.map(function(s) { return <td key={s} className={styles.tdTotal}>{data.totals[s] || 0}</td>; })}
                <td className={styles.tdTotal}>{data.totals._total || 0}</td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>
    );
  }

  private _renderHandoverStatus(apartments: IApartment[]): React.ReactElement {
    const divideMode = this._getEffectiveDivideMode();
    const nonPublic = apartments.filter(function(a) { return !a.isPublicUnit; });
    const handoverStatuses = this._getHandoverStatuses();

    const countByStatus = (apts: IApartment[]): Record<string, number> => {
      const counts: Record<string, number> = {};
      handoverStatuses.forEach(function(s) { counts[s] = 0; });
      apts.forEach(function(apt) {
        if (apt.handoverStatus && counts[apt.handoverStatus] !== undefined) {
          counts[apt.handoverStatus]++;
        }
      });
      return counts;
    };

    if (divideMode !== 'Buildings') {
      const allCounts = countByStatus(nonPublic);
      const total = handoverStatuses.reduce(function(sum, s) { return sum + allCounts[s]; }, 0);

      return (
        <div className={styles.summarySection}>
          <h3 className={styles.summaryTitle}>סטטוס מסירות</h3>
          <div className={styles.summaryTableWrapper}>
            <table className={styles.summaryTable}>
              <thead>
                <tr>
                  <th className={styles.thProject}>סטטוס</th>
                  <th className={styles.thTotal}>כמות</th>
                </tr>
              </thead>
              <tbody>
                {handoverStatuses.map(function(status) {
                  return (
                    <tr key={status}>
                      <td className={styles.tdType}>
                        <span className={styles.statusWithIcon}>
                          <span className={styles.statusIcon}>{HANDOVER_ICONS[status] || '•'}</span>
                          {status}
                        </span>
                      </td>
                      <td className={styles.tdTotal}>{allCounts[status]}</td>
                    </tr>
                  );
                })}
              </tbody>
              <tfoot>
                <tr className={styles.totalRow}>
                  <td className={styles.tdType}>{'סה"כ'}</td>
                  <td className={styles.tdTotal}>{total}</td>
                </tr>
              </tfoot>
            </table>
          </div>
        </div>
      );
    }

    const towers = this._groupByTower(nonPublic);
    const southCounts = countByStatus(towers.south);
    const northCounts = countByStatus(towers.north);

    return (
      <div className={styles.summarySection}>
        <h3 className={styles.summaryTitle}>סטטוס מסירות</h3>
        <div className={styles.summaryTableWrapper}>
          <table className={styles.summaryTable}>
            <thead>
              <tr>
                <th colSpan={2} className={styles.thSouth}>מגדל דרומי</th>
                <th className={styles.thProject}>סטטוס</th>
                <th colSpan={2} className={styles.thNorth}>מגדל צפוני</th>
              </tr>
            </thead>
            <tbody>
              {handoverStatuses.map(function(status) {
                return (
                  <tr key={status}>
                    <td className={styles.tdTotal}>{southCounts[status]}</td>
                    <td className={styles.tdType}>
                      <span className={styles.statusWithIcon}>
                        <span className={styles.statusIcon}>{HANDOVER_ICONS[status] || '•'}</span>
                        {status}
                      </span>
                    </td>
                    <td className={styles.tdProject}>{southCounts[status] + northCounts[status]}</td>
                    <td className={styles.tdType}>
                      <span className={styles.statusWithIcon}>
                        <span className={styles.statusIcon}>{HANDOVER_ICONS[status] || '•'}</span>
                        {status}
                      </span>
                    </td>
                    <td className={styles.tdTotal}>{northCounts[status]}</td>
                  </tr>
                );
              })}
            </tbody>
            <tfoot>
              <tr className={styles.totalRow}>
                <td className={styles.tdTotal}>
                  {handoverStatuses.reduce(function(sum, s) { return sum + southCounts[s]; }, 0)}
                </td>
                <td className={styles.tdType}>{'סה"כ'}</td>
                <td className={styles.tdProject}>
                  {handoverStatuses.reduce(function(sum, s) { return sum + southCounts[s] + northCounts[s]; }, 0)}
                </td>
                <td className={styles.tdType}>{'סה"כ'}</td>
                <td className={styles.tdTotal}>
                  {handoverStatuses.reduce(function(sum, s) { return sum + northCounts[s]; }, 0)}
                </td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>
    );
  }

  private _buildTypeBreakdownRows(apts: IApartment[], saleStatuses: string[]): {
    rows: Array<{ label: string; counts: Record<string, number>; isSubtotal?: boolean }>;
  } {
    const standards = ['סטנדרט', 'פרימיום', 'פנטהאוס'];
    const rows: Array<{ label: string; counts: Record<string, number>; isSubtotal?: boolean }> = [];

    standards.forEach(function(std) {
      var subtotalCounts: Record<string, number> = { _total: 0 };
      saleStatuses.forEach(function(s) { subtotalCounts[s] = 0; });

      ROOM_ORDER.forEach(function(rooms) {
        var filtered = apts.filter(function(a) { return a.rooms === rooms && a.standard === std; });
        if (filtered.length === 0) return;

        var rowCounts: Record<string, number> = { _total: filtered.length };
        saleStatuses.forEach(function(s) {
          rowCounts[s] = filtered.filter(function(a) { return a.saleStatus === s; }).length;
        });

        rows.push({ label: rooms + ' חד\' ' + std, counts: rowCounts });

        subtotalCounts._total += rowCounts._total;
        saleStatuses.forEach(function(s) { subtotalCounts[s] += rowCounts[s]; });
      });

      if (subtotalCounts._total > 0) {
        rows.push({ label: 'סה"כ ' + std, counts: subtotalCounts, isSubtotal: true });
      }
    });

    return { rows: rows };
  }

  private _renderTypeBreakdown(apartments: IApartment[]): React.ReactElement {
    const divideMode = this._getEffectiveDivideMode();
    const nonPublic = apartments.filter(function(a) { return !a.isPublicUnit; });
    const saleStatuses = this._hasSaleStatus() ? this._getSaleStatuses() : [];
    const colCount = saleStatuses.length + 1; // +1 for total

    if (divideMode !== 'Buildings') {
      return this._renderSimpleTypeBreakdown(nonPublic);
    }

    const towers = this._groupByTower(nonPublic);
    const southRows = this._buildTypeBreakdownRows(towers.south, saleStatuses).rows;
    const northRows = this._buildTypeBreakdownRows(towers.north, saleStatuses).rows;

    // Merge rows by label
    const allLabels: string[] = [];
    const labelSet: Record<string, boolean> = {};
    var allSrc = southRows.concat(northRows);
    allSrc.forEach(function(r) {
      if (!labelSet[r.label]) { labelSet[r.label] = true; allLabels.push(r.label); }
    });
    var southMap: Record<string, Record<string, number>> = {};
    southRows.forEach(function(r) { southMap[r.label] = r.counts; });
    var northMap: Record<string, Record<string, number>> = {};
    northRows.forEach(function(r) { northMap[r.label] = r.counts; });

    var emptyRow: Record<string, number> = { _total: 0 };
    saleStatuses.forEach(function(s) { emptyRow[s] = 0; });

    // Grand totals from subtotal rows
    var grandSouth: Record<string, number> = { _total: 0 };
    var grandNorth: Record<string, number> = { _total: 0 };
    saleStatuses.forEach(function(s) { grandSouth[s] = 0; grandNorth[s] = 0; });
    southRows.filter(function(r) { return !!r.isSubtotal; }).forEach(function(r) {
      grandSouth._total += r.counts._total;
      saleStatuses.forEach(function(s) { grandSouth[s] += (r.counts[s] || 0); });
    });
    northRows.filter(function(r) { return !!r.isSubtotal; }).forEach(function(r) {
      grandNorth._total += r.counts._total;
      saleStatuses.forEach(function(s) { grandNorth[s] += (r.counts[s] || 0); });
    });

    return (
      <div className={styles.summarySection}>
        <h3 className={styles.summaryTitle}>פירוט מלאי לפי סוג</h3>
        <div className={styles.summaryTableWrapper}>
          <table className={styles.summaryTable}>
            <thead>
              <tr>
                <th rowSpan={2} className={styles.thType}>טיפוס</th>
                <th colSpan={colCount} className={styles.thSouth}>מגדל דרומי</th>
                <th rowSpan={2} className={styles.thProject}>{'סה"כ'}</th>
                <th colSpan={colCount} className={styles.thNorth}>מגדל צפוני</th>
              </tr>
              <tr>
                {saleStatuses.map(function(s) { return <th key={s} className={styles.thTotal}>{s}</th>; })}
                <th className={styles.thTotal}>{'סה"כ'}</th>
                {saleStatuses.map(function(s) { return <th key={s} className={styles.thTotal}>{s}</th>; })}
                <th className={styles.thTotal}>{'סה"כ'}</th>
              </tr>
            </thead>
            <tbody>
              {allLabels.map(function(label, idx) {
                var sr = southMap[label] || emptyRow;
                var nr = northMap[label] || emptyRow;
                var isSubtotal = (southRows.concat(northRows)).some(function(r) { return r.label === label && r.isSubtotal; });
                return (
                  <tr key={idx} className={isSubtotal ? styles.totalRow : ''}>
                    <td className={styles.tdType}>{label}</td>
                    {saleStatuses.map(function(s) { return <td key={s} className={styles.tdTotal}>{sr[s] || ''}</td>; })}
                    <td className={styles.tdTotal}>{sr._total || 0}</td>
                    <td className={styles.tdProject}>{(sr._total || 0) + (nr._total || 0)}</td>
                    {saleStatuses.map(function(s) { return <td key={s} className={styles.tdTotal}>{nr[s] || ''}</td>; })}
                    <td className={styles.tdTotal}>{nr._total || 0}</td>
                  </tr>
                );
              })}
            </tbody>
            <tfoot>
              <tr className={styles.totalRow}>
                <td className={styles.tdType}>{'סה"כ כללי'}</td>
                {saleStatuses.map(function(s) { return <td key={s} className={styles.tdTotal}>{grandSouth[s] || 0}</td>; })}
                <td className={styles.tdTotal}>{grandSouth._total || 0}</td>
                <td className={styles.tdProject}>{(grandSouth._total || 0) + (grandNorth._total || 0)}</td>
                {saleStatuses.map(function(s) { return <td key={s} className={styles.tdTotal}>{grandNorth[s] || 0}</td>; })}
                <td className={styles.tdTotal}>{grandNorth._total || 0}</td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>
    );
  }

  private _renderSimpleTypeBreakdown(nonPublic: IApartment[]): React.ReactElement {
    const saleStatuses = this._hasSaleStatus() ? this._getSaleStatuses() : [];
    const { rows } = this._buildTypeBreakdownRows(nonPublic, saleStatuses);

    var emptyRow: Record<string, number> = { _total: 0 };
    saleStatuses.forEach(function(s) { emptyRow[s] = 0; });

    var grandTotals: Record<string, number> = { _total: 0 };
    saleStatuses.forEach(function(s) { grandTotals[s] = 0; });
    rows.filter(function(r) { return !!r.isSubtotal; }).forEach(function(r) {
      grandTotals._total += r.counts._total;
      saleStatuses.forEach(function(s) { grandTotals[s] += (r.counts[s] || 0); });
    });

    return (
      <div className={styles.summarySection}>
        <h3 className={styles.summaryTitle}>פירוט מלאי לפי סוג</h3>
        <div className={styles.summaryTableWrapper}>
          <table className={styles.summaryTable}>
            <thead>
              <tr>
                <th className={styles.thType}>טיפוס</th>
                {saleStatuses.map(function(s) { return <th key={s} className={styles.thTotal}>{s}</th>; })}
                <th className={styles.thTotal}>{'סה"כ'}</th>
              </tr>
            </thead>
            <tbody>
              {rows.map(function(row, idx) {
                return (
                  <tr key={idx} className={row.isSubtotal ? styles.totalRow : ''}>
                    <td className={styles.tdType}>{row.label}</td>
                    {saleStatuses.map(function(s) { return <td key={s} className={styles.tdTotal}>{row.counts[s] || ''}</td>; })}
                    <td className={styles.tdTotal}>{row.counts._total || 0}</td>
                  </tr>
                );
              })}
            </tbody>
            <tfoot>
              <tr className={styles.totalRow}>
                <td className={styles.tdType}>{'סה"כ כללי'}</td>
                {saleStatuses.map(function(s) { return <td key={s} className={styles.tdTotal}>{grandTotals[s] || 0}</td>; })}
                <td className={styles.tdTotal}>{grandTotals._total || 0}</td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>
    );
  }

  private _getGlobalFloorRange(apartments: IApartment[]): { min: number; max: number } {
    let min = Infinity;
    let max = -Infinity;
    apartments.forEach(apt => {
      if (apt.floor > 0) {
        if (apt.floor < min) min = apt.floor;
        if (apt.floor > max) max = apt.floor;
      }
    });
    return { min: min === Infinity ? 1 : min, max: max === -Infinity ? 1 : max };
  }

  private _renderTower(towerApartments: IApartment[], towerName: string, globalMin: number, globalMax: number): React.ReactElement {
    const floorsMap = this._groupByFloor(towerApartments);
    const floorCount = floorsMap.size;

    // Fill gaps: from globalMax down to globalMin, include missing floors as empty
    const allFloors: number[] = [];
    for (let f = globalMax; f >= globalMin; f--) {
      allFloors.push(f);
    }

    return (
      <div className={styles.towerWrapper}>
        <div className={styles.towerHeader}>
          <Icon iconName="CityNext2" className={styles.towerIcon} />
          <span className={styles.towerName}>{towerName}</span>
          <div className={styles.towerStats}>
            <span className={styles.towerStat}>{towerApartments.filter(a => !a.isPublicUnit).length} דירות</span>
            <span className={styles.towerStat}>{floorCount} קומות</span>
          </div>
        </div>
        <div className={styles.buildingContainer}>
          <div className={styles.roof} />
          {allFloors.map((floorNum: number) => {
            const floorApartments = floorsMap.get(floorNum);
            const isEmpty = !floorApartments || floorApartments.length === 0;

            return (
              <div key={floorNum} className={`${styles.floor}${isEmpty ? ` ${styles.emptyFloor}` : ''}`}>
                <span className={styles.floorLabel}>{floorNum}</span>
                <div className={styles.floorApartments}>
                  {!isEmpty && floorApartments!.map((apt: IApartment) => {
                    if (apt.isPublicUnit) {
                      const puColor = this.props.publicUnitColors[apt.publicUnitType] || '#78909c';
                      return (
                        <div
                          key={apt.id}
                          className={styles.publicUnit}
                          style={{ flex: apt.spaceUnits, backgroundColor: puColor }}
                          onClick={() => this._onApartmentClick(apt)}
                          title={`${apt.title} (${apt.publicUnitType})`}
                        >
                          <span className={styles.publicUnitName}>{apt.title}</span>
                        </div>
                      );
                    }
                    const color = this._getApartmentColor(apt);
                    const outline = this._getFinishOutline(apt);
                    const hasHandover = this._hasHandoverStatus() && !!apt.handoverStatus;
                    const handoverIcon = hasHandover ? (HANDOVER_ICONS[apt.handoverStatus] || '•') : undefined;
                    return (
                      <div
                        key={apt.id}
                        className={`${styles.apartment}${hasHandover ? ` ${styles.hasHandover}` : ''}`}
                        style={{ backgroundColor: color, outline, flex: apt.spaceUnits }}
                        onClick={() => this._onApartmentClick(apt)}
                        title={this._buildTooltip(apt)}
                      >
                        {handoverIcon && (
                          <span className={styles.handoverIcon}>{handoverIcon}</span>
                        )}
                        <span className={styles.apartmentNumber}>{apt.apartmentNumber}</span>
                        {this._hasField('ApartmentType') && apt.apartmentType && (
                          <span className={styles.apartmentType}>{apt.apartmentType}</span>
                        )}
                      </div>
                    );
                  })}
                </div>
              </div>
            );
          })}
        </div>
      </div>
    );
  }

  private _sortByDirection(apartments: IApartment[]): IApartment[] {
    return [...apartments].sort((a, b) => {
      const idxA = DIRECTION_ORDER.indexOf(a.direction);
      const idxB = DIRECTION_ORDER.indexOf(b.direction);
      // Known directions first (by order), unknown at the end
      const orderA = idxA >= 0 ? idxA : DIRECTION_ORDER.length;
      const orderB = idxB >= 0 ? idxB : DIRECTION_ORDER.length;
      if (orderA !== orderB) return orderA - orderB;
      return a.apartmentNumber - b.apartmentNumber;
    });
  }

  private _renderDirectionsBuilding(apartments: IApartment[], globalMin: number, globalMax: number): React.ReactElement {
    const nonPublic = apartments.filter(a => !a.isPublicUnit);
    const floorsMap = this._groupByFloor(nonPublic);
    const floorCount = floorsMap.size;

    // Detect which directions exist in data
    const activeDirections = DIRECTION_ORDER.filter(d =>
      nonPublic.some(a => a.direction === d)
    );
    // Also add unknown directions
    const unknownDirs = new Set<string>();
    nonPublic.forEach(a => {
      if (a.direction && DIRECTION_ORDER.indexOf(a.direction) === -1) {
        unknownDirs.add(a.direction);
      }
    });
    const allDirections = [...activeDirections, ...Array.from(unknownDirs)];

    const allFloors: number[] = [];
    for (let f = globalMax; f >= globalMin; f--) {
      allFloors.push(f);
    }

    return (
      <div className={styles.towerWrapper}>
        <div className={styles.towerHeader}>
          <Icon iconName="CityNext2" className={styles.towerIcon} />
          <span className={styles.towerName}>תצוגת כיוונים</span>
          <div className={styles.towerStats}>
            <span className={styles.towerStat}>{nonPublic.length} דירות</span>
            <span className={styles.towerStat}>{floorCount} קומות</span>
          </div>
        </div>
        {allDirections.length > 0 && (
          <div className={styles.directionHeaders}>
            <span className={styles.floorLabel} />
            {allDirections.map((dir: string) => (
              <span key={dir} className={styles.directionLabel}>{dir}</span>
            ))}
          </div>
        )}
        <div className={styles.buildingContainer}>
          <div className={styles.roof} />
          {allFloors.map((floorNum: number) => {
            const floorApartments = floorsMap.get(floorNum);
            const isEmpty = !floorApartments || floorApartments.length === 0;
            const sorted = isEmpty ? [] : this._sortByDirection(floorApartments!);

            return (
              <div key={floorNum} className={`${styles.floor}${isEmpty ? ` ${styles.emptyFloor}` : ''}`}>
                <span className={styles.floorLabel}>{floorNum}</span>
                <div className={styles.floorApartments}>
                  {sorted.map((apt: IApartment) => {
                    const color = this._getApartmentColor(apt);
                    const outline = this._getFinishOutline(apt);
                    const hasHandover = this._hasHandoverStatus() && !!apt.handoverStatus;
                    const handoverIcon = hasHandover ? (HANDOVER_ICONS[apt.handoverStatus] || '•') : undefined;
                    return (
                      <div
                        key={apt.id}
                        className={`${styles.apartment}${hasHandover ? ` ${styles.hasHandover}` : ''}`}
                        style={{ backgroundColor: color, outline }}
                        onClick={() => this._onApartmentClick(apt)}
                        title={this._buildTooltip(apt)}
                      >
                        {handoverIcon && (
                          <span className={styles.handoverIcon}>{handoverIcon}</span>
                        )}
                        <span className={styles.apartmentNumber}>{apt.apartmentNumber}</span>
                        {this._hasField('ApartmentType') && apt.apartmentType && (
                          <span className={styles.apartmentType}>{apt.apartmentType}</span>
                        )}
                      </div>
                    );
                  })}
                </div>
              </div>
            );
          })}
        </div>
      </div>
    );
  }

  private _renderMiddle(middleItems: IApartment[], globalMin: number, globalMax: number): React.ReactElement {
    const floorsMap = this._groupByFloor(middleItems);

    const allFloors: number[] = [];
    for (let f = globalMax; f >= globalMin; f--) {
      allFloors.push(f);
    }

    return (
      <div className={styles.middleColumn}>
        <div className={styles.middleHeader} />
        <div className={styles.middleBody}>
          <div className={styles.middleRoofSpacer} />
          {allFloors.map((floorNum: number) => {
            const items = floorsMap.get(floorNum);
            const hasItems = items && items.length > 0;

            if (!hasItems) {
              return <div key={floorNum} className={styles.middleFloorEmpty} />;
            }

            return (
              <div key={floorNum} className={styles.middleFloor}>
                {items!.map((apt: IApartment) => {
                  const puColor = this.props.publicUnitColors[apt.publicUnitType] || '#78909c';
                  return (
                    <div
                      key={apt.id}
                      className={styles.middleUnit}
                      style={{ backgroundColor: puColor }}
                      title={`${apt.title} (${apt.publicUnitType})`}
                    >
                      <span className={styles.publicUnitName}>{apt.title}</span>
                    </div>
                  );
                })}
              </div>
            );
          })}
        </div>
      </div>
    );
  }

  /** Effective divide mode — falls back to 'none' if Tower field is missing */
  private _getEffectiveDivideMode(): DivideMode {
    const { divideMode } = this.state;
    if (divideMode === 'Buildings' && !this._hasField('Tower')) return 'none';
    if (divideMode === 'Directions' && !this._hasField('Direction')) return 'none';
    return divideMode;
  }

  public render(): React.ReactElement<IHandoverManagmentProps> {
    const { apartments, lists, selectedList, loading, error, activeTab, selectedApartment } = this.state;
    const divideMode = this._getEffectiveDivideMode();
    const towers = this._groupByTower(apartments);
    const hasTowerData = towers.south.length > 0 || towers.north.length > 0;
    const hasMiddle = towers.middle.length > 0;
    const floorRange = this._getGlobalFloorRange(apartments);
    const towerTabLabel = divideMode === 'Directions' ? 'כיוונים' : divideMode === 'Buildings' ? 'מגדלים' : 'בניין';

    return (
      <div className={styles.handoverManagment}>
        <div className={styles.headerCard}>
          <div className={styles.headerTop}>
            <Icon iconName="CityNext" className={styles.headerIcon} />
            <h2 className={styles.title}>תצוגת בניין - מסירות</h2>
          </div>
          <div className={styles.headerControls}>
            <div className={styles.comboWrapper}>
              <label className={styles.comboLabel}>בחירת בניין</label>
              <ComboBox
                className={styles.combo}
                placeholder="הקלד לחיפוש בניין..."
                options={lists}
                selectedKey={selectedList}
                onChange={this._onListChange}
                autoComplete="on"
                allowFreeform={true}
              />
            </div>
            {selectedList && !loading && (
              <div className={styles.headerStats}>
                <div className={styles.statItem}>
                  <span className={styles.statValue}>{apartments.filter(function(a) { return !a.isPublicUnit; }).length}</span>
                  <span className={styles.statLabel}>דירות</span>
                </div>
              </div>
            )}
          </div>
        </div>

        {loading && (
          <div className={styles.loading}>
            <Spinner size={SpinnerSize.large} label="טוען נתונים..." />
          </div>
        )}

        {error && <div className={styles.error}>{error}</div>}

        {!loading && !error && apartments.length > 0 && (
          <>
            <div className={styles.tabs}>
              <button
                className={`${styles.tab}${activeTab === 'towers' ? ` ${styles.tabActive}` : ''}`}
                onClick={() => this.setState({ activeTab: 'towers' })}
              >
                <Icon iconName="CityNext2" className={styles.tabIcon} />
                {towerTabLabel}
              </button>
              <button
                className={`${styles.tab}${activeTab === 'summary' ? ` ${styles.tabActive}` : ''}`}
                onClick={() => this.setState({ activeTab: 'summary' })}
              >
                <Icon iconName="Table" className={styles.tabIcon} />
                סיכום מלאי דירות
              </button>
              {this._hasHandoverStatus() && (
                <button
                  className={`${styles.tab}${activeTab === 'handoverStatus' ? ` ${styles.tabActive}` : ''}`}
                  onClick={() => this.setState({ activeTab: 'handoverStatus' })}
                >
                  <Icon iconName="TaskManager" className={styles.tabIcon} />
                  סטטוס מסירות
                </button>
              )}
              <button
                className={`${styles.tab}${activeTab === 'typeBreakdown' ? ` ${styles.tabActive}` : ''}`}
                onClick={() => this.setState({ activeTab: 'typeBreakdown' })}
              >
                <Icon iconName="StackedBarChart" className={styles.tabIcon} />
                פירוט לפי סוג
              </button>
            </div>

            {activeTab === 'towers' && (
              <>
                {this._hasSaleStatus() && (
                  <div className={styles.legend}>
                    <span className={styles.legendTitle}>סטטוס מכירה:</span>
                    {this._getSaleStatuses().map((status: string) => (
                      <div key={status} className={styles.legendItem}>
                        <div className={styles.legendColor} style={{ backgroundColor: this.props.saleColors[status] || '#BDBDBD' }} />
                        <span>{status}</span>
                      </div>
                    ))}
                  </div>
                )}
                {this._hasFinishStatus() && (
                  <div className={styles.legend}>
                    <span className={styles.legendTitle}>סטטוס גמר:</span>
                    {this._getFinishStatuses().map((status: string) => (
                      <div key={status} className={styles.legendItem}>
                        <div className={styles.legendColor} style={{ border: `3px solid ${this.props.finishColors[status] || '#999'}`, backgroundColor: 'transparent' }} />
                        <span>{status}</span>
                      </div>
                    ))}
                  </div>
                )}
                {this._hasHandoverStatus() && (
                  <div className={styles.legend}>
                    <span className={styles.legendTitle}>סטטוס מסירה:</span>
                    {this._getHandoverStatuses().map((status: string) => (
                      <div key={status} className={styles.legendItem}>
                        <span className={styles.legendIcon}>{HANDOVER_ICONS[status] || '•'}</span>
                        <span>{status}</span>
                      </div>
                    ))}
                  </div>
                )}

                {divideMode === 'Buildings' ? (
                  <>
                    {hasTowerData ? (
                      <div className={styles.towersContainer}>
                        {towers.south.length > 0 && this._renderTower(towers.south, 'מגדל דרומי', floorRange.min, floorRange.max)}
                        {hasMiddle && this._renderMiddle(towers.middle, floorRange.min, floorRange.max)}
                        {towers.north.length > 0 && this._renderTower(towers.north, 'מגדל צפוני', floorRange.min, floorRange.max)}
                      </div>
                    ) : (
                      <div className={styles.towersContainer}>
                        {this._renderTower(apartments, 'כל הדירות', floorRange.min, floorRange.max)}
                      </div>
                    )}
                    {towers.unknown.length > 0 && hasTowerData && (
                      <div className={styles.unknownTower}>
                        <span>{towers.unknown.length} דירות ללא שיוך מגדל</span>
                      </div>
                    )}
                  </>
                ) : divideMode === 'Directions' ? (
                  <div className={styles.towersContainer}>
                    {this._renderDirectionsBuilding(apartments, floorRange.min, floorRange.max)}
                  </div>
                ) : (
                  <div className={styles.towersContainer}>
                    {this._renderTower(apartments.filter(a => !a.isPublicUnit), 'בניין', floorRange.min, floorRange.max)}
                  </div>
                )}
              </>
            )}

            {activeTab === 'summary' && this._renderSummaryTable(apartments)}

            {activeTab === 'handoverStatus' && this._renderHandoverStatus(apartments)}

            {activeTab === 'typeBreakdown' && this._renderTypeBreakdown(apartments)}
          </>
        )}

        {!loading && !error && apartments.length === 0 && selectedList && (
          <div className={styles.loading}>לא נמצאו דירות ברשימה זו</div>
        )}

        {selectedApartment && (
          <ApartmentDetailsModal
            apartment={selectedApartment}
            service={this._service}
            listName={selectedList}
            statusConfig={this.state.statusConfig}
            availableFields={this.state.availableFields}
            onDismiss={this._onModalDismiss}
          />
        )}

      </div>
    );
  }
}
