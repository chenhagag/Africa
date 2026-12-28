import * as React from 'react';
import styles from './HandoverManagment.module.scss';
import { BuildingService, IFieldInfo, ISpecFile, UserRole, IStatusConfig } from '../services/BuildingService';
import { Icon } from '@fluentui/react/lib/Icon';
import { Spinner, SpinnerSize } from '@fluentui/react/lib/Spinner';
import { DatePicker } from '@fluentui/react/lib/DatePicker';
import { DayOfWeek } from '@fluentui/react/lib/Calendar';
import type { IApartment } from './IHandoverManagmentProps';

function pad2(n: number): string { return n < 10 ? '0' + n : '' + n; }

const HE_DAY_NAMES = ['א', 'ב', 'ג', 'ד', 'ה', 'ו', 'ש'];
const HE_MONTH_NAMES = ['ינואר', 'פברואר', 'מרץ', 'אפריל', 'מאי', 'יוני', 'יולי', 'אוגוסט', 'ספטמבר', 'אוקטובר', 'נובמבר', 'דצמבר'];
const HE_SHORT_MONTH_NAMES = ['ינו', 'פבר', 'מרץ', 'אפר', 'מאי', 'יונ', 'יול', 'אוג', 'ספט', 'אוק', 'נוב', 'דצמ'];

const HE_DATE_STRINGS = {
  months: HE_MONTH_NAMES,
  shortMonths: HE_SHORT_MONTH_NAMES,
  days: ['ראשון', 'שני', 'שלישי', 'רביעי', 'חמישי', 'שישי', 'שבת'],
  shortDays: HE_DAY_NAMES,
  goToToday: 'היום',
  prevMonthAriaLabel: 'חודש קודם',
  nextMonthAriaLabel: 'חודש הבא',
  prevYearAriaLabel: 'שנה קודמת',
  nextYearAriaLabel: 'שנה הבאה'
};

type ViewKey = 'general' | 'sales' | 'handover' | 'specs';

interface IViewConfig {
  key: ViewKey;
  label: string;
  icon: string;
  defaultFields: string[];
}

const VIEW_CONFIGS: IViewConfig[] = [
  {
    key: 'general',
    label: 'כללי',
    icon: 'Info',
    defaultFields: ['msrAppNum', 'Floor', 'Tower', 'ApartmentType', 'Rooms', 'msrAppStatus', 'msrCntrctDlvryDate']
  },
  {
    key: 'sales',
    label: 'מכירה ורוכש',
    icon: 'Money',
    defaultFields: ['msrNames', 'msrOwner', 'msrID_Passport', 'msPrkngRoof', 'msrPrkngOpen', 'msrMahsan', 'msrPwrAttrny', 'msrNotarialPOA']
  },
  {
    key: 'handover',
    label: 'מסירה וגמר',
    icon: 'TaskManager',
    defaultFields: ['msrAppStatus', 'FinishStatus', 'msrSprvsr1', 'HandoverStatus', 'msrCntrctDlvryDate', 'msrGraceDays', 'msrSprvsrApproval', 'msrYsmAprvl', 'msrRemarks1', 'msrDlvryDate']
  },
  {
    key: 'specs',
    label: 'מפרטים ותכניות',
    icon: 'Documentation',
    defaultFields: []
  }
];

// Fields to exclude from "add columns" picker (internal SP fields)
const EXCLUDED_FIELDS = new Set([
  'ContentType', 'ContentTypeId', '_ModerationComments', '_ModerationStatus',
  'FileSystemObjectType', 'ServerRedirectedEmbedUri', 'ServerRedirectedEmbedUrl',
  'ComplianceAssetId', 'OData__UIVersionString', 'GUID', 'Attachments',
  'AuthorId', 'EditorId', 'OData__ColorTag', 'AppAuthorId', 'AppEditorId',
  'ID', 'Id'
]);

// Map field internal names to status config categories
const STATUS_FIELD_MAP: Record<string, keyof IStatusConfig> = {
  'msrAppStatus': 'sale',
  'HandoverStatus': 'handover',
  'FinishStatus': 'finish'
};

// Hebrew labels for fields whose SP Title is in English
const FIELD_HEBREW_LABELS: Record<string, string> = {
  'Floor': 'קומה',
  'Tower': 'מגדל',
  'ApartmentType': 'טיפוס דירה',
  'Rooms': 'חדרים',
  'Standard': 'סטנדרט',
  'ShadowNumber': 'מספר צל',
  'HandoverStatus': 'סטטוס מסירה',
  'FinishStatus': 'סטטוס גמר',
  'SpaceUnits': 'יחידות שטח',
  'PublicUnitType': 'סוג יחידה ציבורית',
  'Direction': 'כיוון',
  'Title': 'כותרת',
  'msrAppStatus': 'סטטוס מכירה',
  'msrGraceDays': 'גרייס'
};

interface IApartmentDetailsModalProps {
  apartment: IApartment;
  service: BuildingService;
  listName: string;
  buildingName: string;
  statusConfig: IStatusConfig;
  availableFields: Set<string>;
  onDismiss: () => void;
}

interface IApartmentDetailsModalState {
  activeView: ViewKey;
  itemData: Record<string, unknown> | null;
  listFields: IFieldInfo[];
  loading: boolean;
  error: string;
  viewFields: Record<ViewKey, string[]>;
  showFieldPicker: boolean;
  approved: boolean;
  specFiles: ISpecFile[];
  specsLoading: boolean;
  editingField: string | null;
  editValue: string;
  saving: boolean;
  saveError: string;
  userRole: UserRole;
  uploadingType: string;
  uploadSuccess: string;
  inspectorFiles: ISpecFile[];
  inspectorFilesLoading: boolean;
}

export default class ApartmentDetailsModal extends React.Component<IApartmentDetailsModalProps, IApartmentDetailsModalState> {
  private _fileInputInspectionRef = React.createRef<HTMLInputElement>();
  private _fileInputProtocolRef = React.createRef<HTMLInputElement>();

  constructor(props: IApartmentDetailsModalProps) {
    super(props);

    const viewFields: Record<ViewKey, string[]> = {} as Record<ViewKey, string[]>;
    VIEW_CONFIGS.forEach(v => {
      viewFields[v.key] = [...v.defaultFields];
    });

    this.state = {
      activeView: 'general',
      itemData: null,
      listFields: [],
      loading: true,
      error: '',
      viewFields,
      showFieldPicker: false,
      approved: false,
      specFiles: [],
      specsLoading: false,
      editingField: null,
      editValue: '',
      saving: false,
      saveError: '',
      userRole: 'viewer',
      uploadingType: '',
      uploadSuccess: '',
      inspectorFiles: [],
      inspectorFilesLoading: false
    };
  }

  public componentDidMount(): void {
    const { service, listName, apartment } = this.props;

    Promise.all([
      service.getItemAllFields(listName, apartment.id),
      service.getListFields(listName),
      service.getViewConfig(listName),
      service.getUserRole(listName)
    ])
      .then(([itemData, listFields, savedConfig, userRole]) => {
        // Merge saved view config with defaults
        const viewFields = { ...this.state.viewFields };
        (Object.keys(savedConfig) as ViewKey[]).forEach(key => {
          if (savedConfig[key] && savedConfig[key].length > 0) {
            viewFields[key] = savedConfig[key];
          }
        });

        const approved = !!(itemData as Record<string, unknown>).msrSprvsrApproval;
        this.setState({ itemData, listFields, viewFields, userRole, approved, loading: false });

        // Load spec files by building (listName) + model (ApartmentType)
        const model = String((itemData as Record<string, unknown>).ApartmentType || apartment.apartmentType || '');
        if (model) {
          this.setState({ specsLoading: true });
          service.getSpecFiles(listName, model)
            .then(specFiles => this.setState({ specFiles, specsLoading: false }))
            .catch(() => this.setState({ specsLoading: false }));
        }

        // Load inspector files for this apartment
        this._loadInspectorFiles();
      })
      .catch(err => {
        this.setState({ error: `שגיאה בטעינת נתונים: ${err.message}`, loading: false });
      });
  }

  private _getFieldDisplayName(internalName: string): string {
    // Prefer Hebrew label map, then SP field Title, then internal name
    if (FIELD_HEBREW_LABELS[internalName]) return FIELD_HEBREW_LABELS[internalName];
    const field = this.state.listFields.find(f => f.InternalName === internalName);
    return field ? field.Title : internalName;
  }

  private _formatFieldValue(value: unknown): string {
    if (value === null || value === undefined || value === '') return '—';
    if (typeof value === 'boolean') return value ? 'כן' : 'לא';
    if (typeof value === 'object') return JSON.stringify(value);
    // Format ISO dates nicely: 2026-01-15T00:00:00Z → 15/01/2026
    var str = String(value);
    if (/^\d{4}-\d{2}-\d{2}T/.test(str)) {
      var parts = str.substring(0, 10).split('-');
      return parts[2] + '/' + parts[1] + '/' + parts[0];
    }
    return str;
  }

  private _getAvailableFields(): IFieldInfo[] {
    const { listFields, viewFields, activeView } = this.state;
    const currentFields = new Set(viewFields[activeView]);
    return listFields.filter(f =>
      !currentFields.has(f.InternalName) &&
      !EXCLUDED_FIELDS.has(f.InternalName)
    );
  }

  private _addField(internalName: string): void {
    const { viewFields, activeView } = this.state;
    const updated = { ...viewFields };
    updated[activeView] = [...updated[activeView], internalName];
    this.setState({ viewFields: updated, showFieldPicker: false });
    this.props.service.saveViewConfig(this.props.listName, activeView, updated[activeView]).catch(() => { /* silent */ });
  }

  private _removeField(internalName: string): void {
    const { viewFields, activeView } = this.state;
    const updated = { ...viewFields };
    updated[activeView] = updated[activeView].filter(f => f !== internalName);
    this.setState({ viewFields: updated });
    this.props.service.saveViewConfig(this.props.listName, activeView, updated[activeView]).catch(() => { /* silent */ });
  }

  private _getStatusOptions(fieldName: string): string[] | null {
    const category = STATUS_FIELD_MAP[fieldName];
    if (!category) return null;
    const options = this.props.statusConfig[category];
    return options && options.length > 0 ? options : null;
  }

  private _isDateField(fieldName: string): boolean {
    var field = this.state.listFields.find(function(f) { return f.InternalName === fieldName; });
    return !!field && field.TypeAsString === 'DateTime';
  }

  private _toDateInputValue(value: unknown): string {
    if (!value) return '';
    var str = String(value);
    // ISO format: 2026-01-15T00:00:00Z → 2026-01-15
    if (str.length >= 10) return str.substring(0, 10);
    return str;
  }

  private _startEdit(fieldName: string): void {
    var currentValue = this.state.itemData ? this.state.itemData[fieldName] : '';
    var editValue = '';
    if (currentValue !== null && currentValue !== undefined) {
      editValue = this._isDateField(fieldName) ? this._toDateInputValue(currentValue) : String(currentValue);
    }
    this.setState({
      editingField: fieldName,
      editValue: editValue,
      saveError: ''
    });
  }

  private _cancelEdit(): void {
    this.setState({ editingField: null, editValue: '', saveError: '' });
  }

  private _saveEdit(): void {
    const { editingField, editValue, itemData } = this.state;
    if (!editingField || !itemData) return;

    const { service, listName, apartment } = this.props;
    this.setState({ saving: true, saveError: '' });

    // Convert date value to ISO for SharePoint
    var saveValue: unknown = editValue;
    if (this._isDateField(editingField) && editValue) {
      saveValue = editValue + 'T00:00:00Z';
    } else if (this._isDateField(editingField) && !editValue) {
      saveValue = null;
    }

    var fieldDisplayName = this._getFieldDisplayName(editingField);

    service.updateItemField(listName, apartment.id, editingField, saveValue)
      .then(() => {
        const updatedData = { ...itemData };
        updatedData[editingField] = saveValue;
        this.setState({
          itemData: updatedData,
          editingField: null,
          editValue: '',
          saving: false,
          saveError: ''
        });
      })
      .catch(err => {
        this.setState({
          saveError: 'שגיאה בהזנת נתונים בעמודה "' + fieldDisplayName + '": ' + (err.message || 'שגיאה לא ידועה'),
          saving: false
        });
      });
  }

  private _onEditKeyDown = (e: React.KeyboardEvent<HTMLInputElement>): void => {
    if (e.key === 'Enter') {
      this._saveEdit();
    } else if (e.key === 'Escape') {
      this._cancelEdit();
    }
  }

  private _loadInspectorFiles(): void {
    const { service, buildingName, apartment } = this.props;
    this.setState({ inspectorFilesLoading: true });
    service.getInspectorFiles(buildingName, String(apartment.apartmentNumber))
      .then(inspectorFiles => this.setState({ inspectorFiles, inspectorFilesLoading: false }))
      .catch(() => this.setState({ inspectorFilesLoading: false }));
  }

  private _onUploadClick = (docType: string): void => {
    const ref = docType === 'ביקורת' ? this._fileInputInspectionRef : this._fileInputProtocolRef;
    if (ref.current) ref.current.click();
  }

  private _getBuildingDiv(): string {
    const { apartment, buildingName } = this.props;
    // Multi-building (sourceList differs from project name): use sourceList as division
    if (apartment.sourceList && apartment.sourceList !== buildingName) {
      return apartment.sourceList;
    }
    // Tower-based division: use tower name
    if (apartment.tower) {
      return apartment.tower;
    }
    return '';
  }

  private _onFileSelected = (docType: string, e: React.ChangeEvent<HTMLInputElement>): void => {
    const file = e.target.files && e.target.files[0];
    if (!file) return;

    const { service, buildingName, apartment } = this.props;
    const buildingDiv = this._getBuildingDiv();
    this.setState({ uploadingType: docType, uploadSuccess: '', error: '' });

    service.uploadInspectorFile(buildingName, String(apartment.apartmentNumber), file, docType, buildingDiv)
      .then(() => {
        this.setState({ uploadingType: '', uploadSuccess: `הקובץ "${file.name}" הועלה בהצלחה` });
        const ref = docType === 'ביקורת' ? this._fileInputInspectionRef : this._fileInputProtocolRef;
        if (ref.current) ref.current.value = '';
        this._loadInspectorFiles();
      })
      .catch(err => {
        this.setState({ uploadingType: '', error: `שגיאה בהעלאת קובץ: ${err.message}` });
        const ref = docType === 'ביקורת' ? this._fileInputInspectionRef : this._fileInputProtocolRef;
        if (ref.current) ref.current.value = '';
      });
  }

  private _getFileIcon(fileName: string): string {
    const ext = fileName.split('.').pop()?.toLowerCase() || '';
    if (ext === 'pdf') return 'PDF';
    if (ext === 'doc' || ext === 'docx') return 'WordDocument';
    if (ext === 'xls' || ext === 'xlsx') return 'ExcelDocument';
    if (ext === 'png' || ext === 'jpg' || ext === 'jpeg' || ext === 'gif' || ext === 'bmp') return 'FileImage';
    if (ext === 'dwg' || ext === 'dxf') return 'Design';
    return 'Page';
  }

  private _onEditClick = (): void => {
    const { service, listName, apartment } = this.props;
    const url = service.getEditFormUrl(listName, apartment.id);
    const width = 800;
    const height = 600;
    const left = (window.screen.width - width) / 2;
    const top = (window.screen.height - height) / 2;
    window.open(url, 'ApartmentEdit', `width=${width},height=${height},left=${left},top=${top},resizable=yes,scrollbars=yes`);
  }

  private _onOverlayClick = (e: React.MouseEvent<HTMLDivElement>): void => {
    if (e.target === e.currentTarget) {
      this.props.onDismiss();
    }
  }

  public render(): React.ReactElement {
    const { apartment, onDismiss } = this.props;
    const { activeView, itemData, loading, error, viewFields, showFieldPicker, userRole, listFields } = this.state;
    // Filter out fields that don't exist in the actual list
    const validFieldNames = new Set(listFields.map(f => f.InternalName));
    const currentFields = viewFields[activeView].filter(f => validFieldNames.has(f));
    const availableFields = this._getAvailableFields();

    // Permission logic
    const isManagerOrOwner = userRole === 'manager' || userRole === 'owner';
    const canEditFields = isManagerOrOwner || (userRole === 'inspector' && activeView === 'handover');
    const canManageColumns = isManagerOrOwner;
    const canOpenEditForm = isManagerOrOwner;

    return (
      <div className={styles.modalOverlay} onClick={this._onOverlayClick}>
        <div className={styles.modalContainer}>
          {/* Header */}
          <div className={styles.modalHeader}>
            <div className={styles.modalHeaderInfo}>
              <Icon iconName="Home" className={styles.modalHeaderIcon} />
              <h2 className={styles.modalTitle}>דירה {apartment.apartmentNumber}</h2>
              <span className={styles.modalSubtitle}>
                {apartment.tower && `${apartment.tower} · `}קומה {apartment.floor}
                {apartment.apartmentType && ` · ${apartment.apartmentType}`}
              </span>
            </div>
            <div className={styles.modalHeaderActions}>
              {canOpenEditForm && (
                <button className={styles.modalEditBtn} onClick={this._onEditClick} title="עריכת פריט">
                  <Icon iconName="Edit" />
                  <span>עריכה</span>
                </button>
              )}
              <button className={styles.modalCloseBtn} onClick={onDismiss} title="סגירה">
                <Icon iconName="Cancel" />
              </button>
            </div>
          </div>

          {/* View Tabs */}
          <div className={styles.modalTabs}>
            {VIEW_CONFIGS.map(view => (
              <button
                key={view.key}
                className={`${styles.modalTab}${activeView === view.key ? ` ${styles.modalTabActive}` : ''}`}
                onClick={() => this.setState({ activeView: view.key, showFieldPicker: false })}
              >
                <Icon iconName={view.icon} className={styles.modalTabIcon} />
                {view.label}
              </button>
            ))}
          </div>

          {/* Content */}
          <div className={styles.modalBody}>
            {loading && (
              <div className={styles.modalLoading}>
                <Spinner size={SpinnerSize.large} label="טוען פרטי דירה..." />
              </div>
            )}

            {error && <div className={styles.modalError}>{error}</div>}

            {!loading && !error && itemData && (
              <>
                {activeView === 'specs' ? (
                  <div className={styles.specsTab}>
                    {this.state.specsLoading && (
                      <div className={styles.modalLoading}>
                        <Spinner size={SpinnerSize.small} label="טוען מפרטים..." />
                      </div>
                    )}
                    {!this.state.specsLoading && this.state.specFiles.length === 0 && (
                      <div className={styles.modalEmptyPlaceholder}>
                        <Icon iconName="Documentation" className={styles.modalEmptyIcon} />
                        <div className={styles.modalEmptyText}>לא נמצאו מפרטים ותכניות לדגם זה</div>
                      </div>
                    )}
                    {!this.state.specsLoading && this.state.specFiles.length > 0 && (
                      <table className={styles.modalFieldsTable}>
                        <thead>
                          <tr>
                            <th />
                            <th className={styles.specColHeader}>קובץ</th>
                            <th className={styles.specColHeader}>תוקף</th>
                          </tr>
                        </thead>
                        <tbody>
                          {this.state.specFiles.map(file => (
                            <tr key={file.id} className={styles.modalFieldRow}>
                              <td className={styles.specFileIcon}>
                                <Icon iconName={this._getFileIcon(file.name)} />
                              </td>
                              <td className={styles.modalFieldValue}>
                                <a href={file.url} target="_blank" rel="noopener noreferrer" className={styles.specFileLink}>
                                  {file.name}
                                </a>
                              </td>
                              <td className={styles.modalFieldValue}>
                                {file.validationDate ? new Date(file.validationDate).toLocaleDateString('he-IL') : '—'}
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    )}
                  </div>
                ) : (
                  <>
                    <table className={styles.modalFieldsTable}>
                      <tbody>
                        {currentFields.map(fieldName => {
                          const isEditing = this.state.editingField === fieldName;
                          const statusOptions = this._getStatusOptions(fieldName);
                          const isDate = this._isDateField(fieldName);
                          return (
                            <tr key={fieldName} className={styles.modalFieldRow}>
                              <td className={styles.modalFieldLabel}>
                                {this._getFieldDisplayName(fieldName)}
                              </td>
                              <td className={styles.modalFieldValue}>
                                {isEditing ? (
                                  <>
                                    <div className={styles.inlineEditContainer}>
                                      {statusOptions ? (
                                        <select
                                          className={styles.inlineEditInput}
                                          value={this.state.editValue}
                                          onChange={e => this.setState({ editValue: e.target.value, saveError: '' })}
                                          autoFocus
                                          disabled={this.state.saving}
                                        >
                                          <option value="">— בחר —</option>
                                          {statusOptions.map(function(opt) {
                                            return <option key={opt} value={opt}>{opt}</option>;
                                          })}
                                        </select>
                                      ) : isDate ? (
                                        <DatePicker
                                          className={styles.inlineEditInput}
                                          value={this.state.editValue ? new Date(this.state.editValue) : undefined}
                                          onSelectDate={(date: Date | null | undefined) => {
                                            if (date) {
                                              this.setState({ editValue: date.getFullYear() + '-' + pad2(date.getMonth() + 1) + '-' + pad2(date.getDate()), saveError: '' });
                                            }
                                          }}
                                          formatDate={(date?: Date) => date ? pad2(date.getDate()) + '/' + pad2(date.getMonth() + 1) + '/' + date.getFullYear() : ''}
                                          firstDayOfWeek={DayOfWeek.Sunday}
                                          strings={HE_DATE_STRINGS}
                                          placeholder="בחר תאריך"
                                          disabled={this.state.saving}
                                        />
                                      ) : (
                                        <input
                                          className={styles.inlineEditInput}
                                          value={this.state.editValue}
                                          onChange={e => this.setState({ editValue: e.target.value, saveError: '' })}
                                          onKeyDown={this._onEditKeyDown}
                                          autoFocus
                                          disabled={this.state.saving}
                                        />
                                      )}
                                      <button
                                        className={styles.inlineEditSave}
                                        onClick={() => this._saveEdit()}
                                        disabled={this.state.saving}
                                        title="שמור"
                                      >
                                        <Icon iconName={this.state.saving ? 'Sync' : 'Accept'} />
                                      </button>
                                      <button
                                        className={styles.inlineEditCancel}
                                        onClick={() => this._cancelEdit()}
                                        disabled={this.state.saving}
                                        title="ביטול"
                                      >
                                        <Icon iconName="Cancel" />
                                      </button>
                                    </div>
                                    {this.state.saveError && (
                                      <div className={styles.inlineEditError}>{this.state.saveError}</div>
                                    )}
                                  </>
                                ) : (
                                  <div className={styles.fieldValueWithEdit}>
                                    <span>{this._formatFieldValue(itemData[fieldName])}</span>
                                    {canEditFields && (
                                      <button
                                        className={styles.inlineEditBtn}
                                        onClick={() => this._startEdit(fieldName)}
                                        title="ערוך שדה"
                                      >
                                        <Icon iconName="Edit" />
                                      </button>
                                    )}
                                  </div>
                                )}
                              </td>
                              {canManageColumns && (
                                <td className={styles.modalFieldRemove}>
                                  <button
                                    className={styles.modalRemoveFieldBtn}
                                    onClick={() => this._removeField(fieldName)}
                                    title="הסר עמודה"
                                  >
                                    <Icon iconName="Cancel" />
                                  </button>
                                </td>
                              )}
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>

                    {/* Handover tab extras */}
                    {activeView === 'handover' && (
                      <>
                        <div className={styles.approvalToggleSection}>
                          <button
                            className={`${styles.approvalToggleBtn}${this.state.approved ? ` ${styles.approvalToggleActive}` : ''}`}
                            onClick={() => {
                              const newVal = !this.state.approved;
                              this.setState({ approved: newVal });
                              const dateVal = newVal ? new Date().toISOString() : null;
                              this.props.service.updateItemField(this.props.listName, this.props.apartment.id, 'msrSprvsrApproval', dateVal);
                            }}
                          >
                            <Icon iconName={this.state.approved ? 'CheckboxComposite' : 'Checkbox'} />
                            <span>{this.state.approved ? 'יש אישור' : 'אין אישור'}</span>
                          </button>
                        </div>
                        {(userRole === 'manager' || userRole === 'owner' || userRole === 'inspector') && (
                          <>
                            <input type="file" ref={this._fileInputInspectionRef} style={{ display: 'none' }} onChange={(e) => this._onFileSelected('ביקורת', e)} />
                            <input type="file" ref={this._fileInputProtocolRef} style={{ display: 'none' }} onChange={(e) => this._onFileSelected('פרוטוקול מסירה', e)} />

                            {this.state.uploadSuccess && (
                              <div className={styles.uploadSuccess}>{this.state.uploadSuccess}</div>
                            )}

                            {/* Upload inspection — under ביקורת 1 */}
                            <div className={styles.uploadSection}>
                              <div className={styles.uploadSectionTitle}>ביקורת</div>
                              <button
                                className={styles.uploadBtn}
                                onClick={() => this._onUploadClick('ביקורת')}
                                disabled={this.state.uploadingType !== ''}
                                title="העלאת ביקורת"
                              >
                                <Icon iconName={this.state.uploadingType === 'ביקורת' ? 'Sync' : 'Upload'} />
                                <span>{this.state.uploadingType === 'ביקורת' ? 'מעלה...' : 'העלאת ביקורת'}</span>
                              </button>
                              {!this.state.inspectorFilesLoading && this.state.inspectorFiles.filter(f => f.docType === 'ביקורת').length > 0 && (
                                <div className={styles.inspectorFilesList}>
                                  <table className={styles.modalFieldsTable}>
                                    <tbody>
                                      {this.state.inspectorFiles.filter(f => f.docType === 'ביקורת').map(file => (
                                        <tr key={file.id} className={styles.modalFieldRow}>
                                          <td className={styles.specFileIcon}><Icon iconName={this._getFileIcon(file.name)} /></td>
                                          <td className={styles.modalFieldValue}>
                                            <a href={file.url} target="_blank" rel="noopener noreferrer" className={styles.specFileLink}>{file.name}</a>
                                          </td>
                                        </tr>
                                      ))}
                                    </tbody>
                                  </table>
                                </div>
                              )}
                            </div>

                            {/* Upload protocol — under סטטוס מסירה */}
                            <div className={styles.uploadSection}>
                              <div className={styles.uploadSectionTitle}>פרוטוקול מסירה</div>
                              <button
                                className={styles.uploadBtn}
                                onClick={() => this._onUploadClick('פרוטוקול מסירה')}
                                disabled={this.state.uploadingType !== ''}
                                title="העלאת פרוטוקול מסירה"
                              >
                                <Icon iconName={this.state.uploadingType === 'פרוטוקול מסירה' ? 'Sync' : 'Upload'} />
                                <span>{this.state.uploadingType === 'פרוטוקול מסירה' ? 'מעלה...' : 'העלאת פרוטוקול מסירה'}</span>
                              </button>
                              {!this.state.inspectorFilesLoading && this.state.inspectorFiles.filter(f => f.docType === 'פרוטוקול מסירה').length > 0 && (
                                <div className={styles.inspectorFilesList}>
                                  <table className={styles.modalFieldsTable}>
                                    <tbody>
                                      {this.state.inspectorFiles.filter(f => f.docType === 'פרוטוקול מסירה').map(file => (
                                        <tr key={file.id} className={styles.modalFieldRow}>
                                          <td className={styles.specFileIcon}><Icon iconName={this._getFileIcon(file.name)} /></td>
                                          <td className={styles.modalFieldValue}>
                                            <a href={file.url} target="_blank" rel="noopener noreferrer" className={styles.specFileLink}>{file.name}</a>
                                          </td>
                                        </tr>
                                      ))}
                                    </tbody>
                                  </table>
                                </div>
                              )}
                            </div>

                            {this.state.inspectorFilesLoading && (
                              <Spinner size={SpinnerSize.small} label="טוען קבצים..." />
                            )}
                          </>
                        )}
                      </>
                    )}

                    {/* Add columns button — manager only */}
                    {canManageColumns && (
                      <div className={styles.modalAddFieldSection}>
                        <button
                          className={styles.modalAddFieldBtn}
                          onClick={() => this.setState({ showFieldPicker: !showFieldPicker })}
                        >
                          <Icon iconName="Add" />
                          <span>הוספת עמודות</span>
                        </button>

                        {showFieldPicker && (
                          <div className={styles.fieldPickerDropdown}>
                            <div className={styles.fieldPickerTitle}>בחר עמודה להוספה:</div>
                            <div className={styles.fieldPickerList}>
                              {availableFields.length === 0 && (
                                <div className={styles.fieldPickerEmpty}>אין עמודות נוספות זמינות</div>
                              )}
                              {availableFields.map(field => (
                                <button
                                  key={field.InternalName}
                                  className={styles.fieldPickerItem}
                                  onClick={() => this._addField(field.InternalName)}
                                >
                                  <Icon iconName="Add" className={styles.fieldPickerItemIcon} />
                                  <span>{field.Title}</span>
                                  <span className={styles.fieldPickerItemType}>({field.TypeAsString})</span>
                                </button>
                              ))}
                            </div>
                          </div>
                        )}
                      </div>
                    )}
                  </>
                )}
              </>
            )}
          </div>
        </div>
      </div>
    );
  }
}
