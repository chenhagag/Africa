import * as React from "react";
import styles from "./ContractsTemplates.module.scss";
import { SPFI } from "@pnp/sp";

import { TemplateService } from "../services/TemplateService";
import { SupplierImportService } from "../services/SupplierImportService";
import { MadadImportService } from "../services/MadadImportService";
import { HelperMigrationService } from "../services/HelperMigrationService";
import { ITemplateType, ITemplateLink } from "../models/models";

import { SUPPLIERS_DATA } from "../data/suppliersData";
import { MEDAD_DATA } from "../data/madadData";

import {
  Spinner,
  MessageBar,
  MessageBarType,
  DefaultButton,
  PrimaryButton,
  SearchBox
} from "@fluentui/react";

export interface ITemplatePickerProps {
  sp: SPFI;
  templateTypesListTitle: string;
  templateLinksListTitle: string;
  displayMode: "templates" | "refresh";
}

type ViewState = "types" | "templates";

export default function ContractsTemplates(props: ITemplatePickerProps) {
  const service = React.useMemo(
    () =>
      new TemplateService(
        props.sp,
        props.templateTypesListTitle,
        props.templateLinksListTitle
      ),
    [props.sp, props.templateTypesListTitle, props.templateLinksListTitle]
  );

  const [loading, setLoading] = React.useState(true);
  const [error, setError] = React.useState<string | undefined>();

  const [types, setTypes] = React.useState<ITemplateType[]>([]);
  const [allTemplates, setAllTemplates] = React.useState<ITemplateLink[]>([]);

  // Supplier import state
  const [importStatus, setImportStatus] = React.useState("");
  const [importing, setImporting] = React.useState(false);

  // Medad import state
  const [madadImportStatus, setMadadImportStatus] = React.useState("");
  const [madadImporting, setMadadImporting] = React.useState(false);

  // Helper migration state
  const [migrationStatus, setMigrationStatus] = React.useState("");
  const [migrating, setMigrating] = React.useState(false);

  // Lookup linking state
  const [linkStatus, setLinkStatus] = React.useState("");
  const [linking, setLinking] = React.useState(false);


  const [view, setView] = React.useState<ViewState>("types");
  const [selectedType, setSelectedType] = React.useState<ITemplateType | undefined>();
  const [search, setSearch] = React.useState("");

  // Load templates only in templates mode
  React.useEffect(() => {
    if (props.displayMode === "refresh") {
      setLoading(false);
      return;
    }
    (async () => {
      try {
        setLoading(true);
        setError(undefined);

        const [t, all] = await Promise.all([
          service.getTypes(),
          service.getAllTemplates()
        ]);

        setTypes(t);
        setAllTemplates(all);
      } catch (e: any) {
        setError(e?.message || "Failed loading data.");
      } finally {
        setLoading(false);
      }
    })();
  }, [service, props.displayMode]);

  // Background: silently link unlinked documents to FieldsUpdateHelper
  // Runs twice immediately (back-to-back), then every 60 seconds
  React.useEffect(() => {
    let cancelled = false;
    let intervalId: ReturnType<typeof setInterval> | undefined;

    console.log("%c[LINK-EFFECT] useEffect triggered, starting link cycle", "background: #0078d4; color: white; padding: 2px 6px; border-radius: 3px;");

    const runLink = async (label: string): Promise<void> => {
      console.log(`%c[LINK-EFFECT] ${label}`, "background: #5c2d91; color: white; padding: 2px 6px; border-radius: 3px;");
      try {
        const migrationService = new HelperMigrationService(props.sp);
        await migrationService.linkUnlinkedSilently();
      } catch (e) {
        console.warn("[linkUnlinkedSilently] error:", e);
      }
    };

    (async () => {
      // First run
      await runLink("Run #1 (immediate)");
      if (cancelled) return;
      // Second run immediately after
      await runLink("Run #2 (immediate retry)");
      if (cancelled) return;
      // Then every 60 seconds
      console.log("%c[LINK-EFFECT] Starting 60s interval", "background: #0078d4; color: white; padding: 2px 6px; border-radius: 3px;");
      intervalId = setInterval(() => runLink("Run (interval)"), 60_000);
    })();

    return () => {
      cancelled = true;
      if (intervalId) clearInterval(intervalId);
    };
  }, [props.sp]);

  const onSelectType = (t: ITemplateType) => {
    setSelectedType(t);
    setView("templates");
    setSearch("");
  };

  const scopedTemplates = React.useMemo(() => {
    if (view === "templates" && selectedType) {
      return allTemplates.filter(t => t.TemplateTypeId === selectedType.Id);
    }
    return allTemplates;
  }, [allTemplates, view, selectedType]);

  const filteredTemplates = React.useMemo(() => {
    const s = (search || "").trim().toLowerCase();
    if (!s) return scopedTemplates;

    return scopedTemplates.filter(x => {
      const title = (x.Title || "").toLowerCase();
      const desc = (x.Description || "").toLowerCase();
      return title.indexOf(s) !== -1 || desc.indexOf(s) !== -1;
    });
  }, [scopedTemplates, search]);

  const hasSearch = !!(search || "").trim();

  const onImportSuppliers = async (): Promise<void> => {
    if (!confirm("למחוק את כל הספקים הקיימים ולייבא מחדש מהקובץ?")) return;
    setImporting(true);
    setImportStatus("מתחיל...");
    try {
      const importService = new SupplierImportService(props.sp);

      // Delete existing
      setImportStatus("מוחק פריטים קיימים...");
      const deleted = await importService.deleteAllItems((msg) => setImportStatus(msg));
      setImportStatus(`נמחקו ${deleted} פריטים. מתחיל ייבוא...`);

      // Import
      const result = await importService.importData(SUPPLIERS_DATA, (msg) => setImportStatus(msg));
      setImportStatus(`סיום! נוספו: ${result.added}, שגיאות: ${result.errors}`);
    } catch (e: any) {
      setImportStatus(`שגיאה: ${e.message}`);
    } finally {
      setImporting(false);
    }
  };

  const onImportMedad = async (): Promise<void> => {
    if (!confirm("למחוק את כל ערכי המדד הקיימים ולייבא מחדש מהקובץ?")) return;
    setMadadImporting(true);
    setMadadImportStatus("מתחיל...");
    try {
      const importService = new MadadImportService(props.sp);

      setMadadImportStatus("מוחק פריטים קיימים...");
      const deleted = await importService.deleteAllItems((msg) => setMadadImportStatus(msg));
      setMadadImportStatus(`נמחקו ${deleted} פריטים. מתחיל ייבוא...`);

      const result = await importService.importData(MEDAD_DATA, (msg) => setMadadImportStatus(msg));
      setMadadImportStatus(`סיום! נוספו: ${result.added}, שגיאות: ${result.errors}`);
    } catch (e: any) {
      setMadadImportStatus(`שגיאה: ${e.message}`);
    } finally {
      setMadadImporting(false);
    }
  };

  const onLinkLookup = async (): Promise<void> => {
    if (!confirm("לקשר את עמודת Data בספרייה לפריטים ב-FieldsUpdateHelper?")) return;
    setLinking(true);
    setLinkStatus("מתחיל...");
    try {
      const service = new HelperMigrationService(props.sp);
      const result = await service.linkLookup((msg) => setLinkStatus(msg));
      setLinkStatus(`סיום! קושרו: ${result.linked}, דולגו: ${result.skipped}, שגיאות: ${result.errors}`);
    } catch (e: any) {
      setLinkStatus(`שגיאה: ${e.message}`);
    } finally {
      setLinking(false);
    }
  };

  const onMigrateToHelper = async (): Promise<void> => {
    if (!confirm("להעתיק נתונים מספריית המסמכים ל-FieldsUpdateHelper?\nפריטים קיימים יעודכנו, חדשים ייווצרו.")) return;
    setMigrating(true);
    setMigrationStatus("מתחיל...");
    try {
      const migrationService = new HelperMigrationService(props.sp);
      const result = await migrationService.migrate((msg) => setMigrationStatus(msg));
      setMigrationStatus(`סיום! חדשים: ${result.migrated}, עודכנו: ${result.updated}, דולגו (ריקים): ${result.skipped}, שגיאות: ${result.errors}`);
    } catch (e: any) {
      setMigrationStatus(`שגיאה: ${e.message}`);
    } finally {
      setMigrating(false);
    }
  };

  const buildNewFileName = (templateId: number) => {
    const now = new Date();
    const pad = (n: number) => (n < 10 ? `0${n}` : `${n}`);
    const ts = `${pad(now.getMonth() + 1)}${pad(now.getDate())}-${pad(now.getHours())}${pad(now.getMinutes())}${pad(now.getSeconds())}`;
  
    return `CONT-${ts}-${templateId}.docx`;
  };
  
  const openWebEdit = (serverRelativeUrl: string) => {
    const path = serverRelativeUrl.startsWith("/") ? serverRelativeUrl : `/${serverRelativeUrl}`;
    const fullUrl = `${window.location.origin}${path}`;
    window.open(`${fullUrl}?web=1`, "_blank");
  };
  
  
  const onCreateDocument = async (tpl: ITemplateLink) => {
    if (!tpl.TemplateServerRelativeUrl) {
      setError("לתבנית הזו חסר נתיב TemplateServerRelativeUrl.");
      return;
    }
  
    try {
      setLoading(true);
      setError(undefined);
  
      const targetFolder = "/ContractsNEW/Shared Documents";
      const newFileName = buildNewFileName(tpl.Id);
  
      const res = await service.createDocFromTemplateBlob({
        templateServerRelativeUrl: tpl.TemplateServerRelativeUrl,
        targetFolderServerRelativeUrl: targetFolder,
        newFileName
      });
  
      openWebEdit(res.newFileServerRelativeUrl);
    } catch (e: any) {
      setError(e?.message || "שגיאה ביצירת מסמך מהתבנית.");
    } finally {
      setLoading(false);
    }
  };
  

  // Refresh mode: show only a refresh button
  if (props.displayMode === "refresh") {
    return (
      <div className={styles.templatePickerRoot}>
        <div style={{ display: "flex", justifyContent: "center", padding: 16 }}>
          <PrimaryButton
            text="רענון דף"
            iconProps={{ iconName: "Refresh" }}
            onClick={() => window.location.reload()}
            styles={{ root: { minWidth: 140 } }}
          />
        </div>
      </div>
    );
  }

  return (
    <div className={styles.templatePickerRoot}>
      <div className={styles.header}>
        <div className={styles.title}>יצירת מסמך מתבנית</div>

        {view === "templates" && selectedType && (
          <div className={styles.subTitle}>
            סוג נבחר: <b>{selectedType.Title}</b>
          </div>
        )}
      </div>

      {error && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline={false}>
          {error}
        </MessageBar>
      )}

      {loading && (
        <div className={styles.loading}>
          <Spinner label="טוען..." />
        </div>
      )}

      {/* ====== מסך ראשי: סוגים + חיפוש גלובלי ====== */}
      {!loading && view === "types" && (
        <div>
          <div className={`${styles.actionsRow} ${styles.centered}`}>
            <div className={styles.searchBoxWrap}>
              <div className={styles.searchBoxStyled}>
                <SearchBox
                  placeholder="חיפוש תבנית..."
                  value={search}
                  onChange={(_, val) => setSearch(val || "")}
                />
              </div>
            </div>
          </div>

          {hasSearch && (
            <div className={styles.list}>
              {filteredTemplates.map(tpl => (
                <div key={tpl.Id} className={styles.row}>
                  <div className={styles.rowMain}>
                    <div className={styles.rowTitle}>{tpl.Title}</div>
                    <div className={styles.rowDesc}>
                      סוג: <b>{tpl.TemplateTypeTitle || "לא משויך"}</b>
                    </div>
                  </div>

                  <PrimaryButton
                    text="צור מסמך"
                    onClick={() => onCreateDocument(tpl)}
                    disabled={!tpl.TemplateServerRelativeUrl}
                  />
                </div>
              ))}

              {filteredTemplates.length === 0 && (
                <div className={styles.empty}>לא נמצאו תבניות.</div>
              )}
            </div>
          )}

          <div className={styles.grid}>
            {types.map(t => (
              <button
                key={t.Id}
                className={styles.tile}
                onClick={() => onSelectType(t)}
                type="button"
                title={t.Title}
              >
                <div className={styles.tileTitle}>{t.Title}</div>
                <div className={styles.tileMeta}>לחצ/י להצגת תבניות</div>
              </button>
            ))}

            {types.length === 0 && (
              <div className={styles.empty}>
                לא נמצאו סוגי תבניות ברשימה <b>{props.templateTypesListTitle}</b>.
              </div>
            )}
          </div>
        </div>
      )}

      {/* ====== מסך סוג: חיפוש בתוך סוג ====== */}
      {!loading && view === "templates" && (
        <div className={styles.templatesArea}>
          <div className={styles.actionsRow}>
            <DefaultButton
              text="חזרה לסוגים"
              onClick={() => {
                setView("types");
                setSelectedType(undefined);
                setSearch("");
              }}
            />

            <div className={styles.searchBoxWrap}>
              <div className={styles.searchBoxStyled}>
                <SearchBox
                  placeholder="חיפוש בתוך הסוג..."
                  value={search}
                  onChange={(_, val) => setSearch(val || "")}
                />
              </div>
            </div>
          </div>

          <div className={styles.list}>
            {filteredTemplates.map(tpl => (
              <div key={tpl.Id} className={styles.row}>
                <div className={styles.rowMain}>
                  <div className={styles.rowTitle}>{tpl.Title}</div>
                  {tpl.Description && (
                    <div className={styles.rowDesc}>{tpl.Description}</div>
                  )}
                </div>

                <PrimaryButton
                  text="צור מסמך"
                  onClick={() => onCreateDocument(tpl)}
                  disabled={!tpl.TemplateServerRelativeUrl}
                />
              </div>
            ))}

            {filteredTemplates.length === 0 && (
              <div className={styles.empty}>לא נמצאו תבניות לסוג זה.</div>
            )}
          </div>
        </div>
      )}
      {/* ====== כפתורי מיגרציה — מוסתרים (הושלמו). הקוד נשאר כדוגמה. ====== */}
      {false && <div style={{ marginTop: 30, padding: 16, border: "2px dashed #0078d4", borderRadius: 4 }}>
        <div style={{ marginBottom: 8, fontWeight: 600, fontSize: 14 }}>מיגרציה: ספרייה → FieldsUpdateHelper</div>
        <DefaultButton
          text="התחל מיגרציה"
          onClick={onMigrateToHelper}
          disabled={migrating || loading}
        />
        {migrationStatus && (
          <div style={{ marginTop: 8, fontSize: 13, color: migrating ? "#0078d4" : "#333", whiteSpace: "pre-wrap" }}>
            {migrationStatus}
          </div>
        )}
        <div style={{ marginTop: 16 }}>
          <DefaultButton
            text="קשר עמודת Data"
            onClick={onLinkLookup}
            disabled={linking || loading}
          />
          {linkStatus && (
            <div style={{ marginTop: 8, fontSize: 13, color: linking ? "#107c10" : "#333", whiteSpace: "pre-wrap" }}>
              {linkStatus}
            </div>
          )}
        </div>
      </div>}


      {/* ====== ייבוא זמני — מוסתר ======
       * כפתורי ייבוא ספקים + ערכי מדד. הועברו בהצלחה (2026-10-05):
       *   - ספקים: 7,040 שורות → רשימת "רשימת ספקים"
       *   - ערכי מדד: 5,365 שורות → רשימת "ערכי מדד"
       * TODO: למחוק בלוק זה + imports + services + data files כשלא צריך יותר כדוגמה.
       *   קבצים למחיקה: SupplierImportService.ts, MadadImportService.ts, suppliersData.ts, madadData.ts
       */}
      {false && <div style={{ marginTop: 30, padding: 16, border: "1px dashed #ccc", borderRadius: 4, display: "flex", gap: 24 }}>
        <div>
          <DefaultButton
            text="ייבוא ספקים מקובץ"
            onClick={onImportSuppliers}
            disabled={importing || loading}
          />
          {importStatus && (
            <div style={{ marginTop: 8, fontSize: 13, color: importing ? "#0078d4" : "#333" }}>
              {importStatus}
            </div>
          )}
        </div>
        <div>
          <DefaultButton
            text="ייבוא ערכי מדד מקובץ"
            onClick={onImportMedad}
            disabled={madadImporting || loading}
          />
          {madadImportStatus && (
            <div style={{ marginTop: 8, fontSize: 13, color: madadImporting ? "#0078d4" : "#333" }}>
              {madadImportStatus}
            </div>
          )}
        </div>
      </div>}
    </div>
  );
}
