import { SPFI } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";

const HELPER_LIST = "FieldsUpdateHelper";
const LIBRARY_NAME = "ContractsDocs";

// Mapping: library column name -> FieldsUpdateHelper column name
// (where they differ; most are the same)
const LIBRARY_TO_HELPER: Record<string, string> = {
  SiteName: "siteName",
};

// Fields to read from library (library column names)
const FIELDS_TO_COPY = [
  "ContractNumber", "contractVersion", "ContractTemplate",
  "project", "SiteName", "Municipality", "WorkDescription",
  "signDate", "StartDate", "DurationMonths", "ExpectedEndDate", "status",
  "supplierName",
  "PartyACompanyName", "PartyACompanyAddress", "PartyACompanyHp",
  "PartyAContactNamePercent",
  "PartyBMode", "PartyBManualCompanyName", "PartyBManualAddress", "PartyBManualHp",
  "PartyBSupplierType", "PartyBSupplierName", "PartyBSupplierAddress",
  "recipient", "otherSides",
  "CostCompMethod", "CostContractScope", "CostCurrency",
  "CostIndexType", "CostBaseIndexDate", "CostIndexMode", "CostIndexPoints", "CostPaymentTerms",
  "customField1", "customField2", "customField3", "customField4",
  "customField5", "customField6", "customField7", "customField8",
];

export class HelperMigrationService {
  constructor(private sp: SPFI) {}

  public async migrate(
    onProgress: (msg: string) => void
  ): Promise<{ migrated: number; skipped: number; updated: number; errors: number }> {

    // 1. Load all items from document library
    onProgress("טוען פריטים מספריית המסמכים...");
    const selectFields = ["Id", ...FIELDS_TO_COPY].join(",");
    const libraryItems = await this.getAllLibraryItems(selectFields);
    onProgress(`נמצאו ${libraryItems.length} מסמכים בספרייה.`);

    // 2. Load existing FieldsUpdateHelper items (to detect already-migrated)
    onProgress("טוען פריטים קיימים ב-FieldsUpdateHelper...");
    const helperList = this.sp.web.lists.getByTitle(HELPER_LIST);
    const existingItems = await this.getAllHelperItems();
    const existingByTitle = new Map<string, number>();
    for (const item of existingItems) {
      if (item.Title) existingByTitle.set(item.Title, item.Id);
    }
    onProgress(`נמצאו ${existingByTitle.size} פריטים קיימים ב-FieldsUpdateHelper.`);

    // 3. Migrate each library item
    let migrated = 0;
    let skipped = 0;
    let updated = 0;
    let errors = 0;

    for (const libItem of libraryItems) {
      const itemId = String(libItem.Id);

      // Build fields object (map library column names to helper column names)
      const fields: Record<string, any> = { Title: itemId, libName: LIBRARY_NAME };
      let hasData = false;
      for (const f of FIELDS_TO_COPY) {
        const val = libItem[f];
        if (val !== undefined && val !== null && val !== "") {
          const helperField = LIBRARY_TO_HELPER[f] || f;
          fields[helperField] = val;
          hasData = true;
        }
      }

      if (!hasData) {
        skipped++;
        continue;
      }

      try {
        const existingId = existingByTitle.get(itemId);
        if (existingId) {
          // Update existing
          await helperList.items.getById(existingId).update(fields);
          updated++;
        } else {
          // Create new
          await helperList.items.add(fields);
          migrated++;
        }

        const total = migrated + updated;
        if (total % 50 === 0) {
          onProgress(`התקדמות: ${total} / ${libraryItems.length} (חדשים: ${migrated}, עודכנו: ${updated}, דולגו: ${skipped}, שגיאות: ${errors})`);
        }
      } catch (e: any) {
        errors++;
        console.error(`Migration error for item ${itemId}:`, e);
        if (errors <= 5) {
          onProgress(`שגיאה בפריט ${itemId}: ${e.message || e}`);
        }
      }
    }

    return { migrated, skipped, updated, errors };
  }

  /**
   * Link library items to FieldsUpdateHelper via Lookup column "Data".
   * For each document in library, find the Helper item where Helper.Title == document.Id,
   * then set DataId (Lookup) on the library item.
   */
  public async linkLookup(
    onProgress: (msg: string) => void
  ): Promise<{ linked: number; skipped: number; errors: number }> {

    // 1. Load all Helper items (Title = library item Id, Id = Helper item Id)
    onProgress("טוען פריטים מ-FieldsUpdateHelper...");
    const helperItems = await this.getAllHelperItems();
    const helperIdByTitle = new Map<string, number>();
    for (const item of helperItems) {
      if (item.Title) helperIdByTitle.set(item.Title, item.Id);
    }
    onProgress(`נמצאו ${helperIdByTitle.size} פריטים ב-FieldsUpdateHelper.`);

    // 2. Detect lookup field name, then load library items
    onProgress("טוען פריטים מהספרייה...");
    const library = this.sp.web.lists.getByTitle(LIBRARY_NAME);
    const lookupField = await this.findLookupFieldName(library);
    onProgress(`עמודת Lookup: ${lookupField}`);
    const libraryItems = await library.items.select("Id", lookupField).top(5000)();
    onProgress(`נמצאו ${libraryItems.length} מסמכים בספרייה.`);

    let linked = 0;
    let skipped = 0;
    let errors = 0;

    for (const libItem of libraryItems) {
      const docId = String(libItem.Id);
      const helperId = helperIdByTitle.get(docId);

      if (!helperId) {
        skipped++;
        continue;
      }

      // Already linked correctly
      if (libItem[lookupField] === helperId) {
        skipped++;
        continue;
      }

      try {
        await library.items.getById(libItem.Id).update({ [lookupField]: helperId });
        linked++;
        if (linked % 50 === 0) {
          onProgress(`התקדמות: ${linked} קושרו, ${skipped} דולגו, ${errors} שגיאות`);
        }
      } catch (e: any) {
        errors++;
        console.error(`Link error for doc ${docId}:`, e);
        if (errors <= 5) {
          onProgress(`שגיאה בפריט ${docId}: ${e.message || e}`);
        }
      }
    }

    return { linked, skipped, errors };
  }

  /**
   * Silent background: find library items without Data linked, and link them.
   * Skips locked files silently (423 errors).
   */
  public async linkUnlinkedSilently(): Promise<void> {
    console.log("%c[LINK] Starting linkUnlinkedSilently...", "background: #0078d4; color: white; padding: 2px 6px; border-radius: 3px;");

    const helperItems = await this.getAllHelperItems();
    const helperIdByTitle = new Map<string, number>();
    for (const item of helperItems) {
      if (item.Title) helperIdByTitle.set(item.Title, item.Id);
    }
    console.log(`%c[LINK] Helper items loaded: ${helperIdByTitle.size}`, "background: #0078d4; color: white; padding: 2px 6px; border-radius: 3px;");
    if (helperIdByTitle.size === 0) return;

    // First, discover the actual Lookup column internal name
    const library = this.sp.web.lists.getByTitle(LIBRARY_NAME);
    const lookupField = await this.findLookupFieldName(library);
    console.log(`%c[LINK] Lookup field detected: "${lookupField}"`, "background: #5c2d91; color: white; padding: 2px 6px; border-radius: 3px;");

    // Fetch items where the Lookup is null (unlinked)
    const unlinked = await library.items
      .filter(`${lookupField} eq null`)
      .select("Id")
      .top(5000)();

    console.log(`%c[LINK] Unlinked documents found: ${unlinked.length}`, "background: #ca5010; color: white; padding: 2px 6px; border-radius: 3px; font-weight: bold;");
    if (unlinked.length === 0) return;

    // Debug: show which doc IDs have no helper match
    const unmatchedIds: string[] = [];
    for (const libItem of unlinked) {
      const docId = String(libItem.Id);
      if (!helperIdByTitle.has(docId)) unmatchedIds.push(docId);
    }
    if (unmatchedIds.length > 0) {
      console.log(`%c[LINK] Docs without Helper match (${unmatchedIds.length}): ${unmatchedIds.join(", ")}`, "background: #d13438; color: white; padding: 2px 6px; border-radius: 3px;");
      // Show a few Helper Titles for comparison
      const sampleTitles = Array.from(helperIdByTitle.keys()).slice(0, 5);
      console.log(`[LINK] Sample Helper Titles for comparison: ${sampleTitles.join(", ")}`);
    }

    let linked = 0;
    let skipped = 0;
    let errors = 0;
    for (const libItem of unlinked) {
      const docId = String(libItem.Id);
      const helperId = helperIdByTitle.get(docId);
      if (!helperId) {
        skipped++;
        continue;
      }

      try {
        await library.items.getById(libItem.Id).update({ [lookupField]: helperId });
        linked++;
        console.log(`%c[LINKED] Doc ${docId} → Helper ${helperId}`, "background: #107c10; color: white; padding: 2px 6px; border-radius: 3px;");
      } catch (e: any) {
        errors++;
        console.warn(`[LINK] Error linking doc ${docId}:`, e?.message || e);
      }
    }
    console.log(`%c[LINK] Done: ${linked} linked, ${skipped} skipped (no helper), ${errors} errors`, "background: #107c10; color: white; padding: 2px 6px; border-radius: 3px; font-weight: bold;");
  }

  /**
   * Detect the internal name of the Lookup column pointing to FieldsUpdateHelper.
   * Tries "DataId" first, then scans fields for a Lookup to the helper list.
   */
  private async findLookupFieldName(library: any): Promise<string> {
    try {
      // Try to read a single item with DataId to see if it exists
      const test = await library.items.select("Id", "DataId").top(1)();
      if (test.length > 0 && "DataId" in test[0]) {
        return "DataId";
      }
    } catch {
      // DataId doesn't exist, search for the actual Lookup field
    }

    try {
      const fields = await library.fields
        .filter("TypeAsString eq 'Lookup'")
        .select("InternalName", "Title", "LookupList")();
      console.log("[LINK] Lookup fields in library:", fields.map((f: any) => `${f.InternalName} (${f.Title})`));

      // Find one pointing to FieldsUpdateHelper
      const helperList = await this.sp.web.lists.getByTitle(HELPER_LIST).select("Id")();
      const helperListId = (helperList as any).Id;

      for (const f of fields) {
        const listId = (f.LookupList || "").replace(/[{}]/g, "");
        if (listId.toLowerCase() === helperListId.toLowerCase()) {
          return f.InternalName + "Id";
        }
      }
    } catch (e) {
      console.warn("[LINK] Error scanning fields:", e);
    }

    // Fallback
    return "DataId";
  }

  /**
   * Count total items in FieldsUpdateHelper.
   */
  public async countHelperItems(): Promise<number> {
    const items = await this.getAllHelperItems();
    return items.length;
  }

  /**
   * Deduplicate FieldsUpdateHelper: keep only the newest item per Title,
   * delete the rest, then re-link the Lookup column in the library.
   */
  public async deduplicateAndRelink(
    onProgress: (msg: string) => void
  ): Promise<{ duplicatesDeleted: number; relinked: number; errors: number }> {

    // Step 1: Load all Helper items with Modified date
    onProgress("שלב 1: טוען פריטים מ-FieldsUpdateHelper...");
    const helperList = this.sp.web.lists.getByTitle(HELPER_LIST);
    const allItems: { Id: number; Title: string; Modified: string }[] =
      await helperList.items.select("Id", "Title", "Modified").top(5000)();
    onProgress(`נמצאו ${allItems.length} פריטים ברשימת Helper.`);

    // Group by Title
    const groups = new Map<string, typeof allItems>();
    for (const item of allItems) {
      if (!item.Title) continue;
      const arr = groups.get(item.Title) || [];
      arr.push(item);
      groups.set(item.Title, arr);
    }

    // Find duplicates
    let duplicatesDeleted = 0;
    let errors = 0;
    const keepMap = new Map<string, number>(); // Title -> kept Helper Id
    const titles = Array.from(groups.keys());

    for (const title of titles) {
      const items = groups.get(title)!;
      // Sort by Modified desc — keep the newest
      items.sort((a: { Modified: string }, b: { Modified: string }) => new Date(b.Modified).getTime() - new Date(a.Modified).getTime());
      const keep = items[0];
      keepMap.set(title, keep.Id);

      if (items.length === 1) continue;

      const toDelete = items.slice(1);
      onProgress(`Title=${title}: ${items.length} מופעים, שומר Id=${keep.Id} (${keep.Modified}), מוחק ${toDelete.length}`);

      for (const dup of toDelete) {
        try {
          await helperList.items.getById(dup.Id).recycle();
          duplicatesDeleted++;
        } catch (e: any) {
          errors++;
          console.error(`[DEDUP] Error deleting Helper Id=${dup.Id}:`, e?.message || e);
        }
      }
    }

    onProgress(`שלב 1 הושלם: ${duplicatesDeleted} כפילויות נמחקו, ${errors} שגיאות.`);

    // Step 2: Re-link Lookup in library
    onProgress("שלב 2: מקשר Lookup מחדש...");
    const library = this.sp.web.lists.getByTitle(LIBRARY_NAME);
    const lookupField = await this.findLookupFieldName(library);
    onProgress(`עמודת Lookup: ${lookupField}`);

    const libraryItems = await library.items.select("Id", lookupField).top(5000)();
    let relinked = 0;

    for (const libItem of libraryItems) {
      const docId = String(libItem.Id);
      const correctHelperId = keepMap.get(docId);
      if (!correctHelperId) continue;

      // Check if already linked correctly
      if (libItem[lookupField] === correctHelperId) continue;

      try {
        await library.items.getById(libItem.Id).update({ [lookupField]: correctHelperId });
        relinked++;
        if (relinked % 20 === 0) {
          onProgress(`קושרו ${relinked} מסמכים...`);
        }
      } catch (e: any) {
        errors++;
        console.warn(`[DEDUP] Error relinking doc ${docId}:`, e?.message || e);
      }
    }

    onProgress(`סיום! ${duplicatesDeleted} כפילויות נמחקו, ${relinked} מסמכים קושרו מחדש, ${errors} שגיאות.`);
    return { duplicatesDeleted, relinked, errors };
  }

  private async getAllLibraryItems(selectFields: string): Promise<Record<string, any>[]> {
    return this.sp.web.lists.getByTitle(LIBRARY_NAME)
      .items.select(selectFields).top(5000)();
  }

  private async getAllHelperItems(): Promise<{ Id: number; Title: string }[]> {
    return this.sp.web.lists.getByTitle(HELPER_LIST)
      .items.select("Id", "Title").top(5000)();
  }
}
