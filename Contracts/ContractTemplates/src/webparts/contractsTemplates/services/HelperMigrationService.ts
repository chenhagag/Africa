import { SPFI } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";

const HELPER_LIST = "FieldsUpdateHelper";
const LIBRARY_NAME = "Shared Documents";

// Fields to migrate from library to FieldsUpdateHelper
const FIELDS_TO_COPY = [
  "ContractNumber", "contractVersion", "ContractTemplate",
  "project", "SiteName", "Municipality", "WorkDescription",
  "signDate", "StartDate", "DurationMonths", "ExpectedEndDate", "status",
  "supplierName",
  "PartyACompanyName", "PartyACompanyAddress", "PartyACompanyHp",
  "partyAName", "PartyAContactNamePercent",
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

      // Build fields object
      const fields: Record<string, any> = { Title: itemId, libName: LIBRARY_NAME };
      let hasData = false;
      for (const f of FIELDS_TO_COPY) {
        const val = libItem[f];
        if (val !== undefined && val !== null && val !== "") {
          fields[f] = val;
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

  private async getAllLibraryItems(selectFields: string): Promise<Record<string, any>[]> {
    return this.sp.web.lists.getByTitle(LIBRARY_NAME)
      .items.select(selectFields).top(5000)();
  }

  private async getAllHelperItems(): Promise<{ Id: number; Title: string }[]> {
    return this.sp.web.lists.getByTitle(HELPER_LIST)
      .items.select("Id", "Title").top(5000)();
  }
}
