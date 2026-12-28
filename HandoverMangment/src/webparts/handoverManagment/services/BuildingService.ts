import { SPHttpClient, SPHttpClientResponse, ISPHttpClientOptions } from '@microsoft/sp-http';
import { IApartment, DivideMode } from '../components/IHandoverManagmentProps';

export interface IListInfo {
  Title: string;
  DisplayName?: string;
  Id: string;
  Divide: DivideMode;
  RootFolder: { ServerRelativeUrl: string };
}

export interface IFieldInfo {
  InternalName: string;
  Title: string;
  TypeAsString: string;
}

export type UserRole = 'owner' | 'manager' | 'inspector' | 'viewer';

export interface IStatusConfig {
  sale?: string[];
  finish?: string[];
  handover?: string[];
}

export interface ISpecFile {
  id: number;
  name: string;
  url: string;
  building: string;
  model: string;
  validationDate: string;
  docType: string;
}

export class BuildingService {
  private _spHttpClient: SPHttpClient;
  private _siteUrl: string;
  private _buildingIdCache: Record<string, number> = {};
  private _availableFieldsCache: Record<string, Set<string>> = {};
  private _subBuildingsCache: Record<string, string[]> = {};

  constructor(spHttpClient: SPHttpClient, siteUrl: string) {
    this._spHttpClient = spHttpClient;
    this._siteUrl = siteUrl;
  }

  private _divideModeCache: Record<string, DivideMode> = {};
  private _statusConfigCache: Record<string, IStatusConfig> = {};

  /** Escape single quotes for use inside SP REST API getbytitle('...') */
  private _escapeTitle(title: string): string {
    return title.replace(/'/g, "''");
  }

  private static _CATEGORY_MAP: Record<string, keyof IStatusConfig> = {
    'מכירה': 'sale',
    'גמר': 'finish',
    'מסירה': 'handover'
  };

  private _parseStatusManagement(raw: string): IStatusConfig {
    const config: IStatusConfig = {};
    if (!raw || !raw.trim()) return config;
    const categories = raw.split('|');
    for (var i = 0; i < categories.length; i++) {
      var cat = categories[i].trim();
      if (!cat) continue;
      var colonIdx = cat.indexOf(':');
      if (colonIdx === -1) continue;
      var name = cat.substring(0, colonIdx).trim();
      var valuesStr = cat.substring(colonIdx + 1).trim();
      var key = BuildingService._CATEGORY_MAP[name];
      if (key && valuesStr) {
        config[key] = valuesStr.split(',').map(function(v) { return v.trim(); }).filter(function(v) { return v.length > 0; });
      }
    }
    return config;
  }

  public getLists(): Promise<IListInfo[]> {
    // Load buildings from the Building list — Title is used as the SP list name
    const url = `${this._siteUrl}/_api/web/lists/getbytitle('Buildings')/items?$select=Id,Title,Divide,StatusManagement,Buildings&$top=500&$orderby=Title`;
    return this._spHttpClient.get(url, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => response.json())
      .then((data: { value?: Array<Record<string, unknown>> }) => {
        const items = data.value || [];
        return items.map((item: Record<string, unknown>) => {
          const title = String(item.Title || '');
          const id = Number(item.Id);
          const divide = (String(item.Divide || 'none')) as DivideMode;
          const statusRaw = String(item.StatusManagement || '');
          const buildingsRaw = String(item.Buildings || '');
          // Cache building ID, divide mode and status config by title
          this._buildingIdCache[title] = id;
          this._divideModeCache[title] = divide;
          this._statusConfigCache[title] = this._parseStatusManagement(statusRaw);
          // Cache sub-buildings (semicolon-separated list names)
          if (buildingsRaw.trim()) {
            this._subBuildingsCache[title] = buildingsRaw.split(';').map(s => s.trim()).filter(s => s.length > 0);
          }
          return {
            Title: title,
            Id: String(id),
            Divide: divide,
            RootFolder: { ServerRelativeUrl: '' }
          };
        });
      });
  }

  public getDivideMode(buildingTitle: string): DivideMode {
    return this._divideModeCache[buildingTitle] || 'none';
  }

  public getStatusConfig(buildingTitle: string): IStatusConfig {
    return this._statusConfigCache[buildingTitle] || {};
  }

  /** Returns sub-building list names if this is a multi-building project, or empty array */
  public getSubBuildings(buildingTitle: string): string[] {
    return this._subBuildingsCache[buildingTitle] || [];
  }

  /** Returns true if this building is a multi-building project */
  public isMultiBuilding(buildingTitle: string): boolean {
    return (this._subBuildingsCache[buildingTitle] || []).length > 0;
  }

  /** Loads apartments from multiple sub-building lists, tagging each with sourceList */
  public getMultiListApartments(subBuildings: string[]): Promise<IApartment[]> {
    return Promise.all(
      subBuildings.map(listName => this.getApartments(listName))
    ).then(results => {
      const all: IApartment[] = [];
      results.forEach(apts => {
        apts.forEach(apt => all.push(apt));
      });
      return all;
    });
  }

  /** Merges available fields from multiple lists into one set */
  public getMultiListAvailableFields(subBuildings: string[]): Promise<Set<string>> {
    return Promise.all(
      subBuildings.map(listName => this.getAvailableFields(listName))
    ).then(results => {
      // Intersect: only fields available in ALL lists
      if (results.length === 0) return new Set<string>();
      const merged = new Set<string>(results[0]);
      for (let i = 1; i < results.length; i++) {
        merged.forEach(f => {
          if (!results[i].has(f)) merged.delete(f);
        });
      }
      return merged;
    });
  }

  /** Fetches the set of available field internal names for a list. Cached per list. */
  public getAvailableFields(listName: string): Promise<Set<string>> {
    if (this._availableFieldsCache[listName]) {
      return Promise.resolve(this._availableFieldsCache[listName]);
    }
    return this.getListFields(listName).then(fields => {
      const names = new Set<string>();
      fields.forEach(f => names.add(f.InternalName));
      this._availableFieldsCache[listName] = names;
      return names;
    });
  }

  private static readonly APARTMENT_FIELDS: string[] = [
    'Id', 'Title', 'msrAppNum', 'Floor', 'Tower', 'msrAppStatus',
    'HandoverStatus', 'FinishStatus', 'ApartmentType', 'Rooms',
    'Standard', 'ShadowNumber', 'ContentTypeId', 'SpaceUnits', 'PublicUnitType',
    'msrSprvsrApproval', 'msrSprvsr1'
  ];

  // Fields that always exist on any SP list (no need to check availability)
  private static readonly ALWAYS_AVAILABLE = new Set(['Id', 'Title', 'ContentTypeId']);

  public getApartments(listName: string): Promise<IApartment[]> {
    const divideMode = this._divideModeCache[listName] || 'none';

    return this.getAvailableFields(listName).then(available => {
      // Build $select dynamically — only request fields that exist in the list
      const requested = BuildingService.APARTMENT_FIELDS.filter(f =>
        BuildingService.ALWAYS_AVAILABLE.has(f) || available.has(f)
      );
      if (divideMode === 'Directions' && available.has('Direction')) {
        requested.push('Direction');
      }
      const fields = requested.join(',');

      const hasFloor = available.has('Floor');
      const url = `${this._siteUrl}/_api/web/lists/getbytitle('${this._escapeTitle(listName)}')/items?$select=${fields}&$top=5000&$orderby=Id`;
      return this._spHttpClient.get(url, SPHttpClient.configurations.v1)
        .then((response: SPHttpClientResponse) => response.json())
        .then((data: { value?: Array<Record<string, unknown>> }) => {
          const items = data.value || [];

          // If Floor is missing, we calculate it: 5 apartments per floor
          const APTS_PER_FLOOR = 5;

          return items.map((item: Record<string, unknown>, index: number) => {
            const spaceUnits = parseInt(String(item.SpaceUnits || '0'), 10) || 0;
            const isPublicUnit = spaceUnits > 0;

            let apartmentNumber = 0;
            if (!isPublicUnit) {
              const rawAppNum = item.msrAppNum;
              if (rawAppNum !== undefined && rawAppNum !== null) {
                apartmentNumber = parseInt(String(rawAppNum), 10) || 0;
              }
              if (apartmentNumber <= 0) {
                const extracted = this._extractApartmentNumber(String(item.Title || ''));
                apartmentNumber = extracted > 0 ? extracted : (index + 1);
              }
            }

            let floor: number;
            if (hasFloor) {
              floor = (item.Floor !== undefined && item.Floor !== null) ? Number(item.Floor) : 0;
            } else {
              // Fallback: 5 apartments per floor
              floor = isPublicUnit ? 0 : Math.floor((apartmentNumber - 1) / APTS_PER_FLOOR) + 1;
            }

            const tower = String(item.Tower || '');
            const apartmentType = String(item.ApartmentType || '');

            // Derive standard from apartment type if Standard field is empty
            let standard = String(item.Standard || '');
            if (!standard && apartmentType) {
              const upper = apartmentType.toUpperCase();
              if (upper.indexOf('PH') === 0) {
                standard = 'פנטהאוס';
              } else if (upper.charAt(upper.length - 1) === 'P') {
                standard = 'פרימיום';
              } else {
                standard = 'סטנדרט';
              }
            }

            return {
              id: Number(item.Id),
              title: String(item.Title || ''),
              apartmentNumber,
              floor,
              tower,
              direction: String(item.Direction || ''),
              saleStatus: String(item.msrAppStatus || ''),
              handoverStatus: String(item.HandoverStatus || ''),
              finishStatus: String(item.FinishStatus || ''),
              apartmentType,
              rooms: parseInt(String(item.Rooms || '0'), 10) || 0,
              standard,
              shadowNumber: parseInt(String(item.ShadowNumber || '0'), 10) || 0,
              isPublicUnit,
              spaceUnits: isPublicUnit ? spaceUnits : 1,
              publicUnitType: String(item.PublicUnitType || ''),
              sourceList: listName,
              approved: !!item.msrSprvsrApproval,
              hasInspection: !!item.msrSprvsr1
            };
          });
        });
    });
  }

  public getItemFormUrl(listName: string, itemId: number): string {
    return `${this._siteUrl}/_layouts/15/listform.aspx?PageType=4&ListUrl=Lists/${listName}&ID=${itemId}`;
  }

  public getListFields(listName: string): Promise<IFieldInfo[]> {
    const url = `${this._siteUrl}/_api/web/lists/getbytitle('${this._escapeTitle(listName)}')/fields?$filter=Hidden eq false and ReadOnlyField eq false&$select=InternalName,Title,TypeAsString&$top=200`;
    return this._spHttpClient.get(url, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => response.json())
      .then((data: { value?: IFieldInfo[] }) => data.value || []);
  }

  public getItemAllFields(listName: string, itemId: number): Promise<Record<string, unknown>> {
    const url = `${this._siteUrl}/_api/web/lists/getbytitle('${this._escapeTitle(listName)}')/items(${itemId})`;
    return this._spHttpClient.get(url, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => response.json());
  }

  public getEditFormUrl(listName: string, itemId: number): string {
    return `${this._siteUrl}/_layouts/15/listform.aspx?PageType=6&ListUrl=Lists/${listName}&ID=${itemId}`;
  }

  public updateItemField(listName: string, itemId: number, fieldName: string, value: unknown): Promise<void> {
    return this._getListItemEntityType(listName).then(entityType => {
      const url = `${this._siteUrl}/_api/web/lists/getbytitle('${this._escapeTitle(listName)}')/items(${itemId})`;
      const body: Record<string, unknown> = {};
      body[fieldName] = value;
      if (entityType) {
        body['@odata.type'] = entityType;
      }
      const options: ISPHttpClientOptions = {
        headers: {
          'Accept': 'application/json;odata=nometadata',
          'Content-type': 'application/json;odata=nometadata',
          'IF-MATCH': '*',
          'X-HTTP-Method': 'MERGE'
        },
        body: JSON.stringify(body)
      };
      return this._spHttpClient.post(url, SPHttpClient.configurations.v1, options)
        .then((response: SPHttpClientResponse) => {
          if (!response.ok) {
            return response.json().then(err => {
              throw new Error(err.error?.message?.value || `Error ${response.status}`);
            });
          }
        });
    });
  }

  private _entityTypeCache: Record<string, string> = {};

  private _getListItemEntityType(listName: string): Promise<string> {
    if (this._entityTypeCache[listName]) {
      return Promise.resolve(this._entityTypeCache[listName]);
    }
    const url = `${this._siteUrl}/_api/web/lists/getbytitle('${this._escapeTitle(listName)}')?$select=ListItemEntityTypeFullName`;
    return this._spHttpClient.get(url, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => response.json())
      .then((data: { ListItemEntityTypeFullName?: string }) => {
        const entityType = data.ListItemEntityTypeFullName || '';
        this._entityTypeCache[listName] = entityType;
        return entityType;
      });
  }

  private _getBuildingId(buildingTitle: string): Promise<number> {
    if (this._buildingIdCache[buildingTitle]) {
      return Promise.resolve(this._buildingIdCache[buildingTitle]);
    }
    const url = `${this._siteUrl}/_api/web/lists/getbytitle('Buildings')/items?$filter=Title eq '${this._escapeTitle(buildingTitle)}'&$select=Id&$top=1`;
    return this._spHttpClient.get(url, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => response.json())
      .then((data: { value?: Array<Record<string, unknown>> }) => {
        const items = data.value || [];
        if (items.length === 0) return 0;
        const id = Number(items[0].Id);
        this._buildingIdCache[buildingTitle] = id;
        return id;
      });
  }

  public getUserRole(building: string): Promise<UserRole> {
    return Promise.all([
      this._getBuildingId(building),
      this._spHttpClient.get(`${this._siteUrl}/_api/web/currentuser?$select=Email,LoginName`, SPHttpClient.configurations.v1)
        .then((r: SPHttpClientResponse) => r.json()),
      // Check if user is in owners group (MembershipGroupId=10)
      this._spHttpClient.get(`${this._siteUrl}/_api/web/sitegroups/getbyid(10)/CanCurrentUserViewMembership`, SPHttpClient.configurations.v1)
        .then((r: SPHttpClientResponse) => {
          if (!r.ok) return false;
          // If we can view membership, check if user is IN the group
          return this._spHttpClient.get(`${this._siteUrl}/_api/web/currentuser/Groups?$filter=Id eq 10&$select=Id`, SPHttpClient.configurations.v1)
            .then((gr: SPHttpClientResponse) => gr.json())
            .then((gd: { value?: Array<Record<string, unknown>> }) => (gd.value || []).length > 0);
        })
        .catch(() => false)
    ])
      .then(([buildingId, user, isOwner]: [number, { Email?: string; LoginName?: string }, boolean]) => {
        if (isOwner) return 'owner' as UserRole;
        if (!buildingId) return 'viewer' as UserRole;
        const email = (user.Email || user.LoginName || '').toLowerCase();
        const amUrl = `${this._siteUrl}/_api/web/lists/getbytitle('AccessManagement')/items?$select=Id,Role,User/EMail&$expand=User&$filter=BuildingId eq ${buildingId}&$top=500`;
        return this._spHttpClient.get(amUrl, SPHttpClient.configurations.v1)
          .then((response: SPHttpClientResponse) => {
            if (!response.ok) return 'viewer' as UserRole;
            return response.json();
          })
          .then((data: { value?: Array<Record<string, unknown>> } | UserRole) => {
            if (typeof data === 'string') return data;
            const items = (data as { value?: Array<Record<string, unknown>> }).value || [];
            for (const item of items) {
              const userField = item.User as { EMail?: string } | undefined;
              const itemEmail = (userField?.EMail || '').toLowerCase();
              if (itemEmail === email) {
                const role = String(item.Role || '');
                if (role === 'מנהל בניין' || role === 'מנהל') return 'manager' as UserRole;
                if (role === 'מפקח') return 'inspector' as UserRole;
              }
            }
            return 'viewer' as UserRole;
          });
      })
      .catch(() => 'viewer' as UserRole);
  }

  public getViewConfig(building: string): Promise<Record<string, string[]>> {
    return this._getBuildingId(building).then(buildingId => {
      if (!buildingId) return {};
      const url = `${this._siteUrl}/_api/web/lists/getbytitle('ViewConfig')/items?$filter=BuildingId eq ${buildingId}&$select=Id,ViewKey,Fields&$top=10`;
      return this._spHttpClient.get(url, SPHttpClient.configurations.v1)
        .then((response: SPHttpClientResponse) => {
          if (!response.ok) return {};
          return response.json();
        })
        .then((data: { value?: Array<Record<string, unknown>> } | Record<string, never>) => {
          const result: Record<string, string[]> = {};
          const items = (data as { value?: Array<Record<string, unknown>> }).value || [];
          items.forEach((item: Record<string, unknown>) => {
            const viewKey = String(item.ViewKey || '');
            const fieldsJson = String(item.Fields || '[]');
            try {
              result[viewKey] = JSON.parse(fieldsJson);
            } catch { /* ignore */ }
          });
          return result;
        });
    }).catch(() => ({}));
  }

  public saveViewConfig(building: string, viewKey: string, fields: string[]): Promise<void> {
    const listTitle = 'ViewConfig';
    const fieldsJson = JSON.stringify(fields);

    return this._getBuildingId(building).then(buildingId => {
      if (!buildingId) return;
      // Check if a record exists for this building+viewKey
      const filterUrl = `${this._siteUrl}/_api/web/lists/getbytitle('${this._escapeTitle(listTitle)}')/items?$filter=BuildingId eq ${buildingId} and ViewKey eq '${viewKey}'&$select=Id&$top=1`;
      return this._spHttpClient.get(filterUrl, SPHttpClient.configurations.v1)
        .then((response: SPHttpClientResponse) => response.json())
        .then((data: { value?: Array<Record<string, unknown>> }) => {
          const existing = data.value && data.value.length > 0 ? data.value[0] : null;
          if (existing) {
            const itemId = Number(existing.Id);
            return this.updateItemField(listTitle, itemId, 'Fields', fieldsJson);
          } else {
            return this._getListItemEntityType(listTitle).then(entityType => {
              const url = `${this._siteUrl}/_api/web/lists/getbytitle('${this._escapeTitle(listTitle)}')/items`;
              const body: Record<string, unknown> = {
                BuildingId: buildingId,
                ViewKey: viewKey,
                Fields: fieldsJson
              };
              if (entityType) body['@odata.type'] = entityType;
              const options: ISPHttpClientOptions = {
                headers: {
                  'Accept': 'application/json;odata=nometadata',
                  'Content-type': 'application/json;odata=nometadata'
                },
                body: JSON.stringify(body)
              };
              return this._spHttpClient.post(url, SPHttpClient.configurations.v1, options)
                .then((response: SPHttpClientResponse) => {
                  if (!response.ok) {
                    return response.json().then(err => {
                      throw new Error(err.error?.message?.value || `Error ${response.status}`);
                    });
                  }
                });
            });
          }
        });
    });
  }

  public getInspectorFiles(buildingTitle: string, apartmentNumber: string): Promise<ISpecFile[]> {
    return this._getBuildingId(buildingTitle).then(buildingId => {
      if (!buildingId) return [];
      const libraryTitle = 'קבצי מפקח';
      const filter = `BuildingId eq ${buildingId} and Appartment eq '${apartmentNumber}'`;
      const url = `${this._siteUrl}/_api/web/lists/getbytitle('${this._escapeTitle(libraryTitle)}')/items?$select=Id,Title,FileLeafRef,FileRef,BuildingId,Appartment,docType,buildingDiv&$filter=${encodeURIComponent(filter)}&$top=500`;
      return this._spHttpClient.get(url, SPHttpClient.configurations.v1)
        .then((response: SPHttpClientResponse) => {
          if (!response.ok) return [];
          return response.json();
        })
        .then((data: { value?: Array<Record<string, unknown>> } | never[]) => {
          if (Array.isArray(data)) return data;
          const items = (data as { value?: Array<Record<string, unknown>> }).value || [];
          return items.map((item: Record<string, unknown>) => ({
            id: Number(item.Id),
            name: String(item.FileLeafRef || item.Title || ''),
            url: String(item.FileRef || ''),
            building: buildingTitle,
            model: '',
            validationDate: '',
            docType: String(item.docType || '')
          }));
        });
    }).catch(() => []);
  }

  public uploadInspectorFile(buildingTitle: string, apartmentNumber: string, file: File, docType?: string, buildingDiv?: string): Promise<void> {
    const libraryTitle = 'קבצי מפקח';
    // Step 1: upload file — use odata=verbose to get ListItemAllFields back
    const uploadUrl = `${this._siteUrl}/_api/web/lists/getbytitle('${this._escapeTitle(libraryTitle)}')/RootFolder/Files/add(url='${encodeURIComponent(file.name)}',overwrite=true)`;
    return file.arrayBuffer().then(buffer => {
      const options: ISPHttpClientOptions = {
        headers: {
          'Accept': 'application/json;odata=verbose',
          'Content-type': 'application/octet-stream'
        },
        body: buffer
      };
      return this._spHttpClient.post(uploadUrl, SPHttpClient.configurations.v1, options)
        .then((response: SPHttpClientResponse) => {
          if (!response.ok) {
            return response.json().then(err => {
              const msg = err.error?.message?.value || err.error?.message || `Error ${response.status}`;
              throw new Error(msg);
            });
          }
          return response.json();
        })
        .then((fileData: { d?: { ListItemAllFields?: { Id?: number }; ServerRelativeUrl?: string }; ListItemAllFields?: { Id?: number }; ServerRelativeUrl?: string }) => {
          // odata=verbose wraps in .d, nometadata does not
          const itemId = fileData.d?.ListItemAllFields?.Id || fileData.ListItemAllFields?.Id;
          if (!itemId) {
            // Fallback: query the file's list item by server relative url
            const serverRelUrl = fileData.d?.ServerRelativeUrl || fileData.ServerRelativeUrl || '';
            if (!serverRelUrl) return;
            return this._spHttpClient.get(
              `${this._siteUrl}/_api/web/GetFileByServerRelativeUrl('${encodeURIComponent(String(serverRelUrl))}')/ListItemAllFields?$select=Id`,
              SPHttpClient.configurations.v1
            )
              .then((r: SPHttpClientResponse) => r.json())
              .then((data: { Id?: number; d?: { Id?: number } }) => {
                const fallbackId = data.d?.Id || data.Id;
                if (fallbackId) return this._updateInspectorMetadata(libraryTitle, fallbackId, buildingTitle, apartmentNumber, docType, buildingDiv);
              });
          }
          return this._updateInspectorMetadata(libraryTitle, itemId, buildingTitle, apartmentNumber, docType, buildingDiv);
        });
    });
  }

  private _updateInspectorMetadata(libraryTitle: string, itemId: number, buildingTitle: string, apartmentNumber: string, docType?: string, buildingDiv?: string): Promise<void> {
    return this._getBuildingId(buildingTitle).then(buildingId => {
      if (!buildingId) return;
      return this._getListItemEntityType(libraryTitle).then(entityType => {
        const metaUrl = `${this._siteUrl}/_api/web/lists/getbytitle('${this._escapeTitle(libraryTitle)}')/items(${itemId})`;
        const body: Record<string, unknown> = {
          BuildingId: buildingId,
          Appartment: apartmentNumber
        };
        if (docType) body['docType'] = docType;
        if (buildingDiv) body['buildingDiv'] = buildingDiv;
        if (entityType) body['@odata.type'] = entityType;
        const metaOptions: ISPHttpClientOptions = {
          headers: {
            'Accept': 'application/json;odata=nometadata',
            'Content-type': 'application/json;odata=nometadata',
            'IF-MATCH': '*',
            'X-HTTP-Method': 'MERGE'
          },
          body: JSON.stringify(body)
        };
        return this._spHttpClient.post(metaUrl, SPHttpClient.configurations.v1, metaOptions)
          .then((resp: SPHttpClientResponse) => {
            if (!resp.ok) {
              return resp.json().then(err => {
                throw new Error(err.error?.message?.value || `Error ${resp.status}`);
              });
            }
          });
      });
    });
  }

  public getSpecFiles(buildingName: string, model: string): Promise<ISpecFile[]> {
    return this._getBuildingId(buildingName).then(buildingId => {
      if (!buildingId) return [];
      const libraryTitle = 'מפרטים ותכניות';
      const filter = `BuildingId eq ${buildingId} and Model eq '${model}'`;
      const specsUrl = `${this._siteUrl}/_api/web/lists/getbytitle('${this._escapeTitle(libraryTitle)}')/items?$select=Id,Title,FileLeafRef,FileRef,BuildingId,Model,ValidationDate&$filter=${encodeURIComponent(filter)}&$top=500`;
      return this._spHttpClient.get(specsUrl, SPHttpClient.configurations.v1)
        .then((response: SPHttpClientResponse) => {
          if (!response.ok) return [];
          return response.json();
        })
        .then((result: { value?: Array<Record<string, unknown>> } | never[]) => {
          if (Array.isArray(result)) return result;
          const items = (result as { value?: Array<Record<string, unknown>> }).value || [];
          return items.map((item: Record<string, unknown>) => ({
            id: Number(item.Id),
            name: String(item.FileLeafRef || item.Title || ''),
            url: String(item.FileRef || ''),
            building: buildingName,
            model: String(item.Model || ''),
            validationDate: String(item.ValidationDate || ''),
            docType: ''
          }));
        });
    }).catch(() => []);
  }

  private _extractApartmentNumber(title: string): number {
    const match = title.match(/\d+/);
    return match ? parseInt(match[0], 10) : 0;
  }
}
