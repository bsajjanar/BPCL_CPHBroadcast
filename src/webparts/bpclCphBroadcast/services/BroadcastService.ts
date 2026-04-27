import { spfi, SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/fields";
import "@pnp/sp/site-users/web";
import "@pnp/sp/attachments";
import "@pnp/sp/profiles";
import { SPHttpClient } from "@microsoft/sp-http";

import AuditService from "../services/AuditService";


export class BroadcastService {
  public sp;
  private context: any;

    private auditService: AuditService;


  constructor(context: any) {
    this.context = context;
    this.sp = spfi().using(SPFx(context));

    this.auditService = new AuditService(
      this.sp,
      context.pageContext.web.absoluteUrl,
    );

  }

  //geeting site colloetion admin
  public async isCurrentUserSiteAdmin(): Promise<boolean> {
    try {
      const user = await this.sp.web.currentUser();

      // IsSiteAdmin = true only for Site Collection Admin
      return user?.IsSiteAdmin === true;
    } catch (e) {
      console.log("SiteAdmin check error", e);
      return false;
    }
  }

  public async getAllCounts(): Promise<{
    news: number;
    events: number;
    broadcasts: number;
    brands: number;
  }> {
    try {
      let news = 0;
      let events = 0;
      let broadcasts = 0;
      let brands = 0;

      const sbu = await this.getCurrentUserSBUFromGraph();
      if (!sbu) {
        return { news: 0, events: 0, broadcasts: 0, brands: 0 };
      }

      let teamName = sbu.trim();

      if (teamName === "HRS" || teamName === "HRD" || teamName === "HUMAN RESOURCES") {
        teamName = "HUMAN RESOURCES";
      }

       let safeSbu = "";

    if (teamName === "HUMAN RESOURCES") {
      safeSbu = "(SBU eq 'HRS' or SBU eq 'HRD' or SBU eq 'HUMAN RESOURCES')";
    } else {
      safeSbu = `SBU eq '${teamName.replace(/'/g, "''")}'`;
    } 

      //const safeSbu = sbu.replace(/'/g, "''");

      const items = await this.sp.web.lists
        .getByTitle("CorpCommunication")
        .items.select("CommunicationType")
        // .filter(`SBU eq '${safeSbu}' and Status eq 'Published'`)
        .filter(`${safeSbu} and Status eq 'Published'`)
        .top(5000)(); //  CORRECT

      items.forEach((item: any) => {
        const type = item.CommunicationType;

        if (type === "News") news++;
        else if (type === "Event") events++;
        else if (type === "BroadCast") broadcasts++;
        else if (type === "Brand") brands++;
      });

      return { news, events, broadcasts, brands };
    } catch (error) {
      console.error("PnP count error:", error);
      return { news: 0, events: 0, broadcasts: 0, brands: 0 };
    }
  }

  public async getLoggedInUserProfileInfo(): Promise<{
    department: string;
    reportingManagerLogin: string;
    reportingManagerUser?: any;
  }> {
    try {
      const me = await this.sp.web.currentUser();
      const profile = await this.sp.profiles.getPropertiesFor(me.LoginName);

      const props = profile.UserProfileProperties || [];

      const dept =
        props.find((p: any) => p.Key === "Department")?.Value ||
        props.find((p: any) => p.Key === "SPS-Department")?.Value ||
        "";

      const managerLogin =
        props.find((p: any) => p.Key === "Manager")?.Value ||
        props.find((p: any) => p.Key === "SPS-Manager")?.Value ||
        "";

      let managerUser = null;

      if (managerLogin) {
        try {
          managerUser = await this.sp.web.ensureUser(managerLogin); //  FIX
        } catch (e) {
          console.log("Manager ensureUser failed", e);
        }
      }

      return {
        department: dept,
        reportingManagerLogin: managerLogin,
        reportingManagerUser: managerUser,
      };
    } catch (error) {
      console.error("Error fetching profile info", error);
      return {
        department: "",
        reportingManagerLogin: "",
        reportingManagerUser: null,
      };
    }
  }
 

  public async getCurrentUserSBUFromGraph(): Promise<string> {
    try {
      const client = await this.context.msGraphClientFactory.getClient("3");

      const user = await client
        .api("/me?$select=onPremisesExtensionAttributes")
        .get();

      return (
        user?.onPremisesExtensionAttributes?.extensionAttribute4?.trim() || ""
      );
    } catch (error) {
      console.error("Error fetching SBU from Graph", error);
      return "";
    }
  }

  public async isUserPartOfSbuTeam(sbu: string): Promise<boolean> {
    if (!sbu) return false;

    const userId = await this.getCurrentUserId();

      let teamName = sbu.trim();

      if (teamName === "HRS" || teamName === "HRD" || teamName === "HUMAN RESOURCES") {
        teamName = "HUMAN RESOURCES";
      } 

    const items = await this.sp.web.lists
      .getByTitle("TeamCMList")
      .items.select(
        "TeamName/TeamName",
        "BroadcastCreators/Id",
        "Approvers/Id",
        "PrimaryContentManager/Id",
      )
      .expand(
        "TeamName",
        "BroadcastCreators",
        "Approvers",
        "PrimaryContentManager",
      )
      .filter(`TeamName/TeamName eq '${teamName.replace(/'/g, "''")}'`)();
 
    return items.some(
      (row: any) =>
        row.BroadcastCreators?.some((u: any) => u.Id === userId) ||
        row.Approvers?.some((u: any) => u.Id === userId) ||
        row.PrimaryContentManager?.some((u: any) => u.Id === userId),
    );
  }

  // Ensure USER or GROUP by loginName → returns principal ID
  public async ensurePrincipal(loginName: string): Promise<number> {
    if (!loginName) return 0;

    try {
      const ensured = await this.sp.web.ensureUser(loginName);
      return ensured?.Id || 0;
    } catch (e) {
      console.warn("ensurePrincipal failed:", loginName, e);
      return 0;
    }
  }

  
  // getting current user role
 private async getCurrentUserRoles(): Promise<string[]> {

  const userId = await this.getCurrentUserId();
  const sbu = await this.getCurrentUserSBUFromGraph();

  let teamName = sbu?.trim();

  if (teamName === "HRS" || teamName === "HRD" || teamName === "HUMAN RESOURCES") {
    teamName = "HUMAN RESOURCES";
  }

  const items = await this.sp.web.lists
    .getByTitle("TeamCMList")
    .items.select(
      "TeamName/TeamName",
      "BrandCreators/Id",
      "Approvers/Id",
      "PrimaryContentManager/Id"
    )
    .expand("TeamName", "BrandCreators", "Approvers", "PrimaryContentManager")
    .filter(`TeamName/TeamName eq '${teamName.replace(/'/g, "''")}'`)();

  const roles: string[] = [];

  for (const item of items) {

    if (item.BrandCreators?.some((u: any) => u.Id === userId)) {
      roles.push("Creator");
    }

    if (item.Approvers?.some((u: any) => u.Id === userId)) {
      roles.push("Approver");
    }

    if (item.PrimaryContentManager?.some((u: any) => u.Id === userId)) {
      roles.push("Content Manager");
    }
  }

  // ES5-safe unique logic
  const uniqueRoles: string[] = [];

  roles.forEach(role => {
    if (uniqueRoles.indexOf(role) === -1) {
      uniqueRoles.push(role);
    }
  });

  return uniqueRoles.length ? uniqueRoles : ["User"];
}

  public async saveBroadcast(
    title: string,
    dlGroupId: number[],
    SendMail: boolean,
    RelatedSiteUrl: string,
    //ConfidentialIndex: string,
    eventDate: string,
   // ArchivalPolicy: string,
    // EventToDate: string,
    addInfo1: string,
    addInfo2: string,
    addInfo3: string,
    comments: string,
    // thumbnailFile: File,
    thumbnailCaption: string,
    approverId: string,
    contentManagerId: string,
    BroadcastType: any,
    viewById: number | null,
    department: string,
    confidentialityIndex: any,   
  archivalPolicy: any  
  ): Promise<{ itemId: number; requestNumber: string }> {

    try {

    //const sbuText = await this.getCurrentUserSbuText();
    const sbuText = await this.getCurrentUserSBUFromGraph();

    const result = await this.sp.web.lists
      .getByTitle("CorpCommunication")
      .items.add({
        Title: title,

        DLGroupId: dlGroupId, 

        Sendmail: SendMail,

        // /* Hyperlink — CORRECT */
        RelatedSiteURL: RelatedSiteUrl
          ? {
              Url: RelatedSiteUrl,
              Description: RelatedSiteUrl,
            }
          : null,

        // ConfidentialIndex: ConfidentialIndex || "",
        // ArchivalPolicy: ArchivalPolicy || "",

        EventDate: eventDate
          ? new Date(eventDate + "T00:00:00Z").toISOString()
          : null,

        // EventEndDate: EventToDate
        //   ? new Date(EventToDate + "T00:00:00Z").toISOString()
        //   : null,

        AdditionalInformation1: addInfo1 || "",
        AdditionalInformation2: addInfo2 || "",
        AdditionalInformation3: addInfo3 || "",
        Comments: comments || "",

        // Thumbnail: thumbnailFile?.name || "",
        ThumbnailCaption: thumbnailCaption || "",

        BroadcastType: BroadcastType
          ? {
              Label: BroadcastType.name,
              TermGuid: BroadcastType.key,
              WssId: -1,
            }
          : null,
               ConfidentialityIndex: confidentialityIndex
  ? this.getTaxonomyValue(confidentialityIndex)
  : null,

ArchivalPolicy: archivalPolicy
  ? this.getTaxonomyValue(archivalPolicy)
  : null,

        /* People */
        AssignToId: approverId ? Number(approverId) : null,
        PendingWithId: approverId ? Number(approverId) : null,
        FollowOnActionById: contentManagerId ? Number(contentManagerId) : null,
        ViewById: viewById ?? null,

        Department: department || "",

        CommunicationType: "BroadCast",
        SBU: sbuText,
        Status: "Draft",
        PublishIn: "DL",
        PublishedDate: new Date().toISOString(),
      });

    const itemId = result.Id;
    if (!itemId) throw new Error("Item created but ID missing");

    /* ===== Request Number ===== */
    const requestNumber = `RQ${itemId.toString().padStart(8, "0")}`;

    await this.sp.web.lists
      .getByTitle("CorpCommunication")
      .items.getById(itemId)
      .update({
        RequestNumber: requestNumber,
      });

       const roles = await this.getCurrentUserRoles();
const roleString = roles.join(", ");

      await this.auditService.log({
        action: "Create",
        operation: "POST",
        statusCode: 200,
        listName: "CorpCommunication",
        itemId: itemId,
        userRole: roleString,
      });

      return { itemId, requestNumber };
    } catch (error) {
      console.error("Create failed", error);

      const roles = await this.getCurrentUserRoles();
const roleString = roles.join(", ");

      //  FAILURE LOG
      await this.auditService.log({
        action: "Create Failed",
        operation: "POST",
        statusCode: 500,
        listName: "CorpCommunication",
        userRole: roleString,
      });

      throw error; 
    }
  }

  public async getExpiryDateById(id: number): Promise<string | null> {
    try {
      const item = await this.sp.web.lists
        .getByTitle("CorpCommunication")
        .items.getById(id)
        .select("ExpiryDate")();

      return item?.ExpiryDate || null;
    } catch (error) {
      console.log("Error fetching ExpiryDate", error);
      return null;
    }
  }

  //  GET Get approvers DATA
  public async getApproversByTeam(teamName: string): Promise<any[]> {
    const items = await this.sp.web.lists
      .getByTitle("TeamCMList")
      .items.select(
        "Id",
        "TeamName/TeamName",
        "Approvers/Id",
        "Approvers/Title",
      )
      .expand("TeamName", "Approvers")
      .filter(`TeamName/TeamName eq '${teamName}'`)();

    const users: any[] = [];

    items.forEach((i: any) => {
      if (i.Approvers) {
        if (Array.isArray(i.Approvers)) {
          i.Approvers.forEach((u: any) => users.push(u));
        } else {
          users.push(i.Approvers);
        }
      }
    });

    return users;
  }

  //  GET Get Content Manager DATA
  public async getContentManagersByTeam(teamName: string): Promise<any[]> {
    const items = await this.sp.web.lists
      .getByTitle("TeamCMList")
      .items.select(
        "Id",
        "TeamName/TeamName",
        "PrimaryContentManager/Id",
        "PrimaryContentManager/Title",
      )
      .expand("TeamName", "PrimaryContentManager")
      .filter(`TeamName/TeamName eq '${teamName}'`)();

    const users: any[] = [];

    items.forEach((i: any) => {
      if (i.PrimaryContentManager) {
        if (Array.isArray(i.PrimaryContentManager)) {
          i.PrimaryContentManager.forEach((u: any) => users.push(u));
        } else {
          users.push(i.PrimaryContentManager);
        }
      }
    });

    return users;
  }

  //  current user id
  public async getCurrentUserId(): Promise<number> {
    const me = await this.sp.web.currentUser();
    return me.Id;
  }

  //  Permission (Event Creator)
  public async isCurrentUserBroadcastCreator(): Promise<boolean> {
    const userId = await this.getCurrentUserId();

    const items = await this.sp.web.lists
      .getByTitle("TeamCMList")
      .items.select("Id", "IsBroadcastCreator", "BroadcastCreators/Id")
      .expand("BroadcastCreators")();

    return items.some((row: any) => {
      const IsBroadcastCreatorFlag =
        row.IsBroadcastCreator === 1 || row.IsBroadcastCreator === true;

      const isInCreators = row.BroadcastCreators?.some(
        (u: any) => u.Id === userId,
      );

      return IsBroadcastCreatorFlag || isInCreators;
    });
  }

  private normalizeUsers(field: any): any[] {
    if (!field) return [];
    return Array.isArray(field) ? field : [field];
  }
  // create button visiblity
  public async canUserCreateByType(
    teamName: string,
    type: "News" | "BroadCast" | "Event" | "Brand",
  ): Promise<boolean> {
    const currentUser = await this.sp.web.currentUser();
    const currentUserId = currentUser.Id;

    const items = await this.sp.web.lists
      .getByTitle("TeamCMList")
      .items.select(
        "Id",
        "IsNewsCreator",
        "IsBroadcastCreator",
        "IsEventCreator",
        "IsBrandCreator",
        "PrimaryContentManager/Id",
        "Approvers/Id",
        "NewsCreators/Id",
        "BroadcastCreators/Id",
        "EventCreators/Id",
        "BrandCreators/Id",
        "TeamName/TeamName",
      )
      .expand(
        "PrimaryContentManager",
        "Approvers",
        "NewsCreators",
        "BroadcastCreators",
        "EventCreators",
        "BrandCreators",
        "TeamName",
      )
      .filter(`TeamName/TeamName eq '${teamName}'`)();

    if (!items.length) return false;

    for (const item of items) {
      // 🔹 Check if type enabled
      const isTypeEnabled =
        (type === "News" && item.IsNewsCreator === true) ||
        (type === "BroadCast" && item.IsBroadcastCreator === true) ||
        (type === "Event" && item.IsEventCreator === true) ||
        (type === "Brand" && item.IsBrandCreator === true);

      if (!isTypeEnabled) continue;

      const primaryCM = this.normalizeUsers(item.PrimaryContentManager);
      const approvers = this.normalizeUsers(item.Approvers);

      const creators =
        type === "News"
          ? this.normalizeUsers(item.NewsCreators)
          : type === "BroadCast"
            ? this.normalizeUsers(item.BroadcastCreators)
            : type === "Event"
              ? this.normalizeUsers(item.EventCreators)
              : this.normalizeUsers(item.BrandCreators);

      const isPrimaryOrApprover =
        primaryCM.some((u) => u.Id === currentUserId) ||
        approvers.some((u) => u.Id === currentUserId);

      if (isPrimaryOrApprover) return true;

      const isExplicitCreator = creators.some((u) => u.Id === currentUserId);

      if (isExplicitCreator) return true;
    }

    return false;
  }

  //  Get Events list data
  public async getBroadcastForCreator(
    status: string,
    pageSize: number,
  ): Promise<any[]> {
    const currentUser = await this.sp.web.currentUser();
    const userId = currentUser.Id; 

    let filterQuery = `Created ge datetime'2024-12-31T00:00:00Z' and CommunicationType eq 'BroadCast'`; 
    const sbu = await this.getCurrentUserSBUFromGraph();

       let teamName = sbu.trim();

      if (teamName === "HRS" || teamName === "HRD" || teamName === "HUMAN RESOURCES") {
        teamName = "HUMAN RESOURCES";
      } 

    if (teamName === "HUMAN RESOURCES") {
  filterQuery += ` and (SBU eq 'HRS' or SBU eq 'HRD' or SBU eq 'HUMAN RESOURCES')`;
} else if (teamName) {
  filterQuery += ` and SBU eq '${teamName.replace(/'/g, "''")}'`;
} 
    
    // if (sbu) {
    //   filterQuery += ` and SBU eq '${sbu.replace(/'/g, "''")}'`;
    // }

    if (status !== "All") {
      if (status === "Draft") {
        filterQuery += `
      and Status eq 'Draft'
      and AuthorId eq ${userId}
    `;
      } else if (status === "Pending") {
        filterQuery += `
      and PendingWithId eq ${userId}
      and (
        Status eq 'PendingWithLM'
        or Status eq 'PendingWithCM'
        or Status eq 'PendingWithCreator'
      )
    `;
      } else if (status === "Approval Queue") {
        filterQuery += `
      and AuthorId eq ${userId}
      and (
        Status eq 'PendingWithLM'
        or Status eq 'PendingWithCM'
      )
    `;
      } else if (status === "Published") {
        filterQuery += `
      and Status eq 'Published'
      and (
        AuthorId eq ${userId}
        or AssignToId eq ${userId}
        or FollowOnActionById eq ${userId}
        or PendingWithId eq ${userId}
      )
    `;
      } else if (status === "View Requests") {
        filterQuery += `
    and (
      (
        AuthorId eq ${userId} and (
          Status eq 'Draft'
          or Status eq 'PendingWithLM'
          or Status eq 'PendingWithCM'
          or Status eq 'PendingWithCreator'
          or Status eq 'Published'
          or Status eq 'Rejected'
        )
      )
      or
      (
        AssignToId eq ${userId} and (
          Status eq 'PendingWithLM'
          or Status eq 'PendingWithCM'
          or Status eq 'Published'
          or Status eq 'Rejected'
          or Status eq 'PendingWithCreator'

        )
      )
      or
      (
        FollowOnActionById eq ${userId} and (
          Status eq 'PendingWithCM'
          or Status eq 'Published'
          or Status eq 'Rejected'
          or Status eq 'PendingWithLM'

        )
      )
      or
      (
        PendingWithId eq ${userId} and (
          Status eq 'PendingWithLM'
          or Status eq 'PendingWithCM'
          or Status eq 'Published'
          or Status eq 'Rejected'
          or Status eq 'PendingWithCreator'

        )
      ) 
    )
  `;
      }
    }

    const items = await this.sp.web.lists
      .getByTitle("CorpCommunication")
      .items.select(
        "Id",
        "Title",
        "SBU",
        "CommunicationType",
        "DLGroupId",
        "DLGroup/Id",
        "DLGroup/Title",
        "Sendmail",
        "EventDate",
        "ExpiryDate",
        "RelatedSiteURL",
        "BroadcastType",
        "BroadcastType/TermGuid",
        "BroadcastType/Label",
        "AssignToId",
        "PendingWithId",

        "PendingWith/Title",
        "FollowOnActionById",
        "ViewById",

        "Thumbnail",
        "ThumbnailCaption",

        "AdditionalInformation1",
        "AdditionalInformation2",
        "AdditionalInformation3",

        "Comments",

        "Created",
        "PublishedDate",
        "IsReassigned",

        "Status",

        "AuthorId",
        "Author/Title",
        "Attachments",
        "AttachmentFiles/FileName",
        "AttachmentFiles/ServerRelativeUrl",
      )
      .expand("Author", "DLGroup", "PendingWith", "AttachmentFiles")
      .filter(filterQuery)
      .orderBy("Created", false)
      .top(pageSize)();

    
    return items.map((it: any) => {
      const files = it.AttachmentFiles || [];

      const thumbFile = files.find((f: any) => f.FileName === it.Thumbnail);

      return {
        ...it,
        ThumbnailUrl: thumbFile ? thumbFile.ServerRelativeUrl : "",
        AttachmentsData: files,
      };
    });
  }

  //  Delete
  // public async deleteEventPermanently(id: number): Promise<void> {
  //   await this.sp.web.lists
  //     .getByTitle("CorpCommunication")
  //     .items.getById(id)
  //     .delete();
  // }

   // deleteing permanently
  public async deleteEventPermanently(id: number): Promise<void> {
    try {
      await this.sp.web.lists
        .getByTitle("CorpCommunication")
        .items.getById(id)
        .delete();

     const roles = await this.getCurrentUserRoles();
const roleString = roles.join(", ");

      //  SUCCESS
      await this.auditService.log({
        action: "Delete",
        operation: "DELETE",
        statusCode: 200,
        listName: "CorpCommunication",
        itemId: id,
        userRole: roleString,
      });
    } catch (error) {

      const roles = await this.getCurrentUserRoles();
const roleString = roles.join(", ");
      //  FAILURE
      await this.auditService.log({
        action: "Delete Failed",
        operation: "DELETE",
        statusCode: 500,
        listName: "CorpCommunication",
        itemId: id,
        userRole: roleString,
      });

      throw error;
    }
  }

  //  Update
  public async updateBroadcast(id: number, payload: any) {
       try {
      await this.sp.web.lists
        .getByTitle("CorpCommunication")
        .items.getById(id)
        .update(payload);

      //  Determine action based on Status
      let actionName = "Update";

      const status = payload?.Status;
const reassigned = payload?.IsReassigned ?? false;

      if (status === "PendingWithLM" && reassigned === false) {
        actionName = "Submit";
      } else if (status === "Rejected") {
        actionName = "Reject";
      } else if (status === "PendingWithCreator") {
        actionName = "Reassign";
      } else if (status === "PendingWithCM") {
        actionName = "Approve";
      } else if (status === "Published") {
        actionName = "Approve";
      } else if (status === "PendingWithLM" && reassigned === true) {
        actionName = "Reassign";
      }

const roles = await this.getCurrentUserRoles();
const roleString = roles.join(", ");
      //  SUCCESS LOG
      await this.auditService.log({
        action: actionName,
        operation: "POST",
        statusCode: 200,
        listName: "CorpCommunication",
        itemId: id,
        userRole: roleString,
      });
    } catch (error) {
      console.error("Update failed", error);

      //  FAILURE LOG (also dynamic)
      let failAction = "Update Failed";

      const status = payload?.Status;
const reassigned = payload?.IsReassigned ?? false;

      if (status === "PendingWithLM" && reassigned === false) {
        failAction = "Submit Failed";
      } else if (status === "Rejected") {
        failAction = "Reject Failed";
      } else if (status === "PendingWithCreator") {
        failAction = "Reassign Failed";
      } else if (status === "PendingWithCM") {
        failAction = "Approve Failed";
      } else if (status === "PendingWithLM" && reassigned === true) {
        failAction = "Reassign Failed";
      } else if (status === "Published") {
        failAction = "Approve Failed";
      } 
 
const roles = await this.getCurrentUserRoles();
const roleString = roles.join(", ");

      await this.auditService.log({
        action: failAction,
        operation: "POST",
        statusCode: 500,
        listName: "CorpCommunication",
        itemId: id,
        userRole: roleString,
      });

      throw error; 
    }
  }
  //  get attachments
  public async getAttachmentLinks(
    itemId: number,
  ): Promise<{ FileName: string; ServerRelativeUrl: string }[]> {
    const files = await this.sp.web.lists
      .getByTitle("CorpCommunication")
      .items.getById(itemId)
      .attachmentFiles();

    return files.map((f: any) => ({
      FileName: f.FileName,
      ServerRelativeUrl: f.ServerRelativeUrl,
    }));
  }

  //  People picker helper
  public async getUserEmailById(userId: number): Promise<string> {
    const user = await this.sp.web.siteUsers.getById(userId)();
    return user?.Email || "";
  }

  //  TermSetId
  public async getTermSetId(fieldInternalName: string): Promise<string> {
    const field: any = await this.sp.web.lists
      .getByTitle("CorpCommunication")
      .fields.getByInternalNameOrTitle(fieldInternalName)();

    return field.TermSetId;
  }

  //  taxonomy helper
   public getTaxonomyValue(term: any) {
  if (!term) return null;

  return {
    Label: term.Label || term.text,
    TermGuid: term.TermGuid || term.key,
    WssId: -1,
  };
}  
 

  //  load terms
  public async getTermSetTerms(
    termSetId: string,
  ): Promise<{ key: string; text: string }[]> {
    const url =
      `${this.context.pageContext.web.absoluteUrl}` +
      `/_api/v2.1/termStore/sets/${termSetId}/terms?$select=id,labels`;

    const response = await this.context.spHttpClient.get(
      url,
      SPHttpClient.configurations.v1,
    );

    if (!response.ok) {
      const text = await response.text();
      throw new Error(`Failed to load terms: ${response.status} - ${text}`);
    }

    const json = await response.json();

    return (json.value || []).map((t: any) => ({
      key: t.id,
      text: t.labels?.[0]?.name || t.id,
    }));
  }

  //  role check - Approver
  public async isCurrentUserApprover(teamName: string): Promise<boolean> {
    const userId = await this.getCurrentUserId();

    const items = await this.sp.web.lists
      .getByTitle("TeamCMList")
      .items.select("Id", "Approvers/Id", "TeamName/TeamName")
      .expand("Approvers", "TeamName")
      .filter(`TeamName/TeamName eq '${teamName}'`)();

    return items.some((row: any) =>
      row.Approvers?.some((u: any) => u.Id === userId),
    );
  }
 
  //  role check - PrimaryContentManager
  public async isCurrentUserPrimaryContentManager(
    teamName: string,
  ): Promise<boolean> {
    const userId = await this.getCurrentUserId();

    const items = await this.sp.web.lists
      .getByTitle("TeamCMList")
      .items.select("Id", "PrimaryContentManager/Id", "TeamName/TeamName")
      .expand("PrimaryContentManager", "TeamName")
      .filter(`TeamName/TeamName eq '${teamName}'`)();

    return items.some((row: any) =>
      row.PrimaryContentManager?.some((u: any) => u.Id === userId),
    );
  }
 
  /* =====================================================
     ATTACHMENTS
  ===================================================== */
  public async uploadAttachments(itemId: number, files: File[]): Promise<void> {
    if (!itemId || !files?.length) return;

    const item = this.sp.web.lists
      .getByTitle("CorpCommunication")
      .items.getById(itemId);

    for (const file of files) {
      //  Read RAW binary buffer (prevents PDF corruption)
      const buffer = await file.arrayBuffer();

      await item.attachmentFiles.add(file.name, buffer);
    }
  }

 
  public async getAttachments(itemId: number) {
    if (!itemId) return [];

    return await this.sp.web.lists
      .getByTitle("CorpCommunication")
      .items.getById(itemId)
      .attachmentFiles()
      .then((files) =>
        files.map((f) => ({
          FileName: f.FileName,
          // cache-buster here (important)
          ServerRelativeUrl: f.ServerRelativeUrl + `?t=${Date.now()}`,
        })),
      );
  }

  public async deleteAttachment(
    itemId: number,
    fileName: string,
  ): Promise<void> {
    await this.sp.web.lists
      .getByTitle("CorpCommunication")
      .items.getById(itemId)
      .attachmentFiles.getByName(fileName)
      .delete();
  }

  public async getTaxonomyLabelByWssId(wssId: number): Promise<string> {
    if (!wssId) return "";

    const items = await this.sp.web.lists
      .getByTitle("TaxonomyHiddenList")
      .items.filter(`ID eq ${wssId}`)
      .select("Id", "Title")();

    return items.length > 0 ? items[0].Title : "";
  }
} 
