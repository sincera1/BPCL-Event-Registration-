/* eslint-disable @typescript-eslint/no-explicit-any */
import { SPFI } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/attachments";
import "@pnp/sp/site-users/web";


//import { WebPartContext } from "@microsoft/sp-webpart-base";


export interface IEventImage {
  serverRelativeUrl: string;
  fileName?: string;
  serverUrl?: string;
}
export interface IEventAttachment {
  FileName: string;
  ServerRelativeUrl: string;
}
export interface IEventOrganizer {
  Id: number;
  Title: string;
  EMail: string;
}
export interface IEventDetails {
  Id: number;
  EventTitle: string;
  EventDescription: string;
  EventStartDate: string;
  EventEndDate: string;
  EventParticipantType: string;
  HasSubEvents: boolean;
  RulesAndRegualtionType: string;
  RulesAndRegualtionText: string;

  RegistrationStartDate: string;
  RegistrationEndDate: string;
  MaxTeamMembers: number;
  MandatoryMember: number;

  EventOrganiser?: IEventOrganizer;
  EventOrganizerDepartment: string;
  EventOrganizerEmail: string;
  EventOrganizerPhoneNumber: string;

  OverAllEventStatus: string;
  // SharePoint Image column
  RulesAndRegualtionImage?: IEventImage;
   EventBannerImage?: IEventImage;
  // SharePoint item attachments
  Attachments: IEventAttachment[];
}
/*  ======================  SUB EVENT INTERFACE ========================== */
export interface ISubEventDetails {
  Id: number;
  SubEventTitle: string;
  SubEventDescription: string;
  // MandatoryMember: number;
  Event_ID?: number;
  Event_Title: string;
  SubEventStageStatus: string;
  HasStages: boolean;
    MinimumMembersRequired?: number;
}
/* ======================  EVENT PARTICIPANT COUNT INTERFACE ========================== */
export interface ITeamParticipant {
  TeamID: string;
  MemberCount: number;
}
export interface IEventParticipantCount {
  EventParticipantType: "Individual" | "Team";
  MemberCount: number;
  TeamCount: number;
  Teams: ITeamParticipant[];
}

/* ======================  EVENT SERVICE CLASS ========================== */
export class EventService {

  private readonly eventListName = "Corp_SL_EventManagement";
  // constructor(private readonly sp: SPFI) {}

  constructor(
  private readonly sp: SPFI,
 // private readonly context: WebPartContext
) {}

   /* ================ Get Rules and Regulation Image for an Event ================== */
 
private async getRulesAndRegulationImage(
    imageField: any,
    itemId: number
  ): Promise<IEventImage | undefined> {

  if (!imageField) {
    console.log("RulesAndRegualtionImage is empty");
    return undefined;
  }

  try {
    // ----------------------------------------------------
    // 1. Parse SharePoint Image column value
    // ----------------------------------------------------
    const image =
      typeof imageField === "string"
        ? JSON.parse(imageField)
        : imageField;

    if (!image) {
      return undefined;
    }
    if (image.serverRelativeUrl) {
      console.log(
        "Image serverRelativeUrl:",
        image.serverRelativeUrl
      );
      return {
        serverRelativeUrl:
          image.serverRelativeUrl,
        fileName:
          image.fileName,
        serverUrl:
          image.serverUrl
      };
    }

    // ----------------------------------------------------
    // 3. If SharePoint gives only fileName
    // get actual attachment from SharePoint
    // ----------------------------------------------------
    if (image.fileName) {
      console.log(
        "Image only contains fileName:",
        image.fileName
      );
      const attachmentFiles =
        await this.sp.web.lists
          .getByTitle(this.eventListName)
          .items
          .getById(itemId)
          .attachmentFiles();

      // Find the attachment using the filename
      const matchingAttachment =
        attachmentFiles.find(
          (attachment) =>
            attachment.FileName === image.fileName
        );
      if (matchingAttachment) {
        console.log(
          "Matching image attachment:",
          matchingAttachment
        );
        return {
          serverRelativeUrl: matchingAttachment.ServerRelativeUrl,
          fileName: matchingAttachment.FileName,
          serverUrl: undefined
        };
      }

      // ------------------------------------------------
      // Some SharePoint image attachments have generated
      // filenames. Try matching the end of the filename.
      // ------------------------------------------------
      const matchingByEnd =
        attachmentFiles.find(
          (attachment) =>
            attachment.FileName?.endsWith(
              image.fileName
            ) ||
            image.fileName.endsWith(
              attachment.FileName
            )
        );

      if (matchingByEnd) {
        console.log(
          "Matching generated image attachment:",
          matchingByEnd
        );

        return {
          serverRelativeUrl:
            matchingByEnd.ServerRelativeUrl,
          fileName:
            matchingByEnd.FileName,
          serverUrl:
            undefined
        };
      }
    }
    console.warn(
      "Unable to find RulesAndRegualtionImage"
    );
    return undefined;
  } catch (error) {
    console.error(
      "Error getting RulesAndRegualtionImage:",
      error
    );
    return undefined;
  }
}

/* ================ Get Event Banner Image for an Event ================== */

private async getEventBannerImage(
  imageField: any,
  itemId: number
): Promise<IEventImage | undefined> {
  if (!imageField) {
    console.log("EventBannerImage is empty");
    return undefined;
  }
  try {

    // ----------------------------------------------------
    // 1. Parse SharePoint Image column value
    // ----------------------------------------------------
    const image =
      typeof imageField === "string"
        ? JSON.parse(imageField)
        : imageField;
    if (!image) {
      return undefined;
    }

    // ----------------------------------------------------
    // 2. BEST CASE
    // SharePoint already gives serverRelativeUrl
    // ----------------------------------------------------

    if (image.serverRelativeUrl) {

      return {
        serverRelativeUrl: image.serverRelativeUrl,
        fileName: image.fileName,
        serverUrl: image.serverUrl
      };
    }

    // ----------------------------------------------------
    // 3. If SharePoint gives only fileName
    // Get actual attachment from SharePoint
    // ----------------------------------------------------
    if (image.fileName) {
      console.log(
        "Banner image only contains fileName:",
        image.fileName
      );
      const attachmentFiles =
        await this.sp.web.lists
          .getByTitle(this.eventListName)
          .items
          .getById(itemId)
          .attachmentFiles();
      console.log(
        "Event attachments for Banner:",
        attachmentFiles
      );

      // --------------------------------------------------
      // 4. Exact filename match
      // --------------------------------------------------
      const matchingAttachment =
        attachmentFiles.find(
          (attachment) =>
            attachment.FileName === image.fileName
        );
      if (matchingAttachment) {
        console.log(
          "Matching Banner image attachment:",
          matchingAttachment
        );
        return {
          serverRelativeUrl: matchingAttachment.ServerRelativeUrl,
          fileName: matchingAttachment.FileName,
          serverUrl: undefined
        };
      }

      // --------------------------------------------------
      // 5. Try generated filename match
      // --------------------------------------------------

      const matchingByEnd =
        attachmentFiles.find(
          (attachment) =>
            attachment.FileName?.endsWith(
              image.fileName
            ) ||
            image.fileName.endsWith(
              attachment.FileName
            )
        );
      if (matchingByEnd) {
        console.log(
          "Matching generated Banner image:",
          matchingByEnd
        );
        return {
          serverRelativeUrl: matchingByEnd.ServerRelativeUrl,
          fileName: matchingByEnd.FileName,
          serverUrl:undefined
        };
      }
    }
    console.warn(
      "Unable to find EventBannerImage"
    );
    return undefined;
  } catch (error) {
    console.error(
      "Error getting EventBannerImage:",
      error
    );
    return undefined;
  }
}

   /* ==============  Get Event by SharePoint Item ID  ================= */

  public async getEventById(eventId: number): Promise<IEventDetails | undefined> {
    try {
      if (!eventId || eventId <= 0) {
        throw new Error("Invalid EventID.");
      }

    // ====================================================
    // 1. GET EVENT ITEM
    // ====================================================

    const item = await this.sp.web.lists
      .getByTitle(this.eventListName)
      .items
      .getById(eventId)
      .select(
        "Id",
        "EventTitle",
        "EventDescription",
        "EventStartDate",
        "EventEndDate",
        "EventParticipantType",
        "HasSubEvents",
        "RulesAndRegualtionType",
        "RulesAndRegualtionText",
        "RegistrationStartDate",
        "RegistrationEndDate",
        "MaxTeamMembers",
        "MandatoryMember",
        "EventOrganizerDepartment",
        "EventOrganizerEmail",
        "EventOrganizerPhoneNumber",
        "OverAllEventStatus",

        // People
        "EventOrganiser/Id",
        "EventOrganiser/Title",
        "EventOrganiser/EMail",

        // Image columns
        "RulesAndRegualtionImage",
        "EventBannerImage"
      )
      .expand("EventOrganiser")();

    // ====================================================
    // 2. GET RULES IMAGE
    // ====================================================
    const rulesImage =
      await this.getRulesAndRegulationImage(
        item.RulesAndRegualtionImage,
        item.Id
      );
    // ====================================================
    // 3. GET BANNER IMAGE
    // ====================================================

    const eventBannerImage =
      await this.getEventBannerImage(
        item.EventBannerImage,
        item.Id
      );
    // ====================================================
    // 4. GET ALL SHAREPOINT ITEM ATTACHMENTS
    // ====================================================

    const attachmentItems =
      await this.sp.web.lists
        .getByTitle(this.eventListName)
        .items
        .getById(eventId)
        .attachmentFiles();
    console.log(
      "ALL SHAREPOINT ITEM ATTACHMENTS:",
      attachmentItems
    );

    // ====================================================
    // 5. CREATE SET OF IMAGE FILES TO EXCLUDE
    // ====================================================

    const excludedFileNames = new Set<string>();
    const excludedUrls = new Set<string>();

    // ---------------------------------------------
    // Rules image
    // ---------------------------------------------
    if (rulesImage) {
      if (rulesImage.fileName) {
        excludedFileNames.add(
          rulesImage.fileName.toLowerCase()
        );
      }
      if (rulesImage.serverRelativeUrl) {
        excludedUrls.add(
          rulesImage.serverRelativeUrl.toLowerCase()
        );
      }
    }
    // ---------------------------------------------
    // Banner image
    // ---------------------------------------------

    if (eventBannerImage) {
      if (eventBannerImage.fileName) {
        excludedFileNames.add(
          eventBannerImage.fileName.toLowerCase()
        );
      }
      if (eventBannerImage.serverRelativeUrl) {
        excludedUrls.add(
          eventBannerImage.serverRelativeUrl.toLowerCase()
        );
      }
    }
    console.log(
      "EXCLUDED IMAGE FILE NAMES:",
      Array.from(excludedFileNames)
    );
    console.log(
      "EXCLUDED IMAGE URLS:",
      Array.from(excludedUrls)
    );

    // ====================================================
    // 6. FILTER ONLY REAL USER ATTACHMENTS
    // ====================================================

    const filteredAttachments =
      attachmentItems.filter((attachment) => {

        const fileName =  (attachment.FileName || "").toLowerCase();
        const fileUrl = (attachment.ServerRelativeUrl || "").toLowerCase();
        // ---------------------------------------------
        // A. Exclude Rules/Banner image by exact name
        // ---------------------------------------------
        if (excludedFileNames.has(fileName)) {
          console.log(
            "Excluded image attachment:",
            attachment.FileName
          );
          return false;
        }

        // ---------------------------------------------
        // B. Exclude Rules/Banner image by URL
        // ---------------------------------------------
        if (excludedUrls.has(fileUrl)) {
          console.log(
            "Excluded image URL:",
            attachment.ServerRelativeUrl
          );

          return false;
        }
        // ---------------------------------------------
        // C. Extra protection:
        // SharePoint generated image attachments
        // normally start with Reserved_ImageAttachment
        // ---------------------------------------------

        if (
          fileName.startsWith(
            "reserved_imageattachment"
          )
        ) {
          console.log(
            "Excluded SharePoint generated image attachment:",
            attachment.FileName
          );
          return false;
        }

        // ---------------------------------------------
        // This is a REAL user attachment
        // ---------------------------------------------
        return true;
      });


    // ====================================================
    // 7. MAP ONLY REAL ATTACHMENTS
    // ====================================================

    const attachments: IEventAttachment[] =
      filteredAttachments.map((attachment) => ({
        FileName: attachment.FileName,
        ServerRelativeUrl:
          attachment.ServerRelativeUrl
      }));
    console.log(
      "FINAL USER ATTACHMENTS ONLY:",
      attachments
    );
    // ====================================================
    // 8. RETURN EVENT
    // ====================================================
    return {
      Id: item.Id,
      EventTitle: item.EventTitle ?? "",
      EventDescription: item.EventDescription ?? "",
      EventStartDate: item.EventStartDate ?? "",
      EventEndDate:  item.EventEndDate ?? "",
      EventParticipantType:item.EventParticipantType ?? "",
      HasSubEvents: item.HasSubEvents ?? false,
      RulesAndRegualtionType: item.RulesAndRegualtionType ?? "",
      RulesAndRegualtionText:item.RulesAndRegualtionText ?? "",
      RegistrationStartDate:  item.RegistrationStartDate ?? "",
      RegistrationEndDate: item.RegistrationEndDate ?? "",
      MaxTeamMembers: item.MaxTeamMembers ?? 0,
      MandatoryMember:  item.MandatoryMember ?? 0,
      EventOrganiser: item.EventOrganiser
          ? {
              Id: item.EventOrganiser.Id,
              Title: item.EventOrganiser.Title ?? "",
              EMail: item.EventOrganiser.EMail ?? ""
            }
          : undefined,

      EventOrganizerDepartment: item.EventOrganizerDepartment ?? "",
      EventOrganizerEmail: item.EventOrganizerEmail ?? "",
      EventOrganizerPhoneNumber: item.EventOrganizerPhoneNumber ?? "",
      OverAllEventStatus: item.OverAllEventStatus ?? "",

      // ---------------------------------------------
      // Rules Image
      // ---------------------------------------------
      RulesAndRegualtionImage: rulesImage,
      // ---------------------------------------------
      // Banner Image
      // ---------------------------------------------
      EventBannerImage: eventBannerImage,
      // ---------------------------------------------
      // ONLY REAL USER ATTACHMENTS
      // ---------------------------------------------
      Attachments: attachments
    };
  }
  catch (error) {
    console.error(
      "Error fetching event details:",
      error
    );
    throw error;
  }
}

  /**  Get all Sub Events for an Event  **/

    public async getSubEventsByEventId( eventId: number): Promise<ISubEventDetails[]> {
    try {
        if (!eventId || eventId <= 0) {
        throw new Error("Invalid EventID.");
        }

        const items = await this.sp.web.lists
      .getByTitle("Corp_SL_SubEventManagement")
      .items
      .filter(`Event_IDId eq ${eventId}`)();

    console.log("SubEvent items:", items);

        return items.map((item) => ({
        Id: item.Id,
        SubEventTitle: item.SubEventTitle ?? "",
        SubEventDescription: item.SubEventDescription ?? "",
        MinimumMembersRequired: item.MinimumMembersRequired ?? 0,
        Event_ID: item.Event_ID ?? undefined,
        Event_Title: item.Event_Title ?? "",
        SubEventStageStatus: item.SubEventStageStatus ?? "",
        HasStages: item.HasStages ?? false
        }));

    } catch (error) 
    {
        console.error("Error fetching sub events:", error );
        throw error;
    }
    }  

/** =========================================================
 * GET EVENT PARTICIPANT COUNT
 *
 * MAIN LIST:Corp_SL_EventParticipants
 
 * Individual:  One main-list record = one participant
 
 * Team:
 *   One main-list record = one team
 *   Participant = all members of that team
 *
 * Therefore:
 *   TeamCount   = number of main-list Team records
 *   MemberCount = total users stored in Participant
 *
 * IMPORTANT:
 * TeamMember column is NO LONGER USED.
 * ========================================================= */
public async getEventParticipantCount(
  eventId: number
): Promise<IEventParticipantCount> {

  try {
    if (!eventId || eventId <= 0) {
      throw new Error("Invalid EventID.");
    }
    const participantListName =  "Corp_SL_EventParticipants";
    // =====================================================
    // 1. GET EVENT PARTICIPANT TYPE
    // =====================================================
    const eventItem =
      await this.sp.web.lists
        .getByTitle(this.eventListName)
        .items
        .getById(eventId)
        .select(
          "EventParticipantType"
        )();
    const eventParticipantType = eventItem.EventParticipantType;
    // =====================================================
    // 2. GET PARTICIPANTS
    // =====================================================
    const items =
      await this.sp.web.lists
        .getByTitle(participantListName)
        .items
        .select(
          "Id",
          "EventParticipantType",
          // Participant = multiple people
          "Participant/Id",
          "Participant/Title",
          // TeamLeader = single person
          "TeamLeader/Id",
          "TeamLeader/Title"
        )
        .expand(
          "Participant",
          "TeamLeader"
        )
        .filter(
          `Event_IDId eq ${eventId}`
        )
        .orderBy(
          "Id",
          true
        )();

    // =====================================================
    // 3. INDIVIDUAL EVENT
    // =====================================================

    if (eventParticipantType === "Individual") {
      /* * One record = one participant */

      const memberCount = items.length;

      return {
        EventParticipantType: "Individual",
        MemberCount: memberCount,
        TeamCount: 0,
        Teams: []
      };
    }

    // =====================================================
    // 4. TEAM EVENT
    // =====================================================

    if (eventParticipantType === "Team") {
      const teams: ITeamParticipant[] =
        items.map((item: any) => {
          // Participant is a multi-person field
          const participants =
            Array.isArray(item.Participant)
              ? item.Participant
              : item.Participant
                ? [item.Participant]
                : [];

          return {
            // Main list item ID = Team ID
            TeamID:
              String(item.Id),
            // Number of people in Participant
            MemberCount:
              participants.length
          };
        });

      // ===================================================
      // 5. TOTAL MEMBERS
      // ===================================================

      const totalMemberCount =
        teams.reduce(
          (total, team) =>
            total + team.MemberCount,
          0
        );

      // ===================================================
      // 6. TOTAL TEAMS
      // ===================================================

      const teamCount = teams.length;

      return {
        EventParticipantType: "Team",
        MemberCount: totalMemberCount,
        TeamCount: teamCount,
        Teams: teams
      };
    }

    throw new Error(
      `Unsupported EventParticipantType: ${eventParticipantType}`
    );

  }
  catch (error) {
    console.error(
      "Error fetching event participant count:",
      error
    );
    throw error;
  }
}

/**
 * Register currently logged-in user for an Individual Event
 */
/**
 * Register currently logged-in user for an Individual Event
 *
 * Main list:
 * Corp_SL_EventParticipants
 *
 * Event_ID
 * EventParticipantType = Individual
 * Participant = current user
 * TeamLeader = empty
 */
public async registerIndividualParticipant(
  eventId: number
): Promise<void> {

  try {
    if (!eventId || eventId <= 0) {
      throw new Error("Invalid EventID.");
    }

    // =====================================================
    // 1. GET CURRENT USER
    // =====================================================
    const currentUser =
      await this.sp.web.currentUser.select(
        "Id",
        "Title",
        "Email",
        "LoginName"
      )();
    console.log(
      "Current logged-in user:",
      currentUser
    );
    if (!currentUser?.Id) {
      throw new Error(
        "Unable to get logged-in user."
      );
    }
    // =====================================================
    // 2. GET EXISTING PARTICIPANTS
    // =====================================================
    const existingParticipants =
      await this.sp.web.lists
        .getByTitle(
          "Corp_SL_EventParticipants"
        )
        .items
        .select(
          "Id",
          "Event_IDId",
          "Participant/Id"
        )
        .expand(
          "Participant"
        )
        .filter(
          `Event_IDId eq ${eventId}`
        )
        .top(5000)();

    // =====================================================
    // 3. CHECK DUPLICATE
    // =====================================================
    const alreadyRegistered =
      existingParticipants.some(
        (item: any) => {
          const participants =
            Array.isArray(item.Participant)
              ? item.Participant
              : item.Participant
                ? [item.Participant]
                : [];
          return participants.some(
            (person: any) =>
              Number(person.Id) ===
              Number(currentUser.Id)
          );
        }
      );
    if (alreadyRegistered) {
      throw new Error(
        "You are already registered for this event."
      );
    }
    // =====================================================
    // 4. CREATE MAIN LIST RECORD
    // =====================================================

    const participantList =
      this.sp.web.lists.getByTitle(
        "Corp_SL_EventParticipants"
      );
    await participantList.items.add({
      // Event lookup
      Event_IDId: eventId,
      // Choice
     EventParticipantType: "Individual",
      // Multiple people
      ParticipantId: [currentUser.Id]
    });
    console.log(
      "Individual participant registered successfully."
    );
  }
  catch (error) {
    console.error(
      "Error registering individual participant:",
      error
    );
    throw error;
  }
}

/**
 * =========================================================
 * REGISTER TEAM
 *
 * MAIN LIST:  Corp_SL_EventParticipants
 *
 * Event_ID
 * EventParticipantType = Team
 * Participant = all team members
 * TeamLeader = selected leader
 *
 * After main record is created:
 *
 * mainItem.Id = TeamID
 *
 * If sub-events exist:
 * SUB EVENT LIST:Corp_SL_SubEvent_Participants
 *
 * Event_ID
 * SubEventID
 * EventParticipantType = Team
 * Participant = selected members for sub-event
 * TeamLeader = team leader
 * TeamID = main-list item ID
 * =========================================================
 */
public async registerTeamParticipant(
  eventId: number,
  teamMemberIds: number[],
  teamLeaderId: number,
  subEventParticipants: Record<number, number[]>
): Promise<number> {
  try {
    // =====================================================
    // 1. VALIDATE EVENT
    // =====================================================
    if (!eventId || eventId <= 0) {
      throw new Error(
        "Invalid EventID."
      );
    }
    // =====================================================
    // 2. VALIDATE TEAM MEMBERS
    // =====================================================
    if ( !teamMemberIds ||  teamMemberIds.length === 0) {
      throw new Error(
        "Please select at least one team member."
      );
    }
    // Remove duplicate users
    const uniqueTeamMemberIds =
      Array.from(
        new Set(
          teamMemberIds.map(
            id => Number(id)
          )
        )
      ).filter( id => id > 0);

    if ( uniqueTeamMemberIds.length === 0) {
      throw new Error(
        "No valid team members were selected."
      );
    }
    // =====================================================
    // 3. VALIDATE TEAM LEADER
    // =====================================================

    if (
      !teamLeaderId ||
      teamLeaderId <= 0
    ) {
      throw new Error(
        "Please select a Team Leader."
      );
    }

    // Team leader must be part of Participant
    if (
      !uniqueTeamMemberIds.includes(
        Number(teamLeaderId)
      )
    ) {
      throw new Error(
        "Team Leader must be one of the selected team members."
      );
    }

    // =====================================================
    // 4. GET CURRENT USER
    // =====================================================

    const currentUser =
      await this.sp.web.currentUser.select(
        "Id",
        "Title",
        "Email",
        "LoginName"
      )();

    if (!currentUser?.Id) {
      throw new Error(
        "Unable to get logged-in user."
      );
    }

    // =====================================================
    // 5. CHECK DUPLICATE REGISTRATION
    //
    // IMPORTANT:
    // Team members are now stored in Participant.
    //
    // There is NO TeamMember field.
    // =====================================================
    const existingParticipants =
      await this.sp.web.lists
        .getByTitle(
          "Corp_SL_EventParticipants"
        )
        .items
        .select(
          "Id",
          "Event_IDId",
          "EventParticipantType",
          "Participant/Id"
        )
        .expand(
          "Participant"
        )
        .filter(
          `Event_IDId eq ${eventId}`
        )
        .top(5000)();

    const alreadyRegistered =
      existingParticipants.some(
        (item: any) => {
          const participants =
            Array.isArray(item.Participant)
              ? item.Participant
              : item.Participant
                ? [item.Participant]
                : [];

          return participants.some(
            (person: any) =>
              Number(person.Id) ===
              Number(currentUser.Id)
          );
        }
      );
    if (alreadyRegistered) {
      throw new Error(
        "You are already registered for this event."
      );
    }

    // =====================================================
    // 6. CREATE MAIN TEAM RECORD
    // =====================================================

const participantList =
  this.sp.web.lists.getByTitle(
    "Corp_SL_EventParticipants"
  );
const addResult = await participantList.items.add({
  // Event lookup
  Event_IDId: eventId,
  // Choice
  EventParticipantType: "Team",
  // Multiple people
  ParticipantId: uniqueTeamMemberIds,
  // Single person
  TeamLeaderId: Number(teamLeaderId)
});

console.log(
  "RAW TEAM ADD RESULT:",
  addResult
);

// =====================================================
// 7. GET CREATED TEAM ID
//
// PnPjs v4:
// items.add() returns the created SharePoint item
// directly.
//
// Therefore:
// addResult.Id
// =====================================================

const teamId = Number((addResult as any)?.Id);

console.log(
  "Created Team ID:",
  teamId
);

if (
  !Number.isInteger(teamId) ||
  teamId <= 0
) {

  console.error(
    "Unable to determine created Team ID.",
    addResult
  );

  throw new Error(
    "Team was created but Team ID could not be determined."
  );
}
// console.log(
//   "Main Team created successfully.",
//   {
//     teamId,
//     eventId,
//     participantIds:
//     uniqueTeamMemberIds,
//     teamLeaderId
//   }
// );

// console.log(
//   "Created Team ID:",
//   teamId
// );
//     console.log(
//       "Main Team created successfully.",
//       {
//         teamId,
//         eventId,
//         participantIds:
//           uniqueTeamMemberIds,
//         teamLeaderId
//       }
//     );

    // =====================================================
    // 8. SAVE SUB-EVENT PARTICIPANTS
    // =====================================================

    const hasSubEventSelections =
      subEventParticipants &&
      Object.keys(
        subEventParticipants
      ).length > 0;

    if (hasSubEventSelections) {
      const subEventList =
        this.sp.web.lists.getByTitle(
          "Corp_SL_SubEvent_Participants"
        );
      try {
        for (
          const subEventIdString
          of Object.keys(
            subEventParticipants
          )
        ) {
          const subEventId =
            Number(
              subEventIdString
            );
          if (
            !subEventId ||
            subEventId <= 0
          ) {
            continue;
          }

          // =================================================
          // GET SELECTED PARTICIPANTS FOR THIS SUB EVENT
          // =================================================

          const participantIds =
            Array.from(
              new Set(
                (
                  subEventParticipants[
                    subEventId
                  ] || []
                ).map(
                  id => Number(id)
                )
              )
            ).filter(
              id => id > 0
            );

          // No participants selected
          if (
            participantIds.length === 0
          ) {
            continue;
          }

          // =================================================
          // VALIDATE SUB-EVENT PARTICIPANTS
          //
          // They should be members of the main team.
          // =================================================

          const invalidParticipants =
            participantIds.filter(
              id =>
                !uniqueTeamMemberIds.includes(
                  id
                )
            );

          if (
            invalidParticipants.length > 0
          ) {

            throw new Error(
              "One or more sub-event participants are not members of the registered team."
            );
          }

          // =================================================
          // CREATE SUB-EVENT RECORD
          // =================================================

          await subEventList.items.add({

            // Event lookup
            Event_IDId:
              eventId,

            // Sub-event lookup
            SubEventIDId:
              subEventId,

            // Choice
            EventParticipantType:
              "Team",

            // Multiple people
            ParticipantId:
              participantIds,

            // Team leader
            TeamLeaderId:
              Number(teamLeaderId),

            // Lookup -> Main list ID
            TeamIDId:
              teamId
          });

          console.log(
            "Sub-event participant saved:",
            {
              eventId,
              subEventId,
              participantIds,
              teamLeaderId,
              teamId
            }
          );
        }

      }
      catch (subEventError) {

        // =================================================
        // CLEANUP
        //
        // If sub-event creation fails, remove main team
        // so an incomplete registration is not left behind.
        // =================================================

        try {

          await participantList.items
            .getById(teamId)
            .delete();

        }
        catch (cleanupError) {

          console.error(
            "Unable to cleanup main team record:",
            cleanupError
          );
        }

        throw subEventError;
      }
    }

    // =====================================================
    // 9. COMPLETE
    // =====================================================

    console.log(
      "Team registration completed successfully.",
      {
        teamId,
        eventId,
        teamMemberIds:
          uniqueTeamMemberIds,
        teamLeaderId,
        subEventParticipants
      }
    );

    return teamId;
  }
  catch (error) {

    console.error(
      "Error registering team:",
      error
    );

    throw error;
  }
}

/**
 * =========================================================
 * CHECK WHETHER LOGGED-IN USER IS ALREADY REGISTERED
 *
 * Main list:
 * Corp_SL_EventParticipants
 *
 * Individual:
 *   Participant contains user
 *
 * Team:
 *   Participant contains user
 *
 * IMPORTANT:
 * TeamMember column is NO LONGER USED.
 * =========================================================
 */
public async isUserAlreadyRegistered(
  eventId: number
): Promise<boolean> {

  try {

    if (
      !eventId ||
      eventId <= 0
    ) {
      return false;
    }

    // =====================================================
    // 1. CURRENT USER
    // =====================================================

    const currentUser =
      await this.sp.web.currentUser.select(
        "Id"
      )();

    if (!currentUser?.Id) {
      return false;
    }

    // =====================================================
    // 2. GET EVENT PARTICIPANTS
    // =====================================================

    const items =
      await this.sp.web.lists
        .getByTitle(
          "Corp_SL_EventParticipants"
        )
        .items
        .select(
          "Id",
          "Event_IDId",
          "EventParticipantType",
          "Participant/Id"
        )
        .expand(
          "Participant"
        )
        .filter(
          `Event_IDId eq ${eventId}`
        )
        .top(5000)();

    // =====================================================
    // 3. CHECK USER IN PARTICIPANT
    // =====================================================

    const registered =
      items.some(
        (item: any) => {

          const participants =
            Array.isArray(item.Participant)
              ? item.Participant
              : item.Participant
                ? [item.Participant]
                : [];

          return participants.some(
            (person: any) =>
              Number(person.Id) ===
              Number(currentUser.Id)
          );
        }
      );

    console.log(
      "Already registered:",
      registered
    );

    return registered;

  }
  catch (error) {

    console.error(
      "Error checking registration:",
      error
    );

    return false;
  }
}


/* =========== send mail to selected user with event details ============= */

}