import * as React from "react";
import { Container, Row, Col, Button, Form } from "react-bootstrap";
import styles from "./Registration.module.scss";
import trophy from "../assets/trophy.png";
import "bootstrap/dist/css/bootstrap.min.css";
import "bootstrap-icons/font/bootstrap-icons.css";

import {
  PeoplePicker,
  PrincipalType,
  IPeoplePickerContext,
} from "@pnp/spfx-controls-react/lib/PeoplePicker";

import { WebPartContext } from "@microsoft/sp-webpart-base";

import {
  EventService,
  IEventDetails,
  ISubEventDetails,
} from "../Service/EventService";

import { SPFI } from "@pnp/sp";

interface IRegistrationProps {
  event: IEventDetails;
  subEvents: ISubEventDetails[];
  context: WebPartContext;
  sp: SPFI;
  onBack: () => void;
  onRegistered: () => void;
}
interface ISelectedPerson {
  id?: string;
  text?: string;
  secondaryText?: string;
  loginName?: string;
  email?: string;
}

const Registration: React.FC<IRegistrationProps> = ({
  event,
  subEvents,
  onBack,
  context,
  sp,
  onRegistered,
}) => {
  const peoplePickerContext: IPeoplePickerContext = {
    absoluteUrl: context.pageContext.web.absoluteUrl,
    msGraphClientFactory: context.msGraphClientFactory,
    spHttpClient: context.spHttpClient,
  };

  const formatDate = (dateValue?: string): string => {
    if (!dateValue) {
      return "Not available";
    }

    const date = new Date(dateValue);

    if (isNaN(date.getTime())) {
      return "Not available";
    }

    return date.toLocaleDateString("en-GB", {
      day: "2-digit",
      month: "short",
      year: "numeric",
    });
  };

  const [selectedTeamMembers, setSelectedTeamMembers] = React.useState<
    ISelectedPerson[]
  >([]);

  const [teamLeader, setTeamLeader] = React.useState<string>("");

  const [subEventParticipants, setSubEventParticipants] = React.useState<
    Record<number, string[]>
  >({});

  const [registrationError, setRegistrationError] = React.useState<string>("");

  const [registering, setRegistering] = React.useState<boolean>(false);

  const minimumTeamMembers = event.MandatoryMember ?? 1;

  const maximumTeamMembers = event.MaxTeamMembers ?? 0;

  const validateRegistration = (): boolean => {
    setRegistrationError("");

    // --------------------------------------------
    // TEAM MEMBER COUNT
    // --------------------------------------------

    if (selectedTeamMembers.length < minimumTeamMembers) {
      setRegistrationError(
        `Please select at least ${minimumTeamMembers} team members.`,
      );

      return false;
    }

    if (
      maximumTeamMembers > 0 &&
      selectedTeamMembers.length > maximumTeamMembers
    ) {
      setRegistrationError(
        `You can select maximum ${maximumTeamMembers} team members.`,
      );

      return false;
    }

    // --------------------------------------------
    // TEAM LEADER
    // --------------------------------------------

    if (!teamLeader) {
      setRegistrationError("Please select a Team Leader.");

      return false;
    }

    // --------------------------------------------
    // SUB EVENTS
    // --------------------------------------------

    for (const subEvent of subEvents) {
      const participants = subEventParticipants[subEvent.Id] || [];

      const minimumRequired = subEvent.MinimumMembersRequired ?? 1;

      if (participants.length < minimumRequired) {
        setRegistrationError(
          `Please select at least ${minimumRequired} participant(s) for ${subEvent.SubEventTitle}.`,
        );

        return false;
      }
    }

    return true;
  };

  /**
   * =========================================================
   * SAVE TEAM REGISTRATION
   * =========================================================
   */
  const handleTeamRegistration = async (): Promise<void> => {
    // --------------------------------------------
    // VALIDATE UI SELECTIONS
    // --------------------------------------------

    if (!validateRegistration()) {
      return;
    }

    try {
      setRegistering(true);

      setRegistrationError("");

      // --------------------------------------------
      // TEAM MEMBER IDS
      // --------------------------------------------

      const teamMemberIds = selectedTeamMembers
        .map((user) => Number(user.id))
        .filter((id) => id > 0);

      // --------------------------------------------
      // TEAM LEADER
      // --------------------------------------------

      const teamLeaderId = Number(teamLeader);

      // --------------------------------------------
      // SUB EVENT PARTICIPANTS
      //
      // Convert:
      //
      // Record<number, string[]>
      //
      // into:
      //
      // Record<number, number[]>
      // --------------------------------------------

      const subEventParticipantIds: Record<number, number[]> = {};

      Object.keys(subEventParticipants).forEach((key) => {
        const subEventId = Number(key);

        subEventParticipantIds[subEventId] = (
          subEventParticipants[subEventId] || []
        )
          .map((userId) => Number(userId))
          .filter((id) => id > 0);
      });

      console.log("Saving team registration:", {
        eventId: event.Id,
        teamMemberIds,
        teamLeaderId,
        subEventParticipantIds,
      });

      // --------------------------------------------
      // SAVE THROUGH EVENT SERVICE
      // --------------------------------------------

      const eventService = new EventService(
        sp,
        // context
      );

      const teamId = await eventService.registerTeamParticipant(
        event.Id,
        teamMemberIds,
        teamLeaderId,
        subEventParticipantIds,
      );

      console.log("Team registration successful. TeamID:", teamId);

      // --------------------------------------------
      // RETURN TO EVENT PAGE
      // PARENT WILL SHOW SUCCESS MODAL
      // --------------------------------------------

      onRegistered();
    } catch (error) {
      console.error("Team registration failed:", error);

      const message =
        error instanceof Error ? error.message : "Unable to register the team.";

      setRegistrationError(message);
    } finally {
      setRegistering(false);
    }
  };

  return (
    <Container fluid>
      <Row>
        <Col md={6}>
          <div className={`p-4 ${styles.leftContent}`}>
            <div className="d-flex align-items-center">
              <button className={`${styles.backButton} me-3`}>
                <i className={`bi bi-chevron-left ${styles.backIcon}`} />
              </button>

              <h2 className={styles.ModalTitleName}> {event.EventTitle}</h2>
            </div>
            {/* Header */}
            <div className="d-flex align-items-center justify-content-between">
              <div className="flex-grow-1 pe-4">
                {/* <h3 className={styles.ModalTitleName}>
                  Tech & Innovation Expo
                </h3> */}

                <p className={`${styles.ModalDescription} mt-2`}>
                  {event.EventDescription || "No event description available."}
                </p>
              </div>

              <div className="flex-shrink-0">
                <img src={trophy} alt="Trophy" className={styles.modalImage} />
              </div>
            </div>

            {/* Event Details */}
            {/* <div className={`${styles.eventWrapper} py-4`}> */}
            <div className={styles.customCard}>
              <h4 className={styles.sectionEventTitle}>Event Details</h4>

              <div className="row g-4">
                {/* EVENT DATE */}
                <div className="col-6 col-md-3">
                  <div className={styles.detailItem}>
                    <div className={styles.yellowiconBox}>
                      <i className="bi bi-calendar-event" />
                    </div>

                    <div>
                      <small>Event Date</small>
                      <h6>
                        {formatDate(event.EventStartDate)}
                        {" - "}
                        {formatDate(event.EventEndDate)}
                      </h6>
                    </div>
                  </div>
                </div>

                {/* REGISTRATION OPEN */}
                <div className="col-6 col-md-3">
                  <div className={styles.detailItem}>
                    <div className={styles.yellowiconBox}>
                      <i className="bi bi-calendar-plus" />
                    </div>

                    <div>
                      <small>Registration Open</small>
                      <h6>{formatDate(event.RegistrationStartDate)}</h6>
                    </div>
                  </div>
                </div>

                {/* REGISTRATION CLOSE */}
                <div className="col-6 col-md-3">
                  <div className={styles.detailItem}>
                    <div className={styles.yellowiconBox}>
                      <i className="bi bi-calendar-x" />
                    </div>

                    <div>
                      <small>Registration Close</small>
                      <h6>{formatDate(event.RegistrationEndDate)}</h6>
                    </div>
                  </div>
                </div>

                {/* PARTICIPATION TYPE */}
                <div className="col-6 col-md-3">
                  <div className={styles.detailItem}>
                    <div className={styles.yellowiconBox}>
                      <i className="bi bi-people" />
                    </div>

                    <div>
                      <small>Participation Type</small>
                      <h6>{event.EventParticipantType || "Not available"}</h6>
                    </div>
                  </div>
                </div>
              </div>
            </div>

            {/* Sub-Events */}
            {subEvents.length > 0 && (
              <div className={`${styles.customCard} mt-4`}>
                <h4 className={`${styles.sectionEventTitle} mb-4 `}>
                  Sub Events
                </h4>

                {subEvents.map((subEvent) => (
                  <div key={subEvent.Id} className={styles.ruleItem}>
                    <div className={styles.checkIcon}>
                      <i className="bi bi-check-lg" />
                    </div>

                    <div>
                      <h6>{subEvent.SubEventTitle}</h6>

                      <p>{subEvent.SubEventDescription}</p>
                    </div>
                  </div>
                ))}
              </div>
            )}

            {/* Rules */}
            {/* Rules & Regulations */}
            <div className={`${styles.customCard} mt-4`}>
              <h4 className={`${styles.sectionEventTitle} mb-4 `}>
                Rules & Regulations
              </h4>

              {/* TEXT RULES */}
              {event.RulesAndRegualtionType === "Text" && (
                <>
                  {event.RulesAndRegualtionText ? (
                    event.RulesAndRegualtionText.split(/\r?\n/)
                      .filter((rule) => rule.trim() !== "")
                      .map((rule, index) => (
                        <div className={styles.ruleItem} key={index}>
                          <div className={styles.checkIcon}>
                            <i className="bi bi-check-lg" />
                          </div>

                          <p>{rule}</p>
                        </div>
                      ))
                  ) : (
                    <p>No rules and regulations available.</p>
                  )}
                </>
              )}

              {/* IMAGE RULES */}
              {event.RulesAndRegualtionType === "Image" &&
                (event.RulesAndRegualtionImage?.serverRelativeUrl ? (
                  <img
                    src={
                      event.RulesAndRegualtionImage.serverRelativeUrl.startsWith(
                        "http",
                      )
                        ? event.RulesAndRegualtionImage.serverRelativeUrl
                        : `${window.location.origin}${event.RulesAndRegualtionImage.serverRelativeUrl}`
                    }
                    alt="Rules & Regulations"
                    className={`img-fluid ${styles.eventRulesImage}`}
                  />
                ) : (
                  <p>Rules & Regulations image is not available.</p>
                ))}

              {/* NO TYPE */}
              {!event.RulesAndRegualtionType && (
                <p>No rules and regulations available.</p>
              )}
            </div>
          </div>
          {/* </div> */}
        </Col>
        <Col md={6}>
          <div className={` align-items-center p-3 ${styles.rightContent}`}>
            {/* <h3 className={` ${styles.modalRightTitle} text-center`}>
              Event Name
            </h3> */}
            {/* <Row className="justify-content-center">
        <Col md={8}> */}
            <div className={styles.headingWrapper}>
              <div className={styles.line} />

              <h2 className={styles.heading}>Register Here</h2>

              <div className={styles.line} />
            </div>
            <p className={`text-center mb-0 ${styles.modalRightDescription}`}>
              Please provide the details below
            </p>
            {/* </Col> */}
            {/* </Row> */}
            {/* </Row> */}
            <Row>
              {/* =====================================================
      TEAM MEMBERS - PEOPLE PICKER
      ===================================================== */}

              <Col md={12}>
                <Form.Group className={styles.inputGroup}>
                  <Form.Label className={styles.inputLabel}>
                    Select your team members
                    <span className={styles.required}>*</span>
                  </Form.Label>
                  <div className={styles.customPeoplePicker}>
                    <PeoplePicker
                      context={peoplePickerContext}
                      personSelectionLimit={
                        maximumTeamMembers > 0 ? maximumTeamMembers : undefined
                      }
                      showtooltip={true}
                      required={true}
                      onChange={(items: any[]) => {
                        const users: ISelectedPerson[] = items.map((item) => ({
                          id: item.id ? String(item.id) : undefined,

                          text: item.text ? String(item.text) : "",

                          secondaryText: item.secondaryText
                            ? String(item.secondaryText)
                            : "",

                          loginName: item.loginName
                            ? String(item.loginName)
                            : "",

                          email: item.secondaryText
                            ? String(item.secondaryText)
                            : "",
                        }));

                        setSelectedTeamMembers(users);

                        // --------------------------------------------
                        // VALID USER IDS
                        // --------------------------------------------

                        const selectedIds = new Set(
                          users
                            .map((user) => user.id)
                            .filter((id): id is string => !!id),
                        );

                        // --------------------------------------------
                        // TEAM LEADER
                        // --------------------------------------------

                        if (teamLeader && !selectedIds.has(teamLeader)) {
                          setTeamLeader("");
                        }
                        // --------------------------------------------
                        // SUB EVENT PARTICIPANTS
                        // --------------------------------------------

                        setSubEventParticipants((previous) => {
                          const updated: Record<number, string[]> = {};

                          Object.keys(previous).forEach((key) => {
                            const subEventId = Number(key);

                            updated[subEventId] = (
                              previous[subEventId] || []
                            ).filter((userId) => selectedIds.has(userId));
                          });

                          return updated;
                        });

                        setRegistrationError("");
                      }}
                      principalTypes={[PrincipalType.User]}
                      resolveDelay={300}
                      placeholder="Select team members"
                      ensureUser={true}
                    />
                  </div>
                  <span className={styles.note}>
                    Please select minimum of {minimumTeamMembers} members and
                    maximum of {maximumTeamMembers} members
                  </span>
                </Form.Group>
              </Col>

              {/* =====================================================
      TEAM LEADER
      ===================================================== */}

              <Col md={12}>
                <Form.Group className={styles.inputGroup}>
                  <Form.Label className={styles.inputLabel}>
                    Select Team Leader
                    <span className={styles.required}>*</span>
                  </Form.Label>

                  <Form.Select
                    className={styles.inputField}
                    value={teamLeader}
                    disabled={selectedTeamMembers.length === 0}
                    onChange={(e) => {
                      setTeamLeader(e.target.value);

                      setRegistrationError("");
                    }}
                  >
                    <option value="">Select Team Leader</option>

                    {selectedTeamMembers.map((user) => (
                      <option key={String(user.id)} value={String(user.id)}>
                        {user.text}
                      </option>
                    ))}
                  </Form.Select>
                </Form.Group>
              </Col>

              {/* =====================================================
      TEAM MEMBER
      ===================================================== */}

              {/* <Col md={12}>

    <Form.Group className={styles.inputGroup}>

      <Form.Label className={styles.inputLabel}>

        Select your team member

        <span className={styles.required}>
          *
        </span>

      </Form.Label>

      <Form.Select
        className={styles.inputField}
        value={teamMember}
        disabled={
          selectedTeamMembers.length === 0
        }
        onChange={(e) => {

          setTeamMember(
            e.target.value
          );

          setRegistrationError("");
        }}
      >

        <option value="">
          Select Team Member
        </option>

        {selectedTeamMembers.map(
          (user) => (

            <option
              key={String(user.id)}
              value={String(user.id)}
            >
              {user.text}
            </option>

          )
        )}

      </Form.Select>

    </Form.Group>

  </Col> */}

              {/* =====================================================
      DYNAMIC SUB EVENTS
      ===================================================== */}

              {subEvents.map((subEvent) => {
                const selectedParticipants =
                  subEventParticipants[subEvent.Id] || [];

                const requiredMembers = subEvent.MinimumMembersRequired ?? 1;

                const handleParticipantChange = (
                  userId: string,
                  checked: boolean,
                ): void => {
                  setSubEventParticipants((previous) => {
                    const currentParticipants = previous[subEvent.Id] || [];

                    // --------------------------------------------
                    // CHECKBOX SELECT
                    // --------------------------------------------

                    if (checked) {
                      // Do not allow more than required members
                      if (currentParticipants.length >= requiredMembers) {
                        return previous;
                      }

                      return {
                        ...previous,
                        [subEvent.Id]: [...currentParticipants, userId],
                      };
                    }

                    // --------------------------------------------
                    // CHECKBOX UNSELECT
                    // --------------------------------------------

                    return {
                      ...previous,
                      [subEvent.Id]: currentParticipants.filter(
                        (id) => id !== userId,
                      ),
                    };
                  });

                  setRegistrationError("");
                };

                return (
                  <Col md={12} key={subEvent.Id}>
                    <Form.Group className={styles.inputGroup}>
                      {/* --------------------------------------------
                        SUB EVENT LABEL
                        -------------------------------------------- */}

                      <Form.Label className={styles.inputLabel}>
                        Select Participants for {subEvent.SubEventTitle}
                        <span className={styles.required}>*</span>
                      </Form.Label>

                      {/* --------------------------------------------
                        CHECKBOX LIST
                        -------------------------------------------- */}

                      <div className="border rounded p-3 d-flex flex-wrap gap-3 bg-white">
                        {selectedTeamMembers.length === 0 ? (
                          <div className="text-muted">
                            Please select team members first.
                          </div>
                        ) : (
                          selectedTeamMembers.map((user) => {
                            const userId = String(user.id);

                            const isSelected =
                              selectedParticipants.includes(userId);

                            /*
                             * If required count is reached,
                             * disable only UNSELECTED users.
                             *
                             * Selected users remain enabled so
                             * user can uncheck them.
                             */
                            const isDisabled =
                              selectedParticipants.length >= requiredMembers &&
                              !isSelected;

                            return (
                              <Form.Check
                                key={userId}
                                type="checkbox"
                                id={`subevent-${subEvent.Id}-user-${userId}`}
                                label={user.text}
                                checked={isSelected}
                                disabled={isDisabled}
                                onChange={(e) =>
                                  handleParticipantChange(
                                    userId,
                                    e.target.checked,
                                  )
                                }
                                className="mb-2"
                              />
                            );
                          })
                        )}
                      </div>

                      {/* --------------------------------------------
                        SELECTION INFORMATION
                        -------------------------------------------- */}

                      <span className={styles.note}>
                        Selected {selectedParticipants.length} of{" "}
                        {requiredMembers} required member
                        {requiredMembers > 1 ? "s" : ""} for{" "}
                        {subEvent.SubEventTitle}
                      </span>
                    </Form.Group>
                  </Col>
                );
              })}
            </Row>
            {/* code for register now button */}
            {registrationError && (
              <div className="alert alert-danger mt-3">{registrationError}</div>
            )}
            <Button
              className={`btn d-block mx-auto px-5 d-flex justify-content-center align-items-center mt-4 ${styles.registerBtn}`}
              onClick={() => {
                handleTeamRegistration().catch((error) => {
                  console.error("Team registration failed:", error);
                });
              }}
              disabled={registering}
            >
              <span>{registering ? "Registering..." : "Register Now"}</span>
              {!registering && (
                <i className="bi bi-arrow-right-circle-fill ms-2" />
              )}
              {registering && (
                <span
                  className="spinner-border spinner-border-sm ms-2"
                  role="status"
                  aria-hidden="true"
                />
              )}
            </Button>
            {/* end of code for register now button */}
          </div>
        </Col>
      </Row>
    </Container>
  );
};

export default Registration;
