import * as React from "react";
import { useEffect, useState } from "react";

import styles from "./BpclEventDetails.module.scss";
import type { IBpclEventDetailsProps } from "./IBpclEventDetailsProps";
import { Row, Button, Col, Container ,Modal  } from "react-bootstrap";
import "bootstrap/dist/css/bootstrap.min.css";
import "bootstrap-icons/font/bootstrap-icons.css";
import "@fontsource/inter";
import "@fontsource/inter/500.css";
import "@fontsource/inter/600.css";
import "@fontsource/inter/700.css";
// import banner from "../assets/banner.png";
// import img from "../assets/img.jpg";
import banner6 from "../assets/banner6.png";
// import { useNavigate } from "react-router-dom";
// import Registration from "./Registration";
// import EventSubmitDocs from "./EventSubmitDocs";
import Registration from "./Registration";
import {
  EventService,
  IEventDetails,
  ISubEventDetails,
  IEventParticipantCount
} from "../Service/EventService";


const BpclEventDetails: React.FC<IBpclEventDetailsProps> = (props) => {
  const [showNewPage, setShowNewPage] = useState(false);
  const [showSuccessModal, setShowSuccessModal] = useState(false);

  const [event, setEvent] = useState<IEventDetails | undefined>(undefined);
  const [subEvents, setSubEvents] = useState<ISubEventDetails[]>([]);
  const [participantCount, setParticipantCount] = useState<IEventParticipantCount | undefined>(undefined);
  const [loading, setLoading] = useState<boolean>(true);
  const [error, setError] = useState<string>("");

  const [registering, setRegistering] = useState(false);
  const [alreadyRegistered, setAlreadyRegistered] = useState(false);

  const [showShareModal, setShowShareModal] = useState(false);
  const [linkCopied, setLinkCopied] = useState(false);

  


  /* =========== GET EVENT ID FROM URL =========== */

  const getEventIdFromUrl = (): number | null => {
    const params = new URLSearchParams(window.location.search);
    const eventId = params.get("EventID");
    if (!eventId) {
      return null;
    }

    const parsedId = Number(eventId);
    return Number.isInteger(parsedId) && parsedId > 0
    ? parsedId
    : null;
  };

  /* ===========format event date to dd-mm-yyyy format =========== */

  const formatDate = (
        dateValue?: string
      ): string => {

        if (!dateValue) {
          return "Not available";
        }

        const date = new Date(dateValue);

        if (isNaN(date.getTime())) {
          return "Not available";
        }

        return date.toLocaleDateString(
          "en-GB",
          {
            day: "2-digit",
            month: "short",
            year: "numeric"
          }
        );
      };
/* ===========   Registration color code ============*/
/* =========== CHECK REGISTRATION STATUS =========== */

const isRegistrationOpen = (): boolean => {
  if (
    !event?.RegistrationStartDate ||
    !event?.RegistrationEndDate
  ) {
    return false;
  }

  const today = new Date();

  const startDate = new Date(event.RegistrationStartDate);
  const endDate = new Date(event.RegistrationEndDate);

  // Compare dates only - ignore time
  today.setHours(0, 0, 0, 0);
  startDate.setHours(0, 0, 0, 0);
  endDate.setHours(0, 0, 0, 0);

  return today >= startDate && today <= endDate;
};
  /* ==============  GET EVENT DETAILS FROM SERVICE PAGE ============== */
  useEffect(() => {

  const loadEventData = async (): Promise<void> => {
    try 
    {
      setLoading(true);
      setError("");
      const eventId = getEventIdFromUrl();
      if (!eventId) {
        setError("EventID is missing or invalid.");
        return;
      }
      const eventService = new EventService(props.sp);
      const [
        eventData,
        subEventData,
        participantData,
         registrationStatus
      ] = await Promise.all([

        eventService.getEventById(eventId),
        eventService.getSubEventsByEventId(eventId),
        eventService.getEventParticipantCount(eventId),
         // Check logged-in user registration
        eventService.isUserAlreadyRegistered(eventId)
      ]);

      setEvent(eventData);
      setSubEvents(subEventData);
      setParticipantCount(participantData);
      // Store registration status
      setAlreadyRegistered(registrationStatus);
    }
    catch (err) {
      console.error( "Error loading event details:",  err);
      setError( "Unable to load event details." );
    }
    finally {
      setLoading(false);
    }
  };
  void loadEventData();
}, [props.sp]);


if (showNewPage && event) {
  return (
    <Registration
        event={event}
        subEvents={subEvents}
        context={props.context}
        sp={props.sp}
        onBack={() => setShowNewPage(false)}
        onRegistered={() => {
          setShowNewPage(false);
          setShowSuccessModal(true);
        }}
      />
  );
}

  if (loading) {
  return (
    <Container fluid>
      <div className="text-center py-5">
        Loading event details...
      </div>
    </Container>
  );
}

  if (error || !event) {
    return (
      <Container fluid>
        <div className="text-center py-5">
          {error || "Event not found."}
        </div>
      </Container>
    );
  }
  const registrationOpen = isRegistrationOpen();

  /*  =======================Register individual event participant ====================== */

const handleIndividualRegistration = async (): Promise<void> => {

  if (!event) {
    return;
  }
  try {
    setRegistering(true);
    const eventService = new EventService(props.sp);
    await eventService.registerIndividualParticipant(
      event.Id
    );
    // Registration saved successfully
    setShowSuccessModal(true);
  }
  catch (err) {
    console.error( "Registration failed:", err );
    const message =
      err instanceof Error
        ? err.message
        : "Unable to register for the event.";
    alert(message);
  }
  finally {
    setRegistering(false);
  }
};

/*   shared event functionality  */

/* ================= SHARE EVENT ================= */

// const handleShareEvent = (): void => {

//       if (!event) {
//         return;
//       }

//       const eventUrl = window.location.href;

//       const subject = encodeURIComponent(
//         `Event Shared With You - ${event.EventTitle}`
//       );

//       const body = encodeURIComponent(
//           `Hello,

//           An event has been shared with you.

//           Event: ${event.EventTitle}

//           View Event:
//           ${eventUrl}

//           Regards,
//           BPCL Events`
//             );

//       const outlookUrl =
//         `https://outlook.office.com/mail/deeplink/compose` +
//         `?subject=${subject}` +
//         `&body=${body}`;

//       window.open(
//         outlookUrl,
//         "OutlookCompose",
//         "width=900,height=700,resizable=yes,scrollbars=yes"
//       );
//     };

const handleShareEvent = (): void => {
  setShowShareModal(true);
};

const handleCopyEventLink = async (): Promise<void> => {
  try {
    await navigator.clipboard.writeText(window.location.href);

    setLinkCopied(true);

    // Change back to "Copy link" after 2 seconds
    setTimeout(() => {
      setLinkCopied(false);
    }, 2000);

  } catch (error) {
    console.error("Unable to copy event link:", error);
  }
};


  return (
    <Container fluid>
      <div className="d-flex justify-content-between align-items-center mt-2 mb-4">
        <div className="d-flex align-items-center">
          <button className={`${styles.backButton} me-3`}>
            <i className={`bi bi-chevron-left ${styles.backIcon}`} />
          </button>

          <h2 className={styles.eventName}>{event.EventTitle}</h2>
        </div>

       <Button
          onClick={handleShareEvent}
          className={styles.shareButton}
        >
          <i className="bi bi-share me-2"></i>
          Copy Event Link
        </Button>

      </div>

      {/* <Row> */}
      <Row>
        <Col xs={12} lg={8}>
          <Row>
            <Col>
              {/* <img src={banner6} alt="Event" className={styles.eventImage} /> */}
              {event.EventBannerImage?.serverRelativeUrl ? (
                <img
                  src={
                    event.EventBannerImage.serverRelativeUrl.startsWith("http")
                      ? event.EventBannerImage.serverRelativeUrl
                      : `${window.location.origin}${event.EventBannerImage.serverRelativeUrl}`
                  }
                  alt={event.EventTitle}
                  className={styles.eventImage}
                />
              ) : (
                <img
                  src={banner6}
                  alt={event.EventTitle}
                  className={styles.eventImage}
                />
              )}
              <div className={styles.sectionTitle}>
                <h2 className={styles.subheading}>About</h2>
              </div>

              <div className={styles.sectionContentHeading}>
                About the Event
              </div>

              <div className={`${styles.sectionContent} mt-2`}>
                {event.EventDescription}
              </div>
            </Col>
          </Row>

        <Row className="mt-4">

  {/* SUB EVENTS - SHOW ONLY WHEN AVAILABLE */}
  {subEvents.length > 0 && (
    <Col md={6}>
      <div className={styles.sectionsubEvent}>
        Sub Events
      </div>

      {subEvents.map((subEvent) => (
        <div key={subEvent.Id}>
          <div className={`${styles.subEventTitle} mt-3`}>
            {subEvent.SubEventTitle}
          </div>

          <div className={`${styles.subEventDescription} mt-2`}>
            {subEvent.SubEventDescription}
          </div>
        </div>
      ))}
    </Col>
  )}

  {/* RULES & REGULATIONS */}
  <Col md={subEvents.length > 0 ? 6 : 12}>
    <div className={styles.sectionsubEvent}>
      Rules & Regulations
    </div>

    {/* TEXT */}
    {event.RulesAndRegualtionType === "Text" && (
      <div className={`${styles.subEventDescription} mt-2`}>
        {event.RulesAndRegualtionText ||
          "No rules and regulations available."}
      </div>
    )}

    {/* IMAGE */}
    {event.RulesAndRegualtionType === "Image" && (
      event.RulesAndRegualtionImage?.serverRelativeUrl ? (
        <img
          src={
            event.RulesAndRegualtionImage.serverRelativeUrl.startsWith("http")
              ? event.RulesAndRegualtionImage.serverRelativeUrl
              : `${window.location.origin}${event.RulesAndRegualtionImage.serverRelativeUrl}`
          }
          alt="Rules & Regulations"
          className={`img-fluid ${styles.eventRulesImage}`}
        />
      ) : (
        <div className={`${styles.subEventDescription} mt-2`}>
          Rules & Regulations image is not available.
        </div>
      )
    )}
  </Col>

</Row>
        </Col>

        <Col xs={12} lg={4}>
          <div className={`${styles.card} p-3 mt-4 mt-lg-0`}>
            <div className="row align-items-center">
              <div className="col-auto">
                <div className={styles.iconBox}>
                  <i className="bi bi-arrow-right-square fs-3" />
                </div>
              </div>


            <div className="col">
              {/* EVENT STATUS */}
              <h5
                className={
                  registrationOpen
                    ? styles.registrationOpen
                    : styles.registrationClosed
                }
              >
                {registrationOpen
                  ? "Registration Open"
                  : "Registration Closed"}
              </h5>
      {/* PARTICIPANT COUNT */}
          <div className="d-flex flex-wrap align-items-stretch gap-2">
              {/* INDIVIDUAL */}
              {participantCount?.EventParticipantType === "Individual" && (
                <div className="d-flex flex-column justify-content-center">
                  <div>
                    <span className={styles.count}>
                      {participantCount.MemberCount}
                    </span>
                    <span className={styles.label}>
                      {" "}Members
                    </span>
                  </div>
                  <small className={styles.subText}>
                    Registered
                  </small>
                </div>
              )}

            {/* TEAM */}
            {participantCount?.EventParticipantType === "Team" && (
              <>
                {/* TEAM COUNT */}
                <div className="d-flex flex-column justify-content-center">
                  <div>
                    <span className={styles.count}>
                      {participantCount.TeamCount}
                    </span>
                    <span className={styles.label}>
                      {" "}Teams
                    </span>
                  </div>
                  <small className={styles.subText}>
                    Registered
                  </small>
                </div>
                {/* SEPARATOR */}
                <div
                  className="vr opacity-100"
                  style={{ minHeight: "40px" }}
                />
                {/* MEMBER COUNT */}
                <div className="d-flex flex-column justify-content-center">
                  <div>
                    <span className={styles.count}>
                      {participantCount.MemberCount}
                    </span>
                    <span className={styles.label}>
                      {" "}Members
                    </span>
                  </div>
                  <small className={styles.subText}>
                    Registered
                  </small>
                </div>
              </>
            )}
          </div>
    </div>
  </div>

        {/* REGISTRATION END DATE */}
          {registrationOpen && (
          <p className={`${styles.notice} mt-3 mb-3`}>
            {alreadyRegistered
              ? "You are already registered for this event."
              : `Registration closes on ${formatDate(
                  event.RegistrationEndDate
                )}. Register now.`}
          </p>
        )}

     {/* REGISTER BUTTON */}
      {registrationOpen && (
      <Button
        className={`btn w-100 d-flex justify-content-center align-items-center ${styles.registerBtn}`}
        disabled={alreadyRegistered || registering}
        onClick={() => {

          if (alreadyRegistered) {
            return;
          }
         if (event.EventParticipantType === "Individual") {
            handleIndividualRegistration().catch((error) => {
              console.error("Individual registration failed:", error);
            });
          }
          else if (event.EventParticipantType === "Team") {
            setShowNewPage(true);
          }
        }}
      >

        {registering ? (
          <>
            <span>Registering...</span>
            <span
                className="spinner-border spinner-border-sm ms-2"
                role="status"
                aria-hidden="true"
              />
            </>
           )  : alreadyRegistered ? (
            <>
              <span>Already Registered</span>
            </>
           ) : (
            <>
              <span>Register Now</span>
              <i className="bi bi-arrow-right-circle-fill ms-2" />
            </>
        )}
        </Button>
        )}

</div>
          <div className={`${styles.card} p-3 mt-4`}>
            <div className={styles.header}>
              <div className={styles.organizerIconBox}>
                <i className="bi bi-person fs-3" />
              </div>
              <h5 className={styles.eventTitle}>Event Organizer</h5>
            </div>
            <div className={styles.infoList}>
              <div className={styles.infoItem}>
                <i className={`bi bi-person ${styles.icon}`} />
                {event.EventOrganiser?.Title || "Not available"}
              </div>
              <div className={styles.infoItem}>
                <i className={`bi bi-diagram-3 ${styles.icon}`} />
                {event.EventOrganizerDepartment || "Not available"}
              </div>
              <div className={styles.infoItem}>
                <i className={`bi bi-envelope ${styles.icon}`} />
                <a
                  href={
                    event.EventOrganizerEmail
                      ? `mailto:${event.EventOrganizerEmail}`
                      : undefined
                  }
                >
                  {event.EventOrganizerEmail || "Not available"}
                </a>
              </div>

              <div className={styles.infoItem}>
                <i className={`bi bi-telephone ${styles.icon}`} />
               <a
                href={
                  event.EventOrganizerPhoneNumber
                    ? `tel:${event.EventOrganizerPhoneNumber}`
                    : undefined
                }
              >
                {event.EventOrganizerPhoneNumber || "Not available"}
</a>
              </div>
            </div>

            <Button className={`${styles.profileBtn} w-100`}>
              View Organizer Profile
            </Button>
          </div>

          <div className={`${styles.card} p-3 mt-4`}>
            <div className={styles.header}>
              <div className={styles.organizerIconBox}>
                <i className="bi bi-calendar2-event fs-3" />
              </div>

              <h5 className={styles.eventTitle}>Event Details</h5>
            </div>

            <div className={styles.eventDetailsinfoList}>
              <div className={styles.eventDetailsinfoItem}>
                <div className={styles.left}>
                  <i className={`bi bi-calendar ${styles.icon}`} />
                  <span>Event Date</span>
                </div>
                <span className={styles.value}>
                   {formatDate(event.EventStartDate)}
                    {" to "}
                    {formatDate(event.EventEndDate)}
                </span>
              </div>

              <div className={styles.eventDetailsinfoItem}>
                <div className={styles.left}>
                  <i className={`bi bi-clock ${styles.icon}`} />
                  <span>Registration Open</span>
                </div>
                <span className={styles.value}> {formatDate(event.RegistrationStartDate)}</span>
              </div>

              <div className={styles.eventDetailsinfoItem}>
                <div className={styles.left}>
                  <i className={`bi bi-calendar-x ${styles.icon}`} />
                  <span>Registration Close</span>
                </div>
                <span className={styles.value}> {formatDate(event.RegistrationEndDate)}</span>
              </div>

              <div className={styles.eventDetailsinfoItem}>
                <div className={styles.left}>
                  <i className={`bi bi-people ${styles.icon}`} />
                  <span>Event Participant Type</span>
                </div>
                <span className={styles.value}>  {event.EventParticipantType || "Not available"}</span>
              </div>

            {/* TEAM DETAILS - SHOW ONLY FOR TEAM EVENTS */}
              {event.EventParticipantType === "Team" && (
                <>
                  <div className={styles.eventDetailsinfoItem}>
                    <div className={styles.left}>
                      <i className={`bi bi-people ${styles.icon}`} />
                      <span>Maximum Members In Team</span>
                    </div>

                    <span className={styles.value}>
                      {event.MaxTeamMembers ?? "Not available"}
                    </span>
                  </div>

                  <div className={styles.eventDetailsinfoItem}>
                    <div className={styles.left}>
                      <i className={`bi bi-people ${styles.icon}`} />
                      <span>Mandatory Members In Team</span>
                    </div>

                    <span className={styles.value}>
                      {event.MandatoryMember ?? "Not available"}
                    </span>
                  </div>
                </>
              )}

            </div>
          </div>

          {/* attachment card section */}
          {/* EVENT ATTACHMENTS */}

{event.Attachments?.length > 0 && (
  <div className={`${styles.card} p-3 mt-4`}>

    <div className={styles.header}>

      <div className={styles.organizerIconBox}>
        <i className="bi bi-paperclip fs-3" />
      </div>

      <h5 className={styles.eventTitle}>
        Attachments
      </h5>

    </div>

    <div className={styles.infoList}>

      {event.Attachments.map((attachment) => (

        <div
          key={attachment.ServerRelativeUrl}
          className={styles.infoItem}
        >

          <i
            className={`bi bi-file-earmark ${styles.icon}`}
          />

          <a
            href={attachment.ServerRelativeUrl}
            target="_blank"
            rel="noopener noreferrer"
          >
            {attachment.FileName}
          </a>

        </div>

      ))}

    </div>

  </div>
)}
          {/* end of attachment card section */}
        </Col>
      </Row>

      <div className={`${styles.footerSection} mt-5`}>
        <div className={styles.footerContent}>
          <div className={styles.footerLeft}>
            © {new Date().getFullYear()} Bharat Petroleum Corporation Limited
          </div>

          <div className={styles.footerRight}>
            <a href="#">Privacy Policy</a>
            <a href="#">Terms of Use</a>
          </div>
        </div>
      </div>

      <Modal
              show={showSuccessModal}
              onHide={() => setShowSuccessModal(false)}
              centered
            >
              <Modal.Body>
                <div className={styles.successContainer}>
                  <div className={styles.successCircle}>
                    <i className="bi bi-check-lg"/>
                  </div>
 
                  <h2>Thank You!</h2>
 
                  <h5>Registered successfully!</h5>
 
                  {/* <p>Participant ID : #BPCLEVENT001</p> */}
 
                  <div className={styles.successDivider}/>
 
                  <Button
                    className={styles.homeBtn}
                    onClick={() => setShowSuccessModal(false)}
                  >
                    ok
                  </Button>
                </div>
              </Modal.Body>
            </Modal>

<Modal
  show={showShareModal}
  onHide={() => setShowShareModal(false)}
  centered
  className={styles.shareModal}
>
  <Modal.Header closeButton className={styles.shareModalHeader}>
    <Modal.Title className={styles.shareModalTitle}>
         <i className={`bi bi-link-45deg ${styles.shareHeaderIcon}`}></i>
      Share Event
    </Modal.Title>
  </Modal.Header>

  <Modal.Body className={styles.shareModalBody}>

    {/* <div className={styles.shareIcon}>
      <i className="bi bi-link-45deg"></i>
    </div> */}

    <div className={styles.shareHeading}>
      Copy event link
    </div>

    <div className={styles.shareDescription}>
      Anyone with the link can open this event page.
    </div>

    <div className={styles.shareLinkContainer}>

      <input
        type="text"
        className={styles.shareLinkInput}
        value={window.location.href}
        readOnly
        onFocus={(e) => e.target.select()}
      />

     <Button
          className={styles.copyLinkButton}
          onClick={handleCopyEventLink}
        >
          {linkCopied ? (
            <>
              <i className="bi bi-check-lg me-2"></i>
              Link copied
            </>
          ) : (
            <>
              <i className="bi bi-copy me-2"></i>
              Copy link
            </>
          )}
        </Button>

    </div>

  </Modal.Body>
</Modal>     

    </Container>
    // </section>
  );
};

export default BpclEventDetails;
