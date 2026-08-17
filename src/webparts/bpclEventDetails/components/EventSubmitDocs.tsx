import * as React from "react";
import { useState } from "react";
import { Container, Row, Col, Form, Button } from "react-bootstrap";
import styles from "./EventSubmitDocs.module.scss";
import trophy from "../assets/trophy.png";
import "bootstrap/dist/css/bootstrap.min.css";
import "bootstrap-icons/font/bootstrap-icons.css";
import banner6 from "../assets/banner6.png";

const rules = [
  "Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. Ut enim ad minim veniam, quis nostrud exercitation ullamco laboris nisi ut aliquip ex ea commodo consequat.",

  "Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. Ut enim ad minim veniam, quis nostrud exercitation ullamco laboris nisi ut aliquip ex ea commodo consequat.",

  "Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. Ut enim ad minim veniam, quis nostrud exercitation ullamco laboris nisi ut aliquip ex ea commodo consequat.",

  "Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. Ut enim ad minim veniam, quis nostrud exercitation ullamco laboris nisi ut aliquip ex ea commodo consequat.",
];

const EventSubmitDocs = () => {
  const [selectedFiles, setSelectedFiles] = useState<File[]>([]);

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files && e.target.files.length > 0) {
      setSelectedFiles(Array.from(e.target.files));
    }
  };
  const removeFile = (index: number) => {
    const updatedFiles = selectedFiles.filter((_, i) => i !== index);
    setSelectedFiles(updatedFiles);

    if (updatedFiles.length === 0) {
      const fileInput = document.getElementById(
        "eventDocUpload",
      ) as HTMLInputElement;

      if (fileInput) {
        fileInput.value = "";
      }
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

              <h2 className={styles.ModalTitleName}>Tech & Innovation Expo</h2>
            </div>
            {/* Header */}
            <div className="d-flex align-items-center justify-content-between">
              <div className="flex-grow-1 pe-4">
                {/* <h3 className={styles.ModalTitleName}>
                  Tech & Innovation Expo
                </h3> */}

                <p className={`${styles.ModalDescription} mt-2`}>
                  Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed
                  do eiusmod tempor incididunt ut labore et dolore magna aliqua.
                  Ut enim ad minim veniam, quis nostrud exercitation ullamco
                  laboris nisi ut aliquip ex ea commodo consequat.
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

              <div className="row g-2">
                <div className="col-6 col-md-3">
                  <div className={styles.detailItem}>
                    <div className={styles.yellowiconBox}>
                      <i className="bi bi-calendar-event"></i>
                    </div>

                    <div>
                      <small>Event Date</small>
                      <h6>24th Jun 2025</h6>
                    </div>
                  </div>
                </div>

                <div className="col-6 col-md-3">
                  <div className={styles.detailItem}>
                    <div className={styles.yellowiconBox}>
                      <i className="bi bi-calendar-plus"></i>
                    </div>

                    <div>
                      <small>Submission Open</small>
                      <h6>14th Jun 2025</h6>
                    </div>
                  </div>
                </div>

                <div className="col-6 col-md-3">
                  <div className={styles.detailItem}>
                    <div className={styles.yellowiconBox}>
                      <i className="bi bi-calendar-x"></i>
                    </div>

                    <div>
                      <small>Submission Close</small>
                      <h6>20th Jun 2025</h6>
                    </div>
                  </div>
                </div>

                <div className="col-6 col-md-3">
                  <div className={styles.detailItem}>
                    <div className={styles.yellowiconBox}>
                      <i className="bi bi-people"></i>
                    </div>

                    <div>
                      <small>No. of Docs to Submit</small>
                      <h6>1</h6>
                    </div>
                  </div>
                </div>
              </div>
            </div>

            {/* Rules */}
            <div className={`${styles.customCard} mt-4`}>
              <h4 className="section-title mb-4">Rules & Regulations</h4>

              {rules.map((item, index) => (
                <div className={styles.ruleItem} key={index}>
                  <div className={styles.checkIcon}>
                    <i className="bi bi-check-lg"></i>
                  </div>

                  <p>{item}</p>
                </div>
              ))}
              <img
                src={banner6}
                alt="Event"
                className={`img-fluid ${styles.eventRulesImage}`}
              />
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
              <div className={styles.line}></div>

              <h2 className={styles.heading}>Submit Documents</h2>

              <div className={styles.line}></div>
            </div>
            <p className={styles.modalRightDescription}>
              Submit the Documents for Stage1 of Sub-Event1
            </p>
            <Row>
              <Col xs={12} md={12}>
                <Form.Group>
                  <Form.Label>Upload the Document Here</Form.Label>

                  <Form.Control
                    multiple
                    id="eventDocUpload"
                    type="file"
                    onChange={handleFileChange}
                  />

                  {selectedFiles.map((file, index) => (
                    <div className={styles.filePreview} key={index}>
                      <div className={styles.fileIcon}>
                        <i className="bi bi-file-earmark"></i>
                      </div>

                      <span className={styles.fileName}>{file.name}</span>

                      <button
                        type="button"
                        className={styles.removeFileBtn}
                        onClick={() => removeFile(index)}
                      >
                        <i className="bi bi-x-circle-fill"></i>
                      </button>
                    </div>
                  ))}
                </Form.Group>
              </Col>
            </Row>{" "}
            <Button
              className={`btn d-block mx-auto px-5 d-flex justify-content-center align-items-center mt-4 ${styles.registerBtn}`}
            >
              <span>Submit</span>
              <i className="bi bi-check-circle ms-2"></i>
            </Button>
          </div>
        </Col>
      </Row>
    </Container>
  );
};

export default EventSubmitDocs;
