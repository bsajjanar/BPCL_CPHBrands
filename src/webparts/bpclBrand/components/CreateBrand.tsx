import * as React from "react";
import { useState, useEffect } from "react";
//import "@fontsource/inter"; // default (400)
import "@fontsource/inter/500.css";
import "@fontsource/inter/600.css";
import "@fontsource/inter/700.css";

import styles from "./MyViewBrand.module.scss";
import { Form, Row, Col, Card, Button } from "react-bootstrap";

import PeoplePicker, { Option } from "../services/PeoplePicker";
import PopupModal from "../services/PopupModel";
import { BrandService } from "../services/BrandService";

interface Props {
  context: any;
  form: any;
  setForm: (data: any) => void;
  service: BrandService;
  onBack: () => void;
  onEditAfterSave: (id: number) => void;
}

const CreateBrand: React.FC<Props> = ({
  context,
  service,
  onBack,
  onEditAfterSave,
}) => {
  /* ================= STATE ================= */

  const [title, setTitle] = useState("");

  const [relatedUrl, setRelatedUrl] = useState("");

  const [approvers, setApprovers] = useState<any[]>([]);
  const [selectedApprover, setSelectedApprover] = useState<string>("");
  const [contentManagers, setContentManagers] = useState<any[]>([]);
  const [selectedContentManager, setSelectedContentManager] =
    useState<string>("");

  const [addInfo1, setAddInfo1] = useState<string>("");
  const [addInfo2, setAddInfo2] = useState<string>("");
  const [addInfo3, setAddInfo3] = useState<string>("");
  const [comments, setComments] = useState<string>("");
  const [thumbnailFile, setThumbnailFile] = useState<File | null>(null);
  const [thumbnailCaption, setThumbnailCaption] = useState<string>("");

  const [viewBy, setViewBy] = useState<Option | null>(null);

  const [department, setDepartment] = useState<string>("");
  const [urlError, setUrlError] = useState<string>("");

  const [showPopup, setShowPopup] = useState(false);
  const [popupMessage, setPopupMessage] = useState("");
  const [popupType, setPopupType] = useState<"success" | "danger">("success");

  const [savedId, setSavedId] = useState<number | null>(null);

  /* ================= LOAD METADATA ================= */

     const confidentialTerm = {
  Label: "Confidential",
  TermGuid: "78e3abf4-3b6a-4fab-ba1c-baca497498cd",
  WssId: -1,
};

const archivalTerm = {
  Label: "As Per Company Policy",
  TermGuid: "93858a26-566e-485e-b8ac-8a480ffcf903",
  WssId: -1,
};



  useEffect(() => {
    const loadData = async () => {
      try {
        // 1️ Get SBU from Graph
        const sbu = await service.getCurrentUserSBUFromGraph();
        const IP = await service.getUserIP();

        console.log("SBU:", sbu);
        console.log("IP:", IP); 


        if (!sbu) {
          console.log("No SBU mapped in Graph"); 
          setApprovers([]);
          setContentManagers([]);
          return;
        }

         let teamName = sbu.trim();

      if (teamName === "HRS" || teamName === "HRD" || teamName === "HUMAN RESOURCES") {
        teamName = "HUMAN RESOURCES";
      }

        // 2️ Validate user is mapped in TeamCMList
        const isValid = await service.isUserPartOfSbuTeam(teamName);

        if (!isValid) {
          console.log("User not mapped in TeamCMList");
          setApprovers([]);
          setContentManagers([]);
          return;
        }

        // 3️ Load approvers & content managers
        let appr = await service.getApproversByTeam(teamName);

        const profileInfo = await service.getLoggedInUserProfileInfo();
        const managerUser = profileInfo?.reportingManagerUser;

        setDepartment(profileInfo?.department || "");

        if (managerUser?.Id) {
          const exists = appr.some((u: any) => u.Id === managerUser.Id);
          if (!exists) {
            appr.unshift(managerUser);
          }
        }

        const currentUserId = await service.getCurrentUserId();

        const filteredApprovers = appr.filter(
          (u: any) => u.Id !== currentUserId,
        );

        setApprovers(filteredApprovers);

        const cms = await service.getContentManagersByTeam(teamName);
        setContentManagers(cms);
      } catch (err) {
        console.log("Error loading team data", err);
      }
    };

    loadData();
  }, []);

  const isValidUrl = (url: string): boolean => {
    if (!url) return false;

    const pattern = new RegExp(
      "^(https?:\\/\\/)" + // require http/https
        '((([a-zA-Z0-9$-_@.&+!*"(),]|(%[0-9a-fA-F][0-9a-fA-F]))+\\.)+' +
        "([a-zA-Z]{2,}))" + // domain
        "(\\:[0-9]{1,5})?" + // port
        "(\\/.*)?$",
      "i",
    );

    return pattern.test(url.trim());
  };

  // validation msg
  const showError = (msg: string) => {
    window.scrollTo({ top: 0, behavior: "smooth" });
    setPopupType("danger");
    setPopupMessage(msg);
    setShowPopup(true);
  };

  const handleSave = async () => {
    /* ---------- BASIC REQUIRED ---------- */

    if (!title?.trim()) return showError("Title is required");

     if (title.trim().length > 255) {
    return showError("Title should not exceed 255 characters.");
  } 

    try {
      const result = await service.saveEvent(
        title,
        relatedUrl,
        addInfo1,
        addInfo2,
        addInfo3,
        comments,
        thumbnailFile,
        thumbnailCaption,
        selectedApprover,
        selectedContentManager,
        viewBy?.value || null,
        department,
        confidentialTerm,
  archivalTerm 
      );
 
      setPopupType("success");
      setPopupMessage(`Brand ${result.requestNumber} saved successfully.`);
      setSavedId(result.itemId);
      setShowPopup(true);

      /* Reset */
      setTitle("");
      setRelatedUrl("");

      setSelectedApprover("");
      setSelectedContentManager("");
    } catch (e) {
      console.error(e);
      setPopupType("danger");
      setPopupMessage("Error saving brand.");
      setShowPopup(true);
    }
  };

  // const validateImageRatio = (
  //   file: File,
  //   expectedRatio = 16 / 9,
  // ): Promise<boolean> => {
  //   return new Promise((resolve) => {
  //     const img = new Image();
  //     const url = URL.createObjectURL(file);

  //     img.onload = () => {
  //       const ratio = img.width / img.height;
  //       URL.revokeObjectURL(url);

  //       // allow small tolerance (±0.05)
  //       resolve(Math.abs(ratio - expectedRatio) < 0.05);
  //     };

  //     img.onerror = () => resolve(false);
  //     img.src = url;
  //   });
  // };

  /* ================= INPUT VALIDATION HELPER ================= */

  const allowedRegex = /^[A-Za-z0-9()&_\-+=\[\]{}:;'",.?/₹$!@%*\s]*$/;

  const handleValidatedInput = (
    value: string,
    updateFn: (val: string) => void,
  ) => {
    if (!allowedRegex.test(value)) return;
    updateFn(value);
  };

  const handleValidatedPaste = (
    e: React.ClipboardEvent<HTMLInputElement | HTMLTextAreaElement>,
  ) => {
    const paste = e.clipboardData.getData("text");
    if (!allowedRegex.test(paste)) {
      e.preventDefault();
    }
  };

  /* ================= UI ================= */

  return (
    <section className={`${styles.createNews} py-4`}>
      <Card className={`${styles.cardCommon} p-1 p-sm-3 p-md-4`}>
        <Card.Body>
          <h4 className={styles.pageTitle}>Brands</h4>

          <Form>
            {/* TITLE */}
            <Row className="g-3">
              <Col xs={12}>
                <Form.Group>
                  <Form.Label className={styles.floatingLabelStyle}>
                    Title <span className={styles.required}>*</span>
                  </Form.Label>
                  <Form.Control
                    className={styles.inputBox}
                    value={title}
                    maxLength={255}
                    onChange={(e) =>
                      handleValidatedInput(e.target.value, setTitle)
                    }
                    onPaste={handleValidatedPaste}
                  />
                   <small style={{ color: title.length > 250 ? "red" : "#666" }}>
    {title.length}/255 characters
  </small>
                </Form.Group>
              </Col>
            </Row>
            <Row className="mt-1 g-3">
              {/* RELATED URL */}
              <Col md={12}>
                <Form.Group>
                  <Form.Label className={styles.floatingLabelStyle}>
                    Related Site URL
                  </Form.Label>

                  <Form.Control
                    className={styles.inputBox}
                    value={relatedUrl}
                    onChange={(e) => {
                      const value = e.target.value.trim();
                      setRelatedUrl(value);

                      if (!isValidUrl(value)) {
                        setUrlError(
                          "Please enter a valid URL (http/https only).",
                        );
                      } else {
                        setUrlError("");
                      }
                    }}
                  />

                  {urlError && (
                    <div
                      style={{
                        color: "red",
                        fontSize: "12px",
                        marginTop: "2px",
                      }}
                    >
                      {urlError}
                    </div>
                  )}
                </Form.Group>
              </Col>
            </Row>
            <Row className="mt-1 g-3">
              {/* CONFIDENTIAL */}
              <Col md={6}>
                <Form.Group controlId="confidentialityIndex" className="">
                  <Form.Label className={styles.floatingLabelStyle}>
                    Confidentiality Index{" "}
                    {/* <span className={styles.required}>*</span> */}
                  </Form.Label>
                  <Form.Control
                    disabled
                    className={styles.inputBox}
                    type="text"
                    value={"Confidential"}
                    readOnly
                  />
                </Form.Group>
              </Col>

              {/* ARCHIVAL */}
              <Col md={6}>
                <Form.Group controlId="archivalPolicy" className="">
                  <Form.Label className={styles.floatingLabelStyle}>
                    Archival Policy
                    {/* <span className={styles.required}>*</span> */}
                  </Form.Label>
                  <Form.Control
                    disabled
                    className={styles.inputBox}
                    type="text"
                    value={"As Per Company Policy"}
                    readOnly
                  />
                </Form.Group>
              </Col>
            </Row>
            <Row className="mt-1 g-3">
              {/* APPROVER */}
              <Col md={4}>
                <Form.Group>
                  <Form.Label className={styles.floatingLabelStyle}>
                    Approver <span className={styles.required}>*</span>
                  </Form.Label>
                  <Form.Select
                    className={styles.inputBox}
                    required
                    value={selectedApprover}
                    onChange={(e) => setSelectedApprover(e.target.value)}
                  >
                    <option value="">Select</option>
                    {approvers.map((u) => (
                      <option key={u.Id} value={u.Id}>
                        {u.Title}
                      </option>
                    ))}
                  </Form.Select>
                </Form.Group>
              </Col>

              {/* CONTENT MANAGER */}
              <Col md={4}>
                <Form.Group>
                  <Form.Label className={styles.floatingLabelStyle}>
                    Content Manager <span className={styles.required}>*</span>
                  </Form.Label>

                  <Form.Select
                    className={styles.inputBox}
                    required
                    value={selectedContentManager}
                    onChange={(e) => setSelectedContentManager(e.target.value)}
                  >
                    <option value="">Select</option>
                    {contentManagers.map((u) => (
                      <option key={u.Id} value={u.Id}>
                        {u.Title}
                      </option>
                    ))}
                  </Form.Select>
                </Form.Group>
              </Col>

              {/* View By */}

              <Col md={4}>
                <Form.Label className={styles.floatingLabelStyle}>
                  View By
                </Form.Label>
                <PeoplePicker
                  context={context}
                  isClearable={true}
                  selectedValue={viewBy}
                  onChange={(val) =>
                    setViewBy(Array.isArray(val) ? (val[0] ?? null) : val)
                  }
                />
              </Col>
            </Row>

            <Row className="mt-1 g-3">
              <Col xs={12} md={6}>
                <Form.Group controlId="thumbnail">
                  <Form.Label className={styles.floatingLabelStyle}>
                    Upload Thumbnail <span className={styles.required}>*</span>
                  </Form.Label>
                  <Form.Control
                    className={styles.inputBox}
                    type="file"
                    required
                    accept=".bmp,.gif,.png,.jpg,.jpeg"
                    onChange={async (
                      e: React.ChangeEvent<HTMLInputElement>,
                    ) => {
                      const file = e.target.files?.[0];
                      if (!file) return;

                      /* ---------- EXTENSION CHECK ---------- */
                      const allowedExtensions = [
                        "bmp",
                        "gif",
                        "png",
                        "jpg",
                        "jpeg",
                      ];
                      const fileExt = file.name.split(".").pop()?.toLowerCase();

                      if (!fileExt || !allowedExtensions.includes(fileExt)) {
                        showError(
                          "Invalid file type. Allowed: bmp, gif, png, jpg, jpeg",
                        );
                        e.target.value = "";
                        return;
                      }

                      /* ---------- SIZE CHECK ---------- */
                      if (file.size > 2 * 1024 * 1024) {
                        showError("Image should be less than 2MB");
                        e.target.value = "";
                        return;
                      }

                      /* ---------- RATIO CHECK ---------- */
                      // const isValidRatio = await validateImageRatio(
                      //   file,
                      //   16 / 9,
                      // );
                      // if (!isValidRatio) {
                      //   showError(
                      //     "Thumbnail must be 16:9 ratio (example: 1280×720)",
                      //   );
                      //   e.target.value = "";
                      //   return;
                      // }

                      setThumbnailFile(file);
                    }}
                  />
                  <small>
                    (Image should be less than 2MB and allowed bmp, gif, png,
                    jpg, jpeg)
                  </small>
                </Form.Group>
              </Col>

              <Col xs={12} md={6}>
                <Form.Group controlId="thumbnailCaption">
                  <Form.Label className={styles.floatingLabelStyle}>
                    Thumbnail Caption
                  </Form.Label>
                  <Form.Control
                    className={styles.inputBox}
                    type="text"
                    placeholder="Thumbnail caption"
                    value={thumbnailCaption}
                    // onChange={(e) => setThumbnailCaption(e.target.value)}
                    onChange={(e) =>
                      handleValidatedInput(e.target.value, setThumbnailCaption)
                    }
                    onPaste={handleValidatedPaste}
                  />
                </Form.Group>
              </Col>
            </Row>

            {/* Additional Info & Comment */}

            <Row className="mt-1 g-3">
              {["1", "2", "3"].map((num, index) => (
                <Col key={num} xs={12} sm={6} md={4}>
                  <Form.Group controlId={`additionalInfo${num}`} className="">
                    <Form.Label className={styles.floatingLabelStyle}>
                      {`Additional Info ${num}`}
                    </Form.Label>

                    <Form.Control
                      className={styles.inputBox}
                      type="text"
                      placeholder={`Additional Info ${num}`}
                      value={
                        index === 0
                          ? addInfo1
                          : index === 1
                            ? addInfo2
                            : addInfo3
                      }
                      onChange={(e) => {
                        handleValidatedInput(e.target.value, (val) => {
                          if (index === 0) setAddInfo1(val);
                          if (index === 1) setAddInfo2(val);
                          if (index === 2) setAddInfo3(val);
                        });
                      }}
                      onPaste={handleValidatedPaste}
                    />
                  </Form.Group>
                </Col>
              ))}
            </Row>

            <Row className="mt-1 g-3">
              <Col>
                <Form.Group controlId="comment" className="">
                  <Form.Label className={styles.floatingLabelStyle}>
                    Comment
                  </Form.Label>

                  <Form.Control
                    as="textarea"
                    placeholder="Comment"
                    value={comments}
                    style={{
                      minHeight: "50px",
                      resize: "none",
                      overflow: "hidden",
                    }}
                    onChange={(e) => {
                      e.target.style.height = "auto";
                      e.target.style.height = `${Math.max(e.target.scrollHeight, 50)}px`;

                      handleValidatedInput(e.target.value, setComments);
                    }}
                    onPaste={handleValidatedPaste}
                  />
                </Form.Group>
              </Col>
            </Row>

            {/* BUTTONS */}
            <Row className="mt-4">
              <div className="d-flex justify-content-end gap-2">
                <Button
                  className={`${styles.primaryOutlineBtn}`}
                  onClick={onBack}
                >
                  Cancel
                </Button>

                <Button className={`${styles.primaryBtn}`} onClick={handleSave}>
                  Save
                </Button>
              </div>
            </Row>
          </Form>
        </Card.Body>
      </Card>

      <PopupModal
        show={showPopup}
        type={popupType}
        message={popupMessage}
        onClose={() => {
          setShowPopup(false);
          if (popupType === "success" && savedId) {
            onEditAfterSave(savedId);
          }
        }}
      />
    </section>
  );
};

export default CreateBrand;
 