import * as React from "react";
import { useEffect, useState, useRef } from "react";
//import "@fontsource/inter";
import "@fontsource/inter/500.css";
import "@fontsource/inter/600.css";
import "@fontsource/inter/700.css";

import { Form, Row, Col, Card, Button } from "react-bootstrap";
import styles from "./MyViewBrand.module.scss";
import PopupModal from "../services/PopupModel";
import PeoplePickerCustom, { Option } from "../services/PeoplePicker";
import { BrandService } from "../services/BrandService";

interface Props {
  context: any;
  form: any;
  setForm: (data: any) => void;

  onBack: () => void;
  onSaveDraft: () => Promise<void>;
  onSubmit: () => Promise<void>;
  onPreviewPopup: () => void;

  editId: number | null;

  refreshList?: () => Promise<void>;

  service: BrandService;

  setThumbnailFile: React.Dispatch<React.SetStateAction<File | null>>;
  thumbnailFile: File | null;
  attachmentLinks: { FileName: string; ServerRelativeUrl: string }[];
}
 
const BrandEditForm: React.FC<Props> = ({
  context,
  form,
  setForm,
  editId,
  onBack,
  refreshList,

  onSaveDraft,
  onSubmit,
  attachmentLinks,
  service,
  onPreviewPopup,
  setThumbnailFile,
  thumbnailFile,
}) => {
  // dropdown data like CreateEvent
  const [approvers, setApprovers] = useState<any[]>([]);

  const [contentManagers, setContentManagers] = useState<any[]>([]);
  const [selectedContentManager, setSelectedContentManager] =
    useState<string>("");

  // ViewBy custom picker
  const [viewBy, setViewBy] = useState<Option | null>(null);

  const [isEventCreator, setIsEventCreator] = useState(false);
  const [isApprover, setIsApprover] = useState(false);
  const [isPrimaryCM, setIsPrimaryCM] = useState(false);
  const [currentUserId, setCurrentUserId] = useState<number>(0);

  const [urlError, setUrlError] = useState<string>("");

  const [showPopup, setShowPopup] = useState(false);
  const [popupType, setPopupType] = useState<"success" | "danger" | "confirm">(
    "success",
  );
  const [popupMessage, setPopupMessage] = useState("");
  const [confirmAction, setConfirmAction] = useState<
    (() => Promise<void>) | null
  >(null);

  const commentRef = useRef<HTMLTextAreaElement>(null);

  useEffect(() => {
    const adjustHeight = (textarea: HTMLTextAreaElement | null) => {
      if (textarea) {
        textarea.style.height = "auto";
        textarea.style.height = textarea.scrollHeight + "px";
      }
    };

    adjustHeight(commentRef.current);
  }, []);

  // load approvers + content managers + role checks + ViewBy defaults
  useEffect(() => {
    const loadPeopleData = async () => {
      try {
        //  Get current user's Team dynamically

        const sbu = await service.getCurrentUserSBUFromGraph();

        if (!sbu) {
          console.log("No SBU mapped");
          return;
        }

         let teamName = sbu.trim();

      if (teamName === "HRS" || teamName === "HRD" || teamName === "HUMAN RESOURCES") {
        teamName = "HUMAN RESOURCES";
      }

        //  Validate mapping
        const isValid = await service.isUserPartOfSbuTeam(teamName);

        if (!isValid) {
          console.log("User not mapped in TeamCMList");
          showActionPopup("User not mapped in TeamCMList.", "danger");

          return;
        }

        const currentUserId = await service.getCurrentUserId();
        // --- Save current user id ---
        setCurrentUserId(currentUserId);

        // --- Role checks FIRST ---
        const creator = await service.isCurrentUserEventCreator();
        setIsEventCreator(creator);

        const cm = await service.isCurrentUserPrimaryContentManager(teamName);
        setIsPrimaryCM(cm);

        

        const profileInfo = await service.getLoggedInUserProfileInfo();
        const managerUser = profileInfo?.reportingManagerUser;

        // // Existing team approver check
        const approverFromTeam = await service.isCurrentUserApprover(teamName);

        const isAssignedApprover = form.AssignTo?.[0] === currentUserId;

        setIsApprover(approverFromTeam || isAssignedApprover);

        // check role end

        // setting dropdown
        const appr = await service.getApproversByTeam(teamName);

        if (managerUser?.Id) {
          const alreadyExists = appr.some((u: any) => u.Id === managerUser.Id);
          if (!alreadyExists) {
            appr.unshift(managerUser); // add manager at top
          }
        }

        const itemAuthorId = form?.AuthorId || null;

        // Remove only creator from dropdown
        let finalApprovers = appr.filter((u: any) => u.Id !== itemAuthorId);

        //  Ensure PendingWith user exists in dropdown
        const pendingId = form?.AssignTo?.[0];

        if (pendingId) {
          const exists = finalApprovers.some((u: any) => u.Id === pendingId);

          if (!exists) {
            try {
              const pendingUser =
                await service.sp.web.siteUsers.getById(pendingId)();
              finalApprovers.unshift(pendingUser);
            } catch (e) {
              console.log("Pending user load error", e);
            }
          }
        }

        setApprovers(finalApprovers);

        // --- Load Content Managers ---
        const cms = await service.getContentManagersByTeam(teamName);
        setContentManagers(cms);

        if (form.FollowOnActionBy?.length > 0) {
          setSelectedContentManager(String(form.FollowOnActionBy[0]));
        }

        //  Load ViewBy user/group
        if (form.ViewBy?.length > 0) {
          const id = Number(form.ViewBy[0]);

          try {
            const user = await service.sp.web.siteUsers.getById(id)();

            setViewBy({
              label: `${user.Title}${user.Email ? ` (${user.Email})` : ""}`,
              value: user.Id,
              type: "User",
              title: user.Title,
              email: user.Email,
              loginName: user.LoginName,
            });
          } catch (err) {
            try {
              const group = await service.sp.web.siteGroups.getById(id)();

              setViewBy({
                label: `${group.Title} (Group)`,
                value: group.Id,
                type: "Group",
                title: group.Title,
              });
            } catch (e) {
              console.log("ViewBy load error (user/group)", e);
              setViewBy(null);
            }
          }
        }

        //  Load DLGroup (for edit mode binding)
      } catch (e) {
        console.log("People load error", e);
      }
    };

    loadPeopleData();
  }, [form?.AuthorId, form?.AssignTo, form?.FollowOnActionBy, form?.Status]);

  const pendingWithId = form.PendingWith?.[0] || null;
  const isPendingWithMe = pendingWithId === currentUserId;
  const assignedtoId = form.AssignTo?.[0] || null;

  const FollowOnActionById = form.FollowOnActionBy?.[0] || null;

  const currentStatus = (form.Status || "").toString().trim().toLowerCase();

  // ---------------- STATUS ----------------

  const isDraft = currentStatus === "draft";
  const isPendingCreator = currentStatus === "pendingwithcreator";
  const isPendingLM = currentStatus === "pendingwithlm";
  const isPendingCM = currentStatus === "pendingwithcm";

  const isFinalStatus =
    currentStatus === "rejected" || currentStatus === "published";

  // ---------------- CREATOR ----------------
  // const canCreatorEdit = isEventCreator && (isDraft || isPendingCreator);
  const canCreatorEdit =
    isEventCreator &&
    form.AuthorId === currentUserId &&
    (isDraft || isPendingCreator);

  // ---------------- LM ----------------
  const canShowLMButtons = isPendingLM && isApprover && isPendingWithMe;

  // ---------------- CM ----------------
  const canShowCMButtons = isPendingCM && isPrimaryCM && isPendingWithMe;
  //const canShowCMButtons = isPendingCM && isPendingWithMe;

  const isCMOwnDraft =
    isPrimaryCM && form.AuthorId === currentUserId && isDraft;

  // ---------------- SAVE ----------------
  const canShowSaveButton =
    !isFinalStatus && (canCreatorEdit || canShowLMButtons || isCMOwnDraft);

  // ---------------- SUBMIT (ONLY CREATOR+cm) ----------------
  //const canShowSubmitButton = !isFinalStatus && canCreatorEdit;

  const canShowSubmitButton =
    !isFinalStatus && (canCreatorEdit || isCMOwnDraft);

  // ---------------- DELETE ----------------
  const canShowDeleteButton =
    !isFinalStatus && (canCreatorEdit || canShowLMButtons || isCMOwnDraft);

  // ---------------- APPROVE / REJECT ----------------
  const canShowApproveRejectButtons =
    !isFinalStatus && (canShowLMButtons || canShowCMButtons);

  // ---------------- FIELD EDITABLE ----------------
  //const canEditFields = canCreatorEdit || canShowLMButtons || canShowCMButtons;
  const canEditFields = canCreatorEdit || canShowLMButtons;

  const disableWorkflowDropdowns = !canEditFields || canShowLMButtons;

  // ---------------- COMMENT EDIT ----------------

  // CM can edit comment only when PendingWithCM and assigned to them
  const canCMEditComment =
    isPrimaryCM && isPendingCM && isPendingWithMe && !isFinalStatus;

  // Final comment permission
  const canEditComment = canEditFields || canCMEditComment;

  // for approve, reject and delete
  // const updateStatus = async (newStatus: string) => {
  //   if (!editId) return;

  //   try {
  //     await service.updateEvent(editId, {
  //       Status: newStatus,
  //     });

  //     setForm({ ...form, Status: newStatus });
  //   } catch (error) {
  //     console.log(" updateStatus error:", error);
  //   }
  // };

  const formatRequestNumber = (id: number | null) => {
    if (!id) return "-";
    const padded = ("00000000" + id.toString()).slice(-8);
    return `RQ${padded}`;
  };

  const showActionPopup = (
    msg: string,
    type: "success" | "danger" = "success",
  ) => {
    setPopupType(type);
    setPopupMessage(`Request Number: ${formatRequestNumber(editId)} - ${msg}`);
    setShowPopup(true);
  };

  // Approve
  // const onApprove = async () => {
  //   if (!editId) return;

  //   try {
  //     // LM / Approver
  //     if (isApprover && isPendingLM && isPendingWithMe) {
  //       if (!editId) return;

  //       // Save ALL fields + move workflow in ONE update
  //       await service.updateEvent(editId, {
  //         Title: form.Title,

  //         RelatedSiteURL: form.RelatedSiteURL
  //           ? {
  //               Url: form.RelatedSiteURL,
  //               Description: form.RelatedSiteURL,
  //             }
  //           : null,

  //         AssignToId: form.AssignTo?.[0] || null,
  //         FollowOnActionById: form.FollowOnActionBy?.[0] || null,

  //         ViewById: form.ViewBy?.[0] || null,

  //         Thumbnail: thumbnailFile ? thumbnailFile.name : form.Thumbnail,
  //         ThumbnailCaption: form.ThumbnailCaption,

  //         AdditionalInformation1: form.AdditionalInformation1,
  //         AdditionalInformation2: form.AdditionalInformation2,
  //         AdditionalInformation3: form.AdditionalInformation3,

  //         Comments: form.Comments,

  //         //  Workflow Move
  //         Status: "PendingWithCM",
  //         PendingWithId: FollowOnActionById ? Number(FollowOnActionById) : null,
  //       });

       

  //       await new Promise((r) => setTimeout(r, 300));
  //       const newFiles: File[] = [];

  //       if (thumbnailFile) newFiles.push(thumbnailFile);

  //       if (newFiles.length > 0) {
  //         await service.uploadAttachments(editId, newFiles);
  //       }

  //       showActionPopup("Approved Successfully");
  //       return;
  //     }

  //     // CM → Publish
  //     if (isPrimaryCM && isPendingCM && isPendingWithMe) {
  //       await service.updateEvent(editId, {
  //         Status: "Published",
  //         PublishedDate: new Date().toISOString(),
  //         PendingWithId: null,
  //       });

  //       showActionPopup("Published Successfully");

  //       return;
  //     }

  //     showActionPopup("You are not allowed to Approve.", "danger");
  //   } catch (e) {
  //     console.log("Approve error:", e);
  //     showActionPopup("Approve failed.", "danger");
  //   }
  // };
  const onApprove = async () => {
  if (!editId) return;

  try {
    // LM / Approver
    if (isApprover && isPendingLM && isPendingWithMe) {

      const approverId = form.AssignTo?.[0];
      const cmId = form.FollowOnActionBy?.[0];
      const isSamePerson = approverId && cmId && approverId === cmId;

      //  If LM and CM are SAME → Direct Publish
      if (isSamePerson) {

        await service.updateEvent(editId, {
          Title: form.Title,

          RelatedSiteURL: form.RelatedSiteURL
            ? {
                Url: form.RelatedSiteURL,
                Description: form.RelatedSiteURL,
              }
            : null,

          AssignToId: form.AssignTo?.[0] || null,
          FollowOnActionById: form.FollowOnActionBy?.[0] || null,

          ViewById: form.ViewBy?.[0] || null,

          Thumbnail: thumbnailFile ? thumbnailFile.name : form.Thumbnail,
          ThumbnailCaption: form.ThumbnailCaption,

          AdditionalInformation1: form.AdditionalInformation1,
          AdditionalInformation2: form.AdditionalInformation2,
          AdditionalInformation3: form.AdditionalInformation3,

          Comments: form.Comments,

          // Direct Publish 
          Status: "Published",
          PublishedDate: new Date().toISOString(),
          PendingWithId: null,
        });

        await new Promise((r) => setTimeout(r, 300));

        const newFiles: File[] = [];
        if (thumbnailFile) newFiles.push(thumbnailFile);

        if (newFiles.length > 0) {
          await service.uploadAttachments(editId, newFiles);
        }

        showActionPopup("Published Successfully"); 
        return;
      }

      //  Normal LM → CM flow
      await service.updateEvent(editId, {
        Title: form.Title,

        RelatedSiteURL: form.RelatedSiteURL
          ? {
              Url: form.RelatedSiteURL,
              Description: form.RelatedSiteURL,
            }
          : null,

       AssignToId: form.AssignTo?.[0] || null,
       FollowOnActionById: form.FollowOnActionBy?.[0] || null,

        ViewById: form.ViewBy?.[0] || null,

        Thumbnail: thumbnailFile ? thumbnailFile.name : form.Thumbnail,
        ThumbnailCaption: form.ThumbnailCaption,

        AdditionalInformation1: form.AdditionalInformation1,
        AdditionalInformation2: form.AdditionalInformation2,
        AdditionalInformation3: form.AdditionalInformation3,

        Comments: form.Comments,

        Status: "PendingWithCM",
         PendingWithId: FollowOnActionById ? Number(FollowOnActionById) : null,
      }); 

      await new Promise((r) => setTimeout(r, 300));

      const newFiles: File[] = [];
      if (thumbnailFile) newFiles.push(thumbnailFile);

      if (newFiles.length > 0) {
        await service.uploadAttachments(editId, newFiles);
      }

      showActionPopup("Approved Successfully");
      return;
    }

    // CM → Publish
    if (isPrimaryCM && isPendingCM && isPendingWithMe) {
      await service.updateEvent(editId, {
        Status: "Published",
        PublishedDate: new Date().toISOString(),
        PendingWithId: null,
      });

      showActionPopup("Published Successfully");
      return;
    }

    showActionPopup("You are not allowed to Approve.", "danger");
  } catch (e) {
    console.log("Approve error:", e);
    showActionPopup("Approve failed.", "danger");
  }
};

  const onReject = async () => {
    if (!editId) return;

    if (!form.Comments || !form.Comments.trim()) {
      setPopupType("danger");
      setPopupMessage("Comment is required before this action.");
      setShowPopup(true);
      return;
    }

    setPopupType("confirm");
    setPopupMessage(
      `Request Number: ${formatRequestNumber(editId)} - Are you sure you want to Reject this brand?`,
    );

    setConfirmAction(() => async () => {
      try {
        // await updateStatus("Rejected");
        await service.updateEvent(editId, {
          Status: "Rejected",
          PendingWithId: null,
          Comments: form.Comments,
        });
        setPopupType("success");
        setPopupMessage(
          `Request Number: ${formatRequestNumber(editId)} - Rejected Successfully.`,
        );
        setShowPopup(true);
      } catch (e) {
        console.log(" reject error:", e);
        setPopupType("danger");
        setPopupMessage(
          `Request Number: ${formatRequestNumber(editId)} - reject failed.`,
        );
        setShowPopup(true);
      }
    });

    setShowPopup(true);
  };

  // Delete
  const onDelete = async () => {
    if (!editId) return;

    setPopupType("confirm");
    setPopupMessage(
      `Request Number: ${formatRequestNumber(editId)} - Are you sure you want to delete this brand permanently?`,
    );

    setConfirmAction(() => async () => {
      try {
        await service.deleteEventPermanently(editId);

        setPopupType("success");
        setPopupMessage(
          `Request Number: ${formatRequestNumber(editId)} - Deleted permanently.`,
        );
        setShowPopup(true);
      } catch (e) {
        console.log(" delete error:", e);
        setPopupType("danger");
        setPopupMessage(
          `Request Number: ${formatRequestNumber(editId)} - Delete failed.`,
        );
        setShowPopup(true);
      }
    });

    setShowPopup(true);
  };

  // ReAssign (with Confirm)
  const onReAssign = async () => {
    if (!editId) return;

    if (!form.Comments || !form.Comments.trim()) {
      setPopupType("danger");
      setPopupMessage("Comment is required before this action.");
      setShowPopup(true);
      return;
    }

    const creatorId = form.AuthorId;
    const approverId = assignedtoId;

    if (!creatorId || !approverId) {
      showActionPopup("CreatorId or approverId not found.", "danger");
      return;
    }

    // Show confirm popup
    setPopupType("confirm");
    setPopupMessage(
      `Request Number: ${formatRequestNumber(
        editId,
      )} - Are you sure you want to Re-Assign this Request?`,
    );

    setConfirmAction(() => async () => {
      try {
        // --- LM → Send back to Creator ---
        if (isApprover && isPendingLM && isPendingWithMe) {
          await service.updateEvent(editId, {
            Status: "PendingWithCreator",
            PendingWithId: creatorId,
            Comments: form.Comments,
          });
        }

        // --- CM → Send back to LM ---
        else if (isPrimaryCM && isPendingCM && isPendingWithMe) {
          await service.updateEvent(editId, {
            Status: "PendingWithLM",
            PendingWithId: approverId,
            Comments: form.Comments,
            IsReassigned: true,
          });
        }

        // 🔹 IMPORTANT — reset confirm state first
        setConfirmAction(null);

        // 🔹 Show success popup (this was missing before)
        setPopupType("success");
        setPopupMessage(
          `Request Number: ${formatRequestNumber(
            editId,
          )} - Re-Assigned Successfully.`,
        );
        setShowPopup(true);
      } catch (e) {
        console.log("ReAssign error:", e);
        setConfirmAction(null);
        setPopupType("danger");
        setPopupMessage(
          `Request Number: ${formatRequestNumber(editId)} - Re-Assign failed.`,
        );
        setShowPopup(true);
      }
    });

    setShowPopup(true);
  };

  /* ================= UI ================= */
  const isValidUrl = (url: string): boolean => {
    if (!url) return false;

    const pattern = new RegExp(
      "^(https?:\\/\\/)" +
        '((([a-zA-Z0-9$-_@.&+!*"(),]|(%[0-9a-fA-F][0-9a-fA-F]))+\\.)+' +
        "([a-zA-Z]{2,}))" +
        "(\\:[0-9]{1,5})?" +
        "(\\/.*)?$",
      "i",
    );

    return pattern.test(url.trim());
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

  return (
    <section className={`${styles.editNews} py-4`}>
      <Card className={`${styles.cardCommon} p-1 p-sm-3 p-md-4`}>
        <Card.Body>
          <h4 className={styles.pageTitle}>{"Edit Brand"}</h4>

          <Form>
            <Row className="g-3">
              {/* TITLE */}
              <Col xs={12}>
                <Form.Group>
                  <Form.Label className={styles.floatingLabelStyle}>
                    Title <span className={styles.required}>*</span>
                  </Form.Label>
                  <Form.Control
                    className={styles.inputBox}
                    value={form.Title || ""}
                    maxLength={255}
                    disabled={!canEditFields}
                    onChange={(e) => {
                      if (!canEditFields) return;

                      handleValidatedInput(e.target.value, (val) =>
                        setForm({ ...form, Title: val }),
                      );
                    }}
                    onPaste={handleValidatedPaste}
                  />
                  <small style={{ color: (form.Title || "").length > 250 ? "red" : "#666" }}>
  {(form.Title || "").length}/255 characters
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
                    value={form.RelatedSiteURL || ""}
                    disabled={!canEditFields}
                    onChange={(e) => {
                      if (!canEditFields) return;

                      const value = e.target.value.trim();
                      setForm({ ...form, RelatedSiteURL: value });

                      if (!isValidUrl(value)) {
                        setUrlError("Enter valid URL (http/https only).");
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
              {/* ConfidentialityIndex */}
              <Col xs={12} sm={12} md={6}>
                <Form.Group>
                  <Form.Label className={styles.floatingLabelStyle}>
                    Confidentiality Index{" "}
                    {/* <span className={styles.required}>*</span> */}
                  </Form.Label>

                  <Form.Control
                    disabled
                    className={styles.inputBox}
                    type="text"
                    value={form.ConfidentialityIndex?.Label || "Confidential"}
                    readOnly
                  />
                </Form.Group>
              </Col>

              {/* ArchivalPolicy */}
              <Col xs={12} sm={6} md={6}>
                <Form.Group>
                  <Form.Label className={styles.floatingLabelStyle}>
                    Archival Policy
                    {/* <span className={styles.required}>*</span> */}
                  </Form.Label>

                  <Form.Control
                    disabled
                    className={styles.inputBox}
                    type="text"
                    value={
                      form.ArchivalPolicy?.Label || "As Per Company Policy"
                    }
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
                    value={form.AssignTo?.[0] || ""}
                    disabled={disableWorkflowDropdowns}
                    onChange={(e) => {
                      const val = e.target.value;

                      setForm({
                        ...form,
                        AssignTo: val ? [Number(val)] : [],
                      });
                    }}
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
                    value={selectedContentManager}
                    disabled={disableWorkflowDropdowns}
                    onChange={(e) => {
                      const val = e.target.value;
                      setSelectedContentManager(val);

                      setForm({
                        ...form,
                        FollowOnActionBy: val ? [Number(val)] : [],
                      });
                    }}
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

              {/* VIEW BY */}
              <Col md={4}>
                <Form.Label className={styles.floatingLabelStyle}>
                  View By
                </Form.Label>
                {canEditFields ? (
                  <PeoplePickerCustom
                    context={context}
                    isClearable={true}
                    selectedValue={viewBy}
                    onChange={(val) =>
                      setForm({
                        ...form,
                        ViewBy: val ? [Number((val as any).value)] : [],
                      })
                    }
                  />
                ) : (
                  <Form.Group>
                    <Form.Control
                      className={styles.inputBox}
                      disabled
                      value={viewBy?.label || ""}
                    />
                  </Form.Group>
                )}
              </Col>
            </Row>
            {/* THUMBNAIL */}
            <Row className="mt-1 g-3">
              {/* Thumbnail */}
              <Col xs={12} md={6}>
                <Form.Group controlId="thumbnail">
                  <Form.Label className={styles.floatingLabelStyle}>
                    Upload Thumbnail{" "}
                    <span className={styles.required}>*</span>{" "}
                  </Form.Label>

                  <Form.Control
                    className={styles.inputBox}
                    type="file"
                    disabled={!canEditFields}
                    accept=".bmp,.gif,.png,.jpg,.jpeg"
                    onChange={async (
                      e: React.ChangeEvent<HTMLInputElement>,
                    ) => {
                      if (!canEditFields) return;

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
                        setPopupType("danger");
                        setPopupMessage(
                          "Invalid file type. Allowed: bmp, gif, png, jpg, jpeg",
                        );
                        setShowPopup(true);
                        e.target.value = "";
                        return;
                      }

                      /* ---------- SIZE CHECK ---------- */
                      if (file.size > 2 * 1024 * 1024) {
                        setPopupType("danger");
                        setPopupMessage("Image must be less than 2MB");
                        setShowPopup(true);
                        e.target.value = "";
                        return;
                      }

                      /* ---------- RATIO CHECK (16:9) ---------- */
                      // const validRatio = await validateImageRatio(file, 16 / 9);

                      // if (!validRatio) {
                      //   setPopupType("danger");
                      //   setPopupMessage(
                      //     "Thumbnail must be 16:9 ratio (example 1280×720)",
                      //   );
                      //   setShowPopup(true);
                      //   e.target.value = "";
                      //   return;
                      // }

                      /* ---------- SUCCESS ---------- */
                      setThumbnailFile(file);
                      setForm({ ...form, Thumbnail: file.name });
                    }}
                  />
                  <small>
                    (Image should be less than 2MB and allowed bmp, gif, png,
                    jpg, jpeg)
                  </small>

                  {form.Thumbnail && (
                    <div className="mt-2">
                      <small className="text-muted">
                        Saved File: {form.Thumbnail}
                      </small>
                    </div>
                  )}
                </Form.Group>
              </Col>

              {/* ThumbnailCaption */}
              <Col xs={12} md={6}>
                <Form.Group controlId="thumbnailCaption">
                  <Form.Label className={styles.floatingLabelStyle}>
                    Thumbnail Caption
                  </Form.Label>
                  <Form.Control
                    className={styles.inputBox}
                    type="text"
                    placeholder="Thumbnail caption"
                    value={form.ThumbnailCaption || ""}
                    disabled={!canEditFields}
                    onChange={(e) => {
                      if (!canEditFields) return;

                      handleValidatedInput(e.target.value, (val) =>
                        setForm({ ...form, ThumbnailCaption: val }),
                      );
                    }}
                    onPaste={handleValidatedPaste}
                  />
                </Form.Group>
              </Col>
            </Row>

            {/* Additional info + Comments */}

            <Row className="mt-1 g-3">
              <Col xs={12} sm={6} md={4}>
                <Form.Group controlId="additionalInfo1" className="">
                  <Form.Label className={styles.floatingLabelStyle}>
                    Additional Info 1
                  </Form.Label>

                  <Form.Control
                    className={styles.inputBox}
                    type="text"
                    value={form.AdditionalInformation1 || ""}
                    disabled={!canEditFields}
                    onChange={(e) => {
                      if (!canEditFields) return;

                      handleValidatedInput(e.target.value, (val) =>
                        setForm({
                          ...form,
                          AdditionalInformation1: val,
                        }),
                      );
                    }}
                    onPaste={handleValidatedPaste}
                  />
                </Form.Group>
              </Col>

              <Col xs={12} sm={6} md={4}>
                <Form.Group controlId="additionalInfo2" className="">
                  <Form.Label className={styles.floatingLabelStyle}>
                    Additional Info 2
                  </Form.Label>
 
                  <Form.Control
                    className={styles.inputBox}
                    type="text"
                    value={form.AdditionalInformation2 || ""}
                                        disabled={!canEditFields}
                    onChange={(e) => {
                      if (!canEditFields) return;

                      handleValidatedInput(e.target.value, (val) =>
                        setForm({
                          ...form,
                          AdditionalInformation2: val,
                        }),
                      );
                    }}
                    onPaste={handleValidatedPaste}
                  />
                </Form.Group>
              </Col>

              <Col xs={12} sm={6} md={4}>
                <Form.Group controlId="additionalInfo3" className="">
                  <Form.Label className={styles.floatingLabelStyle}>
                    Additional Info 3
                  </Form.Label>

                  <Form.Control
                    className={styles.inputBox}
                    type="text"
                    value={form.AdditionalInformation3 || ""}
                    disabled={!canEditFields}
                    onChange={(e) => {
                      if (!canEditFields) return;

                      handleValidatedInput(e.target.value, (val) =>
                        setForm({
                          ...form,
                          AdditionalInformation3: val,
                        }),
                      );
                    }}
                    onPaste={handleValidatedPaste}
                  />
                </Form.Group>
              </Col>
            </Row>

            <Row className="mt-1 g-3">
              <Col>
                <Form.Group controlId="comments" className="">
                  <Form.Label className={styles.floatingLabelStyle}>
                    Comment
                  </Form.Label>

                  <Form.Control
                    as="textarea"
                    ref={commentRef}
                    value={form.Comments || ""}
                    disabled={!canEditComment}
                    style={{
                      minHeight: "50px",
                      resize: "none",
                      overflow: "hidden",
                    }}
                    onChange={(e) => {
                      if (!canEditComment) return;

                      e.target.style.height = "auto";
                      e.target.style.height = `${Math.max(e.target.scrollHeight, 50)}px`;

                      handleValidatedInput(e.target.value, (val) =>
                        setForm({ ...form, Comments: val }),
                      );
                    }}
                    onPaste={handleValidatedPaste}
                  />
                </Form.Group>
              </Col>
            </Row>

            {/* ================= BUTTONS ================= */}

            {/* Buttons */}
            <Row className="mt-4">
              <div className="d-flex flex-column flex-md-row gap-2">
                {/* Preview */}
                <Button
                  className={`${styles.primaryOutlineBtn} btn`}
                  onClick={onPreviewPopup}
                >
                  Preview
                </Button>

                {/* Save */}
                {canShowSaveButton && (
                  <Button
                    className={`${styles.primaryBtn} btn`} 
                    // onClick={onSaveDraft}
                    onClick={async () => {
                      if (urlError) {
                        setPopupType("danger");
                        setPopupMessage(urlError);
                        setShowPopup(true);
                        return;
                      }
                      await onSaveDraft();
                    }}
                  >
                    Save
                  </Button>
                )}

                <div className="ms-md-auto d-flex flex-column flex-md-row gap-2">
                  {/* Approve / Reject / Reassign */}
                  {canShowApproveRejectButtons && (
                    <>
                      <Button
                        className={styles.reassignBtn}
                        onClick={onReAssign}
                      >
                        ReAssign
                      </Button>

                      <Button className={styles.approveBtn} onClick={onApprove}>
                        Approve
                      </Button>

                      <Button className={styles.rejectBtn} onClick={onReject}>
                        Reject
                      </Button>
                    </>
                  )}

                  {/* Delete */}
                  {canShowDeleteButton && (
                    <Button
                      variant="outline-danger"
                      className={styles.deleteBtn}
                      onClick={onDelete}
                    >
                      Delete
                    </Button>
                  )}

                  {/* Cancel */}
                  <Button
                    className={`${styles.primaryOutlineBtn} btn`}
                    onClick={onBack}
                  >
                    Cancel
                  </Button>

                  {/* Submit */}
                  {canShowSubmitButton && (
                    <Button
                      className={`${styles.primaryBtn} btn`}
                      // onClick={onSubmit}
                      onClick={async () => {
                        if (urlError) {
                          setPopupType("danger");
                          setPopupMessage(urlError);
                          setShowPopup(true);
                          return;
                        }
                        await onSubmit();
                      }}
                    >
                      Submit
                    </Button>
                  )}
                </div>
              </div>
            </Row>
          </Form>
        </Card.Body>
      </Card>

      {/* Popup Modal */}
      <PopupModal
        show={showPopup}
        type={popupType}
        message={popupMessage}
        onClose={async (result?: "yes" | "no") => {
          // Cancel clicked
          if (popupType === "confirm" && result === "no") {
            setConfirmAction(null);
            setShowPopup(false);
            return;
          }

          // Confirm YES clicked
          if (popupType === "confirm" && result === "yes" && confirmAction) {
            const action = confirmAction;
            setConfirmAction(null); // 🔹 clear first
            setShowPopup(false); // 🔹 close confirm popup FIRST
            await action(); // 🔹 run reassignment → will show SUCCESS popup
            return;
          }

          // Normal close (OK button)
          setShowPopup(false);

          if (popupType === "success") {
            if (refreshList) await refreshList();
            onBack();
          }
        }}
      />
    </section>
  );
};

export default BrandEditForm;
 