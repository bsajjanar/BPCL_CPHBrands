import * as React from "react";
import { Carousel, Modal } from "react-bootstrap";
import styles from "./MyViewBrand.module.scss";
// import '@fontsource/inter';              // default (400)
// import '@fontsource/inter/500.css';
// import '@fontsource/inter/600.css';
// import '@fontsource/inter/700.css'; 

interface Props {
  show: boolean;
  onClose: () => void;
  item: any;
  attachments?: { FileName: string; ServerRelativeUrl: string }[];
}

const PreviewBrandModal: React.FC<Props> = ({
  show,
  onClose,
  item,
  attachments = [],
}) => {
  if (!item) return null;

  //  Build image list from attachments (Thumbnail + Picture1/2/3)
  const getFileUrl = (fileName: string) => {
    const f = attachments.find((x) => x.FileName === fileName);
    return f?.ServerRelativeUrl || "";
  };

  // const images: string[] = [];

  // if (item.Thumbnail) images.push(getFileUrl(item.Thumbnail));
  // const filteredImages = images.filter((x) => x);

  const images: { url: string; caption: string }[] = [];

  if (item.Thumbnail) {
    const url = getFileUrl(item.Thumbnail);
    if (url) {
      images.push({
        url: url + `?v=${new Date().getTime()}`,
        caption: item.ThumbnailCaption || "",
      });
    }
  }

  const filteredImages = images.filter((x) => x.url);

  const openRelatedSite = () => {
    const url =
      typeof item?.RelatedSiteURL === "string"
        ? item.RelatedSiteURL
        : item?.RelatedSiteURL?.Url;

    if (url) {
      window.open(url, "_blank");
    }
  };

  // const formatISTDate = (dateValue: string) => {
  //   if (!dateValue) return "-";

  //   return new Date(dateValue).toLocaleDateString("en-GB", {
  //     timeZone: "Asia/Kolkata",
  //     day: "2-digit",
  //     month: "short",
  //     year: "numeric",
  //   });
  // };

  return (
    <Modal show={show} onHide={onClose} size="lg" centered>
      <Modal.Header closeButton>
        <Modal.Title className={styles.pageTitle}>{item.Title}</Modal.Title>
      </Modal.Header>

      <Modal.Body className={`p-3 ${styles.modalBody}`}>
        {/*  Carousel */}
        {filteredImages.length > 0 && (
          <Carousel
            interval={3000}
            controls={false}
            indicators={false}
            pause="hover"
            nextIcon={
              <span
                aria-hidden="true"
                className="carousel-control-next-icon"
                style={{ filter: "invert(1)" }}
              />
            }
            prevIcon={
              <span
                aria-hidden="true"
                className="carousel-control-prev-icon"
                style={{ filter: "invert(1)" }}
              />
            }
          >
            {filteredImages.map((img, i) => (
              <Carousel.Item key={i}>
                <img
                  className="d-block w-100"
                  src={img.url}
                  alt="Brand"
                  onClick={openRelatedSite}
                  style={{
                    height: "auto",
                    width: "100%",
                    objectFit: "scale-down",
                    display: "block",
                    margin: "0 auto",
                    cursor: "pointer",
                  }}
                />
                {img.caption && (
                  <Carousel.Caption
                    style={{
                      // position: "absolute",
                      // bottom: "0",
                      // left: "0",
                      // width: "100%",
                      background: "rgba(0, 0, 0, 0.55)",
                      padding: "10px 15px",
                      textAlign: "center",
                      color: "white",
                    }}
                  >
                    <p className="mb-0 mt-0">{img.caption}</p>
                  </Carousel.Caption>
                )}
              </Carousel.Item>
            ))}
          </Carousel>
        )}

        {/*  Content */}
        <div className="p-1 mt-3">
          <p className="mb-2">{/* {formatISTDate(item.EventDate)} */}</p>
        </div>
      </Modal.Body>
    </Modal>
  );
};

export default PreviewBrandModal;
 