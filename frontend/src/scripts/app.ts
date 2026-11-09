import { ApiError, formatBytes, uploadWorkbooks } from "./api";

const MAX_FILE_BYTES = 25 * 1024 * 1024;
const MAX_TOTAL_BYTES = 100 * 1024 * 1024;
const MAX_FILES = 12;

function byId<T extends HTMLElement>(id: string): T | null {
  return document.getElementById(id) as T | null;
}

function showStatus(message: string, kind: "info" | "error" | "success") {
  const element = byId<HTMLDivElement>("upload-status");
  if (!element) return;
  element.className = `alert ${kind}`;
  element.textContent = message;
  element.classList.remove("hidden");
}

function initUploadPage() {
  const form = byId<HTMLFormElement>("upload-form");
  if (!form) return;

  const input = byId<HTMLInputElement>("file-input");
  const dropzone = byId<HTMLLabelElement>("dropzone");
  const fileMeta = byId<HTMLParagraphElement>("file-meta");
  const fileList = byId<HTMLUListElement>("file-list");
  const button = byId<HTMLButtonElement>("upload-button");

  if (!input || !dropzone || !fileMeta || !fileList || !button) return;

  let selectedFiles: File[] = [];

  const totalBytes = () =>
    selectedFiles.reduce((sum, file) => sum + file.size, 0);

  const render = () => {
    fileList.replaceChildren();
    selectedFiles.forEach((file, index) => {
      const item = document.createElement("li");
      const label = document.createElement("span");
      label.textContent = `${index + 1}. ${file.name} · ${formatBytes(file.size)}`;
      const remove = document.createElement("button");
      remove.type = "button";
      remove.className = "ghost";
      remove.textContent = "Remove";
      remove.addEventListener("click", () => {
        selectedFiles.splice(index, 1);
        render();
      });
      item.append(label, remove);
      fileList.append(item);
    });

    button.disabled = selectedFiles.length === 0;
    if (selectedFiles.length === 0) {
      fileMeta.textContent = "";
      return;
    }
    fileMeta.textContent = `${selectedFiles.length} file${
      selectedFiles.length === 1 ? "" : "s"
    } selected · ${formatBytes(totalBytes())} total. Workbooks are merged in this order.`;
  };

  const addFiles = (files: File[]) => {
    const accepted: File[] = [];
    const rejected: string[] = [];

    for (const file of files) {
      if (!file.name.toLowerCase().endsWith(".xlsx")) {
        rejected.push(`${file.name}: choose an .xlsx workbook`);
        continue;
      }
      if (file.size > MAX_FILE_BYTES) {
        rejected.push(
          `${file.name}: ${formatBytes(file.size)} exceeds the 25 MB per-file limit`,
        );
        continue;
      }
      accepted.push(file);
    }

    if (selectedFiles.length + accepted.length > MAX_FILES) {
      showStatus(`Select at most ${MAX_FILES} workbooks at a time.`, "error");
      return;
    }

    if (totalBytes() + accepted.reduce((sum, file) => sum + file.size, 0) > MAX_TOTAL_BYTES) {
      showStatus("The selected workbooks exceed the 100 MB total limit.", "error");
      return;
    }

    selectedFiles = [...selectedFiles, ...accepted];
    render();

    if (rejected.length > 0) {
      showStatus(rejected.join("; "), "error");
    } else if (accepted.length > 0) {
      showStatus(
        `${accepted.length} workbook${accepted.length === 1 ? "" : "s"} added.`,
        "info",
      );
    }
  };

  input.addEventListener("change", () => {
    addFiles(Array.from(input.files ?? []));
    input.value = "";
  });

  for (const eventName of ["dragenter", "dragover"]) {
    dropzone.addEventListener(eventName, (event) => {
      event.preventDefault();
      dropzone.classList.add("is-dragging");
    });
  }

  for (const eventName of ["dragleave", "dragend"]) {
    dropzone.addEventListener(eventName, () => {
      dropzone.classList.remove("is-dragging");
    });
  }

  dropzone.addEventListener("drop", (event) => {
    event.preventDefault();
    dropzone.classList.remove("is-dragging");
    addFiles(Array.from(event.dataTransfer?.files ?? []));
  });

  form.addEventListener("submit", async (event) => {
    event.preventDefault();
    if (selectedFiles.length === 0) {
      showStatus("Choose at least one .xlsx workbook first.", "error");
      return;
    }

    button.disabled = true;
    const originalLabel = button.textContent;
    button.textContent =
      selectedFiles.length > 1
        ? "Uploading, merging, and inspecting…"
        : "Uploading and inspecting…";
    showStatus(
      selectedFiles.length > 1
        ? `Uploading ${selectedFiles.length} workbooks. Merging and recalculating may take a minute or two.`
        : "Uploading and inspecting the workbook. This may take a few seconds.",
      "info",
    );

    try {
      const response = await uploadWorkbooks(selectedFiles);
      showStatus("Inspection complete. Opening the job…", "success");
      window.location.assign(`/jobs/${encodeURIComponent(response.job_id)}`);
    } catch (error) {
      const message =
        error instanceof ApiError
          ? error.message
          : "The workbook could not be uploaded.";
      showStatus(message, "error");
      button.disabled = false;
      button.textContent = originalLabel;
    }
  });

  render();
}

if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", initUploadPage, { once: true });
} else {
  initUploadPage();
}
