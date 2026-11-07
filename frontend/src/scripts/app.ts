import { ApiError, formatBytes, uploadWorkbook } from "./api";

const MAX_BYTES = 25 * 1024 * 1024;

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
  const button = byId<HTMLButtonElement>("upload-button");

  if (!input || !dropzone || !fileMeta || !button) return;

  let selectedFile: File | null = null;

  const setFile = (file: File | null) => {
    selectedFile = file;
    button.disabled = !file;

    if (!file) {
      fileMeta.textContent = "";
      return;
    }

    if (!file.name.toLowerCase().endsWith(".xlsx")) {
      fileMeta.textContent = "Choose an .xlsx workbook. Macro-enabled files are not supported.";
      selectedFile = null;
      button.disabled = true;
      return;
    }

    if (file.size > MAX_BYTES) {
      fileMeta.textContent = `This file is ${formatBytes(file.size)}. The maximum upload size is 25 MB.`;
      selectedFile = null;
      button.disabled = true;
      return;
    }

    fileMeta.textContent = `${file.name} · ${formatBytes(file.size)}`;
  };

  input.addEventListener("change", () => {
    setFile(input.files?.[0] ?? null);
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
    const file = event.dataTransfer?.files?.[0] ?? null;
    if (!file) return;

    try {
      const transfer = new DataTransfer();
      transfer.items.add(file);
      input.files = transfer.files;
    } catch {
      // The selected file is still submitted from selectedFile.
    }
    setFile(file);
  });

  form.addEventListener("submit", async (event) => {
    event.preventDefault();
    if (!selectedFile) {
      showStatus("Choose an .xlsx workbook first.", "error");
      return;
    }

    button.disabled = true;
    const originalLabel = button.textContent;
    button.textContent = "Uploading and inspecting…";
    showStatus("Uploading and inspecting the workbook. This may take a few seconds.", "info");

    try {
      const response = await uploadWorkbook(selectedFile);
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

  setFile(input.files?.[0] ?? null);
}

if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", initUploadPage, { once: true });
} else {
  initUploadPage();
}
