import {
  ApiError,
  downloadUrl,
  formatDate,
  formatDateRange,
  formatDateTime,
  getJob,
  getStatus,
  previewJob,
  processJob,
  type JobResponse,
  type JobStatus,
  type Icd10CodeCount,
  type PreviewRequest,
  type PreviewResponse,
  type ProcessSummary,
  type ValidationCheck,
  type ValidationReport,
  type WorkbookInspection,
} from "./api";

type StatusLike = {
  status: JobStatus;
  error: string | null;
  process_summary: ProcessSummary | null;
  validation: ValidationReport | null;
};

const TERMINAL_STATUSES: JobStatus[] = [
  "completed",
  "validation_failed",
  "failed",
  "rejected",
  "expired",
];

const POLL_INTERVAL_MS = 2000;
const POLL_TIMEOUT_MS = 15 * 60 * 1000;

const STATUS_INFO: Record<
  JobStatus,
  { label: string; kind: "neutral" | "info" | "success" | "warning" | "danger" }
> = {
  uploaded: { label: "Uploaded", kind: "neutral" },
  inspecting: { label: "Inspecting", kind: "info" },
  ready: { label: "Ready", kind: "info" },
  processing: { label: "Processing", kind: "info" },
  recalculating: { label: "Recalculating", kind: "info" },
  validating: { label: "Validating", kind: "info" },
  completed: { label: "Completed", kind: "success" },
  rejected: { label: "Rejected", kind: "danger" },
  failed: { label: "Failed", kind: "danger" },
  validation_failed: { label: "Validation failed", kind: "danger" },
  expired: { label: "Expired", kind: "warning" },
};

function byId<T extends HTMLElement>(id: string): T | null {
  return document.getElementById(id) as T | null;
}

function setHidden(element: HTMLElement | null, hidden: boolean) {
  element?.classList.toggle("hidden", hidden);
}

function clear(element: HTMLElement | null) {
  if (element) element.replaceChildren();
}

function element<K extends keyof HTMLElementTagNameMap>(
  tag: K,
  className?: string,
  text?: string,
): HTMLElementTagNameMap[K] {
  const node = document.createElement(tag);
  if (className) node.className = className;
  if (text !== undefined) node.textContent = text;
  return node;
}

function cell(text: string | number, className?: string): HTMLTableCellElement {
  const node = document.createElement("td");
  if (className) node.className = className;
  node.textContent = String(text);
  return node;
}

function row(cells: Array<HTMLTableCellElement>, className?: string): HTMLTableRowElement {
  const node = document.createElement("tr");
  if (className) node.className = className;
  for (const value of cells) node.append(value);
  return node;
}

function statCard(label: string, value: string): HTMLDivElement {
  const card = element("div", "stat");
  card.append(element("div", "label", label), element("div", "value", value));
  return card;
}

function setBadge(elementNode: HTMLElement | null, text: string, kind: string) {
  if (!elementNode) return;
  elementNode.className = `badge ${kind}`;
  elementNode.textContent = text;
}

function alertBox(message: string, kind: "info" | "success" | "warning" | "error"): HTMLDivElement {
  return element("div", `alert ${kind}`, message);
}

function humanize(value: string): string {
  return value
    .replace(/[_-]+/g, " ")
    .replace(/\b\w/g, (character) => character.toUpperCase());
}

function totalRecords(inspection: WorkbookInspection): number {
  return inspection.input_sheets.reduce((sum, sheet) => sum + sheet.records, 0);
}

function dateRange(inspection: WorkbookInspection): { earliest: string; latest: string } {
  const dates = inspection.input_sheets.flatMap((sheet) =>
    [sheet.earliest_date, sheet.latest_date].filter((value): value is string => Boolean(value)),
  );
  if (!dates.length) return { earliest: "", latest: "" };
  const sorted = [...dates].sort();
  return { earliest: sorted[0], latest: sorted[sorted.length - 1] };
}

class JobPage {
  private readonly jobId: string;
  private job: JobResponse | null = null;
  private preview: PreviewResponse | null = null;
  private previewRequest: PreviewRequest | null = null;
  private pollTimer: number | null = null;
  private pollStartedAt = 0;
  private pollFailures = 0;
  private selectedCodes = new Set<string>();
  private icdCodes: Icd10CodeCount[] = [];

  constructor() {
    const page = byId<HTMLElement>("job-page");
    this.jobId = page?.dataset.jobId ?? "";
  }

  private get summaryCard() {
    return byId<HTMLElement>("workbook-summary");
  }

  private get filterCard() {
    return byId<HTMLElement>("filter-card");
  }

  private get previewCard() {
    return byId<HTMLElement>("preview-card");
  }

  private get processingCard() {
    return byId<HTMLElement>("processing-card");
  }

  private get validationCard() {
    return byId<HTMLElement>("validation-card");
  }

  private get downloadCard() {
    return byId<HTMLElement>("download-card");
  }

  async init() {
    if (!this.jobId) {
      this.showJobError("The job identifier is missing. Upload the workbook again.");
      return;
    }

    this.bindForm();
    this.bindIcdControls();
    this.bindDialog();

    try {
      const job = await getJob(this.jobId);
      this.job = job;
      this.renderInspection(job);
      this.renderStatus(job);

      if (["ready", "completed", "failed", "validation_failed"].includes(job.status)) {
        setHidden(this.filterCard, false);
      } else {
        setHidden(this.filterCard, true);
      }

      if (
        ["uploaded", "inspecting", "processing", "recalculating", "validating"].includes(
          job.status,
        )
      ) {
        this.startPolling();
      } else if (job.status === "completed" || job.status === "validation_failed") {
        this.renderResults(job);
      } else if (job.status === "failed" || job.status === "rejected") {
        this.renderResults(job);
      } else if (job.status === "expired") {
        this.showJobError("This job has expired. Upload the workbook again.");
      }
    } catch (error) {
      this.handleApiError(error, "load the job");
    }
  }

  private bindForm() {
    const form = byId<HTMLFormElement>("filter-form");
    const processButton = byId<HTMLButtonElement>("process-button");

    form?.addEventListener("submit", (event) => {
      event.preventDefault();
      void this.requestPreview();
    });

    for (const id of ["start-date", "end-date"]) {
      byId<HTMLElement>(id)?.addEventListener("change", () => this.invalidatePreview());
    }

    processButton?.addEventListener("click", () => this.openConfirmation());
  }

  private bindIcdControls() {
    byId<HTMLInputElement>("icd-search")?.addEventListener("input", () => {
      this.applyIcdSearch();
    });
    byId<HTMLButtonElement>("icd-select-visible")?.addEventListener(
      "click",
      () => {
        this.selectVisibleCodes();
      },
    );
    byId<HTMLButtonElement>("icd-clear")?.addEventListener("click", () => {
      this.clearCodes();
    });
    byId<HTMLElement>("icd-list")?.addEventListener("change", (event) => {
      this.onIcdToggle(event);
    });
  }

  private onIcdToggle(event: Event) {
    const target = event.target;
    if (!(target instanceof HTMLInputElement)) return;
    if (target.type !== "checkbox") return;
    if (target.checked) {
      this.selectedCodes.add(target.value);
    } else {
      this.selectedCodes.delete(target.value);
    }
    this.updateIcdSelectionUi();
    this.invalidatePreview();
  }

  private applyIcdSearch() {
    const query =
      byId<HTMLInputElement>("icd-search")?.value.trim().toLowerCase() ?? "";
    const options = this.icdOptionNodes();
    let visible = 0;
    for (const option of options) {
      const code = option.dataset.code?.toLowerCase() ?? "";
      const hidden = query.length > 0 && !code.includes(query);
      option.classList.toggle("hidden", hidden);
      if (!hidden) visible += 1;
    }

    const list = byId<HTMLElement>("icd-list");
    const empty = byId<HTMLElement>("icd-empty");
    if (empty) empty.classList.toggle("hidden", visible > 0);
    list?.classList.toggle("hidden", options.length === 0);
  }

  private selectVisibleCodes() {
    const query =
      byId<HTMLInputElement>("icd-search")?.value.trim().toLowerCase() ?? "";
    for (const option of this.icdOptionNodes()) {
      const code = option.dataset.code ?? "";
      if (query.length > 0 && !code.toLowerCase().includes(query)) continue;
      this.selectedCodes.add(code);
      const checkbox = option.querySelector<HTMLInputElement>(
        'input[type="checkbox"]',
      );
      if (checkbox) checkbox.checked = true;
    }
    this.updateIcdSelectionUi();
    this.invalidatePreview();
  }

  private clearCodes() {
    if (this.selectedCodes.size === 0) return;
    this.selectedCodes.clear();
    for (const checkbox of document.querySelectorAll<HTMLInputElement>(
      "#icd-list input[type='checkbox']",
    )) {
      checkbox.checked = false;
    }
    this.updateIcdSelectionUi();
    this.invalidatePreview();
  }

  private icdOptionNodes(): HTMLElement[] {
    const list = byId<HTMLElement>("icd-list");
    if (!list) return [];
    return Array.from(list.querySelectorAll<HTMLElement>(".icd-option"));
  }

  private updateIcdSelectionUi() {
    const count = this.selectedCodes.size;
    const badge = byId("icd-selected-count");
    if (badge) {
      badge.textContent = count === 0 ? "All codes" : `${count} selected`;
      badge.className = `badge ${count === 0 ? "neutral" : "info"}`;
    }

    const summary = byId("icd-selection-summary");
    if (summary) {
      if (count === 0) {
        summary.textContent =
          "No codes selected — all records pass the ICD-10 step.";
      } else {
        const codes = [...this.selectedCodes].sort();
        const shown = codes.slice(0, 6).join(", ");
        const extra = codes.length > 6 ? `, +${codes.length - 6} more` : "";
        summary.textContent =
          count === 1
            ? `1 code selected — only records containing ${shown} are kept.`
            : `${count} codes selected — only records containing at least one are kept (${shown}${extra}).`;
      }
    }

    const clear = byId<HTMLButtonElement>("icd-clear");
    if (clear) clear.disabled = count === 0;
  }

  private renderIcdFilter(inspection: WorkbookInspection) {
    const summary = inspection.icd10;
    const fieldset = byId<HTMLElement>("icd-filter");
    const unavailable = byId<HTMLElement>("icd-unavailable");
    const controls = byId<HTMLElement>("icd-controls");
    const list = byId<HTMLElement>("icd-list");

    if (!summary || !summary.available || summary.codes.length === 0) {
      if (fieldset) fieldset.classList.remove("hidden");
      if (controls) controls.classList.add("hidden");
      if (list) {
        list.replaceChildren();
        list.classList.add("hidden");
      }
      this.icdCodes = [];
      this.selectedCodes.clear();
      this.updateIcdSelectionUi();

      if (unavailable) {
        unavailable.classList.remove("hidden");
        unavailable.textContent =
          summary?.reason ??
          (summary && summary.available
            ? "No ICD-10 codes were found in column C."
            : "ICD-10 code filtering is not available for this workbook.");
      }
      return;
    }

    if (fieldset) fieldset.classList.remove("hidden");
    if (controls) controls.classList.remove("hidden");
    if (unavailable) unavailable.classList.add("hidden");

    const known = new Set(summary.codes.map((item) => item.code));
    for (const code of [...this.selectedCodes]) {
      if (!known.has(code)) this.selectedCodes.delete(code);
    }

    this.icdCodes = summary.codes;
    this.renderIcdList();
    this.updateIcdSelectionUi();
  }

  private renderIcdList() {
    const list = byId<HTMLElement>("icd-list");
    if (!list) return;
    list.replaceChildren();

    if (this.icdCodes.length === 0) {
      list.classList.add("hidden");
      return;
    }

    for (const item of this.icdCodes) {
      const option = document.createElement("label");
      option.className = "icd-option";
      option.dataset.code = item.code;

      const checkbox = document.createElement("input");
      checkbox.type = "checkbox";
      checkbox.value = item.code;
      checkbox.checked = this.selectedCodes.has(item.code);

      const code = element("span", "icd-code", item.code);
      const count = element(
        "span",
        "icd-count",
        `${item.records.toLocaleString()} record${item.records === 1 ? "" : "s"}`,
      );
      option.append(checkbox, code, count);
      list.append(option);
    }

    const empty = element("p", "icd-empty hidden", "No codes match the search.");
    empty.id = "icd-empty";
    list.append(empty);
    list.classList.remove("hidden");
    this.applyIcdSearch();
  }

  private bindDialog() {
    const dialog = byId<HTMLDialogElement>("confirm-dialog");
    byId<HTMLButtonElement>("confirm-cancel")?.addEventListener("click", () => dialog?.close());
    byId<HTMLButtonElement>("confirm-process")?.addEventListener("click", () => {
      dialog?.close();
      void this.startProcessing();
    });
  }

  private setStatusBadge(status: JobStatus) {
    const info = STATUS_INFO[status] ?? { label: humanize(status), kind: "neutral" };
    setBadge(byId("summary-status"), info.label, info.kind);
    setBadge(byId("processing-status"), info.label, info.kind);
  }

  private renderStatus(job: StatusLike) {
    this.setStatusBadge(job.status);
  }

  private renderInspection(job: JobResponse) {
    const inspection = job.inspection;
    if (!inspection) {
      this.showJobError("This job has no inspection result. Upload the workbook again.");
      return;
    }

    setHidden(this.summaryCard, false);
    const filename = byId("summary-filename");
    if (filename) {
      filename.textContent =
        job.source_count > 1
          ? `${job.filename} + ${job.source_count - 1} more`
          : job.filename;
    }

    const meta = byId("summary-meta");
    if (meta) {
      meta.textContent = [
        `Uploaded ${formatDateTime(job.created_at)}`,
        `Expires ${formatDateTime(job.expires_at)}`,
        `${job.source_count} source workbook${job.source_count === 1 ? "" : "s"}`,
        `${inspection.formula_inventory.total.toLocaleString()} formulas`,
        `${inspection.formula_inventory.external_formula_cells} external formula cells`,
        inspection.icd10.available
          ? `${inspection.icd10.distinct_codes.toLocaleString()} ICD-10 codes`
          : "ICD-10 filter unavailable",
      ].join(" · ");
    }

    this.renderSources(job);
    this.renderIcdFilter(inspection);

    const range = dateRange(inspection);
    const stats = byId("summary-stats");
    clear(stats);
    stats?.append(
      statCard("Records", totalRecords(inspection).toLocaleString()),
      statCard(
        "Date coverage",
        range.earliest && range.latest
          ? formatDateRange(range.earliest, range.latest)
          : "No dates",
      ),
      statCard("Input sheets", String(inspection.input_sheets.length)),
      statCard("Report sheets", String(inspection.expected_sheets.length - inspection.input_sheets.length)),
      statCard("Formula cells", inspection.formula_inventory.total.toLocaleString()),
      statCard("External links", String(inspection.formula_inventory.external_link_count)),
      statCard(
        "ICD-10 codes",
        inspection.icd10.available
          ? inspection.icd10.distinct_codes.toLocaleString()
          : "Unavailable",
      ),
    );

    const sheetChecks = byId("sheet-checks");
    clear(sheetChecks);
    for (const sheet of inspection.sheets) {
      const status = sheet.present
        ? sheet.position === inspection.expected_sheets.indexOf(sheet.name) + 1
          ? element("span", "badge success", "Present")
          : element("span", "badge warning", "Order")
        : element("span", "badge danger", "Missing");
      const statusCell = document.createElement("td");
      statusCell.append(status);
      sheetChecks?.append(
        row([
          cell(sheet.name),
          cell(sheet.role ?? "unexpected"),
          statusCell,
          cell(sheet.position ?? "—", "num"),
        ]),
      );
    }

    const counts = byId("input-counts");
    clear(counts);
    for (const sheet of inspection.input_sheets) {
      counts?.append(
        row([
          cell(sheet.name),
          cell(sheet.records.toLocaleString(), "num"),
          cell(sheet.unique_dates.toLocaleString(), "num"),
          cell(formatDate(sheet.earliest_date)),
          cell(formatDate(sheet.latest_date)),
          cell(
            sheet.icd10_available
              ? sheet.icd10_distinct_codes.toLocaleString()
              : "—",
            "num",
          ),
          cell(
            sheet.icd10_available ? sheet.icd10_uncoded.toLocaleString() : "—",
            "num",
          ),
          cell(sheet.undated.toLocaleString(), "num"),
          cell(sheet.invalid_dates.toLocaleString(), "num"),
        ]),
      );
    }

    const warnings = byId("summary-warnings");
    clear(warnings);
    const allWarnings = [...inspection.warnings];
    for (const warning of job.warnings) {
      if (!allWarnings.includes(warning)) allWarnings.push(warning);
    }
    if (allWarnings.length === 0) {
      warnings?.append(alertBox("No structural warnings were detected.", "success"));
    } else {
      for (const warning of allWarnings) {
        warnings?.append(alertBox(warning, "warning"));
      }
    }

    const start = byId<HTMLInputElement>("start-date");
    const end = byId<HTMLInputElement>("end-date");
    if (start && !start.value && range.earliest) {
      start.value = range.earliest;
      start.min = range.earliest;
      start.max = range.latest;
    }
    if (end && !end.value && range.latest) {
      end.value = range.latest;
      end.min = range.earliest;
      end.max = range.latest;
    }
  }

  private renderSources(job: JobResponse) {
    const section = byId("source-workbooks");
    const list = byId("source-list");
    if (!section || !list) return;

    setHidden(section, job.source_count <= 1);
    clear(list);
    for (const source of job.sources) {
      const name = cell(source.filename);
      if (source.position === 1) {
        name.append(" ", element("span", "badge info", "Template"));
      }
      list.append(
        row([
          cell(source.position, "num"),
          name,
          cell(source.records.toLocaleString(), "num"),
          cell(formatDate(source.earliest_date)),
          cell(formatDate(source.latest_date)),
          cell(source.undated.toLocaleString(), "num"),
          cell(source.invalid_dates.toLocaleString(), "num"),
        ]),
      );
    }
  }

  private renderResults(job: StatusLike) {
    this.renderStatus(job);
    this.renderProcessing(job);

    if (job.validation) {
      this.renderValidation(job.validation);
    }

    if (job.status === "completed") {
      this.renderDownloads(job);
      setHidden(this.filterCard, false);
      setHidden(this.previewCard, true);
      const status = byId("filter-status");
      if (status) status.textContent = "Change the dates or ICD-10 codes to process another subset.";
    } else {
      setHidden(this.downloadCard, true);
      setHidden(this.filterCard, job.status === "failed" || job.status === "validation_failed" ? false : true);
      if (job.status === "validation_failed" || job.status === "failed") {
        this.invalidatePreview();
      }
    }
  }

  private renderProcessing(job: StatusLike) {
    setHidden(this.processingCard, false);
    const info = STATUS_INFO[job.status] ?? { label: humanize(job.status), kind: "neutral" };
    setBadge(byId("processing-status"), info.label, info.kind);

    const message = byId("processing-message");
    if (message) {
      const messages: Partial<Record<JobStatus, string>> = {
        processing: "Building the filtered workbook, repairing report formulas, and recalculating with LibreOffice.",
        recalculating: "LibreOffice is recalculating the filtered workbook.",
        validating: "Validating structure, records, formulas, numbers, and report layout.",
        completed: "Validation passed. The download is ready.",
        validation_failed: "Validation failed. The download is blocked.",
        failed: "Processing failed. Review the message below and try again.",
        rejected: "The workbook was rejected. Upload a valid workbook to continue.",
      };
      message.textContent = messages[job.status] ?? "Processing state updated.";
    }

    setHidden(
      byId("processing-progress"),
      !["processing", "recalculating", "validating"].includes(job.status),
    );

    const error = byId("processing-error");
    clear(error);
    if (job.error) {
      error?.append(alertBox(job.error, "error"));
    }

    const summary = byId("processing-summary");
    clear(summary);
    if (job.process_summary) {
      summary?.append(this.processSummary(job.process_summary));
    }
  }

  private processSummary(summary: ProcessSummary): HTMLElement {
    const wrapper = element("div", "grid stats");
    wrapper.append(
      statCard("Included records", summary.totals.included.toLocaleString()),
      statCard(
        "Outside date range",
        summary.totals.not_selected.toLocaleString(),
      ),
      statCard(
        "Excluded by ICD-10",
        (summary.totals.code_excluded ?? 0).toLocaleString(),
      ),
      statCard("Undated", summary.totals.undated.toLocaleString()),
      statCard(
        "Validation",
        summary.validation_status ? humanize(summary.validation_status) : "—",
      ),
    );

    const details = element("div", "alert info");
    details.style.marginTop = "12px";
    const codeNote =
      summary.icd10_codes && summary.icd10_codes.length > 0
        ? ` ICD-10 filter: ${summary.icd10_codes.length} selected code${
            summary.icd10_codes.length === 1 ? "" : "s"
          }.`
        : " No ICD-10 code filter.";
    details.textContent =
      `Filtered output: ${summary.output.report_formula_rewrites.toLocaleString()} report references repaired, ` +
      `${summary.output.external_replacements} external references replaced, ` +
      `${summary.output.injected_cells.toLocaleString()} recalculated values.${codeNote}`;

    const container = element("div");
    container.append(wrapper, details);
    return container;
  }

  private renderValidation(report: ValidationReport) {
    setHidden(this.validationCard, false);

    const banner = byId("validation-banner");
    clear(banner);
    if (report.status === "pass") {
      banner?.append(alertBox("All critical validation checks passed.", "success"));
    } else if (report.status === "warning") {
      banner?.append(alertBox("Validation passed with non-critical warnings.", "warning"));
    } else {
      banner?.append(
        alertBox("Critical validation checks failed. Downloads are blocked.", "error"),
      );
    }

    const checks = byId("validation-checks");
    clear(checks);
    for (const check of report.checks) {
      checks?.append(this.validationCheck(check));
    }
  }

  private validationCheck(check: ValidationCheck): HTMLElement {
    const wrapper = element("div", "check-item");
    const head = element("div", "check-head");
    head.append(
      element("div", "check-name", humanize(check.name)),
      (() => {
        const badge = element("span");
        const kind =
          check.status === "pass"
            ? "success"
            : check.status === "fail"
              ? "danger"
              : "warning";
        setBadge(badge, humanize(check.status), kind);
        return badge;
      })(),
    );
    wrapper.append(head, element("div", "check-message", check.message));

    if (check.details && Object.keys(check.details).length > 0) {
      const details = element("dl", "details");
      for (const [key, value] of Object.entries(check.details)) {
        details.append(element("dt", undefined, humanize(key)));
        const dd = document.createElement("dd");
        if (Array.isArray(value)) {
          const shown = value.slice(0, 6).map((item) => String(item));
          dd.textContent = shown.join(", ");
          if (value.length > shown.length) dd.textContent += `, +${value.length - shown.length} more`;
        } else {
          dd.textContent = String(value);
        }
        details.append(dd);
      }
      wrapper.append(details);
    }

    return wrapper;
  }

  private renderDownloads(job: StatusLike) {
    const allowed =
      job.status === "completed" &&
      (!job.validation || job.validation.status !== "fail");
    setHidden(this.downloadCard, !allowed);
    if (!allowed) return;

    const included = byId<HTMLAnchorElement>("download-included");
    if (included) included.href = downloadUrl(this.jobId);

    const note = byId("download-note");
    if (note && this.job) {
      note.textContent = `Temporary files are available until ${formatDateTime(this.job.expires_at)}.`;
    }
  }

  private invalidatePreview() {
    this.preview = null;
    this.previewRequest = null;
    const processButton = byId<HTMLButtonElement>("process-button");
    if (processButton) processButton.disabled = true;
    setHidden(this.previewCard, true);
    const status = byId("filter-status");
    if (status) status.textContent = "Preview counts after changing the dates or ICD-10 codes.";
  }

  private currentFilter(): PreviewRequest | null {
    const start = byId<HTMLInputElement>("start-date")?.value ?? "";
    const end = byId<HTMLInputElement>("end-date")?.value ?? "";

    if (!start || !end) {
      this.showPreviewError("Choose a start date and an end date.");
      return null;
    }
    if (start > end) {
      this.showPreviewError("The start date must not be after the end date.");
      return null;
    }

    return {
      start_date: start,
      end_date: end,
      icd10_codes: [...this.selectedCodes].sort(),
    };
  }

  private async requestPreview() {
    const payload = this.currentFilter();
    if (!payload) return;

    const button = byId<HTMLButtonElement>("preview-button");
    const status = byId("filter-status");
    if (button) button.disabled = true;
    if (status) status.textContent = "Calculating preview…";

    try {
      const preview = await previewJob(this.jobId, payload);
      this.preview = preview;
      this.previewRequest = payload;
      this.renderPreview(preview, payload);
      if (status) status.textContent = "Preview updated.";
    } catch (error) {
      this.preview = null;
      this.previewRequest = null;
      const message =
        error instanceof ApiError ? error.message : "The preview could not be calculated.";
      this.showPreviewError(message);
      if (status) status.textContent = "";
    } finally {
      if (button) button.disabled = false;
    }
  }

  private showPreviewError(message: string) {
    setHidden(this.previewCard, false);
    const summary = byId("preview-summary");
    if (summary) summary.textContent = "";
    clear(byId("preview-rows"));
    clear(byId("preview-totals"));
    const notices = byId("preview-notices");
    clear(notices);
    notices?.append(alertBox(message, "error"));
    const processButton = byId<HTMLButtonElement>("process-button");
    if (processButton) processButton.disabled = true;
  }

  private renderPreview(preview: PreviewResponse, payload: PreviewRequest) {
    setHidden(this.previewCard, false);

    const summary = byId("preview-summary");
    if (summary) {
      const codeLabel =
        preview.code_filter_active && preview.selected_codes.length > 0
          ? ` · ${preview.selected_codes.length} ICD-10 code${
              preview.selected_codes.length === 1 ? "" : "s"
            } selected`
          : " · all ICD-10 codes";
      summary.textContent = `${formatDate(payload.start_date)} to ${formatDate(
        payload.end_date,
      )}${codeLabel}`;
    }

    const rows = byId("preview-rows");
    clear(rows);
    for (const sheet of preview.sheets) {
      rows?.append(
        row([
          cell(sheet.name),
          cell(sheet.original.toLocaleString(), "num"),
          cell(sheet.included.toLocaleString(), "num"),
          cell(sheet.not_selected.toLocaleString(), "num"),
          cell((sheet.code_excluded ?? 0).toLocaleString(), "num"),
          cell(sheet.undated.toLocaleString(), "num"),
          cell(sheet.invalid.toLocaleString(), "num"),
        ]),
      );
    }

    const totals = byId("preview-totals");
    clear(totals);
    totals?.append(
      row(
        [
          cell("Total"),
          cell(preview.totals.original.toLocaleString(), "num"),
          cell(preview.totals.included.toLocaleString(), "num"),
          cell(preview.totals.not_selected.toLocaleString(), "num"),
          cell((preview.totals.code_excluded ?? 0).toLocaleString(), "num"),
          cell(preview.totals.undated.toLocaleString(), "num"),
          cell(preview.totals.invalid.toLocaleString(), "num"),
        ],
        "total-row",
      ),
    );

    const notices = byId("preview-notices");
    clear(notices);
    if (preview.totals.undated > 0) {
      const invalidNote =
        preview.totals.invalid > 0
          ? ` (${preview.totals.invalid} invalid dates)`
          : "";
      notices?.append(
        alertBox(
          `${preview.totals.undated} undated or invalid records were omitted from the filtered workbook${invalidNote}.`,
          "info",
        ),
      );
    } else {
      notices?.append(alertBox("All records have usable dates.", "success"));
    }

    if (preview.code_filter_active) {
      const codeExcluded = preview.totals.code_excluded ?? 0;
      const uncoded = preview.totals.uncoded ?? 0;
      if (codeExcluded > 0) {
        const uncodedNote =
          uncoded > 0 ? `, including ${uncoded} with no ICD-10 code` : "";
        notices?.append(
          alertBox(
            `${codeExcluded} dated records were excluded by the ICD-10 filter${uncodedNote}.`,
            "info",
          ),
        );
      } else {
        notices?.append(
          alertBox(
            "All dated records in range match the selected ICD-10 codes.",
            "success",
          ),
        );
      }
    }

    if (preview.totals.included === 0) {
      notices?.append(
        alertBox(
          "No records match the current filters. Processing will produce an empty filtered workbook.",
          "warning",
        ),
      );
    }

    const processButton = byId<HTMLButtonElement>("process-button");
    if (processButton) processButton.disabled = false;
  }

  private openConfirmation() {
    if (!this.preview || !this.previewRequest) return;

    const dialog = byId<HTMLDialogElement>("confirm-dialog");
    const summary = byId("confirm-summary");
    clear(summary);
    if (summary && this.preview) {
      const selected = this.preview.selected_codes;
      const shown = selected.slice(0, 6).join(", ");
      const extra =
        selected.length > 6 ? `, +${selected.length - 6} more` : "";
      const codeText =
        selected.length === 0
          ? "All codes"
          : `${selected.length} selected: ${shown}${extra}`;
      const entries: Array<[string, string]> = [
        ["Dates", `${formatDate(this.previewRequest.start_date)} – ${formatDate(this.previewRequest.end_date)}`],
        ["ICD-10 codes", codeText],
        ["Included records", this.preview.totals.included.toLocaleString()],
        ["Outside date range", this.preview.totals.not_selected.toLocaleString()],
        [
          "Excluded by ICD-10",
          (this.preview.totals.code_excluded ?? 0).toLocaleString(),
        ],
        ["Undated omitted", this.preview.totals.undated.toLocaleString()],
      ];
      for (const [label, value] of entries) {
        summary.append(element("dt", undefined, label), element("dd", undefined, value));
      }
    }

    const sourceNote = byId("confirm-source-note");
    if (sourceNote) {
      sourceNote.textContent = this.job
        ? this.job.source_count > 1
          ? `${this.job.source_count} workbooks will be merged in upload order before filtering.`
          : "The filtered workbook will be built from the uploaded workbook."
        : "";
    }

    if (dialog && typeof dialog.showModal === "function") {
      dialog.showModal();
    } else if (window.confirm("Process the filtered workbook now?")) {
      void this.startProcessing();
    }
  }

  private async startProcessing() {
    if (!this.previewRequest) return;

    const processButton = byId<HTMLButtonElement>("process-button");
    if (processButton) processButton.disabled = true;

    setHidden(this.processingCard, false);
    setHidden(this.filterCard, true);
    setHidden(this.previewCard, true);
    setHidden(this.downloadCard, true);
    setHidden(this.validationCard, true);
    const message = byId("processing-message");
    if (message) message.textContent = "Starting processing…";
    setBadge(byId("processing-status"), "Processing", "info");
    setHidden(byId("processing-progress"), false);
    clear(byId("processing-error"));
    clear(byId("processing-summary"));

    try {
      const status = await processJob(this.jobId, this.previewRequest);
      this.renderStatus(status);
      this.startPolling();
    } catch (error) {
      const message =
        error instanceof ApiError ? error.message : "Processing could not be started.";
      const errorBox = byId("processing-error");
      clear(errorBox);
      errorBox?.append(alertBox(message, "error"));
      setBadge(byId("processing-status"), "Failed", "danger");
      setHidden(byId("processing-progress"), true);
      setHidden(this.filterCard, false);
      if (processButton) processButton.disabled = false;
    }
  }

  private startPolling() {
    this.stopPolling();
    this.pollStartedAt = Date.now();
    this.pollFailures = 0;
    setHidden(this.processingCard, false);
    setHidden(byId("processing-progress"), false);
    this.pollTimer = window.setTimeout(() => void this.poll(), POLL_INTERVAL_MS);
  }

  private stopPolling() {
    if (this.pollTimer !== null) {
      window.clearTimeout(this.pollTimer);
      this.pollTimer = null;
    }
  }

  private async poll() {
    if (Date.now() - this.pollStartedAt > POLL_TIMEOUT_MS) {
      this.showProcessingError(
        "Processing is taking longer than expected. Refresh the page to check the latest status.",
      );
      return;
    }

    try {
      const status = await getStatus(this.jobId);
      this.pollFailures = 0;
      this.renderStatus(status);
      this.renderProcessing(status);

      if (TERMINAL_STATUSES.includes(status.status)) {
        this.stopPolling();
        try {
          const job = await getJob(this.jobId);
          this.job = job;
          this.renderInspection(job);
          this.renderResults(job);
          if (status.status === "expired") {
            this.showJobError("This job has expired. Upload the workbook again.");
          }
        } catch (error) {
          this.handleApiError(error, "load the final job result");
        }
        return;
      }

      this.pollTimer = window.setTimeout(() => void this.poll(), POLL_INTERVAL_MS);
    } catch (error) {
      if (error instanceof ApiError && error.status === 410) {
        this.stopPolling();
        this.showJobError("This job has expired. Upload the workbook again.");
        return;
      }

      this.pollFailures += 1;
      if (this.pollFailures >= 5) {
        this.showProcessingError(
          "The processing status could not be retrieved. Refresh the page to try again.",
        );
        return;
      }
      this.pollTimer = window.setTimeout(() => void this.poll(), POLL_INTERVAL_MS * 2);
    }
  }

  private showProcessingError(message: string) {
    const errorBox = byId("processing-error");
    clear(errorBox);
    errorBox?.append(alertBox(message, "error"));
    setBadge(byId("processing-status"), "Failed", "danger");
    setHidden(byId("processing-progress"), true);
  }

  private showJobError(message: string) {
    const box = byId("job-error");
    if (!box) return;
    box.className = "alert error";
    box.textContent = message;
    const link = document.createElement("a");
    link.href = "/";
    link.textContent = " Upload the workbook again.";
    box.append(link);
  }

  private handleApiError(error: unknown, action: string) {
    if (error instanceof ApiError) {
      if (error.status === 410) {
        this.showJobError("This job has expired. Upload the workbook again.");
        return;
      }
      if (error.status === 404) {
        this.showJobError("The job was not found. Upload the workbook again.");
        return;
      }
      this.showJobError(`Could not ${action}: ${error.message}`);
      return;
    }
    this.showJobError(`Could not ${action}.`);
  }
}

function initJobPage() {
  const page = byId<HTMLElement>("job-page");
  if (!page) return;
  const controller = new JobPage();
  void controller.init();
}

if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", initJobPage, { once: true });
} else {
  initJobPage();
}
