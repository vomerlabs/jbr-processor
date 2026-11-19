export const API_BASE = (
  import.meta.env.PUBLIC_API_BASE_URL ?? "http://localhost:8000/api/v1"
).replace(/\/+$/, "");

export type JobStatus =
  | "uploaded"
  | "inspecting"
  | "ready"
  | "processing"
  | "recalculating"
  | "validating"
  | "completed"
  | "rejected"
  | "failed"
  | "validation_failed"
  | "expired";

export interface SheetCheck {
  name: string;
  role: "input" | "report" | null;
  present: boolean;
  position: number | null;
}

export interface TotalRangeMismatch {
  cell: string;
  formula: string;
  expected: string;
  reason: string;
}

export interface InputSheetSummary {
  name: string;
  header_row: number;
  data_start_row: number;
  data_end_row: number;
  grand_total_row: number;
  helper_row: number;
  reference_row: number;
  records: number;
  unique_dates: number;
  earliest_date: string | null;
  latest_date: string | null;
  undated: number;
  invalid_dates: number;
  total_range_mismatches: number;
  total_range_mismatch_details: TotalRangeMismatch[];
  icd10_available: boolean;
  icd10_header_row: number | null;
  icd10_coded: number;
  icd10_uncoded: number;
  icd10_distinct_codes: number;
  icd10_reason: string | null;
  icd10_codes: Icd10CodeCount[];
}

export interface Icd10CodeCount {
  code: string;
  records: number;
}

export interface Icd10Summary {
  available: boolean;
  reason: string | null;
  column: string;
  header: string;
  distinct_codes: number;
  coded_records: number;
  uncoded_records: number;
  codes: Icd10CodeCount[];
}

export interface ReferenceRowSummary {
  sheet: string;
  reference_row: number;
  referenced_cells: number;
  formula_cells: number;
  dynamic_cells: number;
  dynamic_static_cells?: string[];
  intentional_zero_cells: string[];
  static_other_cells: string[];
}

export interface ExternalReference {
  sheet: string;
  cell: string;
  formula: string;
  category: string;
}

export interface FormulaInventorySummary {
  total: number;
  input_sheets: number;
  report_sheets: number;
  external_formula_cells: number;
  external_link_count: number;
}

export interface WorkbookInspection {
  sheet_order_ok: boolean;
  expected_sheets: string[];
  actual_sheets: string[];
  sheets: SheetCheck[];
  input_sheets: InputSheetSummary[];
  formula_inventory: FormulaInventorySummary;
  external_references: ExternalReference[];
  reference_rows: ReferenceRowSummary[];
  icd10: Icd10Summary;
  warnings: string[];
}

export interface ValidationCheck {
  name: string;
  status: "pass" | "warning" | "fail";
  message: string;
  details: Record<string, unknown> | null;
}

export interface ValidationReport {
  status: "pass" | "warning" | "fail";
  checks: ValidationCheck[];
  summary: Record<string, unknown>;
}

export interface ProcessTotals {
  original: number;
  included: number;
  not_selected: number;
  code_excluded: number;
  uncoded: number;
  undated: number;
  invalid: number;
}

export interface ProcessSheetSummary {
  name: string;
  original: number;
  included: number;
  not_selected: number;
  code_excluded: number;
  uncoded: number;
  undated: number;
  invalid: number;
  selected_codes: string[];
}

export interface ProcessOutputStats {
  report_formula_rewrites: number;
  external_replacements: number;
  external_link_parts_removed: number;
  injected_cells: number;
}

export interface ProcessSummary {
  start_date: string;
  end_date: string;
  code_filter_active: boolean;
  validation_status: string;
  totals: ProcessTotals;
  sheets: ProcessSheetSummary[];
  output: ProcessOutputStats;
}

export interface SourceFileSummary {
  position: number;
  filename: string;
  size_bytes: number;
  records: number;
  earliest_date: string | null;
  latest_date: string | null;
  undated: number;
  invalid_dates: number;
  warnings: string[];
}

export interface JobResponse {
  job_id: string;
  status: JobStatus;
  filename: string;
  created_at: string;
  expires_at: string;
  sources: SourceFileSummary[];
  source_count: number;
  inspection: WorkbookInspection | null;
  warnings: string[];
  error: string | null;
  process_summary: ProcessSummary | null;
  validation: ValidationReport | null;
}

export interface JobStatusResponse {
  job_id: string;
  status: JobStatus;
  warnings: string[];
  error: string | null;
  download_available: boolean;
  process_summary: ProcessSummary | null;
  validation: ValidationReport | null;
}

export interface UploadResponse {
  job_id: string;
  status: JobStatus;
  filename: string;
  filenames: string[];
  source_count: number;
}

export interface PreviewRequest {
  start_date: string;
  end_date: string;
  icd10_codes_by_sheet?: Record<string, string[]> | null;
}

export interface PreviewSheet {
  name: string;
  original: number;
  included: number;
  not_selected: number;
  code_excluded: number;
  uncoded: number;
  undated: number;
  invalid: number;
  selected_codes: string[];
}

export interface PreviewResponse {
  start_date: string;
  end_date: string;
  code_filter_active: boolean;
  sheets: PreviewSheet[];
  totals: ProcessTotals;
}

export class ApiError extends Error {
  readonly code: string;
  readonly status: number;

  constructor(message: string, code: string, status: number) {
    super(message);
    this.name = "ApiError";
    this.code = code;
    this.status = status;
  }
}

async function request<T>(path: string, init?: RequestInit): Promise<T> {
  let response: Response;
  try {
    response = await fetch(`${API_BASE}${path}`, init);
  } catch {
    throw new ApiError(
      "Unable to reach the processing service. Check that the backend is running.",
      "network_error",
      0,
    );
  }

  if (!response.ok) {
    let message = "The request could not be completed.";
    let code = "request_failed";
    try {
      const body = (await response.json()) as {
        error?: { code?: string; message?: string };
      };
      if (body?.error?.message) message = body.error.message;
      if (body?.error?.code) code = body.error.code;
    } catch {
      // Keep the safe default.
    }
    throw new ApiError(message, code, response.status);
  }

  return (await response.json()) as T;
}

export function uploadWorkbooks(files: File[]): Promise<UploadResponse> {
  const body = new FormData();
  for (const file of files) body.append("files", file);
  return request<UploadResponse>("/workbooks", { method: "POST", body });
}

export function getJob(jobId: string): Promise<JobResponse> {
  return request<JobResponse>(`/jobs/${encodeURIComponent(jobId)}`);
}

export function getStatus(jobId: string): Promise<JobStatusResponse> {
  return request<JobStatusResponse>(
    `/jobs/${encodeURIComponent(jobId)}/status`,
  );
}

export function previewJob(
  jobId: string,
  payload: PreviewRequest,
): Promise<PreviewResponse> {
  return request<PreviewResponse>(
    `/jobs/${encodeURIComponent(jobId)}/preview`,
    {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    },
  );
}

export function processJob(
  jobId: string,
  payload: PreviewRequest,
): Promise<JobStatusResponse> {
  return request<JobStatusResponse>(
    `/jobs/${encodeURIComponent(jobId)}/process`,
    {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    },
  );
}

export function downloadUrl(jobId: string): string {
  return `${API_BASE}/jobs/${encodeURIComponent(jobId)}/downloads/included`;
}

export function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

export function formatDate(value: string | null | undefined): string {
  if (!value) return "—";
  const parsed = new Date(`${value}T00:00:00`);
  if (Number.isNaN(parsed.getTime())) return value;
  return new Intl.DateTimeFormat(undefined, {
    year: "numeric",
    month: "short",
    day: "2-digit",
  }).format(parsed);
}

export function formatDateRange(
  earliest: string | null | undefined,
  latest: string | null | undefined,
): string {
  if (!earliest || !latest) return "No dates";
  const start = new Date(`${earliest}T00:00:00`);
  const end = new Date(`${latest}T00:00:00`);
  if (Number.isNaN(start.getTime()) || Number.isNaN(end.getTime())) {
    return `${earliest} – ${latest}`;
  }

  const monthDay = new Intl.DateTimeFormat(undefined, {
    month: "short",
    day: "2-digit",
  });
  const dayOnly = new Intl.DateTimeFormat(undefined, { day: "2-digit" });

  if (start.getFullYear() === end.getFullYear()) {
    if (start.getMonth() === end.getMonth()) {
      return `${monthDay.format(start)} – ${dayOnly.format(end)}, ${start.getFullYear()}`;
    }
    return `${monthDay.format(start)} – ${monthDay.format(end)}, ${start.getFullYear()}`;
  }

  return `${new Intl.DateTimeFormat(undefined, {
    year: "numeric",
    month: "short",
    day: "2-digit",
  }).format(start)} – ${new Intl.DateTimeFormat(undefined, {
    year: "numeric",
    month: "short",
    day: "2-digit",
  }).format(end)}`;
}

export function formatDateTime(value: string | null | undefined): string {
  if (!value) return "—";
  const parsed = new Date(value);
  if (Number.isNaN(parsed.getTime())) return value;
  return new Intl.DateTimeFormat(undefined, {
    dateStyle: "medium",
    timeStyle: "short",
  }).format(parsed);
}
