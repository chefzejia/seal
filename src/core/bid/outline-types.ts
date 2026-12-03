import type { KbPolicy } from "../kb/types.js";
import type { SignedAuthorization } from "./authorization.js";
import type { KbExclusionRecord } from "./project.js";

export type OutlineNodeKind = "template" | "authored" | "attachment";

export interface OutlineRange {
  from: string;
  to: string;
}

export interface OutlineVolume {
  name: string;
  tender?: string;
  ranges?: OutlineRange[];
  note?: string;
}

export interface OutlineTenderSource {
  file: string;
  ranges: OutlineRange[];
}

export interface OutlineEvidenceBinding {
  source: "kb" | "material";
  ref: string;
  label?: string;
  thirdPartyHolder?: string;
  renderedPages?: string[];
}

export interface OutlineNode {
  id: string;
  volume: string;
  parentId: string | null;
  level: number;
  number?: string;
  title: string;
  kind: OutlineNodeKind;
  included: boolean;
  optional?: boolean;
  lockedTemplate?: boolean;
  tenderSource?: OutlineTenderSource;
  requirementIds?: string[];
  evidence?: OutlineEvidenceBinding[];
  materialMissing?: boolean;
  materialNote?: string;
  note?: string;
  expectedHeading?: string;
}

export interface OutlineDocument {
  format: "seal-outline-1";
  volumes: OutlineVolume[];
  nodes: OutlineNode[];
  updatedAt?: string;
  updatedBy?: "agent" | "human";
}

export type OutlineState =
  | { kind: "missing" }
  | { kind: "error"; reason: string }
  | { kind: "value"; outline: OutlineDocument };

export interface OutlineValidationError {
  id?: string;
  field: string;
  reason: string;
  action: string;
}

export interface OutlineConfirmation {
  digest: string;
  confirmedAt: string;
  vaultId: string | null;
  deadline: string;
  mandatoryKbDigest?: string;
  authorization: SignedAuthorization;
}

export interface MandatoryKbPolicyItem {
  id: string;
  kind: "record" | "material";
  title: string;
  policy: KbPolicy;
  entryDigest: string;
  eligible: boolean;
  ineligibleReason?: string;
}

export interface KbExclusionEvaluation {
  validIds: Set<string>;
  staleIds: Set<string>;
  invalidAuthorizations: Array<{ item: string; reason: string }>;
  validRecords: Map<string, KbExclusionRecord>;
}

export type OutlineConfirmationStatus =
  | "missing"
  | "unconfirmed"
  | "confirmed"
  | "stale"
  | "invalid_signature";

export interface OutlineConfirmationEvaluation {
  status: OutlineConfirmationStatus;
  valid: boolean;
  digest?: string;
  confirmedDigest?: string;
  invalidAuthorization?: { item: string; reason: string };
}

export interface OutlinePatch {
  upsertNodes?: OutlineNode[];
  removeNodeIds?: string[];
  updateVolumes?: OutlineVolume[];
  updatedAt?: string;
  updatedBy?: "agent" | "human";
}

export interface OutlineMaterialState {
  exists: boolean;
  readable: boolean;
  kind: "image" | "pdf" | "text" | "docx" | "other";
  expectedImageHashes?: string[];
  missingPages?: string[];
  error?: string;
}

export type OutlineKbMediaState =
  | { kind: "ok"; hashes: readonly string[] }
  | { kind: "no_images" }
  | { kind: "error"; reason: string };

export type OutlineConsistencyIssueKind =
  | "corrupt_outline"
  | "outline_unconfirmed"
  | "missing_volume"
  | "corrupt_draft"
  | "missing_section"
  | "missing_evidence"
  | "missing_material_file"
  | "missing_mandatory_kb"
  | "verbatim_mismatch";

export interface OutlineConsistencyIssue {
  kind: OutlineConsistencyIssueKind;
  draft?: string;
  nodeId?: string;
  title?: string;
  expectedHeading?: string;
  source?: "kb" | "material";
  ref?: string;
  reason: string;
  suggestion?: string;
}
