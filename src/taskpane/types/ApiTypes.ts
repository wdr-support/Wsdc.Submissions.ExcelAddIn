/*
 * TypeScript types generated from WSDC Submissions API OpenAPI specification
 */

// Enums
export type CallbackType = "Yes" | "No" | "Alt1" | "Alt2" | "Alt3";

export type DivisionType =
  | "Newcomer"
  | "Novice"
  | "Intermediate"
  | "Advanced"
  | "AllStar"
  | "Champions"
  | "Masters"
  | "Juniors"
  | "Sophisticated";

export type RoundType = "Prelims" | "Quarters" | "Semis" | "Finals";

export type ParticipantType = "Leader" | "Follower";

export type StaffType =
  | "EVENT_DIRECTOR"
  | "CHIEF_JUDGE_PRIMARY"
  | "CHIEF_JUDGE_SECONDARY"
  | "RAW_SCORE_JUDGE"
  | "SCORE_PERSON";

export type ScoreCaptureType = "Digital" | "Paper";

export type ErrorSeverity = "Info" | "Warning" | "Error" | "Critical";

// Core Data Structures
export interface Participant {
  id: string;
  type: ParticipantType;
  name: string;
}

export interface Judge {
  id: string;
  name: string;
  score: string; // String to handle both numeric scores and placement values
  violation: string;
}

export interface Competitor {
  participants: Participant[];
  callback: CallbackType | null;
  judges: Judge[];
}

export interface Round {
  type: RoundType;
  competitors: Competitor[];
}

export interface Division {
  type: DivisionType;
  rounds: Round[];
}

export interface Staff {
  id: string;
  type: StaffType;
  name: string;
  email: string;
  phone: string;
}

export interface Event {
  eventName: string;
  eventStartDate: string; // ISO 8601 date-time string
  eventEndDate: string; // ISO 8601 date-time string
  eventLocation: string;
  scoreCaptureType: ScoreCaptureType;
  staff: Staff[];
  divisions: Division[];
}

// API Request/Response Types
export interface EventResultsRequest {
  event: Event;
}

export interface ServiceError {
  errorCode: string;
  message: string;
  propertyPath: string;
  severity: ErrorSeverity;
}

export interface DivisionSummary {
  divisionType: DivisionType;
  leaderCount: number;
  followerCount: number;
  totalCount: number;
  hasPrelims: boolean;
  hasQuarters: boolean;
  hasSemis: boolean;
  finalsCompetitorCount: number;
}

export interface SubmissionResultResponse {
  submittedAt: string;
  divisions: DivisionSummary[];
  totalLeaders: number;
  totalFollowers: number;
  totalParticipants: number;
  submitterName: string;
  submitterEmail: string;
}

export interface SubmissionResultResponseServiceResponse {
  data: SubmissionResultResponse | null;
  hasErrors: boolean;
  errors: ServiceError[];
}

// Validation response (same structure as submission)
export type ValidationResponse = SubmissionResultResponseServiceResponse;
export type SubmissionResponse = SubmissionResultResponseServiceResponse;

