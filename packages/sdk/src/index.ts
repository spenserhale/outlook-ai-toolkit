// Config
export {
  resolveConfig,
  resolveAuthority,
  isValidTenantId,
  readLocalDotenv,
  readSetting,
  DOTENV_KEYS,
  TENANT_ID_HELP,
  SCOPES,
  GRAPH_BASE_URL,
  AUTH_BASE_URL,
} from "./config.js";
export type { Setting, SettingSource, DotenvKey } from "./config.js";

// Types
export type {
  OutlookConfig,
  TokenData,
  AuthStatus,
  Message,
  MessageBody,
  EmailAddress,
  Recipient,
  MailListResponse,
  DeltaResponse,
  ListMailParams,
  GetMailParams,
  SendMailParams,
  ReplyParams,
  DraftParams,
  Profile,
  ProfilesFile,
  BodyFormat,
  ListBodyMode,
  OutputFormat,
  MessageRule,
  MessageRulePredicates,
  MessageRuleActions,
  MessageRuleListResponse,
  CreateMessageRuleParams,
  UpdateMessageRuleParams,
  SweepCondition,
  MassMoveParams,
  MassMoveResult,
} from "./types.js";
export {
  OutlookConfigSchema,
  TokenDataSchema,
  AuthStatusSchema,
  MessageSchema,
  MailListResponseSchema,
  DeltaResponseSchema,
  ListMailParamsSchema,
  GetMailParamsSchema,
  SendMailParamsSchema,
  ReplyParamsSchema,
  DraftParamsSchema,
  ProfileSchema,
  ProfilesFileSchema,
  BodyFormatSchema,
  ListBodyModeSchema,
  OutputFormatSchema,
  MessageRuleSchema,
  MessageRulePredicatesSchema,
  MessageRuleActionsSchema,
  MessageRuleListResponseSchema,
  CreateMessageRuleParamsSchema,
  UpdateMessageRuleParamsSchema,
  SweepConditionSchema,
  SweepConditionsSchema,
  MassMoveParamsSchema,
  MassMoveResultSchema,
} from "./types.js";

// Errors
export {
  OutlookError,
  OutlookConfigError,
  OutlookAuthError,
  OutlookNotFoundError,
  OutlookRateLimitError,
} from "./errors.js";

// Auth
export {
  OutlookAuth,
  generateCodeVerifier,
  generateCodeChallenge,
  generateState,
  buildAuthorizationUrl,
} from "./auth.js";
export { openUrl, browserCommand } from "./browser.js";

// Token + Profile storage
export { TokenStore } from "./token-store.js";
export { ProfileStore } from "./profile-store.js";

// Graph + Mail
export { GraphClient } from "./graph-client.js";
export type { ODataOptions, ODataListResponse } from "./graph-client.js";
export { MailClient } from "./mail-client.js";
export type { MoveBatchResult } from "./mail-client.js";
export { RulesClient } from "./rules-client.js";
export { buildSearchQuery, isoDaysAgo, isOlderThan } from "./sweep-query.js";

// Output + body rendering
export { renderBody } from "./body.js";
export { renderOutput } from "./format.js";
