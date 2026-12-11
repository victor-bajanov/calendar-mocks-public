/** Microsoft Graph sharing and directory: calendarPermissions, getSchedule, calendars, users. */

export { createGraphDirectoryModule, graphDirectory, STUCK_QUIRK as EXCHANGE_FREEBUSY_STUCK } from "./module.ts";
export {
  ANONYMOUS_ID as GRAPH_ANONYMOUS_PERMISSION_ID,
  graphSharing,
  ORGANIZATION_ID as GRAPH_ORGANIZATION_PERMISSION_ID,
  type CalendarLink,
  type GraphSharing,
  type PermissionView,
} from "./sharing.ts";
export { ROLES as GRAPH_CALENDAR_ROLES, type Holding as GraphCalendarHolding, type Role as GraphCalendarRole } from "./roles.ts";
export { maskPrivate, PRIVATE_SUBJECT } from "./private.ts";
