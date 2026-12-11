/** The Google Calendar API v3 fake and the shared calendar data later modules build on. */

export { googleCalendar, HOST as GOOGLE_CALENDAR_HOST } from "./module.ts";
export {
  atLeast as calendarRoleAtLeast,
  CALENDAR_DATA as GOOGLE_CALENDAR_DATA,
  googleCalendarData,
  type AccessRule,
  type CalendarChange,
  type CalendarRecord,
  type CalendarRole,
  type ChangeListener,
  type GoogleCalendarData,
  type PutOptions,
  type StoredAttendee,
  type StoredConference,
  type StoredEvent,
  type StoredTime,
} from "./data.ts";
export { render as renderGoogleEvent } from "./resource.ts";
