/** Microsoft Graph calendar: the routes module and the shared store later Microsoft modules build on. */

export { createGraphCalendarModule, graphCalendar } from "./module.ts";
export {
  graphCalendars,
  STORE_KEY as GRAPH_CALENDAR_STORE,
  type AccessNeed,
  type AccessRule,
  type CreateOptions as GraphCalendarCreateOptions,
  type GraphCalendars,
  type GraphCalendarWrite,
  type ReadView,
  type WriteOptions as GraphCalendarWriteOptions,
} from "./store.ts";
export { EVENT_PROPERTIES, renderEvent, type ExtendedProperty, type GraphAttendee, type RenderOptions, type StoredEvent } from "./event.ts";
export { GRAPH_HOST, GRAPH_ROOT, GraphInputError, parsePrefer, type Prefs } from "./wire.ts";
