import { CallToolResult } from "@modelcontextprotocol/sdk/types.js";
import { OAuth2Client } from "google-auth-library";
import { calendar_v3 } from "googleapis";
import { BaseToolHandler } from "./BaseToolHandler.js";
import { createStructuredResponse } from "../../utils/response-builder.js";
import {
  AccountCalendarSettings,
  GetCalendarSettingsResponse,
  WorkingLocationEntry,
  WorkingHoursSettings
} from "../../types/structured-responses.js";
import { McpError, ErrorCode } from "@modelcontextprotocol/sdk/types.js";
import type { ToolInputs } from "../../tools/registry.js";

export class GetCalendarSettingsHandler extends BaseToolHandler {
  async runTool(args: ToolInputs['get-calendar-settings'], accounts: Map<string, OAuth2Client>): Promise<CallToolResult> {
    const selectedAccounts = this.getClientsForAccounts(args.account, accounts);

    if (args.includeWorkingLocation) {
      if (!args.timeMin || !args.timeMax) {
        throw new McpError(
          ErrorCode.InvalidRequest,
          "timeMin and timeMax are required when includeWorkingLocation is true"
        );
      }
    }

    const results: AccountCalendarSettings[] = [];
    const warnings: string[] = [];

    for (const [accountId, client] of selectedAccounts.entries()) {
      try {
        const calendar = this.getCalendar(client);

        // Settings API (users/me) – only returns authenticated user's settings
        const settingsResp = await calendar.settings.list();
        const settings = settingsResp.data.items || [];

        const timezone = this.findSetting(settings, "timezone");
        const weekStartCode = this.findSetting(settings, "weekStart");

        const workingHours: WorkingHoursSettings | undefined = this.buildWorkingHours(settings);

        const accountSettings: AccountCalendarSettings = {
          accountId,
          timezone: timezone || undefined,
          weekStart: this.weekStartToLabel(weekStartCode),
          workingHours,
          rawSettings: settings
        };

        // Optionally include working location events from primary calendar
        if (args.includeWorkingLocation) {
          const workingLocations = await this.fetchWorkingLocations(calendar, args.timeMin!, args.timeMax!);
          accountSettings.workingLocations = workingLocations;
          // Also surface calendar timezone for working location events for clarity
          accountSettings.calendarTimezone = await this.getCalendarTimezone(client, "primary");
        }

        results.push(accountSettings);
      } catch (error) {
        warnings.push(`Account ${accountId}: ${error instanceof Error ? error.message : String(error)}`);
      }
    }

    if (results.length === 0) {
      throw new McpError(
        ErrorCode.InternalError,
        warnings.length ? warnings.join("; ") : "Failed to retrieve calendar settings"
      );
    }

    const response: GetCalendarSettingsResponse = {
      accounts: results,
      timeRange: args.includeWorkingLocation ? { start: args.timeMin!, end: args.timeMax! } : undefined,
      warnings: warnings.length ? warnings : undefined,
      note: "Google Calendar Settings API is limited to the authenticated user (users/me). Working locations are derived from workingLocation events on the primary calendar."
    };

    return createStructuredResponse(response);
  }

  private findSetting(settings: calendar_v3.Schema$Setting[], id: string): string | undefined {
    return settings.find(s => s.id === id)?.value || undefined;
  }

  private buildWorkingHours(settings: calendar_v3.Schema$Setting[]): WorkingHoursSettings | undefined {
    const start = this.findSetting(settings, "workingHoursStart");
    const end = this.findSetting(settings, "workingHoursEnd");
    const days = this.findSetting(settings, "workingHoursDays");

    if (!start && !end && !days) return undefined;

    const startMinutes = start ? parseInt(start, 10) : undefined;
    const endMinutes = end ? parseInt(end, 10) : undefined;
    const bitmask = days ? parseInt(days, 10) : undefined;

    return {
      start: this.minutesToHHMM(startMinutes),
      end: this.minutesToHHMM(endMinutes),
      startMinutes: startMinutes ?? undefined,
      endMinutes: endMinutes ?? undefined,
      days: this.parseDaysBitmask(bitmask),
      rawDaysBitmask: bitmask
    };
  }

  private minutesToHHMM(minutes?: number): string | undefined {
    if (minutes === undefined || Number.isNaN(minutes)) return undefined;
    const h = Math.floor(minutes / 60);
    const m = minutes % 60;
    return `${h.toString().padStart(2, "0")}:${m.toString().padStart(2, "0")}`;
  }

  private parseDaysBitmask(bitmask?: number): string[] {
    if (bitmask === undefined || Number.isNaN(bitmask)) return [];
    const days = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
    return days.filter((_, i) => (bitmask & (1 << i)) !== 0);
  }

  private weekStartToLabel(code?: string): string | undefined {
    if (!code) return undefined;
    const map: Record<string, string> = {
      "0": "Sunday",
      "1": "Monday",
      "2": "Tuesday",
      "3": "Wednesday",
      "4": "Thursday",
      "5": "Friday",
      "6": "Saturday"
    };
    return map[code] || code;
  }

  private async fetchWorkingLocations(
    calendar: calendar_v3.Calendar,
    timeMin: string,
    timeMax: string
  ): Promise<WorkingLocationEntry[]> {
    const items: calendar_v3.Schema$Event[] = [];
    let pageToken: string | undefined;

    do {
      const resp = await calendar.events.list({
        calendarId: "primary",
        eventTypes: ["workingLocation"],
        timeMin,
        timeMax,
        singleEvents: true,
        maxResults: 2500,
        pageToken
      });

      if (resp.data.items?.length) {
        items.push(...resp.data.items);
      }

      pageToken = resp.data.nextPageToken || undefined;
    } while (pageToken);

    return items.map(ev => ({
      start: ev.start?.dateTime || ev.start?.date || "",
      end: ev.end?.dateTime || ev.end?.date || "",
      type: ev.workingLocationProperties?.type as WorkingLocationEntry["type"],
      label: ev.workingLocationProperties?.customLocation?.label
        || ev.workingLocationProperties?.officeLocation?.label,
      buildingId: ev.workingLocationProperties?.officeLocation?.buildingId,
      floorId: ev.workingLocationProperties?.officeLocation?.floorId,
      floorSectionId: ev.workingLocationProperties?.officeLocation?.floorSectionId,
      deskId: ev.workingLocationProperties?.officeLocation?.deskId,
      calendarId: ev.organizer?.email || undefined,
      sourceEventId: ev.id || undefined,
      timeZone: ev.start?.timeZone || ev.end?.timeZone
    }));
  }
}
