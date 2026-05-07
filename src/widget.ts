import type {
  BlockFactory,
  BlockDefinition,
  ExternalBlockDefinition,
  BaseBlock,
} from "@staffbase/widget-sdk";
import { configurationSchema, uiSchema } from "./configuration-schema";
import { getIntegration } from "reusable-components";
import {
  widgetName,
  widgetLabel,
  widgetAuthor,
  widgetVersion,
} from "virtual:widget-meta";
import iconSvg from "../assets/icon.svg";
import { WIDGET_STYLES } from "./styles";
import { resolveAuthState, isTokenExpired, type AuthState } from "./ms365-auth";
import {
  buildBodyHtml,
  buildEventsListHtml,
  buildFetchErrorHtml,
  buildConfigErrorHtml,
  escapeHtml,
} from "./html-builders";
import { fetchCalendarEvents, type CalendarEvent } from "./graph-api";
import { exportToCsv, exportToXlsx } from "./export";

const schemaAttributes = Object.keys(configurationSchema.properties || {});

const factory: BlockFactory = (BaseBlockClass, widgetApi) => {
  return class WidgetBlock extends BaseBlockClass implements BaseBlock {
    _authState: AuthState = { kind: "loading" };
    _events: CalendarEvent[] = [];
    _refreshing = false;

    constructor() {
      super();
    }

    _getShadow(): ShadowRoot {
      return this.shadowRoot ?? this.attachShadow({ mode: "open" });
    }

    _getConfig() {
      return {
        title: this.getAttribute("widget_title") ?? "SharePoint Calendar",
        buttonText: this.getAttribute("login_button_text") ?? "Sign in with Microsoft",
        exportFormat: (this.getAttribute("export_format") ?? "csv") as "csv" | "xlsx",
        siteId: this.getAttribute("site_id") ?? "",
        listId: this.getAttribute("list_id") ?? "",
        maxEvents: Math.min(500, Math.max(1, Number(this.getAttribute("max_events")) || 50)),
        showPastEvents: this.getAttribute("show_past_events") === "true",
      };
    }

    async renderBlock(_container: HTMLElement): Promise<void> {
      const { title, buttonText, exportFormat } = this._getConfig();
      const shadow = this._getShadow();

      shadow.innerHTML = `
        <style>${WIDGET_STYLES}</style>
        <div class="root">
          ${title ? `<h2 class="title">${escapeHtml(title)}</h2>` : ""}
          ${buildBodyHtml({ kind: "loading" }, buttonText, exportFormat)}
        </div>
      `;

      const info = await getIntegration(widgetApi, "ms365");
      this._authState = resolveAuthState(info);

      shadow.innerHTML = `
        <style>${WIDGET_STYLES}</style>
        <div class="root">
          ${title ? `<h2 class="title">${escapeHtml(title)}</h2>` : ""}
          ${buildBodyHtml(this._authState, buttonText, exportFormat)}
        </div>
      `;
      this._wireEvents();

      if (this._authState.kind === "ready") {
        this._fetchEvents();
      }
    }

    _wireEvents(): void {
      const shadow = this._getShadow();
      if (this._authState.kind === "logged_out") {
        const signInState = this._authState;
        shadow.querySelector("[data-sign-in]")?.addEventListener("click", () => {
          signInState.signIn();
        });
        return;
      }
      if (this._authState.kind === "ready") {
        shadow.querySelector("[data-download]")?.addEventListener("click", () => {
          this._triggerDownload();
        });
      }
    }

    async _fetchEvents(): Promise<void> {
      if (this._authState.kind !== "ready") return;
      const { siteId, listId, maxEvents, showPastEvents } = this._getConfig();

      if (!siteId || !listId) {
        this._updateEventsArea(buildConfigErrorHtml("Configure site_id and list_id in the widget settings."));
        return;
      }

      try {
        await this._refreshTokenIfNeeded();
        if (this._authState.kind !== "ready") return;
        const events = await fetchCalendarEvents(
          this._authState.accessToken,
          siteId,
          listId,
          { showPastEvents, maxEvents },
        );
        this._events = events;
        this._updateEventsArea(buildEventsListHtml(events));
        this._setDownloadEnabled(events.length > 0);
      } catch (err: any) {
        this._updateEventsArea(buildFetchErrorHtml(err.message ?? "Failed to load events"));
      }
    }

    _updateEventsArea(html: string): void {
      const shadow = this._getShadow();
      const el = shadow.querySelector("[data-events-area]");
      if (el) el.innerHTML = html;
    }

    _setDownloadEnabled(enabled: boolean): void {
      const shadow = this._getShadow();
      const btn = shadow.querySelector("[data-download]") as HTMLButtonElement | null;
      if (btn) btn.disabled = !enabled;
    }

    _triggerDownload(): void {
      if (!this._events.length) return;
      const { exportFormat } = this._getConfig();
      const today = new Date();
      const pad = (n: number) => String(n).padStart(2, "0");
      const dateStr = `${today.getFullYear()}-${pad(today.getMonth() + 1)}-${pad(today.getDate())}`;
      const filename = `calendar-export-${dateStr}.${exportFormat}`;
      if (exportFormat === "xlsx") {
        exportToXlsx(this._events, filename);
      } else {
        exportToCsv(this._events, filename);
      }
    }

    async _refreshTokenIfNeeded(): Promise<void> {
      if (this._authState.kind !== "ready") return;
      if (!isTokenExpired(this._authState.accessToken)) return;
      if (this._refreshing) return;
      this._refreshing = true;
      try {
        const info = await getIntegration(widgetApi, "ms365");
        this._authState = resolveAuthState(info);
      } finally {
        this._refreshing = false;
      }
    }

    attributeChangedCallback(): void {
      if (this._authState.kind === "loading") return;
      const { title, buttonText, exportFormat } = this._getConfig();
      const shadow = this._getShadow();
      shadow.innerHTML = `
        <style>${WIDGET_STYLES}</style>
        <div class="root">
          ${title ? `<h2 class="title">${escapeHtml(title)}</h2>` : ""}
          ${buildBodyHtml(this._authState, buttonText, exportFormat)}
        </div>
      `;
      this._wireEvents();
      if (this._authState.kind === "ready") {
        this._events = [];
        this._fetchEvents();
      }
    }

    static get observedAttributes() {
      return schemaAttributes;
    }
  };
};

const blockDefinition: BlockDefinition = {
  name: widgetName,
  label: widgetLabel,
  attributes: schemaAttributes,
  factory,
  configurationSchema,
  uiSchema,
  blockLevel: "block",
  iconUrl: `data:image/svg+xml,${encodeURIComponent(iconSvg)}`,
};

const externalBlockDefinition: ExternalBlockDefinition = {
  blockDefinition,
  author: widgetAuthor,
  version: widgetVersion,
};

window.defineBlock(externalBlockDefinition);
