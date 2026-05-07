import type { JSONSchema7 } from "json-schema";
import { SectionHeaderRjsfComponent } from "reusable-components";

export const configurationSchema: JSONSchema7 = {
  type: "object",
  properties: {
    section_settings: { type: "null", title: "Settings" },
    widget_title: {
      type: "string",
      title: "Widget title",
      default: "SharePoint Calendar",
    },
    login_button_text: {
      type: "string",
      title: "Login button text",
      default: "Sign in with Microsoft",
    },
    site_id: {
      type: "string",
      title: "SharePoint site ID",
    },
    list_id: {
      type: "string",
      title: "Calendar list ID",
    },
    show_past_events: {
      type: "boolean",
      title: "Show past events",
      default: false,
    },
    max_events: {
      type: "integer",
      title: "Max events",
      default: 50,
      minimum: 1,
      maximum: 500,
    },
    export_format: {
      type: "string",
      title: "Export format",
      enum: ["csv", "xlsx"],
      default: "csv",
    },
  },
};

export const uiSchema = {
  "ui:order": [
    "section_settings",
    "widget_title",
    "login_button_text",
    "site_id",
    "list_id",
    "show_past_events",
    "max_events",
    "export_format",
  ],
  section_settings: { "ui:field": SectionHeaderRjsfComponent, "ui:options": { label: false } },
  widget_title: { "ui:widget": "text", "ui:placeholder": "e.g. SharePoint Calendar" },
  login_button_text: { "ui:widget": "text", "ui:placeholder": "e.g. Sign in with Microsoft" },
  site_id: { "ui:widget": "text", "ui:placeholder": "e.g. contoso.sharepoint.com,abc123,def456" },
  list_id: { "ui:widget": "text", "ui:placeholder": "e.g. {guid}" },
  show_past_events: { "ui:widget": "checkbox" },
  max_events: { "ui:widget": "updown" },
  export_format: { "ui:widget": "select" },
};
