import { describe, expect, test } from "bun:test";

describe("configuration-schema", () => {
  // Bun module mock must be set before import — set up SectionHeaderRjsfComponent stub first.
  let configurationSchema: any;
  let uiSchema: any;

  test("loads schema module without error", async () => {
    await import("bun:test").then(({ mock }) =>
      mock.module("reusable-components", () => ({
        SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
        getIntegration: async () => null,
      }))
    );
    const mod = await import("../src/configuration-schema");
    configurationSchema = mod.configurationSchema;
    uiSchema = mod.uiSchema;
    expect(configurationSchema).toBeTruthy();
    expect(uiSchema).toBeTruthy();
  });

  test("schema has all required properties", () => {
    const props = Object.keys(configurationSchema?.properties ?? {});
    expect(props).toContain("site_id");
    expect(props).toContain("list_id");
    expect(props).toContain("widget_title");
    expect(props).toContain("login_button_text");
    expect(props).toContain("show_past_events");
    expect(props).toContain("max_events");
    expect(props).toContain("export_format");
  });

  test("max_events has correct min/max bounds", () => {
    const maxEvents = configurationSchema?.properties?.max_events;
    expect(maxEvents?.minimum).toBe(1);
    expect(maxEvents?.maximum).toBe(500);
    expect(maxEvents?.default).toBe(50);
  });

  test("export_format enumerates csv and xlsx", () => {
    const exportFormat = configurationSchema?.properties?.export_format;
    expect(exportFormat?.enum).toContain("csv");
    expect(exportFormat?.enum).toContain("xlsx");
    expect(exportFormat?.default).toBe("csv");
  });

  test("show_past_events defaults to false", () => {
    const showPast = configurationSchema?.properties?.show_past_events;
    expect(showPast?.type).toBe("boolean");
    expect(showPast?.default).toBe(false);
  });

  test("uiSchema lists all schema keys in ui:order", () => {
    const order: string[] = uiSchema?.["ui:order"] ?? [];
    expect(order).toContain("site_id");
    expect(order).toContain("list_id");
    expect(order).toContain("export_format");
    expect(order).toContain("show_past_events");
    expect(order).toContain("max_events");
  });

  test("export_format uses select widget", () => {
    expect(uiSchema?.export_format?.["ui:widget"]).toBe("select");
  });

  test("show_past_events uses checkbox widget", () => {
    expect(uiSchema?.show_past_events?.["ui:widget"]).toBe("checkbox");
  });
});
