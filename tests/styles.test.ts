import { describe, expect, test } from "bun:test";
import { WIDGET_STYLES } from "../src/styles";

describe("WIDGET_STYLES", () => {
  test("is a non-empty string", () => {
    expect(typeof WIDGET_STYLES).toBe("string");
    expect(WIDGET_STYLES.length).toBeGreaterThan(0);
  });

  test("scopes styles to :host", () => {
    expect(WIDGET_STYLES).toContain(":host");
  });

  test("contains spin keyframe animation", () => {
    expect(WIDGET_STYLES).toContain("@keyframes spin");
    expect(WIDGET_STYLES).toContain("border-top-color");
  });

  test("styles the download button", () => {
    expect(WIDGET_STYLES).toContain(".download-btn");
    expect(WIDGET_STYLES).toContain(":disabled");
  });

  test("styles the events list and items", () => {
    expect(WIDGET_STYLES).toContain(".events-list");
    expect(WIDGET_STYLES).toContain(".event-item");
    expect(WIDGET_STYLES).toContain(".event-title");
    expect(WIDGET_STYLES).toContain(".event-dates");
  });

  test("styles the login card and MS login button", () => {
    expect(WIDGET_STYLES).toContain(".login-card");
    expect(WIDGET_STYLES).toContain(".ms-login-btn");
  });

  test("styles the error, unavailable, and config-error cards", () => {
    expect(WIDGET_STYLES).toContain(".error-card");
    expect(WIDGET_STYLES).toContain(".unavailable-card");
    expect(WIDGET_STYLES).toContain(".config-error");
  });

  test("styles the description details element", () => {
    expect(WIDGET_STYLES).toContain(".event-desc-details");
    expect(WIDGET_STYLES).toContain(".event-desc-summary");
  });

  test("styles the empty and fetch-error states", () => {
    expect(WIDGET_STYLES).toContain(".empty-state");
    expect(WIDGET_STYLES).toContain(".fetch-error");
  });
});
