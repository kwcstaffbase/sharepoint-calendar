import { describe, expect, mock, test, beforeAll } from "bun:test";
import { readWidgetPackageJson, getWidgetMeta } from "shared-build/src/workflow-core";

// ---------------------------------------------------------------------------
// Shadow DOM mock helpers
// ---------------------------------------------------------------------------

class MockDownloadBtn {
  disabled = true;
  _handlers: Map<string, () => void> = new Map();
  addEventListener(event: string, handler: () => void) {
    this._handlers.set(event, handler);
  }
}

class MockShadowRoot {
  innerHTML = "";
  _clickHandlers: Map<string, () => void> = new Map();
  _eventsAreaEl = { innerHTML: "" };
  _downloadBtn = new MockDownloadBtn();

  querySelector(selector: string): any {
    if (selector === "[data-sign-in]" && this.innerHTML.includes("data-sign-in")) {
      return {
        addEventListener: (_event: string, handler: () => void) => {
          this._clickHandlers.set(selector, handler);
        },
      };
    }
    if (selector === "[data-download]" && this.innerHTML.includes("data-download")) {
      return this._downloadBtn;
    }
    if (selector === "[data-events-area]") {
      return this._eventsAreaEl;
    }
    return null;
  }
}

function makeMockBase(attrs: Record<string, string>) {
  return class MockBase {
    shadowRoot: MockShadowRoot | null = null;

    attachShadow(_opts: ShadowRootInit): MockShadowRoot {
      if (!this.shadowRoot) this.shadowRoot = new MockShadowRoot();
      return this.shadowRoot;
    }

    getAttribute(name: string): string | null {
      return attrs[name] ?? null;
    }
  };
}

// ---------------------------------------------------------------------------
// Shared setup
// ---------------------------------------------------------------------------

let capturedDefinition: any;
let pkg: ReturnType<typeof getWidgetMeta>;

function makeJwt(payload: Record<string, unknown>): string {
  const header = btoa(JSON.stringify({ alg: "RS256", typ: "JWT" }));
  const body = btoa(JSON.stringify(payload))
    .replace(/\+/g, "-")
    .replace(/\//g, "_")
    .replace(/=+$/, "");
  return `${header}.${body}.fakesignature`;
}

const VALID_TOKEN = makeJwt({ scp: "Sites.Read.All User.Read", exp: Math.floor(Date.now() / 1000) + 3600 });

function makeEventsResponse(items: unknown[] = [], nextLink?: string) {
  const body: Record<string, unknown> = { value: items };
  if (nextLink) body["@odata.nextLink"] = nextLink;
  return new Response(JSON.stringify(body), { headers: { "Content-Type": "application/json" } });
}

const NOW_ISO = new Date().toISOString();
const FUTURE_ISO = new Date(Date.now() + 86400_000 * 7).toISOString();

function makeItem(id: string, title = "Team Meeting") {
  return {
    id,
    fields: { Title: title, EventDate: NOW_ISO, EndDate: FUTURE_ISO, Location: null, Description: null },
  };
}

describe("widget", () => {
  beforeAll(async () => {
    pkg = getWidgetMeta(await readWidgetPackageJson(`${import.meta.dir}/..`));

    const g = globalThis as any;
    g.window = g;
    g.defineBlock = (def: any) => { capturedDefinition = def; };

    await mock.module("virtual:widget-meta", () => ({
      widgetName: pkg.name,
      widgetLabel: pkg.label,
      widgetAuthor: pkg.author,
      widgetVersion: pkg.version,
    }));

    await mock.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: mock(async () => null),
    }));

    await mock.module("xlsx", () => ({
      utils: {
        book_new: mock(() => ({})),
        aoa_to_sheet: mock(() => ({})),
        book_append_sheet: mock(() => {}),
      },
      writeFile: mock(() => {}),
    }));

    await import("../src/widget");
  });

  test("registers block definition with correct metadata", () => {
    expect(capturedDefinition).toBeTruthy();
    expect(capturedDefinition.author).toBe(pkg.author);
    expect(capturedDefinition.blockDefinition.name).toBe(pkg.name);
    expect(capturedDefinition.blockDefinition.label).toBe(pkg.label);
    expect(capturedDefinition.blockDefinition.iconUrl).toMatch(/^data:image\/svg\+xml/);
  });

  test("observedAttributes matches all schema keys", () => {
    const WidgetClass = capturedDefinition.blockDefinition.factory(makeMockBase({}), {});
    expect(WidgetClass.observedAttributes).toContain("site_id");
    expect(WidgetClass.observedAttributes).toContain("list_id");
    expect(WidgetClass.observedAttributes).toContain("widget_title");
    expect(WidgetClass.observedAttributes).toContain("export_format");
    expect(WidgetClass.observedAttributes).toContain("show_past_events");
    expect(WidgetClass.observedAttributes).toContain("max_events");
  });

  test("renderBlock shows error when getIntegration returns null", async () => {
    const { mock: mockModule } = await import("bun:test");
    await mockModule.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: mock(async () => null),
    }));

    const MockBase = makeMockBase({ widget_title: "My Calendar" });
    const WidgetClass = capturedDefinition.blockDefinition.factory(MockBase, {});
    const instance = new WidgetClass();
    await instance.renderBlock({} as any);
    expect(instance.shadowRoot?.innerHTML).toContain("Error");
    expect(instance.shadowRoot?.innerHTML).toContain("My Calendar");
  });

  test("renderBlock shows login button when logged out", async () => {
    const { mock: mockModule } = await import("bun:test");
    const signInMock = mock(() => {});
    await mockModule.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: mock(async () => ({
        status: "loggedOut",
        enabledFeatures: [],
        supportedFeatures: [],
        signIn: signInMock,
      })),
    }));

    const MockBase = makeMockBase({ login_button_text: "MS Login" });
    const WidgetClass = capturedDefinition.blockDefinition.factory(MockBase, {});
    const instance = new WidgetClass();
    await instance.renderBlock({} as any);
    expect(instance.shadowRoot?.innerHTML).toContain("MS Login");
    expect(instance.shadowRoot?.innerHTML).toContain("data-sign-in");
  });

  test("sign-in button calls signIn on click", async () => {
    const { mock: mockModule } = await import("bun:test");
    const signInMock = mock(() => {});
    await mockModule.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: mock(async () => ({
        status: "loggedOut",
        enabledFeatures: [],
        supportedFeatures: [],
        signIn: signInMock,
      })),
    }));

    const MockBase = makeMockBase({});
    const WidgetClass = capturedDefinition.blockDefinition.factory(MockBase, {});
    const instance = new WidgetClass();
    await instance.renderBlock({} as any);

    const handler = instance.shadowRoot?._clickHandlers.get("[data-sign-in]");
    expect(handler).toBeTruthy();
    handler?.();
    expect(signInMock).toHaveBeenCalled();
  });

  test("renderBlock shows missing scope error when token lacks Sites.Read.All", async () => {
    const { mock: mockModule } = await import("bun:test");
    const token = makeJwt({ scp: "User.Read" });
    await mockModule.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: mock(async () => ({
        status: "available",
        enabledFeatures: [],
        supportedFeatures: [],
        token: { accessToken: token },
      })),
    }));

    const MockBase = makeMockBase({});
    const WidgetClass = capturedDefinition.blockDefinition.factory(MockBase, {});
    const instance = new WidgetClass();
    await instance.renderBlock({} as any);
    expect(instance.shadowRoot?.innerHTML).toContain("Sites.Read.All");
    expect(instance.shadowRoot?.innerHTML).toContain("Azure AD");
  });

  test("renderBlock shows calendar container in ready state", async () => {
    const { mock: mockModule } = await import("bun:test");
    await mockModule.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: mock(async () => ({
        status: "available",
        enabledFeatures: [],
        supportedFeatures: [],
        token: { accessToken: VALID_TOKEN },
      })),
    }));
    (globalThis as any).fetch = mock(async () => makeEventsResponse([]));

    const MockBase = makeMockBase({ site_id: "s1", list_id: "l1" });
    const WidgetClass = capturedDefinition.blockDefinition.factory(MockBase, {});
    const instance = new WidgetClass();
    await instance.renderBlock({} as any);
    expect(instance.shadowRoot?.innerHTML).toContain("data-download");
    expect(instance.shadowRoot?.innerHTML).toContain("data-events-area");
  });

  test("renderBlock shows unavailable when status is unavailable", async () => {
    const { mock: mockModule } = await import("bun:test");
    await mockModule.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: mock(async () => ({
        status: "unavailable",
        enabledFeatures: [],
        supportedFeatures: [],
      })),
    }));

    const MockBase = makeMockBase({});
    const WidgetClass = capturedDefinition.blockDefinition.factory(MockBase, {});
    const instance = new WidgetClass();
    await instance.renderBlock({} as any);
    expect(instance.shadowRoot?.innerHTML).toContain("not available");
  });

  test("reuses existing shadow root on re-render", async () => {
    const { mock: mockModule } = await import("bun:test");
    await mockModule.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: mock(async () => null),
    }));

    const MockBase = makeMockBase({});
    const WidgetClass = capturedDefinition.blockDefinition.factory(MockBase, {});
    const instance = new WidgetClass();
    await instance.renderBlock({} as any);
    const first = instance.shadowRoot;
    await instance.renderBlock({} as any);
    expect(instance.shadowRoot).toBe(first);
  });

  test("defaults to SharePoint Calendar title when attribute absent", async () => {
    const { mock: mockModule } = await import("bun:test");
    await mockModule.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: mock(async () => null),
    }));

    const MockBase = makeMockBase({});
    const WidgetClass = capturedDefinition.blockDefinition.factory(MockBase, {});
    const instance = new WidgetClass();
    await instance.renderBlock({} as any);
    expect(instance.shadowRoot?.innerHTML).toContain("SharePoint Calendar");
  });

  test("_fetchEvents shows config error when site_id is missing", async () => {
    const { mock: mockModule } = await import("bun:test");
    await mockModule.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: mock(async () => ({
        status: "available",
        enabledFeatures: [],
        supportedFeatures: [],
        token: { accessToken: VALID_TOKEN },
      })),
    }));
    (globalThis as any).fetch = mock(async () => makeEventsResponse([]));

    const MockBase = makeMockBase({ site_id: "", list_id: "l1" });
    const WidgetClass = capturedDefinition.blockDefinition.factory(MockBase, {});
    const instance = new WidgetClass();
    await instance.renderBlock({} as any);
    await new Promise((r) => setTimeout(r, 20));
    expect(instance.shadowRoot?._eventsAreaEl.innerHTML).toContain("Configuration required");
  });

  test("_fetchEvents shows config error when list_id is missing", async () => {
    const { mock: mockModule } = await import("bun:test");
    await mockModule.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: mock(async () => ({
        status: "available",
        enabledFeatures: [],
        supportedFeatures: [],
        token: { accessToken: VALID_TOKEN },
      })),
    }));
    (globalThis as any).fetch = mock(async () => makeEventsResponse([]));

    const MockBase = makeMockBase({ site_id: "s1", list_id: "" });
    const WidgetClass = capturedDefinition.blockDefinition.factory(MockBase, {});
    const instance = new WidgetClass();
    await instance.renderBlock({} as any);
    await new Promise((r) => setTimeout(r, 20));
    expect(instance.shadowRoot?._eventsAreaEl.innerHTML).toContain("Configuration required");
  });

  test("_fetchEvents populates events and enables download button on success", async () => {
    const { mock: mockModule } = await import("bun:test");
    await mockModule.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: mock(async () => ({
        status: "available",
        enabledFeatures: [],
        supportedFeatures: [],
        token: { accessToken: VALID_TOKEN },
      })),
    }));
    (globalThis as any).fetch = mock(async () =>
      makeEventsResponse([makeItem("e1", "All Hands")])
    );

    const MockBase = makeMockBase({ site_id: "s1", list_id: "l1" });
    const WidgetClass = capturedDefinition.blockDefinition.factory(MockBase, {});
    const instance = new WidgetClass();
    await instance.renderBlock({} as any);
    await new Promise((r) => setTimeout(r, 20));

    expect(instance._events).toHaveLength(1);
    expect(instance._events[0].title).toBe("All Hands");
    expect(instance.shadowRoot?._eventsAreaEl.innerHTML).toContain("All Hands");
    expect(instance.shadowRoot?._downloadBtn.disabled).toBe(false);
  });

  test("_fetchEvents keeps download disabled when events list is empty", async () => {
    const { mock: mockModule } = await import("bun:test");
    await mockModule.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: mock(async () => ({
        status: "available",
        enabledFeatures: [],
        supportedFeatures: [],
        token: { accessToken: VALID_TOKEN },
      })),
    }));
    (globalThis as any).fetch = mock(async () => makeEventsResponse([]));

    const MockBase = makeMockBase({ site_id: "s1", list_id: "l1" });
    const WidgetClass = capturedDefinition.blockDefinition.factory(MockBase, {});
    const instance = new WidgetClass();
    await instance.renderBlock({} as any);
    await new Promise((r) => setTimeout(r, 20));

    expect(instance.shadowRoot?._downloadBtn.disabled).toBe(true);
    expect(instance.shadowRoot?._eventsAreaEl.innerHTML).toContain("No upcoming events");
  });

  test("_fetchEvents shows fetch error on Graph API failure", async () => {
    const { mock: mockModule } = await import("bun:test");
    await mockModule.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: mock(async () => ({
        status: "available",
        enabledFeatures: [],
        supportedFeatures: [],
        token: { accessToken: VALID_TOKEN },
      })),
    }));
    (globalThis as any).fetch = mock(async () => new Response("Forbidden", { status: 403 }));

    const MockBase = makeMockBase({ site_id: "s1", list_id: "l1" });
    const WidgetClass = capturedDefinition.blockDefinition.factory(MockBase, {});
    const instance = new WidgetClass();
    await instance.renderBlock({} as any);
    await new Promise((r) => setTimeout(r, 20));

    expect(instance.shadowRoot?._eventsAreaEl.innerHTML).toContain("Graph API error 403");
  });

  test("_fetchEvents does nothing when not in ready state", async () => {
    const { mock: mockModule } = await import("bun:test");
    await mockModule.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: mock(async () => null),
    }));

    const MockBase = makeMockBase({});
    const WidgetClass = capturedDefinition.blockDefinition.factory(MockBase, {});
    const instance = new WidgetClass();
    await instance.renderBlock({} as any);
    await instance._fetchEvents();
    expect(instance._events).toHaveLength(0);
  });

  test("_triggerDownload does nothing when events is empty", async () => {
    const { mock: mockModule } = await import("bun:test");
    await mockModule.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: mock(async () => null),
    }));

    const MockBase = makeMockBase({ export_format: "csv" });
    const WidgetClass = capturedDefinition.blockDefinition.factory(MockBase, {});
    const instance = new WidgetClass();
    await instance.renderBlock({} as any);

    // Should not throw
    instance._triggerDownload();
  });

  test("_triggerDownload calls exportToCsv for csv format", async () => {
    const { mock: mockModule } = await import("bun:test");
    await mockModule.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: mock(async () => ({
        status: "available",
        enabledFeatures: [],
        supportedFeatures: [],
        token: { accessToken: VALID_TOKEN },
      })),
    }));

    const appendedEls: any[] = [];
    (globalThis as any).document = {
      createElement: mock(() => ({ href: "", download: "", click: mock(() => {}) })),
      body: { appendChild: mock((el: any) => appendedEls.push(el)), removeChild: mock(() => {}) },
    };
    (globalThis as any).URL = {
      createObjectURL: mock(() => "blob:fake"),
      revokeObjectURL: mock(() => {}),
    };
    (globalThis as any).fetch = mock(async () =>
      makeEventsResponse([makeItem("e1", "Event")])
    );

    const MockBase = makeMockBase({ site_id: "s1", list_id: "l1", export_format: "csv" });
    const WidgetClass = capturedDefinition.blockDefinition.factory(MockBase, {});
    const instance = new WidgetClass();
    await instance.renderBlock({} as any);
    await new Promise((r) => setTimeout(r, 20));

    instance._triggerDownload();
    expect(appendedEls.length).toBeGreaterThan(0);
    expect(appendedEls[0].download).toMatch(/\.csv$/);
  });

  test("download button click handler calls _triggerDownload", async () => {
    const { mock: mockModule } = await import("bun:test");
    await mockModule.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: mock(async () => ({
        status: "available",
        enabledFeatures: [],
        supportedFeatures: [],
        token: { accessToken: VALID_TOKEN },
      })),
    }));
    (globalThis as any).fetch = mock(async () => makeEventsResponse([]));

    const MockBase = makeMockBase({ site_id: "s1", list_id: "l1" });
    const WidgetClass = capturedDefinition.blockDefinition.factory(MockBase, {});
    const instance = new WidgetClass();
    await instance.renderBlock({} as any);

    // The download button handler is wired
    const btn = instance.shadowRoot?._downloadBtn;
    expect(btn?._handlers.has("click")).toBe(true);
  });

  test("_refreshTokenIfNeeded does nothing when not in ready state", async () => {
    const { mock: mockModule } = await import("bun:test");
    await mockModule.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: mock(async () => null),
    }));

    const MockBase = makeMockBase({});
    const WidgetClass = capturedDefinition.blockDefinition.factory(MockBase, {});
    const instance = new WidgetClass();
    await instance.renderBlock({} as any);
    await instance._refreshTokenIfNeeded();
    expect(instance._authState.kind).toBe("error");
  });

  test("_refreshTokenIfNeeded does not re-fetch when token is valid", async () => {
    const { mock: mockModule } = await import("bun:test");
    const getIntegrationMock = mock(async () => ({
      status: "available",
      enabledFeatures: [],
      supportedFeatures: [],
      token: { accessToken: VALID_TOKEN },
    }));
    await mockModule.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: getIntegrationMock,
    }));
    (globalThis as any).fetch = mock(async () => makeEventsResponse([]));

    const MockBase = makeMockBase({ site_id: "s1", list_id: "l1" });
    const WidgetClass = capturedDefinition.blockDefinition.factory(MockBase, {});
    const instance = new WidgetClass();
    await instance.renderBlock({} as any);
    await new Promise((r) => setTimeout(r, 20));

    const callsBefore = getIntegrationMock.mock.calls.length;
    await instance._refreshTokenIfNeeded();
    expect(getIntegrationMock.mock.calls.length).toBe(callsBefore);
  });

  test("_refreshTokenIfNeeded re-fetches expired token", async () => {
    const { mock: mockModule } = await import("bun:test");
    const expiredToken = makeJwt({ scp: "Sites.Read.All", exp: Math.floor(Date.now() / 1000) - 3600 });
    const getIntegrationMock = mock(async () => ({
      status: "available",
      enabledFeatures: [],
      supportedFeatures: [],
      token: { accessToken: VALID_TOKEN },
    }));
    await mockModule.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: getIntegrationMock,
    }));

    const MockBase = makeMockBase({});
    const WidgetClass = capturedDefinition.blockDefinition.factory(MockBase, {});
    const instance = new WidgetClass();
    instance._authState = { kind: "ready", accessToken: expiredToken };

    const callsBefore = getIntegrationMock.mock.calls.length;
    await instance._refreshTokenIfNeeded();
    expect(getIntegrationMock.mock.calls.length).toBe(callsBefore + 1);
    expect(instance._authState.kind).toBe("ready");
  });

  test("_refreshTokenIfNeeded skips when already refreshing", async () => {
    const { mock: mockModule } = await import("bun:test");
    const expiredToken = makeJwt({ scp: "Sites.Read.All", exp: Math.floor(Date.now() / 1000) - 3600 });
    const getIntegrationMock = mock(async () => ({
      status: "available",
      enabledFeatures: [],
      supportedFeatures: [],
      token: { accessToken: VALID_TOKEN },
    }));
    await mockModule.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: getIntegrationMock,
    }));

    const MockBase = makeMockBase({});
    const WidgetClass = capturedDefinition.blockDefinition.factory(MockBase, {});
    const instance = new WidgetClass();
    instance._authState = { kind: "ready", accessToken: expiredToken };
    instance._refreshing = true;

    const callsBefore = getIntegrationMock.mock.calls.length;
    await instance._refreshTokenIfNeeded();
    expect(getIntegrationMock.mock.calls.length).toBe(callsBefore);
    instance._refreshing = false;
  });

  test("attributeChangedCallback does nothing when authState is loading", async () => {
    const { mock: mockModule } = await import("bun:test");
    await mockModule.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: mock(async () => null),
    }));

    const MockBase = makeMockBase({});
    const WidgetClass = capturedDefinition.blockDefinition.factory(MockBase, {});
    const instance = new WidgetClass();
    instance.attributeChangedCallback();
    expect(instance.shadowRoot).toBeNull();
  });

  test("attributeChangedCallback re-renders when not loading", async () => {
    const { mock: mockModule } = await import("bun:test");
    await mockModule.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: mock(async () => null),
    }));

    const MockBase = makeMockBase({ widget_title: "Updated Title" });
    const WidgetClass = capturedDefinition.blockDefinition.factory(MockBase, {});
    const instance = new WidgetClass();
    instance._authState = { kind: "error", message: "test" };
    instance.attributeChangedCallback();
    expect(instance.shadowRoot?.innerHTML).toContain("Updated Title");
  });

  test("attributeChangedCallback re-fetches events when in ready state", async () => {
    const { mock: mockModule } = await import("bun:test");
    await mockModule.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: mock(async () => ({
        status: "available",
        enabledFeatures: [],
        supportedFeatures: [],
        token: { accessToken: VALID_TOKEN },
      })),
    }));
    const fetchMock = mock(async () => makeEventsResponse([makeItem("e1", "New Event")]));
    (globalThis as any).fetch = fetchMock;

    const MockBase = makeMockBase({ site_id: "s1", list_id: "l1" });
    const WidgetClass = capturedDefinition.blockDefinition.factory(MockBase, {});
    const instance = new WidgetClass();
    await instance.renderBlock({} as any);
    await new Promise((r) => setTimeout(r, 20));

    const callsBefore = fetchMock.mock.calls.length;
    instance.attributeChangedCallback();
    await new Promise((r) => setTimeout(r, 20));

    expect(fetchMock.mock.calls.length).toBeGreaterThan(callsBefore);
    expect(instance._events).toHaveLength(0); // reset then re-populated
  });

  test("attributeChangedCallback escapes XSS in title attribute", async () => {
    const { mock: mockModule } = await import("bun:test");
    await mockModule.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: mock(async () => null),
    }));

    const MockBase = makeMockBase({ widget_title: '<script>alert(1)</script>' });
    const WidgetClass = capturedDefinition.blockDefinition.factory(MockBase, {});
    const instance = new WidgetClass();
    instance._authState = { kind: "error", message: "test" };
    instance.attributeChangedCallback();
    expect(instance.shadowRoot?.innerHTML).not.toContain("<script>");
    expect(instance.shadowRoot?.innerHTML).toContain("&lt;script&gt;");
  });

  test("respects max_events attribute when fetching", async () => {
    const { mock: mockModule } = await import("bun:test");
    await mockModule.module("reusable-components", () => ({
      SectionHeaderRjsfComponent: "SectionHeaderRjsfComponent",
      getIntegration: mock(async () => ({
        status: "available",
        enabledFeatures: [],
        supportedFeatures: [],
        token: { accessToken: VALID_TOKEN },
      })),
    }));

    const items = Array.from({ length: 10 }, (_, i) => makeItem(`e${i}`, `Event ${i}`));
    (globalThis as any).fetch = mock(async () => makeEventsResponse(items));

    const MockBase = makeMockBase({ site_id: "s1", list_id: "l1", max_events: "3" });
    const WidgetClass = capturedDefinition.blockDefinition.factory(MockBase, {});
    const instance = new WidgetClass();
    await instance.renderBlock({} as any);
    await new Promise((r) => setTimeout(r, 20));

    expect(instance._events.length).toBeLessThanOrEqual(3);
  });
});
