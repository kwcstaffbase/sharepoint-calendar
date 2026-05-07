import { describe, expect, test } from "bun:test";
import {
  decodeJwtPayload,
  hasRequiredScope,
  getScpClaim,
  resolveAuthState,
  isTokenExpired,
} from "../src/ms365-auth";
import type { IntegrationInformation } from "reusable-components";

function makeJwt(payload: Record<string, unknown>): string {
  const header = btoa(JSON.stringify({ alg: "RS256", typ: "JWT" }));
  const body = btoa(JSON.stringify(payload))
    .replace(/\+/g, "-")
    .replace(/\//g, "_")
    .replace(/=+$/, "");
  return `${header}.${body}.fakesignature`;
}

describe("decodeJwtPayload", () => {
  test("decodes a valid JWT payload", () => {
    const token = makeJwt({ scp: "Sites.Read.All User.Read", sub: "user1" });
    const payload = decodeJwtPayload(token);
    expect(payload.scp).toBe("Sites.Read.All User.Read");
    expect(payload.sub).toBe("user1");
  });

  test("returns empty object for invalid token with wrong parts", () => {
    expect(decodeJwtPayload("not-a-jwt")).toEqual({});
  });

  test("returns empty object for malformed base64 payload", () => {
    expect(decodeJwtPayload("a.!!!.c")).toEqual({});
  });

  test("handles base64url padding correctly", () => {
    const token = makeJwt({ name: "test" });
    const decoded = decodeJwtPayload(token);
    expect(decoded.name).toBe("test");
  });
});

describe("hasRequiredScope", () => {
  test("returns true when Sites.Read.All is present", () => {
    const token = makeJwt({ scp: "User.Read Sites.Read.All" });
    expect(hasRequiredScope(token)).toBe(true);
  });

  test("returns false when Sites.Read.All is missing", () => {
    const token = makeJwt({ scp: "User.Read Mail.Send" });
    expect(hasRequiredScope(token)).toBe(false);
  });

  test("returns false when scp is not a string", () => {
    const token = makeJwt({ scp: 123 });
    expect(hasRequiredScope(token)).toBe(false);
  });

  test("returns false when scp is absent", () => {
    const token = makeJwt({});
    expect(hasRequiredScope(token)).toBe(false);
  });

  test("does not match partial scope name", () => {
    const token = makeJwt({ scp: "Sites.Read" });
    expect(hasRequiredScope(token)).toBe(false);
  });
});

describe("getScpClaim", () => {
  test("returns scp string from token", () => {
    const token = makeJwt({ scp: "User.Read Sites.Read.All" });
    expect(getScpClaim(token)).toBe("User.Read Sites.Read.All");
  });

  test("returns empty string when scp is not a string", () => {
    const token = makeJwt({ scp: null });
    expect(getScpClaim(token)).toBe("");
  });
});

describe("resolveAuthState", () => {
  test("returns error when info is null", () => {
    const state = resolveAuthState(null);
    expect(state.kind).toBe("error");
  });

  test("returns unavailable when status is unavailable", () => {
    const info = { status: "unavailable", enabledFeatures: [], supportedFeatures: [] } as unknown as IntegrationInformation;
    expect(resolveAuthState(info).kind).toBe("unavailable");
  });

  test("returns logged_out when status is loggedOut", () => {
    const signIn = () => {};
    const info = { status: "loggedOut", enabledFeatures: [], supportedFeatures: [], signIn } as unknown as IntegrationInformation;
    const state = resolveAuthState(info);
    expect(state.kind).toBe("logged_out");
    if (state.kind === "logged_out") expect(state.signIn).toBe(signIn);
  });

  test("returns logged_out when status is loggedOut without signIn", () => {
    const info = { status: "loggedOut", enabledFeatures: [], supportedFeatures: [] } as unknown as IntegrationInformation;
    const state = resolveAuthState(info);
    expect(state.kind).toBe("logged_out");
    if (state.kind === "logged_out") state.signIn(); // covers fallback () => {}
  });

  test("returns logged_out when available but no token", () => {
    const info = { status: "available", enabledFeatures: [], supportedFeatures: [] } as unknown as IntegrationInformation;
    const state = resolveAuthState(info);
    expect(state.kind).toBe("logged_out");
    if (state.kind === "logged_out") state.signIn(); // covers fallback () => {}
  });

  test("returns missing_scope when token lacks Sites.Read.All", () => {
    const token = makeJwt({ scp: "User.Read" });
    const info = {
      status: "available",
      enabledFeatures: [],
      supportedFeatures: [],
      token: { accessToken: token },
    } as unknown as IntegrationInformation;
    const state = resolveAuthState(info);
    expect(state.kind).toBe("missing_scope");
    if (state.kind === "missing_scope") expect(state.scopes).toBe("User.Read");
  });

  test("returns ready when token has Sites.Read.All", () => {
    const token = makeJwt({ scp: "Sites.Read.All User.Read" });
    const info = {
      status: "available",
      enabledFeatures: [],
      supportedFeatures: [],
      token: { accessToken: token },
    } as unknown as IntegrationInformation;
    const state = resolveAuthState(info);
    expect(state.kind).toBe("ready");
    if (state.kind === "ready") expect(state.accessToken).toBe(token);
  });
});

describe("isTokenExpired", () => {
  test("returns true when exp is in the past", () => {
    const token = makeJwt({ exp: Math.floor(Date.now() / 1000) - 3600 });
    expect(isTokenExpired(token)).toBe(true);
  });

  test("returns false when exp is well in the future", () => {
    const token = makeJwt({ exp: Math.floor(Date.now() / 1000) + 3600 });
    expect(isTokenExpired(token)).toBe(false);
  });

  test("returns true when within the 60-second buffer window", () => {
    const token = makeJwt({ exp: Math.floor(Date.now() / 1000) + 30 });
    expect(isTokenExpired(token)).toBe(true);
  });

  test("returns true when exp claim is missing", () => {
    const token = makeJwt({ scp: "Sites.Read.All" });
    expect(isTokenExpired(token)).toBe(true);
  });

  test("returns true when exp is not a number", () => {
    const token = makeJwt({ exp: "never" });
    expect(isTokenExpired(token)).toBe(true);
  });

  test("respects custom bufferSeconds", () => {
    const token = makeJwt({ exp: Math.floor(Date.now() / 1000) + 120 });
    expect(isTokenExpired(token, 180)).toBe(true);
    expect(isTokenExpired(token, 60)).toBe(false);
  });
});
