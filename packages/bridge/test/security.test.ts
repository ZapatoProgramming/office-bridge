import { describe, expect, it } from "vitest";
import { bearerMatches, isAllowedHost, isAllowedOrigin } from "../src/security.js";

describe("isAllowedOrigin", () => {
  it("accepts only the add-in's own HTTPS origin", () => {
    expect(isAllowedOrigin("https://localhost:47823", 47823)).toBe(true);
    expect(isAllowedOrigin("https://127.0.0.1:47823", 47823)).toBe(true);
  });

  it("rejects other sites, other ports, plain http and a missing origin", () => {
    expect(isAllowedOrigin("https://evil.com", 47823)).toBe(false);
    expect(isAllowedOrigin("https://localhost:3000", 47823)).toBe(false);
    expect(isAllowedOrigin("http://localhost:47823", 47823)).toBe(false);
    expect(isAllowedOrigin(undefined, 47823)).toBe(false);
    expect(isAllowedOrigin("null", 47823)).toBe(false);
  });
});

describe("isAllowedHost", () => {
  it("accepts loopback host headers on our port", () => {
    expect(isAllowedHost("localhost:47823", 47823)).toBe(true);
    expect(isAllowedHost("127.0.0.1:47823", 47823)).toBe(true);
  });

  it("rejects foreign hosts (DNS rebinding) and a missing header", () => {
    expect(isAllowedHost("attacker.com:47823", 47823)).toBe(false);
    expect(isAllowedHost("localhost.attacker.com:47823", 47823)).toBe(false);
    expect(isAllowedHost(undefined, 47823)).toBe(false);
  });
});

describe("bearerMatches", () => {
  const token = "a".repeat(64);

  it("accepts the exact bearer token", () => {
    expect(bearerMatches(`Bearer ${token}`, token)).toBe(true);
  });

  it("rejects a wrong token, a token of another length, other schemes and no header", () => {
    expect(bearerMatches(`Bearer ${"b".repeat(64)}`, token)).toBe(false);
    expect(bearerMatches("Bearer short", token)).toBe(false);
    expect(bearerMatches(`Basic ${token}`, token)).toBe(false);
    expect(bearerMatches(undefined, token)).toBe(false);
  });
});
