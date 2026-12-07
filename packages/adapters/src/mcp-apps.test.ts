import { describe, expect, it } from "vitest";
import { mcpAppBlock, mcpAppResourceUri } from "./mcp-apps.js";

const tool = {
  name: "activity",
  inputSchema: { type: "object" as const },
  annotations: { readOnlyHint: true },
  _meta: { ui: { resourceUri: "ui://example/chart" } },
};

describe("MCP app cards", () => {
  it("keeps the actual input and result with the server and tool binding", () => {
    const result = { content: [], structuredContent: { count: 7 } };
    expect(
      mcpAppBlock(
        "server",
        "activity",
        { title: "activity", resourceUri: "ui://example/chart" },
        { day: "2026-01-01" },
        result,
      ),
    ).toEqual({
      kind: "mcp_app",
      serverId: "server",
      toolName: "activity",
      title: "activity",
      resourceUri: "ui://example/chart",
      arguments: { day: "2026-01-01" },
      result,
    });
  });
  it("requires an explicit read-only declaration and an app URI", () => {
    expect(mcpAppResourceUri({ ...tool, annotations: {} })).toBeUndefined();
    expect(mcpAppResourceUri({ ...tool, annotations: { readOnlyHint: false } })).toBeUndefined();
    expect(
      mcpAppResourceUri({ ...tool, _meta: { ui: { resourceUri: "https://example.test" } } }),
    ).toBeUndefined();
    expect(mcpAppResourceUri({ ...tool, _meta: { "ui/resourceUri": "ui://legacy/chart" } })).toBe(
      "ui://legacy/chart",
    );
  });
  it("does not create a chart from a failed or oversized result", () => {
    expect(
      mcpAppBlock(
        "server",
        "activity",
        { title: "activity", resourceUri: "ui://example/chart" },
        {},
        { isError: true, content: [] },
      ),
    ).toBeUndefined();
    expect(
      mcpAppBlock(
        "server",
        "activity",
        { title: "activity", resourceUri: "ui://example/chart" },
        {},
        { text: "x".repeat(1_048_577) },
      ),
    ).toBeUndefined();
  });
});
