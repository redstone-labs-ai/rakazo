import type { Tool } from "@modelcontextprotocol/sdk/types.js";
import type { McpAppBlock } from "@rakazo/contracts";
import { McpAppBlockSchema } from "@rakazo/contracts";

/** Interactive apps can repeat only the read tool that produced their card. */
export function mcpAppResourceUri(tool: Tool | undefined): string | undefined {
  if (tool?.annotations?.readOnlyHint !== true || tool.annotations.destructiveHint === true) return;
  const ui = tool._meta?.ui;
  if (
    ui &&
    typeof ui === "object" &&
    "visibility" in ui &&
    (!Array.isArray(ui.visibility) || !ui.visibility.includes("app"))
  )
    return;
  const uri =
    ui && typeof ui === "object" && "resourceUri" in ui
      ? ui.resourceUri
      : tool._meta?.["ui/resourceUri"];
  if (typeof uri === "string" && uri.startsWith("ui://") && uri.length <= 2048) return uri;
}

export function mcpAppBlock(
  serverId: string,
  toolName: string,
  binding: Pick<McpAppBlock, "resourceUri" | "title"> | undefined,
  args: Record<string, unknown>,
  result: unknown,
): McpAppBlock | undefined {
  if (!binding || !result || typeof result !== "object" || ("isError" in result && result.isError))
    return;
  const block = McpAppBlockSchema.safeParse({
    kind: "mcp_app",
    serverId,
    toolName,
    ...binding,
    arguments: args,
    result,
  });
  return block.success ? block.data : undefined;
}
