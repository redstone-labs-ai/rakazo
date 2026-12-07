import * as z from "zod";
import { Id } from "./ids.js";

export const MCP_APP_MIME_TYPE = "text/html;profile=mcp-app";
export const MCP_APP_MAX_BYTES = 1_048_576;

const AppObject = z
  .record(z.string(), z.any())
  .refine(
    (value) => new TextEncoder().encode(JSON.stringify(value)).byteLength <= MCP_APP_MAX_BYTES,
    "MCP app data exceeds the size limit",
  );

export const McpAppBlockSchema = z.object({
  kind: z.literal("mcp_app"),
  serverId: Id,
  toolName: z.string().min(1).max(256),
  resourceUri: z.string().startsWith("ui://").max(2048),
  title: z.string().max(256),
  arguments: AppObject,
  result: AppObject,
});
export type McpAppBlock = z.infer<typeof McpAppBlockSchema>;

export const McpAppTargetSchema = z.object({
  messageId: Id,
  blockIndex: z.number().int().min(0).max(1000),
});

export const McpAppResourceSchema = z.object({
  html: z.string().max(MCP_APP_MAX_BYTES),
});

export const McpAppCallSchema = McpAppTargetSchema.extend({ arguments: AppObject });
export const McpAppResultSchema = AppObject;
