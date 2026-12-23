import { ProtocolError, ProtocolErrorCode } from '@modelcontextprotocol/server';
import { confirmationRequired } from '../confirm.js';
import { applyToolPolicy } from '../tool-policy.js';
import { type ToolContext, type ToolResult, testToolsEnabled } from './context.js';
import { getEmailReadToolDefinitions, handleEmailReadTool } from './email-read.js';
import { getEmailWriteToolDefinitions, handleEmailWriteTool } from './email-write.js';
import { getContactToolDefinitions, handleContactTool } from './contacts.js';
import { getCalendarToolDefinitions, handleCalendarTool } from './calendar.js';
import { getSystemToolDefinitions, handleSystemTool } from './system.js';

export function buildToolDefinitions(): any[] {
  const confirmRequired = confirmationRequired();
  const tools = [
    ...getEmailReadToolDefinitions(),
    ...getEmailWriteToolDefinitions(),
    ...getContactToolDefinitions(),
    ...getCalendarToolDefinitions(),
    ...getSystemToolDefinitions(),
  ];
  const visibleTools = testToolsEnabled()
    ? tools
    : tools.filter((tool) => tool.name !== 'test_bulk_operations');
  return visibleTools.map((tool) => applyToolPolicy(tool as any, confirmRequired));
}

const DOMAIN_HANDLERS = [
  handleEmailReadTool,
  handleEmailWriteTool,
  handleContactTool,
  handleCalendarTool,
  handleSystemTool,
];

export async function dispatchToolCall(
  name: string,
  args: Record<string, unknown> | undefined,
  ctx: ToolContext,
): Promise<ToolResult> {
  for (const handler of DOMAIN_HANDLERS) {
    const result = await handler(name, args, ctx);
    if (result !== null) return result;
  }
  throw new ProtocolError(ProtocolErrorCode.MethodNotFound, `Unknown tool: ${name}`);
}
