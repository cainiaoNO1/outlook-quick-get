#!/usr/bin/env node
/**
 * outlook-get MCP server
 *
 * 把已部署的 outlook-quick-get HTTP 服务（默认 http://16.59.239.128:4000）
 * 暴露成 3 个 MCP 工具：批量上传令牌、批量删除令牌、按邮箱取邮件内容。
 *
 * 环境变量：
 *   OUTLOOK_GET_BASE_URL  服务地址，默认 http://16.59.239.128:4000
 *   OUTLOOK_GET_SDK_DIR   MCP SDK 的 esm 目录（本机默认路径已内置）
 */
import { pathToFileURL } from "node:url";

const SDK_DIR =
  process.env.OUTLOOK_GET_SDK_DIR ||
  "C:/Users/yuanmingjie/.dsh/mcp-servers/node_modules/@modelcontextprotocol/sdk/dist/esm/";
const sdkBase = pathToFileURL(SDK_DIR.endsWith("/") ? SDK_DIR : `${SDK_DIR}/`).href;

const { Server } = await import(`${sdkBase}server/index.js`);
const { StdioServerTransport } = await import(`${sdkBase}server/stdio.js`);
const { ListToolsRequestSchema, CallToolRequestSchema } = await import(`${sdkBase}types.js`);

const BASE_URL = (process.env.OUTLOOK_GET_BASE_URL || "http://16.59.239.128:4000").replace(/\/+$/, "");

function log(...args) {
  process.stderr.write(`[outlook-get] ${args.join(" ")}\n`);
}

async function api(path, payload, timeoutMs = 70000) {
  const res = await fetch(`${BASE_URL}${path}`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
    signal: AbortSignal.timeout(timeoutMs),
  });
  const data = await res.json().catch(() => ({}));
  return data;
}

/** 兼容前端导入格式：1~4 个短横线分隔的四段文本 */
function parseLine(line) {
  const trimmed = String(line || "").trim();
  if (!trimmed) return null;
  for (let dashCount = 4; dashCount >= 1; dashCount--) {
    const sep = "-".repeat(dashCount);
    const parts = trimmed.split(sep);
    if (parts.length === 4 && parts.every(p => p.trim())) {
      const [email, password, clientId, refreshToken] = parts.map(p => p.trim());
      if (!email.includes("@")) return null;
      return { email, password, clientId, refreshToken };
    }
    if (parts.length > 4) {
      let remaining = trimmed;
      const head = [];
      for (let i = 0; i < 3; i++) {
        const idx = remaining.indexOf(sep);
        if (idx === -1) break;
        head.push(remaining.slice(0, idx).trim());
        remaining = remaining.slice(idx + sep.length);
      }
      if (head.length === 3 && remaining.trim()) {
        const [email, password, clientId] = head;
        if (email.includes("@")) {
          return { email, password, clientId, refreshToken: remaining.trim() };
        }
      }
    }
  }
  return null;
}

const TOOLS = [
  {
    name: "upload_tokens",
    description:
      "批量上传邮箱令牌到 outlook-quick-get 服务端账号库。支持 accounts 对象数组，或 lines 字符串数组（每行：邮箱----密码----clientid----刷新令牌，分隔符支持 1~4 个短横线）。上传后即可只用邮箱取件。",
    inputSchema: {
      type: "object",
      properties: {
        accounts: {
          type: "array",
          description: "账号对象数组（推荐）",
          items: {
            type: "object",
            properties: {
              email: { type: "string", description: "邮箱地址" },
              password: { type: "string", description: "邮箱密码（可为空）" },
              clientId: { type: "string", description: "Entra 应用 Client ID" },
              refreshToken: { type: "string", description: "刷新令牌" },
            },
            required: ["email", "clientId", "refreshToken"],
          },
        },
        lines: {
          type: "array",
          description: "每行四段字符串：邮箱----密码----clientid----刷新令牌",
          items: { type: "string" },
        },
      },
    },
  },
  {
    name: "delete_tokens",
    description:
      "按邮箱批量删除 outlook-quick-get 服务端账号库中的邮箱令牌。只删服务端，不影响浏览器本地列表。",
    inputSchema: {
      type: "object",
      properties: {
        emails: {
          type: "array",
          description: "要删除令牌的邮箱地址列表",
          items: { type: "string" },
        },
      },
      required: ["emails"],
    },
  },
  {
    name: "fetch_mail",
    description:
      "通过邮箱获取已上传令牌邮箱的邮件内容。服务端自动用账号库补齐令牌。默认 auto：IMAP 与 Graph 双协议并行，合并去重；也可指定单一协议。",
    inputSchema: {
      type: "object",
      properties: {
        email: { type: "string", description: "已上传令牌的邮箱地址" },
        protocol: {
          type: "string",
          enum: ["auto", "imap", "graph", "mail"],
          description: "取件协议；auto 为双协议并行，mail 为明文 IMAP",
          default: "auto",
        },
        limit: { type: "number", description: "最多返回邮件数，默认 5", default: 5 },
        keyword: { type: "string", description: "主题/正文关键词过滤（可选）" },
        sender: { type: "string", description: "发件人过滤（可选）" },
      },
      required: ["email"],
    },
  },
];

function textResult(value, isError = false) {
  return {
    content: [{ type: "text", text: JSON.stringify(value, null, 2) }],
    ...(isError ? { isError: true } : {}),
  };
}

async function handleUpload(args) {
  const accounts = [];
  const parseErrors = [];
  for (const item of args.accounts || []) {
    if (!item || typeof item !== "object") continue;
    const email = String(item.email || "").trim();
    if (!email.includes("@")) {
      parseErrors.push(`邮箱无效: ${email}`);
      continue;
    }
    accounts.push({
      email,
      password: String(item.password || ""),
      clientId: String(item.clientId || "").trim(),
      refreshToken: String(item.refreshToken || "").trim(),
    });
  }
  for (const line of args.lines || []) {
    const parsed = parseLine(line);
    if (parsed) accounts.push(parsed);
    else parseErrors.push(`格式错误: ${String(line).slice(0, 80)}`);
  }
  if (!accounts.length) {
    return textResult({ success: false, error: "没有可用的账号", parseErrors }, true);
  }
  const data = await api("/api/accounts/save", { accounts }, 30000);
  return textResult({ ...data, parseErrors, submitted: accounts.length });
}

async function handleDelete(args) {
  const emails = (args.emails || [])
    .map(e => String(e || "").trim().toLowerCase())
    .filter(Boolean);
  if (!emails.length) {
    return textResult({ success: false, error: "emails 不能为空" }, true);
  }
  const data = await api("/api/accounts/delete", { emails }, 30000);
  return textResult(data);
}

async function handleFetch(args) {
  const email = String(args.email || "").trim();
  if (!email.includes("@")) {
    return textResult({ success: false, error: "邮箱地址无效" }, true);
  }
  const protocol = args.protocol || "auto";
  const limit = Math.max(1, Math.min(50, Number(args.limit) || 5));
  const common = {
    email,
    keyword: String(args.keyword || ""),
    sender: String(args.sender || ""),
    limit,
  };
  const protocols = protocol === "auto" ? ["imap", "graph"] : [protocol];
  const settled = await Promise.allSettled(
    protocols.map(async p => {
      const path = p === "mail" ? "/api/fetch-mail" : `/api/fetch-${p}`;
      const data = await api(path, common, p === "imap" ? 70000 : 30000);
      return { protocol: p, data };
    })
  );

  const emails = [];
  const errors = [];
  for (const item of settled) {
    if (item.status === "rejected") {
      errors.push({ protocol: protocols[settled.indexOf(item)], error: String(item.reason?.message || item.reason) });
      continue;
    }
    const { protocol: p, data } = item.value;
    if (!data || data.success !== true) {
      errors.push({
        protocol: p,
        error: data?.error || "取件失败",
        reason: data?.reason || "",
        action: data?.action || "",
      });
      continue;
    }
    for (const mail of data.emails || []) {
      emails.push({
        protocol: p,
        subject: mail.subject || "",
        from: mail.from || "",
        fromName: mail.fromName || "",
        date: mail.date || "",
        folder: mail.folder || "",
        codes: mail.codes || [],
        links: mail.links || [],
        bodyPreview: mail.bodyPreview || "",
      });
    }
  }

  const seen = new Set();
  const unique = emails.filter(mail => {
    const key = `${mail.from}|${mail.subject}|${String(mail.bodyPreview).slice(0, 80)}`;
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
  unique.sort((a, b) => new Date(b.date) - new Date(a.date));

  return textResult({
    success: unique.length > 0 || errors.length === 0,
    email,
    protocol,
    count: unique.length,
    emails: unique.slice(0, limit),
    errors,
  });
}

const server = new Server(
  { name: "outlook-get", version: "1.0.0" },
  { capabilities: { tools: {} } }
);

server.setRequestHandler(ListToolsRequestSchema, async () => ({ tools: TOOLS }));

server.setRequestHandler(CallToolRequestSchema, async request => {
  const { name, arguments: args = {} } = request.params;
  log("tool call:", name);
  try {
    if (name === "upload_tokens") return await handleUpload(args);
    if (name === "delete_tokens") return await handleDelete(args);
    if (name === "fetch_mail") return await handleFetch(args);
    return textResult({ success: false, error: `未知工具: ${name}` }, true);
  } catch (err) {
    log("tool error:", name, err?.message || err);
    return textResult({ success: false, error: String(err?.message || err) }, true);
  }
});

const transport = new StdioServerTransport();
await server.connect(transport);
log("ready, base URL:", BASE_URL);
