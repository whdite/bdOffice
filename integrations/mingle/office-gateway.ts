import { readFile } from "node:fs/promises";
import { homedir } from "node:os";
import { dirname, join } from "node:path";
import { pathToFileURL } from "node:url";
import type { InboundMessage } from "../channels/channel.ts";
import type { Chat, Connection, Message } from "../store/store.ts";
import type { Mingle } from "./mingle.ts";

type Incoming = {
  agent: string;
  platform: string;
  connection: string;
  account?: string;
  chat: string;
  localChat: string;
  thread?: string;
  messageId: string;
  sender: string;
  replyTo?: string;
  text: string;
  attachments: { ref: string; name: string }[];
  editRevision?: string;
};
interface Route {
  binding: { id: string };
  incoming: Incoming;
}
export interface OfficeGateway {
  route(input: Incoming): Route | undefined;
  capture<T extends { id: string }>(
    route: Route,
    held: boolean,
    insert: () => T | undefined,
    ignored?: boolean,
  ): T | undefined;
  admit(messageId: string): boolean;
  start(): Promise<void>;
  close(): Promise<void>;
}

export function officeIncoming(c: Connection, chat: Chat, parent: Chat | undefined, v: InboundMessage): Incoming {
  return {
    agent: c.agentId,
    platform: c.platform,
    connection: c.id,
    account: c.botId ?? c.id,
    chat: parent?.platformId ?? chat.platformId,
    ...(parent ? { thread: chat.platformId } : {}),
    localChat: chat.id,
    messageId: v.platformId,
    sender: v.sender.id,
    ...(v.replyTo ? { replyTo: v.replyTo } : {}),
    text: v.text,
    attachments: v.attachments.map((a) => ({ ref: a.id, name: a.name })),
    ...(v.editRevision ? { editRevision: v.editRevision } : {}),
  };
}
export async function loadOfficeGateway(mingle: Mingle): Promise<OfficeGateway | undefined> {
  const home =
    process.env.BIGDOG_COORDINATOR_HOME ??
    (process.env.GENOFFICE_USER_DATA
      ? join(process.env.GENOFFICE_USER_DATA, "office-coordinator")
      : join(
          process.platform === "win32"
            ? (process.env.LOCALAPPDATA ?? join(homedir(), "AppData", "Local"))
            : (process.env.XDG_STATE_HOME ?? join(homedir(), ".local", "state")),
          "BigDogOffice",
          "coordinator",
        ));
  let entry = process.env.BIGDOG_GATEWAY_ENTRY;
  if (!entry) {
    try {
      const info = JSON.parse(await readFile(join(home, "installation.json"), "utf8")) as { entry: string };
      entry = join(dirname(info.entry), "gateway.mjs");
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code === "ENOENT") return;
      throw error;
    }
  }
  const { ManagedGateway, gatewayTenant } = await import(pathToFileURL(entry).href);
  const bridge: OfficeGateway = new ManagedGateway(
    {
      db: mingle.store.db,
      contact: (v: Incoming) => {
        const contact = mingle.store.contactByPlatformId(v.connection, v.sender);
        const chat = mingle.store.chat(v.localChat);
        if (!contact || chat?.connectionId !== v.connection) return;
        const person =
          contact.linkedBy === "owner" && contact.personId ? mingle.store.person(contact.personId) : undefined;
        const name = person?.name ?? contact.alias ?? contact.name;
        const note = chat.kind === "dm" && chat.peerId === v.sender ? person?.note : undefined;
        return { ...(name ? { name: name.slice(0, 160) } : {}), ...(note ? { note: note.slice(0, 700) } : {}) };
      },
      history: (chat: string) =>
        mingle.store
          .chatMessages(chat, 24)
          .map((m) => ({ id: m.id, direction: m.direction, text: m.body.slice(0, 1200) })),
      destination: (binding: { address: { connection: string; chat: string; tenant: string } }) => {
        const c = mingle.store.connection(binding.address.connection);
        if (!c || gatewayTenant(c.botId ?? c.id, c.platform) !== binding.address.tenant) return;
        const r = mingle.store.db
          .prepare("SELECT id FROM chats WHERE connection_id=? AND platform_id=?")
          .get(c.id, binding.address.chat);
        return r ? { agent: c.agentId, chat: String(r.id) } : undefined;
      },
      evidence: (partId: string) => {
        const r = mingle.store.db
          .prepare(`SELECT e.state,e.platform_id,e.dropped,e.retryable,a.copies,a.first_ack
            FROM (SELECT count(*) copies,min(platform_id) first_ack FROM office_send_acknowledgements WHERE part_id=?) a
            LEFT JOIN office_send_evidence e ON e.part_id=?`)
          .get(partId, partId);
        if (!r || (!r.state && !r.copies)) return undefined;
        const confirmed = Number(r.copies) > 0 || (r.state === "sent" && !r.dropped);
        const ack = r.state === "sent" && !r.dropped ? (r.platform_id ?? r.first_ack) : r.first_ack;
        return {
          state: confirmed ? "confirmed" : r.state === "uncertain" ? "unknown" : "not_applied",
          ...(ack ? { platformId: String(ack) } : {}),
          ...(confirmed && !Number(r.copies) ? {} : { confirmedCopies: Number(r.copies) }),
          retryable: !!r.retryable,
        };
      },
      catalog: () =>
        mingle.store.db
          .prepare(
            "SELECT n.id AS connection,n.bot_id AS account,n.platform,c.platform_id AS chat,c.kind,c.name,n.owner_id AS owner FROM chats c JOIN connections n ON c.connection_id=n.id WHERE c.parent_id IS NULL ORDER BY n.id,c.name",
          )
          .all()
          .map((row) => ({
            connection: row.connection,
            platform: row.platform,
            chat: row.chat,
            tenant: gatewayTenant(String(row.account ?? row.connection), String(row.platform)),
            name: row.name ?? row.chat,
            owner: row.owner,
            kind: row.kind,
          })),
      download: async (connection: string, ref: string, name: string, target: string) => {
        const live = mingle.liveConnection(connection);
        if (!live) throw Error("channel_offline");
        if (!live.capabilities().fileDownload) throw Error("unsupported_file_download");
        await live.download({ id: ref, name }, target);
      },
      textLimit: (connection: string) => mingle.liveConnection(connection)?.capabilities().maxTextLength ?? 4096,
      send: async (v: {
        agent: string;
        chat: string;
        reply?: string;
        part: { text: string; file?: string; name?: string; notice: boolean };
        deliveryId: string;
      }) => {
        if (mingle.isPaused(v.agent)) throw Object.assign(Error("agent_paused"), { code: "agent_paused" });
        const report = await mingle.outbox.send(v.agent, {
          chatId: v.chat,
          replyTo: v.reply,
          text: v.part.text,
          notice: v.part.notice,
          officeDelivery: v.deliveryId,
          ...(v.part.file ? { files: [v.part.file], fileNames: [v.part.name ?? "attachment"] } : {}),
        });
        return { state: report.state, platformId: report.messages.at(-1)?.platformId, degraded: report.degraded };
      },
    },
    home,
  );
  return bridge;
}
export function officeOwnsChat(mingle: Mingle, chatId: string, reply?: string): boolean {
  const chat = mingle.store.chat(chatId);
  const c = chat && mingle.store.connection(chat.connectionId);
  if (!c || !chat) return false;
  const parent = chat.parentId ? mingle.store.chat(chat.parentId) : undefined;
  const quoted: Message | undefined = reply ? mingle.store.message(reply) : undefined;
  return !!mingle.office?.route({
    agent: c.agentId,
    platform: c.platform,
    connection: c.id,
    account: c.botId ?? c.id,
    chat: parent?.platformId ?? chat.platformId,
    localChat: chatId,
    ...(parent ? { thread: chat.platformId } : {}),
    messageId: "outbound",
    text: "",
    sender: "",
    attachments: [],
    ...(quoted?.platformId ? { replyTo: quoted.platformId } : {}),
  });
}
