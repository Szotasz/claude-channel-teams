/**
 * `send_file` outbound implementation.
 *
 * Reads (or accepts) the file bytes, runs the same `assertAllowedConversation`
 * gate the `reply` tool uses, mints a single-use outbox token, builds the
 * Adaptive Card, and sends it through the captured conversation reference.
 *
 * The path-source mode validates against `outbox.isPathAllowed` so a
 * prompt-injected Claude cannot be coaxed into exfiltrating files outside
 * the configured root.
 */

import { readFileSync, statSync } from 'fs'
import { basename, resolve } from 'path'
import { asReference, type CloudAdapter, type ConversationReference } from './sdk.js'

import type { Allowlist } from '../pairing/allowlist.js'
import type { ConversationRefStore } from './conversationRefs.js'
import type { Outbox } from './outbox.js'
import { withSendRetry } from './sendRetry.js'
import { buildDownloadCardActivity } from './files.js'
import { LATEST_PRIVATE_MESSAGE } from './reply.js'
import type { TargetedInbound } from './targetedInbound.js'

/** Max file size — matches the inbound cap. */
const MAX_BYTES = 50 * 1024 * 1024

export class PathNotAllowedError extends Error {
  constructor(path: string) {
    super(`send_file: path ${path} is outside the sendable-files root`)
    this.name = 'PathNotAllowedError'
  }
}

export class FileTooLargeError extends Error {
  constructor(bytes: number) {
    super(`send_file: file is ${bytes} bytes — exceeds 50 MB cap`)
    this.name = 'FileTooLargeError'
  }
}

export class UnknownConversationError extends Error {
  constructor(conversationId: string) {
    super(
      `send_file: unknown conversation_id ${conversationId}. ` +
        `Ask the user to send a fresh Teams message to re-seed.`,
    )
    this.name = 'UnknownConversationError'
  }
}

export class ConversationNotAllowedError extends Error {
  constructor(conversationId: string) {
    super(
      `send_file: conversation_id ${conversationId} is not allowlisted — refusing to send.`,
    )
    this.name = 'ConversationNotAllowedError'
  }
}

export class FilesBaseUrlMissingError extends Error {
  constructor() {
    super(
      'send_file: no public download URL is configured for this install. ' +
        'Set TEAMS_BOT_ENDPOINT_URL (the https tunnel endpoint registered in Azure) ' +
        'or TEAMS_FILES_BASE_URL in the plugin .env, then restart the session.',
    )
    this.name = 'FilesBaseUrlMissingError'
  }
}

export interface FileSenderDeps {
  config: { appId: string }
  adapter: CloudAdapter
  allowlist: Allowlist
  refs: ConversationRefStore
  outbox: Outbox
  /**
   * e.g. `"https://<host>.<tailnet>.ts.net/files"` (see `Config.filesBaseUrl`).
   * The token gets appended. `null` = not configured: every send is refused
   * before a token is minted.
   */
  downloadBaseUrl: string | null
  /** Opt-in SharePoint uploader for shared conversations (see sharepoint.ts). */
  sharePoint?: {
    upload(filename: string, content: Buffer): Promise<{ webUrl: string; name: string }>
  }
  /** Memory of inbound targeted messages; set = refuse a public file right after a private message. */
  targetedInbound?: TargetedInbound
  /** Clock, for tests. */
  now?: () => number
}

export interface SendFileInput {
  conversationId: string
  caption?: string
  /** Either `path` OR (`content` + `filename`) is required. */
  path?: string
  content?: Buffer
  filename?: string
  mime?: string
  /** Post publicly even though the latest message in the conversation was a private (targeted) one. */
  public?: boolean
}

export interface SendFileResult {
  token?: string
  webUrl?: string
  filename: string
  sizeBytes: number
  /** The SharePoint upload was tried and failed, so a download link went out instead. */
  sharePointFallback?: true
}

/** The send_file tool's answer to Claude. A SharePoint upload that failed and fell back to a download link says so,
 *  so the agent does not report a SharePoint file that is not there. */
export function sendFileResultText(conversationId: string, result: SendFileResult): string {
  if (result.webUrl) {
    return `sent file to SharePoint (conv=${conversationId}, filename=${result.filename}, size=${result.sizeBytes})`
  }
  const sent = `conv=${conversationId}, filename=${result.filename}, size=${result.sizeBytes}, token=${(result.token ?? '').slice(0, 8)}…`
  return result.sharePointFallback
    ? `sent file as a download link because the SharePoint upload failed (${sent})`
    : `sent file (${sent})`
}

function guessMime(filename: string): string {
  const ext = filename.toLowerCase().split('.').pop() ?? ''
  switch (ext) {
    case 'pdf': return 'application/pdf'
    case 'png': return 'image/png'
    case 'jpg':
    case 'jpeg': return 'image/jpeg'
    case 'gif': return 'image/gif'
    case 'txt': return 'text/plain'
    case 'md': return 'text/markdown'
    case 'json': return 'application/json'
    case 'csv': return 'text/csv'
    case 'zip': return 'application/zip'
    case 'docx': return 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    case 'xlsx': return 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    default: return 'application/octet-stream'
  }
}

export function isSharedConversationRef(ref: Partial<ConversationReference>): boolean {
  const conv = ref.conversation as any
  if (!conv) return false
  return (
    conv.conversationType === 'channel' ||
    conv.conversationType === 'groupChat' ||
    conv.isGroup === true ||
    (typeof conv.id === 'string' && conv.id.includes('@thread.'))
  )
}

export function createFileSender(deps: FileSenderDeps) {
  function assertAllowedConversation(conversationId: string): {
    ref: Partial<ConversationReference>
  } {
    const stored = deps.refs.get(conversationId)
    if (!stored) throw new UnknownConversationError(conversationId)
    if (!deps.allowlist.isAllowed(stored.aadObjectId)) {
      throw new ConversationNotAllowedError(conversationId)
    }
    return { ref: stored.ref }
  }

  async function sendFile(input: SendFileInput): Promise<SendFileResult> {
    if (
      input.public !== true &&
      deps.targetedInbound?.latestIsTargeted(input.conversationId, (deps.now ?? Date.now)())
    ) {
      throw new Error(LATEST_PRIVATE_MESSAGE)
    }
    if (!input.path && !input.content) {
      throw new Error('send_file: either `path` or `content` is required')
    }
    if (input.content && !input.filename) {
      throw new Error('send_file: `filename` is required when `content` is used')
    }

    let content: Buffer
    let filename: string
    let mime: string

    if (input.path) {
      const abs = resolve(input.path)
      if (!deps.outbox.isPathAllowed(abs)) {
        throw new PathNotAllowedError(abs)
      }
      const stat = statSync(abs)
      if (stat.size > MAX_BYTES) {
        throw new FileTooLargeError(stat.size)
      }
      content = readFileSync(abs)
      filename = input.filename ?? basename(abs)
      mime = input.mime ?? guessMime(filename)
    } else {
      content = input.content!
      filename = input.filename!
      mime = input.mime ?? guessMime(filename)
      if (content.length > MAX_BYTES) {
        throw new FileTooLargeError(content.length)
      }
    }

    // Gate the outbound BEFORE we touch the outbox — a refused conversation
    // shouldn't leave a token sitting on disk.
    const { ref } = assertAllowedConversation(input.conversationId)

    let sharePointFailed = false
    if (deps.sharePoint && isSharedConversationRef(ref)) {
      // Only the upload falls back: a failure to post the card after a successful upload is a send error, not a reason
      // to post a second card.
      let uploaded: { webUrl: string; name: string } | undefined
      try {
        uploaded = await deps.sharePoint.upload(filename, content)
      } catch (err) {
        sharePointFailed = true
        process.stderr.write(
          `teams channel: SharePoint upload failed (${err instanceof Error ? err.message : String(err)}); sending a download link instead\n`,
        )
      }
      if (uploaded) {
        const spActivity = buildDownloadCardActivity({
          filename: uploaded.name,
          sizeBytes: content.length,
          mime,
          downloadUrl: uploaded.webUrl,
          caption: input.caption,
        })
        await deps.adapter.continueConversation(
          deps.config.appId,
          asReference(ref),
          async turnContext => {
            await withSendRetry('send_file', () => turnContext.sendActivity(spActivity as any))
          },
        )
        process.stderr.write(
          `teams channel: send_file uploaded to SharePoint conv=${input.conversationId} ` +
            `filename=${uploaded.name} size=${content.length}\n`,
        )
        return {
          webUrl: uploaded.webUrl,
          filename: uploaded.name,
          sizeBytes: content.length,
        }
      }
    }

    if (!deps.downloadBaseUrl) throw new FilesBaseUrlMissingError()
    const minted = await deps.outbox.mint({ content, filename, mime })

    const downloadUrl = `${deps.downloadBaseUrl.replace(/\/+$/, '')}/${minted.token}`
    const activity = buildDownloadCardActivity({
      filename: minted.filename,
      sizeBytes: minted.sizeBytes,
      mime: minted.mime,
      downloadUrl,
      caption: input.caption,
    })

    await deps.adapter.continueConversation(
      deps.config.appId,
      asReference(ref),
      async turnContext => {
        await withSendRetry('send_file', () => turnContext.sendActivity(activity as any))
      },
    )

    process.stderr.write(
      `teams channel: send_file sent conv=${input.conversationId} token=${minted.token.slice(0, 8)}… ` +
        `filename=${filename} size=${minted.sizeBytes}\n`,
    )

    return {
      token: minted.token,
      filename: minted.filename,
      sizeBytes: minted.sizeBytes,
      ...(sharePointFailed ? { sharePointFallback: true as const } : {}),
    }
  }

  return sendFile
}
