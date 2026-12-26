import { E_SPREADSHEET_MALFORMED } from '../errors.ts'

const MAX_DEPTH = 64
const MAX_TAG_LENGTH = 1024 * 1024
/** Longest accepted `&…;` reference, enough for `&#x10FFFF;` with leading zeros. */
const MAX_REFERENCE_LENGTH = 16

// Characters XML 1.0 does not allow in a document, in any form.
// eslint-disable-next-line no-control-regex
const FORBIDDEN_CHARACTER = /[\0-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]/
const ATTRIBUTE = /\s+([^\s=/>"'<]+)\s*=\s*(?:"([^"<]*)"|'([^'<]*)')/y
const TAG_NAME = /[^\s/>"'<=]+/y

const NAMED_REFERENCES = new Map([
  ['lt', '<'],
  ['gt', '>'],
  ['amp', '&'],
  ['quot', '"'],
  ['apos', "'"],
])

/** Receives document events. Names have their namespace prefix removed. */
export interface XmlHandler {
  open?(name: string, attributes: ReadonlyMap<string, string>, parent: string): void
  /** Text may arrive in several pieces. */
  text?(value: string): void
  close?(name: string, parent: string): void
}

function malformed(detail: string, cause?: unknown): Error {
  return new E_SPREADSHEET_MALFORMED(`The .xlsx workbook contains invalid XML: ${detail}.`, {
    cause,
  })
}

function decodeReference(body: string): string {
  const named = NAMED_REFERENCES.get(body)
  if (named !== undefined) return named
  const numeric = /^#(?:x([0-9a-f]+)|(\d+))$/i.exec(body)
  // Only the predefined entities exist, because document type declarations are refused.
  if (!numeric) throw malformed('unknown entity')
  const code = numeric[1] ? Number.parseInt(numeric[1], 16) : Number(numeric[2])
  if (code > 0x10ffff || (code >= 0xd800 && code <= 0xdfff)) {
    throw malformed('invalid character reference')
  }
  const character = String.fromCodePoint(code)
  if (FORBIDDEN_CHARACTER.test(character)) throw malformed('invalid character reference')
  return character
}

function decodeText(raw: string): string {
  if (!raw.includes('&')) return raw
  return raw.replace(/&([^;&]*)(;?)/g, (_, body: string, end: string) => {
    if (!end) throw malformed('unescaped "&"')
    return decodeReference(body)
  })
}

function localName(name: string): string {
  return name.slice(name.indexOf(':') + 1)
}

function parseAttributes(source: string, from: number): Map<string, string> {
  const attributes = new Map<string, string>()
  let at = from
  while (at < source.length) {
    ATTRIBUTE.lastIndex = at
    const match = ATTRIBUTE.exec(source)
    if (!match) {
      if (source.slice(at).trim().length > 0) throw malformed('unreadable attribute')
      break
    }
    if (attributes.has(match[1])) throw malformed('repeated attribute')
    attributes.set(match[1], decodeText(match[2] ?? match[3]))
    at = ATTRIBUTE.lastIndex
  }
  return attributes
}

/**
 * Incremental XML reader for the parts of a workbook. It refuses every `<!DOCTYPE` and `<!ENTITY`
 * declaration, so nothing in the document can define an entity or point outside it.
 */
class XmlParser {
  readonly #handler: XmlHandler
  readonly #open: string[] = []
  #buffer = ''
  #position = 0
  /** Where to resume looking for the end of a tag that is not complete yet. */
  #scanned = 0
  #quote = ''
  #hasRoot = false
  #heldReturn = false

  constructor(handler: XmlHandler) {
    this.#handler = handler
  }

  #text(raw: string): void {
    if (raw.length === 0) return
    if (this.#open.length === 0) {
      if (raw.trim().length > 0) throw malformed('text outside the root element')
      return
    }
    this.#handler.text?.(decodeText(raw))
  }

  #close(rawName: string): void {
    if (this.#open.pop() !== rawName) throw malformed('mismatched closing tag')
    this.#handler.close?.(localName(rawName), localName(this.#open.at(-1) ?? ''))
  }

  #tag(source: string): void {
    if (source.startsWith('/')) {
      this.#close(source.slice(1).trimEnd())
      return
    }
    const isSelfClosing = source.endsWith('/')
    const body = isSelfClosing ? source.slice(0, -1) : source
    TAG_NAME.lastIndex = 0
    const rawName = TAG_NAME.exec(body)?.[0]
    if (!rawName) throw malformed('unreadable tag')
    if (this.#open.length === 0) {
      if (this.#hasRoot) throw malformed('more than one root element')
      this.#hasRoot = true
    }
    if (this.#open.length >= MAX_DEPTH) throw malformed('elements are nested too deeply')
    const attributes = parseAttributes(body, rawName.length)
    const parent = localName(this.#open.at(-1) ?? '')
    this.#open.push(rawName)
    this.#handler.open?.(localName(rawName), attributes, parent)
    if (isSelfClosing) this.#close(rawName)
  }

  /** Finds the `>` ending the tag at the current position, ignoring any inside quotes. */
  #findTagEnd(): number {
    const buffer = this.#buffer
    let at = Math.max(this.#scanned, this.#position + 1)
    for (; at < buffer.length; at += 1) {
      const character = buffer[at]
      if (this.#quote) {
        if (character === this.#quote) this.#quote = ''
      } else if (character === '>') {
        this.#scanned = 0
        return at
      } else if (character === '"' || character === "'") {
        this.#quote = character
      }
    }
    if (at - this.#position > MAX_TAG_LENGTH) throw malformed('a tag is too long')
    this.#scanned = at
    return -1
  }

  /** Skips a block that ends in `terminator`. Returns false when more input is needed. */
  #skipPast(opening: string, terminator: string, onText?: (raw: string) => void): boolean {
    const start = this.#position + opening.length
    const end = this.#buffer.indexOf(terminator, start)
    if (end === -1) {
      // Drop what has been seen, keeping the opening so the next call lands here again.
      const keepFrom = Math.max(start, this.#buffer.length - (terminator.length - 1))
      onText?.(this.#buffer.slice(start, keepFrom))
      this.#buffer = opening + this.#buffer.slice(keepFrom)
      this.#position = 0
      return false
    }
    onText?.(this.#buffer.slice(start, end))
    this.#position = end + terminator.length
    return true
  }

  /** Handles one markup block at `<`. Returns false when more input is needed. */
  #markup(isLast: boolean): boolean {
    const start = this.#buffer.slice(this.#position, this.#position + 9)
    if (start.startsWith('<!')) {
      if (start.startsWith('<!--')) return this.#skipPast('<!--', '-->')
      if (start === '<![CDATA[') {
        return this.#skipPast('<![CDATA[', ']]>', (raw) => {
          if (this.#open.length === 0) throw malformed('text outside the root element')
          if (raw.length > 0) this.#handler.text?.(raw)
        })
      }
      if (!isLast && ('<!--'.startsWith(start) || '<![CDATA['.startsWith(start))) return false
      throw malformed('document type and entity declarations are not allowed')
    }
    if (start.startsWith('<?')) return this.#skipPast('<?', '?>')
    if (start === '<') return false

    const end = this.#findTagEnd()
    if (end === -1) return false
    this.#tag(this.#buffer.slice(this.#position + 1, end))
    this.#position = end + 1
    return true
  }

  #consume(isLast: boolean): void {
    while (this.#position < this.#buffer.length) {
      if (this.#buffer[this.#position] === '<') {
        if (!this.#markup(isLast)) break
        continue
      }
      let end = this.#buffer.indexOf('<', this.#position)
      if (end === -1) {
        end = this.#buffer.length
        const reference = this.#buffer.lastIndexOf('&')
        if (
          reference >= this.#position &&
          this.#buffer.indexOf(';', reference) === -1 &&
          end - reference < MAX_REFERENCE_LENGTH
        ) {
          // The rest of this reference is in the next chunk.
          this.#text(this.#buffer.slice(this.#position, reference))
          this.#position = reference
          break
        }
      }
      this.#text(this.#buffer.slice(this.#position, end))
      this.#position = end
    }
    this.#buffer = this.#buffer.slice(this.#position)
    this.#scanned = Math.max(0, this.#scanned - this.#position)
    this.#position = 0
  }

  write(chunk: string): void {
    if (FORBIDDEN_CHARACTER.test(chunk)) throw malformed('forbidden control character')
    let text = this.#heldReturn ? `\r${chunk}` : chunk
    // XML reads CR and CRLF as LF, including a pair split between chunks.
    this.#heldReturn = text.endsWith('\r')
    if (this.#heldReturn) text = text.slice(0, -1)
    this.#buffer += text.replace(/\r\n?/g, '\n')
    this.#consume(false)
  }

  end(): void {
    this.#consume(true)
    if (this.#buffer.length > 0 || this.#open.length > 0 || !this.#hasRoot) {
      throw malformed('the document is incomplete')
    }
  }
}

/**
 * Parses `chunks` as UTF-8 XML, yielding `handler` after each chunk so callers can hand on finished
 * work. It also yields before failing: whatever came before the fault is still delivered.
 */
export async function* parseXml<THandler extends XmlHandler>(
  chunks: AsyncIterable<Uint8Array>,
  handler: THandler
): AsyncGenerator<THandler> {
  // The declared encoding is ignored: anything that is not UTF-8 is refused here.
  const decoder = new TextDecoder('utf-8', { fatal: true })
  const parser = new XmlParser(handler)
  const decode = (chunk?: Uint8Array): string => {
    try {
      return chunk ? decoder.decode(chunk, { stream: true }) : decoder.decode()
    } catch (error) {
      throw malformed('it is not valid UTF-8', error)
    }
  }
  for await (const chunk of chunks) {
    try {
      parser.write(decode(chunk))
    } finally {
      yield handler
    }
  }
  parser.write(decode())
  parser.end()
}

/** Parses a whole document for its handler's side effects. */
export async function readXml(
  chunks: AsyncIterable<Uint8Array>,
  handler: XmlHandler
): Promise<void> {
  const progress = parseXml(chunks, handler)
  let step = await progress.next()
  while (!step.done) step = await progress.next()
}
