import type { CommentRichRun } from '../types'
import { writeDocx, type DocxPackage } from './zip'

export interface BuiltComment {
  id: number
  paraId: string
  durableId: string
  parentParaId?: string
  author: string
  initials: string
  date: string
  resolved?: boolean
  text: string
  richText?: CommentRichRun[]
  anchorText: string
}

export interface BuiltParagraph {
  text: string
  heading?: boolean
  bold?: boolean
  revisions?: Array<
    | { kind: 'ins' | 'del'; text: string; author: string; date: string }
    | { kind: 'text'; text: string; bold?: boolean }
  >
  comments?: number[]
}

export interface BuildDocxOptions {
  title: string
  creator: string
  paragraphs: BuiltParagraph[]
  comments?: BuiltComment[]
}

function escapeXml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
}

function runXml(text: string, bold = false): string {
  return `<w:r>${bold ? '<w:rPr><w:b/></w:rPr>' : ''}<w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r>`
}

function paragraphXml(paragraph: BuiltParagraph): string {
  const commentIds = paragraph.comments ?? []
  const starts = commentIds.map((id) => `<w:commentRangeStart w:id="${id}"/>`).join('')
  const ends = commentIds
    .map((id) => `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`)
    .join('')
  const pPr = paragraph.heading ? '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>' : ''
  let content = ''
  if (paragraph.revisions?.length) {
    content = paragraph.revisions
      .map((rev) => {
        if (rev.kind === 'text') return runXml(rev.text, rev.bold)
        const inner =
          rev.kind === 'del'
            ? `<w:r><w:delText xml:space="preserve">${escapeXml(rev.text)}</w:delText></w:r>`
            : runXml(rev.text)
        return `<w:${rev.kind} w:id="${Math.abs(hash(rev.text + rev.author)) % 100000}" w:author="${escapeXml(rev.author)}" w:date="${escapeXml(rev.date)}">${inner}</w:${rev.kind}>`
      })
      .join('')
  } else {
    content = runXml(paragraph.text, paragraph.bold)
  }
  return `<w:p>${pPr}${starts}${content}${ends}</w:p>`
}

function hash(value: string): number {
  let h = 0
  for (let i = 0; i < value.length; i += 1) h = (h * 31 + value.charCodeAt(i)) | 0
  return h
}

function commentBody(comment: BuiltComment): string {
  const runs = comment.richText?.length
    ? comment.richText
        .map((run) => {
          const rPr = [
            run.bold ? '<w:b/>' : '',
            run.italic ? '<w:i/>' : '',
            run.underline ? '<w:u w:val="single"/>' : '',
          ].join('')
          return `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${escapeXml(run.text)}</w:t></w:r>`
        })
        .join('')
    : runXml(comment.text)
  return `<w:comment w:id="${comment.id}" w:author="${escapeXml(comment.author)}" w:date="${escapeXml(comment.date)}" w:initials="${escapeXml(comment.initials)}"><w:p w14:paraId="${comment.paraId}">${runs}</w:p></w:comment>`
}

export async function buildDocx(options: BuildDocxOptions): Promise<Uint8Array> {
  const comments = options.comments ?? []
  const hasComments = comments.length > 0
  const files = new Map<string, Uint8Array>()
  const enc = new TextEncoder()
  const put = (path: string, text: string) => files.set(path, enc.encode(text))

  put(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  ${hasComments ? '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>' : ''}
  ${hasComments ? '<Override PartName="/word/commentsExtended.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"/>' : ''}
  ${hasComments ? '<Override PartName="/word/commentsIds.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsIds+xml"/>' : ''}
  ${hasComments ? '<Override PartName="/word/commentsExtensible.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtensible+xml"/>' : ''}
</Types>`,
  )
  put(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>`,
  )
  put(
    'docProps/core.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:title>${escapeXml(options.title)}</dc:title>
  <dc:creator>${escapeXml(options.creator)}</dc:creator>
</cp:coreProperties>`,
  )
  put(
    'word/styles.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:sz w:val="22"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="CommentText"><w:name w:val="Comment Text"/></w:style>
</w:styles>`,
  )

  const rels = [
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
  ]
  if (hasComments) {
    rels.push(
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>',
      '<Relationship Id="rId3" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/>',
      '<Relationship Id="rId4" Type="http://schemas.microsoft.com/office/2016/09/relationships/commentsIds" Target="commentsIds.xml"/>',
      '<Relationship Id="rId5" Type="http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible" Target="commentsExtensible.xml"/>',
    )
  }
  put(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`,
  )

  put(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    ${options.paragraphs.map((paragraph) => paragraphXml(paragraph)).join('\n')}
    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr>
  </w:body>
</w:document>`,
  )

  if (hasComments) {
    put(
      'word/comments.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
${comments.map(commentBody).join('\n')}
</w:comments>`,
    )
    put(
      'word/commentsExtended.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">
${comments
  .map((comment) => {
    const parent = comment.parentParaId ? ` w15:paraIdParent="${comment.parentParaId}"` : ''
    return `<w15:commentEx w15:paraId="${comment.paraId}"${parent} w15:done="${comment.resolved ? '1' : '0'}"/>`
  })
  .join('\n')}
</w15:commentsEx>`,
    )
    put(
      'word/commentsIds.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w16cid:commentsIds xmlns:w16cid="http://schemas.microsoft.com/office/word/2016/wordml/cid">
${comments
  .map(
    (comment) =>
      `<w16cid:commentId w16cid:paraId="${comment.paraId}" w16cid:durableId="${comment.durableId}"/>`,
  )
  .join('\n')}
</w16cid:commentsIds>`,
    )
    put(
      'word/commentsExtensible.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w16cex:commentsExtensible xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex">
${comments
  .map(
    (comment) =>
      `<w16cex:commentExtensible w16cex:durableId="${comment.durableId}" w16cex:dateUtc="${comment.date}"/>`,
  )
  .join('\n')}
</w16cex:commentsExtensible>`,
    )
  }

  const pkg: DocxPackage = { files }
  return writeDocx(pkg)
}
