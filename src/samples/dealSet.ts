import { buildDocx } from '../ooxml/builder'

export interface SampleFile {
  name: string
  relativePath: string
  bytes: Uint8Array
}

const MSA_V1 = [
  { text: 'Master Services Agreement', heading: true },
  { text: 'This Master Services Agreement is entered into by Northwind Holdings LLC and Contoso Legal Services LLP.' },
  { text: '1. Services. Provider shall perform the professional services described in each Statement of Work.' },
  { text: '2. Fees. Client shall pay undisputed invoices within thirty (30) days of receipt.' },
  { text: '3. Liability. Each party’s aggregate liability shall not exceed the fees paid in the six (6) months preceding the claim.' },
  { text: '4. Confidentiality. Confidential information shall be protected for three (3) years after termination.' },
  { text: '5. Governing Law. This Agreement is governed by the laws of the State of Delaware.' },
  { text: '6. Notices. Notices must be sent to legal@northwind.example and contracts@contoso.example.' },
]

export async function buildSampleDealSet(): Promise<SampleFile[]> {
  const msaV1 = await buildDocx({
    title: 'Master Services Agreement',
    creator: 'Northwind Holdings LLC',
    paragraphs: MSA_V1,
  })

  const msaV2 = await buildDocx({
    title: 'Master Services Agreement',
    creator: 'Contoso Legal Services LLP',
    paragraphs: [
      { text: 'Master Services Agreement', heading: true },
      { text: 'This Master Services Agreement is entered into by Northwind Holdings LLC and Contoso Legal Services LLP.' },
      { text: '1. Services. Provider shall perform the professional services described in each Statement of Work.' },
      {
        text: '',
        comments: [0],
        revisions: [
          { kind: 'text', text: '2. Fees. Client shall pay undisputed invoices within ' },
          { kind: 'del', text: 'thirty (30)', author: 'Contoso Markup', date: '2026-02-12T15:00:00Z' },
          { kind: 'ins', text: 'forty-five (45)', author: 'Contoso Markup', date: '2026-02-12T15:00:00Z' },
          { kind: 'text', text: ' days of receipt.' },
        ],
      },
      {
        text: '',
        comments: [1, 2],
        revisions: [
          { kind: 'text', text: '3. Liability. Each party’s aggregate liability shall not exceed the fees paid in the ' },
          { kind: 'del', text: 'six (6)', author: 'Contoso Markup', date: '2026-02-12T15:04:00Z' },
          { kind: 'ins', text: 'twelve (12)', author: 'Contoso Markup', date: '2026-02-12T15:04:00Z' },
          { kind: 'text', text: ' months preceding the claim.' },
        ],
      },
      {
        text: '4. Confidentiality. Confidential information shall be protected for three (3) years after termination.',
        comments: [3],
      },
      { text: '5. Governing Law. This Agreement is governed by the laws of the State of Delaware.' },
      { text: '6. Notices. Notices must be sent to legal@northwind.example and contracts@contoso.example.' },
      {
        text: '',
        revisions: [
          { kind: 'ins', text: '7. Publicity. Neither party may use the other party’s name in marketing without prior written consent.', author: 'Contoso Markup', date: '2026-02-12T15:10:00Z' },
        ],
      },
    ],
    comments: [
      {
        id: 0,
        paraId: 'A1B2C3D4',
        durableId: 'D0010001',
        author: 'Priya Shah',
        initials: 'PS',
        date: '2026-02-12T15:01:00Z',
        text: 'Forty-five days is our standard vendor term.',
        richText: [
          { text: 'Forty-five days is our ' },
          { text: 'standard', bold: true },
          { text: ' vendor term.' },
        ],
        anchorText: 'Fees',
      },
      {
        id: 1,
        paraId: 'B2C3D4E5',
        durableId: 'D0010002',
        author: 'Priya Shah',
        initials: 'PS',
        date: '2026-02-12T15:05:00Z',
        text: 'Please confirm the liability cap can move to twelve months.',
        anchorText: 'Liability',
      },
      {
        id: 2,
        paraId: 'C3D4E5F6',
        durableId: 'D0010003',
        parentParaId: 'B2C3D4E5',
        author: 'Elena Voss',
        initials: 'EV',
        date: '2026-02-13T09:20:00Z',
        text: 'We can discuss twelve months if the carve-outs stay intact.',
        richText: [
          { text: 'We can discuss twelve months if the ' },
          { text: 'carve-outs', italic: true },
          { text: ' stay intact.' },
        ],
        anchorText: 'Liability',
      },
      {
        id: 3,
        paraId: 'D4E5F607',
        durableId: 'D0010004',
        author: 'Elena Voss',
        initials: 'EV',
        date: '2026-02-13T09:22:00Z',
        text: 'Keep the confidentiality tail at three years.',
        anchorText: 'Confidentiality',
      },
    ],
  })

  const msaV3 = await buildDocx({
    title: 'Master Services Agreement',
    creator: 'Northwind Holdings LLC',
    paragraphs: [
      { text: 'Master Services Agreement', heading: true },
      { text: 'This Master Services Agreement is entered into by Northwind Holdings LLC and Contoso Legal Services LLP.' },
      { text: '1. Services. Provider shall perform the professional services described in each Statement of Work, including implementation support.' },
      { text: '2. Fees. Client shall pay undisputed invoices within forty-five (45) days of receipt.', comments: [0] },
      {
        text: '3. Liability. Each party’s aggregate liability shall not exceed the fees paid in the twelve (12) months preceding the claim, excluding fraud and willful misconduct.',
        comments: [1, 2, 4],
      },
      {
        text: '4. Confidentiality. Confidential information shall be protected for three (3) years after termination.',
        comments: [3],
      },
      { text: '5. Governing Law. This Agreement is governed by the laws of the State of New York.' },
      { text: '6. Notices. Notices must be sent to legal@northwind.example and contracts@contoso.example.' },
      { text: '7. Publicity. Neither party may use the other party’s name in marketing without prior written consent.' },
    ],
    comments: [
      {
        id: 0,
        paraId: 'A1B2C3D4',
        durableId: 'D0010001',
        author: 'Priya Shah',
        initials: 'PS',
        date: '2026-02-12T15:01:00Z',
        resolved: true,
        text: 'Forty-five days is our standard vendor term.',
        richText: [
          { text: 'Forty-five days is our ' },
          { text: 'standard', bold: true },
          { text: ' vendor term.' },
        ],
        anchorText: 'Fees',
      },
      {
        id: 1,
        paraId: 'B2C3D4E5',
        durableId: 'D0010002',
        author: 'Priya Shah',
        initials: 'PS',
        date: '2026-02-12T15:05:00Z',
        resolved: true,
        text: 'Please confirm the liability cap can move to twelve months.',
        anchorText: 'Liability',
      },
      {
        id: 2,
        paraId: 'C3D4E5F6',
        durableId: 'D0010003',
        parentParaId: 'B2C3D4E5',
        author: 'Elena Voss',
        initials: 'EV',
        date: '2026-02-13T09:20:00Z',
        resolved: true,
        text: 'We can discuss twelve months if the carve-outs stay intact.',
        anchorText: 'Liability',
      },
      {
        id: 3,
        paraId: 'D4E5F607',
        durableId: 'D0010004',
        author: 'Elena Voss',
        initials: 'EV',
        date: '2026-02-13T09:22:00Z',
        text: 'Keep the confidentiality tail at three years.',
        anchorText: 'Confidentiality',
      },
      {
        id: 4,
        paraId: 'E5F60718',
        durableId: 'D0010005',
        parentParaId: 'B2C3D4E5',
        author: 'Marcus Hale',
        initials: 'MH',
        date: '2026-03-02T11:40:00Z',
        resolved: true,
        text: 'Agreed. Carve-out for fraud and willful misconduct is now in the clause.',
        anchorText: 'Liability',
      },
    ],
  })

  const ndaV1 = await buildDocx({
    title: 'Mutual Non-Disclosure Agreement',
    creator: 'Northwind Holdings LLC',
    paragraphs: [
      { text: 'Mutual Non-Disclosure Agreement', heading: true },
      { text: 'The parties wish to explore a potential commercial relationship and may exchange confidential information.' },
      { text: 'Confidential information excludes information that is or becomes public other than by breach.' },
      { text: 'The obligations in this Agreement survive for two (2) years after termination.' },
      { text: 'This Agreement is governed by the laws of the State of Delaware.' },
    ],
  })

  const ndaV2 = await buildDocx({
    title: 'Mutual Non-Disclosure Agreement',
    creator: 'Contoso Legal Services LLP',
    paragraphs: [
      { text: 'Mutual Non-Disclosure Agreement', heading: true },
      { text: 'The parties wish to explore a potential commercial relationship and may exchange confidential information.' },
      { text: 'Confidential information excludes information that is or becomes public other than by breach of this Agreement.' },
      { text: 'The obligations in this Agreement survive for three (3) years after termination.' },
      { text: 'This Agreement is governed by the laws of the State of New York.' },
      { text: 'Each party shall return or destroy confidential information within fifteen (15) days of written request.' },
    ],
    comments: [
      {
        id: 0,
        paraId: 'F6071829',
        durableId: 'D0020001',
        author: 'Priya Shah',
        initials: 'PS',
        date: '2026-03-04T16:00:00Z',
        text: 'Please extend survival to three years to match the MSA.',
        anchorText: 'survive',
      },
    ],
  })

  return [
    { name: 'MSA_v1.docx', relativePath: 'Deal/MSA/MSA_v1.docx', bytes: msaV1 },
    { name: 'MSA_v2_markup.docx', relativePath: 'Deal/MSA/MSA_v2_markup.docx', bytes: msaV2 },
    { name: 'MSA_v3.docx', relativePath: 'Deal/MSA/MSA_v3.docx', bytes: msaV3 },
    { name: 'NDA_v1.docx', relativePath: 'Deal/NDA/NDA_v1.docx', bytes: ndaV1 },
    { name: 'NDA_v2.docx', relativePath: 'Deal/NDA/NDA_v2.docx', bytes: ndaV2 },
  ]
}
