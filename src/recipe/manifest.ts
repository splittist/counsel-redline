import type { SetManifest, UploadedDoc } from '../types'

export function buildManifest(files: UploadedDoc[], includeMetadata: boolean): SetManifest {
  return {
    kind: 'counsel-redline-set-manifest',
    version: 1,
    generatedAt: new Date().toISOString(),
    fileCount: files.length,
    files: files.map((file) => ({
      id: file.id,
      filename: file.name,
      relativePath: file.relativePath,
      size: file.size,
      lastModified: new Date(file.lastModified).toISOString(),
      ...(includeMetadata
        ? {
            title: file.title,
            author: file.author,
            firstHeading: file.firstHeading,
          }
        : {}),
    })),
  }
}

export const RECIPE_SCHEMA = {
  $schema: 'https://json-schema.org/draft/2020-12/schema',
  title: 'CounselRedlineRecipe',
  type: 'object',
  additionalProperties: false,
  required: ['version', 'comparisons'],
  properties: {
    version: { const: 1 },
    comparisons: {
      type: 'array',
      minItems: 1,
      items: {
        type: 'object',
        additionalProperties: false,
        required: [
          'baseFileId',
          'revisedFileId',
          'outputFilename',
          'preCleanBase',
          'preCleanRevised',
          'author',
        ],
        properties: {
          baseFileId: { type: 'string' },
          revisedFileId: { type: 'string' },
          outputFilename: { type: 'string' },
          preCleanBase: { enum: ['none', 'accept', 'reject'] },
          preCleanRevised: { enum: ['none', 'accept', 'reject'] },
          author: { type: 'string' },
          group: { type: 'string' },
          notes: { type: 'string' },
        },
      },
    },
  },
} as const

export function buildRecipePrompt(manifest: SetManifest, instructions: string): string {
  return [
    'You are helping a lawyer prepare a deterministic DOCX comparison recipe.',
    'Return ONLY valid JSON matching the schema. Do not include contract text. Use only the file IDs in the manifest.',
    '',
    'Recipe JSON Schema:',
    JSON.stringify(RECIPE_SCHEMA, null, 2),
    '',
    'Sanitized set manifest (filenames and optional metadata only; no document body):',
    JSON.stringify(manifest, null, 2),
    '',
    'User instructions:',
    instructions.trim() || 'Pair related contract versions and produce useful redlines.',
    '',
    'Rules:',
    '- Every baseFileId and revisedFileId must be an id from the manifest.',
    '- baseFileId and revisedFileId must be different.',
    '- outputFilename values must be unique and end with .docx. Subfolders are allowed.',
    '- preCleanBase and preCleanRevised must be none, accept, or reject.',
    '- Prefer accept on dirty markup drafts when the instructions ask to compare clean text.',
  ].join('\n')
}
