import type { LlmSettings } from '../types'

function extractContent(payload: unknown): string {
  if (!payload || typeof payload !== 'object') throw new Error('LLM response was empty.')
  const record = payload as Record<string, unknown>
  if (Array.isArray(record.choices)) {
    const first = record.choices[0] as Record<string, unknown> | undefined
    const message = first?.message as Record<string, unknown> | undefined
    if (typeof message?.content === 'string') return message.content
  }
  if (Array.isArray(record.content)) {
    const texts = record.content
      .map((block) => (block && typeof block === 'object' ? (block as Record<string, unknown>).text : ''))
      .filter((text): text is string => typeof text === 'string')
    if (texts.length) return texts.join('\n')
  }
  throw new Error('Could not read text from the LLM response.')
}

export async function generateRecipeWithLlm(settings: LlmSettings, prompt: string): Promise<string> {
  if (!settings.apiKey.trim() && !settings.baseUrl.includes('localhost') && !settings.baseUrl.includes('127.0.0.1')) {
    throw new Error('Add an API key, or point the base URL at a local Ollama server.')
  }

  if (settings.provider === 'anthropic') {
    const response = await fetch(`${settings.baseUrl.replace(/\/$/, '')}/v1/messages`, {
      method: 'POST',
      headers: {
        'content-type': 'application/json',
        'x-api-key': settings.apiKey,
        'anthropic-version': '2023-06-01',
        'anthropic-dangerous-direct-browser-access': 'true',
      },
      body: JSON.stringify({
        model: settings.model || 'claude-sonnet-4-5',
        max_tokens: 4000,
        messages: [{ role: 'user', content: prompt }],
      }),
    })
    if (!response.ok) {
      throw new Error(`Anthropic request failed (${response.status}). Browser calls can be blocked by CORS; use copy-paste mode if needed.`)
    }
    return extractContent(await response.json())
  }

  const response = await fetch(`${settings.baseUrl.replace(/\/$/, '')}/chat/completions`, {
    method: 'POST',
    headers: {
      'content-type': 'application/json',
      ...(settings.apiKey ? { authorization: `Bearer ${settings.apiKey}` } : {}),
    },
    body: JSON.stringify({
      model: settings.model || 'gpt-4.1-mini',
      temperature: 0,
      messages: [
        {
          role: 'system',
          content: 'Return only JSON for the comparison recipe. Never ask for document contents.',
        },
        { role: 'user', content: prompt },
      ],
    }),
  })
  if (!response.ok) {
    throw new Error(`LLM request failed (${response.status}). If this is a browser CORS error, use copy-paste mode or local Ollama.`)
  }
  return extractContent(await response.json())
}

const STORAGE_KEY = 'counsel-redline-llm'

export function loadLlmSettings(): LlmSettings {
  const empty: LlmSettings = {
    provider: 'openai-compatible',
    baseUrl: 'https://api.openai.com/v1',
    apiKey: '',
    model: 'gpt-4.1-mini',
    persist: 'session',
  }
  try {
    const raw = sessionStorage.getItem(STORAGE_KEY) ?? localStorage.getItem(STORAGE_KEY)
    if (!raw) return empty
    return { ...empty, ...(JSON.parse(raw) as Partial<LlmSettings>) }
  } catch {
    return empty
  }
}

export function saveLlmSettings(settings: LlmSettings): void {
  const raw = JSON.stringify(settings)
  sessionStorage.removeItem(STORAGE_KEY)
  localStorage.removeItem(STORAGE_KEY)
  if (settings.persist === 'local') localStorage.setItem(STORAGE_KEY, raw)
  else sessionStorage.setItem(STORAGE_KEY, raw)
}
