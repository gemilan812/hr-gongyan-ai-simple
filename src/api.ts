export class RequestError extends Error {
  replacement?: boolean
  constructor(message: string, replacement?: boolean) {
    super(message)
    this.replacement = replacement
  }
}

export async function request<T>(path: string, init?: RequestInit): Promise<T> {
  const response = await fetch(path, init)
  const data = await response.json()
  if (!response.ok) throw new RequestError(data.error || '请求未完成，请重试。', data.replacement)
  return data
}

export function json(data: object, method = 'POST'): RequestInit {
  return { method, headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(data) }
}

export const date = (value: string) => value ?
  new Intl.DateTimeFormat('zh-CN', { month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit' }).format(new Date(value)) : ''
