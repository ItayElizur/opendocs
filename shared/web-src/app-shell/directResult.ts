/** What a typed "!tool(...)" call prints into the chat: the tool's name and its result, as a code block. */
const MAX_CHARS = 6000

export function directResultText(name: string, output: string, isError: boolean | undefined): string {
  const shown = output.length > MAX_CHARS ? output.slice(0, MAX_CHARS) + `\n... (${output.length - MAX_CHARS} more characters)` : output || '(no output)'
  // A fence longer than any run of backticks inside the output, so the output cannot close it early.
  const fence = '`'.repeat(Math.max(3, ...[...shown.matchAll(/`+/g)].map((m) => m[0].length + 1)))
  return `**${name}${isError ? ' failed' : ''}**\n\n${fence}\n${shown}\n${fence}`
}
