export function responseValue(tool, value, detail = 'compact') {
  if (!['compact', 'full'].includes(detail)) throw new Error('responseDetail must be compact or full');
  if (detail === 'full' || tool !== 'word_replace_text' || !value?.details) return value;
  const details = { ...value.details };
  const omitted = [];
  // Only optional position lists are omitted. Counts, verification, warnings
  // and protection information remain visible in both MCP representations.
  for (const key of ['positions', 'selectedOccurrences', 'originalStarts', 'finalStarts']) {
    if (Object.hasOwn(details, key)) { delete details[key]; omitted.push(key); }
  }
  if (omitted.length) details.omittedDetails = omitted;
  return { ...value, details };
}

export function serializeResult(value, detail = 'compact') {
  return JSON.stringify(value, null, detail === 'full' ? 2 : undefined);
}

export function usageSummary(usage) {
  return `Szacunek Word Live: ${usage.input.estimatedTokens} wej. + ${usage.output.estimatedTokens} wyj. = ${usage.estimatedTotalTokens}; sesja ${usage.sessionEstimatedTotalTokens}. Nie jest rozliczeniem OpenAI.`;
}
