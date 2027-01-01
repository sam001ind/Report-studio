/**
 * Ranks tools for a search: every word must appear somewhere, and matches in
 * the title come before matches in the keywords or description.
 */
export const rankTools = (tools, query, categoryMeta = {}) => {
  const words = String(query || '').toLowerCase().split(/\s+/).filter(Boolean);
  if (!words.length) return tools;
  return tools
    .map((tool, index) => {
      const title = tool.title.toLowerCase();
      const rest = `${tool.keywords || ''} ${tool.description || ''} ${categoryMeta[tool.category]?.label || ''}`.toLowerCase();
      let score = 0;
      for (const word of words) {
        if (title.startsWith(word)) score += 4;
        else if (title.includes(` ${word}`)) score += 3;
        else if (title.includes(word)) score += 2;
        else if (rest.includes(word)) score += 1;
        else return null;
      }
      return { tool, index, score };
    })
    .filter(Boolean)
    .sort((a, b) => b.score - a.score || a.index - b.index)
    .map((m) => m.tool);
};
