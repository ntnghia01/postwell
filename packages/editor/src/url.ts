/** True for web, email and phone links, and for links within the site. */
export function isSafeUrl(url: unknown): url is string {
  if (typeof url !== 'string') return false;
  // Browsers ignore control characters and spaces here, so `java\nscript:` is a script.
  // biome-ignore lint/suspicious/noControlCharactersInRegex: these are the characters to remove
  const clean = url.replace(/[\u0000-\u0020\u007f-\u00a0]/g, '');
  if (!clean) return false;
  const scheme = /^([a-z][a-z\d+.-]*):/i.exec(clean)?.[1];
  return !scheme || /^(https?|mailto|tel)$/i.test(scheme);
}
