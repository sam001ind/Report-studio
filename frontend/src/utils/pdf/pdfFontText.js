// The built-in PDF fonts only have these letters; the library writes "?" for any other
export const isPdfFontText = (text) => /^[\u0020-\u007E\u00A0-\u00FF\u20AC\u2018\u2019\u201A\u201C\u201D\u201E\u2013\u2014\u2022\u2026\u2122]*$/.test(text);
