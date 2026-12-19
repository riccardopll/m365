package watch

import (
	"net/url"
	"regexp"
	"strconv"
	"strings"
	"unicode"
	"unicode/utf8"
)

const previewLength = 500

const jsSpaceClass = `\t\n\v\f\r\p{Zs}\x{2028}\x{2029}\x{FEFF}`

var (
	safelinkPattern   = regexp.MustCompile(`(?i)https?://[a-z0-9.-]+\.safelinks\.protection\.outlook\.com/?\?[^` + jsSpaceClass + `<>"')\]]+`)
	safelinkTarget    = regexp.MustCompile(`(?i)[?&](?:amp;)?url=([^&]+)`)
	linkTargetPattern = regexp.MustCompile(`(?i)<(?:https?:|mailto:)[^<>` + jsSpaceClass + `]*>`)
	commentPattern    = regexp.MustCompile(`<!--(?s:.*?)-->`)
	hiddenPatterns    = []*regexp.Regexp{
		regexp.MustCompile(`(?is)<head\b.*?</head>`),
		regexp.MustCompile(`(?is)<style\b.*?</style>`),
		regexp.MustCompile(`(?is)<script\b.*?</script>`),
	}
	anchorPattern     = regexp.MustCompile(`(?is)<a\b[^>]*\bhref` + `[` + jsSpaceClass + `]*=[` + jsSpaceClass + `]*["']([^"']*)["'][^>]*>(.*?)</a>`)
	breakPattern      = regexp.MustCompile(`(?i)<br[` + jsSpaceClass + `]*/?>`)
	blockEndPattern   = regexp.MustCompile(`(?i)</(p|div|li|tr|h[1-6]|table|ul|ol|blockquote)>`)
	tagPattern        = regexp.MustCompile(`<[^>]+>`)
	entityPattern     = regexp.MustCompile(`(?i)&(#x[0-9a-f]+|#[0-9]+|[a-z]+);`)
	inlineSpace       = regexp.MustCompile(`[\t\v\f\r\p{Zs}\x{2028}\x{2029}\x{FEFF}]+`)
	spaceAroundBreak  = regexp.MustCompile(` ?\n ?`)
	blankLines        = regexp.MustCompile(`\n{3,}`)
	anySpace          = regexp.MustCompile(`[` + jsSpaceClass + `]+`)
	entities          = map[string]string{"amp": "&", "lt": "<", "gt": ">", "quot": `"`, "apos": "'", "nbsp": " "}
	hexEntityPrefix   = regexp.MustCompile(`(?i)^#x`)
	decimalEntityName = regexp.MustCompile(`^#[0-9]+$`)
)

func isJSSpace(r rune) bool {
	switch r {
	case '\t', '\n', '\v', '\f', '\r', '\u2028', '\u2029', '\uFEFF':
		return true
	}
	return unicode.Is(unicode.Zs, r)
}

func trimJS(text string) string { return strings.TrimFunc(text, isJSSpace) }

func UnwrapSafelinks(text string) string {
	return safelinkPattern.ReplaceAllStringFunc(text, func(wrapped string) string {
		match := safelinkTarget.FindStringSubmatch(wrapped)
		if match == nil {
			return wrapped
		}
		decoded, err := url.PathUnescape(match[1])
		if err != nil || !utf8.ValidString(decoded) {
			return wrapped
		}
		return decoded
	})
}

func decodeEntities(text string) string {
	return entityPattern.ReplaceAllStringFunc(text, func(entity string) string {
		name := entity[1 : len(entity)-1]
		if !strings.HasPrefix(name, "#") {
			if decoded, ok := entities[strings.ToLower(name)]; ok {
				return decoded
			}
			return entity
		}
		var code int64
		var err error
		if hexEntityPrefix.MatchString(name) {
			code, err = strconv.ParseInt(name[2:], 16, 32)
		} else if decimalEntityName.MatchString(name) {
			code, err = strconv.ParseInt(name[1:], 10, 32)
		} else {
			return entity
		}
		if err != nil || code <= 0 || code > unicode.MaxRune {
			return entity
		}
		return string(rune(code))
	})
}

func htmlToText(html string) string {
	text := commentPattern.ReplaceAllString(html, "")
	for _, hidden := range hiddenPatterns {
		text = hidden.ReplaceAllString(text, "")
	}
	text = anchorPattern.ReplaceAllString(text, "${2}\x01${1}\x02")
	text = breakPattern.ReplaceAllString(text, "\n")
	text = blockEndPattern.ReplaceAllString(text, "\n")
	text = tagPattern.ReplaceAllString(text, "")
	text = strings.NewReplacer("\x01", "<", "\x02", ">").Replace(text)
	text = decodeEntities(text)
	text = inlineSpace.ReplaceAllString(text, " ")
	text = spaceAroundBreak.ReplaceAllString(text, "\n")
	text = blankLines.ReplaceAllString(text, "\n\n")
	return trimJS(text)
}

func PlainText(content string, contentType any) string {
	kind, _ := contentType.(string)
	if strings.EqualFold(kind, "html") {
		content = htmlToText(content)
	}
	return UnwrapSafelinks(content)
}

func Preview(text string) string {
	readable := trimJS(anySpace.ReplaceAllString(linkTargetPattern.ReplaceAllString(text, ""), " "))
	runes := []rune(readable)
	if len(runes) <= previewLength {
		return readable
	}
	cut := string(runes[:previewLength])
	if lastSpace := strings.LastIndex(cut, " "); lastSpace >= 0 && utf8.RuneCountInString(cut[:lastSpace]) > previewLength-40 {
		cut = cut[:lastSpace]
	}
	return cut + "…"
}
