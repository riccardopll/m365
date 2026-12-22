package watch

import (
	"net/url"
	"strings"
	"testing"
)

func safelink(target, separator string) string {
	return "https://eur01.safelinks.protection.outlook.com/?url=" + url.QueryEscape(target) + separator +
		"data=05%7C02%7Cstudent%40university.example%7C0123456789abcdef%7C0%7C0%7CUnknown%7C0%7C%7C%7C" +
		separator + "sdata=AAAA%2BAAAA%3D" + separator + "reserved=0"
}

const (
	course = "https://learn.university.example/course/view.php?id=4464"
	forum  = "https://learn.university.example/mod/forum/index.php?id=4464"
	post   = "https://learn.university.example/mod/forum/discuss.php?d=29106&parent=44918#p44918"
)

func TestUnwrapSafelinks(t *testing.T) {
	if got := UnwrapSafelinks("Forum<" + safelink(forum, "&") + "> and post<" + safelink(post, "&") + ">."); got != "Forum<"+forum+"> and post<"+post+">." {
		t.Fatalf("got %s", got)
	}
	if got := UnwrapSafelinks(`<a href="` + safelink(course, "&amp;") + `">Course</a>`); got != `<a href="`+course+`">Course</a>` {
		t.Fatalf("got %s", got)
	}
	upper := strings.Replace(strings.Replace(safelink(course, "&"), "eur01", "NAM12", 1), "https:", "http:", 1)
	if got := UnwrapSafelinks(upper); got != course {
		t.Fatalf("got %s", got)
	}
	for _, untouched := range []string{
		course,
		"https://safelinks.protection.outlook.com.evil.example/?url=https%3A%2F%2Fa.example",
		"https://eur01.safelinks.protection.outlook.com/?data=05&reserved=0",
		"https://eur01.safelinks.protection.outlook.com/?url=%E0%A4%A&data=05",
	} {
		if got := UnwrapSafelinks("see <" + untouched + ">"); got != "see <"+untouched+">" {
			t.Fatalf("got %s", got)
		}
	}
}

func TestPlainText(t *testing.T) {
	html := "<html><head>\r\n<meta http-equiv=\"Content-Type\" content=\"text/html; charset=utf-8\">" +
		"<style>.navbar { color: red; }</style></head><body><!-- hidden -->" +
		`<div class="navbar"><a target="_blank" href="` + safelink(course, "&amp;") + `">COURSE-2026</a> » ` +
		`<a href='` + safelink(forum, "&amp;") + `'>Forum</a></div>` +
		"<p>Dear students,</p><p>Tom &amp; Ada&nbsp;wrote:<br>registration is <b>mandatory</b> &#8211; 1 &lt; 2 &#x41;&bogus;.</p>" +
		"<script>track()</script><ul><li>First</li><li>Second</li></ul></body></html>"
	want := "COURSE-2026<" + course + "> » Forum<" + forum + ">\n" +
		"Dear students,\nTom & Ada wrote:\nregistration is mandatory – 1 < 2 A&bogus;.\nFirst\nSecond"
	if got := PlainText(html, "HTML"); got != want {
		t.Fatalf("got:\n%q\nwant:\n%q", got, want)
	}
	text := "Course<" + safelink(course, "&") + ">\r\nBody"
	if got := PlainText(text, "text"); got != "Course<"+course+">\r\nBody" {
		t.Fatalf("got %q", got)
	}
}

func TestPreview(t *testing.T) {
	if got := Preview("Course<" + course + "> and\r\n\r\nmail<mailto:a@example.com>  here "); got != "Course and mail here" {
		t.Fatalf("got %q", got)
	}
	long := strings.Repeat("word ", 150)
	got := Preview(long)
	if !strings.HasSuffix(got, "…") || len([]rune(got)) > 501 || strings.HasSuffix(strings.TrimSuffix(got, "…"), " ") {
		t.Fatalf("got %q", got)
	}
	unbroken := strings.Repeat("é", 600)
	if got := Preview(unbroken); got != strings.Repeat("é", 500)+"…" {
		t.Fatalf("got %d runes", len([]rune(got)))
	}
}
