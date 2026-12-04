import { describe, expect, it } from "vitest";

import { mailData } from "../src/events";
import { plainText, preview, unwrapSafelinks } from "../src/mailText";

function safelink(target: string, separator = "&"): string {
  const tracking =
    "data=05%7C02%7Cstudent%40university.example%7C6cf046b9d68746c4ff5a08df525ac816%7Cba9085d722554a2cb1cbdcb1dab5a842" +
    "%7C0%7C0%7C639320222023653725%7CUnknown%7CTWFpbGZsb3d8eyJFbXB0eU1hcGkiOnRydWUsIlYiOiIwLjAuMDAwMCIsIlAiOiJXaW4zMiIs" +
    "IkFOIjoiTWFpbCIsIldUIjoyfQ%3D%3D%7C0%7C%7C%7C";
  return (
    `https://eur01.safelinks.protection.outlook.com/?url=${encodeURIComponent(target)}${separator}${tracking}` +
    `${separator}sdata=9aYeDvLmG76b%2Bq9MmR5IbmAwj6WQsKLsIzEjhf1djkM%3D${separator}reserved=0`
  );
}

const COURSE = "https://learn.university.example/course/view.php?id=4464";
const FORUM = "https://learn.university.example/mod/forum/index.php?id=4464";
const POST = "https://learn.university.example/mod/forum/discuss.php?d=29106&parent=44918#p44918";
const TEACHER = "https://learn.university.example/user/view.php?id=772&course=4464";
const ANNOUNCEMENT =
  "Dear students,\r\n\r\nIn preparation for the upcoming exam on December 11, please keep in mind the following:\r\n\r\n" +
  "  *   Exam registration: registering for the exam through Web Self Service before the official deadline is " +
  "mandatory for all students.\r\n\r\n" +
  "  *   Oral exam booking: non-attending students must also write to teacher@university.example" +
  "<mailto:teacher@university.example> by Wednesday, December 9.\r\n\r\n" +
  "Oral exams will take place in person on December 11, normally in the same classroom as the written exam.\r\n\r\n" +
  "Best regards,\r\nAda Lovelace";

/** A course forum announcement as Graph returns it when asked for a text body. */
const TEXT_BODY =
  `COURSE-2026<${safelink(COURSE)}> » Forum<${safelink(FORUM)}> » ` +
  `December 11 Exam – Registration and Oral Exam Arrangements<${safelink(POST)}>\r\n` +
  `[Ada Lovelace]<${safelink(TEACHER)}>\r\n` +
  "December 11 Exam – Registration and Oral Exam Arrangements\r\n" +
  `by Ada Lovelace<${safelink(TEACHER)}> - Friday, 4 December 2026, 23:32\r\n\r\n\r\n` +
  `${ANNOUNCEMENT}\r\n\r\nSee this post in context <${safelink(POST)}>\r\n`;

const HTML_BODY =
  '<html><head>\r\n<meta http-equiv="Content-Type" content="text/html; charset=utf-8">' +
  "<style>.navbar { color: red; }</style></head><body>" +
  `<div class="navbar"><a target="_blank" href="${safelink(COURSE, "&amp;")}">COURSE-2026</a> » ` +
  `<a href='${safelink(FORUM, "&amp;")}'>Forum</a></div>` +
  "<p>Dear students,</p><p>Tom &amp; Ada&nbsp;wrote:<br>registration is <b>mandatory</b> &#8211; 1 &lt; 2.</p>" +
  "<script>track()</script><ul><li>Power BI</li><li>KNIME</li></ul></body></html>";

describe("unwrapSafelinks", () => {
  it("replaces each wrapper with the address it wraps", () => {
    expect(unwrapSafelinks(`Forum<${safelink(FORUM)}> and post<${safelink(POST)}>.`)).toBe(
      `Forum<${FORUM}> and post<${POST}>.`,
    );
    expect(unwrapSafelinks(`<a href="${safelink(TEACHER, "&amp;")}">Ada</a>`)).toBe(`<a href="${TEACHER}">Ada</a>`);
    expect(unwrapSafelinks(safelink(COURSE).replace("eur01", "NAM12").replace("https:", "http:"))).toBe(COURSE);
  });

  it("leaves other addresses and wrappers it cannot decode alone", () => {
    const untouched = [
      COURSE,
      "https://safelinks.protection.outlook.com.evil.example/?url=https%3A%2F%2Fa.example",
      "https://eur01.safelinks.protection.outlook.com/?data=05&reserved=0",
      "https://eur01.safelinks.protection.outlook.com/?url=%E0%A4%A&data=05",
    ];
    for (const address of untouched) expect(unwrapSafelinks(`see <${address}>`)).toBe(`see <${address}>`);
  });
});

describe("plainText", () => {
  it("keeps a text body as it is, with its links unwrapped", () => {
    const text = plainText(TEXT_BODY, "text");
    expect(text).not.toContain("safelinks");
    expect(text).toContain(`COURSE-2026<${COURSE}> » Forum<${FORUM}> » `);
    expect(text).toContain(ANNOUNCEMENT);
    expect(text.length).toBeLessThan(TEXT_BODY.length / 2);
  });

  it("reduces an HTML body to readable text", () => {
    expect(plainText(HTML_BODY, "HTML")).toBe(
      `COURSE-2026<${COURSE}> » Forum<${FORUM}>\n` +
        "Dear students,\nTom & Ada wrote:\nregistration is mandatory – 1 < 2.\nPower BI\nKNIME",
    );
  });
});

describe("preview", () => {
  it("starts with what the message says, without link addresses", () => {
    const start = preview(plainText(TEXT_BODY, "text"));
    expect(start).toMatch(
      /^COURSE-2026 » Forum » December 11 Exam – Registration and Oral Exam Arrangements \[Ada Lovelace\] /,
    );
    expect(start).toContain("Dear students, In preparation for the upcoming exam on December 11");
    expect(start).not.toMatch(/https?:|mailto:|[<>\r\n]/);
    expect(start.length).toBeLessThanOrEqual(501);
    expect(start.endsWith("…")).toBe(true);
  });

  it("returns a short body whole", () => {
    expect(preview("See you <https://a.example/x>\r\n tomorrow. ")).toBe("See you tomorrow.");
  });
});

describe("mailData", () => {
  it("puts the preview first and sends a clean body last", () => {
    const data = mailData(
      { id: "message-1", subject: "Exam", webLink: "https://outlook.example/message-1", body: { contentType: "text", content: TEXT_BODY } },
      [],
    );
    const keys = Object.keys(data);
    expect(keys[0]).toBe("preview");
    expect(keys.slice(-2)).toEqual(["body_type", "body"]);
    expect(data.preview).toBe(preview(plainText(TEXT_BODY, "text")));
    expect(data.body).toBe(plainText(TEXT_BODY, "text"));
    expect(data).toMatchObject({ id: "message-1", subject: "Exam", web_link: "https://outlook.example/message-1", body_type: "text" });
    expect(JSON.stringify(data)).not.toContain("safelinks");

    expect(mailData({ body: { contentType: "html", content: HTML_BODY } }, [])).toMatchObject({
      preview: "COURSE-2026 » Forum Dear students, Tom & Ada wrote: registration is mandatory – 1 < 2. Power BI KNIME",
      body_type: "text",
    });
    expect(mailData({ id: "message-2" }, [])).toMatchObject({ preview: null, body_type: null, body: null });
  });
});
