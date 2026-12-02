import { describe, expect, it } from "vitest";
import { markCellRefs, parseCellRef } from "../app/lib/cell-ref";

describe("parseCellRef", () => {
  it("reads cells, ranges, whole columns and sheet names", () => {
    expect(parseCellRef("B5")).toEqual({ sheet: null, sel: { r0: 4, r1: 4, c0: 1, c1: 1 } });
    expect(parseCellRef("销售!D2:D200")).toEqual({ sheet: "销售", sel: { r0: 1, r1: 199, c0: 3, c1: 3 } });
    expect(parseCellRef("'一季度 明细'!$A$1:B3")?.sheet).toBe("一季度 明细");
    expect(parseCellRef("C:C")?.sel).toEqual({ r0: 0, r1: 1_048_575, c0: 2, c1: 2 });
  });

  it("ignores words and code that aren't references", () => {
    for (const t of ["SUM", "excel_query", "A1:B", "2025", "=SUM(A1:A3)", "销售!", "utf8", "md5", "x64", "v2"]) expect(parseCellRef(t)).toBeNull();
  });
});

describe("markCellRefs", () => {
  it("marks only code spans holding a reference", () => {
    const html = markCellRefs("<p>见 <code>销售!D2:D200</code> 和 <code>excel_query</code></p>");
    expect(html).toContain('<code class="cell-ref" role="button" tabindex="0" title="在表格中查看">销售!D2:D200</code>');
    expect(html).toContain("<code>excel_query</code>");
    expect(markCellRefs("<code>&#39;A B&#39;!C3</code>")).toContain('class="cell-ref"');
    expect(markCellRefs("<pre><code>B5</code></pre>")).toBe("<pre><code>B5</code></pre>");
  });
});
