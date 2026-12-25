import { describe, expect, it } from "vitest";
import { computeFoldersWithSheets } from "../driveFilter";

describe("computeFoldersWithSheets", () => {
  it("keeps only folders with direct or nested sheets and excludes unrelated empty/PDF folders", () => {
    const folders = [
      { id: "f_ops", parents: ["root"] },
      { id: "f_spares", parents: ["f_ops"] },
      { id: "f_docs_only", parents: ["root"] },
      { id: "f_empty_sub", parents: ["f_docs_only"] },
      { id: "f_shared_root", parents: [] },
      { id: "f_shared_empty", parents: [] },
    ];

    const sheets = [
      { parents: ["f_spares"] }, // nested 2 levels inside f_ops -> marks f_spares & f_ops
      { parents: ["f_shared_root"] }, // shared folder containing a sheet
    ];

    const valid = computeFoldersWithSheets(folders, sheets);

    expect(valid.has("f_spares")).toBe(true);
    expect(valid.has("f_ops")).toBe(true);
    expect(valid.has("f_shared_root")).toBe(true);

    expect(valid.has("f_docs_only")).toBe(false);
    expect(valid.has("f_empty_sub")).toBe(false);
    expect(valid.has("f_shared_empty")).toBe(false);
  });

  it("handles cyclic folder references safely without infinite loops", () => {
    const folders = [
      { id: "a", parents: ["b"] },
      { id: "b", parents: ["a"] },
    ];
    const sheets = [{ parents: ["a"] }];
    const valid = computeFoldersWithSheets(folders, sheets);
    expect(valid.has("a")).toBe(true);
    expect(valid.has("b")).toBe(true);
  });
});
