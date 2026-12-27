import { describe, expect, it } from "vitest";
import { choose, questions, tally, voteId, type Question } from "../panel/src/poll";
import {
  applyOps,
  type AppElement,
} from "office-ext-sdk";

const q: Question & { id: string } = {
  id: "q-1",
  type: "question",
  text: "Which first?",
  options: [
    { id: "a", text: "A" },
    { id: "b", text: "B" },
  ],
};

describe("the poll's model", () => {
  it("keeps one vote a voter, changed in place, and taken back by choosing it again", () => {
    const els: Record<string, AppElement> = { "q-1": q };
    applyOps(els, [choose(els, "ana", q, "b")]);
    applyOps(els, [choose(els, "bob", q, "b")]);
    expect(tally(els, "q-1")).toEqual({ counts: { b: 2 }, voters: 2 });
    applyOps(els, [choose(els, "ana", q, "a")]);
    expect(tally(els, "q-1")).toEqual({ counts: { a: 1, b: 1 }, voters: 2 });
    applyOps(els, [choose(els, "ana", q, "a")]);
    expect(tally(els, "q-1")).toEqual({ counts: { b: 1 }, voters: 1 });
  });

  it("toggles options in a multiple-choice question", () => {
    const multi = { ...q, multi: true };
    const els: Record<string, AppElement> = { "q-1": multi };
    applyOps(els, [choose(els, "ana", multi, "a")]);
    applyOps(els, [choose(els, "ana", multi, "b")]);
    expect(tally(els, "q-1").counts).toEqual({ a: 1, b: 1 });
  });

  it("names votes in the manifest's alphabet, guests included, and lists questions newest first", () => {
    expect(voteId("guest:1f2e", "q-1")).toBe("vote:guest_1f2e:q-1");
    expect(
      questions({ "q-1": q, "q-2": { ...q }, x: { type: "vote" } }).map(
        (x) => x.id
      )
    ).toEqual(["q-2", "q-1"]);
  });
});
