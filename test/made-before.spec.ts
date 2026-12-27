// A poll made with an older version opens the same: add a file for a version
// that changes what a poll holds, and never edit an older one.
import { mount } from "@vue/test-utils";
import Ajv from "ajv";
import type { AppElement, OfficeApp } from "office-ext-sdk";
import { describe, expect, it } from "vitest";
import extension from "../extension.json";
import App from "../panel/src/App.vue";
import saved from "./made-with-1.0.0.json";

const [manifest] = extension.apps;

const elements = saved as unknown as Record<string, AppElement>;

function open(canEdit: boolean) {
  const app = {
    context: { locale: "en", me: { userId: "ana" }, app: { name: "Poll" } },
    canEdit,
    elements,
    onChange: () => () => {},
    apply: async () => {},
  } as unknown as OfficeApp;
  const at = mount(App, { props: { app } });
  return at.findAll("section").map((s) => ({
    question: s.get("h1").text(),
    says: s.get("p").text().replace(/\s+/g, " "),
    options: s.findAll("button.option").map((o) => ({
      text: o.get(".label").text(),
      votes: o.get(".count").text(),
      mine: o.attributes("aria-pressed") === "true",
      open: o.attributes("disabled") === undefined,
    })),
  }));
}

describe("a poll made with 1.0.0", () => {
  it("shows its questions, votes and who chose what", () => {
    expect(open(true)).toEqual([
      {
        question: "Which days?",
        says: "2 votes · Pick any",
        options: [
          { text: "Monday", votes: "1", mine: true, open: true },
          { text: "Tuesday", votes: "0", mine: false, open: true },
          { text: "Friday", votes: "2", mine: true, open: true },
        ],
      },
      {
        question: "What should we do first?",
        says: "2 votes · Closed",
        options: [
          { text: "Pricing", votes: "2", mine: true, open: false },
          { text: "Hiring", votes: "0", mine: false, open: false },
        ],
      },
    ]);
  });

  it("is read by who may not change it", () => {
    const options = open(false).flatMap((q) => q.options);
    expect(options).toHaveLength(5);
    expect(options.every((o) => !o.open)).toBe(true);
  });

  it("holds what this version's manifest still takes", () => {
    const ajv = new Ajv();
    for (const [id, element] of Object.entries(elements)) {
      const schema = manifest.elements[element.type as "question" | "vote"];
      expect(ajv.validate(schema, element), `${id}: ${ajv.errorsText()}`).toBe(true);
    }
  });
});
