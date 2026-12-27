/**
 * The poll's model: questions, and one vote element per voter per question, so
 * two people voting at once never overwrite each other.
 */
import type { AppElement, AppOp } from "office-ext-sdk";

export interface Question extends AppElement {
  type: "question";
  text: string;
  options: { id: string; text: string }[];
  multi?: boolean;
  closed?: boolean;
  author?: string;
}
export interface Vote extends AppElement {
  type: "vote";
  question: string;
  choice: string[];
  author?: string;
}

/** As the manifest says. */
export const MAX_QUESTION = 200;
export const MAX_OPTION = 100;
export const fits = (text: string, max: number) => [...text].length <= max;

/** voteId is one voter's vote on one question, in the manifest's alphabet. */
export const voteId = (userId: string, questionId: string) =>
  `vote:${userId.replace(/[^A-Za-z0-9_-]/g, "_")}:${questionId}`.slice(0, 80);

export const questionId = () =>
  `q-${Date.now().toString(36)}${Math.random().toString(36).slice(2, 5)}`;

/** questions, newest first (their id starts with the time it was asked). */
export function questions(
  els: Record<string, AppElement>
): (Question & { id: string })[] {
  return Object.entries(els)
    .filter(([, e]) => e.type === "question")
    .map(([id, e]) => ({ ...(e as Question), id }))
    .sort((a, b) => (a.id < b.id ? 1 : -1));
}

/** tally counts each option's votes on a question, and how many voted. */
export function tally(
  els: Record<string, AppElement>,
  qid: string
): { counts: Record<string, number>; voters: number } {
  const counts: Record<string, number> = {};
  let voters = 0;
  for (const e of Object.values(els)) {
    if (e.type !== "vote" || (e as Vote).question !== qid) continue;
    const choice = (e as Vote).choice;
    if (!choice.length) continue;
    voters++;
    for (const c of choice) counts[c] = (counts[c] ?? 0) + 1;
  }
  return { counts, voters };
}

/** choose is the op that sets my vote: one option, or toggles one in a
 * multiple-choice question; an empty choice takes the vote back. */
export function choose(
  els: Record<string, AppElement>,
  me: string,
  q: Question & { id: string },
  option: string
): AppOp {
  const id = voteId(me, q.id);
  const mine = (els[id] as Vote | undefined)?.choice ?? [];
  const choice = q.multi
    ? mine.includes(option)
      ? mine.filter((c) => c !== option)
      : [...mine, option]
    : mine[0] === option
      ? []
      : [option];
  return {
    op: "put",
    id,
    element: { type: "vote", question: q.id, choice, author: me },
  };
}
