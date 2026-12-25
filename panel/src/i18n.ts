/** The poll's words, in the viewer's language (English otherwise). */
const en = {
  ask: "Ask a question",
  question: "Question",
  questionPlaceholder: "What should we do first?",
  options: "Options",
  optionPlaceholder: "Option {n}",
  addOption: "Add an option",
  removeOption: "Remove this option",
  multi: "People can pick more than one",
  start: "Start the poll",
  cancel: "Cancel",
  newQuestion: "New question",
  voter: "{n} vote",
  voters: "{n} votes",
  closed: "Closed",
  pickAny: "Pick any",
  close: "Close the poll",
  empty: "No question yet.",
  emptyViewer: "No question yet: the organiser will ask one.",
  failed: "That did not save. Try again.",
  updated: "Votes changed on {q}",
};
const fr: typeof en = {
  ask: "Poser une question",
  question: "Question",
  questionPlaceholder: "Par quoi commencer ?",
  options: "Choix",
  optionPlaceholder: "Choix {n}",
  addOption: "Ajouter un choix",
  removeOption: "Retirer ce choix",
  multi: "On peut en choisir plusieurs",
  start: "Lancer le sondage",
  cancel: "Annuler",
  newQuestion: "Nouvelle question",
  voter: "{n} vote",
  voters: "{n} votes",
  closed: "Clos",
  pickAny: "Plusieurs choix possibles",
  close: "Clore le sondage",
  empty: "Aucune question pour l'instant.",
  emptyViewer:
    "Aucune question pour l'instant : l'organisateur va en poser une.",
  failed: "Ce n'a pas été enregistré. Réessayez.",
  updated: "Les votes ont changé sur {q}",
};
export const words = (locale: string) =>
  locale.toLowerCase().startsWith("fr") ? fr : en;
export const fill = (s: string, v: Record<string, string | number>) =>
  s.replace(/\{(\w+)\}/g, (_, k) => String(v[k] ?? ""));
