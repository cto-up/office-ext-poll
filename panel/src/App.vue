<template>
  <main class="poll" :aria-label="app.context.app.name">
    <!-- Ask a question -->
    <div
      v-if="asking"
      class="card ask"
      role="form"
      :aria-label="w.ask"
      @keydown.enter.exact.prevent="canAsk && ask()"
    >
      <h1>{{ w.ask }}</h1>
      <office-field
        ref="questionInput"
        v-model="draft.text"
        :label="w.question"
        :max="MAX_QUESTION"
        required
        :placeholder="w.questionPlaceholder"
      />
      <fieldset class="field">
        <legend>{{ w.options }}</legend>
        <div v-for="(o, i) in draft.options" :key="i" class="option-row">
          <office-field
            v-model="draft.options[i]"
            :label="fill(w.optionPlaceholder, { n: i + 1 })"
            :max="MAX_OPTION"
          />
          <office-button
            v-if="draft.options.length > 2"
            look="quiet"
            :label="w.removeOption"
            @click="draft.options.splice(i, 1)"
          >
            ×
          </office-button>
        </div>
        <office-button
          v-if="draft.options.length < 10"
          look="quiet"
          class="add"
          @click="draft.options.push('')"
        >
          + {{ w.addOption }}
        </office-button>
      </fieldset>
      <label class="check"
        ><input v-model="draft.multi" type="checkbox" /> {{ w.multi }}</label
      >
      <div class="row">
        <office-button v-if="list.length" look="quiet" @click="asking = false">
          {{ w.cancel }}
        </office-button>
        <office-button
          look="primary"
          :disabled="!canAsk"
          data-test="poll-start"
          @click="ask"
        >
          {{ w.start }}
        </office-button>
      </div>
    </div>

    <template v-else>
      <header class="top">
        <span class="muted">{{ app.context.app.name }}</span>
        <office-button
          v-if="app.canEdit"
          look="quiet"
          data-test="poll-new"
          @click="startAsking"
        >
          + {{ w.newQuestion }}
        </office-button>
      </header>
      <section
        v-for="(q, qi) in list"
        :key="q.id"
        class="card"
        :class="{ old: qi > 0 }"
        :aria-labelledby="`q-${q.id}`"
      >
        <h1 :id="`q-${q.id}`">{{ q.text }}</h1>
        <p class="muted">
          {{
            fill(tallies[q.id].voters === 1 ? w.voter : w.voters, {
              n: tallies[q.id].voters,
            })
          }}
          <span v-if="q.closed"> · {{ w.closed }}</span>
          <span v-else-if="q.multi"> · {{ w.pickAny }}</span>
        </p>
        <ul class="options" role="list">
          <li v-for="o in q.options" :key="o.id">
            <button
              type="button"
              class="option"
              :class="{ mine: mine(q).includes(o.id) }"
              :aria-pressed="mine(q).includes(o.id)"
              :disabled="!app.canEdit || q.closed"
              :data-test="`poll-option-${o.id}`"
              @click="vote(q, o.id)"
            >
              <span
                class="bar"
                :style="{ width: share(q, o.id) + '%' }"
                aria-hidden="true"
              />
              <span class="label">{{ o.text }}</span>
              <span class="count">{{ tallies[q.id].counts[o.id] ?? 0 }}</span>
            </button>
          </li>
        </ul>
        <div
          v-if="!q.closed && app.canEdit && q.author === app.context.me.userId"
          class="row"
        >
          <office-button data-test="poll-close" @click="close(q)">
            {{ w.close }}
          </office-button>
        </div>
      </section>
      <p v-if="!list.length" class="muted empty">
        {{ app.canEdit ? w.empty : w.emptyViewer }}
      </p>
    </template>
    <p v-if="error" class="error" role="alert">{{ error }}</p>
    <p class="sr-only" aria-live="polite">{{ announcement }}</p>
  </main>
</template>

<script setup lang="ts">
import { computed, nextTick, onMounted, reactive, ref } from "vue";
import type { OfficeApp } from "office-ext-sdk";
import type { OfficeField } from "office-ext-sdk/parts";
import {
  choose,
  fits,
  MAX_OPTION,
  MAX_QUESTION,
  questionId,
  questions,
  tally,
  voteId,
  type Question,
  type Vote,
} from "./poll";
import { fill, words } from "./i18n";

const props = defineProps<{ app: OfficeApp }>();
const app = props.app;
const w = words(app.context.locale);
const me = app.context.me.userId;

const tick = ref(0);
const announcement = ref("");
app.onChange((source) => {
  tick.value++;
  if (source !== "remote") return;
  announcement.value = list.value[0]
    ? fill(w.updated, { q: list.value[0].text })
    : "";
  // Someone else asked while you looked at an empty form: show their question.
  if (asking.value && !draft.text.trim() && list.value.length)
    asking.value = false;
});
const list = computed(() => {
  void tick.value;
  return questions(app.elements);
});
const tallies = computed(() => {
  void tick.value;
  return Object.fromEntries(
    list.value.map((q) => [q.id, tally(app.elements, q.id)])
  );
});
const mine = (q: Question & { id: string }) => {
  void tick.value;
  return (app.elements[voteId(me, q.id)] as Vote | undefined)?.choice ?? [];
};
const share = (q: Question & { id: string }, o: string) => {
  const t = tallies.value[q.id];
  const most = Math.max(1, ...Object.values(t.counts));
  return Math.round(((t.counts[o] ?? 0) / most) * 100);
};

const asking = ref(false);
const draft = reactive({ text: "", options: ["", ""], multi: false });
const questionInput = ref<OfficeField | null>(null);
const canAsk = computed(
  () =>
    draft.text.trim() &&
    fits(draft.text, MAX_QUESTION) &&
    draft.options.every((o) => fits(o, MAX_OPTION)) &&
    draft.options.filter((o) => o.trim()).length >= 2
);
const error = ref("");

async function startAsking() {
  Object.assign(draft, { text: "", options: ["", ""], multi: false });
  asking.value = true;
  await nextTick();
  questionInput.value?.focus();
}
async function run(ops: Parameters<OfficeApp["apply"]>[0]) {
  error.value = "";
  try {
    await app.apply(ops);
  } catch {
    error.value = w.failed;
  }
}
async function ask() {
  const options = draft.options
    .map((t) => t.trim())
    .filter(Boolean)
    .map((text, i) => ({ id: `o${i + 1}`, text }));
  const id = questionId();
  await run([
    {
      op: "put",
      id,
      element: {
        type: "question",
        text: draft.text.trim(),
        options,
        multi: draft.multi,
        author: me,
      },
    },
  ]);
  asking.value = false;
}
const vote = (q: Question & { id: string }, o: string) =>
  run([choose(app.elements, me, q, o)]);
const close = (q: Question & { id: string }) =>
  run([{ op: "patch", id: q.id, fields: { closed: true } }]);

onMounted(() => {
  if (!list.value.length && app.canEdit) void startAsking();
});
</script>
