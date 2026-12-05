// Scenario: the reusable /commands a person adds for themselves.
//
// A custom skill is a /command with instructions of its own, kept in the same settings as the
// server. This drives the whole life of one: an existing chip is drawn and deleted, an addition
// with no name or no prompt is refused, a real one is saved with the app it is for, and the slash
// menu in the composer offers it.

import assert from "node:assert/strict";

import { openPage, startPane, textOf, typeInto, waitFor } from "./harness.mjs";

const EXISTING = { id: "sk-1", command: "house-style", hosts: ["word"], prompt: "Use the house style." };

const page = openPage({
  settings: {
    baseUrl: "http://127.0.0.1:9/v1",
    model: "stub-small",
    authKind: "bearer",
    toolsEnabled: true,
    allowWrites: true,
    profiles: [],
    customSkills: [EXISTING],
  },
});
const { document, storage } = page;
await startPane(document);

const app = () => document.getElementById("app");
const buttonSaying = (saying) => {
  const found = document.querySelectorAll("button").find((button) => button.textContent === saying);
  assert.ok(found, `there is no button saying ${JSON.stringify(saying)} — the pane drew: ${app().textContent}`);
  return found;
};
const stored = () => JSON.parse(storage.getItem("llm-office.settings.v1"));
/** The page's inputs, found by the placeholder a person would read: the fake DOM matches no attributes. */
const byPlaceholder = (needle) => document.querySelectorAll("input").find((node) => String(node.placeholder ?? "").includes(needle));

buttonSaying("⚙").click();
await waitFor(() => app().dataset.view === "settings", "the settings screen");

// ── the chip that is already there, and the × that removes it

const chip = document.querySelectorAll(".profile-chip").find((node) => /house-style/.test(node.textContent));
assert.ok(chip, `the custom skill has a chip — the pane drew: ${textOf(document.querySelector(".profiles-card") ?? app())}`);
assert.match(textOf(chip), /word/, "and the chip says which app it is for");
chip.querySelectorAll(".profile-chip-del")[0].click();
await waitFor(() => (stored().customSkills ?? []).length === 0, "the skill to be deleted");
assert.equal(document.querySelectorAll(".profile-chip").filter((node) => /house-style/.test(node.textContent)).length, 0, "and its chip goes with it");

// ── an addition with nothing in it is refused, and says what is missing

buttonSaying("Add / skill").click();
await waitFor(() => /Enter both/.test(textOf(app())), "the refusal");
assert.match(textOf(app()), /command name and prompt instructions/);

// ── a real one is saved, with the app it is for

const commandInput = byPlaceholder("/command");
assert.ok(commandInput, "the form has a place for the command name");
typeInto(commandInput, "tone-check");
const hostSelect = document.querySelectorAll("select").find((node) => node.querySelectorAll("option").some((option) => option.value === "outlook"));
assert.ok(hostSelect, "the app picker offers the four apps");
hostSelect.value = "outlook";
hostSelect.dispatchEvent({ type: "change" });
const promptBox = document.querySelectorAll("textarea").find((node) => String(node.placeholder ?? "").includes("Reusable instructions"));
assert.ok(promptBox, "the form has a place for the instructions, and it is not the config paste box");
typeInto(promptBox, "Check the tone of this message.");
buttonSaying("Add / skill").click();
await waitFor(() => (stored().customSkills ?? []).some((skill) => skill.command === "tone-check"), "the skill to be saved");
const saved = stored().customSkills.find((skill) => skill.command === "tone-check");
assert.deepEqual(saved.hosts, ["outlook"], "the app it was given is the app it is for");
assert.equal(saved.prompt, "Check the tone of this message.");

// ── and the composer offers it as a slash command

document.querySelectorAll(".topbar-actions .icon-button").find((button) => button.textContent === "⚙")?.click();
await waitFor(() => app().dataset.view === "chat", "back to chat");
const composer = document.querySelector("textarea");
typeInto(composer, "/tone");
await waitFor(() => /tone-check/.test(textOf(app())), "the slash menu to offer the new command");
assert.match(textOf(app()), /tone-check/, "the command a person added is offered like the rest");

process.exit(0);
