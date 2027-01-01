import type { MetadataAttribute, TagType, TagTypeDraft, VocabularyKind, WorkbookAttributesDraft, WorkbookConfigurationInput, WorkbookRow } from "../data/db.js";
import { createPresetAttributes } from "./attributes.js";
import { LANGUAGE_PRESET_DEFINITIONS } from "./language-presets.js";

/** What the words of a workbook are: a language with its own fields and tags, another language, or something else, such as a topic. */
export type WorkbookLanguage = { kind: VocabularyKind; code: string | null; name: string };

export const WORKBOOK_LANGUAGES: readonly WorkbookLanguage[] = [
  ...Object.entries({ JP: "Japanese", EN: "English", ZH: "Chinese", KO: "Korean", ES: "Spanish", FR: "French", DE: "German" })
    .map(([code, name]) => ({ kind: "preset_language" as const, code, name })),
  { kind: "other_language", code: null, name: "Other language" },
  { kind: "non_language", code: null, name: "Not a language" },
];

/** Everything about a new workbook that can be filled in before it has a name. */
export type WorkbookSetup = { attributes: WorkbookAttributesDraft; tagTypes: TagTypeDraft[]; /** As it is typed; empty for no goal. */ goal: string };

export function hasLanguage(workbook: Pick<WorkbookRow, "vocabularyKind" | "vocabularyLanguageCode">, language: WorkbookLanguage): boolean {
  return workbook.vocabularyKind === language.kind && workbook.vocabularyLanguageCode === language.code;
}

/** The usual setup for a language. The list shows the word, its meaning and its tags, and the reading of a Japanese word. */
export function defaultSetup({ kind, code, name }: WorkbookLanguage): WorkbookSetup {
  const inEnglish = kind === "non_language" || code === "EN";
  const meaning: MetadataAttribute = { key: "meaning_1", role: "meaning", label: inEnglish ? "Meaning" : "English", languageCode: inEnglish ? null : "EN", required: false, visible: true, displayOrder: 1 };
  return {
    attributes: {
      vocabularyLabel: kind === "preset_language" ? name : "Vocabulary",
      fields: [meaning, ...createPresetAttributes(code).map((field) => field.presetKey === "kana" ? { ...field, visible: true } : field)],
    },
    tagTypes: kind === "non_language" ? [] : [{ name: "Part of Speech", visible: true, tags: (code ? LANGUAGE_PRESET_DEFINITIONS[code].partOfSpeechTags : []).map((tag) => ({ name: tag })) }],
    goal: "",
  };
}

/** The setup of a workbook for another one to start with. Nothing in it belongs to the first workbook anymore. */
export function copiedSetup(workbook: Pick<WorkbookRow, "vocabularyLabel" | "metadataAttributes" | "dailyGoal">, tagTypes: TagType[]): WorkbookSetup {
  return {
    attributes: {
      vocabularyLabel: workbook.vocabularyLabel,
      fields: workbook.metadataAttributes.filter(({ role }) => role !== "vocabulary").map(({ id: _id, ...field }) => field),
    },
    tagTypes: tagTypes.map(({ name, visible, tags }) => ({ name, visible, tags: tags.map((tag) => ({ name: tag.name })) })),
    goal: workbook.dailyGoal?.toString() ?? "",
  };
}

/** What the database needs to create the workbook. Meanings are numbered in their order, so the primary one is always the first. */
export function setupConfiguration(name: string, { kind, code }: WorkbookLanguage, { attributes, tagTypes }: WorkbookSetup): WorkbookConfigurationInput {
  const { vocabularyLabel, fields } = attributes;
  return {
    name, vocabularyKind: kind, vocabularyLabel, vocabularyLanguageCode: code, tagTypes,
    meaningAttributes: fields.filter(({ role }) => role === "meaning").map(({ label, languageCode, visible }, index) => ({ position: index + 1, label, languageCode, visible })),
    presetAttributes: fields.filter(({ presetKey }) => presetKey),
    optionalAttributes: fields.filter(({ role, presetKey }) => role === "optional" && !presetKey),
  };
}
