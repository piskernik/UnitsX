/* global document, HTMLElement, HTMLInputElement, HTMLTextAreaElement */

import { getLang, t } from "../i18n";
import type { MessageKey } from "../i18n";

/**
 * Statische Texte der Taskpane übersetzen:
 * data-i18n (Text), data-i18n-html (HTML aus dem eigenen Wörterbuch), data-i18n-title, data-i18n-placeholder.
 */
export function applyI18n(root: ParentNode = document): void {
  document.documentElement.lang = getLang();
  root.querySelectorAll<HTMLElement>("[data-i18n]").forEach((el) => {
    el.textContent = t(el.dataset.i18n as MessageKey);
  });
  root.querySelectorAll<HTMLElement>("[data-i18n-html]").forEach((el) => {
    el.innerHTML = t(el.dataset.i18nHtml as MessageKey);
  });
  root.querySelectorAll<HTMLElement>("[data-i18n-title]").forEach((el) => {
    el.title = t(el.dataset.i18nTitle as MessageKey);
  });
  root.querySelectorAll<HTMLInputElement | HTMLTextAreaElement>("[data-i18n-placeholder]").forEach((el) => {
    el.placeholder = t(el.dataset.i18nPlaceholder as MessageKey);
  });
}
