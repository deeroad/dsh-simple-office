window.__ModuleLoader__.load({id:"dsh-simple-office",factory:require=>{var module={exports:{}};var exports=module.exports;var je=Object.create;var fe=Object.defineProperty;var He=Object.getOwnPropertyDescriptor;var Be=Object.getOwnPropertyNames;var $e=Object.getPrototypeOf,qe=Object.prototype.hasOwnProperty;var Ue=(e,s)=>{for(var c in s)fe(e,c,{get:s[c],enumerable:!0})},we=(e,s,c,x)=>{if(s&&typeof s=="object"||typeof s=="function")for(let n of Be(s))!qe.call(e,n)&&n!==c&&fe(e,n,{get:()=>s[n],enumerable:!(x=He(s,n))||x.enumerable});return e};var Oe=(e,s,c)=>(c=e!=null?je($e(e)):{},we(s||!e||!e.__esModule?fe(c,"default",{value:e,enumerable:!0}):c,e)),Ke=e=>we(fe({},"__esModule",{value:!0}),e);var tt={};Ue(tt,{appendQuoteToComposer:()=>Ne,apply:()=>et,inject:()=>Ye,parseSessionFileAddress:()=>se});module.exports=Ke(tt);var o=Oe(require("react"),1);var be=`.dsh-simple-office-root {
  box-sizing: border-box;
  display: flex;
  flex-direction: column;
  height: 100%;
  min-height: 0;
  min-width: 0;
  overflow: hidden;
  background: var(--dsw-alias-bg-base);
  color: var(--dsw-alias-label-primary);
  font-family: var(--dsw-font, sans-serif);
  font-size: 13px;
  line-height: 1.5;
  text-align: start;
  /* The preview body formats plain text with pre/monospace; keep that out of the editor and our own states. */
  white-space: normal;
}

.dsh-simple-office-root *,
.dsh-simple-office-root *::before,
.dsh-simple-office-root *::after {
  box-sizing: border-box;
}

.dsh-simple-office-editor-host {
  position: relative;
  container-type: inline-size;
  display: flex;
  flex-direction: column;
  flex: 1 1 auto;
  min-height: 0;
  min-width: 0;
}

.dsh-simple-office-editor-host .dsh-simple-office-editor {
  width: 100%;
  min-height: 0;
  min-width: 0;
}

.dsh-simple-office-bar {
  display: flex;
  flex: 0 0 auto;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 6px 10px;
  padding: 6px 10px 6px 12px;
  border-bottom: 1px solid var(--dsw-alias-border-l2);
  background: var(--dsw-alias-bg-base);
  color: var(--dsw-alias-label-secondary);
  font-size: 12px;
  line-height: 1.4;
}

.dsh-simple-office-status {
  display: flex;
  align-items: center;
  gap: 6px;
  min-width: 0;
}

.dsh-simple-office-dot {
  flex: none;
  width: 6px;
  height: 6px;
  border-radius: 50%;
  background: var(--dsw-alias-state-success-primary);
}

.dsh-simple-office-dot[data-dirty="true"] {
  background: var(--dsw-alias-state-warn-primary);
}

.dsh-simple-office-dot[data-saving="true"] {
  background: var(--dsw-alias-brand-primary);
}

.dsh-simple-office-button {
  box-sizing: border-box;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 4px;
  height: 28px;
  padding: 0 10px;
  border: 0;
  border-radius: var(--dsw-radius-sm, 8px);
  background: transparent;
  color: var(--dsw-alias-label-primary);
  font: inherit;
  font-size: 12px;
  line-height: 18px;
  white-space: nowrap;
  cursor: pointer;
}

.dsh-simple-office-button:disabled {
  opacity: 0.4;
  cursor: not-allowed;
}

.dsh-simple-office-button.primary {
  background: var(--dsw-alias-button-primary-fill);
  color: var(--dsw-alias-label-primary-foreground);
}

@media (hover: hover) {
  .dsh-simple-office-button.primary:hover:not(:disabled) {
    background: var(--dsw-alias-button-primary-hover);
  }

  .dsh-simple-office-button.outline:hover:not(:disabled) {
    background: var(--dsw-alias-interactive-bg-hover);
  }
}

.dsh-simple-office-button.outline {
  background: transparent;
  color: var(--dsw-alias-label-primary);
  box-shadow: inset 0 0 0 var(--dsh-hairline-width, 0.5px) var(--dsw-alias-border-l3);
}

.dsh-simple-office-button:focus-visible {
  outline: 2px solid var(--dsw-alias-border-selected);
  outline-offset: 2px;
}

.dsh-simple-office-conflict {
  display: flex;
  flex: 0 0 auto;
  flex-direction: column;
  gap: 6px;
  padding: 10px 12px;
  border-bottom: 1px solid var(--dsw-alias-border-l2);
  background: var(--dsw-alias-bg-layer-2);
  color: var(--dsw-alias-label-primary);
  font-size: 12px;
  line-height: 1.5;
}

.dsh-simple-office-conflict-title {
  font-size: 13px;
  font-weight: 600;
}

.dsh-simple-office-conflict-hint {
  margin: 0;
  color: var(--dsw-alias-label-secondary);
}

.dsh-simple-office-conflict-actions {
  display: flex;
  flex-wrap: wrap;
  gap: 6px;
  margin-top: 2px;
}

.dsh-simple-office-save-error {
  flex: 0 0 auto;
  padding: 7px 12px;
  border-bottom: 1px solid var(--dsw-alias-border-l2);
  background: var(--dsw-alias-bg-layer-1);
  color: var(--dsw-alias-label-error);
  font-size: 12px;
  line-height: 1.5;
  overflow-wrap: anywhere;
}

.dsh-simple-office-state {
  display: flex;
  flex: 1 1 auto;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  gap: 10px;
  min-height: 0;
  overflow: auto;
  padding: 24px;
  text-align: center;
  color: var(--dsw-alias-label-secondary);
  font-size: 13px;
  line-height: 1.5;
}

.dsh-simple-office-state-title {
  color: var(--dsw-alias-label-primary);
  font-size: 14px;
  font-weight: 600;
}

.dsh-simple-office-hint {
  margin: 0;
  max-width: 44ch;
}

.dsh-simple-office-detail {
  display: block;
  max-width: 56ch;
  margin: 0;
  padding: 8px 10px;
  border: 1px solid var(--dsw-alias-border-l2);
  border-radius: 8px;
  background: var(--dsw-alias-bg-layer-1);
  color: var(--dsw-alias-label-secondary);
  font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
  font-size: 12px;
  overflow-wrap: anywhere;
  white-space: pre-wrap;
}

.dsh-simple-office-spinner {
  width: 18px;
  height: 18px;
  border: 2px solid var(--dsw-alias-border-l2);
  border-top-color: var(--dsw-alias-label-secondary);
  border-radius: 50%;
  animation: dsh-simple-office-spin 800ms linear infinite;
}

@keyframes dsh-simple-office-spin {
  to {
    transform: rotate(360deg);
  }
}

@media (prefers-reduced-motion: reduce) {
  .dsh-simple-office-spinner {
    animation-duration: 1600ms;
  }
}

/* Floating AI trigger and its quote dialog. The trigger is a direct child of
   the shell overlay layer; the dialog is rendered through the document portal. */

.dsh-simple-office-ai-button {
  pointer-events: auto;
  position: fixed;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 5px;
  min-width: 56px;
  height: 30px;
  padding: 0 11px;
  border: 1px solid var(--dsw-alias-border-l2, #e0e2e6);
  border-radius: 6px;
  background: #ffffff;
  color: #111111;
  box-shadow: 0 2px 8px rgba(0, 0, 0, 0.12);
  font-family: var(--dsw-font, sans-serif);
  font-size: 12px;
  font-weight: 600;
  line-height: 18px;
  letter-spacing: 0.02em;
  cursor: pointer;
  user-select: none;
  -webkit-user-select: none;
  touch-action: manipulation;
}

.dsh-simple-office-ai-icon {
  flex: none;
  width: 14px;
  height: 14px;
  color: #111111;
}

@media (hover: hover) {
  .dsh-simple-office-ai-button:hover {
    background: #f5f5f5;
    border-color: var(--dsw-alias-border-l3, #cfd3d9);
    box-shadow: 0 3px 10px rgba(0, 0, 0, 0.15);
  }
}

.dsh-simple-office-ai-button:focus-visible {
  outline: 2px solid var(--dsw-alias-label-secondary, #8a8f98);
  outline-offset: 2px;
}

.dsh-simple-office-ai-layer {
  pointer-events: auto;
  position: fixed;
  inset: 0;
  z-index: 1000;
  display: flex;
  align-items: center;
  justify-content: center;
  padding: max(24px, var(--dsh-frame-overlay-top, 24px)) 24px;
  color: var(--dsw-alias-label-primary);
  font-family: var(--dsw-font, sans-serif);
  font-size: 14px;
  line-height: 1.5;
  text-align: start;
  white-space: normal;
}

.dsh-simple-office-ai-mask {
  position: absolute;
  inset: var(--dsh-frame-chrome-top, 0px) 0 0;
  background: var(--dsw-alias-bg-mask-1);
  backdrop-filter: var(--dsw-mask-blur, blur(4px));
}

.dsh-simple-office-ai-dialog {
  box-sizing: border-box;
  position: relative;
  z-index: 1;
  display: flex;
  flex-direction: column;
  gap: 10px;
  width: min(460px, 100%);
  max-height: 100%;
  overflow: auto;
  padding: 20px 20px 16px;
  border-radius: var(--dsw-radius-panel, 16px);
  background: var(--dsw-alias-bg-layer-2);
  color: var(--dsw-alias-label-primary);
  box-shadow: var(--dsw-elevation-prominent);
}

.dsh-simple-office-ai-dialog *,
.dsh-simple-office-ai-dialog *::before,
.dsh-simple-office-ai-dialog *::after {
  box-sizing: border-box;
}

.dsh-simple-office-ai-header {
  display: flex;
  align-items: flex-start;
  justify-content: space-between;
  gap: 8px;
}

.dsh-simple-office-ai-title {
  margin: 0;
  font-size: 16px;
  line-height: 24px;
  font-weight: 500;
}

.dsh-simple-office-ai-close {
  flex: none;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 28px;
  height: 28px;
  padding: 0;
  border: 0;
  border-radius: var(--dsw-radius-sm, 8px);
  background: transparent;
  color: var(--dsw-alias-label-secondary);
  font: inherit;
  font-size: 20px;
  line-height: 1;
  cursor: pointer;
}

@media (hover: hover) {
  .dsh-simple-office-ai-close:hover {
    background: var(--dsw-alias-interactive-bg-hover);
  }
}

.dsh-simple-office-ai-close:focus-visible {
  outline: 2px solid var(--dsw-alias-border-selected);
  outline-offset: 2px;
}

.dsh-simple-office-ai-source {
  margin: 0;
  color: var(--dsw-alias-label-secondary);
  font-size: 12px;
  line-height: 1.5;
  overflow-wrap: anywhere;
}

.dsh-simple-office-ai-source-path {
  overflow-wrap: anywhere;
}

.dsh-simple-office-ai-checkbox {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  margin-left: 8px;
  color: var(--dsw-alias-label-primary);
  white-space: nowrap;
  vertical-align: middle;
  cursor: pointer;
}

.dsh-simple-office-ai-checkbox input {
  width: 13px;
  height: 13px;
  margin: 0;
  accent-color: var(--dsw-alias-brand-primary);
}

.dsh-simple-office-ai-textarea {
  display: block;
  width: 100%;
  min-height: 96px;
  max-height: 40vh;
  padding: 8px 10px;
  border: 1px solid var(--dsw-alias-border-l3);
  border-radius: 8px;
  background: var(--dsw-alias-bg-layer-1);
  color: var(--dsw-alias-label-primary);
  font: inherit;
  font-size: 13px;
  line-height: 1.5;
  white-space: pre-wrap;
  resize: vertical;
}

.dsh-simple-office-ai-textarea::placeholder {
  color: var(--dsw-alias-label-secondary);
}

.dsh-simple-office-ai-textarea:focus-visible {
  outline: 2px solid var(--dsw-alias-border-selected);
  outline-offset: 1px;
}

.dsh-simple-office-ai-error {
  margin: 0;
  color: var(--dsw-alias-label-error);
  font-size: 12px;
  line-height: 1.5;
  overflow-wrap: anywhere;
}

.dsh-simple-office-ai-footer {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 8px 12px;
  margin-top: 2px;
}

.dsh-simple-office-ai-actions {
  display: flex;
  flex-wrap: wrap;
  justify-content: flex-end;
  gap: 8px;
  margin-left: auto;
}

/* Minimal single-row formatting bar (styled after the reference ribbon).
   Scoped under the editor host so none of these rules leak into the shell. */

.dsh-simple-office-editor-host .dsh-so-menubar {
  box-sizing: border-box;
  position: relative;
  z-index: 5;
  flex: none;
  display: flex;
  align-items: center;
  gap: 2px;
  min-height: 34px;
  margin: 6px 8px;
  padding: 2px 6px;
  border: 1px solid var(--doc-border, #e5e7eb);
  border-radius: 8px;
  background: var(--doc-surface, #fff);
  box-shadow: 0 1px 2px rgba(0, 0, 0, 0.04);
  color: var(--doc-text, #222);
  font: 400 12px/1 var(--doc-font-ui, sans-serif);
  white-space: nowrap;
}

.dsh-simple-office-editor-host .dsh-so-menubar *,
.dsh-simple-office-editor-host .dsh-so-menubar *::before,
.dsh-simple-office-editor-host .dsh-so-menubar *::after {
  box-sizing: border-box;
}

.dsh-simple-office-editor-host .dsh-so-group-inline {
  display: inline-flex;
  align-items: center;
  flex: none;
  gap: 1px;
}

.dsh-simple-office-editor-host .dsh-so-divider {
  flex: none;
  width: 1px;
  height: 18px;
  margin: 0 5px;
  background: var(--doc-border, #e5e7eb);
}

.dsh-simple-office-editor-host .dsh-so-menu {
  position: relative;
  flex: none;
}

.dsh-simple-office-editor-host .dsh-so-trigger,
.dsh-simple-office-editor-host .dsh-so-button {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 5px;
  height: 26px;
  border: 0;
  border-radius: 4px;
  background: transparent;
  color: inherit;
  font: inherit;
  cursor: pointer;
  user-select: none;
  -webkit-user-select: none;
}

.dsh-simple-office-editor-host .dsh-so-trigger {
  padding: 0 7px;
}

.dsh-simple-office-editor-host .dsh-so-button {
  width: 26px;
  padding: 0;
}

.dsh-simple-office-editor-host .dsh-so-trigger:hover,
.dsh-simple-office-editor-host .dsh-so-trigger.is-open,
.dsh-simple-office-editor-host .dsh-so-button:hover:not(:disabled),
.dsh-simple-office-editor-host .dsh-so-button.is-active {
  background: var(--doc-bg-hover, #f2f3f5);
}

.dsh-simple-office-editor-host .dsh-so-button:disabled,
.dsh-simple-office-editor-host .dsh-so-trigger:disabled {
  opacity: 0.35;
  cursor: default;
}

.dsh-simple-office-editor-host .dsh-so-trigger:focus-visible,
.dsh-simple-office-editor-host .dsh-so-button:focus-visible,
.dsh-simple-office-editor-host .dsh-so-row:focus-visible,
.dsh-simple-office-editor-host .dsh-so-swatch:focus-visible {
  outline: 2px solid var(--doc-focus-ring, #4472c4);
  outline-offset: 1px;
}

.dsh-simple-office-editor-host .dsh-so-icon {
  flex: none;
  width: 15px;
  height: 15px;
}

.dsh-simple-office-editor-host .dsh-so-caret {
  font-size: 9px;
  line-height: 1;
  opacity: 0.65;
  margin-left: 1px;
}

.dsh-simple-office-editor-host .dsh-so-glyph {
  font-size: 14px;
  line-height: 1;
}

.dsh-simple-office-editor-host .dsh-so-glyph--bold {
  font-weight: 700;
}

.dsh-simple-office-editor-host .dsh-so-glyph--italic {
  font-family: Georgia, serif;
  font-style: italic;
  font-weight: 600;
}

.dsh-simple-office-editor-host .dsh-so-glyph--underline {
  text-decoration: underline;
  text-underline-offset: 2px;
}

.dsh-simple-office-editor-host .dsh-so-glyph--color {
  font-weight: 700;
  box-shadow: inset 0 -3px 0 #c00000;
  padding-bottom: 1px;
}

.dsh-simple-office-editor-host .dsh-so-select > .dsh-so-trigger {
  max-width: 112px;
  justify-content: flex-start;
  overflow: hidden;
}

.dsh-simple-office-editor-host .dsh-so-select > .dsh-so-trigger > span:first-of-type {
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.dsh-simple-office-editor-host .dsh-so-select--style > .dsh-so-trigger {
  min-width: 58px;
}

.dsh-simple-office-editor-host .dsh-so-select--font > .dsh-so-trigger {
  min-width: 92px;
}

.dsh-simple-office-editor-host .dsh-so-select--size > .dsh-so-trigger {
  min-width: 52px;
}

.dsh-simple-office-editor-host .dsh-so-split {
  display: inline-flex;
  align-items: center;
  flex: none;
  gap: 1px;
}

.dsh-simple-office-editor-host .dsh-so-split-main {
  width: 22px;
  position: relative;
}

.dsh-simple-office-editor-host .dsh-so-color-bar {
  position: absolute;
  left: 3px;
  right: 3px;
  bottom: 3px;
  height: 3px;
  border-radius: 1px;
}

.dsh-simple-office-editor-host .dsh-so-split-caret-wrap > .dsh-so-trigger {
  width: 14px;
  height: 26px;
  padding: 0 2px;
}

.dsh-simple-office-editor-host .dsh-so-split-caret-wrap > .dsh-so-trigger > span:first-of-type:empty {
  display: none;
}

.dsh-simple-office-editor-host .dsh-so-underline-wrap > .dsh-so-trigger,
.dsh-simple-office-editor-host .dsh-so-more > .dsh-so-trigger {
  padding: 0 6px;
}

.dsh-simple-office-editor-host .dsh-so-dropdown {
  position: absolute;
  top: calc(100% + 4px);
  left: 0;
  z-index: 30;
  min-width: 180px;
  max-width: min(280px, calc(100vw - 20px));
  max-height: min(62vh, 460px);
  overflow-y: auto;
  padding: 4px;
  border: 1px solid var(--doc-border, #e5e7eb);
  border-radius: 8px;
  background: var(--doc-surface, #fff);
  box-shadow: var(--doc-shadow-lg, 0 8px 24px rgba(0, 0, 0, 0.12));
  color: var(--doc-text, #222);
  text-align: start;
  white-space: normal;
}

.dsh-simple-office-editor-host .dsh-so-dropdown--end {
  left: auto;
  right: 0;
}

.dsh-simple-office-editor-host .dsh-so-group-label {
  padding: 6px 10px 2px;
  color: var(--doc-text-muted, #888);
  font-size: 11px;
}

.dsh-simple-office-editor-host .dsh-so-row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  width: 100%;
  min-height: 28px;
  padding: 4px 10px;
  border: 0;
  border-radius: 4px;
  background: transparent;
  color: inherit;
  font: inherit;
  text-align: start;
  cursor: pointer;
}

.dsh-simple-office-editor-host .dsh-so-row:hover:not(:disabled) {
  background: var(--doc-bg-hover, #f2f3f5);
}

.dsh-simple-office-editor-host .dsh-so-row[aria-checked='true'] {
  color: var(--doc-primary, #1a73e8);
  font-weight: 500;
}

.dsh-simple-office-editor-host .dsh-so-row:disabled {
  opacity: 0.4;
  cursor: default;
}

.dsh-simple-office-editor-host .dsh-so-row-shortcut {
  color: var(--doc-text-muted, #888);
  font-size: 11px;
}

.dsh-simple-office-editor-host .dsh-so-separator {
  height: 1px;
  margin: 4px 2px;
  background: var(--doc-border-light, #eceef1);
}

.dsh-simple-office-editor-host .dsh-so-swatches {
  display: grid;
  grid-template-columns: repeat(6, 22px);
  gap: 4px;
  padding: 6px 10px 8px;
}

.dsh-simple-office-editor-host .dsh-so-swatch {
  width: 22px;
  height: 22px;
  padding: 0;
  border: 1px solid var(--doc-border, #d5d8dc);
  border-radius: 4px;
  cursor: pointer;
}

.dsh-simple-office-editor-host .dsh-so-swatch.is-active {
  outline: 2px solid var(--doc-primary, #1a73e8);
  outline-offset: 1px;
}

.dsh-simple-office-editor-host .dsh-so-swatch--none {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  background: var(--doc-surface, #fff);
  color: var(--doc-text-muted, #888);
  font-size: 14px;
}

/* Progressively fold low-priority controls into 菜单 / 更多 on narrow sidebars. */
@container (max-width: 640px) {
  .dsh-simple-office-editor-host .dsh-so-steppers {
    display: none;
  }
}

@container (max-width: 540px) {
  .dsh-simple-office-editor-host .dsh-so-history-group .dsh-so-button:nth-child(3),
  .dsh-simple-office-editor-host .dsh-so-history-group .dsh-so-button:nth-child(4),
  .dsh-simple-office-editor-host .dsh-so-link-btn {
    display: none;
  }
  .dsh-simple-office-editor-host .dsh-so-more > .dsh-so-trigger > span:not(.dsh-so-caret) {
    display: none;
  }
}

@container (max-width: 440px) {
  .dsh-simple-office-editor-host .dsh-so-select--style {
    display: none;
  }
}

/* Bottom-right zoom pill: fit width, −, 100%, +. */
.dsh-simple-office-zoom {
  position: absolute;
  right: 10px;
  bottom: 10px;
  z-index: 6;
  display: inline-flex;
  align-items: center;
  gap: 2px;
  height: 30px;
  padding: 2px 6px;
  border: 1px solid var(--doc-border, #e5e7eb);
  border-radius: 999px;
  background: var(--doc-surface, #fff);
  box-shadow: 0 2px 8px rgba(0, 0, 0, 0.08);
  color: var(--doc-text, #222);
  font: 400 12px/1 var(--doc-font-ui, sans-serif);
  white-space: nowrap;
}

.dsh-simple-office-zoom button {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  height: 24px;
  border: 0;
  border-radius: 4px;
  background: transparent;
  color: inherit;
  font: inherit;
  cursor: pointer;
  user-select: none;
  -webkit-user-select: none;
}

.dsh-simple-office-zoom button:hover:not(:disabled) {
  background: var(--doc-bg-hover, #f2f3f5);
}

.dsh-simple-office-zoom button:disabled {
  opacity: 0.35;
  cursor: default;
}

.dsh-simple-office-zoom button:focus-visible {
  outline: 2px solid var(--doc-focus-ring, #4472c4);
  outline-offset: 1px;
}

.dsh-simple-office-zoom-btn {
  width: 24px;
}

.dsh-simple-office-zoom-value {
  min-width: 44px;
  padding: 0 4px;
  font-variant-numeric: tabular-nums;
}

/* Top-right icon actions: refresh + save. */
.dsh-simple-office-bar-actions {
  display: flex;
  align-items: center;
  flex: none;
  gap: 2px;
  margin-left: auto;
}

.dsh-simple-office-icon-button {
  box-sizing: border-box;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 28px;
  height: 28px;
  padding: 0;
  border: 0;
  border-radius: var(--dsw-radius-sm, 8px);
  background: transparent;
  color: var(--dsw-alias-label-secondary);
  cursor: pointer;
}

.dsh-simple-office-icon-button.is-save {
  color: var(--dsw-alias-brand-primary);
}

@media (hover: hover) {
  .dsh-simple-office-icon-button:hover:not(:disabled) {
    background: var(--dsw-alias-interactive-bg-hover);
    color: var(--dsw-alias-label-primary);
  }
}

.dsh-simple-office-icon-button:focus-visible {
  outline: 2px solid var(--dsw-alias-border-selected);
  outline-offset: 1px;
}

.dsh-simple-office-icon-button:disabled {
  opacity: 0.35;
  cursor: not-allowed;
}
`;var ue={"renderer.title":"Simple Office","docx.loading":"正在打开文档…","docx.loadingEditor":"正在加载编辑器…","docx.readFailedTitle":"无法读取文档","docx.readFailedHint":"请检查文件是否仍然存在且可读取，然后重试。","docx.editorFailedTitle":"无法加载文档编辑器","docx.editorFailedHint":"文档内容已读取，但编辑器模块加载失败。请重试或刷新页面。","docx.badAddressTitle":"无法打开这个文档","docx.badAddressHint":"当前标签页没有指向本会话中的文件。","docx.badAddress":"无法识别当前会话中的文档地址。","docx.crashedTitle":"文档视图出现异常","docx.crashedHint":"请尝试重新加载文档；如果持续失败，文件可能包含暂不支持的格式。","docx.retry":"重试","docx.save":"保存","docx.refresh":"重新加载文档","docx.saving":"保存中…","docx.saved":"已保存","docx.unsaved":"未保存","docx.saveDenied":"当前会话没有写入这个文件的权限。","docx.fileMissing":"文件已不存在，无法保存。","docx.saveFailed":"保存失败，请重试。","docx.editorNotReady":"编辑器尚未准备好，请稍后再试。","docx.versionUnavailable":"无法获取当前文件版本，请重新打开文档后再试。","docx.externalChangeTitle":"文件已在外部修改","docx.externalChangeHint":"你还有未保存的修改。重新加载会丢弃这些修改；保留我的修改后，下次保存会覆盖磁盘上的版本。","docx.reloadDiscard":"重新加载（丢弃修改）","docx.keepMine":"保留我的修改","docx.conflictBusy":"正在处理…","ai.buttonLabel":"AI编辑","ai.buttonAria":"引用选中的文字并请 AI 编辑","ai.dialogTitle":"AI编辑","ai.dialogClose":"关闭","ai.sourceFile":"来源文件：","ai.selectedText":"选中的内容","ai.charUnit":"字符","ai.quoteTruncated":"（选区已截断到 8000 个字符）","ai.instructionPlaceholder":"说说你想怎么修改","ai.instructionPrefix":"修改意见：","ai.confirm":"加入输入框","ai.sendNow":"立即发送","ai.cancel":"取消","ai.quoteLabel":"引用","ai.applyFileLabel":"是否引用","ai.composerUnavailable":"当前会话的输入框尚未准备好，请稍后再试。","ai.insertFailed":"没能把引用加入输入框，请重试。"},pe={"renderer.title":"Simple Office","docx.loading":"Opening document…","docx.loadingEditor":"Loading the editor…","docx.readFailedTitle":"Couldn't read the document","docx.readFailedHint":"Check that the file still exists and is readable, then try again.","docx.editorFailedTitle":"Couldn't load the document editor","docx.editorFailedHint":"The document was read, but the editor module failed to load. Try again or refresh the page.","docx.badAddressTitle":"Can't open this document","docx.badAddressHint":"This tab doesn't point to a file in the current session.","docx.badAddress":"This document address isn't a file in the current session.","docx.crashedTitle":"The document view stopped","docx.crashedHint":"Try reloading the document. If it keeps failing, the file may use content that is not supported yet.","docx.retry":"Retry","docx.save":"Save","docx.refresh":"Reload document","docx.saving":"Saving…","docx.saved":"Saved","docx.unsaved":"Unsaved changes","docx.saveDenied":"This session can't write to this file.","docx.fileMissing":"The file no longer exists, so it could not be saved.","docx.saveFailed":"Couldn't save. Try again.","docx.editorNotReady":"The editor is not ready yet. Try again in a moment.","docx.versionUnavailable":"The current file version is unavailable. Reopen the document and try again.","docx.externalChangeTitle":"The file changed on disk","docx.externalChangeHint":"You still have unsaved edits. Reloading discards them; keeping your edits means the next save overwrites the version on disk.","docx.reloadDiscard":"Reload (discard edits)","docx.keepMine":"Keep my edits","docx.conflictBusy":"Working…","ai.buttonLabel":"AI Edit","ai.buttonAria":"Quote the selected text and ask AI to edit it","ai.dialogTitle":"AI Edit","ai.dialogClose":"Close","ai.sourceFile":"Source file: ","ai.selectedText":"Selected text","ai.charUnit":"characters","ai.quoteTruncated":"(selection truncated to 8,000 characters)","ai.instructionPlaceholder":"Tell me how you want it changed","ai.instructionPrefix":"Instruction: ","ai.confirm":"Add to message","ai.sendNow":"Send now","ai.cancel":"Cancel","ai.quoteLabel":"Quote","ai.applyFileLabel":"Reference file","ai.composerUnavailable":"This session's input box isn't ready yet. Try again in a moment.","ai.insertFailed":"Couldn't add the quote to the input box. Try again."};var t=require("react/jsx-runtime"),he="simpleOffice",ke="dsh-simple-office/docx",_e="./client.docx.js",Re="dsh-resource://file/",Qe="api/simple-office/save",Se=8e3,Te="dsh-simple-office:ai-apply-file";function Ve(){try{return typeof localStorage>"u"?!0:localStorage.getItem(Te)!=="false"}catch{return!0}}function Xe(e){try{typeof localStorage<"u"&&localStorage.setItem(Te,e?"true":"false")}catch{}}var Ye=["slots","locale","documentPreviews","remote","remote.workspaceFiles","theme"],re;function Ge(){if(re!==void 0)return re;let e=Promise.resolve().then(()=>require.async(_e)).catch(s=>{throw re===e&&(re=void 0),s});return re=e,e}function se(e){try{if(typeof e!="string"||!e.startsWith(Re))return null;let s=e.search(/[?#]/),c=e.slice(Re.length,s===-1?void 0:s).split("/");if(c[0]!=="session")return null;let[x,...n]=c.slice(1);return!x||n.length===0?null:{sessionId:decodeURIComponent(x),path:n.map(decodeURIComponent).join("/")}}catch{return null}}function Je(){let e={selection:null,actionsRevision:0},s=new Set,c=new Map,x=new Map,n=()=>{for(let f of[...s])f()};return{subscribe(f){return s.add(f),()=>{s.delete(f)}},getSnapshot(){return e},setSelection(f){e.selection!==f&&(e={...e,selection:f},n())},clearSelection(f){e.selection!==null&&(f!==void 0&&e.selection.owner!==f||(e={...e,selection:null},n()))},setActions(f,A){let Y=c.get(f);if(A===void 0){if(Y===void 0)return;c.delete(f)}else{if(Y===A)return;c.set(f,A)}e={...e,actionsRevision:e.actionsRevision+1},n()},clearActions(f,A){c.get(f)===A&&(c.delete(f),e={...e,actionsRevision:e.actionsRevision+1},n())},actionsFor(f){return c.get(f)},setDraft(f,A){f&&x.set(f,String(A??""))},clearDraft(f,A){f&&x.get(f)===A&&x.delete(f)},draftFor(f){return x.get(f)??""}}}function Ne(e,s){if(!e)return!1;let c=String(s&&s.source||"").trim(),x=String(s&&s.text||"").trim(),n=String(s&&s.instruction||"").trim(),f=String(s&&s.instructionPrefix||"").trim();if(x===""||n==="")return!1;let A=c===""?"":`[${c}]
`,Y=s&&s.truncatedNotice?`
${s.truncatedNotice}`:"",w=`${f}${n}${Y}`;try{let h=()=>{try{return typeof e.captureInsertion=="function"?e.captureInsertion():null}catch{return null}},d=u=>{if(!u)return null;let r=typeof u.end=="number"?u.end:u.start;return typeof r!="number"?u:{...u,start:r,end:r}},F=u=>{if(typeof e.insertText!="function")return!1;for(let r=0;r<2;r+=1){let v=d(h());if(!v)return!1;if(e.insertText(u,v)!==!1)return!0}return!1};if((()=>{let u=h();return!!(u&&(typeof u.start=="number"&&u.start>0||typeof u.start=="number"&&typeof u.end=="number"&&u.end>u.start))})()&&F(`
`),A!==""&&!F(A))return!1;let k=!1;if(typeof e.insertQuote=="function")try{k=e.insertQuote(x,s&&s.summary)!==!1}catch(u){console.error("[dsh-simple-office] insertQuote failed",u),k=!1}if(k){if(typeof e.insertText=="function"){let u=!1;for(let r=0;r<3&&!u;r+=1){let v=d(h());if(!v)break;u=e.insertText(`
${w}`,v)!==!1}u||console.error("[dsh-simple-office] quote was added but the instruction was not; it can be typed after the quote")}return!0}let _=x.split(`
`).map(u=>u?`> ${u}`:">").join(`
`);return F(`${_}
${w}`)}catch(h){return console.error("[dsh-simple-office] adding the quote failed",h),!1}}function Ze(e,s){if(e.length<=s)return e;let c=s,x=e.charCodeAt(c-1);return x>=55296&&x<=56319&&(c-=1),e.slice(0,c)}function me(e){return e instanceof Error?e.message:typeof e=="string"?e:e&&typeof e.message=="string"?e.message:""}var ve=class extends o.Component{constructor(s){super(s),this.state={error:null}}static getDerivedStateFromError(s){return{error:s}}componentDidCatch(s){console.error("[dsh-simple-office] DOCX view crashed",s)}render(){return this.state.error!==null?this.props.fallback(this.state.error):this.props.children}};function Ce({label:e}){return(0,t.jsxs)("div",{className:"dsh-simple-office-state",role:"status","aria-live":"polite",children:[(0,t.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}),(0,t.jsx)("span",{children:e})]})}function ge({title:e,hint:s,detail:c,actionLabel:x,onAction:n}){return(0,t.jsxs)("div",{className:"dsh-simple-office-state",role:"alert",children:[(0,t.jsx)("div",{className:"dsh-simple-office-state-title",children:e}),s?(0,t.jsx)("p",{className:"dsh-simple-office-hint",children:s}):null,c?(0,t.jsx)("code",{className:"dsh-simple-office-detail",children:c}):null,n&&x?(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:n,children:x}):null]})}function et(e){e.effect(()=>e.locale.register(he,{zh:ue,en:pe}),"dsh-simple-office: dictionaries");let s=e.locale.bind(he);e.effect(()=>e.documentPreviews.register({id:ke,extensions:["docx"],binaryExtensions:["docx"],priority:"extension",title:()=>s("renderer.title"),loading:"renderer",wrap:!1}),"dsh-simple-office: docx preview definition");let c={subscribe:w=>e.on("theme/change",()=>{w()}),get:()=>e.theme.getTheme().active.colorScheme==="dark"?"dark":"light"},x={subscribe:w=>e.on("locale/change",()=>{w()}),get:()=>e.locale.getLocale().active},n=Je();function f(w){let{resourceAddress:h,content:d,t:F}=w,m=w.useTabInfo(),k=m.tab.signal,_=o.useSyncExternalStore(c.subscribe,c.get,c.get),u=o.useSyncExternalStore(x.subscribe,x.get,x.get),r=o.useMemo(()=>typeof F=="function"?F:i=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?ue:pe)[i]??i,[F]),v=o.useMemo(()=>se(h),[h]),H=o.useId(),ne=o.useRef({});ne.current={owner:H,sessionId:w.sessionId??(v===null?null:v.sessionId),visible:m.tab.visible,filePath:v===null?"document.docx":v.path,fileName:v===null?"document.docx":v.path.split("/").pop()||v.path};let B=d&&d.kind==="renderer"?d:null,ae=B===null?-1:B.revision,oe=d?d.kind:"none",[N,U]=o.useState({phase:"loading",bytes:null,error:"",problem:""}),$=o.useRef(N);$.current=N;let[L,G]=o.useState({phase:"loading",Component:null,error:"",retryable:!1}),[J,le]=o.useState(0),[V,Z]=o.useState(!1),O=o.useRef(!1),[E,Q]=o.useState(!1),M=o.useRef(!1),[l,p]=o.useState(""),[g,D]=o.useState(!1),[I,P]=o.useState(!1),R=o.useRef(!1);R.current=I;let b=o.useRef(B);b.current=B;let j=o.useRef(null),K=o.useRef(null),X=o.useRef(void 0),W=o.useRef(null),Ae=o.useCallback(i=>{let a=ne.current;if(!i||!a.visible||!a.sessionId){n.clearSelection(a.owner);return}let T="",y=null;try{let q=typeof i.getSelectionRange=="function"?i.getSelectionRange():null,te=q!==null&&q.anchor.blockId===q.head.blockId&&q.anchor.offset===q.head.offset;if(!q||te){n.clearSelection(a.owner);return}T=typeof i.query=="function"?i.query({type:"selectedText"}):"",y=typeof i.getCaretRect=="function"?i.getCaretRect():null}catch(q){console.error("[dsh-simple-office] reading the selection failed",q),n.clearSelection(a.owner);return}let S=typeof T=="string"?T.trim():"";if(S===""||!y){n.clearSelection(a.owner);return}let C=S.length>Se;n.setSelection({owner:a.owner,sessionId:a.sessionId,filePath:a.filePath,fileName:a.fileName,text:C?Ze(S,Se):S,originalLength:S.length,truncated:C,rect:{x:y.x,y:y.y,width:y.width,height:y.height,top:y.top,right:y.right,bottom:y.bottom,left:y.left}})},[]);o.useEffect(()=>{let i=!0;return G({phase:"loading",Component:null,error:"",retryable:!1}),Ge().then(a=>{if(!i)return;let T=a&&a.DocxEditorBody;if(typeof T!="function"){G({phase:"error",Component:null,retryable:!1,error:"client.docx.js did not export DocxEditorBody"});return}G({phase:"ready",Component:T,error:"",retryable:!1})},a=>{i&&G({phase:"error",Component:null,error:me(a),retryable:!0})}),()=>{i=!1}},[J]),o.useEffect(()=>{if(B===null)return;let i=W.current===h;if($.current.phase==="ready"&&i){if(M.current){j.current=B;return}if(O.current){j.current=B,D(!0);return}}let a=!0,T=new AbortController,y=()=>{T.abort()};k.aborted?y():k.addEventListener("abort",y,{once:!0}),O.current=!1,M.current=!1,R.current=!1,j.current=null,K.current=null,X.current=void 0,Z(!1),Q(!1),D(!1),p(""),P(!1),U({phase:"loading",bytes:null,error:"",problem:""}),n.clearSelection(H);let S=se(h);return S===null?(b.current&&b.current.failed(),W.current=h,U({phase:"error",bytes:null,error:"",problem:"address"})):e.remote.workspaceFiles.readBytes(S.sessionId,S.path,{},T.signal).then(C=>{!a||T.signal.aborted||(C.ok?(X.current=C.value.version,W.current=h,j.current=null,b.current&&b.current.loaded(C.value.version),U({phase:"ready",bytes:C.value.data,error:"",problem:""})):(b.current&&b.current.failed(),W.current=h,U({phase:"error",bytes:null,error:me(C.error&&C.error.message),problem:"read"})))},C=>{!a||T.signal.aborted||(b.current&&b.current.failed(),W.current=h,U({phase:"error",bytes:null,error:me(C),problem:"read"}))}),()=>{a=!1,T.abort(),k.removeEventListener("abort",y)}},[oe,ae,h,k,H]),o.useEffect(()=>()=>{n.clearSelection(H)},[N.phase,L.phase,m.tab.visible,H,n]),o.useEffect(()=>{if(!V||typeof window>"u")return;let i=a=>{a.preventDefault(),a.returnValue=""};return window.addEventListener("beforeunload",i),()=>window.removeEventListener("beforeunload",i)},[V]);let Fe=o.useCallback(i=>{K.current=i},[]),ze=o.useCallback(i=>{i&&i.source||(O.current||(O.current=!0,Z(!0)),p(""))},[]),de=()=>{M.current||R.current||(O.current=!1,K.current=null,X.current=void 0,j.current=null,Z(!1),D(!1),p(""),U({phase:"loading",bytes:null,error:"",problem:""}),n.clearSelection(H),b.current&&b.current.reload())},Ee=()=>{if(M.current||R.current)return;let i=se(h);if(i===null){p(r("docx.badAddress"));return}R.current=!0,P(!0),e.remote.workspaceFiles.stat(i.sessionId,i.path,k).then(a=>{if(!k.aborted){if(R.current=!1,P(!1),!a.ok){console.error("[dsh-simple-office] could not read the external file version",a.error),p(r("docx.versionUnavailable"));return}X.current=a.value.version,j.current=null,b.current&&b.current.loaded(a.value.version),D(!1),p("")}},a=>{k.aborted||(R.current=!1,P(!1),console.error("[dsh-simple-office] could not read the external file version",a),p(r("docx.versionUnavailable")))})};async function xe(){if(!O.current||M.current||R.current||g)return;let i=K.current,a=se(h),T=X.current;if(!i||typeof i.save!="function"){p(r("docx.editorNotReady"));return}if(a===null){p(r("docx.badAddress"));return}if(typeof T!="string"||T===""){p(r("docx.versionUnavailable"));return}let y=null;try{y=typeof i.getDocumentHandle=="function"?i.getDocumentHandle():null}catch{y=null}M.current=!0,Q(!0),p("");let S="";try{let C=await i.save();if(!(C instanceof ArrayBuffer)||C.byteLength===0)throw new Error("the editor returned no DOCX bytes");let q=new URLSearchParams({sessionId:a.sessionId,path:a.path,expectedVersion:T}),te=await fetch(`${Qe}?${q.toString()}`,{method:"POST",headers:{"content-type":"application/octet-stream"},body:C,signal:k}),z=null;try{z=await te.json()}catch{z=null}if(!te.ok||!z||z.ok!==!0){if(S=z&&typeof z.code=="string"?z.code:"",S!=="stale")if(S==="sandbox"||S==="permission")p(r("docx.saveDenied"));else if(S==="not-found")p(r("docx.fileMissing"));else{let Pe=z&&typeof z.message=="string"&&z.message!==""?z.message:`HTTP ${te.status}`;p(`${r("docx.saveFailed")} (${Pe})`)}console.error("[dsh-simple-office] save failed",{status:te.status,code:S,message:z&&z.message});return}let ce=z.version;if(typeof ce!="string"||ce==="")throw new Error("the save response did not include a new file version");X.current=ce,j.current=null,b.current&&b.current.loaded(ce);let ie=null;try{ie=K.current&&typeof K.current.getDocumentHandle=="function"?K.current.getDocumentHandle():null}catch{ie=null}y!==null&&ie!==null&&y.loadId===ie.loadId&&y.revision===ie.revision&&(O.current=!1,Z(!1)),p("")}catch(C){if(k.aborted)return;S===""&&(console.error("[dsh-simple-office] save request failed",C),p(r("docx.saveFailed")))}finally{M.current=!1,k.aborted||(Q(!1),(S==="stale"||j.current!==null)&&(j.current=null,D(!0)))}}let De=i=>{!(i.ctrlKey||i.metaKey)||i.altKey||i.shiftKey||i.key.toLowerCase()==="s"&&(i.preventDefault(),i.stopPropagation(),xe())},ye=V&&!E&&!I&&!g,Ie=()=>{xe()},ee;if(N.phase==="error"){let i=N.problem==="address";ee=(0,t.jsx)(ge,{title:r(i?"docx.badAddressTitle":"docx.readFailedTitle"),hint:r(i?"docx.badAddressHint":"docx.readFailedHint"),detail:N.error,actionLabel:i?void 0:r("docx.retry"),onAction:i?void 0:de})}else if(N.phase==="loading")ee=(0,t.jsx)(Ce,{label:r("docx.loading")});else if(L.phase==="error")ee=(0,t.jsx)(ge,{title:r("docx.editorFailedTitle"),hint:r("docx.editorFailedHint"),detail:L.error,actionLabel:L.retryable?r("docx.retry"):void 0,onAction:L.retryable?()=>{le(i=>i+1)}:void 0});else if(L.phase==="loading")ee=(0,t.jsx)(Ce,{label:r("docx.loadingEditor")});else{let i=L.Component;ee=(0,t.jsx)(ve,{fallback:a=>(0,t.jsx)(ge,{title:r("docx.crashedTitle"),hint:r("docx.crashedHint"),detail:me(a),actionLabel:r("docx.retry"),onAction:de}),children:(0,t.jsx)(i,{bytes:N.bytes,colorMode:_,locale:u,onReady:Fe,onChange:ze,onSelectionChange:Ae,onSave:Ie,canSave:ye})},h)}let Le=N.phase==="ready"&&L.phase==="ready",Me=!ye;return(0,t.jsxs)("div",{className:"dsh-simple-office-root",onKeyDownCapture:De,onScrollCapture:()=>{n.clearSelection(H)},children:[(0,t.jsx)("style",{"data-dsh-simple-office":"shell",children:be}),Le?(0,t.jsxs)("div",{className:"dsh-simple-office-bar",children:[(0,t.jsxs)("div",{className:"dsh-simple-office-status",children:[(0,t.jsx)("span",{className:"dsh-simple-office-dot","data-dirty":V?"true":void 0,"data-saving":E?"true":void 0,"aria-hidden":"true"}),(0,t.jsx)("span",{children:r(E?"docx.saving":V?"docx.unsaved":"docx.saved")})]}),(0,t.jsxs)("div",{className:"dsh-simple-office-bar-actions",children:[(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-icon-button",title:r("docx.refresh"),"aria-label":r("docx.refresh"),onClick:de,disabled:E||I,children:(0,t.jsxs)("svg",{viewBox:"0 0 24 24",width:"16",height:"16",fill:"none",stroke:"currentColor",strokeWidth:"1.8",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,t.jsx)("path",{d:"M20 11a8 8 0 0 0-13.7-5.7L4 8"}),(0,t.jsx)("path",{d:"M4 4v4h4"}),(0,t.jsx)("path",{d:"M4 13a8 8 0 0 0 13.7 5.7L20 16"}),(0,t.jsx)("path",{d:"M20 20v-4h-4"})]})}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-icon-button is-save",title:r(E?"docx.saving":"docx.save"),"aria-label":r(E?"docx.saving":"docx.save"),disabled:Me,"aria-keyshortcuts":"Control+S Meta+S",onClick:()=>{xe()},children:E?(0,t.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}):(0,t.jsxs)("svg",{viewBox:"0 0 24 24",width:"16",height:"16",fill:"none",stroke:"currentColor",strokeWidth:"1.8",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,t.jsx)("path",{d:"M5 3h11l3 3v15H5z"}),(0,t.jsx)("path",{d:"M8 3v6h7V3"}),(0,t.jsx)("rect",{x:"8",y:"13",width:"8",height:"8",rx:"1"})]})})]})]}):null,g?(0,t.jsxs)("div",{className:"dsh-simple-office-conflict",role:"alert",children:[(0,t.jsx)("div",{className:"dsh-simple-office-conflict-title",children:r("docx.externalChangeTitle")}),(0,t.jsx)("p",{className:"dsh-simple-office-conflict-hint",children:r("docx.externalChangeHint")}),(0,t.jsxs)("div",{className:"dsh-simple-office-conflict-actions",children:[(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:de,disabled:E||I,children:r("docx.reloadDiscard")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:Ee,disabled:E||I,children:r(I?"docx.conflictBusy":"docx.keepMine")})]})]}):null,l?(0,t.jsx)("div",{className:"dsh-simple-office-save-error",role:"alert",children:l}):null,ee]})}function A(w){let h=w.sessionId,d=w.inputActions,F=w.useInput(m=>m.draft);return o.useEffect(()=>{if(!(!h||!d))return n.setActions(h,d),()=>{n.clearActions(h,d)}},[h,d]),o.useEffect(()=>{if(h)return n.setDraft(h,F),()=>{n.clearDraft(h,F)}},[h,F]),null}function Y(w){let h=o.useSyncExternalStore(n.subscribe,n.getSnapshot,n.getSnapshot),d=typeof w.t=="function"?w.t:l=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?ue:pe)[l]??l,F=typeof w.useDocumentPortal=="function"?w.useDocumentPortal():null,[m,k]=o.useState(null),[_,u]=o.useState(""),[r,v]=o.useState(""),[H,ne]=o.useState(Ve),B=o.useRef(null),ae=o.useRef(null),oe=o.useRef(null),N=o.useRef(!1),U=o.useId(),$=h.selection,L=$===null?void 0:n.actionsFor($.sessionId);o.useEffect(()=>{if(!m)return;oe.current=typeof document>"u"?null:document.activeElement;let l=typeof requestAnimationFrame=="function"?requestAnimationFrame(()=>{ae.current?.focus()}):null;return()=>{l!==null&&typeof cancelAnimationFrame=="function"&&cancelAnimationFrame(l)}},[m]),o.useEffect(()=>{if(m||!N.current)return;N.current=!1;let l=oe.current;oe.current=null,l&&l.isConnected&&typeof l.focus=="function"&&l.focus()},[m]);let G=()=>{!$||!L||(u(""),v(""),N.current=!1,k($))},J=l=>{N.current=l,v(""),k(null)},le=l=>{if(!m)return;let p=n.actionsFor(m.sessionId);if(!p){v(d("ai.composerUnavailable"));return}let g=_.trim();if(g==="")return;let D=m.filePath||m.fileName||"document.docx",I=["[来源文件：","[Source file: ",`[${d("ai.sourceFile")}`],P=n.draftFor(m.sessionId),R=I.some(W=>P.includes(W)),b=H&&!R,j=m.text.length>160?`${m.text.slice(0,160)}…`:m.text,K={label:d("ai.quoteLabel"),title:D,detail:`${d("ai.selectedText")} · ${m.originalLength} ${d("ai.charUnit")}`,body:j};if(!Ne(p,{source:b?`${d("ai.sourceFile")}${D}`:"",text:m.text,summary:K,instruction:g,instructionPrefix:d("ai.instructionPrefix"),truncatedNotice:m.truncated?d("ai.quoteTruncated"):""})){v(d("ai.insertFailed"));return}if(l===!0&&typeof p.submit=="function")try{p.submit()}catch(W){console.error("[dsh-simple-office] submitting the composer failed",W)}n.clearSelection(m.owner),N.current=!1,k(null),u(""),v("")},V=()=>{le(!1)},Z=()=>{le(!0)},O=l=>{if(l.key==="Escape"){l.preventDefault(),l.stopPropagation(),J(!0);return}if(l.key!=="Tab")return;let p=B.current;if(!p)return;let g=Array.from(p.querySelectorAll("button:not([disabled]), textarea:not([disabled])")).filter(b=>b instanceof HTMLElement);if(g.length===0){l.preventDefault();return}let D=g[0],I=g[g.length-1],P=typeof document>"u"?null:document.activeElement,R=P===null?-1:g.indexOf(P);l.shiftKey?R<=0&&(l.preventDefault(),I.focus()):(R===-1||R===g.length-1)&&(l.preventDefault(),D.focus())},E=null;if($&&L&&$.rect){let l=typeof window>"u"?1024:window.innerWidth,p=typeof window>"u"?768:window.innerHeight,g=$.rect,D=typeof g.right=="number"?g.right:g.x+(g.width||0),I=typeof g.bottom=="number"?g.bottom:g.y+(g.height||0),P=Math.min(Math.max(8,D+4),Math.max(8,l-76)),R=I+6;R+30>p-8&&(R=Math.max(8,g.y-36)),E=(0,t.jsxs)("button",{type:"button",className:"dsh-simple-office-ai-button",style:{left:`${P}px`,top:`${R}px`},"aria-label":d("ai.buttonAria"),"aria-haspopup":"dialog",onPointerDown:b=>{b.pointerType==="mouse"&&b.preventDefault()},onMouseDown:b=>{b.preventDefault()},onClick:G,children:[(0,t.jsxs)("svg",{className:"dsh-simple-office-ai-icon",viewBox:"0 0 24 24",fill:"none",stroke:"currentColor",strokeWidth:"2",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,t.jsx)("path",{d:"M21 11.5a8.38 8.38 0 0 1-.9 3.8 8.5 8.5 0 0 1-7.6 4.7 8.38 8.38 0 0 1-3.8-.9L3 21l1.9-5.7a8.38 8.38 0 0 1-.9-3.8 8.5 8.5 0 0 1 4.7-7.6 8.38 8.38 0 0 1 3.8-.9h.5a8.48 8.48 0 0 1 8 8v.5z"}),(0,t.jsx)("circle",{cx:"8.5",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"}),(0,t.jsx)("circle",{cx:"12",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"}),(0,t.jsx)("circle",{cx:"15.5",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"})]}),d("ai.buttonLabel")]})}let Q=null;if(m&&(Q=(0,t.jsxs)("div",{ref:B,className:"dsh-simple-office-ai-layer",role:"presentation",onKeyDownCapture:O,children:[(0,t.jsx)("div",{className:"dsh-simple-office-ai-mask","aria-hidden":"true",onMouseDown:l=>{l.target===l.currentTarget&&J(!0)}}),(0,t.jsxs)("div",{className:"dsh-simple-office-ai-dialog",role:"dialog","aria-modal":"true","aria-labelledby":U,tabIndex:-1,children:[(0,t.jsxs)("div",{className:"dsh-simple-office-ai-header",children:[(0,t.jsx)("h2",{id:U,className:"dsh-simple-office-ai-title",children:d("ai.dialogTitle")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-ai-close","aria-label":d("ai.dialogClose"),onClick:()=>J(!0),children:(0,t.jsx)("span",{"aria-hidden":"true",children:"×"})})]}),(0,t.jsxs)("p",{className:"dsh-simple-office-ai-source",children:[(0,t.jsx)("span",{className:"dsh-simple-office-ai-source-path",children:m.filePath||m.fileName}),(0,t.jsxs)("label",{className:"dsh-simple-office-ai-checkbox",children:[(0,t.jsx)("input",{type:"checkbox",checked:H,onChange:l=>{let p=l.target.checked;ne(p),Xe(p)}}),(0,t.jsx)("span",{children:d("ai.applyFileLabel")})]})]}),(0,t.jsx)("textarea",{ref:ae,className:"dsh-simple-office-ai-textarea",rows:4,"aria-label":d("ai.instructionPlaceholder"),value:_,placeholder:d("ai.instructionPlaceholder"),onChange:l=>{u(l.target.value),r!==""&&v("")}}),r!==""?(0,t.jsx)("p",{className:"dsh-simple-office-ai-error",role:"alert",children:r}):null,(0,t.jsx)("div",{className:"dsh-simple-office-ai-footer",children:(0,t.jsxs)("div",{className:"dsh-simple-office-ai-actions",children:[(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:()=>J(!0),children:d("ai.cancel")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:V,disabled:_.trim()==="",children:d("ai.confirm")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:Z,disabled:_.trim()===""||typeof n.actionsFor(m.sessionId)?.submit!="function",children:d("ai.sendNow")})]})})]})]})),E===null&&Q===null)return null;let M=Q===null?null:(0,t.jsxs)(t.Fragment,{children:[(0,t.jsx)("style",{"data-dsh-simple-office":"overlay",children:be}),Q]});return(0,t.jsxs)(t.Fragment,{children:[E,M===null?null:F===null?M:(0,t.jsx)(F,{children:M})]})}e.effect(()=>e.slots.inject("sidebar.right.tab.document",()=>e.slots.register({name:"sidebar.right.tab.document",key:ke,locale:he},f)),"dsh-simple-office: docx preview body"),e.effect(()=>e.slots.inject("conversation.composer.dock",()=>e.slots.register({name:"conversation.composer.dock",id:"dsh-simple-office.composer-actions",order:900},A)),"dsh-simple-office: composer actions bridge"),e.effect(()=>e.slots.inject("shell.overlay",()=>e.slots.register({name:"shell.overlay",id:"dsh-simple-office.ai",order:100,locale:he},Y)),"dsh-simple-office: AI selection overlay")}

return module.exports;}});
