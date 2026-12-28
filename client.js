window.__ModuleLoader__.load({id:"dsh-simple-office",factory:require=>{var module={exports:{}};var exports=module.exports;var lt=Object.create;var xe=Object.defineProperty;var dt=Object.getOwnPropertyDescriptor;var ct=Object.getOwnPropertyNames;var ft=Object.getPrototypeOf,ut=Object.prototype.hasOwnProperty;var pt=(e,t)=>{for(var n in t)xe(e,n,{get:t[n],enumerable:!0})},Fe=(e,t,n,s)=>{if(t&&typeof t=="object"||typeof t=="function")for(let i of ct(t))!ut.call(e,i)&&i!==n&&xe(e,i,{get:()=>t[i],enumerable:!(s=dt(t,i))||s.enumerable});return e};var ht=(e,t,n)=>(n=e!=null?lt(ft(e)):{},Fe(t||!e||!e.__esModule?xe(n,"default",{value:e,enumerable:!0}):n,e)),mt=e=>Fe(xe({},"__esModule",{value:!0}),e);var Kt={};pt(Kt,{appendQuoteToComposer:()=>Qe,apply:()=>qt,buildSelectionReference:()=>Ke,composeSelectionQuote:()=>Ye,formatFileMentionForPath:()=>We,formatSelectionQuote:()=>Ve,inject:()=>At,isConfirmEnter:()=>Xe,parseSelectionQuoteText:()=>Ge,parseSessionFileAddress:()=>me,truncateSelectionText:()=>we,workspaceLocationOf:()=>Le});module.exports=mt(Kt);var r=ht(require("react"),1);var Ee=`.dsh-simple-office-root {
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
  gap: 12px;
  width: min(480px, 100%);
  max-height: 100%;
  overflow: auto;
  padding: 18px 20px 16px;
  border: 1px solid var(--dsw-alias-border-l2);
  border-radius: var(--dsw-radius-panel, 14px);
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
  align-items: center;
  justify-content: space-between;
  gap: 12px;
}

.dsh-simple-office-ai-heading {
  display: flex;
  flex: 1 1 auto;
  align-items: center;
  gap: 10px;
  min-width: 0;
}

.dsh-simple-office-ai-badge {
  display: grid;
  flex: none;
  place-items: center;
  width: 32px;
  height: 32px;
  border-radius: 8px;
  background: var(--dsw-alias-state-business-tertiary);
  color: var(--dsw-alias-state-business-primary);
}

.dsh-simple-office-ai-badge-icon {
  display: block;
  width: 18px;
  height: 18px;
}

.dsh-simple-office-ai-title {
  margin: 0;
  font-size: 15px;
  line-height: 22px;
  font-weight: 600;
  letter-spacing: 0.01em;
}

.dsh-simple-office-ai-close {
  flex: none;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 30px;
  height: 30px;
  padding: 0;
  border: 0;
  border-radius: 8px;
  background: transparent;
  color: var(--dsw-alias-label-secondary);
  cursor: pointer;
  transition: background-color 120ms ease, color 120ms ease;
}

.dsh-simple-office-ai-close-icon {
  display: block;
  width: 16px;
  height: 16px;
}

@media (hover: hover) {
  .dsh-simple-office-ai-close:hover {
    background: var(--dsw-alias-interactive-bg-hover);
    color: var(--dsw-alias-label-primary);
  }
}

.dsh-simple-office-ai-close:focus-visible {
  outline: 2px solid var(--dsw-alias-border-selected);
  outline-offset: 2px;
}

.dsh-simple-office-ai-textarea {
  display: block;
  width: 100%;
  min-height: 108px;
  max-height: 40vh;
  padding: 10px 12px;
  border: 1px solid var(--dsw-alias-border-l3);
  border-radius: 10px;
  background: var(--dsw-alias-bg-layer-1);
  color: var(--dsw-alias-label-primary);
  font: inherit;
  font-size: 13px;
  line-height: 1.55;
  white-space: pre-wrap;
  resize: vertical;
  transition: border-color 120ms ease, box-shadow 120ms ease;
}

.dsh-simple-office-ai-textarea::placeholder {
  color: var(--dsw-alias-label-tertiary);
  opacity: 1;
}

.dsh-simple-office-ai-textarea:focus {
  outline: none;
  border-color: var(--dsw-alias-state-business-primary);
  box-shadow: 0 0 0 3px var(--dsw-alias-state-business-tertiary);
}

.dsh-simple-office-ai-error {
  margin: 0;
  padding: 7px 10px;
  border-radius: 6px;
  background: var(--dsw-alias-bg-layer-1);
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

.dsh-simple-office-ai-shortcuts {
  flex: 1 1 auto;
  min-width: 0;
  margin: 0;
  color: var(--dsw-alias-label-tertiary);
  font-size: 12px;
  line-height: 18px;
}

.dsh-simple-office-ai-actions {
  display: flex;
  flex-wrap: wrap;
  justify-content: flex-end;
  gap: 8px;
  margin-left: auto;
}

.dsh-simple-office-ai-dialog .dsh-simple-office-button {
  height: 32px;
  padding: 0 14px;
  gap: 6px;
  border-radius: 8px;
  font-size: 13px;
  font-weight: 500;
  transition: background-color 120ms ease, box-shadow 120ms ease;
}

.dsh-simple-office-ai-dialog .dsh-simple-office-button.primary {
  background: var(--dsw-alias-button-info-fill, #2f6feb);
  color: var(--dsw-alias-label-on-color, #ffffff);
}

.dsh-simple-office-ai-dialog .dsh-simple-office-button.outline {
  box-shadow: inset 0 0 0 1px var(--dsw-alias-border-l3);
}

@media (hover: hover) {
  .dsh-simple-office-ai-dialog .dsh-simple-office-button.primary:hover:not(:disabled) {
    background: var(--dsw-alias-button-info-hover, #2f5bd3);
  }
}

.dsh-simple-office-ai-button-icon {
  display: block;
  flex: none;
  width: 15px;
  height: 15px;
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

.dsh-simple-office-editor-host .dsh-so-fluent-icon {
  flex: none;
  width: 16px;
  height: 16px;
}

.dsh-simple-office-editor-host .dsh-so-caret {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  opacity: 0.65;
  margin-left: 1px;
}

.dsh-simple-office-editor-host .dsh-so-caret .dsh-so-fluent-icon {
  width: 10px;
  height: 10px;
}

.dsh-simple-office-editor-host .dsh-so-glyph {
  font-size: 14px;
  line-height: 1;
}

.dsh-simple-office-editor-host .dsh-so-glyph--color {
  font-weight: 700;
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
@container (max-width: 540px) {
  .dsh-simple-office-editor-host .dsh-so-history-group .dsh-so-button:nth-child(3),
  .dsh-simple-office-editor-host .dsh-so-history-group .dsh-so-button:nth-child(4) {
    display: none;
  }
  .dsh-simple-office-editor-host .dsh-so-more > .dsh-so-trigger > span:not(.dsh-so-caret) {
    display: none;
  }
}

@container (max-width: 440px) {
  .dsh-simple-office-editor-host .dsh-so-menu-trigger > .dsh-so-trigger > span:first-of-type {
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
`;var fe={"renderer.title":"Simple Office","docx.loading":"正在打开文档…","docx.loadingEditor":"正在加载编辑器…","docx.readFailedTitle":"无法读取文档","docx.readFailedHint":"请检查文件是否仍然存在且可读取，然后重试。","docx.editorFailedTitle":"无法加载文档编辑器","docx.editorFailedHint":"文档内容已读取，但编辑器模块加载失败。请重试或刷新页面。","docx.badAddressTitle":"无法打开这个文档","docx.badAddressHint":"当前标签页没有指向本会话中的文件。","docx.badAddress":"无法识别当前会话中的文档地址。","docx.crashedTitle":"文档视图出现异常","docx.crashedHint":"请尝试重新加载文档；如果持续失败，文件可能包含暂不支持的格式。","docx.retry":"重试","docx.save":"保存","docx.refresh":"重新加载文档","docx.saving":"保存中…","docx.saved":"已保存","docx.unsaved":"未保存","docx.saveDenied":"当前会话没有写入这个文件的权限。","docx.fileMissing":"文件已不存在，无法保存。","docx.saveRemoteUnsupported":"当前版本暂不支持保存远程执行主机上的文件。","docx.saveFailed":"保存失败，请重试。","docx.editorNotReady":"编辑器尚未准备好，请稍后再试。","docx.versionUnavailable":"无法获取当前文件版本，请重新打开文档后再试。","docx.externalChangeTitle":"文件已在外部修改","docx.externalChangeHint":"你还有未保存的修改。重新加载会丢弃这些修改；保留我的修改后，下次保存会覆盖磁盘上的版本。","docx.reloadDiscard":"重新加载（丢弃修改）","docx.keepMine":"保留我的修改","docx.conflictBusy":"正在处理…","ai.buttonLabel":"AI编辑","ai.buttonAria":"引用选中的文字并请 AI 编辑","ai.dialogTitle":"AI编辑","ai.dialogClose":"关闭","ai.selectionLabel":"文档选区","ai.selectionTruncated":"（选区已截断）","ai.instructionPlaceholder":"说说你想怎么修改","ai.keyboardHint":"Enter 确定 · Shift+Enter 换行","ai.confirm":"确定","ai.cancel":"取消","ai.composerUnavailable":"当前会话的输入框尚未准备好，请稍后再试。","ai.insertFailed":"没能把选区加入输入框，请重试。"},ue={"renderer.title":"Simple Office","docx.loading":"Opening document…","docx.loadingEditor":"Loading the editor…","docx.readFailedTitle":"Couldn't read the document","docx.readFailedHint":"Check that the file still exists and is readable, then try again.","docx.editorFailedTitle":"Couldn't load the document editor","docx.editorFailedHint":"The document was read, but the editor module failed to load. Try again or refresh the page.","docx.badAddressTitle":"Can't open this document","docx.badAddressHint":"This tab doesn't point to a file in the current session.","docx.badAddress":"This document address isn't a file in the current session.","docx.crashedTitle":"The document view stopped","docx.crashedHint":"Try reloading the document. If it keeps failing, the file may use content that is not supported yet.","docx.retry":"Retry","docx.save":"Save","docx.refresh":"Reload document","docx.saving":"Saving…","docx.saved":"Saved","docx.unsaved":"Unsaved changes","docx.saveDenied":"This session can't write to this file.","docx.fileMissing":"The file no longer exists, so it could not be saved.","docx.saveRemoteUnsupported":"Saving files on remote execution hosts isn't supported yet.","docx.saveFailed":"Couldn't save. Try again.","docx.editorNotReady":"The editor is not ready yet. Try again in a moment.","docx.versionUnavailable":"The current file version is unavailable. Reopen the document and try again.","docx.externalChangeTitle":"The file changed on disk","docx.externalChangeHint":"You still have unsaved edits. Reloading discards them; keeping your edits means the next save overwrites the version on disk.","docx.reloadDiscard":"Reload (discard edits)","docx.keepMine":"Keep my edits","docx.conflictBusy":"Working…","ai.buttonLabel":"AI Edit","ai.buttonAria":"Quote the selected text and ask AI to edit it","ai.dialogTitle":"AI Edit","ai.dialogClose":"Close","ai.selectionLabel":"Document selection","ai.selectionTruncated":"(selection truncated)","ai.instructionPlaceholder":"Tell me how you want it changed","ai.keyboardHint":"Enter to confirm · Shift+Enter for a new line","ai.confirm":"Confirm","ai.cancel":"Cancel","ai.composerUnavailable":"This session's input box isn't ready yet. Try again in a moment.","ai.insertFailed":"Couldn't add the selection to the input box. Try again."};var o=require("react/jsx-runtime"),pe="simpleOffice",_e="dsh-simple-office/docx",bt="./client.docx.js",Pe="dsh-resource://file/",xt="api/simple-office/save",Ie=8e3,Ue="simple-office/selection@1",Be=120,yt=180,Ne="simpleOfficeSelection",vt="body paragraphs in document order (including table-cell paragraphs), joined with one LF",wt=Object.freeze({unit:"utf16",projection:vt,range:"[begin,end)"}),kt={display:"inline-flex",alignItems:"baseline",gap:4,maxWidth:"min(80%, 300px)",color:"var(--dsw-alias-state-business-primary)",fontSize:"var(--dsh-content-font-size, 14px)",lineHeight:"calc(20px + var(--dsh-content-font-delta, 0px))",verticalAlign:"baseline"},Rt={flex:"none",alignSelf:"center",fontFamily:'Georgia, "Times New Roman", serif',fontSize:20,fontWeight:700,lineHeight:1},St={minWidth:0,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"},Tt={color:"var(--dsw-alias-label-secondary)"},Et={position:"absolute",width:1,height:1,overflow:"hidden",clip:"rect(0 0 0 0)",whiteSpace:"nowrap"},Ct={position:"fixed",zIndex:100,boxSizing:"border-box",display:"flex",flexDirection:"column",gap:4,padding:"8px 10px",borderRadius:"var(--dsw-radius-lg, 12px)",background:"var(--dsw-alias-hovercard-bg, var(--dsw-alias-bg-layer-1))",boxShadow:"var(--dsw-shadow-lv3)",color:"var(--dsw-alias-label-primary)",fontSize:14,lineHeight:"20px",overflow:"auto",overflowWrap:"anywhere"},It={color:"var(--dsw-alias-state-business-primary)"},Nt={color:"var(--dsw-alias-label-secondary)"},Lt={whiteSpace:"pre-wrap"},At=["slots","locale","documentPreviews","remote","remote:workspaceFiles","theme","uiConversation"],he;function Mt(){if(he!==void 0)return he;let e=Promise.resolve().then(()=>require.async(bt)).catch(t=>{throw he===e&&(he=void 0),t});return he=e,e}function me(e){try{if(typeof e!="string"||!e.startsWith(Pe))return null;let t=e.search(/[?#]/),n=e.slice(Pe.length,t===-1?void 0:t).split("/");if(n[0]!=="session")return null;let[s,...i]=n.slice(1);if(!s||i.length===0)return null;let x=Dt(e,t);return{sessionId:decodeURIComponent(s),path:i.map(decodeURIComponent).join("/"),...x===void 0?{}:{hostId:x}}}catch{return null}}function Dt(e,t){if(t===-1||e[t]!=="?")return;let n=e.indexOf("#",t+1),s=e.slice(t+1,n===-1?void 0:n);for(let i of s.split("&")){if(!i.startsWith("host="))continue;let x=decodeURIComponent(i.slice(5));return x===""?void 0:x}}function Le(e){return e.hostId===void 0?{path:e.path}:{hostId:e.hostId,path:e.path}}function zt(){try{let e=globalThis.crypto?.randomUUID?.();if(typeof e=="string"&&e!=="")return e}catch{}return`so-${Date.now().toString(36)}-${Math.random().toString(36).slice(2,10)}`}function Ft(){let e={selection:null,actionsRevision:0},t=new Set,n=new Map,s=()=>{for(let i of[...t])i()};return{subscribe(i){return t.add(i),()=>{t.delete(i)}},getSnapshot(){return e},setSelection(i){e.selection!==i&&(e={...e,selection:i},s())},clearSelection(i){e.selection!==null&&(i!==void 0&&e.selection.owner!==i||(e={...e,selection:null},s()))},setActions(i,x){let N=n.get(i);if(x===void 0){if(N===void 0)return;n.delete(i)}else{if(N===x)return;n.set(i,x)}e={...e,actionsRevision:e.actionsRevision+1},s()},clearActions(i,x){n.get(i)===x&&(n.delete(i),e={...e,actionsRevision:e.actionsRevision+1},s())},actionsFor(i){return n.get(i)}}}function ve(e){return typeof e=="string"?e.replace(/\r\n?/gu,`
`):""}function $e(e){return e>=55296&&e<=56319}function _t(e){return e>=56320&&e<=57343}function we(e,t=Ie){let n=ve(e),s=Number.isFinite(t)?Math.max(0,Math.trunc(t)):Ie;if(n.length<=s)return n;let i=s;return i>0&&$e(n.charCodeAt(i-1))&&(i-=1),n.slice(0,i)}function Pt(e,t){let n=Math.max(0,Math.min(e.length,t)),s=Math.max(0,n-Be);return s>0&&s<n&&_t(e.charCodeAt(s))&&(s+=1),e.slice(s,n)}function Ot(e,t){let n=Math.max(0,Math.min(e.length,t)),s=Math.min(e.length,n+Be);return s>n&&s<e.length&&$e(e.charCodeAt(s-1))&&(s-=1),e.slice(n,s)}function qe(e){let t=ve(e).replace(/\s+/gu," ").trim(),n=we(t,yt);return n.length<t.length?`${n}…`:n}function Oe(e,t){if(!Number.isFinite(t)||t<0)return null;for(let n=0;n<e.length;n+=1){let s=e[n];if(!(t>s.end))return t<s.start?null:{index:n,offset:t-s.start}}return null}function Ke(e){if(!e||typeof e!="object")return null;let t=ve(e.selectedText);if(t.trim()==="")return null;let n=Number.isFinite(e.limit)?Math.max(1,Math.trunc(e.limit)):Ie,s=[],i=0;for(let u of Array.isArray(e.paragraphs)?e.paragraphs:[]){if(!u||typeof u.blockId!="string"||typeof u.text!="string")continue;let f=ve(u.text),b=i,E=b+f.length;s.push({blockId:u.blockId,text:f,start:b,end:E}),i=E+1}let x=new Map;for(let u=0;u<s.length;u+=1)x.has(s[u].blockId)||x.set(s[u].blockId,u);let N=u=>{if(!u||typeof u!="object"||typeof u.blockId!="string"||typeof u.offset!="number"||!Number.isFinite(u.offset))return null;let f=x.get(u.blockId);if(f===void 0)return null;let b=s[f],E=Math.max(0,Math.min(b.text.length,Math.trunc(u.offset)));return{index:f,offset:E,position:b.start+E}},K=N(e.range&&e.range.anchor),W=N(e.range&&e.range.head),d=e.range&&e.range.scope,p=d==null||d.kind==="body",m=K!==null&&W!==null,H=m?Math.min(K.position,W.position):null,w=m?Math.max(K.position,W.position):null,g=null;if(m&&p&&w>H){let f=s.map(b=>b.text).join(`
`).slice(H,w);if(f===t){let b=we(f,n);g={begin:H,end:H+b.length,text:b}}}let Q=g?g.text:we(t,n),F=Q.length<t.length,c=g?g.begin:H,R=g?g.end:w,S=c===null?null:Oe(s,c),U=R===null?null:Oe(s,R),L=S===null?"":Pt(s[S.index].text,S.offset),A=U===null||!g&&F?"":Ot(s[U.index].text,U.offset),_;if(g){_=[];for(let u=0;u<s.length;u+=1){let f=s[u],b=Math.max(g.begin,f.start),E=Math.min(g.end,f.end);b<E?_.push({block_id:f.blockId,flattened_index:u,start:b-f.start,end:E-f.start}):f.start===f.end&&f.start>g.begin&&f.start<g.end&&_.push({block_id:f.blockId,flattened_index:u,start:0,end:0})}}let I=typeof e.fileId=="string"?e.fileId:"";return{payload:{format:Ue,type:"local",path:typeof e.path=="string"?e.path:"",file_id:I,...typeof e.fileVersion=="string"&&e.fileVersion!==""?{file_version:e.fileVersion}:{},source:"doc",timestamp:typeof e.timestamp=="number"?e.timestamp:Date.now(),...g===null?{}:{rangeId:`${I}#doc!${g.begin}-${g.end}`,ranges:[{begin:g.begin,end:g.end,length:g.text.length}],..._&&_.length>0?{paragraphs:_}:{},coordinate:{...wt}},dirty:e.dirty===!0,truncated:F,...F?{full_length:t.length}:{},context_before:L,context_after:A,text:Q},text:Q,originalLength:t.length,truncated:F,excerpt:qe(Q)}}function Qe(e,t){if(!e)return!1;let n=String(t&&t.text||"").trim();if(n==="")return!1;try{let s=()=>{try{return typeof e.captureInsertion=="function"?e.captureInsertion():null}catch{return null}},i=d=>{if(!d)return null;let p=typeof d.end=="number"?d.end:d.start;return typeof p!="number"?d:{...d,start:p,end:p}},x=d=>{if(typeof e.insertText!="function")return!1;for(let p=0;p<2;p+=1){let m=i(s());if(!m)return!1;if(e.insertText(d,m)!==!1)return!0}return!1};(()=>{let d=s();return!!(d&&(typeof d.start=="number"&&d.start>0||typeof d.start=="number"&&typeof d.end=="number"&&d.end>d.start))})()&&x(`
`);let K=!1;if(typeof e.insertQuote=="function")try{K=e.insertQuote(n,t&&t.summary)!==!1}catch(d){console.error("[dsh-simple-office] insertQuote failed",d),K=!1}if(K)return!0;let W=n.split(`
`).map(d=>d?`> ${d}`:">").join(`
`);return x(W)}catch(s){return console.error("[dsh-simple-office] adding the quote failed",s),!1}}function We(e){let t=typeof e=="string"?e:"";return t===""||/[\u0000-\u001f\u007f-\u009f"]/u.test(t)?null:/\s/u.test(t)?`@"${t}"`:`@${t}`}function Ve(e,t){if(!e||typeof e!="object")return"";let n=typeof t=="string"&&t!==""?t:"Document selection",s=[],i=We(e.path);return i!==null&&s.push(i,""),s.push(`[${n}]`,JSON.stringify(e,null,2)),s.join(`
`)}function Ye(e,t){if(!e||typeof e!="object"||!e.payload||typeof e.payload!="object")return null;let n=typeof t?.comment=="string"?t.comment.trim():"";if(n==="")return null;let s=typeof t?.label=="string"&&t.label!==""?t.label:"Document selection",i=typeof t?.title=="string"&&t.title!==""?t.title:"document.docx",x=typeof t?.truncatedLabel=="string"?t.truncatedLabel.trim():"",N={...e.payload,comment:n},K=`${typeof e.excerpt=="string"?e.excerpt:""}${e.truncated&&x!==""?` ${x}`:""}`;return{payload:N,summary:{label:s,title:i,detail:K,body:n},text:Ve(N,s)}}function Ge(e){if(typeof e!="string"||e==="")return null;let t=e.replace(/\r\n?/gu,`
`).split(`
`),n=-1;for(let W=0;W<t.length;W+=1)if(t[W]==="{"){n=W;break}if(n<1)return null;let s=/^\[([^\]\n]+)\]$/u.exec(t[n-1]??"");if(s===null)return null;let i;try{i=JSON.parse(t.slice(n).join(`
`))}catch{return null}if(!i||typeof i!="object"||Array.isArray(i)||i.format!==Ue||typeof i.path!="string"||typeof i.text!="string")return null;let x=typeof i.comment=="string"?i.comment.trim():"",N=s[1].trim();if(x===""||N==="")return null;let K=i.path.split(/[\\/]/u).filter(Boolean).pop();return{label:N,title:K||i.path||"document.docx",detail:qe(i.text),body:x,truncated:i.truncated===!0}}function jt(e){return e.replace(/\r\n?/gu,`
`).replace(/^ {0,3}>[ \t]?/gmu,"")}var Ht={id:Ne,order:-100,match(e,t){let n=/^ {0,3}>[^\r\n]*(?:\r?\n {0,3}>[^\r\n]*)*/gmu;for(let s of e.matchAll(n)){let i=s.index,x=i+s[0].length;if(i<t)continue;let N=Ge(jt(s[0]));if(N!==null)return{id:Ne,start:i,end:x,data:N}}}};function Xe(e){if(!e||e.key!=="Enter"||e.shiftKey||e.ctrlKey||e.altKey||e.metaKey)return!1;let t=e.nativeEvent??e;return!(t?.isComposing===!0||e.isComposing===!0||t?.keyCode===229||e.keyCode===229)}var Ut="m14.88.28.35 1.07a2.2 2.2 0 0 0 1.4 1.4l1.07.35h.02a.42.42 0 0 1 0 .8l-1.07.35a2.2 2.2 0 0 0-1.4 1.4l-.35 1.07a.42.42 0 0 1-.8 0l-.35-1.07a2.2 2.2 0 0 0-1.4-1.4l-1.07-.35a.42.42 0 0 1 0-.8l1.07-.35a2.2 2.2 0 0 0 1.38-1.4l.35-1.07a.42.42 0 0 1 .8 0m4.9 7.93-.76-.25a1.6 1.6 0 0 1-1-1l-.25-.76a.3.3 0 0 0-.57 0l-.25.77a1.6 1.6 0 0 1-.98 1l-.77.24a.3.3 0 0 0 0 .57l.77.25a1.6 1.6 0 0 1 1 1l.24.77a.3.3 0 0 0 .58 0l.24-.77a1.6 1.6 0 0 1 1-1l.77-.24a.3.3 0 0 0 0-.57zM17.5 12q-.4 0-.73-.22a7 7 0 0 1-10.2 4.33l-.08-.04-.1-.02h-.18l-3.02.76.75-3.02.02-.1a.5.5 0 0 0-.07-.27A7 7 0 0 1 10.1 3a1.4 1.4 0 0 1 .86-.85l.22-.07A8 8 0 0 0 2 10v.35l.03.38q.15 1.53.83 2.89l.06.12-.9 3.64-.02.08v.08c.03.3.31.52.62.45l3.65-.91.12.06a8 8 0 0 0 11.37-5.16z",Bt="M3.37 10.17a.5.5 0 0 0-.74.66l4 4.5c.19.22.52.23.72.02l10.5-10.5a.5.5 0 0 0-.7-.7L7.02 14.27z",$t="m4.09 4.22.06-.07a.5.5 0 0 1 .63-.06l.07.06L10 9.29l5.15-5.14a.5.5 0 0 1 .63-.06l.07.06c.18.17.2.44.06.63l-.06.07L10.71 10l5.14 5.15c.18.17.2.44.06.63l-.06.07a.5.5 0 0 1-.63.06l-.07-.06L10 10.71l-5.15 5.14a.5.5 0 0 1-.63.06l-.07-.06a.5.5 0 0 1-.06-.63l.06-.07L9.29 10 4.15 4.85a.5.5 0 0 1-.06-.63l.06-.07z";function Ae({className:e,children:t}){return(0,o.jsx)("svg",{className:e,viewBox:"0 0 20 20",fill:"currentColor","aria-hidden":"true",focusable:"false",children:t})}function je({className:e}){return(0,o.jsx)(Ae,{className:e,children:(0,o.jsx)("path",{d:Ut})})}function ye(e){return e instanceof Error?e.message:typeof e=="string"?e:e&&typeof e.message=="string"?e.message:""}var Me=class extends r.Component{constructor(t){super(t),this.state={error:null}}static getDerivedStateFromError(t){return{error:t}}componentDidCatch(t){console.error("[dsh-simple-office] DOCX view crashed",t)}render(){return this.state.error!==null?this.props.fallback(this.state.error):this.props.children}};function He({label:e}){return(0,o.jsxs)("div",{className:"dsh-simple-office-state",role:"status","aria-live":"polite",children:[(0,o.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}),(0,o.jsx)("span",{children:e})]})}function Ce({title:e,hint:t,detail:n,actionLabel:s,onAction:i}){return(0,o.jsxs)("div",{className:"dsh-simple-office-state",role:"alert",children:[(0,o.jsx)("div",{className:"dsh-simple-office-state-title",children:e}),t?(0,o.jsx)("p",{className:"dsh-simple-office-hint",children:t}):null,n?(0,o.jsx)("code",{className:"dsh-simple-office-detail",children:n}):null,i&&s?(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:i,children:s}):null]})}function qt(e){e.effect(()=>e.locale.register(pe,{zh:fe,en:ue}),"dsh-simple-office: dictionaries");let t=e.locale.bind(pe);e.effect(()=>e.uiConversation.userText.register(Ht),"dsh-simple-office: sent selection quote rule"),e.effect(()=>e.documentPreviews.register({id:_e,extensions:["docx"],binaryExtensions:["docx"],priority:"extension",title:()=>t("renderer.title"),loading:"renderer",wrap:!1}),"dsh-simple-office: docx preview definition");let n={subscribe:d=>e.on("theme/change",()=>{d()}),get:()=>e.theme.getTheme().active.colorScheme==="dark"?"dark":"light"},s={subscribe:d=>e.on("locale/change",()=>{d()}),get:()=>e.locale.getLocale().active},i=Ft();function x(d){let{resourceAddress:p,content:m,t:H}=d,w=d.useTabInfo(),g=w.tab.signal,Q=r.useSyncExternalStore(n.subscribe,n.get,n.get),F=r.useSyncExternalStore(s.subscribe,s.get,s.get),c=r.useMemo(()=>typeof H=="function"?H:l=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?fe:ue)[l]??l,[H]),R=r.useMemo(()=>me(p),[p]),S=r.useId(),U=r.useRef({});U.current={owner:S,sessionId:d.sessionId??(R===null?null:R.sessionId),visible:w.tab.visible,filePath:R===null?"document.docx":R.path,fileName:R===null?"document.docx":R.path.split("/").pop()||R.path};let L=m&&m.kind==="renderer"?m:null,A=L===null?-1:L.revision,_=m?m.kind:"none",[I,V]=r.useState({phase:"loading",bytes:null,error:"",problem:""}),u=r.useRef(I);u.current=I;let[f,b]=r.useState({phase:"loading",Component:null,error:"",retryable:!1}),[E,G]=r.useState(0),[X,J]=r.useState(!1),B=r.useRef(!1),[$,Z]=r.useState(!1),P=r.useRef(!1),[re,a]=r.useState(""),[Y,y]=r.useState(!1),[q,te]=r.useState(!1),O=r.useRef(!1);O.current=q;let k=r.useRef(L);k.current=L;let D=r.useRef(null),ie=r.useRef(null),ne=r.useRef(void 0),de=r.useRef(null),ce=r.useRef(null),De=r.useRef({key:null,id:null}),Je=r.useCallback(l=>{let h=U.current;if(!l||!h.visible||!h.sessionId){i.clearSelection(h.owner);return}let z="",T=null,v=null;try{v=typeof l.getSelectionRange=="function"?l.getSelectionRange():null;let ee=v!==null&&v.anchor.blockId===v.head.blockId&&v.anchor.offset===v.head.offset;if(!v||ee){i.clearSelection(h.owner);return}z=typeof l.query=="function"?l.query({type:"selectedText"}):"",T=typeof l.getCaretRect=="function"?l.getCaretRect():null}catch(ee){console.error("[dsh-simple-office] reading the selection failed",ee),i.clearSelection(h.owner);return}let C=typeof z=="string"?z:"";if(C.trim()===""||!T){i.clearSelection(h.owner);return}let Re={anchor:{blockId:v.anchor.blockId,offset:v.anchor.offset},head:{blockId:v.head.blockId,offset:v.head.offset},...v.scope?{scope:{...v.scope}}:{}},le=h.owner,M=h.sessionId,oe=h.filePath,se=h.fileName,Se=`${M??""}\0${oe}`,Te=typeof l.retainSelection=="function"?()=>{try{return l.retainSelection()}catch(ee){return console.error("[dsh-simple-office] retaining the selection failed",ee),null}}:null,rt=typeof l.releaseSelection=="function"?ee=>{try{l.releaseSelection(ee)}catch(j){console.error("[dsh-simple-office] releasing the selection failed",j)}}:null,at=()=>{let ee=[];try{let j=typeof l.getParagraphs=="function"?l.getParagraphs():[];Array.isArray(j)&&(ee=j.map(be=>({blockId:be&&be.blockId,text:be&&be.text})))}catch(j){console.error("[dsh-simple-office] reading the paragraph model failed",j)}try{let j=De.current;return(j.key!==Se||typeof j.id!="string"||j.id==="")&&(j={key:Se,id:zt()},De.current=j),Ke({paragraphs:ee,range:Re,selectedText:C,path:ce.current||oe,fileId:j.id,fileVersion:ne.current,dirty:B.current,timestamp:Date.now()})}catch(j){return console.error("[dsh-simple-office] building the selection reference failed",j),null}};i.setSelection({owner:le,sessionId:M,filePath:oe,fileName:se,rect:{x:T.x,y:T.y,width:T.width,height:T.height,top:T.top,right:T.right,bottom:T.bottom,left:T.left},retain:Te,release:rt,prepare:at})},[]);r.useEffect(()=>{let l=!0;return b({phase:"loading",Component:null,error:"",retryable:!1}),Mt().then(h=>{if(!l)return;let z=h&&h.DocxEditorBody;if(typeof z!="function"){b({phase:"error",Component:null,retryable:!1,error:"client.docx.js did not export DocxEditorBody"});return}b({phase:"ready",Component:z,error:"",retryable:!1})},h=>{l&&b({phase:"error",Component:null,error:ye(h),retryable:!0})}),()=>{l=!1}},[E]),r.useEffect(()=>{if(L===null)return;let l=de.current===p;if(u.current.phase==="ready"&&l){if(P.current){D.current=L;return}if(B.current){D.current=L,y(!0);return}}let h=!0,z=new AbortController,T=()=>{z.abort()};g.aborted?T():g.addEventListener("abort",T,{once:!0}),B.current=!1,P.current=!1,O.current=!1,D.current=null,ie.current=null,ne.current=void 0,ce.current=null,J(!1),Z(!1),y(!1),a(""),te(!1),V({phase:"loading",bytes:null,error:"",problem:""}),i.clearSelection(S);let v=me(p);return v===null?(k.current&&k.current.failed(),de.current=p,V({phase:"error",bytes:null,error:"",problem:"address"})):e.remote.workspaceFiles.readBytes(v.sessionId,Le(v),{},z.signal).then(C=>{!h||z.signal.aborted||(C.ok?(ne.current=C.value.version,ce.current=typeof C.value.absolutePath=="string"?C.value.absolutePath:null,de.current=p,D.current=null,k.current&&k.current.loaded(C.value.version),V({phase:"ready",bytes:C.value.data,error:"",problem:""})):(k.current&&k.current.failed(),de.current=p,V({phase:"error",bytes:null,error:ye(C.error&&C.error.message),problem:"read"})))},C=>{!h||z.signal.aborted||(k.current&&k.current.failed(),de.current=p,V({phase:"error",bytes:null,error:ye(C),problem:"read"}))}),()=>{h=!1,z.abort(),g.removeEventListener("abort",T)}},[_,A,p,g,S]),r.useEffect(()=>()=>{i.clearSelection(S)},[I.phase,f.phase,w.tab.visible,S,i]),r.useEffect(()=>{if(!X||typeof window>"u")return;let l=h=>{h.preventDefault(),h.returnValue=""};return window.addEventListener("beforeunload",l),()=>window.removeEventListener("beforeunload",l)},[X]);let Ze=r.useCallback(l=>{ie.current=l},[]),et=r.useCallback(l=>{l&&l.source||(B.current||(B.current=!0,J(!0)),a(""))},[]),ge=()=>{P.current||O.current||(B.current=!1,ie.current=null,ne.current=void 0,ce.current=null,D.current=null,J(!1),y(!1),a(""),V({phase:"loading",bytes:null,error:"",problem:""}),i.clearSelection(S),k.current&&k.current.reload())},tt=()=>{if(P.current||O.current)return;let l=me(p);if(l===null){a(c("docx.badAddress"));return}O.current=!0,te(!0),e.remote.workspaceFiles.stat(l.sessionId,Le(l),g).then(h=>{if(!g.aborted){if(O.current=!1,te(!1),!h.ok){console.error("[dsh-simple-office] could not read the external file version",h.error),a(c("docx.versionUnavailable"));return}ne.current=h.value.version,typeof h.value.absolutePath=="string"&&(ce.current=h.value.absolutePath),D.current=null,k.current&&k.current.loaded(h.value.version),y(!1),a("")}},h=>{g.aborted||(O.current=!1,te(!1),console.error("[dsh-simple-office] could not read the external file version",h),a(c("docx.versionUnavailable")))})};async function ke(){if(!B.current||P.current||O.current||Y)return;let l=ie.current,h=me(p),z=ne.current;if(!l||typeof l.save!="function"){a(c("docx.editorNotReady"));return}if(h===null){a(c("docx.badAddress"));return}if(h.hostId!==void 0){a(c("docx.saveRemoteUnsupported"));return}if(typeof z!="string"||z===""){a(c("docx.versionUnavailable"));return}let T=null;try{T=typeof l.getDocumentHandle=="function"?l.getDocumentHandle():null}catch{T=null}P.current=!0,Z(!0),a("");let v="";try{let C=await l.save();if(!(C instanceof ArrayBuffer)||C.byteLength===0)throw new Error("the editor returned no DOCX bytes");let Re=new URLSearchParams({sessionId:h.sessionId,path:h.path,expectedVersion:z}),le=await fetch(`${xt}?${Re.toString()}`,{method:"POST",headers:{"content-type":"application/octet-stream"},body:C,signal:g}),M=null;try{M=await le.json()}catch{M=null}if(!le.ok||!M||M.ok!==!0){if(v=M&&typeof M.code=="string"?M.code:"",v!=="stale")if(v==="sandbox"||v==="permission")a(c("docx.saveDenied"));else if(v==="not-found")a(c("docx.fileMissing"));else{let Te=M&&typeof M.message=="string"&&M.message!==""?M.message:`HTTP ${le.status}`;a(`${c("docx.saveFailed")} (${Te})`)}console.error("[dsh-simple-office] save failed",{status:le.status,code:v,message:M&&M.message});return}let oe=M.version;if(typeof oe!="string"||oe==="")throw new Error("the save response did not include a new file version");ne.current=oe,D.current=null,k.current&&k.current.loaded(oe);let se=null;try{se=ie.current&&typeof ie.current.getDocumentHandle=="function"?ie.current.getDocumentHandle():null}catch{se=null}T!==null&&se!==null&&T.loadId===se.loadId&&T.revision===se.revision&&(B.current=!1,J(!1)),a("")}catch(C){if(g.aborted)return;v===""&&(console.error("[dsh-simple-office] save request failed",C),a(c("docx.saveFailed")))}finally{P.current=!1,g.aborted||(Z(!1),(v==="stale"||D.current!==null)&&(D.current=null,y(!0)))}}let ot=l=>{!(l.ctrlKey||l.metaKey)||l.altKey||l.shiftKey||l.key.toLowerCase()==="s"&&(l.preventDefault(),l.stopPropagation(),ke())},ze=X&&!$&&!q&&!Y,it=()=>{ke()},ae;if(I.phase==="error"){let l=I.problem==="address";ae=(0,o.jsx)(Ce,{title:c(l?"docx.badAddressTitle":"docx.readFailedTitle"),hint:c(l?"docx.badAddressHint":"docx.readFailedHint"),detail:I.error,actionLabel:l?void 0:c("docx.retry"),onAction:l?void 0:ge})}else if(I.phase==="loading")ae=(0,o.jsx)(He,{label:c("docx.loading")});else if(f.phase==="error")ae=(0,o.jsx)(Ce,{title:c("docx.editorFailedTitle"),hint:c("docx.editorFailedHint"),detail:f.error,actionLabel:f.retryable?c("docx.retry"):void 0,onAction:f.retryable?()=>{G(l=>l+1)}:void 0});else if(f.phase==="loading")ae=(0,o.jsx)(He,{label:c("docx.loadingEditor")});else{let l=f.Component;ae=(0,o.jsx)(Me,{fallback:h=>(0,o.jsx)(Ce,{title:c("docx.crashedTitle"),hint:c("docx.crashedHint"),detail:ye(h),actionLabel:c("docx.retry"),onAction:ge}),children:(0,o.jsx)(l,{bytes:I.bytes,colorMode:Q,locale:F,onReady:Ze,onChange:et,onSelectionChange:Je,onSave:it,canSave:ze})},p)}let nt=I.phase==="ready"&&f.phase==="ready",st=!ze;return(0,o.jsxs)("div",{className:"dsh-simple-office-root",onKeyDownCapture:ot,onScrollCapture:()=>{i.clearSelection(S)},children:[(0,o.jsx)("style",{"data-dsh-simple-office":"shell",children:Ee}),nt?(0,o.jsxs)("div",{className:"dsh-simple-office-bar",children:[(0,o.jsxs)("div",{className:"dsh-simple-office-status",children:[(0,o.jsx)("span",{className:"dsh-simple-office-dot","data-dirty":X?"true":void 0,"data-saving":$?"true":void 0,"aria-hidden":"true"}),(0,o.jsx)("span",{children:c($?"docx.saving":X?"docx.unsaved":"docx.saved")})]}),(0,o.jsxs)("div",{className:"dsh-simple-office-bar-actions",children:[(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-icon-button",title:c("docx.refresh"),"aria-label":c("docx.refresh"),onClick:ge,disabled:$||q,children:(0,o.jsxs)("svg",{viewBox:"0 0 24 24",width:"16",height:"16",fill:"none",stroke:"currentColor",strokeWidth:"1.8",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,o.jsx)("path",{d:"M20 11a8 8 0 0 0-13.7-5.7L4 8"}),(0,o.jsx)("path",{d:"M4 4v4h4"}),(0,o.jsx)("path",{d:"M4 13a8 8 0 0 0 13.7 5.7L20 16"}),(0,o.jsx)("path",{d:"M20 20v-4h-4"})]})}),(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-icon-button is-save",title:c($?"docx.saving":"docx.save"),"aria-label":c($?"docx.saving":"docx.save"),disabled:st,"aria-keyshortcuts":"Control+S Meta+S",onClick:()=>{ke()},children:$?(0,o.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}):(0,o.jsxs)("svg",{viewBox:"0 0 24 24",width:"16",height:"16",fill:"none",stroke:"currentColor",strokeWidth:"1.8",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,o.jsx)("path",{d:"M5 3h11l3 3v15H5z"}),(0,o.jsx)("path",{d:"M8 3v6h7V3"}),(0,o.jsx)("rect",{x:"8",y:"13",width:"8",height:"8",rx:"1"})]})})]})]}):null,Y?(0,o.jsxs)("div",{className:"dsh-simple-office-conflict",role:"alert",children:[(0,o.jsx)("div",{className:"dsh-simple-office-conflict-title",children:c("docx.externalChangeTitle")}),(0,o.jsx)("p",{className:"dsh-simple-office-conflict-hint",children:c("docx.externalChangeHint")}),(0,o.jsxs)("div",{className:"dsh-simple-office-conflict-actions",children:[(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:ge,disabled:$||q,children:c("docx.reloadDiscard")}),(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:tt,disabled:$||q,children:c(q?"docx.conflictBusy":"docx.keepMine")})]})]}):null,re?(0,o.jsx)("div",{className:"dsh-simple-office-save-error",role:"alert",children:re}):null,ae]})}function N(d){let p=d.sessionId,m=d.inputActions;return r.useEffect(()=>{if(!(!p||!m))return i.setActions(p,m),()=>{i.clearActions(p,m)}},[p,m]),null}function K(d){let p=d.node&&typeof d.node.data=="object"&&d.node.data!==null?d.node.data:{},m=typeof d.t=="function"?d.t:f=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?fe:ue)[f]??f,H=typeof p.label=="string"&&p.label!==""?p.label:m("ai.selectionLabel"),w=typeof p.title=="string"&&p.title!==""?p.title:"document.docx",g=typeof p.detail=="string"?p.detail:"",Q=typeof p.body=="string"?p.body:"",F=`${g}${p.truncated===!0?` ${m("ai.selectionTruncated")}`:""}`.trim(),c=typeof d.useDocumentPortal=="function"?d.useDocumentPortal():null,R=r.useRef(null),S=r.useRef(null),[U,L]=r.useState(null),A=r.useCallback(()=>{S.current!==null&&(clearTimeout(S.current),S.current=null)},[]),_=r.useCallback(()=>{A(),S.current=setTimeout(()=>{S.current=null,L(null)},120)},[A]),I=r.useCallback(()=>{A();let f=R.current;if(f===null||typeof window>"u")return;let b=f.getBoundingClientRect(),E=8,G=8,X=Math.min(320,Math.max(120,window.innerWidth-E*2)),J=Math.min(Math.max(E,b.left),Math.max(E,window.innerWidth-X-E)),B=Math.max(0,window.innerHeight-b.bottom-E-G),$=Math.max(0,b.top-E-G),Z=B<160&&$>B,P=Math.min(420,Math.max(96,Z?$:B));L(Z?{left:J,bottom:window.innerHeight-b.top+G,width:X,maxHeight:P}:{left:J,top:b.bottom+G,width:X,maxHeight:P})},[A]),V=r.useCallback(f=>{f.pointerType!=="touch"&&I()},[I]);r.useEffect(()=>()=>A(),[A]),r.useEffect(()=>{if(U===null)return;let f=()=>{L(null)};return window.addEventListener("scroll",f,!0),window.addEventListener("resize",f),()=>{window.removeEventListener("scroll",f,!0),window.removeEventListener("resize",f)}},[U]);let u=U===null?null:(0,o.jsxs)("span",{className:"dsh-simple-office-sent-quote-card",style:{...Ct,...U},"aria-hidden":"true",onPointerEnter:A,onPointerLeave:_,children:[(0,o.jsx)("span",{style:It,children:w}),F===""?null:(0,o.jsx)("span",{style:Nt,children:F}),(0,o.jsx)("span",{style:Lt,children:Q})]});return(0,o.jsxs)(o.Fragment,{children:[(0,o.jsxs)("span",{ref:R,className:"dsh-simple-office-sent-quote",style:kt,onPointerEnter:V,onPointerLeave:_,children:[(0,o.jsx)("span",{className:"dsh-simple-office-sent-quote-mark",style:Rt,"aria-hidden":"true",children:"“"}),(0,o.jsxs)("span",{className:"dsh-simple-office-sent-quote-source",style:St,children:[(0,o.jsx)("span",{"aria-hidden":"true",children:H}),(0,o.jsx)("span",{className:"dsh-simple-office-sent-quote-sr",style:Et,children:F===""?w:`${w} ${F}`})," ",(0,o.jsx)("span",{className:"dsh-simple-office-sent-quote-body",style:Tt,children:Q})]})]}),u===null?null:c===null?u:(0,o.jsx)(c,{children:u})]})}function W(d){let p=r.useSyncExternalStore(i.subscribe,i.getSnapshot,i.getSnapshot),m=typeof d.t=="function"?d.t:a=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?fe:ue)[a]??a,H=typeof d.useDocumentPortal=="function"?d.useDocumentPortal():null,[w,g]=r.useState(null),[Q,F]=r.useState(""),[c,R]=r.useState(""),S=r.useRef(null),U=r.useRef(null),L=r.useRef(null),A=r.useRef(!1),_=r.useRef(null),I=r.useId(),V=r.useId(),u=p.selection,f=u===null?void 0:i.actionsFor(u.sessionId),b=r.useCallback(()=>{let a=_.current;_.current=null,a&&typeof a.selection.release=="function"&&a.selection.release(a.pin)},[]);r.useEffect(()=>()=>{b()},[b]),r.useEffect(()=>{if(!w)return;L.current=typeof document>"u"?null:document.activeElement;let a=typeof requestAnimationFrame=="function"?requestAnimationFrame(()=>{U.current?.focus()}):null;return()=>{a!==null&&typeof cancelAnimationFrame=="function"&&cancelAnimationFrame(a)}},[w]),r.useEffect(()=>{if(w||!A.current)return;A.current=!1;let a=L.current;L.current=null,a&&a.isConnected&&typeof a.focus=="function"&&a.focus()},[w]);let E=()=>{if(!u||!f)return;b();let a=typeof u.retain=="function"?u.retain():null;_.current=a==null?null:{selection:u,pin:a},F(""),R(""),A.current=!1,g(u)},G=a=>{b(),A.current=a,R(""),g(null)},X=()=>{if(!w)return;let a=i.actionsFor(w.sessionId);if(!a){R(m("ai.composerUnavailable"));return}let Y=Q.trim();if(Y==="")return;let y=null;try{y=typeof w.prepare=="function"?w.prepare():null}catch(O){console.error("[dsh-simple-office] preparing the selection reference failed",O)}if(!y||!y.payload){R(m("ai.insertFailed"));return}let q=Ye(y,{comment:Y,label:m("ai.selectionLabel"),title:w.fileName||w.filePath||"document.docx",truncatedLabel:m("ai.selectionTruncated")});if(q===null){R(m("ai.insertFailed"));return}if(!Qe(a,{text:q.text,summary:q.summary})){R(m("ai.insertFailed"));return}b(),i.clearSelection(w.owner),A.current=!1,g(null),F(""),R("")},J=()=>{X()},B=a=>{Xe(a)&&(a.preventDefault(),J())},$=a=>{if(a.key==="Escape"){a.preventDefault(),a.stopPropagation(),G(!0);return}if(a.key!=="Tab")return;let Y=S.current;if(!Y)return;let y=Array.from(Y.querySelectorAll("button:not([disabled]), textarea:not([disabled])")).filter(D=>D instanceof HTMLElement);if(y.length===0){a.preventDefault();return}let q=y[0],te=y[y.length-1],O=typeof document>"u"?null:document.activeElement,k=O===null?-1:y.indexOf(O);a.shiftKey?k<=0&&(a.preventDefault(),te.focus()):(k===-1||k===y.length-1)&&(a.preventDefault(),q.focus())},Z=null;if(u&&f&&u.rect){let a=typeof window>"u"?1024:window.innerWidth,Y=typeof window>"u"?768:window.innerHeight,y=u.rect,q=typeof y.right=="number"?y.right:y.x+(y.width||0),te=typeof y.bottom=="number"?y.bottom:y.y+(y.height||0),O=Math.min(Math.max(8,q+4),Math.max(8,a-76)),k=te+6;k+30>Y-8&&(k=Math.max(8,y.y-36)),Z=(0,o.jsxs)("button",{type:"button",className:"dsh-simple-office-ai-button",style:{left:`${O}px`,top:`${k}px`},"aria-label":m("ai.buttonAria"),"aria-haspopup":"dialog",onPointerDown:D=>{D.pointerType==="mouse"&&D.preventDefault()},onMouseDown:D=>{D.preventDefault()},onClick:E,children:[(0,o.jsx)(je,{className:"dsh-simple-office-ai-icon"}),m("ai.buttonLabel")]})}let P=null;if(w&&(P=(0,o.jsxs)("div",{ref:S,className:"dsh-simple-office-ai-layer",role:"presentation",onKeyDownCapture:$,children:[(0,o.jsx)("div",{className:"dsh-simple-office-ai-mask","aria-hidden":"true",onMouseDown:a=>{a.target===a.currentTarget&&G(!0)}}),(0,o.jsxs)("div",{className:"dsh-simple-office-ai-dialog",role:"dialog","aria-modal":"true","aria-labelledby":I,tabIndex:-1,children:[(0,o.jsxs)("div",{className:"dsh-simple-office-ai-header",children:[(0,o.jsxs)("div",{className:"dsh-simple-office-ai-heading",children:[(0,o.jsx)("span",{className:"dsh-simple-office-ai-badge","aria-hidden":"true",children:(0,o.jsx)(je,{className:"dsh-simple-office-ai-badge-icon"})}),(0,o.jsx)("h2",{id:I,className:"dsh-simple-office-ai-title",children:m("ai.dialogTitle")})]}),(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-ai-close","aria-label":m("ai.dialogClose"),onClick:()=>G(!0),children:(0,o.jsx)(Ae,{className:"dsh-simple-office-ai-close-icon",children:(0,o.jsx)("path",{d:$t})})})]}),(0,o.jsx)("textarea",{ref:U,className:"dsh-simple-office-ai-textarea",rows:4,"aria-label":m("ai.instructionPlaceholder"),"aria-describedby":V,value:Q,placeholder:m("ai.instructionPlaceholder"),enterKeyHint:"done",onKeyDown:B,onChange:a=>{F(a.target.value),c!==""&&R("")}}),c!==""?(0,o.jsx)("p",{className:"dsh-simple-office-ai-error",role:"alert",children:c}):null,(0,o.jsxs)("div",{className:"dsh-simple-office-ai-footer",children:[(0,o.jsx)("p",{id:V,className:"dsh-simple-office-ai-shortcuts",children:m("ai.keyboardHint")}),(0,o.jsxs)("div",{className:"dsh-simple-office-ai-actions",children:[(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:()=>G(!0),children:m("ai.cancel")}),(0,o.jsxs)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:J,disabled:Q.trim()==="",children:[(0,o.jsx)(Ae,{className:"dsh-simple-office-ai-button-icon",children:(0,o.jsx)("path",{d:Bt})}),m("ai.confirm")]})]})]})]})]})),Z===null&&P===null)return null;let re=P===null?null:(0,o.jsxs)(o.Fragment,{children:[(0,o.jsx)("style",{"data-dsh-simple-office":"overlay",children:Ee}),P]});return(0,o.jsxs)(o.Fragment,{children:[Z,re===null?null:H===null?re:(0,o.jsx)(H,{children:re})]})}e.effect(()=>e.slots.inject("sidebar.right.tab.document",()=>e.slots.register({name:"sidebar.right.tab.document",key:_e,locale:pe},x)),"dsh-simple-office: docx preview body"),e.effect(()=>e.slots.inject("conversation.composer.dock",()=>e.slots.register({name:"conversation.composer.dock",id:"dsh-simple-office.composer-actions",order:900},N)),"dsh-simple-office: composer actions bridge"),e.effect(()=>e.slots.inject("shell.overlay",()=>e.slots.register({name:"shell.overlay",id:"dsh-simple-office.ai",order:100,locale:pe},W)),"dsh-simple-office: AI selection overlay"),e.effect(()=>e.slots.inject("conversation.user.text.node",()=>e.slots.register({name:"conversation.user.text.node",key:Ne,priority:100,locale:pe},K)),"dsh-simple-office: sent selection quote")}

return module.exports;}});
