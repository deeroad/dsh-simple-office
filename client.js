window.__ModuleLoader__.load({id:"dsh-simple-office",factory:require=>{var module={exports:{}};var exports=module.exports;var it=Object.create;var he=Object.defineProperty;var rt=Object.getOwnPropertyDescriptor;var st=Object.getOwnPropertyNames;var nt=Object.getPrototypeOf,at=Object.prototype.hasOwnProperty;var lt=(e,t)=>{for(var r in t)he(e,r,{get:t[r],enumerable:!0})},Le=(e,t,r,s)=>{if(t&&typeof t=="object"||typeof t=="function")for(let i of st(t))!at.call(e,i)&&i!==r&&he(e,i,{get:()=>t[i],enumerable:!(s=rt(t,i))||s.enumerable});return e};var dt=(e,t,r)=>(r=e!=null?it(nt(e)):{},Le(t||!e||!e.__esModule?he(r,"default",{value:e,enumerable:!0}):r,e)),ct=e=>Le(he({},"__esModule",{value:!0}),e);var Ft={};lt(Ft,{appendQuoteToComposer:()=>Ue,apply:()=>At,buildSelectionReference:()=>Be,composeSelectionQuote:()=>qe,formatFileMentionForPath:()=>$e,formatSelectionQuote:()=>Ke,inject:()=>xt,isConfirmEnter:()=>Ve,parseSessionFileAddress:()=>fe,truncateSelectionText:()=>ve,workspaceLocationOf:()=>Ee});module.exports=ct(Ft);var l=dt(require("react"),1);var Se=`.dsh-simple-office-root {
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
`;var me={"renderer.title":"Simple Office","docx.loading":"正在打开文档…","docx.loadingEditor":"正在加载编辑器…","docx.readFailedTitle":"无法读取文档","docx.readFailedHint":"请检查文件是否仍然存在且可读取，然后重试。","docx.editorFailedTitle":"无法加载文档编辑器","docx.editorFailedHint":"文档内容已读取，但编辑器模块加载失败。请重试或刷新页面。","docx.badAddressTitle":"无法打开这个文档","docx.badAddressHint":"当前标签页没有指向本会话中的文件。","docx.badAddress":"无法识别当前会话中的文档地址。","docx.crashedTitle":"文档视图出现异常","docx.crashedHint":"请尝试重新加载文档；如果持续失败，文件可能包含暂不支持的格式。","docx.retry":"重试","docx.save":"保存","docx.refresh":"重新加载文档","docx.saving":"保存中…","docx.saved":"已保存","docx.unsaved":"未保存","docx.saveDenied":"当前会话没有写入这个文件的权限。","docx.fileMissing":"文件已不存在，无法保存。","docx.saveRemoteUnsupported":"当前版本暂不支持保存远程执行主机上的文件。","docx.saveFailed":"保存失败，请重试。","docx.editorNotReady":"编辑器尚未准备好，请稍后再试。","docx.versionUnavailable":"无法获取当前文件版本，请重新打开文档后再试。","docx.externalChangeTitle":"文件已在外部修改","docx.externalChangeHint":"你还有未保存的修改。重新加载会丢弃这些修改；保留我的修改后，下次保存会覆盖磁盘上的版本。","docx.reloadDiscard":"重新加载（丢弃修改）","docx.keepMine":"保留我的修改","docx.conflictBusy":"正在处理…","ai.buttonLabel":"AI编辑","ai.buttonAria":"引用选中的文字并请 AI 编辑","ai.dialogTitle":"AI编辑","ai.dialogClose":"关闭","ai.selectionLabel":"文档选区","ai.selectionTruncated":"（选区已截断）","ai.instructionPlaceholder":"说说你想怎么修改","ai.keyboardHint":"Enter 确定 · Shift+Enter 换行","ai.confirm":"确定","ai.cancel":"取消","ai.composerUnavailable":"当前会话的输入框尚未准备好，请稍后再试。","ai.insertFailed":"没能把选区加入输入框，请重试。"},ge={"renderer.title":"Simple Office","docx.loading":"Opening document…","docx.loadingEditor":"Loading the editor…","docx.readFailedTitle":"Couldn't read the document","docx.readFailedHint":"Check that the file still exists and is readable, then try again.","docx.editorFailedTitle":"Couldn't load the document editor","docx.editorFailedHint":"The document was read, but the editor module failed to load. Try again or refresh the page.","docx.badAddressTitle":"Can't open this document","docx.badAddressHint":"This tab doesn't point to a file in the current session.","docx.badAddress":"This document address isn't a file in the current session.","docx.crashedTitle":"The document view stopped","docx.crashedHint":"Try reloading the document. If it keeps failing, the file may use content that is not supported yet.","docx.retry":"Retry","docx.save":"Save","docx.refresh":"Reload document","docx.saving":"Saving…","docx.saved":"Saved","docx.unsaved":"Unsaved changes","docx.saveDenied":"This session can't write to this file.","docx.fileMissing":"The file no longer exists, so it could not be saved.","docx.saveRemoteUnsupported":"Saving files on remote execution hosts isn't supported yet.","docx.saveFailed":"Couldn't save. Try again.","docx.editorNotReady":"The editor is not ready yet. Try again in a moment.","docx.versionUnavailable":"The current file version is unavailable. Reopen the document and try again.","docx.externalChangeTitle":"The file changed on disk","docx.externalChangeHint":"You still have unsaved edits. Reloading discards them; keeping your edits means the next save overwrites the version on disk.","docx.reloadDiscard":"Reload (discard edits)","docx.keepMine":"Keep my edits","docx.conflictBusy":"Working…","ai.buttonLabel":"AI Edit","ai.buttonAria":"Quote the selected text and ask AI to edit it","ai.dialogTitle":"AI Edit","ai.dialogClose":"Close","ai.selectionLabel":"Document selection","ai.selectionTruncated":"(selection truncated)","ai.instructionPlaceholder":"Tell me how you want it changed","ai.keyboardHint":"Enter to confirm · Shift+Enter for a new line","ai.confirm":"Confirm","ai.cancel":"Cancel","ai.composerUnavailable":"This session's input box isn't ready yet. Try again in a moment.","ai.insertFailed":"Couldn't add the selection to the input box. Try again."};var o=require("react/jsx-runtime"),be="simpleOffice",Me="dsh-simple-office/docx",ut="./client.docx.js",ze="dsh-resource://file/",pt="api/simple-office/save",Te=8e3,ht="simple-office/selection@1",Oe=120,mt=180,gt="body paragraphs in document order (including table-cell paragraphs), joined with one LF",bt=Object.freeze({unit:"utf16",projection:gt,range:"[begin,end)"}),xt=["slots","locale","documentPreviews","remote","remote:workspaceFiles","theme"],ce;function yt(){if(ce!==void 0)return ce;let e=Promise.resolve().then(()=>require.async(ut)).catch(t=>{throw ce===e&&(ce=void 0),t});return ce=e,e}function fe(e){try{if(typeof e!="string"||!e.startsWith(ze))return null;let t=e.search(/[?#]/),r=e.slice(ze.length,t===-1?void 0:t).split("/");if(r[0]!=="session")return null;let[s,...i]=r.slice(1);if(!s||i.length===0)return null;let x=vt(e,t);return{sessionId:decodeURIComponent(s),path:i.map(decodeURIComponent).join("/"),...x===void 0?{}:{hostId:x}}}catch{return null}}function vt(e,t){if(t===-1||e[t]!=="?")return;let r=e.indexOf("#",t+1),s=e.slice(t+1,r===-1?void 0:r);for(let i of s.split("&")){if(!i.startsWith("host="))continue;let x=decodeURIComponent(i.slice(5));return x===""?void 0:x}}function Ee(e){return e.hostId===void 0?{path:e.path}:{hostId:e.hostId,path:e.path}}function wt(){try{let e=globalThis.crypto?.randomUUID?.();if(typeof e=="string"&&e!=="")return e}catch{}return`so-${Date.now().toString(36)}-${Math.random().toString(36).slice(2,10)}`}function kt(){let e={selection:null,actionsRevision:0},t=new Set,r=new Map,s=()=>{for(let i of[...t])i()};return{subscribe(i){return t.add(i),()=>{t.delete(i)}},getSnapshot(){return e},setSelection(i){e.selection!==i&&(e={...e,selection:i},s())},clearSelection(i){e.selection!==null&&(i!==void 0&&e.selection.owner!==i||(e={...e,selection:null},s()))},setActions(i,x){let U=r.get(i);if(x===void 0){if(U===void 0)return;r.delete(i)}else{if(U===x)return;r.set(i,x)}e={...e,actionsRevision:e.actionsRevision+1},s()},clearActions(i,x){r.get(i)===x&&(r.delete(i),e={...e,actionsRevision:e.actionsRevision+1},s())},actionsFor(i){return r.get(i)}}}function ye(e){return typeof e=="string"?e.replace(/\r\n?/gu,`
`):""}function _e(e){return e>=55296&&e<=56319}function Rt(e){return e>=56320&&e<=57343}function ve(e,t=Te){let r=ye(e),s=Number.isFinite(t)?Math.max(0,Math.trunc(t)):Te;if(r.length<=s)return r;let i=s;return i>0&&_e(r.charCodeAt(i-1))&&(i-=1),r.slice(0,i)}function Ct(e,t){let r=Math.max(0,Math.min(e.length,t)),s=Math.max(0,r-Oe);return s>0&&s<r&&Rt(e.charCodeAt(s))&&(s+=1),e.slice(s,r)}function St(e,t){let r=Math.max(0,Math.min(e.length,t)),s=Math.min(e.length,r+Oe);return s>r&&s<e.length&&_e(e.charCodeAt(s-1))&&(s-=1),e.slice(r,s)}function It(e){let t=ye(e).replace(/\s+/gu," ").trim(),r=ve(t,mt);return r.length<t.length?`${r}…`:r}function Pe(e,t){if(!Number.isFinite(t)||t<0)return null;for(let r=0;r<e.length;r+=1){let s=e[r];if(!(t>s.end))return t<s.start?null:{index:r,offset:t-s.start}}return null}function Be(e){if(!e||typeof e!="object")return null;let t=ye(e.selectedText);if(t.trim()==="")return null;let r=Number.isFinite(e.limit)?Math.max(1,Math.trunc(e.limit)):Te,s=[],i=0;for(let u of Array.isArray(e.paragraphs)?e.paragraphs:[]){if(!u||typeof u.blockId!="string"||typeof u.text!="string")continue;let h=ye(u.text),T=i,D=T+h.length;s.push({blockId:u.blockId,text:h,start:T,end:D}),i=D+1}let x=new Map;for(let u=0;u<s.length;u+=1)x.has(s[u].blockId)||x.set(s[u].blockId,u);let U=u=>{if(!u||typeof u!="object"||typeof u.blockId!="string"||typeof u.offset!="number"||!Number.isFinite(u.offset))return null;let h=x.get(u.blockId);if(h===void 0)return null;let T=s[h],D=Math.max(0,Math.min(T.text.length,Math.trunc(u.offset)));return{index:h,offset:D,position:T.start+D}},$=U(e.range&&e.range.anchor),w=U(e.range&&e.range.head),d=e.range&&e.range.scope,p=d==null||d.kind==="body",j=$!==null&&w!==null,v=j?Math.min($.position,w.position):null,I=j?Math.max($.position,w.position):null,b=null;if(j&&p&&I>v){let h=s.map(T=>T.text).join(`
`).slice(v,I);if(h===t){let T=ve(h,r);b={begin:v,end:v+T.length,text:T}}}let q=b?b.text:ve(t,r),c=q.length<t.length,R=b?b.begin:v,H=b?b.end:I,Q=R===null?null:Pe(s,R),F=H===null?null:Pe(s,H),G=Q===null?"":Ct(s[Q.index].text,Q.offset),Y=F===null||!b&&c?"":St(s[F.index].text,F.offset),C;if(b){C=[];for(let u=0;u<s.length;u+=1){let h=s[u],T=Math.max(b.begin,h.start),D=Math.min(b.end,h.end);T<D?C.push({block_id:h.blockId,flattened_index:u,start:T-h.start,end:D-h.start}):h.start===h.end&&h.start>b.begin&&h.start<b.end&&C.push({block_id:h.blockId,flattened_index:u,start:0,end:0})}}let O=typeof e.fileId=="string"?e.fileId:"";return{payload:{format:ht,type:"local",path:typeof e.path=="string"?e.path:"",file_id:O,...typeof e.fileVersion=="string"&&e.fileVersion!==""?{file_version:e.fileVersion}:{},source:"doc",timestamp:typeof e.timestamp=="number"?e.timestamp:Date.now(),...b===null?{}:{rangeId:`${O}#doc!${b.begin}-${b.end}`,ranges:[{begin:b.begin,end:b.end,length:b.text.length}],...C&&C.length>0?{paragraphs:C}:{},coordinate:{...bt}},dirty:e.dirty===!0,truncated:c,...c?{full_length:t.length}:{},context_before:G,context_after:Y,text:q},text:q,originalLength:t.length,truncated:c,excerpt:It(q)}}function Ue(e,t){if(!e)return!1;let r=String(t&&t.text||"").trim();if(r==="")return!1;try{let s=()=>{try{return typeof e.captureInsertion=="function"?e.captureInsertion():null}catch{return null}},i=d=>{if(!d)return null;let p=typeof d.end=="number"?d.end:d.start;return typeof p!="number"?d:{...d,start:p,end:p}},x=d=>{if(typeof e.insertText!="function")return!1;for(let p=0;p<2;p+=1){let j=i(s());if(!j)return!1;if(e.insertText(d,j)!==!1)return!0}return!1};(()=>{let d=s();return!!(d&&(typeof d.start=="number"&&d.start>0||typeof d.start=="number"&&typeof d.end=="number"&&d.end>d.start))})()&&x(`
`);let $=!1;if(typeof e.insertQuote=="function")try{$=e.insertQuote(r,t&&t.summary)!==!1}catch(d){console.error("[dsh-simple-office] insertQuote failed",d),$=!1}if($)return!0;let w=r.split(`
`).map(d=>d?`> ${d}`:">").join(`
`);return x(w)}catch(s){return console.error("[dsh-simple-office] adding the quote failed",s),!1}}function $e(e){let t=typeof e=="string"?e:"";return t===""||/[\u0000-\u001f\u007f-\u009f"]/u.test(t)?null:/\s/u.test(t)?`@"${t}"`:`@${t}`}function Ke(e,t){if(!e||typeof e!="object")return"";let r=typeof t=="string"&&t!==""?t:"Document selection",s=[],i=$e(e.path);return i!==null&&s.push(i,""),s.push(`[${r}]`,JSON.stringify(e,null,2)),s.join(`
`)}function qe(e,t){if(!e||typeof e!="object"||!e.payload||typeof e.payload!="object")return null;let r=typeof t?.comment=="string"?t.comment.trim():"";if(r==="")return null;let s=typeof t?.label=="string"&&t.label!==""?t.label:"Document selection",i=typeof t?.title=="string"&&t.title!==""?t.title:"document.docx",x=typeof t?.truncatedLabel=="string"?t.truncatedLabel.trim():"",U={...e.payload,comment:r},$=`${typeof e.excerpt=="string"?e.excerpt:""}${e.truncated&&x!==""?` ${x}`:""}`;return{payload:U,summary:{label:s,title:i,detail:$,body:r},text:Ke(U,s)}}function Ve(e){if(!e||e.key!=="Enter"||e.shiftKey||e.ctrlKey||e.altKey||e.metaKey)return!1;let t=e.nativeEvent??e;return!(t?.isComposing===!0||e.isComposing===!0||t?.keyCode===229||e.keyCode===229)}var Tt="m14.88.28.35 1.07a2.2 2.2 0 0 0 1.4 1.4l1.07.35h.02a.42.42 0 0 1 0 .8l-1.07.35a2.2 2.2 0 0 0-1.4 1.4l-.35 1.07a.42.42 0 0 1-.8 0l-.35-1.07a2.2 2.2 0 0 0-1.4-1.4l-1.07-.35a.42.42 0 0 1 0-.8l1.07-.35a2.2 2.2 0 0 0 1.38-1.4l.35-1.07a.42.42 0 0 1 .8 0m4.9 7.93-.76-.25a1.6 1.6 0 0 1-1-1l-.25-.76a.3.3 0 0 0-.57 0l-.25.77a1.6 1.6 0 0 1-.98 1l-.77.24a.3.3 0 0 0 0 .57l.77.25a1.6 1.6 0 0 1 1 1l.24.77a.3.3 0 0 0 .58 0l.24-.77a1.6 1.6 0 0 1 1-1l.77-.24a.3.3 0 0 0 0-.57zM17.5 12q-.4 0-.73-.22a7 7 0 0 1-10.2 4.33l-.08-.04-.1-.02h-.18l-3.02.76.75-3.02.02-.1a.5.5 0 0 0-.07-.27A7 7 0 0 1 10.1 3a1.4 1.4 0 0 1 .86-.85l.22-.07A8 8 0 0 0 2 10v.35l.03.38q.15 1.53.83 2.89l.06.12-.9 3.64-.02.08v.08c.03.3.31.52.62.45l3.65-.91.12.06a8 8 0 0 0 11.37-5.16z",Et="M3.37 10.17a.5.5 0 0 0-.74.66l4 4.5c.19.22.52.23.72.02l10.5-10.5a.5.5 0 0 0-.7-.7L7.02 14.27z",Nt="m4.09 4.22.06-.07a.5.5 0 0 1 .63-.06l.07.06L10 9.29l5.15-5.14a.5.5 0 0 1 .63-.06l.07.06c.18.17.2.44.06.63l-.06.07L10.71 10l5.14 5.15c.18.17.2.44.06.63l-.06.07a.5.5 0 0 1-.63.06l-.07-.06L10 10.71l-5.15 5.14a.5.5 0 0 1-.63.06l-.07-.06a.5.5 0 0 1-.06-.63l.06-.07L9.29 10 4.15 4.85a.5.5 0 0 1-.06-.63l.06-.07z";function Ne({className:e,children:t}){return(0,o.jsx)("svg",{className:e,viewBox:"0 0 20 20",fill:"currentColor","aria-hidden":"true",focusable:"false",children:t})}function je({className:e}){return(0,o.jsx)(Ne,{className:e,children:(0,o.jsx)("path",{d:Tt})})}function xe(e){return e instanceof Error?e.message:typeof e=="string"?e:e&&typeof e.message=="string"?e.message:""}var Ae=class extends l.Component{constructor(t){super(t),this.state={error:null}}static getDerivedStateFromError(t){return{error:t}}componentDidCatch(t){console.error("[dsh-simple-office] DOCX view crashed",t)}render(){return this.state.error!==null?this.props.fallback(this.state.error):this.props.children}};function He({label:e}){return(0,o.jsxs)("div",{className:"dsh-simple-office-state",role:"status","aria-live":"polite",children:[(0,o.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}),(0,o.jsx)("span",{children:e})]})}function Ie({title:e,hint:t,detail:r,actionLabel:s,onAction:i}){return(0,o.jsxs)("div",{className:"dsh-simple-office-state",role:"alert",children:[(0,o.jsx)("div",{className:"dsh-simple-office-state-title",children:e}),t?(0,o.jsx)("p",{className:"dsh-simple-office-hint",children:t}):null,r?(0,o.jsx)("code",{className:"dsh-simple-office-detail",children:r}):null,i&&s?(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:i,children:s}):null]})}function At(e){e.effect(()=>e.locale.register(be,{zh:me,en:ge}),"dsh-simple-office: dictionaries");let t=e.locale.bind(be);e.effect(()=>e.documentPreviews.register({id:Me,extensions:["docx"],binaryExtensions:["docx"],priority:"extension",title:()=>t("renderer.title"),loading:"renderer",wrap:!1}),"dsh-simple-office: docx preview definition");let r={subscribe:w=>e.on("theme/change",()=>{w()}),get:()=>e.theme.getTheme().active.colorScheme==="dark"?"dark":"light"},s={subscribe:w=>e.on("locale/change",()=>{w()}),get:()=>e.locale.getLocale().active},i=kt();function x(w){let{resourceAddress:d,content:p,t:j}=w,v=w.useTabInfo(),I=v.tab.signal,b=l.useSyncExternalStore(r.subscribe,r.get,r.get),q=l.useSyncExternalStore(s.subscribe,s.get,s.get),c=l.useMemo(()=>typeof j=="function"?j:a=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?me:ge)[a]??a,[j]),R=l.useMemo(()=>fe(d),[d]),H=l.useId(),Q=l.useRef({});Q.current={owner:H,sessionId:w.sessionId??(R===null?null:R.sessionId),visible:v.tab.visible,filePath:R===null?"document.docx":R.path,fileName:R===null?"document.docx":R.path.split("/").pop()||R.path};let F=p&&p.kind==="renderer"?p:null,G=F===null?-1:F.revision,Y=p?p.kind:"none",[C,O]=l.useState({phase:"loading",bytes:null,error:"",problem:""}),z=l.useRef(C);z.current=C;let[u,h]=l.useState({phase:"loading",Component:null,error:"",retryable:!1}),[T,D]=l.useState(0),[Z,ee]=l.useState(!1),V=l.useRef(!1),[K,te]=l.useState(!1),_=l.useRef(!1),[se,n]=l.useState(""),[B,m]=l.useState(!1),[P,X]=l.useState(!1),L=l.useRef(!1);L.current=P;let y=l.useRef(F);y.current=F;let N=l.useRef(null),oe=l.useRef(null),ie=l.useRef(void 0),le=l.useRef(null),de=l.useRef(null),Fe=l.useRef({key:null,id:null}),We=l.useCallback(a=>{let f=Q.current;if(!a||!f.visible||!f.sessionId){i.clearSelection(f.owner);return}let A="",k=null,g=null;try{g=typeof a.getSelectionRange=="function"?a.getSelectionRange():null;let W=g!==null&&g.anchor.blockId===g.head.blockId&&g.anchor.offset===g.head.offset;if(!g||W){i.clearSelection(f.owner);return}A=typeof a.query=="function"?a.query({type:"selectedText"}):"",k=typeof a.getCaretRect=="function"?a.getCaretRect():null}catch(W){console.error("[dsh-simple-office] reading the selection failed",W),i.clearSelection(f.owner);return}let S=typeof A=="string"?A:"";if(S.trim()===""||!k){i.clearSelection(f.owner);return}let ke={anchor:{blockId:g.anchor.blockId,offset:g.anchor.offset},head:{blockId:g.head.blockId,offset:g.head.offset},...g.scope?{scope:{...g.scope}}:{}},ae=f.owner,E=f.sessionId,J=f.filePath,re=f.fileName,Re=`${E??""}\0${J}`,Ce=typeof a.retainSelection=="function"?()=>{try{return a.retainSelection()}catch(W){return console.error("[dsh-simple-office] retaining the selection failed",W),null}}:null,tt=typeof a.releaseSelection=="function"?W=>{try{a.releaseSelection(W)}catch(M){console.error("[dsh-simple-office] releasing the selection failed",M)}}:null,ot=()=>{let W=[];try{let M=typeof a.getParagraphs=="function"?a.getParagraphs():[];Array.isArray(M)&&(W=M.map(pe=>({blockId:pe&&pe.blockId,text:pe&&pe.text})))}catch(M){console.error("[dsh-simple-office] reading the paragraph model failed",M)}try{let M=Fe.current;return(M.key!==Re||typeof M.id!="string"||M.id==="")&&(M={key:Re,id:wt()},Fe.current=M),Be({paragraphs:W,range:ke,selectedText:S,path:de.current||J,fileId:M.id,fileVersion:ie.current,dirty:V.current,timestamp:Date.now()})}catch(M){return console.error("[dsh-simple-office] building the selection reference failed",M),null}};i.setSelection({owner:ae,sessionId:E,filePath:J,fileName:re,rect:{x:k.x,y:k.y,width:k.width,height:k.height,top:k.top,right:k.right,bottom:k.bottom,left:k.left},retain:Ce,release:tt,prepare:ot})},[]);l.useEffect(()=>{let a=!0;return h({phase:"loading",Component:null,error:"",retryable:!1}),yt().then(f=>{if(!a)return;let A=f&&f.DocxEditorBody;if(typeof A!="function"){h({phase:"error",Component:null,retryable:!1,error:"client.docx.js did not export DocxEditorBody"});return}h({phase:"ready",Component:A,error:"",retryable:!1})},f=>{a&&h({phase:"error",Component:null,error:xe(f),retryable:!0})}),()=>{a=!1}},[T]),l.useEffect(()=>{if(F===null)return;let a=le.current===d;if(z.current.phase==="ready"&&a){if(_.current){N.current=F;return}if(V.current){N.current=F,m(!0);return}}let f=!0,A=new AbortController,k=()=>{A.abort()};I.aborted?k():I.addEventListener("abort",k,{once:!0}),V.current=!1,_.current=!1,L.current=!1,N.current=null,oe.current=null,ie.current=void 0,de.current=null,ee(!1),te(!1),m(!1),n(""),X(!1),O({phase:"loading",bytes:null,error:"",problem:""}),i.clearSelection(H);let g=fe(d);return g===null?(y.current&&y.current.failed(),le.current=d,O({phase:"error",bytes:null,error:"",problem:"address"})):e.remote.workspaceFiles.readBytes(g.sessionId,Ee(g),{},A.signal).then(S=>{!f||A.signal.aborted||(S.ok?(ie.current=S.value.version,de.current=typeof S.value.absolutePath=="string"?S.value.absolutePath:null,le.current=d,N.current=null,y.current&&y.current.loaded(S.value.version),O({phase:"ready",bytes:S.value.data,error:"",problem:""})):(y.current&&y.current.failed(),le.current=d,O({phase:"error",bytes:null,error:xe(S.error&&S.error.message),problem:"read"})))},S=>{!f||A.signal.aborted||(y.current&&y.current.failed(),le.current=d,O({phase:"error",bytes:null,error:xe(S),problem:"read"}))}),()=>{f=!1,A.abort(),I.removeEventListener("abort",k)}},[Y,G,d,I,H]),l.useEffect(()=>()=>{i.clearSelection(H)},[C.phase,u.phase,v.tab.visible,H,i]),l.useEffect(()=>{if(!Z||typeof window>"u")return;let a=f=>{f.preventDefault(),f.returnValue=""};return window.addEventListener("beforeunload",a),()=>window.removeEventListener("beforeunload",a)},[Z]);let Qe=l.useCallback(a=>{oe.current=a},[]),Ge=l.useCallback(a=>{a&&a.source||(V.current||(V.current=!0,ee(!0)),n(""))},[]),ue=()=>{_.current||L.current||(V.current=!1,oe.current=null,ie.current=void 0,de.current=null,N.current=null,ee(!1),m(!1),n(""),O({phase:"loading",bytes:null,error:"",problem:""}),i.clearSelection(H),y.current&&y.current.reload())},Xe=()=>{if(_.current||L.current)return;let a=fe(d);if(a===null){n(c("docx.badAddress"));return}L.current=!0,X(!0),e.remote.workspaceFiles.stat(a.sessionId,Ee(a),I).then(f=>{if(!I.aborted){if(L.current=!1,X(!1),!f.ok){console.error("[dsh-simple-office] could not read the external file version",f.error),n(c("docx.versionUnavailable"));return}ie.current=f.value.version,typeof f.value.absolutePath=="string"&&(de.current=f.value.absolutePath),N.current=null,y.current&&y.current.loaded(f.value.version),m(!1),n("")}},f=>{I.aborted||(L.current=!1,X(!1),console.error("[dsh-simple-office] could not read the external file version",f),n(c("docx.versionUnavailable")))})};async function we(){if(!V.current||_.current||L.current||B)return;let a=oe.current,f=fe(d),A=ie.current;if(!a||typeof a.save!="function"){n(c("docx.editorNotReady"));return}if(f===null){n(c("docx.badAddress"));return}if(f.hostId!==void 0){n(c("docx.saveRemoteUnsupported"));return}if(typeof A!="string"||A===""){n(c("docx.versionUnavailable"));return}let k=null;try{k=typeof a.getDocumentHandle=="function"?a.getDocumentHandle():null}catch{k=null}_.current=!0,te(!0),n("");let g="";try{let S=await a.save();if(!(S instanceof ArrayBuffer)||S.byteLength===0)throw new Error("the editor returned no DOCX bytes");let ke=new URLSearchParams({sessionId:f.sessionId,path:f.path,expectedVersion:A}),ae=await fetch(`${pt}?${ke.toString()}`,{method:"POST",headers:{"content-type":"application/octet-stream"},body:S,signal:I}),E=null;try{E=await ae.json()}catch{E=null}if(!ae.ok||!E||E.ok!==!0){if(g=E&&typeof E.code=="string"?E.code:"",g!=="stale")if(g==="sandbox"||g==="permission")n(c("docx.saveDenied"));else if(g==="not-found")n(c("docx.fileMissing"));else{let Ce=E&&typeof E.message=="string"&&E.message!==""?E.message:`HTTP ${ae.status}`;n(`${c("docx.saveFailed")} (${Ce})`)}console.error("[dsh-simple-office] save failed",{status:ae.status,code:g,message:E&&E.message});return}let J=E.version;if(typeof J!="string"||J==="")throw new Error("the save response did not include a new file version");ie.current=J,N.current=null,y.current&&y.current.loaded(J);let re=null;try{re=oe.current&&typeof oe.current.getDocumentHandle=="function"?oe.current.getDocumentHandle():null}catch{re=null}k!==null&&re!==null&&k.loadId===re.loadId&&k.revision===re.revision&&(V.current=!1,ee(!1)),n("")}catch(S){if(I.aborted)return;g===""&&(console.error("[dsh-simple-office] save request failed",S),n(c("docx.saveFailed")))}finally{_.current=!1,I.aborted||(te(!1),(g==="stale"||N.current!==null)&&(N.current=null,m(!0)))}}let Je=a=>{!(a.ctrlKey||a.metaKey)||a.altKey||a.shiftKey||a.key.toLowerCase()==="s"&&(a.preventDefault(),a.stopPropagation(),we())},De=Z&&!K&&!P&&!B,Ye=()=>{we()},ne;if(C.phase==="error"){let a=C.problem==="address";ne=(0,o.jsx)(Ie,{title:c(a?"docx.badAddressTitle":"docx.readFailedTitle"),hint:c(a?"docx.badAddressHint":"docx.readFailedHint"),detail:C.error,actionLabel:a?void 0:c("docx.retry"),onAction:a?void 0:ue})}else if(C.phase==="loading")ne=(0,o.jsx)(He,{label:c("docx.loading")});else if(u.phase==="error")ne=(0,o.jsx)(Ie,{title:c("docx.editorFailedTitle"),hint:c("docx.editorFailedHint"),detail:u.error,actionLabel:u.retryable?c("docx.retry"):void 0,onAction:u.retryable?()=>{D(a=>a+1)}:void 0});else if(u.phase==="loading")ne=(0,o.jsx)(He,{label:c("docx.loadingEditor")});else{let a=u.Component;ne=(0,o.jsx)(Ae,{fallback:f=>(0,o.jsx)(Ie,{title:c("docx.crashedTitle"),hint:c("docx.crashedHint"),detail:xe(f),actionLabel:c("docx.retry"),onAction:ue}),children:(0,o.jsx)(a,{bytes:C.bytes,colorMode:b,locale:q,onReady:Qe,onChange:Ge,onSelectionChange:We,onSave:Ye,canSave:De})},d)}let Ze=C.phase==="ready"&&u.phase==="ready",et=!De;return(0,o.jsxs)("div",{className:"dsh-simple-office-root",onKeyDownCapture:Je,onScrollCapture:()=>{i.clearSelection(H)},children:[(0,o.jsx)("style",{"data-dsh-simple-office":"shell",children:Se}),Ze?(0,o.jsxs)("div",{className:"dsh-simple-office-bar",children:[(0,o.jsxs)("div",{className:"dsh-simple-office-status",children:[(0,o.jsx)("span",{className:"dsh-simple-office-dot","data-dirty":Z?"true":void 0,"data-saving":K?"true":void 0,"aria-hidden":"true"}),(0,o.jsx)("span",{children:c(K?"docx.saving":Z?"docx.unsaved":"docx.saved")})]}),(0,o.jsxs)("div",{className:"dsh-simple-office-bar-actions",children:[(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-icon-button",title:c("docx.refresh"),"aria-label":c("docx.refresh"),onClick:ue,disabled:K||P,children:(0,o.jsxs)("svg",{viewBox:"0 0 24 24",width:"16",height:"16",fill:"none",stroke:"currentColor",strokeWidth:"1.8",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,o.jsx)("path",{d:"M20 11a8 8 0 0 0-13.7-5.7L4 8"}),(0,o.jsx)("path",{d:"M4 4v4h4"}),(0,o.jsx)("path",{d:"M4 13a8 8 0 0 0 13.7 5.7L20 16"}),(0,o.jsx)("path",{d:"M20 20v-4h-4"})]})}),(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-icon-button is-save",title:c(K?"docx.saving":"docx.save"),"aria-label":c(K?"docx.saving":"docx.save"),disabled:et,"aria-keyshortcuts":"Control+S Meta+S",onClick:()=>{we()},children:K?(0,o.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}):(0,o.jsxs)("svg",{viewBox:"0 0 24 24",width:"16",height:"16",fill:"none",stroke:"currentColor",strokeWidth:"1.8",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,o.jsx)("path",{d:"M5 3h11l3 3v15H5z"}),(0,o.jsx)("path",{d:"M8 3v6h7V3"}),(0,o.jsx)("rect",{x:"8",y:"13",width:"8",height:"8",rx:"1"})]})})]})]}):null,B?(0,o.jsxs)("div",{className:"dsh-simple-office-conflict",role:"alert",children:[(0,o.jsx)("div",{className:"dsh-simple-office-conflict-title",children:c("docx.externalChangeTitle")}),(0,o.jsx)("p",{className:"dsh-simple-office-conflict-hint",children:c("docx.externalChangeHint")}),(0,o.jsxs)("div",{className:"dsh-simple-office-conflict-actions",children:[(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:ue,disabled:K||P,children:c("docx.reloadDiscard")}),(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:Xe,disabled:K||P,children:c(P?"docx.conflictBusy":"docx.keepMine")})]})]}):null,se?(0,o.jsx)("div",{className:"dsh-simple-office-save-error",role:"alert",children:se}):null,ne]})}function U(w){let d=w.sessionId,p=w.inputActions;return l.useEffect(()=>{if(!(!d||!p))return i.setActions(d,p),()=>{i.clearActions(d,p)}},[d,p]),null}function $(w){let d=l.useSyncExternalStore(i.subscribe,i.getSnapshot,i.getSnapshot),p=typeof w.t=="function"?w.t:n=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?me:ge)[n]??n,j=typeof w.useDocumentPortal=="function"?w.useDocumentPortal():null,[v,I]=l.useState(null),[b,q]=l.useState(""),[c,R]=l.useState(""),H=l.useRef(null),Q=l.useRef(null),F=l.useRef(null),G=l.useRef(!1),Y=l.useRef(null),C=l.useId(),O=l.useId(),z=d.selection,u=z===null?void 0:i.actionsFor(z.sessionId),h=l.useCallback(()=>{let n=Y.current;Y.current=null,n&&typeof n.selection.release=="function"&&n.selection.release(n.pin)},[]);l.useEffect(()=>()=>{h()},[h]),l.useEffect(()=>{if(!v)return;F.current=typeof document>"u"?null:document.activeElement;let n=typeof requestAnimationFrame=="function"?requestAnimationFrame(()=>{Q.current?.focus()}):null;return()=>{n!==null&&typeof cancelAnimationFrame=="function"&&cancelAnimationFrame(n)}},[v]),l.useEffect(()=>{if(v||!G.current)return;G.current=!1;let n=F.current;F.current=null,n&&n.isConnected&&typeof n.focus=="function"&&n.focus()},[v]);let T=()=>{if(!z||!u)return;h();let n=typeof z.retain=="function"?z.retain():null;Y.current=n==null?null:{selection:z,pin:n},q(""),R(""),G.current=!1,I(z)},D=n=>{h(),G.current=n,R(""),I(null)},Z=()=>{if(!v)return;let n=i.actionsFor(v.sessionId);if(!n){R(p("ai.composerUnavailable"));return}let B=b.trim();if(B==="")return;let m=null;try{m=typeof v.prepare=="function"?v.prepare():null}catch(L){console.error("[dsh-simple-office] preparing the selection reference failed",L)}if(!m||!m.payload){R(p("ai.insertFailed"));return}let P=qe(m,{comment:B,label:p("ai.selectionLabel"),title:v.fileName||v.filePath||"document.docx",truncatedLabel:p("ai.selectionTruncated")});if(P===null){R(p("ai.insertFailed"));return}if(!Ue(n,{text:P.text,summary:P.summary})){R(p("ai.insertFailed"));return}h(),i.clearSelection(v.owner),G.current=!1,I(null),q(""),R("")},ee=()=>{Z()},V=n=>{Ve(n)&&(n.preventDefault(),ee())},K=n=>{if(n.key==="Escape"){n.preventDefault(),n.stopPropagation(),D(!0);return}if(n.key!=="Tab")return;let B=H.current;if(!B)return;let m=Array.from(B.querySelectorAll("button:not([disabled]), textarea:not([disabled])")).filter(N=>N instanceof HTMLElement);if(m.length===0){n.preventDefault();return}let P=m[0],X=m[m.length-1],L=typeof document>"u"?null:document.activeElement,y=L===null?-1:m.indexOf(L);n.shiftKey?y<=0&&(n.preventDefault(),X.focus()):(y===-1||y===m.length-1)&&(n.preventDefault(),P.focus())},te=null;if(z&&u&&z.rect){let n=typeof window>"u"?1024:window.innerWidth,B=typeof window>"u"?768:window.innerHeight,m=z.rect,P=typeof m.right=="number"?m.right:m.x+(m.width||0),X=typeof m.bottom=="number"?m.bottom:m.y+(m.height||0),L=Math.min(Math.max(8,P+4),Math.max(8,n-76)),y=X+6;y+30>B-8&&(y=Math.max(8,m.y-36)),te=(0,o.jsxs)("button",{type:"button",className:"dsh-simple-office-ai-button",style:{left:`${L}px`,top:`${y}px`},"aria-label":p("ai.buttonAria"),"aria-haspopup":"dialog",onPointerDown:N=>{N.pointerType==="mouse"&&N.preventDefault()},onMouseDown:N=>{N.preventDefault()},onClick:T,children:[(0,o.jsx)(je,{className:"dsh-simple-office-ai-icon"}),p("ai.buttonLabel")]})}let _=null;if(v&&(_=(0,o.jsxs)("div",{ref:H,className:"dsh-simple-office-ai-layer",role:"presentation",onKeyDownCapture:K,children:[(0,o.jsx)("div",{className:"dsh-simple-office-ai-mask","aria-hidden":"true",onMouseDown:n=>{n.target===n.currentTarget&&D(!0)}}),(0,o.jsxs)("div",{className:"dsh-simple-office-ai-dialog",role:"dialog","aria-modal":"true","aria-labelledby":C,tabIndex:-1,children:[(0,o.jsxs)("div",{className:"dsh-simple-office-ai-header",children:[(0,o.jsxs)("div",{className:"dsh-simple-office-ai-heading",children:[(0,o.jsx)("span",{className:"dsh-simple-office-ai-badge","aria-hidden":"true",children:(0,o.jsx)(je,{className:"dsh-simple-office-ai-badge-icon"})}),(0,o.jsx)("h2",{id:C,className:"dsh-simple-office-ai-title",children:p("ai.dialogTitle")})]}),(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-ai-close","aria-label":p("ai.dialogClose"),onClick:()=>D(!0),children:(0,o.jsx)(Ne,{className:"dsh-simple-office-ai-close-icon",children:(0,o.jsx)("path",{d:Nt})})})]}),(0,o.jsx)("textarea",{ref:Q,className:"dsh-simple-office-ai-textarea",rows:4,"aria-label":p("ai.instructionPlaceholder"),"aria-describedby":O,value:b,placeholder:p("ai.instructionPlaceholder"),enterKeyHint:"done",onKeyDown:V,onChange:n=>{q(n.target.value),c!==""&&R("")}}),c!==""?(0,o.jsx)("p",{className:"dsh-simple-office-ai-error",role:"alert",children:c}):null,(0,o.jsxs)("div",{className:"dsh-simple-office-ai-footer",children:[(0,o.jsx)("p",{id:O,className:"dsh-simple-office-ai-shortcuts",children:p("ai.keyboardHint")}),(0,o.jsxs)("div",{className:"dsh-simple-office-ai-actions",children:[(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:()=>D(!0),children:p("ai.cancel")}),(0,o.jsxs)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:ee,disabled:b.trim()==="",children:[(0,o.jsx)(Ne,{className:"dsh-simple-office-ai-button-icon",children:(0,o.jsx)("path",{d:Et})}),p("ai.confirm")]})]})]})]})]})),te===null&&_===null)return null;let se=_===null?null:(0,o.jsxs)(o.Fragment,{children:[(0,o.jsx)("style",{"data-dsh-simple-office":"overlay",children:Se}),_]});return(0,o.jsxs)(o.Fragment,{children:[te,se===null?null:j===null?se:(0,o.jsx)(j,{children:se})]})}e.effect(()=>e.slots.inject("sidebar.right.tab.document",()=>e.slots.register({name:"sidebar.right.tab.document",key:Me,locale:be},x)),"dsh-simple-office: docx preview body"),e.effect(()=>e.slots.inject("conversation.composer.dock",()=>e.slots.register({name:"conversation.composer.dock",id:"dsh-simple-office.composer-actions",order:900},U)),"dsh-simple-office: composer actions bridge"),e.effect(()=>e.slots.inject("shell.overlay",()=>e.slots.register({name:"shell.overlay",id:"dsh-simple-office.ai",order:100,locale:be},$)),"dsh-simple-office: AI selection overlay")}

return module.exports;}});
