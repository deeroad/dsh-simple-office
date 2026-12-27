window.__ModuleLoader__.load({id:"dsh-simple-office",factory:require=>{var module={exports:{}};var exports=module.exports;var ot=Object.create;var he=Object.defineProperty;var it=Object.getOwnPropertyDescriptor;var rt=Object.getOwnPropertyNames;var st=Object.getPrototypeOf,nt=Object.prototype.hasOwnProperty;var at=(e,t)=>{for(var s in t)he(e,s,{get:t[s],enumerable:!0})},De=(e,t,s,r)=>{if(t&&typeof t=="object"||typeof t=="function")for(let i of rt(t))!nt.call(e,i)&&i!==s&&he(e,i,{get:()=>t[i],enumerable:!(r=it(t,i))||r.enumerable});return e};var lt=(e,t,s)=>(s=e!=null?ot(st(e)):{},De(t||!e||!e.__esModule?he(s,"default",{value:e,enumerable:!0}):s,e)),dt=e=>De(he({},"__esModule",{value:!0}),e);var Nt={};at(Nt,{appendQuoteToComposer:()=>Be,apply:()=>Et,buildSelectionReference:()=>_e,composeSelectionQuote:()=>Ke,formatFileMentionForPath:()=>Ue,formatSelectionQuote:()=>$e,inject:()=>bt,isConfirmEnter:()=>qe,parseSessionFileAddress:()=>fe,truncateSelectionText:()=>ve});module.exports=dt(Nt);var l=lt(require("react"),1);var Se=`.dsh-simple-office-root {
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
`;var me={"renderer.title":"Simple Office","docx.loading":"正在打开文档…","docx.loadingEditor":"正在加载编辑器…","docx.readFailedTitle":"无法读取文档","docx.readFailedHint":"请检查文件是否仍然存在且可读取，然后重试。","docx.editorFailedTitle":"无法加载文档编辑器","docx.editorFailedHint":"文档内容已读取，但编辑器模块加载失败。请重试或刷新页面。","docx.badAddressTitle":"无法打开这个文档","docx.badAddressHint":"当前标签页没有指向本会话中的文件。","docx.badAddress":"无法识别当前会话中的文档地址。","docx.crashedTitle":"文档视图出现异常","docx.crashedHint":"请尝试重新加载文档；如果持续失败，文件可能包含暂不支持的格式。","docx.retry":"重试","docx.save":"保存","docx.refresh":"重新加载文档","docx.saving":"保存中…","docx.saved":"已保存","docx.unsaved":"未保存","docx.saveDenied":"当前会话没有写入这个文件的权限。","docx.fileMissing":"文件已不存在，无法保存。","docx.saveFailed":"保存失败，请重试。","docx.editorNotReady":"编辑器尚未准备好，请稍后再试。","docx.versionUnavailable":"无法获取当前文件版本，请重新打开文档后再试。","docx.externalChangeTitle":"文件已在外部修改","docx.externalChangeHint":"你还有未保存的修改。重新加载会丢弃这些修改；保留我的修改后，下次保存会覆盖磁盘上的版本。","docx.reloadDiscard":"重新加载（丢弃修改）","docx.keepMine":"保留我的修改","docx.conflictBusy":"正在处理…","ai.buttonLabel":"AI编辑","ai.buttonAria":"引用选中的文字并请 AI 编辑","ai.dialogTitle":"AI编辑","ai.dialogClose":"关闭","ai.selectionLabel":"文档选区","ai.selectionTruncated":"（选区已截断）","ai.instructionPlaceholder":"说说你想怎么修改","ai.keyboardHint":"Enter 确定 · Shift+Enter 换行","ai.confirm":"确定","ai.cancel":"取消","ai.composerUnavailable":"当前会话的输入框尚未准备好，请稍后再试。","ai.insertFailed":"没能把选区加入输入框，请重试。"},ge={"renderer.title":"Simple Office","docx.loading":"Opening document…","docx.loadingEditor":"Loading the editor…","docx.readFailedTitle":"Couldn't read the document","docx.readFailedHint":"Check that the file still exists and is readable, then try again.","docx.editorFailedTitle":"Couldn't load the document editor","docx.editorFailedHint":"The document was read, but the editor module failed to load. Try again or refresh the page.","docx.badAddressTitle":"Can't open this document","docx.badAddressHint":"This tab doesn't point to a file in the current session.","docx.badAddress":"This document address isn't a file in the current session.","docx.crashedTitle":"The document view stopped","docx.crashedHint":"Try reloading the document. If it keeps failing, the file may use content that is not supported yet.","docx.retry":"Retry","docx.save":"Save","docx.refresh":"Reload document","docx.saving":"Saving…","docx.saved":"Saved","docx.unsaved":"Unsaved changes","docx.saveDenied":"This session can't write to this file.","docx.fileMissing":"The file no longer exists, so it could not be saved.","docx.saveFailed":"Couldn't save. Try again.","docx.editorNotReady":"The editor is not ready yet. Try again in a moment.","docx.versionUnavailable":"The current file version is unavailable. Reopen the document and try again.","docx.externalChangeTitle":"The file changed on disk","docx.externalChangeHint":"You still have unsaved edits. Reloading discards them; keeping your edits means the next save overwrites the version on disk.","docx.reloadDiscard":"Reload (discard edits)","docx.keepMine":"Keep my edits","docx.conflictBusy":"Working…","ai.buttonLabel":"AI Edit","ai.buttonAria":"Quote the selected text and ask AI to edit it","ai.dialogTitle":"AI Edit","ai.dialogClose":"Close","ai.selectionLabel":"Document selection","ai.selectionTruncated":"(selection truncated)","ai.instructionPlaceholder":"Tell me how you want it changed","ai.keyboardHint":"Enter to confirm · Shift+Enter for a new line","ai.confirm":"Confirm","ai.cancel":"Cancel","ai.composerUnavailable":"This session's input box isn't ready yet. Try again in a moment.","ai.insertFailed":"Couldn't add the selection to the input box. Try again."};var o=require("react/jsx-runtime"),be="simpleOffice",Me="dsh-simple-office/docx",ft="./client.docx.js",Le="dsh-resource://file/",ut="api/simple-office/save",Te=8e3,pt="simple-office/selection@1",He=120,ht=180,mt="body paragraphs in document order (including table-cell paragraphs), joined with one LF",gt=Object.freeze({unit:"utf16",projection:mt,range:"[begin,end)"}),bt=["slots","locale","documentPreviews","remote","remote.workspaceFiles","theme"],ce;function xt(){if(ce!==void 0)return ce;let e=Promise.resolve().then(()=>require.async(ft)).catch(t=>{throw ce===e&&(ce=void 0),t});return ce=e,e}function fe(e){try{if(typeof e!="string"||!e.startsWith(Le))return null;let t=e.search(/[?#]/),s=e.slice(Le.length,t===-1?void 0:t).split("/");if(s[0]!=="session")return null;let[r,...i]=s.slice(1);return!r||i.length===0?null:{sessionId:decodeURIComponent(r),path:i.map(decodeURIComponent).join("/")}}catch{return null}}function yt(){try{let e=globalThis.crypto?.randomUUID?.();if(typeof e=="string"&&e!=="")return e}catch{}return`so-${Date.now().toString(36)}-${Math.random().toString(36).slice(2,10)}`}function vt(){let e={selection:null,actionsRevision:0},t=new Set,s=new Map,r=()=>{for(let i of[...t])i()};return{subscribe(i){return t.add(i),()=>{t.delete(i)}},getSnapshot(){return e},setSelection(i){e.selection!==i&&(e={...e,selection:i},r())},clearSelection(i){e.selection!==null&&(i!==void 0&&e.selection.owner!==i||(e={...e,selection:null},r()))},setActions(i,I){let U=s.get(i);if(I===void 0){if(U===void 0)return;s.delete(i)}else{if(U===I)return;s.set(i,I)}e={...e,actionsRevision:e.actionsRevision+1},r()},clearActions(i,I){s.get(i)===I&&(s.delete(i),e={...e,actionsRevision:e.actionsRevision+1},r())},actionsFor(i){return s.get(i)}}}function ye(e){return typeof e=="string"?e.replace(/\r\n?/gu,`
`):""}function Oe(e){return e>=55296&&e<=56319}function wt(e){return e>=56320&&e<=57343}function ve(e,t=Te){let s=ye(e),r=Number.isFinite(t)?Math.max(0,Math.trunc(t)):Te;if(s.length<=r)return s;let i=r;return i>0&&Oe(s.charCodeAt(i-1))&&(i-=1),s.slice(0,i)}function kt(e,t){let s=Math.max(0,Math.min(e.length,t)),r=Math.max(0,s-He);return r>0&&r<s&&wt(e.charCodeAt(r))&&(r+=1),e.slice(r,s)}function Rt(e,t){let s=Math.max(0,Math.min(e.length,t)),r=Math.min(e.length,s+He);return r>s&&r<e.length&&Oe(e.charCodeAt(r-1))&&(r-=1),e.slice(s,r)}function Ct(e){let t=ye(e).replace(/\s+/gu," ").trim(),s=ve(t,ht);return s.length<t.length?`${s}…`:s}function ze(e,t){if(!Number.isFinite(t)||t<0)return null;for(let s=0;s<e.length;s+=1){let r=e[s];if(!(t>r.end))return t<r.start?null:{index:s,offset:t-r.start}}return null}function _e(e){if(!e||typeof e!="object")return null;let t=ye(e.selectedText);if(t.trim()==="")return null;let s=Number.isFinite(e.limit)?Math.max(1,Math.trunc(e.limit)):Te,r=[],i=0;for(let f of Array.isArray(e.paragraphs)?e.paragraphs:[]){if(!f||typeof f.blockId!="string"||typeof f.text!="string")continue;let h=ye(f.text),T=i,D=T+h.length;r.push({blockId:f.blockId,text:h,start:T,end:D}),i=D+1}let I=new Map;for(let f=0;f<r.length;f+=1)I.has(r[f].blockId)||I.set(r[f].blockId,f);let U=f=>{if(!f||typeof f!="object"||typeof f.blockId!="string"||typeof f.offset!="number"||!Number.isFinite(f.offset))return null;let h=I.get(f.blockId);if(h===void 0)return null;let T=r[h],D=Math.max(0,Math.min(T.text.length,Math.trunc(f.offset)));return{index:h,offset:D,position:T.start+D}},$=U(e.range&&e.range.anchor),v=U(e.range&&e.range.head),d=e.range&&e.range.scope,p=d==null||d.kind==="body",j=$!==null&&v!==null,y=j?Math.min($.position,v.position):null,S=j?Math.max($.position,v.position):null,b=null;if(j&&p&&S>y){let h=r.map(T=>T.text).join(`
`).slice(y,S);if(h===t){let T=ve(h,s);b={begin:y,end:y+T.length,text:T}}}let q=b?b.text:ve(t,s),c=q.length<t.length,k=b?b.begin:y,H=b?b.end:S,Q=k===null?null:ze(r,k),F=H===null?null:ze(r,H),G=Q===null?"":kt(r[Q.index].text,Q.offset),Y=F===null||!b&&c?"":Rt(r[F.index].text,F.offset),R;if(b){R=[];for(let f=0;f<r.length;f+=1){let h=r[f],T=Math.max(b.begin,h.start),D=Math.min(b.end,h.end);T<D?R.push({block_id:h.blockId,flattened_index:f,start:T-h.start,end:D-h.start}):h.start===h.end&&h.start>b.begin&&h.start<b.end&&R.push({block_id:h.blockId,flattened_index:f,start:0,end:0})}}let O=typeof e.fileId=="string"?e.fileId:"";return{payload:{format:pt,type:"local",path:typeof e.path=="string"?e.path:"",file_id:O,...typeof e.fileVersion=="string"&&e.fileVersion!==""?{file_version:e.fileVersion}:{},source:"doc",timestamp:typeof e.timestamp=="number"?e.timestamp:Date.now(),...b===null?{}:{rangeId:`${O}#doc!${b.begin}-${b.end}`,ranges:[{begin:b.begin,end:b.end,length:b.text.length}],...R&&R.length>0?{paragraphs:R}:{},coordinate:{...gt}},dirty:e.dirty===!0,truncated:c,...c?{full_length:t.length}:{},context_before:G,context_after:Y,text:q},text:q,originalLength:t.length,truncated:c,excerpt:Ct(q)}}function Be(e,t){if(!e)return!1;let s=String(t&&t.text||"").trim();if(s==="")return!1;try{let r=()=>{try{return typeof e.captureInsertion=="function"?e.captureInsertion():null}catch{return null}},i=d=>{if(!d)return null;let p=typeof d.end=="number"?d.end:d.start;return typeof p!="number"?d:{...d,start:p,end:p}},I=d=>{if(typeof e.insertText!="function")return!1;for(let p=0;p<2;p+=1){let j=i(r());if(!j)return!1;if(e.insertText(d,j)!==!1)return!0}return!1};(()=>{let d=r();return!!(d&&(typeof d.start=="number"&&d.start>0||typeof d.start=="number"&&typeof d.end=="number"&&d.end>d.start))})()&&I(`
`);let $=!1;if(typeof e.insertQuote=="function")try{$=e.insertQuote(s,t&&t.summary)!==!1}catch(d){console.error("[dsh-simple-office] insertQuote failed",d),$=!1}if($)return!0;let v=s.split(`
`).map(d=>d?`> ${d}`:">").join(`
`);return I(v)}catch(r){return console.error("[dsh-simple-office] adding the quote failed",r),!1}}function Ue(e){let t=typeof e=="string"?e:"";return t===""||/[\u0000-\u001f\u007f-\u009f"]/u.test(t)?null:/\s/u.test(t)?`@"${t}"`:`@${t}`}function $e(e,t){if(!e||typeof e!="object")return"";let s=typeof t=="string"&&t!==""?t:"Document selection",r=[],i=Ue(e.path);return i!==null&&r.push(i,""),r.push(`[${s}]`,JSON.stringify(e,null,2)),r.join(`
`)}function Ke(e,t){if(!e||typeof e!="object"||!e.payload||typeof e.payload!="object")return null;let s=typeof t?.comment=="string"?t.comment.trim():"";if(s==="")return null;let r=typeof t?.label=="string"&&t.label!==""?t.label:"Document selection",i=typeof t?.title=="string"&&t.title!==""?t.title:"document.docx",I=typeof t?.truncatedLabel=="string"?t.truncatedLabel.trim():"",U={...e.payload,comment:s},$=`${typeof e.excerpt=="string"?e.excerpt:""}${e.truncated&&I!==""?` ${I}`:""}`;return{payload:U,summary:{label:r,title:i,detail:$,body:s},text:$e(U,r)}}function qe(e){if(!e||e.key!=="Enter"||e.shiftKey||e.ctrlKey||e.altKey||e.metaKey)return!1;let t=e.nativeEvent??e;return!(t?.isComposing===!0||e.isComposing===!0||t?.keyCode===229||e.keyCode===229)}var St="m14.88.28.35 1.07a2.2 2.2 0 0 0 1.4 1.4l1.07.35h.02a.42.42 0 0 1 0 .8l-1.07.35a2.2 2.2 0 0 0-1.4 1.4l-.35 1.07a.42.42 0 0 1-.8 0l-.35-1.07a2.2 2.2 0 0 0-1.4-1.4l-1.07-.35a.42.42 0 0 1 0-.8l1.07-.35a2.2 2.2 0 0 0 1.38-1.4l.35-1.07a.42.42 0 0 1 .8 0m4.9 7.93-.76-.25a1.6 1.6 0 0 1-1-1l-.25-.76a.3.3 0 0 0-.57 0l-.25.77a1.6 1.6 0 0 1-.98 1l-.77.24a.3.3 0 0 0 0 .57l.77.25a1.6 1.6 0 0 1 1 1l.24.77a.3.3 0 0 0 .58 0l.24-.77a1.6 1.6 0 0 1 1-1l.77-.24a.3.3 0 0 0 0-.57zM17.5 12q-.4 0-.73-.22a7 7 0 0 1-10.2 4.33l-.08-.04-.1-.02h-.18l-3.02.76.75-3.02.02-.1a.5.5 0 0 0-.07-.27A7 7 0 0 1 10.1 3a1.4 1.4 0 0 1 .86-.85l.22-.07A8 8 0 0 0 2 10v.35l.03.38q.15 1.53.83 2.89l.06.12-.9 3.64-.02.08v.08c.03.3.31.52.62.45l3.65-.91.12.06a8 8 0 0 0 11.37-5.16z",It="M3.37 10.17a.5.5 0 0 0-.74.66l4 4.5c.19.22.52.23.72.02l10.5-10.5a.5.5 0 0 0-.7-.7L7.02 14.27z",Tt="m4.09 4.22.06-.07a.5.5 0 0 1 .63-.06l.07.06L10 9.29l5.15-5.14a.5.5 0 0 1 .63-.06l.07.06c.18.17.2.44.06.63l-.06.07L10.71 10l5.14 5.15c.18.17.2.44.06.63l-.06.07a.5.5 0 0 1-.63.06l-.07-.06L10 10.71l-5.15 5.14a.5.5 0 0 1-.63.06l-.07-.06a.5.5 0 0 1-.06-.63l.06-.07L9.29 10 4.15 4.85a.5.5 0 0 1-.06-.63l.06-.07z";function Ee({className:e,children:t}){return(0,o.jsx)("svg",{className:e,viewBox:"0 0 20 20",fill:"currentColor","aria-hidden":"true",focusable:"false",children:t})}function Pe({className:e}){return(0,o.jsx)(Ee,{className:e,children:(0,o.jsx)("path",{d:St})})}function xe(e){return e instanceof Error?e.message:typeof e=="string"?e:e&&typeof e.message=="string"?e.message:""}var Ne=class extends l.Component{constructor(t){super(t),this.state={error:null}}static getDerivedStateFromError(t){return{error:t}}componentDidCatch(t){console.error("[dsh-simple-office] DOCX view crashed",t)}render(){return this.state.error!==null?this.props.fallback(this.state.error):this.props.children}};function je({label:e}){return(0,o.jsxs)("div",{className:"dsh-simple-office-state",role:"status","aria-live":"polite",children:[(0,o.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}),(0,o.jsx)("span",{children:e})]})}function Ie({title:e,hint:t,detail:s,actionLabel:r,onAction:i}){return(0,o.jsxs)("div",{className:"dsh-simple-office-state",role:"alert",children:[(0,o.jsx)("div",{className:"dsh-simple-office-state-title",children:e}),t?(0,o.jsx)("p",{className:"dsh-simple-office-hint",children:t}):null,s?(0,o.jsx)("code",{className:"dsh-simple-office-detail",children:s}):null,i&&r?(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:i,children:r}):null]})}function Et(e){e.effect(()=>e.locale.register(be,{zh:me,en:ge}),"dsh-simple-office: dictionaries");let t=e.locale.bind(be);e.effect(()=>e.documentPreviews.register({id:Me,extensions:["docx"],binaryExtensions:["docx"],priority:"extension",title:()=>t("renderer.title"),loading:"renderer",wrap:!1}),"dsh-simple-office: docx preview definition");let s={subscribe:v=>e.on("theme/change",()=>{v()}),get:()=>e.theme.getTheme().active.colorScheme==="dark"?"dark":"light"},r={subscribe:v=>e.on("locale/change",()=>{v()}),get:()=>e.locale.getLocale().active},i=vt();function I(v){let{resourceAddress:d,content:p,t:j}=v,y=v.useTabInfo(),S=y.tab.signal,b=l.useSyncExternalStore(s.subscribe,s.get,s.get),q=l.useSyncExternalStore(r.subscribe,r.get,r.get),c=l.useMemo(()=>typeof j=="function"?j:a=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?me:ge)[a]??a,[j]),k=l.useMemo(()=>fe(d),[d]),H=l.useId(),Q=l.useRef({});Q.current={owner:H,sessionId:v.sessionId??(k===null?null:k.sessionId),visible:y.tab.visible,filePath:k===null?"document.docx":k.path,fileName:k===null?"document.docx":k.path.split("/").pop()||k.path};let F=p&&p.kind==="renderer"?p:null,G=F===null?-1:F.revision,Y=p?p.kind:"none",[R,O]=l.useState({phase:"loading",bytes:null,error:"",problem:""}),z=l.useRef(R);z.current=R;let[f,h]=l.useState({phase:"loading",Component:null,error:"",retryable:!1}),[T,D]=l.useState(0),[Z,ee]=l.useState(!1),V=l.useRef(!1),[K,te]=l.useState(!1),_=l.useRef(!1),[se,n]=l.useState(""),[B,m]=l.useState(!1),[P,X]=l.useState(!1),M=l.useRef(!1);M.current=P;let x=l.useRef(F);x.current=F;let N=l.useRef(null),oe=l.useRef(null),ie=l.useRef(void 0),le=l.useRef(null),de=l.useRef(null),Ae=l.useRef({key:null,id:null}),Ve=l.useCallback(a=>{let u=Q.current;if(!a||!u.visible||!u.sessionId){i.clearSelection(u.owner);return}let A="",w=null,g=null;try{g=typeof a.getSelectionRange=="function"?a.getSelectionRange():null;let W=g!==null&&g.anchor.blockId===g.head.blockId&&g.anchor.offset===g.head.offset;if(!g||W){i.clearSelection(u.owner);return}A=typeof a.query=="function"?a.query({type:"selectedText"}):"",w=typeof a.getCaretRect=="function"?a.getCaretRect():null}catch(W){console.error("[dsh-simple-office] reading the selection failed",W),i.clearSelection(u.owner);return}let C=typeof A=="string"?A:"";if(C.trim()===""||!w){i.clearSelection(u.owner);return}let ke={anchor:{blockId:g.anchor.blockId,offset:g.anchor.offset},head:{blockId:g.head.blockId,offset:g.head.offset},...g.scope?{scope:{...g.scope}}:{}},ae=u.owner,E=u.sessionId,J=u.filePath,re=u.fileName,Re=`${E??""}\0${J}`,Ce=typeof a.retainSelection=="function"?()=>{try{return a.retainSelection()}catch(W){return console.error("[dsh-simple-office] retaining the selection failed",W),null}}:null,et=typeof a.releaseSelection=="function"?W=>{try{a.releaseSelection(W)}catch(L){console.error("[dsh-simple-office] releasing the selection failed",L)}}:null,tt=()=>{let W=[];try{let L=typeof a.getParagraphs=="function"?a.getParagraphs():[];Array.isArray(L)&&(W=L.map(pe=>({blockId:pe&&pe.blockId,text:pe&&pe.text})))}catch(L){console.error("[dsh-simple-office] reading the paragraph model failed",L)}try{let L=Ae.current;return(L.key!==Re||typeof L.id!="string"||L.id==="")&&(L={key:Re,id:yt()},Ae.current=L),_e({paragraphs:W,range:ke,selectedText:C,path:de.current||J,fileId:L.id,fileVersion:ie.current,dirty:V.current,timestamp:Date.now()})}catch(L){return console.error("[dsh-simple-office] building the selection reference failed",L),null}};i.setSelection({owner:ae,sessionId:E,filePath:J,fileName:re,rect:{x:w.x,y:w.y,width:w.width,height:w.height,top:w.top,right:w.right,bottom:w.bottom,left:w.left},retain:Ce,release:et,prepare:tt})},[]);l.useEffect(()=>{let a=!0;return h({phase:"loading",Component:null,error:"",retryable:!1}),xt().then(u=>{if(!a)return;let A=u&&u.DocxEditorBody;if(typeof A!="function"){h({phase:"error",Component:null,retryable:!1,error:"client.docx.js did not export DocxEditorBody"});return}h({phase:"ready",Component:A,error:"",retryable:!1})},u=>{a&&h({phase:"error",Component:null,error:xe(u),retryable:!0})}),()=>{a=!1}},[T]),l.useEffect(()=>{if(F===null)return;let a=le.current===d;if(z.current.phase==="ready"&&a){if(_.current){N.current=F;return}if(V.current){N.current=F,m(!0);return}}let u=!0,A=new AbortController,w=()=>{A.abort()};S.aborted?w():S.addEventListener("abort",w,{once:!0}),V.current=!1,_.current=!1,M.current=!1,N.current=null,oe.current=null,ie.current=void 0,de.current=null,ee(!1),te(!1),m(!1),n(""),X(!1),O({phase:"loading",bytes:null,error:"",problem:""}),i.clearSelection(H);let g=fe(d);return g===null?(x.current&&x.current.failed(),le.current=d,O({phase:"error",bytes:null,error:"",problem:"address"})):e.remote.workspaceFiles.readBytes(g.sessionId,g.path,{},A.signal).then(C=>{!u||A.signal.aborted||(C.ok?(ie.current=C.value.version,de.current=typeof C.value.absolutePath=="string"?C.value.absolutePath:null,le.current=d,N.current=null,x.current&&x.current.loaded(C.value.version),O({phase:"ready",bytes:C.value.data,error:"",problem:""})):(x.current&&x.current.failed(),le.current=d,O({phase:"error",bytes:null,error:xe(C.error&&C.error.message),problem:"read"})))},C=>{!u||A.signal.aborted||(x.current&&x.current.failed(),le.current=d,O({phase:"error",bytes:null,error:xe(C),problem:"read"}))}),()=>{u=!1,A.abort(),S.removeEventListener("abort",w)}},[Y,G,d,S,H]),l.useEffect(()=>()=>{i.clearSelection(H)},[R.phase,f.phase,y.tab.visible,H,i]),l.useEffect(()=>{if(!Z||typeof window>"u")return;let a=u=>{u.preventDefault(),u.returnValue=""};return window.addEventListener("beforeunload",a),()=>window.removeEventListener("beforeunload",a)},[Z]);let We=l.useCallback(a=>{oe.current=a},[]),Qe=l.useCallback(a=>{a&&a.source||(V.current||(V.current=!0,ee(!0)),n(""))},[]),ue=()=>{_.current||M.current||(V.current=!1,oe.current=null,ie.current=void 0,de.current=null,N.current=null,ee(!1),m(!1),n(""),O({phase:"loading",bytes:null,error:"",problem:""}),i.clearSelection(H),x.current&&x.current.reload())},Ge=()=>{if(_.current||M.current)return;let a=fe(d);if(a===null){n(c("docx.badAddress"));return}M.current=!0,X(!0),e.remote.workspaceFiles.stat(a.sessionId,a.path,S).then(u=>{if(!S.aborted){if(M.current=!1,X(!1),!u.ok){console.error("[dsh-simple-office] could not read the external file version",u.error),n(c("docx.versionUnavailable"));return}ie.current=u.value.version,typeof u.value.absolutePath=="string"&&(de.current=u.value.absolutePath),N.current=null,x.current&&x.current.loaded(u.value.version),m(!1),n("")}},u=>{S.aborted||(M.current=!1,X(!1),console.error("[dsh-simple-office] could not read the external file version",u),n(c("docx.versionUnavailable")))})};async function we(){if(!V.current||_.current||M.current||B)return;let a=oe.current,u=fe(d),A=ie.current;if(!a||typeof a.save!="function"){n(c("docx.editorNotReady"));return}if(u===null){n(c("docx.badAddress"));return}if(typeof A!="string"||A===""){n(c("docx.versionUnavailable"));return}let w=null;try{w=typeof a.getDocumentHandle=="function"?a.getDocumentHandle():null}catch{w=null}_.current=!0,te(!0),n("");let g="";try{let C=await a.save();if(!(C instanceof ArrayBuffer)||C.byteLength===0)throw new Error("the editor returned no DOCX bytes");let ke=new URLSearchParams({sessionId:u.sessionId,path:u.path,expectedVersion:A}),ae=await fetch(`${ut}?${ke.toString()}`,{method:"POST",headers:{"content-type":"application/octet-stream"},body:C,signal:S}),E=null;try{E=await ae.json()}catch{E=null}if(!ae.ok||!E||E.ok!==!0){if(g=E&&typeof E.code=="string"?E.code:"",g!=="stale")if(g==="sandbox"||g==="permission")n(c("docx.saveDenied"));else if(g==="not-found")n(c("docx.fileMissing"));else{let Ce=E&&typeof E.message=="string"&&E.message!==""?E.message:`HTTP ${ae.status}`;n(`${c("docx.saveFailed")} (${Ce})`)}console.error("[dsh-simple-office] save failed",{status:ae.status,code:g,message:E&&E.message});return}let J=E.version;if(typeof J!="string"||J==="")throw new Error("the save response did not include a new file version");ie.current=J,N.current=null,x.current&&x.current.loaded(J);let re=null;try{re=oe.current&&typeof oe.current.getDocumentHandle=="function"?oe.current.getDocumentHandle():null}catch{re=null}w!==null&&re!==null&&w.loadId===re.loadId&&w.revision===re.revision&&(V.current=!1,ee(!1)),n("")}catch(C){if(S.aborted)return;g===""&&(console.error("[dsh-simple-office] save request failed",C),n(c("docx.saveFailed")))}finally{_.current=!1,S.aborted||(te(!1),(g==="stale"||N.current!==null)&&(N.current=null,m(!0)))}}let Xe=a=>{!(a.ctrlKey||a.metaKey)||a.altKey||a.shiftKey||a.key.toLowerCase()==="s"&&(a.preventDefault(),a.stopPropagation(),we())},Fe=Z&&!K&&!P&&!B,Je=()=>{we()},ne;if(R.phase==="error"){let a=R.problem==="address";ne=(0,o.jsx)(Ie,{title:c(a?"docx.badAddressTitle":"docx.readFailedTitle"),hint:c(a?"docx.badAddressHint":"docx.readFailedHint"),detail:R.error,actionLabel:a?void 0:c("docx.retry"),onAction:a?void 0:ue})}else if(R.phase==="loading")ne=(0,o.jsx)(je,{label:c("docx.loading")});else if(f.phase==="error")ne=(0,o.jsx)(Ie,{title:c("docx.editorFailedTitle"),hint:c("docx.editorFailedHint"),detail:f.error,actionLabel:f.retryable?c("docx.retry"):void 0,onAction:f.retryable?()=>{D(a=>a+1)}:void 0});else if(f.phase==="loading")ne=(0,o.jsx)(je,{label:c("docx.loadingEditor")});else{let a=f.Component;ne=(0,o.jsx)(Ne,{fallback:u=>(0,o.jsx)(Ie,{title:c("docx.crashedTitle"),hint:c("docx.crashedHint"),detail:xe(u),actionLabel:c("docx.retry"),onAction:ue}),children:(0,o.jsx)(a,{bytes:R.bytes,colorMode:b,locale:q,onReady:We,onChange:Qe,onSelectionChange:Ve,onSave:Je,canSave:Fe})},d)}let Ye=R.phase==="ready"&&f.phase==="ready",Ze=!Fe;return(0,o.jsxs)("div",{className:"dsh-simple-office-root",onKeyDownCapture:Xe,onScrollCapture:()=>{i.clearSelection(H)},children:[(0,o.jsx)("style",{"data-dsh-simple-office":"shell",children:Se}),Ye?(0,o.jsxs)("div",{className:"dsh-simple-office-bar",children:[(0,o.jsxs)("div",{className:"dsh-simple-office-status",children:[(0,o.jsx)("span",{className:"dsh-simple-office-dot","data-dirty":Z?"true":void 0,"data-saving":K?"true":void 0,"aria-hidden":"true"}),(0,o.jsx)("span",{children:c(K?"docx.saving":Z?"docx.unsaved":"docx.saved")})]}),(0,o.jsxs)("div",{className:"dsh-simple-office-bar-actions",children:[(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-icon-button",title:c("docx.refresh"),"aria-label":c("docx.refresh"),onClick:ue,disabled:K||P,children:(0,o.jsxs)("svg",{viewBox:"0 0 24 24",width:"16",height:"16",fill:"none",stroke:"currentColor",strokeWidth:"1.8",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,o.jsx)("path",{d:"M20 11a8 8 0 0 0-13.7-5.7L4 8"}),(0,o.jsx)("path",{d:"M4 4v4h4"}),(0,o.jsx)("path",{d:"M4 13a8 8 0 0 0 13.7 5.7L20 16"}),(0,o.jsx)("path",{d:"M20 20v-4h-4"})]})}),(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-icon-button is-save",title:c(K?"docx.saving":"docx.save"),"aria-label":c(K?"docx.saving":"docx.save"),disabled:Ze,"aria-keyshortcuts":"Control+S Meta+S",onClick:()=>{we()},children:K?(0,o.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}):(0,o.jsxs)("svg",{viewBox:"0 0 24 24",width:"16",height:"16",fill:"none",stroke:"currentColor",strokeWidth:"1.8",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,o.jsx)("path",{d:"M5 3h11l3 3v15H5z"}),(0,o.jsx)("path",{d:"M8 3v6h7V3"}),(0,o.jsx)("rect",{x:"8",y:"13",width:"8",height:"8",rx:"1"})]})})]})]}):null,B?(0,o.jsxs)("div",{className:"dsh-simple-office-conflict",role:"alert",children:[(0,o.jsx)("div",{className:"dsh-simple-office-conflict-title",children:c("docx.externalChangeTitle")}),(0,o.jsx)("p",{className:"dsh-simple-office-conflict-hint",children:c("docx.externalChangeHint")}),(0,o.jsxs)("div",{className:"dsh-simple-office-conflict-actions",children:[(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:ue,disabled:K||P,children:c("docx.reloadDiscard")}),(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:Ge,disabled:K||P,children:c(P?"docx.conflictBusy":"docx.keepMine")})]})]}):null,se?(0,o.jsx)("div",{className:"dsh-simple-office-save-error",role:"alert",children:se}):null,ne]})}function U(v){let d=v.sessionId,p=v.inputActions;return l.useEffect(()=>{if(!(!d||!p))return i.setActions(d,p),()=>{i.clearActions(d,p)}},[d,p]),null}function $(v){let d=l.useSyncExternalStore(i.subscribe,i.getSnapshot,i.getSnapshot),p=typeof v.t=="function"?v.t:n=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?me:ge)[n]??n,j=typeof v.useDocumentPortal=="function"?v.useDocumentPortal():null,[y,S]=l.useState(null),[b,q]=l.useState(""),[c,k]=l.useState(""),H=l.useRef(null),Q=l.useRef(null),F=l.useRef(null),G=l.useRef(!1),Y=l.useRef(null),R=l.useId(),O=l.useId(),z=d.selection,f=z===null?void 0:i.actionsFor(z.sessionId),h=l.useCallback(()=>{let n=Y.current;Y.current=null,n&&typeof n.selection.release=="function"&&n.selection.release(n.pin)},[]);l.useEffect(()=>()=>{h()},[h]),l.useEffect(()=>{if(!y)return;F.current=typeof document>"u"?null:document.activeElement;let n=typeof requestAnimationFrame=="function"?requestAnimationFrame(()=>{Q.current?.focus()}):null;return()=>{n!==null&&typeof cancelAnimationFrame=="function"&&cancelAnimationFrame(n)}},[y]),l.useEffect(()=>{if(y||!G.current)return;G.current=!1;let n=F.current;F.current=null,n&&n.isConnected&&typeof n.focus=="function"&&n.focus()},[y]);let T=()=>{if(!z||!f)return;h();let n=typeof z.retain=="function"?z.retain():null;Y.current=n==null?null:{selection:z,pin:n},q(""),k(""),G.current=!1,S(z)},D=n=>{h(),G.current=n,k(""),S(null)},Z=()=>{if(!y)return;let n=i.actionsFor(y.sessionId);if(!n){k(p("ai.composerUnavailable"));return}let B=b.trim();if(B==="")return;let m=null;try{m=typeof y.prepare=="function"?y.prepare():null}catch(M){console.error("[dsh-simple-office] preparing the selection reference failed",M)}if(!m||!m.payload){k(p("ai.insertFailed"));return}let P=Ke(m,{comment:B,label:p("ai.selectionLabel"),title:y.fileName||y.filePath||"document.docx",truncatedLabel:p("ai.selectionTruncated")});if(P===null){k(p("ai.insertFailed"));return}if(!Be(n,{text:P.text,summary:P.summary})){k(p("ai.insertFailed"));return}h(),i.clearSelection(y.owner),G.current=!1,S(null),q(""),k("")},ee=()=>{Z()},V=n=>{qe(n)&&(n.preventDefault(),ee())},K=n=>{if(n.key==="Escape"){n.preventDefault(),n.stopPropagation(),D(!0);return}if(n.key!=="Tab")return;let B=H.current;if(!B)return;let m=Array.from(B.querySelectorAll("button:not([disabled]), textarea:not([disabled])")).filter(N=>N instanceof HTMLElement);if(m.length===0){n.preventDefault();return}let P=m[0],X=m[m.length-1],M=typeof document>"u"?null:document.activeElement,x=M===null?-1:m.indexOf(M);n.shiftKey?x<=0&&(n.preventDefault(),X.focus()):(x===-1||x===m.length-1)&&(n.preventDefault(),P.focus())},te=null;if(z&&f&&z.rect){let n=typeof window>"u"?1024:window.innerWidth,B=typeof window>"u"?768:window.innerHeight,m=z.rect,P=typeof m.right=="number"?m.right:m.x+(m.width||0),X=typeof m.bottom=="number"?m.bottom:m.y+(m.height||0),M=Math.min(Math.max(8,P+4),Math.max(8,n-76)),x=X+6;x+30>B-8&&(x=Math.max(8,m.y-36)),te=(0,o.jsxs)("button",{type:"button",className:"dsh-simple-office-ai-button",style:{left:`${M}px`,top:`${x}px`},"aria-label":p("ai.buttonAria"),"aria-haspopup":"dialog",onPointerDown:N=>{N.pointerType==="mouse"&&N.preventDefault()},onMouseDown:N=>{N.preventDefault()},onClick:T,children:[(0,o.jsx)(Pe,{className:"dsh-simple-office-ai-icon"}),p("ai.buttonLabel")]})}let _=null;if(y&&(_=(0,o.jsxs)("div",{ref:H,className:"dsh-simple-office-ai-layer",role:"presentation",onKeyDownCapture:K,children:[(0,o.jsx)("div",{className:"dsh-simple-office-ai-mask","aria-hidden":"true",onMouseDown:n=>{n.target===n.currentTarget&&D(!0)}}),(0,o.jsxs)("div",{className:"dsh-simple-office-ai-dialog",role:"dialog","aria-modal":"true","aria-labelledby":R,tabIndex:-1,children:[(0,o.jsxs)("div",{className:"dsh-simple-office-ai-header",children:[(0,o.jsxs)("div",{className:"dsh-simple-office-ai-heading",children:[(0,o.jsx)("span",{className:"dsh-simple-office-ai-badge","aria-hidden":"true",children:(0,o.jsx)(Pe,{className:"dsh-simple-office-ai-badge-icon"})}),(0,o.jsx)("h2",{id:R,className:"dsh-simple-office-ai-title",children:p("ai.dialogTitle")})]}),(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-ai-close","aria-label":p("ai.dialogClose"),onClick:()=>D(!0),children:(0,o.jsx)(Ee,{className:"dsh-simple-office-ai-close-icon",children:(0,o.jsx)("path",{d:Tt})})})]}),(0,o.jsx)("textarea",{ref:Q,className:"dsh-simple-office-ai-textarea",rows:4,"aria-label":p("ai.instructionPlaceholder"),"aria-describedby":O,value:b,placeholder:p("ai.instructionPlaceholder"),enterKeyHint:"done",onKeyDown:V,onChange:n=>{q(n.target.value),c!==""&&k("")}}),c!==""?(0,o.jsx)("p",{className:"dsh-simple-office-ai-error",role:"alert",children:c}):null,(0,o.jsxs)("div",{className:"dsh-simple-office-ai-footer",children:[(0,o.jsx)("p",{id:O,className:"dsh-simple-office-ai-shortcuts",children:p("ai.keyboardHint")}),(0,o.jsxs)("div",{className:"dsh-simple-office-ai-actions",children:[(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:()=>D(!0),children:p("ai.cancel")}),(0,o.jsxs)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:ee,disabled:b.trim()==="",children:[(0,o.jsx)(Ee,{className:"dsh-simple-office-ai-button-icon",children:(0,o.jsx)("path",{d:It})}),p("ai.confirm")]})]})]})]})]})),te===null&&_===null)return null;let se=_===null?null:(0,o.jsxs)(o.Fragment,{children:[(0,o.jsx)("style",{"data-dsh-simple-office":"overlay",children:Se}),_]});return(0,o.jsxs)(o.Fragment,{children:[te,se===null?null:j===null?se:(0,o.jsx)(j,{children:se})]})}e.effect(()=>e.slots.inject("sidebar.right.tab.document",()=>e.slots.register({name:"sidebar.right.tab.document",key:Me,locale:be},I)),"dsh-simple-office: docx preview body"),e.effect(()=>e.slots.inject("conversation.composer.dock",()=>e.slots.register({name:"conversation.composer.dock",id:"dsh-simple-office.composer-actions",order:900},U)),"dsh-simple-office: composer actions bridge"),e.effect(()=>e.slots.inject("shell.overlay",()=>e.slots.register({name:"shell.overlay",id:"dsh-simple-office.ai",order:100,locale:be},$)),"dsh-simple-office: AI selection overlay")}

return module.exports;}});
