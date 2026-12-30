window.__ModuleLoader__.load({id:"dsh-simple-office",factory:require=>{var module={exports:{}};var exports=module.exports;var ut=Object.create;var ve=Object.defineProperty;var ht=Object.getOwnPropertyDescriptor;var mt=Object.getOwnPropertyNames;var gt=Object.getPrototypeOf,xt=Object.prototype.hasOwnProperty;var bt=(e,t)=>{for(var r in t)ve(e,r,{get:t[r],enumerable:!0})},Pe=(e,t,r,i)=>{if(t&&typeof t=="object"||typeof t=="function")for(let s of mt(t))!xt.call(e,s)&&s!==r&&ve(e,s,{get:()=>t[s],enumerable:!(i=ht(t,s))||i.enumerable});return e};var yt=(e,t,r)=>(r=e!=null?ut(gt(e)):{},Pe(t||!e||!e.__esModule?ve(r,"default",{value:e,enumerable:!0}):r,e)),vt=e=>Pe(ve({},"__esModule",{value:!0}),e);var Gt={};bt(Gt,{appendQuoteToComposer:()=>Ye,apply:()=>Yt,buildSelectionReference:()=>Ve,composeSelectionQuote:()=>Je,formatFileMentionForPath:()=>Ge,formatSelectionQuote:()=>Xe,inject:()=>_t,isConfirmEnter:()=>et,parseSelectionQuoteText:()=>Ze,parseSessionFileAddress:()=>xe,truncateSelectionText:()=>Re,viewStateKeyFor:()=>Ke,workspaceLocationOf:()=>Ae});module.exports=vt(Gt);var n=yt(require("react"),1);var Ie=`.dsh-simple-office-root {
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

.dsh-simple-office-font-layer {
  pointer-events: auto;
  position: absolute;
  inset: 0;
  z-index: 1000;
  display: flex;
  align-items: center;
  justify-content: center;
  padding: 16px;
  background: var(--dsw-alias-bg-mask-1);
  backdrop-filter: var(--dsw-mask-blur, blur(4px));
  color: var(--dsw-alias-label-primary);
  font-family: var(--dsw-font, sans-serif);
  font-size: 14px;
  line-height: 1.5;
  text-align: start;
  white-space: normal;
}

.dsh-simple-office-ai-dialog.dsh-simple-office-font-dialog {
  width: min(440px, 100%);
  max-height: 100%;
  gap: 10px;
  overflow: hidden;
}

.dsh-simple-office-font-dialog .dsh-simple-office-ai-close:disabled {
  opacity: 0.4;
  cursor: not-allowed;
}

.dsh-simple-office-font-notice {
  display: flex;
  flex: none;
  flex-direction: column;
  gap: 4px;
  max-height: 150px;
  overflow: auto;
  padding: 8px 10px;
  border-radius: 8px;
  background: var(--dsw-alias-bg-layer-1);
  font-size: 12px;
  line-height: 18px;
  overflow-wrap: anywhere;
}

.dsh-simple-office-font-notice-line[data-kind="success"] {
  color: var(--dsw-alias-state-success-primary);
}

.dsh-simple-office-font-notice-line[data-kind="error"] {
  color: var(--dsw-alias-label-error);
}

.dsh-simple-office-font-notice-line[data-kind="warning"] {
  color: var(--dsw-alias-state-warn-primary);
}

.dsh-simple-office-font-notice-list {
  margin: 0;
  padding-left: 18px;
  color: var(--dsw-alias-label-error);
}

.dsh-simple-office-font-list {
  flex: 1 1 auto;
  min-height: 96px;
  max-height: 40vh;
  overflow-y: auto;
  border: 1px solid var(--dsw-alias-border-l2);
  border-radius: 10px;
  background: var(--dsw-alias-bg-layer-1);
}

.dsh-simple-office-font-empty {
  padding: 24px 16px;
  text-align: center;
  color: var(--dsw-alias-label-tertiary);
  font-size: 13px;
}

.dsh-simple-office-font-row {
  display: flex;
  align-items: center;
  gap: 8px;
  min-height: 42px;
  padding: 6px 8px 6px 12px;
}

.dsh-simple-office-font-row + .dsh-simple-office-font-row {
  border-top: 1px solid var(--dsw-alias-border-l2);
}

.dsh-simple-office-font-name {
  flex: 1 1 auto;
  min-width: 0;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
  font-size: 13px;
}

.dsh-simple-office-font-count {
  flex: none;
  color: var(--dsw-alias-label-tertiary);
  font-size: 12px;
}

.dsh-simple-office-ai-dialog .dsh-simple-office-font-remove {
  flex: none;
  height: 28px;
  padding: 0 10px;
  font-size: 12px;
}

.dsh-simple-office-font-dialog-footer {
  display: flex;
  flex: none;
  flex-wrap: wrap;
  justify-content: flex-end;
  gap: 8px;
  margin-top: 2px;
}

/* Minimal single-row formatting bar (styled after the reference ribbon).
   Scoped under the editor host so none of these rules leak into the shell. */

.dsh-simple-office-editor-host .dsh-so-menubar {
  box-sizing: border-box;
  position: relative;
  z-index: 5;
  flex: none;
  display: flex;
  align-items: flex-start;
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

.dsh-simple-office-editor-host .dsh-so-divider {
  flex: none;
  width: 1px;
  height: 18px;
  margin: 4px 5px 0;
  background: var(--doc-border, #e5e7eb);
}

.dsh-simple-office-editor-host .dsh-so-quick {
  display: flex;
  flex: 1 1 auto;
  flex-direction: column;
  gap: 2px;
  min-width: 0;
}

.dsh-simple-office-editor-host .dsh-so-quick-row {
  display: flex;
  align-items: center;
  gap: 2px;
  min-width: 0;
  min-height: 26px;
  white-space: nowrap;
}

.dsh-simple-office-editor-host .dsh-so-quick-control {
  display: inline-flex;
  align-items: center;
  flex: none;
}

.dsh-simple-office-editor-host .dsh-so-quick-sep {
  flex: none;
  width: 1px;
  height: 18px;
  background: var(--doc-border, #e5e7eb);
}

.dsh-simple-office-editor-host .dsh-so-quick-overflow {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 2px;
  min-width: 0;
}

.dsh-simple-office-editor-host .dsh-so-quick-toggle-icon {
  display: inline-flex;
  align-items: center;
  justify-content: center;
}

.dsh-simple-office-editor-host .dsh-so-quick-toggle.is-expanded .dsh-so-quick-toggle-icon {
  transform: rotate(180deg);
}

.dsh-simple-office-editor-host .dsh-so-quick-measure {
  position: absolute;
  top: 0;
  left: -10000px;
  display: flex;
  visibility: hidden;
  pointer-events: none;
  white-space: nowrap;
}

.dsh-simple-office-editor-host .dsh-so-quick-measure > * {
  flex: none;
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
  flex: none;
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

.dsh-simple-office-editor-host.dsh-simple-office-flyout-host {
  position: static;
  display: block;
  container-type: normal;
  flex: none;
  min-height: 0;
  min-width: 0;
  color: var(--doc-text, #222);
  font: 400 12px/1 var(--doc-font-ui, sans-serif);
  --doc-text: var(--dsw-alias-label-primary, #222);
  --doc-text-muted: var(--dsw-alias-label-secondary, #888);
  --doc-bg-hover: var(--dsw-alias-interactive-bg-hover, #f2f3f5);
  --doc-primary: var(--dsw-alias-brand-primary, #1a73e8);
  --doc-border: var(--dsw-alias-border-l2, #e5e7eb);
  --doc-border-light: var(--dsw-alias-border-l2, #eceef1);
  --doc-surface: var(--dsw-alias-bg-layer-2, #fff);
  --doc-shadow-lg: var(--dsw-elevation-prominent, 0 8px 24px rgba(0, 0, 0, 0.12));
  --doc-focus-ring: var(--dsw-alias-border-selected, #4472c4);
  --doc-font-ui: var(--dsw-font, sans-serif);
}

.dsh-simple-office-editor-host .dsh-so-flyout {
  position: fixed;
  z-index: 1000;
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

.dsh-simple-office-editor-host .dsh-so-nav-row.is-open {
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

.dsh-simple-office-editor-host .dsh-so-row-caret {
  flex: none;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  color: var(--doc-text-muted, #888);
}

.dsh-simple-office-editor-host .dsh-so-row-caret .dsh-so-fluent-icon {
  width: 12px;
  height: 12px;
}

.dsh-simple-office-editor-host .dsh-so-row-caret--forward {
  transform: rotate(-90deg);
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

.dsh-simple-office-editor-host .dsh-so-table-picker {
  padding: 8px 10px 10px;
}

.dsh-simple-office-editor-host .dsh-so-table-grid {
  display: grid;
  grid-template-columns: repeat(6, 18px);
  gap: 2px;
}

.dsh-simple-office-editor-host .dsh-so-table-cell {
  width: 18px;
  height: 18px;
  padding: 0;
  border: 1px solid var(--doc-border, #d5d8dc);
  border-radius: 2px;
  background: var(--doc-surface, #fff);
  cursor: pointer;
}

.dsh-simple-office-editor-host .dsh-so-table-cell.is-active {
  border-color: var(--doc-primary, #1a73e8);
  background: var(--doc-primary, #1a73e8);
}

.dsh-simple-office-editor-host .dsh-so-table-cell:disabled {
  opacity: 0.35;
  cursor: default;
}

.dsh-simple-office-editor-host .dsh-so-table-cell:focus-visible {
  outline: 2px solid var(--doc-focus-ring, #4472c4);
  outline-offset: 1px;
}

.dsh-simple-office-editor-host .dsh-so-table-size {
  margin-top: 6px;
  text-align: center;
  color: var(--doc-text-muted, #888);
  font-size: 12px;
}

/* The icon strip measures its own overflow; only the menu label is width-folded. */
@container (max-width: 440px) {
  .dsh-simple-office-editor-host .dsh-so-menu-trigger > .dsh-so-trigger > span:first-of-type {
    display: none;
  }
}

/* Status-bar zoom control: fit width, −, 100%, +. */
.dsh-simple-office-zoom-slot {
  display: inline-flex;
  align-items: center;
}

.dsh-simple-office-zoom {
  display: inline-flex;
  align-items: center;
  gap: 2px;
  height: 28px;
  padding: 1px 4px;
  border: 1px solid var(--dsw-alias-border-l2);
  border-radius: 999px;
  background: var(--dsw-alias-bg-base);
  color: var(--dsw-alias-label-secondary);
  font: 400 12px/1 var(--dsw-font, sans-serif);
  white-space: nowrap;
}

.dsh-simple-office-zoom .dsh-so-icon {
  flex: none;
  width: 15px;
  height: 15px;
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
  background: var(--dsw-alias-interactive-bg-hover);
}

.dsh-simple-office-zoom button:disabled {
  opacity: 0.35;
  cursor: default;
}

.dsh-simple-office-zoom button:focus-visible {
  outline: 2px solid var(--dsw-alias-border-selected);
  outline-offset: 1px;
}

.dsh-simple-office-zoom-btn {
  width: 24px;
}

.dsh-simple-office-zoom-value {
  min-width: 44px;
  padding: 0 4px;
  color: var(--dsw-alias-label-primary);
  font-variant-numeric: tabular-nums;
}

/* Top-right actions: zoom + save. */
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
`;var ue={"renderer.title":"Simple Office","docx.loading":"正在打开文档…","docx.loadingEditor":"正在加载编辑器…","docx.readFailedTitle":"无法读取文档","docx.readFailedHint":"请检查文件是否仍然存在且可读取，然后重试。","docx.editorFailedTitle":"无法加载文档编辑器","docx.editorFailedHint":"文档内容已读取，但编辑器模块加载失败。请重试或刷新页面。","docx.badAddressTitle":"无法打开这个文档","docx.badAddressHint":"当前标签页没有指向本会话中的文件。","docx.badAddress":"无法识别当前会话中的文档地址。","docx.crashedTitle":"文档视图出现异常","docx.crashedHint":"请尝试重新加载文档；如果持续失败，文件可能包含暂不支持的格式。","docx.retry":"重试","docx.save":"保存","docx.saving":"保存中…","docx.saved":"已保存","docx.unsaved":"未保存","docx.saveDenied":"当前会话没有写入这个文件的权限。","docx.fileMissing":"文件已不存在，无法保存。","docx.saveRemoteUnsupported":"当前版本暂不支持保存远程执行主机上的文件。","docx.saveFailed":"保存失败，请重试。","docx.editorNotReady":"编辑器尚未准备好，请稍后再试。","docx.versionUnavailable":"无法获取当前文件版本，请重新打开文档后再试。","docx.externalChangeTitle":"文件已在外部修改","docx.externalChangeHint":"你还有未保存的修改。重新加载会丢弃这些修改；保留我的修改后，下次保存会覆盖磁盘上的版本。","docx.reloadDiscard":"重新加载（丢弃修改）","docx.keepMine":"保留我的修改","docx.conflictBusy":"正在处理…","ai.buttonLabel":"AI编辑","ai.buttonAria":"引用选中的文字并请 AI 编辑","ai.dialogTitle":"AI编辑","ai.dialogClose":"关闭","ai.selectionLabel":"文档选区","ai.selectionTruncated":"（选区已截断）","ai.instructionPlaceholder":"说说你想怎么修改","ai.keyboardHint":"Enter 确定 · Shift+Enter 换行","ai.confirm":"确定","ai.cancel":"取消","ai.composerUnavailable":"当前会话的输入框尚未准备好，请稍后再试。","ai.insertFailed":"没能把选区加入输入框，请重试。"},he={"renderer.title":"Simple Office","docx.loading":"Opening document…","docx.loadingEditor":"Loading the editor…","docx.readFailedTitle":"Couldn't read the document","docx.readFailedHint":"Check that the file still exists and is readable, then try again.","docx.editorFailedTitle":"Couldn't load the document editor","docx.editorFailedHint":"The document was read, but the editor module failed to load. Try again or refresh the page.","docx.badAddressTitle":"Can't open this document","docx.badAddressHint":"This tab doesn't point to a file in the current session.","docx.badAddress":"This document address isn't a file in the current session.","docx.crashedTitle":"The document view stopped","docx.crashedHint":"Try reloading the document. If it keeps failing, the file may use content that is not supported yet.","docx.retry":"Retry","docx.save":"Save","docx.saving":"Saving…","docx.saved":"Saved","docx.unsaved":"Unsaved changes","docx.saveDenied":"This session can't write to this file.","docx.fileMissing":"The file no longer exists, so it could not be saved.","docx.saveRemoteUnsupported":"Saving files on remote execution hosts isn't supported yet.","docx.saveFailed":"Couldn't save. Try again.","docx.editorNotReady":"The editor is not ready yet. Try again in a moment.","docx.versionUnavailable":"The current file version is unavailable. Reopen the document and try again.","docx.externalChangeTitle":"The file changed on disk","docx.externalChangeHint":"You still have unsaved edits. Reloading discards them; keeping your edits means the next save overwrites the version on disk.","docx.reloadDiscard":"Reload (discard edits)","docx.keepMine":"Keep my edits","docx.conflictBusy":"Working…","ai.buttonLabel":"AI Edit","ai.buttonAria":"Quote the selected text and ask AI to edit it","ai.dialogTitle":"AI Edit","ai.dialogClose":"Close","ai.selectionLabel":"Document selection","ai.selectionTruncated":"(selection truncated)","ai.instructionPlaceholder":"Tell me how you want it changed","ai.keyboardHint":"Enter to confirm · Shift+Enter for a new line","ai.confirm":"Confirm","ai.cancel":"Cancel","ai.composerUnavailable":"This session's input box isn't ready yet. Try again in a moment.","ai.insertFailed":"Couldn't add the selection to the input box. Try again."};var o=require("react/jsx-runtime"),me="simpleOffice",Oe="dsh-simple-office/docx",kt="./client.docx.js",je="dsh-resource://file/",Rt="api/simple-office/save",ze=8e3,Be="simple-office/selection@1",$e=120,St=180,Le="simpleOfficeSelection",Tt="body paragraphs in document order (including table-cell paragraphs), joined with one LF",Et=Object.freeze({unit:"utf16",projection:Tt,range:"[begin,end)"}),Ct={display:"inline-flex",alignItems:"baseline",gap:4,maxWidth:"100%",color:"var(--dsw-alias-state-business-primary)",fontSize:"var(--dsh-content-font-size, 14px)",lineHeight:"calc(20px + var(--dsh-content-font-delta, 0px))",verticalAlign:"baseline"},It={flex:"none",alignSelf:"flex-start",fontFamily:'Georgia, "Times New Roman", serif',fontSize:20,fontWeight:700,lineHeight:1},Nt={minWidth:0,whiteSpace:"normal"},zt={color:"var(--dsw-alias-label-secondary)",overflowWrap:"anywhere",whiteSpace:"pre-wrap"},Lt={position:"absolute",width:1,height:1,overflow:"hidden",clip:"rect(0 0 0 0)",whiteSpace:"nowrap"},At={position:"fixed",zIndex:100,boxSizing:"border-box",display:"flex",flexDirection:"column",gap:4,padding:"8px 10px",borderRadius:"var(--dsw-radius-lg, 12px)",background:"var(--dsw-alias-hovercard-bg, var(--dsw-alias-bg-layer-1))",boxShadow:"var(--dsw-shadow-lv3)",color:"var(--dsw-alias-label-primary)",fontSize:14,lineHeight:"20px",overflow:"auto",overflowWrap:"anywhere"},Dt={color:"var(--dsw-alias-state-business-primary)"},Mt={color:"var(--dsw-alias-label-secondary)"},Ft={whiteSpace:"pre-wrap"},_t=["slots","locale","documentPreviews","remote","remote:workspaceFiles","theme","uiConversation"],ge;function Pt(){if(ge!==void 0)return ge;let e=Promise.resolve().then(()=>require.async(kt)).catch(t=>{throw ge===e&&(ge=void 0),t});return ge=e,e}function xe(e){try{if(typeof e!="string"||!e.startsWith(je))return null;let t=e.search(/[?#]/),r=e.slice(je.length,t===-1?void 0:t).split("/");if(r[0]!=="session")return null;let[i,...s]=r.slice(1);if(!i||s.length===0)return null;let k=Ot(e,t);return{sessionId:decodeURIComponent(i),path:s.map(decodeURIComponent).join("/"),...k===void 0?{}:{hostId:k}}}catch{return null}}function Ot(e,t){if(t===-1||e[t]!=="?")return;let r=e.indexOf("#",t+1),i=e.slice(t+1,r===-1?void 0:r);for(let s of i.split("&")){if(!s.startsWith("host="))continue;let k=decodeURIComponent(s.slice(5));return k===""?void 0:k}}function Ae(e){return e.hostId===void 0?{path:e.path}:{hostId:e.hostId,path:e.path}}function Ke(e){if(!e||typeof e.path!="string"||e.path==="")return"";let t=e.path.startsWith("/")||/^[A-Za-z]:[\\/]/u.test(e.path)||e.path.startsWith("\\\\");return JSON.stringify(t?[e.hostId??null,e.path]:[e.hostId??null,e.sessionId,e.path])}function jt(){try{let e=globalThis.crypto?.randomUUID?.();if(typeof e=="string"&&e!=="")return e}catch{}return`so-${Date.now().toString(36)}-${Math.random().toString(36).slice(2,10)}`}function Ht(){let e={selection:null,actionsRevision:0},t=new Set,r=new Map,i=new Map,s=()=>{for(let g of[...t])g()},k=()=>{e={...e,actionsRevision:e.actionsRevision+1},s()};return{subscribe(g){return t.add(g),()=>{t.delete(g)}},getSnapshot(){return e},setSelection(g){e.selection!==g&&(e={...e,selection:g},s())},clearSelection(g){e.selection!==null&&(g!==void 0&&e.selection.owner!==g||(e={...e,selection:null},s()))},retainActions(g,E){if(!g||!E)return()=>{};let u=i.get(g);u&&u.value===E?u.count+=1:(i.set(g,{value:E,count:1}),r.set(g,E),k());let l=!0;return()=>{if(!l)return;l=!1;let m=i.get(g);!m||m.value!==E||(m.count-=1,!(m.count>0)&&(i.delete(g),r.get(g)===E&&(r.delete(g),k())))}},actionsFor(g){return r.get(g)}}}function ke(e){return typeof e=="string"?e.replace(/\r\n?/gu,`
`):""}function Qe(e){return e>=55296&&e<=56319}function Ut(e){return e>=56320&&e<=57343}function Re(e,t=ze){let r=ke(e),i=Number.isFinite(t)?Math.max(0,Math.trunc(t)):ze;if(r.length<=i)return r;let s=i;return s>0&&Qe(r.charCodeAt(s-1))&&(s-=1),r.slice(0,s)}function qt(e,t){let r=Math.max(0,Math.min(e.length,t)),i=Math.max(0,r-$e);return i>0&&i<r&&Ut(e.charCodeAt(i))&&(i+=1),e.slice(i,r)}function Bt(e,t){let r=Math.max(0,Math.min(e.length,t)),i=Math.min(e.length,r+$e);return i>r&&i<e.length&&Qe(e.charCodeAt(i-1))&&(i-=1),e.slice(r,i)}function We(e){let t=ke(e).replace(/\s+/gu," ").trim(),r=Re(t,St);return r.length<t.length?`${r}…`:r}function He(e,t){if(!Number.isFinite(t)||t<0)return null;for(let r=0;r<e.length;r+=1){let i=e[r];if(!(t>i.end))return t<i.start?null:{index:r,offset:t-i.start}}return null}function Ve(e){if(!e||typeof e!="object")return null;let t=ke(e.selectedText);if(t.trim()==="")return null;let r=Number.isFinite(e.limit)?Math.max(1,Math.trunc(e.limit)):ze,i=[],s=0;for(let f of Array.isArray(e.paragraphs)?e.paragraphs:[]){if(!f||typeof f.blockId!="string"||typeof f.text!="string")continue;let p=ke(f.text),x=s,T=x+p.length;i.push({blockId:f.blockId,text:p,start:x,end:T}),s=T+1}let k=new Map;for(let f=0;f<i.length;f+=1)k.has(i[f].blockId)||k.set(i[f].blockId,f);let g=f=>{if(!f||typeof f!="object"||typeof f.blockId!="string"||typeof f.offset!="number"||!Number.isFinite(f.offset))return null;let p=k.get(f.blockId);if(p===void 0)return null;let x=i[p],T=Math.max(0,Math.min(x.text.length,Math.trunc(f.offset)));return{index:p,offset:T,position:x.start+T}},E=g(e.range&&e.range.anchor),u=g(e.range&&e.range.head),l=e.range&&e.range.scope,m=l==null||l.kind==="body",_=E!==null&&u!==null,v=_?Math.min(E.position,u.position):null,C=_?Math.max(E.position,u.position):null,y=null;if(_&&m&&C>v){let p=i.map(x=>x.text).join(`
`).slice(v,C);if(p===t){let x=Re(p,r);y={begin:v,end:v+x.length,text:x}}}let P=y?y.text:Re(t,r),c=P.length<t.length,R=y?y.begin:v,B=y?y.end:C,z=R===null?null:He(i,R),M=B===null?null:He(i,B),I=z===null?"":qt(i[z.index].text,z.offset),G=M===null||!y&&c?"":Bt(i[M.index].text,M.offset),O;if(y){O=[];for(let f=0;f<i.length;f+=1){let p=i[f],x=Math.max(y.begin,p.start),T=Math.min(y.end,p.end);x<T?O.push({block_id:p.blockId,flattened_index:f,start:x-p.start,end:T-p.start}):p.start===p.end&&p.start>y.begin&&p.start<y.end&&O.push({block_id:p.blockId,flattened_index:f,start:0,end:0})}}let j=typeof e.fileId=="string"?e.fileId:"";return{payload:{format:Be,type:"local",path:typeof e.path=="string"?e.path:"",file_id:j,...typeof e.fileVersion=="string"&&e.fileVersion!==""?{file_version:e.fileVersion}:{},source:"doc",timestamp:typeof e.timestamp=="number"?e.timestamp:Date.now(),...y===null?{}:{rangeId:`${j}#doc!${y.begin}-${y.end}`,ranges:[{begin:y.begin,end:y.end,length:y.text.length}],...O&&O.length>0?{paragraphs:O}:{},coordinate:{...Et}},dirty:e.dirty===!0,truncated:c,...c?{full_length:t.length}:{},context_before:I,context_after:G,text:P},text:P,originalLength:t.length,truncated:c,excerpt:We(P)}}function Ye(e,t){if(!e)return!1;let r=String(t&&t.text||"").trim();if(r==="")return!1;try{let i=()=>{try{return typeof e.captureInsertion=="function"?e.captureInsertion():null}catch{return null}},s=l=>{if(!l)return null;let m=typeof l.end=="number"?l.end:l.start;return typeof m!="number"?l:{...l,start:m,end:m}},k=l=>{if(typeof e.insertText!="function")return!1;for(let m=0;m<2;m+=1){let _=s(i());if(!_)return!1;if(e.insertText(l,_)!==!1)return!0}return!1};(()=>{let l=i();return!!(l&&(typeof l.start=="number"&&l.start>0||typeof l.start=="number"&&typeof l.end=="number"&&l.end>l.start))})()&&k(`
`);let E=!1;if(typeof e.insertQuote=="function")try{E=e.insertQuote(r,t&&t.summary)!==!1}catch(l){console.error("[dsh-simple-office] insertQuote failed",l),E=!1}if(E)return!0;let u=r.split(`
`).map(l=>l?`> ${l}`:">").join(`
`);return k(u)}catch(i){return console.error("[dsh-simple-office] adding the quote failed",i),!1}}function Ge(e){let t=typeof e=="string"?e:"";return t===""||/[\u0000-\u001f\u007f-\u009f"]/u.test(t)?null:/\s/u.test(t)?`@"${t}"`:`@${t}`}function Xe(e,t){if(!e||typeof e!="object")return"";let r=typeof t=="string"&&t!==""?t:"Document selection",i=[],s=Ge(e.path);return s!==null&&i.push(s,""),i.push(`[${r}]`,JSON.stringify(e,null,2)),i.join(`
`)}function Je(e,t){if(!e||typeof e!="object"||!e.payload||typeof e.payload!="object")return null;let r=typeof t?.comment=="string"?t.comment.trim():"";if(r==="")return null;let i=typeof t?.label=="string"&&t.label!==""?t.label:"Document selection",s=typeof t?.title=="string"&&t.title!==""?t.title:"document.docx",k=typeof t?.truncatedLabel=="string"?t.truncatedLabel.trim():"",g={...e.payload,comment:r},E=`${typeof e.excerpt=="string"?e.excerpt:""}${e.truncated&&k!==""?` ${k}`:""}`;return{payload:g,summary:{label:i,title:s,detail:E,body:r},text:Xe(g,i)}}function Ze(e){if(typeof e!="string"||e==="")return null;let t=e.replace(/\r\n?/gu,`
`).split(`
`),r=-1;for(let u=0;u<t.length;u+=1)if(t[u]==="{"){r=u;break}if(r<1)return null;let i=/^\[([^\]\n]+)\]$/u.exec(t[r-1]??"");if(i===null)return null;let s;try{s=JSON.parse(t.slice(r).join(`
`))}catch{return null}if(!s||typeof s!="object"||Array.isArray(s)||s.format!==Be||typeof s.path!="string"||typeof s.text!="string")return null;let k=typeof s.comment=="string"?s.comment.trim():"",g=i[1].trim();if(k===""||g==="")return null;let E=s.path.split(/[\\/]/u).filter(Boolean).pop();return{label:g,title:E||s.path||"document.docx",detail:We(s.text),body:k,truncated:s.truncated===!0}}function $t(e){return e.replace(/\r\n?/gu,`
`).replace(/^ {0,3}>[ \t]?/gmu,"")}var Kt={id:Le,order:-100,match(e,t){let r=/^ {0,3}>[^\r\n]*(?:\r?\n {0,3}>[^\r\n]*)*/gmu;for(let i of e.matchAll(r)){let s=i.index,k=s+i[0].length;if(s<t)continue;let g=Ze($t(i[0]));if(g!==null)return{id:Le,start:s,end:k,data:g}}}};function et(e){if(!e||e.key!=="Enter"||e.shiftKey||e.ctrlKey||e.altKey||e.metaKey)return!1;let t=e.nativeEvent??e;return!(t?.isComposing===!0||e.isComposing===!0||t?.keyCode===229||e.keyCode===229)}var Qt="m14.88.28.35 1.07a2.2 2.2 0 0 0 1.4 1.4l1.07.35h.02a.42.42 0 0 1 0 .8l-1.07.35a2.2 2.2 0 0 0-1.4 1.4l-.35 1.07a.42.42 0 0 1-.8 0l-.35-1.07a2.2 2.2 0 0 0-1.4-1.4l-1.07-.35a.42.42 0 0 1 0-.8l1.07-.35a2.2 2.2 0 0 0 1.38-1.4l.35-1.07a.42.42 0 0 1 .8 0m4.9 7.93-.76-.25a1.6 1.6 0 0 1-1-1l-.25-.76a.3.3 0 0 0-.57 0l-.25.77a1.6 1.6 0 0 1-.98 1l-.77.24a.3.3 0 0 0 0 .57l.77.25a1.6 1.6 0 0 1 1 1l.24.77a.3.3 0 0 0 .58 0l.24-.77a1.6 1.6 0 0 1 1-1l.77-.24a.3.3 0 0 0 0-.57zM17.5 12q-.4 0-.73-.22a7 7 0 0 1-10.2 4.33l-.08-.04-.1-.02h-.18l-3.02.76.75-3.02.02-.1a.5.5 0 0 0-.07-.27A7 7 0 0 1 10.1 3a1.4 1.4 0 0 1 .86-.85l.22-.07A8 8 0 0 0 2 10v.35l.03.38q.15 1.53.83 2.89l.06.12-.9 3.64-.02.08v.08c.03.3.31.52.62.45l3.65-.91.12.06a8 8 0 0 0 11.37-5.16z",Wt="M3.37 10.17a.5.5 0 0 0-.74.66l4 4.5c.19.22.52.23.72.02l10.5-10.5a.5.5 0 0 0-.7-.7L7.02 14.27z",Vt="m4.09 4.22.06-.07a.5.5 0 0 1 .63-.06l.07.06L10 9.29l5.15-5.14a.5.5 0 0 1 .63-.06l.07.06c.18.17.2.44.06.63l-.06.07L10.71 10l5.14 5.15c.18.17.2.44.06.63l-.06.07a.5.5 0 0 1-.63.06l-.07-.06L10 10.71l-5.15 5.14a.5.5 0 0 1-.63.06l-.07-.06a.5.5 0 0 1-.06-.63l.06-.07L9.29 10 4.15 4.85a.5.5 0 0 1-.06-.63l.06-.07z";function De({className:e,children:t}){return(0,o.jsx)("svg",{className:e,viewBox:"0 0 20 20",fill:"currentColor","aria-hidden":"true",focusable:"false",children:t})}function Ue({className:e}){return(0,o.jsx)(De,{className:e,children:(0,o.jsx)("path",{d:Qt})})}function we(e){return e instanceof Error?e.message:typeof e=="string"?e:e&&typeof e.message=="string"?e.message:""}var Me=class extends n.Component{constructor(t){super(t),this.state={error:null}}static getDerivedStateFromError(t){return{error:t}}componentDidCatch(t){console.error("[dsh-simple-office] DOCX view crashed",t)}render(){return this.state.error!==null?this.props.fallback(this.state.error):this.props.children}};function qe({label:e}){return(0,o.jsxs)("div",{className:"dsh-simple-office-state",role:"status","aria-live":"polite",children:[(0,o.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}),(0,o.jsx)("span",{children:e})]})}function Ne({title:e,hint:t,detail:r,actionLabel:i,onAction:s}){return(0,o.jsxs)("div",{className:"dsh-simple-office-state",role:"alert",children:[(0,o.jsx)("div",{className:"dsh-simple-office-state-title",children:e}),t?(0,o.jsx)("p",{className:"dsh-simple-office-hint",children:t}):null,r?(0,o.jsx)("code",{className:"dsh-simple-office-detail",children:r}):null,s&&i?(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:s,children:i}):null]})}function Yt(e){e.effect(()=>e.locale.register(me,{zh:ue,en:he}),"dsh-simple-office: dictionaries");let t=e.locale.bind(me);e.effect(()=>e.uiConversation.userText.register(Kt),"dsh-simple-office: sent selection quote rule"),e.effect(()=>e.documentPreviews.register({id:Oe,extensions:["docx"],binaryExtensions:["docx"],priority:"extension",title:()=>t("renderer.title"),loading:"renderer",wrap:!1}),"dsh-simple-office: docx preview definition");let r={subscribe:u=>e.on("theme/change",()=>{u()}),get:()=>e.theme.getTheme().active.colorScheme==="dark"?"dark":"light"},i={subscribe:u=>e.on("locale/change",()=>{u()}),get:()=>e.locale.getLocale().active},s=Ht();function k(u){let{resourceAddress:l,content:m,t:_}=u,v=u.useTabInfo(),C=v.tab.signal,y=n.useSyncExternalStore(r.subscribe,r.get,r.get),P=n.useSyncExternalStore(i.subscribe,i.get,i.get),c=n.useMemo(()=>typeof _=="function"?_:a=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?ue:he)[a]??a,[_]),R=n.useMemo(()=>xe(l),[l]),B=n.useMemo(()=>Ke(R),[R]),z=n.useId(),M=u.sessionId??(R===null?null:R.sessionId),I=u.inputActions,G=typeof u.useInput=="function"?u.useInput(a=>a!==void 0):I!==void 0;n.useEffect(()=>{if(!(!M||!I||!G))return s.retainActions(M,I)},[s,I,G,M]);let O=n.useRef({});O.current={owner:z,sessionId:M,visible:v.tab.visible,filePath:R===null?"document.docx":R.path,fileName:R===null?"document.docx":R.path.split("/").pop()||R.path};let j=m&&m.kind==="renderer"?m:null,A=j===null?-1:j.revision,f=m?m.kind:"none",[p,x]=n.useState({phase:"loading",bytes:null,error:"",problem:""}),T=n.useRef(p);T.current=p;let[q,X]=n.useState({phase:"loading",Component:null,error:"",retryable:!1}),[se,le]=n.useState(0),[K,Q]=n.useState(!1),W=n.useRef(!1),[d,V]=n.useState(!1),b=n.useRef(!1),[J,S]=n.useState(""),[Z,$]=n.useState(!1),[Y,be]=n.useState(!1),[tt,ot]=n.useState(null),oe=n.useRef(!1);oe.current=Y;let H=n.useRef(j);H.current=j;let te=n.useRef(null),re=n.useRef(null),ne=n.useRef(void 0),fe=n.useRef(null),pe=n.useRef(null),Fe=n.useRef({key:null,id:null}),it=n.useCallback(a=>{let h=O.current;if(!a||!h.visible||!h.sessionId){s.clearSelection(h.owner);return}let F="",N=null,w=null;try{w=typeof a.getSelectionRange=="function"?a.getSelectionRange():null;let ee=w!==null&&w.anchor.blockId===w.head.blockId&&w.anchor.offset===w.head.offset;if(!w||ee){s.clearSelection(h.owner);return}F=typeof a.query=="function"?a.query({type:"selectedText"}):"",N=typeof a.getCaretRect=="function"?a.getCaretRect():null}catch(ee){console.error("[dsh-simple-office] reading the selection failed",ee),s.clearSelection(h.owner);return}let L=typeof F=="string"?F:"";if(L.trim()===""||!N){s.clearSelection(h.owner);return}let Te={anchor:{blockId:w.anchor.blockId,offset:w.anchor.offset},head:{blockId:w.head.blockId,offset:w.head.offset},...w.scope?{scope:{...w.scope}}:{}},ce=h.owner,D=h.sessionId,ie=h.filePath,ae=h.fileName,Ee=`${D??""}\0${ie}`,Ce=typeof a.retainSelection=="function"?()=>{try{return a.retainSelection()}catch(ee){return console.error("[dsh-simple-office] retaining the selection failed",ee),null}}:null,ft=typeof a.releaseSelection=="function"?ee=>{try{a.releaseSelection(ee)}catch(U){console.error("[dsh-simple-office] releasing the selection failed",U)}}:null,pt=()=>{let ee=[];try{let U=typeof a.getParagraphs=="function"?a.getParagraphs():[];Array.isArray(U)&&(ee=U.map(ye=>({blockId:ye&&ye.blockId,text:ye&&ye.text})))}catch(U){console.error("[dsh-simple-office] reading the paragraph model failed",U)}try{let U=Fe.current;return(U.key!==Ee||typeof U.id!="string"||U.id==="")&&(U={key:Ee,id:jt()},Fe.current=U),Ve({paragraphs:ee,range:Te,selectedText:L,path:pe.current||ie,fileId:U.id,fileVersion:ne.current,dirty:W.current,timestamp:Date.now()})}catch(U){return console.error("[dsh-simple-office] building the selection reference failed",U),null}};s.setSelection({owner:ce,sessionId:D,filePath:ie,fileName:ae,rect:{x:N.x,y:N.y,width:N.width,height:N.height,top:N.top,right:N.right,bottom:N.bottom,left:N.left},retain:Ce,release:ft,prepare:pt})},[]);n.useEffect(()=>{let a=!0;return X({phase:"loading",Component:null,error:"",retryable:!1}),Pt().then(h=>{if(!a)return;let F=h&&h.DocxEditorBody;if(typeof F!="function"){X({phase:"error",Component:null,retryable:!1,error:"client.docx.js did not export DocxEditorBody"});return}X({phase:"ready",Component:F,error:"",retryable:!1})},h=>{a&&X({phase:"error",Component:null,error:we(h),retryable:!0})}),()=>{a=!1}},[se]),n.useEffect(()=>{if(j===null)return;let a=fe.current===l;if(T.current.phase==="ready"&&a){if(b.current){te.current=j;return}if(W.current){te.current=j,$(!0);return}}let h=!0,F=new AbortController,N=()=>{F.abort()};C.aborted?N():C.addEventListener("abort",N,{once:!0}),W.current=!1,b.current=!1,oe.current=!1,te.current=null,re.current=null,ne.current=void 0,pe.current=null,Q(!1),V(!1),$(!1),S(""),be(!1),x({phase:"loading",bytes:null,error:"",problem:""}),s.clearSelection(z);let w=xe(l);return w===null?(H.current&&H.current.failed(),fe.current=l,x({phase:"error",bytes:null,error:"",problem:"address"})):e.remote.workspaceFiles.readBytes(w.sessionId,Ae(w),{},F.signal).then(L=>{!h||F.signal.aborted||(L.ok?(ne.current=L.value.version,pe.current=typeof L.value.absolutePath=="string"?L.value.absolutePath:null,fe.current=l,te.current=null,H.current&&H.current.loaded(L.value.version),x({phase:"ready",bytes:L.value.data,error:"",problem:""})):(H.current&&H.current.failed(),fe.current=l,x({phase:"error",bytes:null,error:we(L.error&&L.error.message),problem:"read"})))},L=>{!h||F.signal.aborted||(H.current&&H.current.failed(),fe.current=l,x({phase:"error",bytes:null,error:we(L),problem:"read"}))}),()=>{h=!1,F.abort(),C.removeEventListener("abort",N)}},[f,A,l,C,z]),n.useEffect(()=>()=>{s.clearSelection(z)},[p.phase,q.phase,v.tab.visible,z,s]),n.useEffect(()=>{if(!K||typeof window>"u")return;let a=h=>{h.preventDefault(),h.returnValue=""};return window.addEventListener("beforeunload",a),()=>window.removeEventListener("beforeunload",a)},[K]);let st=n.useCallback(a=>{re.current=a},[]),rt=n.useCallback(a=>{a&&a.source||(W.current||(W.current=!0,Q(!0)),S(""))},[]),Se=()=>{b.current||oe.current||(W.current=!1,re.current=null,ne.current=void 0,pe.current=null,te.current=null,Q(!1),$(!1),S(""),x({phase:"loading",bytes:null,error:"",problem:""}),s.clearSelection(z),H.current&&H.current.reload())},nt=()=>{if(b.current||oe.current)return;let a=xe(l);if(a===null){S(c("docx.badAddress"));return}oe.current=!0,be(!0),e.remote.workspaceFiles.stat(a.sessionId,Ae(a),C).then(h=>{if(!C.aborted){if(oe.current=!1,be(!1),!h.ok){console.error("[dsh-simple-office] could not read the external file version",h.error),S(c("docx.versionUnavailable"));return}ne.current=h.value.version,typeof h.value.absolutePath=="string"&&(pe.current=h.value.absolutePath),te.current=null,H.current&&H.current.loaded(h.value.version),$(!1),S("")}},h=>{C.aborted||(oe.current=!1,be(!1),console.error("[dsh-simple-office] could not read the external file version",h),S(c("docx.versionUnavailable")))})};async function _e(){if(!W.current||b.current||oe.current||Z)return;let a=re.current,h=xe(l),F=ne.current;if(!a||typeof a.save!="function"){S(c("docx.editorNotReady"));return}if(h===null){S(c("docx.badAddress"));return}if(h.hostId!==void 0){S(c("docx.saveRemoteUnsupported"));return}if(typeof F!="string"||F===""){S(c("docx.versionUnavailable"));return}let N=null;try{N=typeof a.getDocumentHandle=="function"?a.getDocumentHandle():null}catch{N=null}b.current=!0,V(!0),S("");let w="";try{let L=await a.save();if(!(L instanceof ArrayBuffer)||L.byteLength===0)throw new Error("the editor returned no DOCX bytes");let Te=new URLSearchParams({sessionId:h.sessionId,path:h.path,expectedVersion:F}),ce=await fetch(`${Rt}?${Te.toString()}`,{method:"POST",headers:{"content-type":"application/octet-stream"},body:L,signal:C}),D=null;try{D=await ce.json()}catch{D=null}if(!ce.ok||!D||D.ok!==!0){if(w=D&&typeof D.code=="string"?D.code:"",w!=="stale")if(w==="sandbox"||w==="permission")S(c("docx.saveDenied"));else if(w==="not-found")S(c("docx.fileMissing"));else{let Ce=D&&typeof D.message=="string"&&D.message!==""?D.message:`HTTP ${ce.status}`;S(`${c("docx.saveFailed")} (${Ce})`)}console.error("[dsh-simple-office] save failed",{status:ce.status,code:w,message:D&&D.message});return}let ie=D.version;if(typeof ie!="string"||ie==="")throw new Error("the save response did not include a new file version");ne.current=ie,te.current=null,H.current&&H.current.loaded(ie);let ae=null;try{ae=re.current&&typeof re.current.getDocumentHandle=="function"?re.current.getDocumentHandle():null}catch{ae=null}N!==null&&ae!==null&&N.loadId===ae.loadId&&N.revision===ae.revision&&(W.current=!1,Q(!1)),S("")}catch(L){if(C.aborted)return;w===""&&(console.error("[dsh-simple-office] save request failed",L),S(c("docx.saveFailed")))}finally{b.current=!1,C.aborted||(V(!1),(w==="stale"||te.current!==null)&&(te.current=null,$(!0)))}}let at=a=>{!(a.ctrlKey||a.metaKey)||a.altKey||a.shiftKey||a.key.toLowerCase()==="s"&&(a.preventDefault(),a.stopPropagation(),_e())},lt=K&&!d&&!Y&&!Z,de;if(p.phase==="error"){let a=p.problem==="address";de=(0,o.jsx)(Ne,{title:c(a?"docx.badAddressTitle":"docx.readFailedTitle"),hint:c(a?"docx.badAddressHint":"docx.readFailedHint"),detail:p.error,actionLabel:a?void 0:c("docx.retry"),onAction:a?void 0:Se})}else if(p.phase==="loading")de=(0,o.jsx)(qe,{label:c("docx.loading")});else if(q.phase==="error")de=(0,o.jsx)(Ne,{title:c("docx.editorFailedTitle"),hint:c("docx.editorFailedHint"),detail:q.error,actionLabel:q.retryable?c("docx.retry"):void 0,onAction:q.retryable?()=>{le(a=>a+1)}:void 0});else if(q.phase==="loading")de=(0,o.jsx)(qe,{label:c("docx.loadingEditor")});else{let a=q.Component;de=(0,o.jsx)(Me,{fallback:h=>(0,o.jsx)(Ne,{title:c("docx.crashedTitle"),hint:c("docx.crashedHint"),detail:we(h),actionLabel:c("docx.retry"),onAction:Se}),children:(0,o.jsx)(a,{bytes:p.bytes,colorMode:y,locale:P,onReady:st,onChange:rt,onSelectionChange:it,viewStateKey:B,zoomPortalTarget:tt})},l)}let dt=p.phase==="ready"&&q.phase==="ready",ct=!lt;return(0,o.jsxs)("div",{className:"dsh-simple-office-root",onKeyDownCapture:at,onScrollCapture:()=>{s.clearSelection(z)},children:[(0,o.jsx)("style",{"data-dsh-simple-office":"shell",children:Ie}),dt?(0,o.jsxs)("div",{className:"dsh-simple-office-bar",children:[(0,o.jsxs)("div",{className:"dsh-simple-office-status",children:[(0,o.jsx)("span",{className:"dsh-simple-office-dot","data-dirty":K?"true":void 0,"data-saving":d?"true":void 0,"aria-hidden":"true"}),(0,o.jsx)("span",{children:c(d?"docx.saving":K?"docx.unsaved":"docx.saved")})]}),(0,o.jsxs)("div",{className:"dsh-simple-office-bar-actions",children:[(0,o.jsx)("div",{ref:ot,className:"dsh-simple-office-zoom-slot"}),(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-icon-button is-save",title:c(d?"docx.saving":"docx.save"),"aria-label":c(d?"docx.saving":"docx.save"),disabled:ct,"aria-keyshortcuts":"Control+S Meta+S",onClick:()=>{_e()},children:d?(0,o.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}):(0,o.jsxs)("svg",{viewBox:"0 0 24 24",width:"16",height:"16",fill:"none",stroke:"currentColor",strokeWidth:"1.8",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,o.jsx)("path",{d:"M5 3h11l3 3v15H5z"}),(0,o.jsx)("path",{d:"M8 3v6h7V3"}),(0,o.jsx)("rect",{x:"8",y:"13",width:"8",height:"8",rx:"1"})]})})]})]}):null,Z?(0,o.jsxs)("div",{className:"dsh-simple-office-conflict",role:"alert",children:[(0,o.jsx)("div",{className:"dsh-simple-office-conflict-title",children:c("docx.externalChangeTitle")}),(0,o.jsx)("p",{className:"dsh-simple-office-conflict-hint",children:c("docx.externalChangeHint")}),(0,o.jsxs)("div",{className:"dsh-simple-office-conflict-actions",children:[(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:Se,disabled:d||Y,children:c("docx.reloadDiscard")}),(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:nt,disabled:d||Y,children:c(Y?"docx.conflictBusy":"docx.keepMine")})]})]}):null,J?(0,o.jsx)("div",{className:"dsh-simple-office-save-error",role:"alert",children:J}):null,de]})}function g(u){let l=u.node&&typeof u.node.data=="object"&&u.node.data!==null?u.node.data:{},m=typeof u.t=="function"?u.t:f=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?ue:he)[f]??f,_=typeof l.label=="string"&&l.label!==""?l.label:m("ai.selectionLabel"),v=typeof l.title=="string"&&l.title!==""?l.title:"document.docx",C=typeof l.detail=="string"?l.detail:"",y=typeof l.body=="string"?l.body:"",P=`${C}${l.truncated===!0?` ${m("ai.selectionTruncated")}`:""}`.trim(),c=typeof u.useDocumentPortal=="function"?u.useDocumentPortal():null,R=n.useRef(null),B=n.useRef(null),[z,M]=n.useState(null),I=n.useCallback(()=>{B.current!==null&&(clearTimeout(B.current),B.current=null)},[]),G=n.useCallback(()=>{I(),B.current=setTimeout(()=>{B.current=null,M(null)},120)},[I]),O=n.useCallback(()=>{I();let f=R.current;if(f===null||typeof window>"u")return;let p=f.getBoundingClientRect(),x=8,T=8,q=Math.min(320,Math.max(120,window.innerWidth-x*2)),X=Math.min(Math.max(x,p.left),Math.max(x,window.innerWidth-q-x)),se=Math.max(0,window.innerHeight-p.bottom-x-T),le=Math.max(0,p.top-x-T),K=se<160&&le>se,Q=Math.min(420,Math.max(96,K?le:se));M(K?{left:X,bottom:window.innerHeight-p.top+T,width:q,maxHeight:Q}:{left:X,top:p.bottom+T,width:q,maxHeight:Q})},[I]),j=n.useCallback(f=>{f.pointerType!=="touch"&&O()},[O]);n.useEffect(()=>()=>I(),[I]),n.useEffect(()=>{if(z===null)return;let f=()=>{M(null)};return window.addEventListener("scroll",f,!0),window.addEventListener("resize",f),()=>{window.removeEventListener("scroll",f,!0),window.removeEventListener("resize",f)}},[z]);let A=z===null?null:(0,o.jsxs)("span",{className:"dsh-simple-office-sent-quote-card",style:{...At,...z},"aria-hidden":"true",onPointerEnter:I,onPointerLeave:G,children:[(0,o.jsx)("span",{style:Dt,children:v}),P===""?null:(0,o.jsx)("span",{style:Mt,children:P}),(0,o.jsx)("span",{style:Ft,children:y})]});return(0,o.jsxs)(o.Fragment,{children:[(0,o.jsxs)("span",{ref:R,className:"dsh-simple-office-sent-quote",style:Ct,onPointerEnter:j,onPointerLeave:G,children:[(0,o.jsx)("span",{className:"dsh-simple-office-sent-quote-mark",style:It,"aria-hidden":"true",children:"“"}),(0,o.jsxs)("span",{className:"dsh-simple-office-sent-quote-source",style:Nt,children:[(0,o.jsx)("span",{"aria-hidden":"true",children:_}),(0,o.jsx)("span",{className:"dsh-simple-office-sent-quote-sr",style:Lt,children:P===""?v:`${v} ${P}`})," ",(0,o.jsx)("span",{className:"dsh-simple-office-sent-quote-body",style:zt,children:y})]})]}),A===null?null:c===null?A:(0,o.jsx)(c,{children:A})]})}function E(u){let l=n.useSyncExternalStore(s.subscribe,s.getSnapshot,s.getSnapshot),m=typeof u.t=="function"?u.t:d=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?ue:he)[d]??d,_=typeof u.useDocumentPortal=="function"?u.useDocumentPortal():null,[v,C]=n.useState(null),[y,P]=n.useState(""),[c,R]=n.useState(""),B=n.useRef(null),z=n.useRef(null),M=n.useRef(null),I=n.useRef(!1),G=n.useRef(null),O=n.useId(),j=n.useId(),A=l.selection,f=A===null?void 0:s.actionsFor(A.sessionId),p=n.useCallback(()=>{let d=G.current;G.current=null,d&&typeof d.selection.release=="function"&&d.selection.release(d.pin)},[]);n.useEffect(()=>()=>{p()},[p]),n.useEffect(()=>{if(!v)return;M.current=typeof document>"u"?null:document.activeElement;let d=typeof requestAnimationFrame=="function"?requestAnimationFrame(()=>{z.current?.focus()}):null;return()=>{d!==null&&typeof cancelAnimationFrame=="function"&&cancelAnimationFrame(d)}},[v]),n.useEffect(()=>{if(v||!I.current)return;I.current=!1;let d=M.current;M.current=null,d&&d.isConnected&&typeof d.focus=="function"&&d.focus()},[v]);let x=()=>{if(!A||!f)return;p();let d=typeof A.retain=="function"?A.retain():null;G.current=d==null?null:{selection:A,pin:d},P(""),R(""),I.current=!1,C(A)},T=d=>{p(),I.current=d,R(""),C(null)},q=()=>{if(!v)return;let d=s.actionsFor(v.sessionId);if(!d){R(m("ai.composerUnavailable"));return}let V=y.trim();if(V==="")return;let b=null;try{b=typeof v.prepare=="function"?v.prepare():null}catch(Z){console.error("[dsh-simple-office] preparing the selection reference failed",Z)}if(!b||!b.payload){R(m("ai.insertFailed"));return}let J=Je(b,{comment:V,label:m("ai.selectionLabel"),title:v.fileName||v.filePath||"document.docx",truncatedLabel:m("ai.selectionTruncated")});if(J===null){R(m("ai.insertFailed"));return}if(!Ye(d,{text:J.text,summary:J.summary})){R(m("ai.insertFailed"));return}p(),s.clearSelection(v.owner),I.current=!1,C(null),P(""),R("")},X=()=>{q()},se=d=>{et(d)&&(d.preventDefault(),X())},le=d=>{if(d.key==="Escape"){d.preventDefault(),d.stopPropagation(),T(!0);return}if(d.key!=="Tab")return;let V=B.current;if(!V)return;let b=Array.from(V.querySelectorAll("button:not([disabled]), textarea:not([disabled])")).filter(Y=>Y instanceof HTMLElement);if(b.length===0){d.preventDefault();return}let J=b[0],S=b[b.length-1],Z=typeof document>"u"?null:document.activeElement,$=Z===null?-1:b.indexOf(Z);d.shiftKey?$<=0&&(d.preventDefault(),S.focus()):($===-1||$===b.length-1)&&(d.preventDefault(),J.focus())},K=null;if(A&&f&&A.rect){let d=typeof window>"u"?1024:window.innerWidth,V=typeof window>"u"?768:window.innerHeight,b=A.rect,J=typeof b.right=="number"?b.right:b.x+(b.width||0),S=typeof b.bottom=="number"?b.bottom:b.y+(b.height||0),Z=Math.min(Math.max(8,J+4),Math.max(8,d-76)),$=S+6;$+30>V-8&&($=Math.max(8,b.y-36)),K=(0,o.jsxs)("button",{type:"button",className:"dsh-simple-office-ai-button",style:{left:`${Z}px`,top:`${$}px`},"aria-label":m("ai.buttonAria"),"aria-haspopup":"dialog",onPointerDown:Y=>{Y.pointerType==="mouse"&&Y.preventDefault()},onMouseDown:Y=>{Y.preventDefault()},onClick:x,children:[(0,o.jsx)(Ue,{className:"dsh-simple-office-ai-icon"}),m("ai.buttonLabel")]})}let Q=null;if(v&&(Q=(0,o.jsxs)("div",{ref:B,className:"dsh-simple-office-ai-layer",role:"presentation",onKeyDownCapture:le,children:[(0,o.jsx)("div",{className:"dsh-simple-office-ai-mask","aria-hidden":"true",onMouseDown:d=>{d.target===d.currentTarget&&T(!0)}}),(0,o.jsxs)("div",{className:"dsh-simple-office-ai-dialog",role:"dialog","aria-modal":"true","aria-labelledby":O,tabIndex:-1,children:[(0,o.jsxs)("div",{className:"dsh-simple-office-ai-header",children:[(0,o.jsxs)("div",{className:"dsh-simple-office-ai-heading",children:[(0,o.jsx)("span",{className:"dsh-simple-office-ai-badge","aria-hidden":"true",children:(0,o.jsx)(Ue,{className:"dsh-simple-office-ai-badge-icon"})}),(0,o.jsx)("h2",{id:O,className:"dsh-simple-office-ai-title",children:m("ai.dialogTitle")})]}),(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-ai-close","aria-label":m("ai.dialogClose"),onClick:()=>T(!0),children:(0,o.jsx)(De,{className:"dsh-simple-office-ai-close-icon",children:(0,o.jsx)("path",{d:Vt})})})]}),(0,o.jsx)("textarea",{ref:z,className:"dsh-simple-office-ai-textarea",rows:4,"aria-label":m("ai.instructionPlaceholder"),"aria-describedby":j,value:y,placeholder:m("ai.instructionPlaceholder"),enterKeyHint:"done",onKeyDown:se,onChange:d=>{P(d.target.value),c!==""&&R("")}}),c!==""?(0,o.jsx)("p",{className:"dsh-simple-office-ai-error",role:"alert",children:c}):null,(0,o.jsxs)("div",{className:"dsh-simple-office-ai-footer",children:[(0,o.jsx)("p",{id:j,className:"dsh-simple-office-ai-shortcuts",children:m("ai.keyboardHint")}),(0,o.jsxs)("div",{className:"dsh-simple-office-ai-actions",children:[(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:()=>T(!0),children:m("ai.cancel")}),(0,o.jsxs)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:X,disabled:y.trim()==="",children:[(0,o.jsx)(De,{className:"dsh-simple-office-ai-button-icon",children:(0,o.jsx)("path",{d:Wt})}),m("ai.confirm")]})]})]})]})]})),K===null&&Q===null)return null;let W=Q===null?null:(0,o.jsxs)(o.Fragment,{children:[(0,o.jsx)("style",{"data-dsh-simple-office":"overlay",children:Ie}),Q]});return(0,o.jsxs)(o.Fragment,{children:[K,W===null?null:_===null?W:(0,o.jsx)(_,{children:W})]})}e.effect(()=>e.slots.inject("sidebar.right.tab.document",()=>e.slots.register({name:"sidebar.right.tab.document",key:Oe,locale:me},k)),"dsh-simple-office: docx preview body"),e.effect(()=>e.slots.inject("shell.overlay",()=>e.slots.register({name:"shell.overlay",id:"dsh-simple-office.ai",order:100,locale:me},E)),"dsh-simple-office: AI selection overlay"),e.effect(()=>e.slots.inject("conversation.user.text.node",()=>e.slots.register({name:"conversation.user.text.node",key:Le,priority:100,locale:me},g)),"dsh-simple-office: sent selection quote")}

return module.exports;}});
