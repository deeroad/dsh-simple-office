window.__ModuleLoader__.load({id:"dsh-simple-office",factory:require=>{var module={exports:{}};var exports=module.exports;var ft=Object.create;var ve=Object.defineProperty;var pt=Object.getOwnPropertyDescriptor;var ut=Object.getOwnPropertyNames;var ht=Object.getPrototypeOf,mt=Object.prototype.hasOwnProperty;var gt=(e,t)=>{for(var s in t)ve(e,s,{get:t[s],enumerable:!0})},Pe=(e,t,s,r)=>{if(t&&typeof t=="object"||typeof t=="function")for(let o of ut(t))!mt.call(e,o)&&o!==s&&ve(e,o,{get:()=>t[o],enumerable:!(r=pt(t,o))||r.enumerable});return e};var xt=(e,t,s)=>(s=e!=null?ft(ht(e)):{},Pe(t||!e||!e.__esModule?ve(s,"default",{value:e,enumerable:!0}):s,e)),bt=e=>Pe(ve({},"__esModule",{value:!0}),e);var Vt={};gt(Vt,{appendQuoteToComposer:()=>Ye,apply:()=>Wt,buildSelectionReference:()=>Ve,composeSelectionQuote:()=>Je,formatFileMentionForPath:()=>Ge,formatSelectionQuote:()=>Xe,inject:()=>Mt,isConfirmEnter:()=>et,parseSelectionQuoteText:()=>Ze,parseSessionFileAddress:()=>be,truncateSelectionText:()=>Re,viewStateKeyFor:()=>Ke,workspaceLocationOf:()=>Ae});module.exports=bt(Vt);var n=xt(require("react"),1);var Ie=`.dsh-simple-office-root {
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
`;var he={"renderer.title":"Simple Office","docx.loading":"正在打开文档…","docx.loadingEditor":"正在加载编辑器…","docx.readFailedTitle":"无法读取文档","docx.readFailedHint":"请检查文件是否仍然存在且可读取，然后重试。","docx.editorFailedTitle":"无法加载文档编辑器","docx.editorFailedHint":"文档内容已读取，但编辑器模块加载失败。请重试或刷新页面。","docx.badAddressTitle":"无法打开这个文档","docx.badAddressHint":"当前标签页没有指向本会话中的文件。","docx.badAddress":"无法识别当前会话中的文档地址。","docx.crashedTitle":"文档视图出现异常","docx.crashedHint":"请尝试重新加载文档；如果持续失败，文件可能包含暂不支持的格式。","docx.retry":"重试","docx.save":"保存","docx.saving":"保存中…","docx.saved":"已保存","docx.unsaved":"未保存","docx.saveDenied":"当前会话没有写入这个文件的权限。","docx.fileMissing":"文件已不存在，无法保存。","docx.saveRemoteUnsupported":"当前版本暂不支持保存远程执行主机上的文件。","docx.saveFailed":"保存失败，请重试。","docx.editorNotReady":"编辑器尚未准备好，请稍后再试。","docx.versionUnavailable":"无法获取当前文件版本，请重新打开文档后再试。","docx.externalChangeTitle":"文件已在外部修改","docx.externalChangeHint":"你还有未保存的修改。重新加载会丢弃这些修改；保留我的修改后，下次保存会覆盖磁盘上的版本。","docx.reloadDiscard":"重新加载（丢弃修改）","docx.keepMine":"保留我的修改","docx.conflictBusy":"正在处理…","ai.buttonLabel":"AI编辑","ai.buttonAria":"引用选中的文字并请 AI 编辑","ai.dialogTitle":"AI编辑","ai.dialogClose":"关闭","ai.selectionLabel":"文档选区","ai.selectionTruncated":"（选区已截断）","ai.instructionPlaceholder":"说说你想怎么修改","ai.keyboardHint":"Enter 确定 · Shift+Enter 换行","ai.confirm":"确定","ai.cancel":"取消","ai.composerUnavailable":"当前会话的输入框尚未准备好，请稍后再试。","ai.insertFailed":"没能把选区加入输入框，请重试。"},me={"renderer.title":"Simple Office","docx.loading":"Opening document…","docx.loadingEditor":"Loading the editor…","docx.readFailedTitle":"Couldn't read the document","docx.readFailedHint":"Check that the file still exists and is readable, then try again.","docx.editorFailedTitle":"Couldn't load the document editor","docx.editorFailedHint":"The document was read, but the editor module failed to load. Try again or refresh the page.","docx.badAddressTitle":"Can't open this document","docx.badAddressHint":"This tab doesn't point to a file in the current session.","docx.badAddress":"This document address isn't a file in the current session.","docx.crashedTitle":"The document view stopped","docx.crashedHint":"Try reloading the document. If it keeps failing, the file may use content that is not supported yet.","docx.retry":"Retry","docx.save":"Save","docx.saving":"Saving…","docx.saved":"Saved","docx.unsaved":"Unsaved changes","docx.saveDenied":"This session can't write to this file.","docx.fileMissing":"The file no longer exists, so it could not be saved.","docx.saveRemoteUnsupported":"Saving files on remote execution hosts isn't supported yet.","docx.saveFailed":"Couldn't save. Try again.","docx.editorNotReady":"The editor is not ready yet. Try again in a moment.","docx.versionUnavailable":"The current file version is unavailable. Reopen the document and try again.","docx.externalChangeTitle":"The file changed on disk","docx.externalChangeHint":"You still have unsaved edits. Reloading discards them; keeping your edits means the next save overwrites the version on disk.","docx.reloadDiscard":"Reload (discard edits)","docx.keepMine":"Keep my edits","docx.conflictBusy":"Working…","ai.buttonLabel":"AI Edit","ai.buttonAria":"Quote the selected text and ask AI to edit it","ai.dialogTitle":"AI Edit","ai.dialogClose":"Close","ai.selectionLabel":"Document selection","ai.selectionTruncated":"(selection truncated)","ai.instructionPlaceholder":"Tell me how you want it changed","ai.keyboardHint":"Enter to confirm · Shift+Enter for a new line","ai.confirm":"Confirm","ai.cancel":"Cancel","ai.composerUnavailable":"This session's input box isn't ready yet. Try again in a moment.","ai.insertFailed":"Couldn't add the selection to the input box. Try again."};var i=require("react/jsx-runtime"),ge="simpleOffice",Oe="dsh-simple-office/docx",vt="./client.docx.js",je="dsh-resource://file/",wt="api/simple-office/save",ze=8e3,Be="simple-office/selection@1",$e=120,kt=180,Le="simpleOfficeSelection",Rt="body paragraphs in document order (including table-cell paragraphs), joined with one LF",St=Object.freeze({unit:"utf16",projection:Rt,range:"[begin,end)"}),Tt={display:"inline-flex",alignItems:"baseline",gap:4,maxWidth:"100%",color:"var(--dsw-alias-state-business-primary)",fontSize:"var(--dsh-content-font-size, 14px)",lineHeight:"calc(20px + var(--dsh-content-font-delta, 0px))",verticalAlign:"baseline"},Et={flex:"none",alignSelf:"flex-start",fontFamily:'Georgia, "Times New Roman", serif',fontSize:20,fontWeight:700,lineHeight:1},Ct={minWidth:0,whiteSpace:"normal"},It={color:"var(--dsw-alias-label-secondary)",overflowWrap:"anywhere",whiteSpace:"pre-wrap"},Nt={position:"absolute",width:1,height:1,overflow:"hidden",clip:"rect(0 0 0 0)",whiteSpace:"nowrap"},zt={position:"fixed",zIndex:100,boxSizing:"border-box",display:"flex",flexDirection:"column",gap:4,padding:"8px 10px",borderRadius:"var(--dsw-radius-lg, 12px)",background:"var(--dsw-alias-hovercard-bg, var(--dsw-alias-bg-layer-1))",boxShadow:"var(--dsw-shadow-lv3)",color:"var(--dsw-alias-label-primary)",fontSize:14,lineHeight:"20px",overflow:"auto",overflowWrap:"anywhere"},Lt={color:"var(--dsw-alias-state-business-primary)"},At={color:"var(--dsw-alias-label-secondary)"},Dt={whiteSpace:"pre-wrap"},Mt=["slots","locale","documentPreviews","remote","remote:workspaceFiles","theme","uiConversation"],xe;function Ft(){if(xe!==void 0)return xe;let e=Promise.resolve().then(()=>require.async(vt)).catch(t=>{throw xe===e&&(xe=void 0),t});return xe=e,e}function be(e){try{if(typeof e!="string"||!e.startsWith(je))return null;let t=e.search(/[?#]/),s=e.slice(je.length,t===-1?void 0:t).split("/");if(s[0]!=="session")return null;let[r,...o]=s.slice(1);if(!r||o.length===0)return null;let b=_t(e,t);return{sessionId:decodeURIComponent(r),path:o.map(decodeURIComponent).join("/"),...b===void 0?{}:{hostId:b}}}catch{return null}}function _t(e,t){if(t===-1||e[t]!=="?")return;let s=e.indexOf("#",t+1),r=e.slice(t+1,s===-1?void 0:s);for(let o of r.split("&")){if(!o.startsWith("host="))continue;let b=decodeURIComponent(o.slice(5));return b===""?void 0:b}}function Ae(e){return e.hostId===void 0?{path:e.path}:{hostId:e.hostId,path:e.path}}function Ke(e){if(!e||typeof e.path!="string"||e.path==="")return"";let t=e.path.startsWith("/")||/^[A-Za-z]:[\\/]/u.test(e.path)||e.path.startsWith("\\\\");return JSON.stringify(t?[e.hostId??null,e.path]:[e.hostId??null,e.sessionId,e.path])}function Pt(){try{let e=globalThis.crypto?.randomUUID?.();if(typeof e=="string"&&e!=="")return e}catch{}return`so-${Date.now().toString(36)}-${Math.random().toString(36).slice(2,10)}`}function Ot(){let e={selection:null,actionsRevision:0},t=new Set,s=new Map,r=()=>{for(let o of[...t])o()};return{subscribe(o){return t.add(o),()=>{t.delete(o)}},getSnapshot(){return e},setSelection(o){e.selection!==o&&(e={...e,selection:o},r())},clearSelection(o){e.selection!==null&&(o!==void 0&&e.selection.owner!==o||(e={...e,selection:null},r()))},setActions(o,b){let N=s.get(o);if(b===void 0){if(N===void 0)return;s.delete(o)}else{if(N===b)return;s.set(o,b)}e={...e,actionsRevision:e.actionsRevision+1},r()},clearActions(o,b){s.get(o)===b&&(s.delete(o),e={...e,actionsRevision:e.actionsRevision+1},r())},actionsFor(o){return s.get(o)}}}function ke(e){return typeof e=="string"?e.replace(/\r\n?/gu,`
`):""}function Qe(e){return e>=55296&&e<=56319}function jt(e){return e>=56320&&e<=57343}function Re(e,t=ze){let s=ke(e),r=Number.isFinite(t)?Math.max(0,Math.trunc(t)):ze;if(s.length<=r)return s;let o=r;return o>0&&Qe(s.charCodeAt(o-1))&&(o-=1),s.slice(0,o)}function Ht(e,t){let s=Math.max(0,Math.min(e.length,t)),r=Math.max(0,s-$e);return r>0&&r<s&&jt(e.charCodeAt(r))&&(r+=1),e.slice(r,s)}function Ut(e,t){let s=Math.max(0,Math.min(e.length,t)),r=Math.min(e.length,s+$e);return r>s&&r<e.length&&Qe(e.charCodeAt(r-1))&&(r-=1),e.slice(s,r)}function We(e){let t=ke(e).replace(/\s+/gu," ").trim(),s=Re(t,kt);return s.length<t.length?`${s}…`:s}function He(e,t){if(!Number.isFinite(t)||t<0)return null;for(let s=0;s<e.length;s+=1){let r=e[s];if(!(t>r.end))return t<r.start?null:{index:s,offset:t-r.start}}return null}function Ve(e){if(!e||typeof e!="object")return null;let t=ke(e.selectedText);if(t.trim()==="")return null;let s=Number.isFinite(e.limit)?Math.max(1,Math.trunc(e.limit)):ze,r=[],o=0;for(let d of Array.isArray(e.paragraphs)?e.paragraphs:[]){if(!d||typeof d.blockId!="string"||typeof d.text!="string")continue;let u=ke(d.text),x=o,T=x+u.length;r.push({blockId:d.blockId,text:u,start:x,end:T}),o=T+1}let b=new Map;for(let d=0;d<r.length;d+=1)b.has(r[d].blockId)||b.set(r[d].blockId,d);let N=d=>{if(!d||typeof d!="object"||typeof d.blockId!="string"||typeof d.offset!="number"||!Number.isFinite(d.offset))return null;let u=b.get(d.blockId);if(u===void 0)return null;let x=r[u],T=Math.max(0,Math.min(x.text.length,Math.trunc(d.offset)));return{index:u,offset:T,position:x.start+T}},H=N(e.range&&e.range.anchor),$=N(e.range&&e.range.head),l=e.range&&e.range.scope,p=l==null||l.kind==="body",m=H!==null&&$!==null,O=m?Math.min(H.position,$.position):null,k=m?Math.max(H.position,$.position):null,g=null;if(m&&p&&k>O){let u=r.map(x=>x.text).join(`
`).slice(O,k);if(u===t){let x=Re(u,s);g={begin:O,end:O+x.length,text:x}}}let U=g?g.text:Re(t,s),A=U.length<t.length,f=g?g.begin:O,R=g?g.end:k,j=f===null?null:He(r,f),C=R===null?null:He(r,R),K=j===null?"":Ht(r[j.index].text,j.offset),S=C===null||!g&&A?"":Ut(r[C.index].text,C.offset),D;if(g){D=[];for(let d=0;d<r.length;d+=1){let u=r[d],x=Math.max(g.begin,u.start),T=Math.min(g.end,u.end);x<T?D.push({block_id:u.blockId,flattened_index:d,start:x-u.start,end:T-u.start}):u.start===u.end&&u.start>g.begin&&u.start<g.end&&D.push({block_id:u.blockId,flattened_index:d,start:0,end:0})}}let X=typeof e.fileId=="string"?e.fileId:"";return{payload:{format:Be,type:"local",path:typeof e.path=="string"?e.path:"",file_id:X,...typeof e.fileVersion=="string"&&e.fileVersion!==""?{file_version:e.fileVersion}:{},source:"doc",timestamp:typeof e.timestamp=="number"?e.timestamp:Date.now(),...g===null?{}:{rangeId:`${X}#doc!${g.begin}-${g.end}`,ranges:[{begin:g.begin,end:g.end,length:g.text.length}],...D&&D.length>0?{paragraphs:D}:{},coordinate:{...St}},dirty:e.dirty===!0,truncated:A,...A?{full_length:t.length}:{},context_before:K,context_after:S,text:U},text:U,originalLength:t.length,truncated:A,excerpt:We(U)}}function Ye(e,t){if(!e)return!1;let s=String(t&&t.text||"").trim();if(s==="")return!1;try{let r=()=>{try{return typeof e.captureInsertion=="function"?e.captureInsertion():null}catch{return null}},o=l=>{if(!l)return null;let p=typeof l.end=="number"?l.end:l.start;return typeof p!="number"?l:{...l,start:p,end:p}},b=l=>{if(typeof e.insertText!="function")return!1;for(let p=0;p<2;p+=1){let m=o(r());if(!m)return!1;if(e.insertText(l,m)!==!1)return!0}return!1};(()=>{let l=r();return!!(l&&(typeof l.start=="number"&&l.start>0||typeof l.start=="number"&&typeof l.end=="number"&&l.end>l.start))})()&&b(`
`);let H=!1;if(typeof e.insertQuote=="function")try{H=e.insertQuote(s,t&&t.summary)!==!1}catch(l){console.error("[dsh-simple-office] insertQuote failed",l),H=!1}if(H)return!0;let $=s.split(`
`).map(l=>l?`> ${l}`:">").join(`
`);return b($)}catch(r){return console.error("[dsh-simple-office] adding the quote failed",r),!1}}function Ge(e){let t=typeof e=="string"?e:"";return t===""||/[\u0000-\u001f\u007f-\u009f"]/u.test(t)?null:/\s/u.test(t)?`@"${t}"`:`@${t}`}function Xe(e,t){if(!e||typeof e!="object")return"";let s=typeof t=="string"&&t!==""?t:"Document selection",r=[],o=Ge(e.path);return o!==null&&r.push(o,""),r.push(`[${s}]`,JSON.stringify(e,null,2)),r.join(`
`)}function Je(e,t){if(!e||typeof e!="object"||!e.payload||typeof e.payload!="object")return null;let s=typeof t?.comment=="string"?t.comment.trim():"";if(s==="")return null;let r=typeof t?.label=="string"&&t.label!==""?t.label:"Document selection",o=typeof t?.title=="string"&&t.title!==""?t.title:"document.docx",b=typeof t?.truncatedLabel=="string"?t.truncatedLabel.trim():"",N={...e.payload,comment:s},H=`${typeof e.excerpt=="string"?e.excerpt:""}${e.truncated&&b!==""?` ${b}`:""}`;return{payload:N,summary:{label:r,title:o,detail:H,body:s},text:Xe(N,r)}}function Ze(e){if(typeof e!="string"||e==="")return null;let t=e.replace(/\r\n?/gu,`
`).split(`
`),s=-1;for(let $=0;$<t.length;$+=1)if(t[$]==="{"){s=$;break}if(s<1)return null;let r=/^\[([^\]\n]+)\]$/u.exec(t[s-1]??"");if(r===null)return null;let o;try{o=JSON.parse(t.slice(s).join(`
`))}catch{return null}if(!o||typeof o!="object"||Array.isArray(o)||o.format!==Be||typeof o.path!="string"||typeof o.text!="string")return null;let b=typeof o.comment=="string"?o.comment.trim():"",N=r[1].trim();if(b===""||N==="")return null;let H=o.path.split(/[\\/]/u).filter(Boolean).pop();return{label:N,title:H||o.path||"document.docx",detail:We(o.text),body:b,truncated:o.truncated===!0}}function qt(e){return e.replace(/\r\n?/gu,`
`).replace(/^ {0,3}>[ \t]?/gmu,"")}var Bt={id:Le,order:-100,match(e,t){let s=/^ {0,3}>[^\r\n]*(?:\r?\n {0,3}>[^\r\n]*)*/gmu;for(let r of e.matchAll(s)){let o=r.index,b=o+r[0].length;if(o<t)continue;let N=Ze(qt(r[0]));if(N!==null)return{id:Le,start:o,end:b,data:N}}}};function et(e){if(!e||e.key!=="Enter"||e.shiftKey||e.ctrlKey||e.altKey||e.metaKey)return!1;let t=e.nativeEvent??e;return!(t?.isComposing===!0||e.isComposing===!0||t?.keyCode===229||e.keyCode===229)}var $t="m14.88.28.35 1.07a2.2 2.2 0 0 0 1.4 1.4l1.07.35h.02a.42.42 0 0 1 0 .8l-1.07.35a2.2 2.2 0 0 0-1.4 1.4l-.35 1.07a.42.42 0 0 1-.8 0l-.35-1.07a2.2 2.2 0 0 0-1.4-1.4l-1.07-.35a.42.42 0 0 1 0-.8l1.07-.35a2.2 2.2 0 0 0 1.38-1.4l.35-1.07a.42.42 0 0 1 .8 0m4.9 7.93-.76-.25a1.6 1.6 0 0 1-1-1l-.25-.76a.3.3 0 0 0-.57 0l-.25.77a1.6 1.6 0 0 1-.98 1l-.77.24a.3.3 0 0 0 0 .57l.77.25a1.6 1.6 0 0 1 1 1l.24.77a.3.3 0 0 0 .58 0l.24-.77a1.6 1.6 0 0 1 1-1l.77-.24a.3.3 0 0 0 0-.57zM17.5 12q-.4 0-.73-.22a7 7 0 0 1-10.2 4.33l-.08-.04-.1-.02h-.18l-3.02.76.75-3.02.02-.1a.5.5 0 0 0-.07-.27A7 7 0 0 1 10.1 3a1.4 1.4 0 0 1 .86-.85l.22-.07A8 8 0 0 0 2 10v.35l.03.38q.15 1.53.83 2.89l.06.12-.9 3.64-.02.08v.08c.03.3.31.52.62.45l3.65-.91.12.06a8 8 0 0 0 11.37-5.16z",Kt="M3.37 10.17a.5.5 0 0 0-.74.66l4 4.5c.19.22.52.23.72.02l10.5-10.5a.5.5 0 0 0-.7-.7L7.02 14.27z",Qt="m4.09 4.22.06-.07a.5.5 0 0 1 .63-.06l.07.06L10 9.29l5.15-5.14a.5.5 0 0 1 .63-.06l.07.06c.18.17.2.44.06.63l-.06.07L10.71 10l5.14 5.15c.18.17.2.44.06.63l-.06.07a.5.5 0 0 1-.63.06l-.07-.06L10 10.71l-5.15 5.14a.5.5 0 0 1-.63.06l-.07-.06a.5.5 0 0 1-.06-.63l.06-.07L9.29 10 4.15 4.85a.5.5 0 0 1-.06-.63l.06-.07z";function De({className:e,children:t}){return(0,i.jsx)("svg",{className:e,viewBox:"0 0 20 20",fill:"currentColor","aria-hidden":"true",focusable:"false",children:t})}function Ue({className:e}){return(0,i.jsx)(De,{className:e,children:(0,i.jsx)("path",{d:$t})})}function we(e){return e instanceof Error?e.message:typeof e=="string"?e:e&&typeof e.message=="string"?e.message:""}var Me=class extends n.Component{constructor(t){super(t),this.state={error:null}}static getDerivedStateFromError(t){return{error:t}}componentDidCatch(t){console.error("[dsh-simple-office] DOCX view crashed",t)}render(){return this.state.error!==null?this.props.fallback(this.state.error):this.props.children}};function qe({label:e}){return(0,i.jsxs)("div",{className:"dsh-simple-office-state",role:"status","aria-live":"polite",children:[(0,i.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}),(0,i.jsx)("span",{children:e})]})}function Ne({title:e,hint:t,detail:s,actionLabel:r,onAction:o}){return(0,i.jsxs)("div",{className:"dsh-simple-office-state",role:"alert",children:[(0,i.jsx)("div",{className:"dsh-simple-office-state-title",children:e}),t?(0,i.jsx)("p",{className:"dsh-simple-office-hint",children:t}):null,s?(0,i.jsx)("code",{className:"dsh-simple-office-detail",children:s}):null,o&&r?(0,i.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:o,children:r}):null]})}function Wt(e){e.effect(()=>e.locale.register(ge,{zh:he,en:me}),"dsh-simple-office: dictionaries");let t=e.locale.bind(ge);e.effect(()=>e.uiConversation.userText.register(Bt),"dsh-simple-office: sent selection quote rule"),e.effect(()=>e.documentPreviews.register({id:Oe,extensions:["docx"],binaryExtensions:["docx"],priority:"extension",title:()=>t("renderer.title"),loading:"renderer",wrap:!1}),"dsh-simple-office: docx preview definition");let s={subscribe:l=>e.on("theme/change",()=>{l()}),get:()=>e.theme.getTheme().active.colorScheme==="dark"?"dark":"light"},r={subscribe:l=>e.on("locale/change",()=>{l()}),get:()=>e.locale.getLocale().active},o=Ot();function b(l){let{resourceAddress:p,content:m,t:O}=l,k=l.useTabInfo(),g=k.tab.signal,U=n.useSyncExternalStore(s.subscribe,s.get,s.get),A=n.useSyncExternalStore(r.subscribe,r.get,r.get),f=n.useMemo(()=>typeof O=="function"?O:a=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?he:me)[a]??a,[O]),R=n.useMemo(()=>be(p),[p]),j=n.useMemo(()=>Ke(R),[R]),C=n.useId(),K=n.useRef({});K.current={owner:C,sessionId:l.sessionId??(R===null?null:R.sessionId),visible:k.tab.visible,filePath:R===null?"document.docx":R.path,fileName:R===null?"document.docx":R.path.split("/").pop()||R.path};let S=m&&m.kind==="renderer"?m:null,D=S===null?-1:S.revision,X=m?m.kind:"none",[M,d]=n.useState({phase:"loading",bytes:null,error:"",problem:""}),u=n.useRef(M);u.current=M;let[x,T]=n.useState({phase:"loading",Component:null,error:"",retryable:!1}),[Q,ne]=n.useState(0),[W,J]=n.useState(!1),q=n.useRef(!1),[F,V]=n.useState(!1),Y=n.useRef(!1),[c,y]=n.useState(""),[w,B]=n.useState(!1),[Z,G]=n.useState(!1),[te,ie]=n.useState(null),se=n.useRef(!1);se.current=Z;let _=n.useRef(S);_.current=S;let oe=n.useRef(null),ae=n.useRef(null),le=n.useRef(void 0),pe=n.useRef(null),ue=n.useRef(null),Fe=n.useRef({key:null,id:null}),tt=n.useCallback(a=>{let h=K.current;if(!a||!h.visible||!h.sessionId){o.clearSelection(h.owner);return}let L="",E=null,v=null;try{v=typeof a.getSelectionRange=="function"?a.getSelectionRange():null;let ee=v!==null&&v.anchor.blockId===v.head.blockId&&v.anchor.offset===v.head.offset;if(!v||ee){o.clearSelection(h.owner);return}L=typeof a.query=="function"?a.query({type:"selectedText"}):"",E=typeof a.getCaretRect=="function"?a.getCaretRect():null}catch(ee){console.error("[dsh-simple-office] reading the selection failed",ee),o.clearSelection(h.owner);return}let I=typeof L=="string"?L:"";if(I.trim()===""||!E){o.clearSelection(h.owner);return}let Te={anchor:{blockId:v.anchor.blockId,offset:v.anchor.offset},head:{blockId:v.head.blockId,offset:v.head.offset},...v.scope?{scope:{...v.scope}}:{}},fe=h.owner,z=h.sessionId,re=h.filePath,de=h.fileName,Ee=`${z??""}\0${re}`,Ce=typeof a.retainSelection=="function"?()=>{try{return a.retainSelection()}catch(ee){return console.error("[dsh-simple-office] retaining the selection failed",ee),null}}:null,dt=typeof a.releaseSelection=="function"?ee=>{try{a.releaseSelection(ee)}catch(P){console.error("[dsh-simple-office] releasing the selection failed",P)}}:null,ct=()=>{let ee=[];try{let P=typeof a.getParagraphs=="function"?a.getParagraphs():[];Array.isArray(P)&&(ee=P.map(ye=>({blockId:ye&&ye.blockId,text:ye&&ye.text})))}catch(P){console.error("[dsh-simple-office] reading the paragraph model failed",P)}try{let P=Fe.current;return(P.key!==Ee||typeof P.id!="string"||P.id==="")&&(P={key:Ee,id:Pt()},Fe.current=P),Ve({paragraphs:ee,range:Te,selectedText:I,path:ue.current||re,fileId:P.id,fileVersion:le.current,dirty:q.current,timestamp:Date.now()})}catch(P){return console.error("[dsh-simple-office] building the selection reference failed",P),null}};o.setSelection({owner:fe,sessionId:z,filePath:re,fileName:de,rect:{x:E.x,y:E.y,width:E.width,height:E.height,top:E.top,right:E.right,bottom:E.bottom,left:E.left},retain:Ce,release:dt,prepare:ct})},[]);n.useEffect(()=>{let a=!0;return T({phase:"loading",Component:null,error:"",retryable:!1}),Ft().then(h=>{if(!a)return;let L=h&&h.DocxEditorBody;if(typeof L!="function"){T({phase:"error",Component:null,retryable:!1,error:"client.docx.js did not export DocxEditorBody"});return}T({phase:"ready",Component:L,error:"",retryable:!1})},h=>{a&&T({phase:"error",Component:null,error:we(h),retryable:!0})}),()=>{a=!1}},[Q]),n.useEffect(()=>{if(S===null)return;let a=pe.current===p;if(u.current.phase==="ready"&&a){if(Y.current){oe.current=S;return}if(q.current){oe.current=S,B(!0);return}}let h=!0,L=new AbortController,E=()=>{L.abort()};g.aborted?E():g.addEventListener("abort",E,{once:!0}),q.current=!1,Y.current=!1,se.current=!1,oe.current=null,ae.current=null,le.current=void 0,ue.current=null,J(!1),V(!1),B(!1),y(""),G(!1),d({phase:"loading",bytes:null,error:"",problem:""}),o.clearSelection(C);let v=be(p);return v===null?(_.current&&_.current.failed(),pe.current=p,d({phase:"error",bytes:null,error:"",problem:"address"})):e.remote.workspaceFiles.readBytes(v.sessionId,Ae(v),{},L.signal).then(I=>{!h||L.signal.aborted||(I.ok?(le.current=I.value.version,ue.current=typeof I.value.absolutePath=="string"?I.value.absolutePath:null,pe.current=p,oe.current=null,_.current&&_.current.loaded(I.value.version),d({phase:"ready",bytes:I.value.data,error:"",problem:""})):(_.current&&_.current.failed(),pe.current=p,d({phase:"error",bytes:null,error:we(I.error&&I.error.message),problem:"read"})))},I=>{!h||L.signal.aborted||(_.current&&_.current.failed(),pe.current=p,d({phase:"error",bytes:null,error:we(I),problem:"read"}))}),()=>{h=!1,L.abort(),g.removeEventListener("abort",E)}},[X,D,p,g,C]),n.useEffect(()=>()=>{o.clearSelection(C)},[M.phase,x.phase,k.tab.visible,C,o]),n.useEffect(()=>{if(!W||typeof window>"u")return;let a=h=>{h.preventDefault(),h.returnValue=""};return window.addEventListener("beforeunload",a),()=>window.removeEventListener("beforeunload",a)},[W]);let ot=n.useCallback(a=>{ae.current=a},[]),it=n.useCallback(a=>{a&&a.source||(q.current||(q.current=!0,J(!0)),y(""))},[]),Se=()=>{Y.current||se.current||(q.current=!1,ae.current=null,le.current=void 0,ue.current=null,oe.current=null,J(!1),B(!1),y(""),d({phase:"loading",bytes:null,error:"",problem:""}),o.clearSelection(C),_.current&&_.current.reload())},st=()=>{if(Y.current||se.current)return;let a=be(p);if(a===null){y(f("docx.badAddress"));return}se.current=!0,G(!0),e.remote.workspaceFiles.stat(a.sessionId,Ae(a),g).then(h=>{if(!g.aborted){if(se.current=!1,G(!1),!h.ok){console.error("[dsh-simple-office] could not read the external file version",h.error),y(f("docx.versionUnavailable"));return}le.current=h.value.version,typeof h.value.absolutePath=="string"&&(ue.current=h.value.absolutePath),oe.current=null,_.current&&_.current.loaded(h.value.version),B(!1),y("")}},h=>{g.aborted||(se.current=!1,G(!1),console.error("[dsh-simple-office] could not read the external file version",h),y(f("docx.versionUnavailable")))})};async function _e(){if(!q.current||Y.current||se.current||w)return;let a=ae.current,h=be(p),L=le.current;if(!a||typeof a.save!="function"){y(f("docx.editorNotReady"));return}if(h===null){y(f("docx.badAddress"));return}if(h.hostId!==void 0){y(f("docx.saveRemoteUnsupported"));return}if(typeof L!="string"||L===""){y(f("docx.versionUnavailable"));return}let E=null;try{E=typeof a.getDocumentHandle=="function"?a.getDocumentHandle():null}catch{E=null}Y.current=!0,V(!0),y("");let v="";try{let I=await a.save();if(!(I instanceof ArrayBuffer)||I.byteLength===0)throw new Error("the editor returned no DOCX bytes");let Te=new URLSearchParams({sessionId:h.sessionId,path:h.path,expectedVersion:L}),fe=await fetch(`${wt}?${Te.toString()}`,{method:"POST",headers:{"content-type":"application/octet-stream"},body:I,signal:g}),z=null;try{z=await fe.json()}catch{z=null}if(!fe.ok||!z||z.ok!==!0){if(v=z&&typeof z.code=="string"?z.code:"",v!=="stale")if(v==="sandbox"||v==="permission")y(f("docx.saveDenied"));else if(v==="not-found")y(f("docx.fileMissing"));else{let Ce=z&&typeof z.message=="string"&&z.message!==""?z.message:`HTTP ${fe.status}`;y(`${f("docx.saveFailed")} (${Ce})`)}console.error("[dsh-simple-office] save failed",{status:fe.status,code:v,message:z&&z.message});return}let re=z.version;if(typeof re!="string"||re==="")throw new Error("the save response did not include a new file version");le.current=re,oe.current=null,_.current&&_.current.loaded(re);let de=null;try{de=ae.current&&typeof ae.current.getDocumentHandle=="function"?ae.current.getDocumentHandle():null}catch{de=null}E!==null&&de!==null&&E.loadId===de.loadId&&E.revision===de.revision&&(q.current=!1,J(!1)),y("")}catch(I){if(g.aborted)return;v===""&&(console.error("[dsh-simple-office] save request failed",I),y(f("docx.saveFailed")))}finally{Y.current=!1,g.aborted||(V(!1),(v==="stale"||oe.current!==null)&&(oe.current=null,B(!0)))}}let rt=a=>{!(a.ctrlKey||a.metaKey)||a.altKey||a.shiftKey||a.key.toLowerCase()==="s"&&(a.preventDefault(),a.stopPropagation(),_e())},nt=W&&!F&&!Z&&!w,ce;if(M.phase==="error"){let a=M.problem==="address";ce=(0,i.jsx)(Ne,{title:f(a?"docx.badAddressTitle":"docx.readFailedTitle"),hint:f(a?"docx.badAddressHint":"docx.readFailedHint"),detail:M.error,actionLabel:a?void 0:f("docx.retry"),onAction:a?void 0:Se})}else if(M.phase==="loading")ce=(0,i.jsx)(qe,{label:f("docx.loading")});else if(x.phase==="error")ce=(0,i.jsx)(Ne,{title:f("docx.editorFailedTitle"),hint:f("docx.editorFailedHint"),detail:x.error,actionLabel:x.retryable?f("docx.retry"):void 0,onAction:x.retryable?()=>{ne(a=>a+1)}:void 0});else if(x.phase==="loading")ce=(0,i.jsx)(qe,{label:f("docx.loadingEditor")});else{let a=x.Component;ce=(0,i.jsx)(Me,{fallback:h=>(0,i.jsx)(Ne,{title:f("docx.crashedTitle"),hint:f("docx.crashedHint"),detail:we(h),actionLabel:f("docx.retry"),onAction:Se}),children:(0,i.jsx)(a,{bytes:M.bytes,colorMode:U,locale:A,onReady:ot,onChange:it,onSelectionChange:tt,viewStateKey:j,zoomPortalTarget:te})},p)}let at=M.phase==="ready"&&x.phase==="ready",lt=!nt;return(0,i.jsxs)("div",{className:"dsh-simple-office-root",onKeyDownCapture:rt,onScrollCapture:()=>{o.clearSelection(C)},children:[(0,i.jsx)("style",{"data-dsh-simple-office":"shell",children:Ie}),at?(0,i.jsxs)("div",{className:"dsh-simple-office-bar",children:[(0,i.jsxs)("div",{className:"dsh-simple-office-status",children:[(0,i.jsx)("span",{className:"dsh-simple-office-dot","data-dirty":W?"true":void 0,"data-saving":F?"true":void 0,"aria-hidden":"true"}),(0,i.jsx)("span",{children:f(F?"docx.saving":W?"docx.unsaved":"docx.saved")})]}),(0,i.jsxs)("div",{className:"dsh-simple-office-bar-actions",children:[(0,i.jsx)("div",{ref:ie,className:"dsh-simple-office-zoom-slot"}),(0,i.jsx)("button",{type:"button",className:"dsh-simple-office-icon-button is-save",title:f(F?"docx.saving":"docx.save"),"aria-label":f(F?"docx.saving":"docx.save"),disabled:lt,"aria-keyshortcuts":"Control+S Meta+S",onClick:()=>{_e()},children:F?(0,i.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}):(0,i.jsxs)("svg",{viewBox:"0 0 24 24",width:"16",height:"16",fill:"none",stroke:"currentColor",strokeWidth:"1.8",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,i.jsx)("path",{d:"M5 3h11l3 3v15H5z"}),(0,i.jsx)("path",{d:"M8 3v6h7V3"}),(0,i.jsx)("rect",{x:"8",y:"13",width:"8",height:"8",rx:"1"})]})})]})]}):null,w?(0,i.jsxs)("div",{className:"dsh-simple-office-conflict",role:"alert",children:[(0,i.jsx)("div",{className:"dsh-simple-office-conflict-title",children:f("docx.externalChangeTitle")}),(0,i.jsx)("p",{className:"dsh-simple-office-conflict-hint",children:f("docx.externalChangeHint")}),(0,i.jsxs)("div",{className:"dsh-simple-office-conflict-actions",children:[(0,i.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:Se,disabled:F||Z,children:f("docx.reloadDiscard")}),(0,i.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:st,disabled:F||Z,children:f(Z?"docx.conflictBusy":"docx.keepMine")})]})]}):null,c?(0,i.jsx)("div",{className:"dsh-simple-office-save-error",role:"alert",children:c}):null,ce]})}function N(l){let p=l.sessionId,m=l.inputActions;return n.useEffect(()=>{if(!(!p||!m))return o.setActions(p,m),()=>{o.clearActions(p,m)}},[p,m]),null}function H(l){let p=l.node&&typeof l.node.data=="object"&&l.node.data!==null?l.node.data:{},m=typeof l.t=="function"?l.t:u=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?he:me)[u]??u,O=typeof p.label=="string"&&p.label!==""?p.label:m("ai.selectionLabel"),k=typeof p.title=="string"&&p.title!==""?p.title:"document.docx",g=typeof p.detail=="string"?p.detail:"",U=typeof p.body=="string"?p.body:"",A=`${g}${p.truncated===!0?` ${m("ai.selectionTruncated")}`:""}`.trim(),f=typeof l.useDocumentPortal=="function"?l.useDocumentPortal():null,R=n.useRef(null),j=n.useRef(null),[C,K]=n.useState(null),S=n.useCallback(()=>{j.current!==null&&(clearTimeout(j.current),j.current=null)},[]),D=n.useCallback(()=>{S(),j.current=setTimeout(()=>{j.current=null,K(null)},120)},[S]),X=n.useCallback(()=>{S();let u=R.current;if(u===null||typeof window>"u")return;let x=u.getBoundingClientRect(),T=8,Q=8,ne=Math.min(320,Math.max(120,window.innerWidth-T*2)),W=Math.min(Math.max(T,x.left),Math.max(T,window.innerWidth-ne-T)),J=Math.max(0,window.innerHeight-x.bottom-T-Q),q=Math.max(0,x.top-T-Q),F=J<160&&q>J,V=Math.min(420,Math.max(96,F?q:J));K(F?{left:W,bottom:window.innerHeight-x.top+Q,width:ne,maxHeight:V}:{left:W,top:x.bottom+Q,width:ne,maxHeight:V})},[S]),M=n.useCallback(u=>{u.pointerType!=="touch"&&X()},[X]);n.useEffect(()=>()=>S(),[S]),n.useEffect(()=>{if(C===null)return;let u=()=>{K(null)};return window.addEventListener("scroll",u,!0),window.addEventListener("resize",u),()=>{window.removeEventListener("scroll",u,!0),window.removeEventListener("resize",u)}},[C]);let d=C===null?null:(0,i.jsxs)("span",{className:"dsh-simple-office-sent-quote-card",style:{...zt,...C},"aria-hidden":"true",onPointerEnter:S,onPointerLeave:D,children:[(0,i.jsx)("span",{style:Lt,children:k}),A===""?null:(0,i.jsx)("span",{style:At,children:A}),(0,i.jsx)("span",{style:Dt,children:U})]});return(0,i.jsxs)(i.Fragment,{children:[(0,i.jsxs)("span",{ref:R,className:"dsh-simple-office-sent-quote",style:Tt,onPointerEnter:M,onPointerLeave:D,children:[(0,i.jsx)("span",{className:"dsh-simple-office-sent-quote-mark",style:Et,"aria-hidden":"true",children:"“"}),(0,i.jsxs)("span",{className:"dsh-simple-office-sent-quote-source",style:Ct,children:[(0,i.jsx)("span",{"aria-hidden":"true",children:O}),(0,i.jsx)("span",{className:"dsh-simple-office-sent-quote-sr",style:Nt,children:A===""?k:`${k} ${A}`})," ",(0,i.jsx)("span",{className:"dsh-simple-office-sent-quote-body",style:It,children:U})]})]}),d===null?null:f===null?d:(0,i.jsx)(f,{children:d})]})}function $(l){let p=n.useSyncExternalStore(o.subscribe,o.getSnapshot,o.getSnapshot),m=typeof l.t=="function"?l.t:c=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?he:me)[c]??c,O=typeof l.useDocumentPortal=="function"?l.useDocumentPortal():null,[k,g]=n.useState(null),[U,A]=n.useState(""),[f,R]=n.useState(""),j=n.useRef(null),C=n.useRef(null),K=n.useRef(null),S=n.useRef(!1),D=n.useRef(null),X=n.useId(),M=n.useId(),d=p.selection,u=d===null?void 0:o.actionsFor(d.sessionId),x=n.useCallback(()=>{let c=D.current;D.current=null,c&&typeof c.selection.release=="function"&&c.selection.release(c.pin)},[]);n.useEffect(()=>()=>{x()},[x]),n.useEffect(()=>{if(!k)return;K.current=typeof document>"u"?null:document.activeElement;let c=typeof requestAnimationFrame=="function"?requestAnimationFrame(()=>{C.current?.focus()}):null;return()=>{c!==null&&typeof cancelAnimationFrame=="function"&&cancelAnimationFrame(c)}},[k]),n.useEffect(()=>{if(k||!S.current)return;S.current=!1;let c=K.current;K.current=null,c&&c.isConnected&&typeof c.focus=="function"&&c.focus()},[k]);let T=()=>{if(!d||!u)return;x();let c=typeof d.retain=="function"?d.retain():null;D.current=c==null?null:{selection:d,pin:c},A(""),R(""),S.current=!1,g(d)},Q=c=>{x(),S.current=c,R(""),g(null)},ne=()=>{if(!k)return;let c=o.actionsFor(k.sessionId);if(!c){R(m("ai.composerUnavailable"));return}let y=U.trim();if(y==="")return;let w=null;try{w=typeof k.prepare=="function"?k.prepare():null}catch(G){console.error("[dsh-simple-office] preparing the selection reference failed",G)}if(!w||!w.payload){R(m("ai.insertFailed"));return}let B=Je(w,{comment:y,label:m("ai.selectionLabel"),title:k.fileName||k.filePath||"document.docx",truncatedLabel:m("ai.selectionTruncated")});if(B===null){R(m("ai.insertFailed"));return}if(!Ye(c,{text:B.text,summary:B.summary})){R(m("ai.insertFailed"));return}x(),o.clearSelection(k.owner),S.current=!1,g(null),A(""),R("")},W=()=>{ne()},J=c=>{et(c)&&(c.preventDefault(),W())},q=c=>{if(c.key==="Escape"){c.preventDefault(),c.stopPropagation(),Q(!0);return}if(c.key!=="Tab")return;let y=j.current;if(!y)return;let w=Array.from(y.querySelectorAll("button:not([disabled]), textarea:not([disabled])")).filter(ie=>ie instanceof HTMLElement);if(w.length===0){c.preventDefault();return}let B=w[0],Z=w[w.length-1],G=typeof document>"u"?null:document.activeElement,te=G===null?-1:w.indexOf(G);c.shiftKey?te<=0&&(c.preventDefault(),Z.focus()):(te===-1||te===w.length-1)&&(c.preventDefault(),B.focus())},F=null;if(d&&u&&d.rect){let c=typeof window>"u"?1024:window.innerWidth,y=typeof window>"u"?768:window.innerHeight,w=d.rect,B=typeof w.right=="number"?w.right:w.x+(w.width||0),Z=typeof w.bottom=="number"?w.bottom:w.y+(w.height||0),G=Math.min(Math.max(8,B+4),Math.max(8,c-76)),te=Z+6;te+30>y-8&&(te=Math.max(8,w.y-36)),F=(0,i.jsxs)("button",{type:"button",className:"dsh-simple-office-ai-button",style:{left:`${G}px`,top:`${te}px`},"aria-label":m("ai.buttonAria"),"aria-haspopup":"dialog",onPointerDown:ie=>{ie.pointerType==="mouse"&&ie.preventDefault()},onMouseDown:ie=>{ie.preventDefault()},onClick:T,children:[(0,i.jsx)(Ue,{className:"dsh-simple-office-ai-icon"}),m("ai.buttonLabel")]})}let V=null;if(k&&(V=(0,i.jsxs)("div",{ref:j,className:"dsh-simple-office-ai-layer",role:"presentation",onKeyDownCapture:q,children:[(0,i.jsx)("div",{className:"dsh-simple-office-ai-mask","aria-hidden":"true",onMouseDown:c=>{c.target===c.currentTarget&&Q(!0)}}),(0,i.jsxs)("div",{className:"dsh-simple-office-ai-dialog",role:"dialog","aria-modal":"true","aria-labelledby":X,tabIndex:-1,children:[(0,i.jsxs)("div",{className:"dsh-simple-office-ai-header",children:[(0,i.jsxs)("div",{className:"dsh-simple-office-ai-heading",children:[(0,i.jsx)("span",{className:"dsh-simple-office-ai-badge","aria-hidden":"true",children:(0,i.jsx)(Ue,{className:"dsh-simple-office-ai-badge-icon"})}),(0,i.jsx)("h2",{id:X,className:"dsh-simple-office-ai-title",children:m("ai.dialogTitle")})]}),(0,i.jsx)("button",{type:"button",className:"dsh-simple-office-ai-close","aria-label":m("ai.dialogClose"),onClick:()=>Q(!0),children:(0,i.jsx)(De,{className:"dsh-simple-office-ai-close-icon",children:(0,i.jsx)("path",{d:Qt})})})]}),(0,i.jsx)("textarea",{ref:C,className:"dsh-simple-office-ai-textarea",rows:4,"aria-label":m("ai.instructionPlaceholder"),"aria-describedby":M,value:U,placeholder:m("ai.instructionPlaceholder"),enterKeyHint:"done",onKeyDown:J,onChange:c=>{A(c.target.value),f!==""&&R("")}}),f!==""?(0,i.jsx)("p",{className:"dsh-simple-office-ai-error",role:"alert",children:f}):null,(0,i.jsxs)("div",{className:"dsh-simple-office-ai-footer",children:[(0,i.jsx)("p",{id:M,className:"dsh-simple-office-ai-shortcuts",children:m("ai.keyboardHint")}),(0,i.jsxs)("div",{className:"dsh-simple-office-ai-actions",children:[(0,i.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:()=>Q(!0),children:m("ai.cancel")}),(0,i.jsxs)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:W,disabled:U.trim()==="",children:[(0,i.jsx)(De,{className:"dsh-simple-office-ai-button-icon",children:(0,i.jsx)("path",{d:Kt})}),m("ai.confirm")]})]})]})]})]})),F===null&&V===null)return null;let Y=V===null?null:(0,i.jsxs)(i.Fragment,{children:[(0,i.jsx)("style",{"data-dsh-simple-office":"overlay",children:Ie}),V]});return(0,i.jsxs)(i.Fragment,{children:[F,Y===null?null:O===null?Y:(0,i.jsx)(O,{children:Y})]})}e.effect(()=>e.slots.inject("sidebar.right.tab.document",()=>e.slots.register({name:"sidebar.right.tab.document",key:Oe,locale:ge},b)),"dsh-simple-office: docx preview body"),e.effect(()=>e.slots.inject("conversation.composer.dock",()=>e.slots.register({name:"conversation.composer.dock",id:"dsh-simple-office.composer-actions",order:900},N)),"dsh-simple-office: composer actions bridge"),e.effect(()=>e.slots.inject("shell.overlay",()=>e.slots.register({name:"shell.overlay",id:"dsh-simple-office.ai",order:100,locale:ge},$)),"dsh-simple-office: AI selection overlay"),e.effect(()=>e.slots.inject("conversation.user.text.node",()=>e.slots.register({name:"conversation.user.text.node",key:Le,priority:100,locale:ge},H)),"dsh-simple-office: sent selection quote")}

return module.exports;}});
