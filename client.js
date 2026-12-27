window.__ModuleLoader__.load({id:"dsh-simple-office",factory:require=>{var module={exports:{}};var exports=module.exports;var Ge=Object.create;var he=Object.defineProperty;var Ze=Object.getOwnPropertyDescriptor;var et=Object.getOwnPropertyNames;var tt=Object.getPrototypeOf,ot=Object.prototype.hasOwnProperty;var it=(e,t)=>{for(var n in t)he(e,n,{get:t[n],enumerable:!0})},Me=(e,t,n,r)=>{if(t&&typeof t=="object"||typeof t=="function")for(let i of et(t))!ot.call(e,i)&&i!==n&&he(e,i,{get:()=>t[i],enumerable:!(r=Ze(t,i))||r.enumerable});return e};var rt=(e,t,n)=>(n=e!=null?Ge(tt(e)):{},Me(t||!e||!e.__esModule?he(n,"default",{value:e,enumerable:!0}):n,e)),st=e=>Me(he({},"__esModule",{value:!0}),e);var kt={};it(kt,{appendQuoteToComposer:()=>He,apply:()=>wt,buildSelectionReference:()=>Be,formatFileMentionForPath:()=>Oe,formatSelectionQuote:()=>$e,inject:()=>pt,parseSessionFileAddress:()=>fe,truncateSelectionText:()=>ve});module.exports=st(kt);var a=rt(require("react"),1);var Se=`.dsh-simple-office-root {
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
`;var me={"renderer.title":"Simple Office","docx.loading":"正在打开文档…","docx.loadingEditor":"正在加载编辑器…","docx.readFailedTitle":"无法读取文档","docx.readFailedHint":"请检查文件是否仍然存在且可读取，然后重试。","docx.editorFailedTitle":"无法加载文档编辑器","docx.editorFailedHint":"文档内容已读取，但编辑器模块加载失败。请重试或刷新页面。","docx.badAddressTitle":"无法打开这个文档","docx.badAddressHint":"当前标签页没有指向本会话中的文件。","docx.badAddress":"无法识别当前会话中的文档地址。","docx.crashedTitle":"文档视图出现异常","docx.crashedHint":"请尝试重新加载文档；如果持续失败，文件可能包含暂不支持的格式。","docx.retry":"重试","docx.save":"保存","docx.refresh":"重新加载文档","docx.saving":"保存中…","docx.saved":"已保存","docx.unsaved":"未保存","docx.saveDenied":"当前会话没有写入这个文件的权限。","docx.fileMissing":"文件已不存在，无法保存。","docx.saveFailed":"保存失败，请重试。","docx.editorNotReady":"编辑器尚未准备好，请稍后再试。","docx.versionUnavailable":"无法获取当前文件版本，请重新打开文档后再试。","docx.externalChangeTitle":"文件已在外部修改","docx.externalChangeHint":"你还有未保存的修改。重新加载会丢弃这些修改；保留我的修改后，下次保存会覆盖磁盘上的版本。","docx.reloadDiscard":"重新加载（丢弃修改）","docx.keepMine":"保留我的修改","docx.conflictBusy":"正在处理…","ai.buttonLabel":"AI编辑","ai.buttonAria":"引用选中的文字并请 AI 编辑","ai.dialogTitle":"AI编辑","ai.dialogClose":"关闭","ai.selectionLabel":"文档选区","ai.selectionTruncated":"（选区已截断）","ai.instructionPlaceholder":"说说你想怎么修改","ai.confirm":"加入输入框","ai.cancel":"取消","ai.composerUnavailable":"当前会话的输入框尚未准备好，请稍后再试。","ai.insertFailed":"没能把选区加入输入框，请重试。"},ge={"renderer.title":"Simple Office","docx.loading":"Opening document…","docx.loadingEditor":"Loading the editor…","docx.readFailedTitle":"Couldn't read the document","docx.readFailedHint":"Check that the file still exists and is readable, then try again.","docx.editorFailedTitle":"Couldn't load the document editor","docx.editorFailedHint":"The document was read, but the editor module failed to load. Try again or refresh the page.","docx.badAddressTitle":"Can't open this document","docx.badAddressHint":"This tab doesn't point to a file in the current session.","docx.badAddress":"This document address isn't a file in the current session.","docx.crashedTitle":"The document view stopped","docx.crashedHint":"Try reloading the document. If it keeps failing, the file may use content that is not supported yet.","docx.retry":"Retry","docx.save":"Save","docx.refresh":"Reload document","docx.saving":"Saving…","docx.saved":"Saved","docx.unsaved":"Unsaved changes","docx.saveDenied":"This session can't write to this file.","docx.fileMissing":"The file no longer exists, so it could not be saved.","docx.saveFailed":"Couldn't save. Try again.","docx.editorNotReady":"The editor is not ready yet. Try again in a moment.","docx.versionUnavailable":"The current file version is unavailable. Reopen the document and try again.","docx.externalChangeTitle":"The file changed on disk","docx.externalChangeHint":"You still have unsaved edits. Reloading discards them; keeping your edits means the next save overwrites the version on disk.","docx.reloadDiscard":"Reload (discard edits)","docx.keepMine":"Keep my edits","docx.conflictBusy":"Working…","ai.buttonLabel":"AI Edit","ai.buttonAria":"Quote the selected text and ask AI to edit it","ai.dialogTitle":"AI Edit","ai.dialogClose":"Close","ai.selectionLabel":"Document selection","ai.selectionTruncated":"(selection truncated)","ai.instructionPlaceholder":"Tell me how you want it changed","ai.confirm":"Add to message","ai.cancel":"Cancel","ai.composerUnavailable":"This session's input box isn't ready yet. Try again in a moment.","ai.insertFailed":"Couldn't add the selection to the input box. Try again."};var o=require("react/jsx-runtime"),be="simpleOffice",De="dsh-simple-office/docx",at="./client.docx.js",Fe="dsh-resource://file/",lt="api/simple-office/save",Te=8e3,dt="simple-office/selection@1",Pe=120,ct=180,ft="body paragraphs in document order (including table-cell paragraphs), joined with one LF",ut=Object.freeze({unit:"utf16",projection:ft,range:"[begin,end)"}),pt=["slots","locale","documentPreviews","remote","remote.workspaceFiles","theme"],ce;function ht(){if(ce!==void 0)return ce;let e=Promise.resolve().then(()=>require.async(at)).catch(t=>{throw ce===e&&(ce=void 0),t});return ce=e,e}function fe(e){try{if(typeof e!="string"||!e.startsWith(Fe))return null;let t=e.search(/[?#]/),n=e.slice(Fe.length,t===-1?void 0:t).split("/");if(n[0]!=="session")return null;let[r,...i]=n.slice(1);return!r||i.length===0?null:{sessionId:decodeURIComponent(r),path:i.map(decodeURIComponent).join("/")}}catch{return null}}function mt(){try{let e=globalThis.crypto?.randomUUID?.();if(typeof e=="string"&&e!=="")return e}catch{}return`so-${Date.now().toString(36)}-${Math.random().toString(36).slice(2,10)}`}function gt(){let e={selection:null,actionsRevision:0},t=new Set,n=new Map,r=()=>{for(let i of[...t])i()};return{subscribe(i){return t.add(i),()=>{t.delete(i)}},getSnapshot(){return e},setSelection(i){e.selection!==i&&(e={...e,selection:i},r())},clearSelection(i){e.selection!==null&&(i!==void 0&&e.selection.owner!==i||(e={...e,selection:null},r()))},setActions(i,z){let U=n.get(i);if(z===void 0){if(U===void 0)return;n.delete(i)}else{if(U===z)return;n.set(i,z)}e={...e,actionsRevision:e.actionsRevision+1},r()},clearActions(i,z){n.get(i)===z&&(n.delete(i),e={...e,actionsRevision:e.actionsRevision+1},r())},actionsFor(i){return n.get(i)}}}function ye(e){return typeof e=="string"?e.replace(/\r\n?/gu,`
`):""}function je(e){return e>=55296&&e<=56319}function bt(e){return e>=56320&&e<=57343}function ve(e,t=Te){let n=ye(e),r=Number.isFinite(t)?Math.max(0,Math.trunc(t)):Te;if(n.length<=r)return n;let i=r;return i>0&&je(n.charCodeAt(i-1))&&(i-=1),n.slice(0,i)}function xt(e,t){let n=Math.max(0,Math.min(e.length,t)),r=Math.max(0,n-Pe);return r>0&&r<n&&bt(e.charCodeAt(r))&&(r+=1),e.slice(r,n)}function yt(e,t){let n=Math.max(0,Math.min(e.length,t)),r=Math.min(e.length,n+Pe);return r>n&&r<e.length&&je(e.charCodeAt(r-1))&&(r-=1),e.slice(n,r)}function vt(e){let t=ye(e).replace(/\s+/gu," ").trim(),n=ve(t,ct);return n.length<t.length?`${n}…`:n}function ze(e,t){if(!Number.isFinite(t)||t<0)return null;for(let n=0;n<e.length;n+=1){let r=e[n];if(!(t>r.end))return t<r.start?null:{index:n,offset:t-r.start}}return null}function Be(e){if(!e||typeof e!="object")return null;let t=ye(e.selectedText);if(t.trim()==="")return null;let n=Number.isFinite(e.limit)?Math.max(1,Math.trunc(e.limit)):Te,r=[],i=0;for(let f of Array.isArray(e.paragraphs)?e.paragraphs:[]){if(!f||typeof f.blockId!="string"||typeof f.text!="string")continue;let m=ye(f.text),k=i,B=k+m.length;r.push({blockId:f.blockId,text:m,start:k,end:B}),i=B+1}let z=new Map;for(let f=0;f<r.length;f+=1)z.has(r[f].blockId)||z.set(r[f].blockId,f);let U=f=>{if(!f||typeof f!="object"||typeof f.blockId!="string"||typeof f.offset!="number"||!Number.isFinite(f.offset))return null;let m=z.get(f.blockId);if(m===void 0)return null;let k=r[m],B=Math.max(0,Math.min(k.text.length,Math.trunc(f.offset)));return{index:m,offset:B,position:k.start+B}},ie=U(e.range&&e.range.anchor),y=U(e.range&&e.range.head),b=e.range&&e.range.scope,l=b==null||b.kind==="body",v=ie!==null&&y!==null,h=v?Math.min(ie.position,y.position):null,I=v?Math.max(ie.position,y.position):null,x=null;if(v&&l&&I>h){let m=r.map(k=>k.text).join(`
`).slice(h,I);if(m===t){let k=ve(m,n);x={begin:h,end:h+k.length,text:k}}}let q=x?x.text:ve(t,n),c=q.length<t.length,T=x?x.begin:h,j=x?x.end:I,V=T===null?null:ze(r,T),N=j===null?null:ze(r,j),W=V===null?"":xt(r[V.index].text,V.offset),Y=N===null||!x&&c?"":yt(r[N.index].text,N.offset),C;if(x){C=[];for(let f=0;f<r.length;f+=1){let m=r[f],k=Math.max(x.begin,m.start),B=Math.min(x.end,m.end);k<B?C.push({block_id:m.blockId,flattened_index:f,start:k-m.start,end:B-m.start}):m.start===m.end&&m.start>x.begin&&m.start<x.end&&C.push({block_id:m.blockId,flattened_index:f,start:0,end:0})}}let w=typeof e.fileId=="string"?e.fileId:"";return{payload:{format:dt,type:"local",path:typeof e.path=="string"?e.path:"",file_id:w,...typeof e.fileVersion=="string"&&e.fileVersion!==""?{file_version:e.fileVersion}:{},source:"doc",timestamp:typeof e.timestamp=="number"?e.timestamp:Date.now(),...x===null?{}:{rangeId:`${w}#doc!${x.begin}-${x.end}`,ranges:[{begin:x.begin,end:x.end,length:x.text.length}],...C&&C.length>0?{paragraphs:C}:{},coordinate:{...ut}},dirty:e.dirty===!0,truncated:c,...c?{full_length:t.length}:{},context_before:W,context_after:Y,text:q},text:q,originalLength:t.length,truncated:c,excerpt:vt(q)}}function He(e,t){if(!e)return!1;let n=String(t&&t.text||"").trim(),r=String(t&&t.comment||"").trim();if(n===""||r==="")return!1;try{let i=()=>{try{return typeof e.captureInsertion=="function"?e.captureInsertion():null}catch{return null}},z=l=>{if(!l)return null;let v=typeof l.end=="number"?l.end:l.start;return typeof v!="number"?l:{...l,start:v,end:v}},U=l=>{if(typeof e.insertText!="function")return!1;for(let v=0;v<2;v+=1){let h=z(i());if(!h)return!1;if(e.insertText(l,h)!==!1)return!0}return!1};(()=>{let l=i();return!!(l&&(typeof l.start=="number"&&l.start>0||typeof l.start=="number"&&typeof l.end=="number"&&l.end>l.start))})()&&U(`
`);let y=!1;if(typeof e.insertQuote=="function")try{y=e.insertQuote(n,t&&t.summary)!==!1}catch(l){console.error("[dsh-simple-office] insertQuote failed",l),y=!1}if(y){if(typeof e.insertText=="function"){let l=!1;for(let v=0;v<3&&!l;v+=1){let h=z(i());if(!h)break;l=e.insertText(r,h)!==!1}l||console.error("[dsh-simple-office] quote was added but the comment was not; it can be typed after the quote")}return!0}let b=n.split(`
`).map(l=>l?`> ${l}`:">").join(`
`);return U(`${b}
${r}`)}catch(i){return console.error("[dsh-simple-office] adding the quote failed",i),!1}}function Oe(e){let t=typeof e=="string"?e:"";return t===""||/[\u0000-\u001f\u007f-\u009f"]/u.test(t)?null:/\s/u.test(t)?`@"${t}"`:`@${t}`}function $e(e,t){if(!e||typeof e!="object")return"";let n=typeof t=="string"&&t!==""?t:"Document selection",r=[],i=Oe(e.path);return i!==null&&r.push(i,""),r.push(`[${n}]`,JSON.stringify(e,null,2)),r.join(`
`)}function xe(e){return e instanceof Error?e.message:typeof e=="string"?e:e&&typeof e.message=="string"?e.message:""}var Ee=class extends a.Component{constructor(t){super(t),this.state={error:null}}static getDerivedStateFromError(t){return{error:t}}componentDidCatch(t){console.error("[dsh-simple-office] DOCX view crashed",t)}render(){return this.state.error!==null?this.props.fallback(this.state.error):this.props.children}};function Le({label:e}){return(0,o.jsxs)("div",{className:"dsh-simple-office-state",role:"status","aria-live":"polite",children:[(0,o.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}),(0,o.jsx)("span",{children:e})]})}function Ie({title:e,hint:t,detail:n,actionLabel:r,onAction:i}){return(0,o.jsxs)("div",{className:"dsh-simple-office-state",role:"alert",children:[(0,o.jsx)("div",{className:"dsh-simple-office-state-title",children:e}),t?(0,o.jsx)("p",{className:"dsh-simple-office-hint",children:t}):null,n?(0,o.jsx)("code",{className:"dsh-simple-office-detail",children:n}):null,i&&r?(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:i,children:r}):null]})}function wt(e){e.effect(()=>e.locale.register(be,{zh:me,en:ge}),"dsh-simple-office: dictionaries");let t=e.locale.bind(be);e.effect(()=>e.documentPreviews.register({id:De,extensions:["docx"],binaryExtensions:["docx"],priority:"extension",title:()=>t("renderer.title"),loading:"renderer",wrap:!1}),"dsh-simple-office: docx preview definition");let n={subscribe:y=>e.on("theme/change",()=>{y()}),get:()=>e.theme.getTheme().active.colorScheme==="dark"?"dark":"light"},r={subscribe:y=>e.on("locale/change",()=>{y()}),get:()=>e.locale.getLocale().active},i=gt();function z(y){let{resourceAddress:b,content:l,t:v}=y,h=y.useTabInfo(),I=h.tab.signal,x=a.useSyncExternalStore(n.subscribe,n.get,n.get),q=a.useSyncExternalStore(r.subscribe,r.get,r.get),c=a.useMemo(()=>typeof v=="function"?v:s=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?me:ge)[s]??s,[v]),T=a.useMemo(()=>fe(b),[b]),j=a.useId(),V=a.useRef({});V.current={owner:j,sessionId:y.sessionId??(T===null?null:T.sessionId),visible:h.tab.visible,filePath:T===null?"document.docx":T.path,fileName:T===null?"document.docx":T.path.split("/").pop()||T.path};let N=l&&l.kind==="renderer"?l:null,W=N===null?-1:N.revision,Y=l?l.kind:"none",[C,w]=a.useState({phase:"loading",bytes:null,error:"",problem:""}),re=a.useRef(C);re.current=C;let[f,m]=a.useState({phase:"loading",Component:null,error:"",retryable:!1}),[k,B]=a.useState(0),[G,se]=a.useState(!1),H=a.useRef(!1),[L,Z]=a.useState(!1),d=a.useRef(!1),[$,u]=a.useState(""),[Q,_]=a.useState(!1),[O,P]=a.useState(!1),M=a.useRef(!1);M.current=O;let D=a.useRef(N);D.current=N;let X=a.useRef(null),ee=a.useRef(null),te=a.useRef(void 0),le=a.useRef(null),de=a.useRef(null),Ae=a.useRef({key:null,id:null}),_e=a.useCallback(s=>{let p=V.current;if(!s||!p.visible||!p.sessionId){i.clearSelection(p.owner);return}let A="",R=null,g=null;try{g=typeof s.getSelectionRange=="function"?s.getSelectionRange():null;let K=g!==null&&g.anchor.blockId===g.head.blockId&&g.anchor.offset===g.head.offset;if(!g||K){i.clearSelection(p.owner);return}A=typeof s.query=="function"?s.query({type:"selectedText"}):"",R=typeof s.getCaretRect=="function"?s.getCaretRect():null}catch(K){console.error("[dsh-simple-office] reading the selection failed",K),i.clearSelection(p.owner);return}let S=typeof A=="string"?A:"";if(S.trim()===""||!R){i.clearSelection(p.owner);return}let ke={anchor:{blockId:g.anchor.blockId,offset:g.anchor.offset},head:{blockId:g.head.blockId,offset:g.head.offset},...g.scope?{scope:{...g.scope}}:{}},ae=p.owner,E=p.sessionId,J=p.filePath,oe=p.fileName,Re=`${E??""}\0${J}`,Ce=typeof s.retainSelection=="function"?()=>{try{return s.retainSelection()}catch(K){return console.error("[dsh-simple-office] retaining the selection failed",K),null}}:null,Je=typeof s.releaseSelection=="function"?K=>{try{s.releaseSelection(K)}catch(F){console.error("[dsh-simple-office] releasing the selection failed",F)}}:null,Ye=()=>{let K=[];try{let F=typeof s.getParagraphs=="function"?s.getParagraphs():[];Array.isArray(F)&&(K=F.map(pe=>({blockId:pe&&pe.blockId,text:pe&&pe.text})))}catch(F){console.error("[dsh-simple-office] reading the paragraph model failed",F)}try{let F=Ae.current;return(F.key!==Re||typeof F.id!="string"||F.id==="")&&(F={key:Re,id:mt()},Ae.current=F),Be({paragraphs:K,range:ke,selectedText:S,path:de.current||J,fileId:F.id,fileVersion:te.current,dirty:H.current,timestamp:Date.now()})}catch(F){return console.error("[dsh-simple-office] building the selection reference failed",F),null}};i.setSelection({owner:ae,sessionId:E,filePath:J,fileName:oe,rect:{x:R.x,y:R.y,width:R.width,height:R.height,top:R.top,right:R.right,bottom:R.bottom,left:R.left},retain:Ce,release:Je,prepare:Ye})},[]);a.useEffect(()=>{let s=!0;return m({phase:"loading",Component:null,error:"",retryable:!1}),ht().then(p=>{if(!s)return;let A=p&&p.DocxEditorBody;if(typeof A!="function"){m({phase:"error",Component:null,retryable:!1,error:"client.docx.js did not export DocxEditorBody"});return}m({phase:"ready",Component:A,error:"",retryable:!1})},p=>{s&&m({phase:"error",Component:null,error:xe(p),retryable:!0})}),()=>{s=!1}},[k]),a.useEffect(()=>{if(N===null)return;let s=le.current===b;if(re.current.phase==="ready"&&s){if(d.current){X.current=N;return}if(H.current){X.current=N,_(!0);return}}let p=!0,A=new AbortController,R=()=>{A.abort()};I.aborted?R():I.addEventListener("abort",R,{once:!0}),H.current=!1,d.current=!1,M.current=!1,X.current=null,ee.current=null,te.current=void 0,de.current=null,se(!1),Z(!1),_(!1),u(""),P(!1),w({phase:"loading",bytes:null,error:"",problem:""}),i.clearSelection(j);let g=fe(b);return g===null?(D.current&&D.current.failed(),le.current=b,w({phase:"error",bytes:null,error:"",problem:"address"})):e.remote.workspaceFiles.readBytes(g.sessionId,g.path,{},A.signal).then(S=>{!p||A.signal.aborted||(S.ok?(te.current=S.value.version,de.current=typeof S.value.absolutePath=="string"?S.value.absolutePath:null,le.current=b,X.current=null,D.current&&D.current.loaded(S.value.version),w({phase:"ready",bytes:S.value.data,error:"",problem:""})):(D.current&&D.current.failed(),le.current=b,w({phase:"error",bytes:null,error:xe(S.error&&S.error.message),problem:"read"})))},S=>{!p||A.signal.aborted||(D.current&&D.current.failed(),le.current=b,w({phase:"error",bytes:null,error:xe(S),problem:"read"}))}),()=>{p=!1,A.abort(),I.removeEventListener("abort",R)}},[Y,W,b,I,j]),a.useEffect(()=>()=>{i.clearSelection(j)},[C.phase,f.phase,h.tab.visible,j,i]),a.useEffect(()=>{if(!G||typeof window>"u")return;let s=p=>{p.preventDefault(),p.returnValue=""};return window.addEventListener("beforeunload",s),()=>window.removeEventListener("beforeunload",s)},[G]);let Ue=a.useCallback(s=>{ee.current=s},[]),qe=a.useCallback(s=>{s&&s.source||(H.current||(H.current=!0,se(!0)),u(""))},[]),ue=()=>{d.current||M.current||(H.current=!1,ee.current=null,te.current=void 0,de.current=null,X.current=null,se(!1),_(!1),u(""),w({phase:"loading",bytes:null,error:"",problem:""}),i.clearSelection(j),D.current&&D.current.reload())},Ke=()=>{if(d.current||M.current)return;let s=fe(b);if(s===null){u(c("docx.badAddress"));return}M.current=!0,P(!0),e.remote.workspaceFiles.stat(s.sessionId,s.path,I).then(p=>{if(!I.aborted){if(M.current=!1,P(!1),!p.ok){console.error("[dsh-simple-office] could not read the external file version",p.error),u(c("docx.versionUnavailable"));return}te.current=p.value.version,typeof p.value.absolutePath=="string"&&(de.current=p.value.absolutePath),X.current=null,D.current&&D.current.loaded(p.value.version),_(!1),u("")}},p=>{I.aborted||(M.current=!1,P(!1),console.error("[dsh-simple-office] could not read the external file version",p),u(c("docx.versionUnavailable")))})};async function we(){if(!H.current||d.current||M.current||Q)return;let s=ee.current,p=fe(b),A=te.current;if(!s||typeof s.save!="function"){u(c("docx.editorNotReady"));return}if(p===null){u(c("docx.badAddress"));return}if(typeof A!="string"||A===""){u(c("docx.versionUnavailable"));return}let R=null;try{R=typeof s.getDocumentHandle=="function"?s.getDocumentHandle():null}catch{R=null}d.current=!0,Z(!0),u("");let g="";try{let S=await s.save();if(!(S instanceof ArrayBuffer)||S.byteLength===0)throw new Error("the editor returned no DOCX bytes");let ke=new URLSearchParams({sessionId:p.sessionId,path:p.path,expectedVersion:A}),ae=await fetch(`${lt}?${ke.toString()}`,{method:"POST",headers:{"content-type":"application/octet-stream"},body:S,signal:I}),E=null;try{E=await ae.json()}catch{E=null}if(!ae.ok||!E||E.ok!==!0){if(g=E&&typeof E.code=="string"?E.code:"",g!=="stale")if(g==="sandbox"||g==="permission")u(c("docx.saveDenied"));else if(g==="not-found")u(c("docx.fileMissing"));else{let Ce=E&&typeof E.message=="string"&&E.message!==""?E.message:`HTTP ${ae.status}`;u(`${c("docx.saveFailed")} (${Ce})`)}console.error("[dsh-simple-office] save failed",{status:ae.status,code:g,message:E&&E.message});return}let J=E.version;if(typeof J!="string"||J==="")throw new Error("the save response did not include a new file version");te.current=J,X.current=null,D.current&&D.current.loaded(J);let oe=null;try{oe=ee.current&&typeof ee.current.getDocumentHandle=="function"?ee.current.getDocumentHandle():null}catch{oe=null}R!==null&&oe!==null&&R.loadId===oe.loadId&&R.revision===oe.revision&&(H.current=!1,se(!1)),u("")}catch(S){if(I.aborted)return;g===""&&(console.error("[dsh-simple-office] save request failed",S),u(c("docx.saveFailed")))}finally{d.current=!1,I.aborted||(Z(!1),(g==="stale"||X.current!==null)&&(X.current=null,_(!0)))}}let Ve=s=>{!(s.ctrlKey||s.metaKey)||s.altKey||s.shiftKey||s.key.toLowerCase()==="s"&&(s.preventDefault(),s.stopPropagation(),we())},Ne=G&&!L&&!O&&!Q,We=()=>{we()},ne;if(C.phase==="error"){let s=C.problem==="address";ne=(0,o.jsx)(Ie,{title:c(s?"docx.badAddressTitle":"docx.readFailedTitle"),hint:c(s?"docx.badAddressHint":"docx.readFailedHint"),detail:C.error,actionLabel:s?void 0:c("docx.retry"),onAction:s?void 0:ue})}else if(C.phase==="loading")ne=(0,o.jsx)(Le,{label:c("docx.loading")});else if(f.phase==="error")ne=(0,o.jsx)(Ie,{title:c("docx.editorFailedTitle"),hint:c("docx.editorFailedHint"),detail:f.error,actionLabel:f.retryable?c("docx.retry"):void 0,onAction:f.retryable?()=>{B(s=>s+1)}:void 0});else if(f.phase==="loading")ne=(0,o.jsx)(Le,{label:c("docx.loadingEditor")});else{let s=f.Component;ne=(0,o.jsx)(Ee,{fallback:p=>(0,o.jsx)(Ie,{title:c("docx.crashedTitle"),hint:c("docx.crashedHint"),detail:xe(p),actionLabel:c("docx.retry"),onAction:ue}),children:(0,o.jsx)(s,{bytes:C.bytes,colorMode:x,locale:q,onReady:Ue,onChange:qe,onSelectionChange:_e,onSave:We,canSave:Ne})},b)}let Qe=C.phase==="ready"&&f.phase==="ready",Xe=!Ne;return(0,o.jsxs)("div",{className:"dsh-simple-office-root",onKeyDownCapture:Ve,onScrollCapture:()=>{i.clearSelection(j)},children:[(0,o.jsx)("style",{"data-dsh-simple-office":"shell",children:Se}),Qe?(0,o.jsxs)("div",{className:"dsh-simple-office-bar",children:[(0,o.jsxs)("div",{className:"dsh-simple-office-status",children:[(0,o.jsx)("span",{className:"dsh-simple-office-dot","data-dirty":G?"true":void 0,"data-saving":L?"true":void 0,"aria-hidden":"true"}),(0,o.jsx)("span",{children:c(L?"docx.saving":G?"docx.unsaved":"docx.saved")})]}),(0,o.jsxs)("div",{className:"dsh-simple-office-bar-actions",children:[(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-icon-button",title:c("docx.refresh"),"aria-label":c("docx.refresh"),onClick:ue,disabled:L||O,children:(0,o.jsxs)("svg",{viewBox:"0 0 24 24",width:"16",height:"16",fill:"none",stroke:"currentColor",strokeWidth:"1.8",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,o.jsx)("path",{d:"M20 11a8 8 0 0 0-13.7-5.7L4 8"}),(0,o.jsx)("path",{d:"M4 4v4h4"}),(0,o.jsx)("path",{d:"M4 13a8 8 0 0 0 13.7 5.7L20 16"}),(0,o.jsx)("path",{d:"M20 20v-4h-4"})]})}),(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-icon-button is-save",title:c(L?"docx.saving":"docx.save"),"aria-label":c(L?"docx.saving":"docx.save"),disabled:Xe,"aria-keyshortcuts":"Control+S Meta+S",onClick:()=>{we()},children:L?(0,o.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}):(0,o.jsxs)("svg",{viewBox:"0 0 24 24",width:"16",height:"16",fill:"none",stroke:"currentColor",strokeWidth:"1.8",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,o.jsx)("path",{d:"M5 3h11l3 3v15H5z"}),(0,o.jsx)("path",{d:"M8 3v6h7V3"}),(0,o.jsx)("rect",{x:"8",y:"13",width:"8",height:"8",rx:"1"})]})})]})]}):null,Q?(0,o.jsxs)("div",{className:"dsh-simple-office-conflict",role:"alert",children:[(0,o.jsx)("div",{className:"dsh-simple-office-conflict-title",children:c("docx.externalChangeTitle")}),(0,o.jsx)("p",{className:"dsh-simple-office-conflict-hint",children:c("docx.externalChangeHint")}),(0,o.jsxs)("div",{className:"dsh-simple-office-conflict-actions",children:[(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:ue,disabled:L||O,children:c("docx.reloadDiscard")}),(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:Ke,disabled:L||O,children:c(O?"docx.conflictBusy":"docx.keepMine")})]})]}):null,$?(0,o.jsx)("div",{className:"dsh-simple-office-save-error",role:"alert",children:$}):null,ne]})}function U(y){let b=y.sessionId,l=y.inputActions;return a.useEffect(()=>{if(!(!b||!l))return i.setActions(b,l),()=>{i.clearActions(b,l)}},[b,l]),null}function ie(y){let b=a.useSyncExternalStore(i.subscribe,i.getSnapshot,i.getSnapshot),l=typeof y.t=="function"?y.t:d=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?me:ge)[d]??d,v=typeof y.useDocumentPortal=="function"?y.useDocumentPortal():null,[h,I]=a.useState(null),[x,q]=a.useState(""),[c,T]=a.useState(""),j=a.useRef(null),V=a.useRef(null),N=a.useRef(null),W=a.useRef(!1),Y=a.useRef(null),C=a.useId(),w=b.selection,re=w===null?void 0:i.actionsFor(w.sessionId),f=a.useCallback(()=>{let d=Y.current;Y.current=null,d&&typeof d.selection.release=="function"&&d.selection.release(d.pin)},[]);a.useEffect(()=>()=>{f()},[f]),a.useEffect(()=>{if(!h)return;N.current=typeof document>"u"?null:document.activeElement;let d=typeof requestAnimationFrame=="function"?requestAnimationFrame(()=>{V.current?.focus()}):null;return()=>{d!==null&&typeof cancelAnimationFrame=="function"&&cancelAnimationFrame(d)}},[h]),a.useEffect(()=>{if(h||!W.current)return;W.current=!1;let d=N.current;N.current=null,d&&d.isConnected&&typeof d.focus=="function"&&d.focus()},[h]);let m=()=>{if(!w||!re)return;f();let d=typeof w.retain=="function"?w.retain():null;Y.current=d==null?null:{selection:w,pin:d},q(""),T(""),W.current=!1,I(w)},k=d=>{f(),W.current=d,T(""),I(null)},B=()=>{if(!h)return;let d=i.actionsFor(h.sessionId);if(!d){T(l("ai.composerUnavailable"));return}let $=x.trim();if($==="")return;let u=null;try{u=typeof h.prepare=="function"?h.prepare():null}catch(P){console.error("[dsh-simple-office] preparing the selection reference failed",P)}if(!u||!u.payload){T(l("ai.insertFailed"));return}let Q=u.payload,_={label:l("ai.selectionLabel"),title:h.fileName||h.filePath||"document.docx",detail:`${u.excerpt}${u.truncated?` ${l("ai.selectionTruncated")}`:""}`,body:""};if(!He(d,{text:$e(Q,l("ai.selectionLabel")),summary:_,comment:$})){T(l("ai.insertFailed"));return}f(),i.clearSelection(h.owner),W.current=!1,I(null),q(""),T("")},G=()=>{B()},se=d=>{if(d.key==="Escape"){d.preventDefault(),d.stopPropagation(),k(!0);return}if(d.key!=="Tab")return;let $=j.current;if(!$)return;let u=Array.from($.querySelectorAll("button:not([disabled]), textarea:not([disabled])")).filter(M=>M instanceof HTMLElement);if(u.length===0){d.preventDefault();return}let Q=u[0],_=u[u.length-1],O=typeof document>"u"?null:document.activeElement,P=O===null?-1:u.indexOf(O);d.shiftKey?P<=0&&(d.preventDefault(),_.focus()):(P===-1||P===u.length-1)&&(d.preventDefault(),Q.focus())},H=null;if(w&&re&&w.rect){let d=typeof window>"u"?1024:window.innerWidth,$=typeof window>"u"?768:window.innerHeight,u=w.rect,Q=typeof u.right=="number"?u.right:u.x+(u.width||0),_=typeof u.bottom=="number"?u.bottom:u.y+(u.height||0),O=Math.min(Math.max(8,Q+4),Math.max(8,d-76)),P=_+6;P+30>$-8&&(P=Math.max(8,u.y-36)),H=(0,o.jsxs)("button",{type:"button",className:"dsh-simple-office-ai-button",style:{left:`${O}px`,top:`${P}px`},"aria-label":l("ai.buttonAria"),"aria-haspopup":"dialog",onPointerDown:M=>{M.pointerType==="mouse"&&M.preventDefault()},onMouseDown:M=>{M.preventDefault()},onClick:m,children:[(0,o.jsxs)("svg",{className:"dsh-simple-office-ai-icon",viewBox:"0 0 24 24",fill:"none",stroke:"currentColor",strokeWidth:"2",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,o.jsx)("path",{d:"M21 11.5a8.38 8.38 0 0 1-.9 3.8 8.5 8.5 0 0 1-7.6 4.7 8.38 8.38 0 0 1-3.8-.9L3 21l1.9-5.7a8.38 8.38 0 0 1-.9-3.8 8.5 8.5 0 0 1 4.7-7.6 8.38 8.38 0 0 1 3.8-.9h.5a8.48 8.48 0 0 1 8 8v.5z"}),(0,o.jsx)("circle",{cx:"8.5",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"}),(0,o.jsx)("circle",{cx:"12",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"}),(0,o.jsx)("circle",{cx:"15.5",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"})]}),l("ai.buttonLabel")]})}let L=null;if(h&&(L=(0,o.jsxs)("div",{ref:j,className:"dsh-simple-office-ai-layer",role:"presentation",onKeyDownCapture:se,children:[(0,o.jsx)("div",{className:"dsh-simple-office-ai-mask","aria-hidden":"true",onMouseDown:d=>{d.target===d.currentTarget&&k(!0)}}),(0,o.jsxs)("div",{className:"dsh-simple-office-ai-dialog",role:"dialog","aria-modal":"true","aria-labelledby":C,tabIndex:-1,children:[(0,o.jsxs)("div",{className:"dsh-simple-office-ai-header",children:[(0,o.jsx)("h2",{id:C,className:"dsh-simple-office-ai-title",children:l("ai.dialogTitle")}),(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-ai-close","aria-label":l("ai.dialogClose"),onClick:()=>k(!0),children:(0,o.jsx)("span",{"aria-hidden":"true",children:"×"})})]}),(0,o.jsx)("textarea",{ref:V,className:"dsh-simple-office-ai-textarea",rows:4,"aria-label":l("ai.instructionPlaceholder"),value:x,placeholder:l("ai.instructionPlaceholder"),onChange:d=>{q(d.target.value),c!==""&&T("")}}),c!==""?(0,o.jsx)("p",{className:"dsh-simple-office-ai-error",role:"alert",children:c}):null,(0,o.jsx)("div",{className:"dsh-simple-office-ai-footer",children:(0,o.jsxs)("div",{className:"dsh-simple-office-ai-actions",children:[(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:()=>k(!0),children:l("ai.cancel")}),(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:G,disabled:x.trim()==="",children:l("ai.confirm")})]})})]})]})),H===null&&L===null)return null;let Z=L===null?null:(0,o.jsxs)(o.Fragment,{children:[(0,o.jsx)("style",{"data-dsh-simple-office":"overlay",children:Se}),L]});return(0,o.jsxs)(o.Fragment,{children:[H,Z===null?null:v===null?Z:(0,o.jsx)(v,{children:Z})]})}e.effect(()=>e.slots.inject("sidebar.right.tab.document",()=>e.slots.register({name:"sidebar.right.tab.document",key:De,locale:be},z)),"dsh-simple-office: docx preview body"),e.effect(()=>e.slots.inject("conversation.composer.dock",()=>e.slots.register({name:"conversation.composer.dock",id:"dsh-simple-office.composer-actions",order:900},U)),"dsh-simple-office: composer actions bridge"),e.effect(()=>e.slots.inject("shell.overlay",()=>e.slots.register({name:"shell.overlay",id:"dsh-simple-office.ai",order:100,locale:be},ie)),"dsh-simple-office: AI selection overlay")}

return module.exports;}});
