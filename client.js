window.__ModuleLoader__.load({id:"dsh-simple-office",factory:require=>{var module={exports:{}};var exports=module.exports;var He=Object.create;var pe=Object.defineProperty;var qe=Object.getOwnPropertyDescriptor;var Be=Object.getOwnPropertyNames;var $e=Object.getPrototypeOf,Ue=Object.prototype.hasOwnProperty;var Oe=(e,r)=>{for(var c in r)pe(e,c,{get:r[c],enumerable:!0})},Se=(e,r,c,m)=>{if(r&&typeof r=="object"||typeof r=="function")for(let n of Be(r))!Ue.call(e,n)&&n!==c&&pe(e,n,{get:()=>r[n],enumerable:!(m=qe(r,n))||m.enumerable});return e};var Ke=(e,r,c)=>(c=e!=null?He($e(e)):{},Se(r||!e||!e.__esModule?pe(c,"default",{value:e,enumerable:!0}):c,e)),We=e=>Se(pe({},"__esModule",{value:!0}),e);var tt={};Oe(tt,{appendQuoteToComposer:()=>ze,apply:()=>et,inject:()=>Ye,parseSessionFileAddress:()=>ae});module.exports=We(tt);var i=Ke(require("react"),1);var ve=`.dsh-simple-office-root {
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

.dsh-simple-office-ai-source,
.dsh-simple-office-ai-meta {
  margin: 0;
  color: var(--dsw-alias-label-secondary);
  font-size: 12px;
  line-height: 1.5;
  overflow-wrap: anywhere;
}

.dsh-simple-office-ai-quote {
  margin: 0;
  max-height: 160px;
  overflow: auto;
  padding: 8px 10px;
  border: 1px solid var(--dsw-alias-border-l2);
  border-radius: 8px;
  background: var(--dsw-alias-bg-layer-1);
  color: var(--dsw-alias-label-primary);
  font-family: var(--dsw-font, sans-serif);
  font-size: 12px;
  line-height: 1.6;
  overflow-wrap: anywhere;
  white-space: pre-wrap;
}

.dsh-simple-office-ai-label {
  display: block;
  margin: 2px 0 0;
  color: var(--dsw-alias-label-primary);
  font-size: 13px;
  font-weight: 600;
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

.dsh-simple-office-ai-hint {
  margin: 0;
  color: var(--dsw-alias-label-secondary);
  font-size: 12px;
  line-height: 1.5;
}

.dsh-simple-office-ai-footer {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 8px 12px;
  margin-top: 2px;
}

.dsh-simple-office-ai-apply-file {
  flex: 1 1 160px;
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 4px 10px;
  margin: 0;
  color: var(--dsw-alias-label-secondary);
  font-size: 12px;
  line-height: 1.5;
}

.dsh-simple-office-ai-apply-label {
  color: var(--dsw-alias-label-primary);
  font-weight: 600;
}

.dsh-simple-office-ai-radio {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  white-space: nowrap;
  cursor: pointer;
}

.dsh-simple-office-ai-radio input {
  width: 13px;
  height: 13px;
  margin: 0;
  accent-color: var(--dsw-alias-brand-primary);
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
`;var ue={"renderer.title":"Simple Office","docx.loading":"正在打开文档…","docx.loadingEditor":"正在加载编辑器…","docx.readFailedTitle":"无法读取文档","docx.readFailedHint":"请检查文件是否仍然存在且可读取，然后重试。","docx.editorFailedTitle":"无法加载文档编辑器","docx.editorFailedHint":"文档内容已读取，但编辑器模块加载失败。请重试或刷新页面。","docx.badAddressTitle":"无法打开这个文档","docx.badAddressHint":"当前标签页没有指向本会话中的文件。","docx.badAddress":"无法识别当前会话中的文档地址。","docx.crashedTitle":"文档视图出现异常","docx.crashedHint":"请尝试重新加载文档；如果持续失败，文件可能包含暂不支持的格式。","docx.retry":"重试","docx.save":"保存","docx.refresh":"重新加载文档","docx.saving":"保存中…","docx.saved":"已保存","docx.unsaved":"未保存","docx.saveDenied":"当前会话没有写入这个文件的权限。","docx.fileMissing":"文件已不存在，无法保存。","docx.saveFailed":"保存失败，请重试。","docx.editorNotReady":"编辑器尚未准备好，请稍后再试。","docx.versionUnavailable":"无法获取当前文件版本，请重新打开文档后再试。","docx.externalChangeTitle":"文件已在外部修改","docx.externalChangeHint":"你还有未保存的修改。重新加载会丢弃这些修改；保留我的修改后，下次保存会覆盖磁盘上的版本。","docx.reloadDiscard":"重新加载（丢弃修改）","docx.keepMine":"保留我的修改","docx.conflictBusy":"正在处理…","ai.buttonLabel":"AI编辑","ai.buttonAria":"引用选中的文字并请 AI 编辑","ai.dialogTitle":"AI编辑","ai.dialogClose":"关闭","ai.sourceFile":"来源文件：","ai.selectedText":"选中的内容","ai.charUnit":"字符","ai.truncatedNotice":"选区超过 8000 个字符，已截断到 8000 个字符。","ai.quoteTruncated":"（选区已截断到 8000 个字符）","ai.instructionLabel":"希望 AI 怎么修改？","ai.instructionPlaceholder":"例如：把这段改成一句对账的古诗。","ai.instructionPrefix":"修改意见：","ai.confirm":"加入输入框","ai.sendNow":"立即发送","ai.cancel":"取消","ai.quoteLabel":"引用","ai.applyFileLabel":"是否应用文件","ai.yes":"是","ai.no":"否","ai.composerUnavailable":"当前会话的输入框尚未准备好，请稍后再试。","ai.insertFailed":"没能把引用加入输入框，请重试。"},he={"renderer.title":"Simple Office","docx.loading":"Opening document…","docx.loadingEditor":"Loading the editor…","docx.readFailedTitle":"Couldn't read the document","docx.readFailedHint":"Check that the file still exists and is readable, then try again.","docx.editorFailedTitle":"Couldn't load the document editor","docx.editorFailedHint":"The document was read, but the editor module failed to load. Try again or refresh the page.","docx.badAddressTitle":"Can't open this document","docx.badAddressHint":"This tab doesn't point to a file in the current session.","docx.badAddress":"This document address isn't a file in the current session.","docx.crashedTitle":"The document view stopped","docx.crashedHint":"Try reloading the document. If it keeps failing, the file may use content that is not supported yet.","docx.retry":"Retry","docx.save":"Save","docx.refresh":"Reload document","docx.saving":"Saving…","docx.saved":"Saved","docx.unsaved":"Unsaved changes","docx.saveDenied":"This session can't write to this file.","docx.fileMissing":"The file no longer exists, so it could not be saved.","docx.saveFailed":"Couldn't save. Try again.","docx.editorNotReady":"The editor is not ready yet. Try again in a moment.","docx.versionUnavailable":"The current file version is unavailable. Reopen the document and try again.","docx.externalChangeTitle":"The file changed on disk","docx.externalChangeHint":"You still have unsaved edits. Reloading discards them; keeping your edits means the next save overwrites the version on disk.","docx.reloadDiscard":"Reload (discard edits)","docx.keepMine":"Keep my edits","docx.conflictBusy":"Working…","ai.buttonLabel":"AI Edit","ai.buttonAria":"Quote the selected text and ask AI to edit it","ai.dialogTitle":"AI Edit","ai.dialogClose":"Close","ai.sourceFile":"Source file: ","ai.selectedText":"Selected text","ai.charUnit":"characters","ai.truncatedNotice":"The selection exceeds 8,000 characters and was truncated to 8,000.","ai.quoteTruncated":"(selection truncated to 8,000 characters)","ai.instructionLabel":"How should AI revise it?","ai.instructionPlaceholder":"For example: rewrite this as a classical line about reconciling accounts.","ai.instructionPrefix":"Instruction: ","ai.confirm":"Add to message","ai.sendNow":"Send now","ai.cancel":"Cancel","ai.quoteLabel":"Quote","ai.applyFileLabel":"Include file reference","ai.yes":"Yes","ai.no":"No","ai.composerUnavailable":"This session's input box isn't ready yet. Try again in a moment.","ai.insertFailed":"Couldn't add the quote to the input box. Try again."};var t=require("react/jsx-runtime"),me="simpleOffice",Ce="dsh-simple-office/docx",Qe="./client.docx.js",Ne="dsh-resource://file/",Ve="api/simple-office/save",Te=8e3,Ie="dsh-simple-office:ai-apply-file";function Xe(){try{return typeof localStorage>"u"?!0:localStorage.getItem(Ie)!=="false"}catch{return!0}}function Fe(e){try{typeof localStorage<"u"&&localStorage.setItem(Ie,e?"true":"false")}catch{}}var Ye=["slots","locale","documentPreviews","remote","remote.workspaceFiles","theme"],ne;function Ge(){if(ne!==void 0)return ne;let e=Promise.resolve().then(()=>require.async(Qe)).catch(r=>{throw ne===e&&(ne=void 0),r});return ne=e,e}function ae(e){try{if(typeof e!="string"||!e.startsWith(Ne))return null;let r=e.search(/[?#]/),c=e.slice(Ne.length,r===-1?void 0:r).split("/");if(c[0]!=="session")return null;let[m,...n]=c.slice(1);return!m||n.length===0?null:{sessionId:decodeURIComponent(m),path:n.map(decodeURIComponent).join("/")}}catch{return null}}function Je(){let e={selection:null,actionsRevision:0},r=new Set,c=new Map,m=new Map,n=()=>{for(let f of[...r])f()};return{subscribe(f){return r.add(f),()=>{r.delete(f)}},getSnapshot(){return e},setSelection(f){e.selection!==f&&(e={...e,selection:f},n())},clearSelection(f){e.selection!==null&&(f!==void 0&&e.selection.owner!==f||(e={...e,selection:null},n()))},setActions(f,E){let Y=c.get(f);if(E===void 0){if(Y===void 0)return;c.delete(f)}else{if(Y===E)return;c.set(f,E)}e={...e,actionsRevision:e.actionsRevision+1},n()},clearActions(f,E){c.get(f)===E&&(c.delete(f),e={...e,actionsRevision:e.actionsRevision+1},n())},actionsFor(f){return c.get(f)},setDraft(f,E){f&&m.set(f,String(E??""))},clearDraft(f,E){f&&m.get(f)===E&&m.delete(f)},draftFor(f){return m.get(f)??""}}}function ze(e,r){if(!e)return!1;let c=String(r&&r.source||"").trim(),m=String(r&&r.text||"").trim(),n=String(r&&r.instruction||"").trim(),f=String(r&&r.instructionPrefix||"").trim();if(m===""||n==="")return!1;let E=c===""?"":`[${c}]
`,Y=r&&r.truncatedNotice?`
${r.truncatedNotice}`:"",w=`${f}${n}${Y}`;try{let h=()=>{try{return typeof e.captureInsertion=="function"?e.captureInsertion():null}catch{return null}},a=p=>{if(!p)return null;let s=typeof p.end=="number"?p.end:p.start;return typeof s!="number"?p:{...p,start:s,end:s}},L=p=>{if(typeof e.insertText!="function")return!1;for(let s=0;s<2;s+=1){let v=a(h());if(!v)return!1;if(e.insertText(p,v)!==!1)return!0}return!1};if((()=>{let p=h();return!!(p&&(typeof p.start=="number"&&p.start>0||typeof p.start=="number"&&typeof p.end=="number"&&p.end>p.start))})()&&L(`
`),E!==""&&!L(E))return!1;let k=!1;if(typeof e.insertQuote=="function")try{k=e.insertQuote(m,r&&r.summary)!==!1}catch(p){console.error("[dsh-simple-office] insertQuote failed",p),k=!1}if(k){if(typeof e.insertText=="function"){let p=!1;for(let s=0;s<3&&!p;s+=1){let v=a(h());if(!v)break;p=e.insertText(`
${w}`,v)!==!1}p||console.error("[dsh-simple-office] quote was added but the instruction was not; it can be typed after the quote")}return!0}let W=m.split(`
`).map(p=>p?`> ${p}`:">").join(`
`);return L(`${W}
${w}`)}catch(h){return console.error("[dsh-simple-office] adding the quote failed",h),!1}}function Ze(e,r){if(e.length<=r)return e;let c=r,m=e.charCodeAt(c-1);return m>=55296&&m<=56319&&(c-=1),e.slice(0,c)}function be(e){return e instanceof Error?e.message:typeof e=="string"?e:e&&typeof e.message=="string"?e.message:""}var we=class extends i.Component{constructor(r){super(r),this.state={error:null}}static getDerivedStateFromError(r){return{error:r}}componentDidCatch(r){console.error("[dsh-simple-office] DOCX view crashed",r)}render(){return this.state.error!==null?this.props.fallback(this.state.error):this.props.children}};function Ae({label:e}){return(0,t.jsxs)("div",{className:"dsh-simple-office-state",role:"status","aria-live":"polite",children:[(0,t.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}),(0,t.jsx)("span",{children:e})]})}function ye({title:e,hint:r,detail:c,actionLabel:m,onAction:n}){return(0,t.jsxs)("div",{className:"dsh-simple-office-state",role:"alert",children:[(0,t.jsx)("div",{className:"dsh-simple-office-state-title",children:e}),r?(0,t.jsx)("p",{className:"dsh-simple-office-hint",children:r}):null,c?(0,t.jsx)("code",{className:"dsh-simple-office-detail",children:c}):null,n&&m?(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:n,children:m}):null]})}function et(e){e.effect(()=>e.locale.register(me,{zh:ue,en:he}),"dsh-simple-office: dictionaries");let r=e.locale.bind(me);e.effect(()=>e.documentPreviews.register({id:Ce,extensions:["docx"],binaryExtensions:["docx"],priority:"extension",title:()=>r("renderer.title"),loading:"renderer",wrap:!1}),"dsh-simple-office: docx preview definition");let c={subscribe:w=>e.on("theme/change",()=>{w()}),get:()=>e.theme.getTheme().active.colorScheme==="dark"?"dark":"light"},m={subscribe:w=>e.on("locale/change",()=>{w()}),get:()=>e.locale.getLocale().active},n=Je();function f(w){let{resourceAddress:h,content:a,t:L}=w,u=w.useTabInfo(),k=u.tab.signal,W=i.useSyncExternalStore(c.subscribe,c.get,c.get),p=i.useSyncExternalStore(m.subscribe,m.get,m.get),s=i.useMemo(()=>typeof L=="function"?L:o=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?ue:he)[o]??o,[L]),v=i.useMemo(()=>ae(h),[h]),M=i.useId(),ee=i.useRef({});ee.current={owner:M,sessionId:w.sessionId??(v===null?null:v.sessionId),visible:u.tab.visible,filePath:v===null?"document.docx":v.path,fileName:v===null?"document.docx":v.path.split("/").pop()||v.path};let H=a&&a.kind==="renderer"?a:null,le=H===null?-1:H.revision,te=a?a.kind:"none",[A,$]=i.useState({phase:"loading",bytes:null,error:"",problem:""}),ie=i.useRef(A);ie.current=A;let[P,_]=i.useState({phase:"loading",Component:null,error:"",retryable:!1}),[U,de]=i.useState(0),[Q,O]=i.useState(!1),q=i.useRef(!1),[j,oe]=i.useState(!1),K=i.useRef(!1),[G,x]=i.useState(""),[V,l]=i.useState(!1),[S,b]=i.useState(!1),I=i.useRef(!1);I.current=S;let g=i.useRef(H);g.current=H;let T=i.useRef(null),C=i.useRef(null),z=i.useRef(void 0),X=i.useRef(null),xe=i.useCallback(o=>{let d=ee.current;if(!o||!d.visible||!d.sessionId){n.clearSelection(d.owner);return}let F="",y=null;try{let B=typeof o.getSelectionRange=="function"?o.getSelectionRange():null,Z=B!==null&&B.anchor.blockId===B.head.blockId&&B.anchor.offset===B.head.offset;if(!B||Z){n.clearSelection(d.owner);return}F=typeof o.query=="function"?o.query({type:"selectedText"}):"",y=typeof o.getCaretRect=="function"?o.getCaretRect():null}catch(B){console.error("[dsh-simple-office] reading the selection failed",B),n.clearSelection(d.owner);return}let R=typeof F=="string"?F.trim():"";if(R===""||!y){n.clearSelection(d.owner);return}let N=R.length>Te;n.setSelection({owner:d.owner,sessionId:d.sessionId,filePath:d.filePath,fileName:d.fileName,text:N?Ze(R,Te):R,originalLength:R.length,truncated:N,rect:{x:y.x,y:y.y,width:y.width,height:y.height,top:y.top,right:y.right,bottom:y.bottom,left:y.left}})},[]);i.useEffect(()=>{let o=!0;return _({phase:"loading",Component:null,error:"",retryable:!1}),Ge().then(d=>{if(!o)return;let F=d&&d.DocxEditorBody;if(typeof F!="function"){_({phase:"error",Component:null,retryable:!1,error:"client.docx.js did not export DocxEditorBody"});return}_({phase:"ready",Component:F,error:"",retryable:!1})},d=>{o&&_({phase:"error",Component:null,error:be(d),retryable:!0})}),()=>{o=!1}},[U]),i.useEffect(()=>{if(H===null)return;let o=X.current===h;if(ie.current.phase==="ready"&&o){if(K.current){T.current=H;return}if(q.current){T.current=H,l(!0);return}}let d=!0,F=new AbortController,y=()=>{F.abort()};k.aborted?y():k.addEventListener("abort",y,{once:!0}),q.current=!1,K.current=!1,I.current=!1,T.current=null,C.current=null,z.current=void 0,O(!1),oe(!1),l(!1),x(""),b(!1),$({phase:"loading",bytes:null,error:"",problem:""}),n.clearSelection(M);let R=ae(h);return R===null?(g.current&&g.current.failed(),X.current=h,$({phase:"error",bytes:null,error:"",problem:"address"})):e.remote.workspaceFiles.readBytes(R.sessionId,R.path,{},F.signal).then(N=>{!d||F.signal.aborted||(N.ok?(z.current=N.value.version,X.current=h,T.current=null,g.current&&g.current.loaded(N.value.version),$({phase:"ready",bytes:N.value.data,error:"",problem:""})):(g.current&&g.current.failed(),X.current=h,$({phase:"error",bytes:null,error:be(N.error&&N.error.message),problem:"read"})))},N=>{!d||F.signal.aborted||(g.current&&g.current.failed(),X.current=h,$({phase:"error",bytes:null,error:be(N),problem:"read"}))}),()=>{d=!1,F.abort(),k.removeEventListener("abort",y)}},[te,le,h,k,M]),i.useEffect(()=>()=>{n.clearSelection(M)},[A.phase,P.phase,u.tab.visible,M,n]),i.useEffect(()=>{if(!Q||typeof window>"u")return;let o=d=>{d.preventDefault(),d.returnValue=""};return window.addEventListener("beforeunload",o),()=>window.removeEventListener("beforeunload",o)},[Q]);let ke=i.useCallback(o=>{C.current=o},[]),se=i.useCallback(o=>{o&&o.source||(q.current||(q.current=!0,O(!0)),x(""))},[]),ce=()=>{K.current||I.current||(q.current=!1,C.current=null,z.current=void 0,T.current=null,O(!1),l(!1),x(""),$({phase:"loading",bytes:null,error:"",problem:""}),n.clearSelection(M),g.current&&g.current.reload())},Ee=()=>{if(K.current||I.current)return;let o=ae(h);if(o===null){x(s("docx.badAddress"));return}I.current=!0,b(!0),e.remote.workspaceFiles.stat(o.sessionId,o.path,k).then(d=>{if(!k.aborted){if(I.current=!1,b(!1),!d.ok){console.error("[dsh-simple-office] could not read the external file version",d.error),x(s("docx.versionUnavailable"));return}z.current=d.value.version,T.current=null,g.current&&g.current.loaded(d.value.version),l(!1),x("")}},d=>{k.aborted||(I.current=!1,b(!1),console.error("[dsh-simple-office] could not read the external file version",d),x(s("docx.versionUnavailable")))})};async function ge(){if(!q.current||K.current||I.current||V)return;let o=C.current,d=ae(h),F=z.current;if(!o||typeof o.save!="function"){x(s("docx.editorNotReady"));return}if(d===null){x(s("docx.badAddress"));return}if(typeof F!="string"||F===""){x(s("docx.versionUnavailable"));return}let y=null;try{y=typeof o.getDocumentHandle=="function"?o.getDocumentHandle():null}catch{y=null}K.current=!0,oe(!0),x("");let R="";try{let N=await o.save();if(!(N instanceof ArrayBuffer)||N.byteLength===0)throw new Error("the editor returned no DOCX bytes");let B=new URLSearchParams({sessionId:d.sessionId,path:d.path,expectedVersion:F}),Z=await fetch(`${Ve}?${B.toString()}`,{method:"POST",headers:{"content-type":"application/octet-stream"},body:N,signal:k}),D=null;try{D=await Z.json()}catch{D=null}if(!Z.ok||!D||D.ok!==!0){if(R=D&&typeof D.code=="string"?D.code:"",R!=="stale")if(R==="sandbox"||R==="permission")x(s("docx.saveDenied"));else if(R==="not-found")x(s("docx.fileMissing"));else{let je=D&&typeof D.message=="string"&&D.message!==""?D.message:`HTTP ${Z.status}`;x(`${s("docx.saveFailed")} (${je})`)}console.error("[dsh-simple-office] save failed",{status:Z.status,code:R,message:D&&D.message});return}let fe=D.version;if(typeof fe!="string"||fe==="")throw new Error("the save response did not include a new file version");z.current=fe,T.current=null,g.current&&g.current.loaded(fe);let re=null;try{re=C.current&&typeof C.current.getDocumentHandle=="function"?C.current.getDocumentHandle():null}catch{re=null}y!==null&&re!==null&&y.loadId===re.loadId&&y.revision===re.revision&&(q.current=!1,O(!1)),x("")}catch(N){if(k.aborted)return;R===""&&(console.error("[dsh-simple-office] save request failed",N),x(s("docx.saveFailed")))}finally{K.current=!1,k.aborted||(oe(!1),(R==="stale"||T.current!==null)&&(T.current=null,l(!0)))}}let Le=o=>{!(o.ctrlKey||o.metaKey)||o.altKey||o.shiftKey||o.key.toLowerCase()==="s"&&(o.preventDefault(),o.stopPropagation(),ge())},Re=Q&&!j&&!S&&!V,De=()=>{ge()},J;if(A.phase==="error"){let o=A.problem==="address";J=(0,t.jsx)(ye,{title:s(o?"docx.badAddressTitle":"docx.readFailedTitle"),hint:s(o?"docx.badAddressHint":"docx.readFailedHint"),detail:A.error,actionLabel:o?void 0:s("docx.retry"),onAction:o?void 0:ce})}else if(A.phase==="loading")J=(0,t.jsx)(Ae,{label:s("docx.loading")});else if(P.phase==="error")J=(0,t.jsx)(ye,{title:s("docx.editorFailedTitle"),hint:s("docx.editorFailedHint"),detail:P.error,actionLabel:P.retryable?s("docx.retry"):void 0,onAction:P.retryable?()=>{de(o=>o+1)}:void 0});else if(P.phase==="loading")J=(0,t.jsx)(Ae,{label:s("docx.loadingEditor")});else{let o=P.Component;J=(0,t.jsx)(we,{fallback:d=>(0,t.jsx)(ye,{title:s("docx.crashedTitle"),hint:s("docx.crashedHint"),detail:be(d),actionLabel:s("docx.retry"),onAction:ce}),children:(0,t.jsx)(o,{bytes:A.bytes,colorMode:W,locale:p,onReady:ke,onChange:se,onSelectionChange:xe,onSave:De,canSave:Re})},h)}let Me=A.phase==="ready"&&P.phase==="ready",Pe=!Re;return(0,t.jsxs)("div",{className:"dsh-simple-office-root",onKeyDownCapture:Le,onScrollCapture:()=>{n.clearSelection(M)},children:[(0,t.jsx)("style",{"data-dsh-simple-office":"shell",children:ve}),Me?(0,t.jsxs)("div",{className:"dsh-simple-office-bar",children:[(0,t.jsxs)("div",{className:"dsh-simple-office-status",children:[(0,t.jsx)("span",{className:"dsh-simple-office-dot","data-dirty":Q?"true":void 0,"data-saving":j?"true":void 0,"aria-hidden":"true"}),(0,t.jsx)("span",{children:s(j?"docx.saving":Q?"docx.unsaved":"docx.saved")})]}),(0,t.jsxs)("div",{className:"dsh-simple-office-bar-actions",children:[(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-icon-button",title:s("docx.refresh"),"aria-label":s("docx.refresh"),onClick:ce,disabled:j||S,children:(0,t.jsxs)("svg",{viewBox:"0 0 24 24",width:"16",height:"16",fill:"none",stroke:"currentColor",strokeWidth:"1.8",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,t.jsx)("path",{d:"M20 11a8 8 0 0 0-13.7-5.7L4 8"}),(0,t.jsx)("path",{d:"M4 4v4h4"}),(0,t.jsx)("path",{d:"M4 13a8 8 0 0 0 13.7 5.7L20 16"}),(0,t.jsx)("path",{d:"M20 20v-4h-4"})]})}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-icon-button is-save",title:s(j?"docx.saving":"docx.save"),"aria-label":s(j?"docx.saving":"docx.save"),disabled:Pe,"aria-keyshortcuts":"Control+S Meta+S",onClick:()=>{ge()},children:j?(0,t.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}):(0,t.jsxs)("svg",{viewBox:"0 0 24 24",width:"16",height:"16",fill:"none",stroke:"currentColor",strokeWidth:"1.8",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,t.jsx)("path",{d:"M5 3h11l3 3v15H5z"}),(0,t.jsx)("path",{d:"M8 3v6h7V3"}),(0,t.jsx)("rect",{x:"8",y:"13",width:"8",height:"8",rx:"1"})]})})]})]}):null,V?(0,t.jsxs)("div",{className:"dsh-simple-office-conflict",role:"alert",children:[(0,t.jsx)("div",{className:"dsh-simple-office-conflict-title",children:s("docx.externalChangeTitle")}),(0,t.jsx)("p",{className:"dsh-simple-office-conflict-hint",children:s("docx.externalChangeHint")}),(0,t.jsxs)("div",{className:"dsh-simple-office-conflict-actions",children:[(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:ce,disabled:j||S,children:s("docx.reloadDiscard")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:Ee,disabled:j||S,children:s(S?"docx.conflictBusy":"docx.keepMine")})]})]}):null,G?(0,t.jsx)("div",{className:"dsh-simple-office-save-error",role:"alert",children:G}):null,J]})}function E(w){let h=w.sessionId,a=w.inputActions,L=w.useInput(u=>u.draft);return i.useEffect(()=>{if(!(!h||!a))return n.setActions(h,a),()=>{n.clearActions(h,a)}},[h,a]),i.useEffect(()=>{if(h)return n.setDraft(h,L),()=>{n.clearDraft(h,L)}},[h,L]),null}function Y(w){let h=i.useSyncExternalStore(n.subscribe,n.getSnapshot,n.getSnapshot),a=typeof w.t=="function"?w.t:l=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?ue:he)[l]??l,L=typeof w.useDocumentPortal=="function"?w.useDocumentPortal():null,[u,k]=i.useState(null),[W,p]=i.useState(""),[s,v]=i.useState(""),[M,ee]=i.useState(Xe),H=i.useRef(null),le=i.useRef(null),te=i.useRef(null),A=i.useRef(!1),$=i.useId(),ie=i.useId(),P=i.useId(),_=i.useId(),U=h.selection,de=U===null?void 0:n.actionsFor(U.sessionId);i.useEffect(()=>{if(!u)return;te.current=typeof document>"u"?null:document.activeElement;let l=typeof requestAnimationFrame=="function"?requestAnimationFrame(()=>{le.current?.focus()}):null;return()=>{l!==null&&typeof cancelAnimationFrame=="function"&&cancelAnimationFrame(l)}},[u]),i.useEffect(()=>{if(u||!A.current)return;A.current=!1;let l=te.current;te.current=null,l&&l.isConnected&&typeof l.focus=="function"&&l.focus()},[u]);let Q=()=>{!U||!de||(p(""),v(""),A.current=!1,k(U))},O=l=>{A.current=l,v(""),k(null)},q=l=>{if(!u)return;let S=n.actionsFor(u.sessionId);if(!S){v(a("ai.composerUnavailable"));return}let b=W.trim();if(b==="")return;let I=u.filePath||u.fileName||"document.docx",g=["[来源文件：","[Source file: ",`[${a("ai.sourceFile")}`],T=n.draftFor(u.sessionId),C=g.some(se=>T.includes(se)),z=M&&!C,X=u.text.length>160?`${u.text.slice(0,160)}…`:u.text,xe={label:a("ai.quoteLabel"),title:I,detail:`${a("ai.selectedText")} · ${u.originalLength} ${a("ai.charUnit")}`,body:X};if(!ze(S,{source:z?`${a("ai.sourceFile")}${I}`:"",text:u.text,summary:xe,instruction:b,instructionPrefix:a("ai.instructionPrefix"),truncatedNotice:u.truncated?a("ai.quoteTruncated"):""})){v(a("ai.insertFailed"));return}if(l===!0&&typeof S.submit=="function")try{S.submit()}catch(se){console.error("[dsh-simple-office] submitting the composer failed",se)}n.clearSelection(u.owner),A.current=!1,k(null),p(""),v("")},j=()=>{q(!1)},oe=()=>{q(!0)},K=l=>{if(l.key==="Escape"){l.preventDefault(),l.stopPropagation(),O(!0);return}if(l.key!=="Tab")return;let S=H.current;if(!S)return;let b=Array.from(S.querySelectorAll("button:not([disabled]), textarea:not([disabled])")).filter(z=>z instanceof HTMLElement);if(b.length===0){l.preventDefault();return}let I=b[0],g=b[b.length-1],T=typeof document>"u"?null:document.activeElement,C=T===null?-1:b.indexOf(T);l.shiftKey?C<=0&&(l.preventDefault(),g.focus()):(C===-1||C===b.length-1)&&(l.preventDefault(),I.focus())},G=null;if(U&&de&&U.rect){let l=typeof window>"u"?1024:window.innerWidth,S=typeof window>"u"?768:window.innerHeight,b=U.rect,I=typeof b.right=="number"?b.right:b.x+(b.width||0),g=typeof b.bottom=="number"?b.bottom:b.y+(b.height||0),T=Math.min(Math.max(8,I+4),Math.max(8,l-76)),C=g+6;C+30>S-8&&(C=Math.max(8,b.y-36)),G=(0,t.jsxs)("button",{type:"button",className:"dsh-simple-office-ai-button",style:{left:`${T}px`,top:`${C}px`},"aria-label":a("ai.buttonAria"),"aria-haspopup":"dialog",onPointerDown:z=>{z.pointerType==="mouse"&&z.preventDefault()},onMouseDown:z=>{z.preventDefault()},onClick:Q,children:[(0,t.jsxs)("svg",{className:"dsh-simple-office-ai-icon",viewBox:"0 0 24 24",fill:"none",stroke:"currentColor",strokeWidth:"2",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,t.jsx)("path",{d:"M21 11.5a8.38 8.38 0 0 1-.9 3.8 8.5 8.5 0 0 1-7.6 4.7 8.38 8.38 0 0 1-3.8-.9L3 21l1.9-5.7a8.38 8.38 0 0 1-.9-3.8 8.5 8.5 0 0 1 4.7-7.6 8.38 8.38 0 0 1 3.8-.9h.5a8.48 8.48 0 0 1 8 8v.5z"}),(0,t.jsx)("circle",{cx:"8.5",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"}),(0,t.jsx)("circle",{cx:"12",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"}),(0,t.jsx)("circle",{cx:"15.5",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"})]}),a("ai.buttonLabel")]})}let x=null;if(u&&(x=(0,t.jsxs)("div",{ref:H,className:"dsh-simple-office-ai-layer",role:"presentation",onKeyDownCapture:K,children:[(0,t.jsx)("div",{className:"dsh-simple-office-ai-mask","aria-hidden":"true",onMouseDown:l=>{l.target===l.currentTarget&&O(!0)}}),(0,t.jsxs)("div",{className:"dsh-simple-office-ai-dialog",role:"dialog","aria-modal":"true","aria-labelledby":$,tabIndex:-1,children:[(0,t.jsxs)("div",{className:"dsh-simple-office-ai-header",children:[(0,t.jsx)("h2",{id:$,className:"dsh-simple-office-ai-title",children:a("ai.dialogTitle")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-ai-close","aria-label":a("ai.dialogClose"),onClick:()=>O(!0),children:(0,t.jsx)("span",{"aria-hidden":"true",children:"×"})})]}),(0,t.jsxs)("p",{className:"dsh-simple-office-ai-source",children:[(0,t.jsx)("span",{children:a("ai.sourceFile")}),u.filePath||u.fileName]}),(0,t.jsxs)("p",{className:"dsh-simple-office-ai-meta",children:[a("ai.selectedText")," · ",u.originalLength," ",a("ai.charUnit")]}),(0,t.jsx)("pre",{className:"dsh-simple-office-ai-quote",children:u.text}),u.truncated?(0,t.jsx)("p",{className:"dsh-simple-office-ai-hint",children:a("ai.truncatedNotice")}):null,(0,t.jsx)("label",{className:"dsh-simple-office-ai-label",htmlFor:ie,children:a("ai.instructionLabel")}),(0,t.jsx)("textarea",{id:ie,ref:le,className:"dsh-simple-office-ai-textarea",rows:4,value:W,placeholder:a("ai.instructionPlaceholder"),onChange:l=>{p(l.target.value),s!==""&&v("")}}),s!==""?(0,t.jsx)("p",{className:"dsh-simple-office-ai-error",role:"alert",children:s}):null,(0,t.jsxs)("div",{className:"dsh-simple-office-ai-footer",children:[(0,t.jsxs)("div",{className:"dsh-simple-office-ai-apply-file",role:"radiogroup","aria-labelledby":P,children:[(0,t.jsx)("span",{id:P,className:"dsh-simple-office-ai-apply-label",children:a("ai.applyFileLabel")}),(0,t.jsxs)("label",{className:"dsh-simple-office-ai-radio",children:[(0,t.jsx)("input",{type:"radio",name:_,checked:M,onChange:()=>{ee(!0),Fe(!0)}}),(0,t.jsx)("span",{children:a("ai.yes")})]}),(0,t.jsxs)("label",{className:"dsh-simple-office-ai-radio",children:[(0,t.jsx)("input",{type:"radio",name:_,checked:!M,onChange:()=>{ee(!1),Fe(!1)}}),(0,t.jsx)("span",{children:a("ai.no")})]})]}),(0,t.jsxs)("div",{className:"dsh-simple-office-ai-actions",children:[(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:()=>O(!0),children:a("ai.cancel")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:j,disabled:W.trim()==="",children:a("ai.confirm")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:oe,disabled:W.trim()===""||typeof n.actionsFor(u.sessionId)?.submit!="function",children:a("ai.sendNow")})]})]})]})]})),G===null&&x===null)return null;let V=x===null?null:(0,t.jsxs)(t.Fragment,{children:[(0,t.jsx)("style",{"data-dsh-simple-office":"overlay",children:ve}),x]});return(0,t.jsxs)(t.Fragment,{children:[G,V===null?null:L===null?V:(0,t.jsx)(L,{children:V})]})}e.effect(()=>e.slots.inject("sidebar.right.tab.document",()=>e.slots.register({name:"sidebar.right.tab.document",key:Ce,locale:me},f)),"dsh-simple-office: docx preview body"),e.effect(()=>e.slots.inject("conversation.composer.dock",()=>e.slots.register({name:"conversation.composer.dock",id:"dsh-simple-office.composer-actions",order:900},E)),"dsh-simple-office: composer actions bridge"),e.effect(()=>e.slots.inject("shell.overlay",()=>e.slots.register({name:"shell.overlay",id:"dsh-simple-office.ai",order:100,locale:me},Y)),"dsh-simple-office: AI selection overlay")}

return module.exports;}});
