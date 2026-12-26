window.__ModuleLoader__.load({id:"dsh-simple-office",factory:require=>{var module={exports:{}};var exports=module.exports;var He=Object.create;var de=Object.defineProperty;var Be=Object.getOwnPropertyDescriptor;var qe=Object.getOwnPropertyNames;var $e=Object.getPrototypeOf,Ue=Object.prototype.hasOwnProperty;var Oe=(e,r)=>{for(var c in r)de(e,c,{get:r[c],enumerable:!0})},Re=(e,r,c,x)=>{if(r&&typeof r=="object"||typeof r=="function")for(let a of qe(r))!Ue.call(e,a)&&a!==c&&de(e,a,{get:()=>r[a],enumerable:!(x=Be(r,a))||x.enumerable});return e};var Ke=(e,r,c)=>(c=e!=null?He($e(e)):{},Re(r||!e||!e.__esModule?de(c,"default",{value:e,enumerable:!0}):c,e)),We=e=>Re(de({},"__esModule",{value:!0}),e);var ot={};Oe(ot,{appendQuoteToComposer:()=>Ne,apply:()=>tt,formatFileMentionForPath:()=>Ae,inject:()=>Ge,parseSessionFileAddress:()=>se});module.exports=We(ot);var o=Ke(require("react"),1);var xe=`.dsh-simple-office-root {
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
`;var ce={"renderer.title":"Simple Office","docx.loading":"正在打开文档…","docx.loadingEditor":"正在加载编辑器…","docx.readFailedTitle":"无法读取文档","docx.readFailedHint":"请检查文件是否仍然存在且可读取，然后重试。","docx.editorFailedTitle":"无法加载文档编辑器","docx.editorFailedHint":"文档内容已读取，但编辑器模块加载失败。请重试或刷新页面。","docx.badAddressTitle":"无法打开这个文档","docx.badAddressHint":"当前标签页没有指向本会话中的文件。","docx.badAddress":"无法识别当前会话中的文档地址。","docx.crashedTitle":"文档视图出现异常","docx.crashedHint":"请尝试重新加载文档；如果持续失败，文件可能包含暂不支持的格式。","docx.retry":"重试","docx.save":"保存","docx.refresh":"重新加载文档","docx.saving":"保存中…","docx.saved":"已保存","docx.unsaved":"未保存","docx.saveDenied":"当前会话没有写入这个文件的权限。","docx.fileMissing":"文件已不存在，无法保存。","docx.saveFailed":"保存失败，请重试。","docx.editorNotReady":"编辑器尚未准备好，请稍后再试。","docx.versionUnavailable":"无法获取当前文件版本，请重新打开文档后再试。","docx.externalChangeTitle":"文件已在外部修改","docx.externalChangeHint":"你还有未保存的修改。重新加载会丢弃这些修改；保留我的修改后，下次保存会覆盖磁盘上的版本。","docx.reloadDiscard":"重新加载（丢弃修改）","docx.keepMine":"保留我的修改","docx.conflictBusy":"正在处理…","ai.buttonLabel":"AI编辑","ai.buttonAria":"引用选中的文字并请 AI 编辑","ai.dialogTitle":"AI编辑","ai.dialogClose":"关闭","ai.selectedText":"选中的内容","ai.charUnit":"字符","ai.quoteTruncated":"（选区已截断到 8000 个字符）","ai.instructionPlaceholder":"说说你想怎么修改","ai.instructionPrefix":"修改意见：","ai.confirm":"加入输入框","ai.sendNow":"立即发送","ai.cancel":"取消","ai.quoteLabel":"引用","ai.applyFileLabel":"是否引用","ai.composerUnavailable":"当前会话的输入框尚未准备好，请稍后再试。","ai.insertFailed":"没能把引用加入输入框，请重试。","ai.referenceFailed":"没能把文件引用加入输入框，请重试。"},fe={"renderer.title":"Simple Office","docx.loading":"Opening document…","docx.loadingEditor":"Loading the editor…","docx.readFailedTitle":"Couldn't read the document","docx.readFailedHint":"Check that the file still exists and is readable, then try again.","docx.editorFailedTitle":"Couldn't load the document editor","docx.editorFailedHint":"The document was read, but the editor module failed to load. Try again or refresh the page.","docx.badAddressTitle":"Can't open this document","docx.badAddressHint":"This tab doesn't point to a file in the current session.","docx.badAddress":"This document address isn't a file in the current session.","docx.crashedTitle":"The document view stopped","docx.crashedHint":"Try reloading the document. If it keeps failing, the file may use content that is not supported yet.","docx.retry":"Retry","docx.save":"Save","docx.refresh":"Reload document","docx.saving":"Saving…","docx.saved":"Saved","docx.unsaved":"Unsaved changes","docx.saveDenied":"This session can't write to this file.","docx.fileMissing":"The file no longer exists, so it could not be saved.","docx.saveFailed":"Couldn't save. Try again.","docx.editorNotReady":"The editor is not ready yet. Try again in a moment.","docx.versionUnavailable":"The current file version is unavailable. Reopen the document and try again.","docx.externalChangeTitle":"The file changed on disk","docx.externalChangeHint":"You still have unsaved edits. Reloading discards them; keeping your edits means the next save overwrites the version on disk.","docx.reloadDiscard":"Reload (discard edits)","docx.keepMine":"Keep my edits","docx.conflictBusy":"Working…","ai.buttonLabel":"AI Edit","ai.buttonAria":"Quote the selected text and ask AI to edit it","ai.dialogTitle":"AI Edit","ai.dialogClose":"Close","ai.selectedText":"Selected text","ai.charUnit":"characters","ai.quoteTruncated":"(selection truncated to 8,000 characters)","ai.instructionPlaceholder":"Tell me how you want it changed","ai.instructionPrefix":"Instruction: ","ai.confirm":"Add to message","ai.sendNow":"Send now","ai.cancel":"Cancel","ai.quoteLabel":"Quote","ai.applyFileLabel":"Reference file","ai.composerUnavailable":"This session's input box isn't ready yet. Try again in a moment.","ai.insertFailed":"Couldn't add the quote to the input box. Try again.","ai.referenceFailed":"Couldn't add the file reference to the input box. Try again."};var t=require("react/jsx-runtime"),ue="simpleOffice",ke="dsh-simple-office/docx",Qe="./client.docx.js",Se="dsh-resource://file/",Ve="api/simple-office/save",Ce=8e3,Fe="dsh-simple-office:ai-apply-file";function Xe(){try{return typeof localStorage>"u"?!0:localStorage.getItem(Fe)!=="false"}catch{return!0}}function Ye(e){try{typeof localStorage<"u"&&localStorage.setItem(Fe,e?"true":"false")}catch{}}var Ge=["slots","locale","documentPreviews","remote","remote.workspaceFiles","theme","sessions","conversation"],re;function Je(){if(re!==void 0)return re;let e=Promise.resolve().then(()=>require.async(Qe)).catch(r=>{throw re===e&&(re=void 0),r});return re=e,e}function se(e){try{if(typeof e!="string"||!e.startsWith(Se))return null;let r=e.search(/[?#]/),c=e.slice(Se.length,r===-1?void 0:r).split("/");if(c[0]!=="session")return null;let[x,...a]=c.slice(1);return!x||a.length===0?null:{sessionId:decodeURIComponent(x),path:a.map(decodeURIComponent).join("/")}}catch{return null}}function Ze(){let e={selection:null,actionsRevision:0},r=new Set,c=new Map,x=new Map,a=()=>{for(let f of[...r])f()};return{subscribe(f){return r.add(f),()=>{r.delete(f)}},getSnapshot(){return e},setSelection(f){e.selection!==f&&(e={...e,selection:f},a())},clearSelection(f){e.selection!==null&&(f!==void 0&&e.selection.owner!==f||(e={...e,selection:null},a()))},setActions(f,z){let B=c.get(f);if(z===void 0){if(B===void 0)return;c.delete(f)}else{if(B===z)return;c.set(f,z)}e={...e,actionsRevision:e.actionsRevision+1},a()},clearActions(f,z){c.get(f)===z&&(c.delete(f),e={...e,actionsRevision:e.actionsRevision+1},a())},actionsFor(f){return c.get(f)},setFileReference(f,z){f&&(z?x.set(f,!0):x.delete(f))},clearFileReference(f,z){!f||!z||x.delete(f)},hasFileReference(f){return x.get(f)===!0}}}function Ne(e,r){if(!e)return!1;let c=String(r&&r.text||"").trim(),x=String(r&&r.instruction||"").trim(),a=String(r&&r.instructionPrefix||"").trim();if(c===""||x==="")return!1;let f=r&&r.truncatedNotice?`
${r.truncatedNotice}`:"",z=`${a}${x}${f}`;try{let B=()=>{try{return typeof e.captureInsertion=="function"?e.captureInsertion():null}catch{return null}},R=n=>{if(!n)return null;let N=typeof n.end=="number"?n.end:n.start;return typeof N!="number"?n:{...n,start:N,end:N}},m=n=>{if(typeof e.insertText!="function")return!1;for(let N=0;N<2;N+=1){let M=R(B());if(!M)return!1;if(e.insertText(n,M)!==!1)return!0}return!1};(()=>{let n=B();return!!(n&&(typeof n.start=="number"&&n.start>0||typeof n.start=="number"&&typeof n.end=="number"&&n.end>n.start))})()&&m(`
`);let D=!1;if(typeof e.insertQuote=="function")try{D=e.insertQuote(c,r&&r.summary)!==!1}catch(n){console.error("[dsh-simple-office] insertQuote failed",n),D=!1}if(D){if(typeof e.insertText=="function"){let n=!1;for(let N=0;N<3&&!n;N+=1){let M=R(B());if(!M)break;n=e.insertText(`
${z}`,M)!==!1}n||console.error("[dsh-simple-office] quote was added but the instruction was not; it can be typed after the quote")}return!0}let p=c.split(`
`).map(n=>n?`> ${n}`:">").join(`
`);return m(`${p}
${z}`)}catch(B){return console.error("[dsh-simple-office] adding the quote failed",B),!1}}function Ae(e){let r=typeof e=="string"?e:"";return r===""||/[\u0000-\u001f\u007f-\u009f"]/u.test(r)?null:/\s/u.test(r)?`@"${r}"`:`@${r}`}function et(e,r){if(e.length<=r)return e;let c=r,x=e.charCodeAt(c-1);return x>=55296&&x<=56319&&(c-=1),e.slice(0,c)}function pe(e){return e instanceof Error?e.message:typeof e=="string"?e:e&&typeof e.message=="string"?e.message:""}var ve=class extends o.Component{constructor(r){super(r),this.state={error:null}}static getDerivedStateFromError(r){return{error:r}}componentDidCatch(r){console.error("[dsh-simple-office] DOCX view crashed",r)}render(){return this.state.error!==null?this.props.fallback(this.state.error):this.props.children}};function Te({label:e}){return(0,t.jsxs)("div",{className:"dsh-simple-office-state",role:"status","aria-live":"polite",children:[(0,t.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}),(0,t.jsx)("span",{children:e})]})}function ge({title:e,hint:r,detail:c,actionLabel:x,onAction:a}){return(0,t.jsxs)("div",{className:"dsh-simple-office-state",role:"alert",children:[(0,t.jsx)("div",{className:"dsh-simple-office-state-title",children:e}),r?(0,t.jsx)("p",{className:"dsh-simple-office-hint",children:r}):null,c?(0,t.jsx)("code",{className:"dsh-simple-office-detail",children:c}):null,a&&x?(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:a,children:x}):null]})}function tt(e){e.effect(()=>e.locale.register(ue,{zh:ce,en:fe}),"dsh-simple-office: dictionaries");let r=e.locale.bind(ue);e.effect(()=>e.documentPreviews.register({id:ke,extensions:["docx"],binaryExtensions:["docx"],priority:"extension",title:()=>r("renderer.title"),loading:"renderer",wrap:!1}),"dsh-simple-office: docx preview definition");let c={subscribe:R=>e.on("theme/change",()=>{R()}),get:()=>e.theme.getTheme().active.colorScheme==="dark"?"dark":"light"},x={subscribe:R=>e.on("locale/change",()=>{R()}),get:()=>e.locale.getLocale().active},a=Ze();function f(R){let{resourceAddress:m,content:u,t:D}=R,p=R.useTabInfo(),n=p.tab.signal,N=o.useSyncExternalStore(c.subscribe,c.get,c.get),M=o.useSyncExternalStore(x.subscribe,x.get,x.get),l=o.useMemo(()=>typeof D=="function"?D:i=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?ce:fe)[i]??i,[D]),I=o.useMemo(()=>se(m),[m]),q=o.useId(),ne=o.useRef({});ne.current={owner:q,sessionId:R.sessionId??(I===null?null:I.sessionId),visible:p.tab.visible,filePath:I===null?"document.docx":I.path,fileName:I===null?"document.docx":I.path.split("/").pop()||I.path};let $=u&&u.kind==="renderer"?u:null,ae=$===null?-1:$.revision,ee=u?u.kind:"none",[E,U]=o.useState({phase:"loading",bytes:null,error:"",problem:""}),te=o.useRef(E);te.current=E;let[k,V]=o.useState({phase:"loading",Component:null,error:"",retryable:!1}),[X,he]=o.useState(0),[O,Y]=o.useState(!1),W=o.useRef(!1),[j,oe]=o.useState(!1),H=o.useRef(!1),[G,v]=o.useState(""),[s,S]=o.useState(!1),[b,P]=o.useState(!1),L=o.useRef(!1);L.current=b;let g=o.useRef($);g.current=$;let C=o.useRef(null),y=o.useRef(null),_=o.useRef(void 0),K=o.useRef(null),ye=o.useCallback(i=>{let d=ne.current;if(!i||!d.visible||!d.sessionId){a.clearSelection(d.owner);return}let A="",w=null;try{let h=typeof i.getSelectionRange=="function"?i.getSelectionRange():null,Q=h!==null&&h.anchor.blockId===h.head.blockId&&h.anchor.offset===h.head.offset;if(!h||Q){a.clearSelection(d.owner);return}A=typeof i.query=="function"?i.query({type:"selectedText"}):"",w=typeof i.getCaretRect=="function"?i.getCaretRect():null}catch(h){console.error("[dsh-simple-office] reading the selection failed",h),a.clearSelection(d.owner);return}let T=typeof A=="string"?A.trim():"";if(T===""||!w){a.clearSelection(d.owner);return}let F=T.length>Ce,be=typeof i.retainSelection=="function"?()=>{try{return i.retainSelection()}catch(h){return console.error("[dsh-simple-office] retaining the selection failed",h),null}}:null,Z=typeof i.releaseSelection=="function"?h=>{try{i.releaseSelection(h)}catch(Q){console.error("[dsh-simple-office] releasing the selection failed",Q)}}:null;a.setSelection({owner:d.owner,sessionId:d.sessionId,filePath:d.filePath,fileName:d.fileName,text:F?et(T,Ce):T,originalLength:T.length,truncated:F,rect:{x:w.x,y:w.y,width:w.width,height:w.height,top:w.top,right:w.right,bottom:w.bottom,left:w.left},retain:be,release:Z})},[]);o.useEffect(()=>{let i=!0;return V({phase:"loading",Component:null,error:"",retryable:!1}),Je().then(d=>{if(!i)return;let A=d&&d.DocxEditorBody;if(typeof A!="function"){V({phase:"error",Component:null,retryable:!1,error:"client.docx.js did not export DocxEditorBody"});return}V({phase:"ready",Component:A,error:"",retryable:!1})},d=>{i&&V({phase:"error",Component:null,error:pe(d),retryable:!0})}),()=>{i=!1}},[X]),o.useEffect(()=>{if($===null)return;let i=K.current===m;if(te.current.phase==="ready"&&i){if(H.current){C.current=$;return}if(W.current){C.current=$,S(!0);return}}let d=!0,A=new AbortController,w=()=>{A.abort()};n.aborted?w():n.addEventListener("abort",w,{once:!0}),W.current=!1,H.current=!1,L.current=!1,C.current=null,y.current=null,_.current=void 0,Y(!1),oe(!1),S(!1),v(""),P(!1),U({phase:"loading",bytes:null,error:"",problem:""}),a.clearSelection(q);let T=se(m);return T===null?(g.current&&g.current.failed(),K.current=m,U({phase:"error",bytes:null,error:"",problem:"address"})):e.remote.workspaceFiles.readBytes(T.sessionId,T.path,{},A.signal).then(F=>{!d||A.signal.aborted||(F.ok?(_.current=F.value.version,K.current=m,C.current=null,g.current&&g.current.loaded(F.value.version),U({phase:"ready",bytes:F.value.data,error:"",problem:""})):(g.current&&g.current.failed(),K.current=m,U({phase:"error",bytes:null,error:pe(F.error&&F.error.message),problem:"read"})))},F=>{!d||A.signal.aborted||(g.current&&g.current.failed(),K.current=m,U({phase:"error",bytes:null,error:pe(F),problem:"read"}))}),()=>{d=!1,A.abort(),n.removeEventListener("abort",w)}},[ee,ae,m,n,q]),o.useEffect(()=>()=>{a.clearSelection(q)},[E.phase,k.phase,p.tab.visible,q,a]),o.useEffect(()=>{if(!O||typeof window>"u")return;let i=d=>{d.preventDefault(),d.returnValue=""};return window.addEventListener("beforeunload",i),()=>window.removeEventListener("beforeunload",i)},[O]);let Ie=o.useCallback(i=>{y.current=i},[]),Ee=o.useCallback(i=>{i&&i.source||(W.current||(W.current=!0,Y(!0)),v(""))},[]),le=()=>{H.current||L.current||(W.current=!1,y.current=null,_.current=void 0,C.current=null,Y(!1),S(!1),v(""),U({phase:"loading",bytes:null,error:"",problem:""}),a.clearSelection(q),g.current&&g.current.reload())},ze=()=>{if(H.current||L.current)return;let i=se(m);if(i===null){v(l("docx.badAddress"));return}L.current=!0,P(!0),e.remote.workspaceFiles.stat(i.sessionId,i.path,n).then(d=>{if(!n.aborted){if(L.current=!1,P(!1),!d.ok){console.error("[dsh-simple-office] could not read the external file version",d.error),v(l("docx.versionUnavailable"));return}_.current=d.value.version,C.current=null,g.current&&g.current.loaded(d.value.version),S(!1),v("")}},d=>{n.aborted||(L.current=!1,P(!1),console.error("[dsh-simple-office] could not read the external file version",d),v(l("docx.versionUnavailable")))})};async function me(){if(!W.current||H.current||L.current||s)return;let i=y.current,d=se(m),A=_.current;if(!i||typeof i.save!="function"){v(l("docx.editorNotReady"));return}if(d===null){v(l("docx.badAddress"));return}if(typeof A!="string"||A===""){v(l("docx.versionUnavailable"));return}let w=null;try{w=typeof i.getDocumentHandle=="function"?i.getDocumentHandle():null}catch{w=null}H.current=!0,oe(!0),v("");let T="";try{let F=await i.save();if(!(F instanceof ArrayBuffer)||F.byteLength===0)throw new Error("the editor returned no DOCX bytes");let be=new URLSearchParams({sessionId:d.sessionId,path:d.path,expectedVersion:A}),Z=await fetch(`${Ve}?${be.toString()}`,{method:"POST",headers:{"content-type":"application/octet-stream"},body:F,signal:n}),h=null;try{h=await Z.json()}catch{h=null}if(!Z.ok||!h||h.ok!==!0){if(T=h&&typeof h.code=="string"?h.code:"",T!=="stale")if(T==="sandbox"||T==="permission")v(l("docx.saveDenied"));else if(T==="not-found")v(l("docx.fileMissing"));else{let je=h&&typeof h.message=="string"&&h.message!==""?h.message:`HTTP ${Z.status}`;v(`${l("docx.saveFailed")} (${je})`)}console.error("[dsh-simple-office] save failed",{status:Z.status,code:T,message:h&&h.message});return}let Q=h.version;if(typeof Q!="string"||Q==="")throw new Error("the save response did not include a new file version");_.current=Q,C.current=null,g.current&&g.current.loaded(Q);let ie=null;try{ie=y.current&&typeof y.current.getDocumentHandle=="function"?y.current.getDocumentHandle():null}catch{ie=null}w!==null&&ie!==null&&w.loadId===ie.loadId&&w.revision===ie.revision&&(W.current=!1,Y(!1)),v("")}catch(F){if(n.aborted)return;T===""&&(console.error("[dsh-simple-office] save request failed",F),v(l("docx.saveFailed")))}finally{H.current=!1,n.aborted||(oe(!1),(T==="stale"||C.current!==null)&&(C.current=null,S(!0)))}}let De=i=>{!(i.ctrlKey||i.metaKey)||i.altKey||i.shiftKey||i.key.toLowerCase()==="s"&&(i.preventDefault(),i.stopPropagation(),me())},we=O&&!j&&!b&&!s,Le=()=>{me()},J;if(E.phase==="error"){let i=E.problem==="address";J=(0,t.jsx)(ge,{title:l(i?"docx.badAddressTitle":"docx.readFailedTitle"),hint:l(i?"docx.badAddressHint":"docx.readFailedHint"),detail:E.error,actionLabel:i?void 0:l("docx.retry"),onAction:i?void 0:le})}else if(E.phase==="loading")J=(0,t.jsx)(Te,{label:l("docx.loading")});else if(k.phase==="error")J=(0,t.jsx)(ge,{title:l("docx.editorFailedTitle"),hint:l("docx.editorFailedHint"),detail:k.error,actionLabel:k.retryable?l("docx.retry"):void 0,onAction:k.retryable?()=>{he(i=>i+1)}:void 0});else if(k.phase==="loading")J=(0,t.jsx)(Te,{label:l("docx.loadingEditor")});else{let i=k.Component;J=(0,t.jsx)(ve,{fallback:d=>(0,t.jsx)(ge,{title:l("docx.crashedTitle"),hint:l("docx.crashedHint"),detail:pe(d),actionLabel:l("docx.retry"),onAction:le}),children:(0,t.jsx)(i,{bytes:E.bytes,colorMode:N,locale:M,onReady:Ie,onChange:Ee,onSelectionChange:ye,onSave:Le,canSave:we})},m)}let Pe=E.phase==="ready"&&k.phase==="ready",Me=!we;return(0,t.jsxs)("div",{className:"dsh-simple-office-root",onKeyDownCapture:De,onScrollCapture:()=>{a.clearSelection(q)},children:[(0,t.jsx)("style",{"data-dsh-simple-office":"shell",children:xe}),Pe?(0,t.jsxs)("div",{className:"dsh-simple-office-bar",children:[(0,t.jsxs)("div",{className:"dsh-simple-office-status",children:[(0,t.jsx)("span",{className:"dsh-simple-office-dot","data-dirty":O?"true":void 0,"data-saving":j?"true":void 0,"aria-hidden":"true"}),(0,t.jsx)("span",{children:l(j?"docx.saving":O?"docx.unsaved":"docx.saved")})]}),(0,t.jsxs)("div",{className:"dsh-simple-office-bar-actions",children:[(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-icon-button",title:l("docx.refresh"),"aria-label":l("docx.refresh"),onClick:le,disabled:j||b,children:(0,t.jsxs)("svg",{viewBox:"0 0 24 24",width:"16",height:"16",fill:"none",stroke:"currentColor",strokeWidth:"1.8",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,t.jsx)("path",{d:"M20 11a8 8 0 0 0-13.7-5.7L4 8"}),(0,t.jsx)("path",{d:"M4 4v4h4"}),(0,t.jsx)("path",{d:"M4 13a8 8 0 0 0 13.7 5.7L20 16"}),(0,t.jsx)("path",{d:"M20 20v-4h-4"})]})}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-icon-button is-save",title:l(j?"docx.saving":"docx.save"),"aria-label":l(j?"docx.saving":"docx.save"),disabled:Me,"aria-keyshortcuts":"Control+S Meta+S",onClick:()=>{me()},children:j?(0,t.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}):(0,t.jsxs)("svg",{viewBox:"0 0 24 24",width:"16",height:"16",fill:"none",stroke:"currentColor",strokeWidth:"1.8",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,t.jsx)("path",{d:"M5 3h11l3 3v15H5z"}),(0,t.jsx)("path",{d:"M8 3v6h7V3"}),(0,t.jsx)("rect",{x:"8",y:"13",width:"8",height:"8",rx:"1"})]})})]})]}):null,s?(0,t.jsxs)("div",{className:"dsh-simple-office-conflict",role:"alert",children:[(0,t.jsx)("div",{className:"dsh-simple-office-conflict-title",children:l("docx.externalChangeTitle")}),(0,t.jsx)("p",{className:"dsh-simple-office-conflict-hint",children:l("docx.externalChangeHint")}),(0,t.jsxs)("div",{className:"dsh-simple-office-conflict-actions",children:[(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:le,disabled:j||b,children:l("docx.reloadDiscard")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:ze,disabled:j||b,children:l(b?"docx.conflictBusy":"docx.keepMine")})]})]}):null,G?(0,t.jsx)("div",{className:"dsh-simple-office-save-error",role:"alert",children:G}):null,J]})}function z(R){let m=R.sessionId,u=R.inputActions,D=R.useInput(p=>p.occurrences.some(n=>n.appearance==="file"));return o.useEffect(()=>{if(!(!m||!u))return a.setActions(m,u),()=>{a.clearActions(m,u)}},[m,u]),o.useEffect(()=>{if(m)return a.setFileReference(m,D),()=>{a.clearFileReference(m,D)}},[m,D]),null}function B(R){let m=o.useSyncExternalStore(a.subscribe,a.getSnapshot,a.getSnapshot),u=typeof R.t=="function"?R.t:s=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?ce:fe)[s]??s,D=typeof R.useDocumentPortal=="function"?R.useDocumentPortal():null,[p,n]=o.useState(null),[N,M]=o.useState(""),[l,I]=o.useState(""),[q,ne]=o.useState(Xe),$=o.useRef(null),ae=o.useRef(null),ee=o.useRef(null),E=o.useRef(!1),U=o.useRef(null),te=o.useId(),k=m.selection,V=k===null?void 0:a.actionsFor(k.sessionId),X=o.useCallback(()=>{let s=U.current;U.current=null,s&&typeof s.selection.release=="function"&&s.selection.release(s.pin)},[]);o.useEffect(()=>()=>{X()},[X]),o.useEffect(()=>{if(!p)return;ee.current=typeof document>"u"?null:document.activeElement;let s=typeof requestAnimationFrame=="function"?requestAnimationFrame(()=>{ae.current?.focus()}):null;return()=>{s!==null&&typeof cancelAnimationFrame=="function"&&cancelAnimationFrame(s)}},[p]),o.useEffect(()=>{if(p||!E.current)return;E.current=!1;let s=ee.current;ee.current=null,s&&s.isConnected&&typeof s.focus=="function"&&s.focus()},[p]);let he=()=>{if(!k||!V)return;X();let s=typeof k.retain=="function"?k.retain():null;U.current=s==null?null:{selection:k,pin:s},M(""),I(""),E.current=!1,n(k)},O=s=>{X(),E.current=s,I(""),n(null)},Y=s=>{if(!p)return;let S=a.actionsFor(p.sessionId);if(!S){I(u("ai.composerUnavailable"));return}let b=N.trim();if(b==="")return;let P=p.filePath||p.fileName||"document.docx";if(q&&!a.hasFileReference(p.sessionId)){let y=Ae(P),_=!1;if(y!==null)try{let K=e.sessions.binding(p.sessionId);K!==void 0&&(_=e.conversation.input.for(K.ctx).addReferences([{source:"reference",ref:y,label:p.fileName||P,appearance:"file",clipboardText:y}]))}catch(K){console.error("[dsh-simple-office] adding the file reference failed",K)}if(!_){I(u("ai.referenceFailed"));return}}let L=p.text.length>160?`${p.text.slice(0,160)}…`:p.text,g={label:u("ai.quoteLabel"),title:P,detail:`${u("ai.selectedText")} · ${p.originalLength} ${u("ai.charUnit")}`,body:L};if(!Ne(S,{text:p.text,summary:g,instruction:b,instructionPrefix:u("ai.instructionPrefix"),truncatedNotice:p.truncated?u("ai.quoteTruncated"):""})){I(u("ai.insertFailed"));return}if(s===!0&&typeof S.submit=="function")try{S.submit()}catch(y){console.error("[dsh-simple-office] submitting the composer failed",y)}X(),a.clearSelection(p.owner),E.current=!1,n(null),M(""),I("")},W=()=>{Y(!1)},j=()=>{Y(!0)},oe=s=>{if(s.key==="Escape"){s.preventDefault(),s.stopPropagation(),O(!0);return}if(s.key!=="Tab")return;let S=$.current;if(!S)return;let b=Array.from(S.querySelectorAll("button:not([disabled]), textarea:not([disabled])")).filter(y=>y instanceof HTMLElement);if(b.length===0){s.preventDefault();return}let P=b[0],L=b[b.length-1],g=typeof document>"u"?null:document.activeElement,C=g===null?-1:b.indexOf(g);s.shiftKey?C<=0&&(s.preventDefault(),L.focus()):(C===-1||C===b.length-1)&&(s.preventDefault(),P.focus())},H=null;if(k&&V&&k.rect){let s=typeof window>"u"?1024:window.innerWidth,S=typeof window>"u"?768:window.innerHeight,b=k.rect,P=typeof b.right=="number"?b.right:b.x+(b.width||0),L=typeof b.bottom=="number"?b.bottom:b.y+(b.height||0),g=Math.min(Math.max(8,P+4),Math.max(8,s-76)),C=L+6;C+30>S-8&&(C=Math.max(8,b.y-36)),H=(0,t.jsxs)("button",{type:"button",className:"dsh-simple-office-ai-button",style:{left:`${g}px`,top:`${C}px`},"aria-label":u("ai.buttonAria"),"aria-haspopup":"dialog",onPointerDown:y=>{y.pointerType==="mouse"&&y.preventDefault()},onMouseDown:y=>{y.preventDefault()},onClick:he,children:[(0,t.jsxs)("svg",{className:"dsh-simple-office-ai-icon",viewBox:"0 0 24 24",fill:"none",stroke:"currentColor",strokeWidth:"2",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,t.jsx)("path",{d:"M21 11.5a8.38 8.38 0 0 1-.9 3.8 8.5 8.5 0 0 1-7.6 4.7 8.38 8.38 0 0 1-3.8-.9L3 21l1.9-5.7a8.38 8.38 0 0 1-.9-3.8 8.5 8.5 0 0 1 4.7-7.6 8.38 8.38 0 0 1 3.8-.9h.5a8.48 8.48 0 0 1 8 8v.5z"}),(0,t.jsx)("circle",{cx:"8.5",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"}),(0,t.jsx)("circle",{cx:"12",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"}),(0,t.jsx)("circle",{cx:"15.5",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"})]}),u("ai.buttonLabel")]})}let G=null;if(p&&(G=(0,t.jsxs)("div",{ref:$,className:"dsh-simple-office-ai-layer",role:"presentation",onKeyDownCapture:oe,children:[(0,t.jsx)("div",{className:"dsh-simple-office-ai-mask","aria-hidden":"true",onMouseDown:s=>{s.target===s.currentTarget&&O(!0)}}),(0,t.jsxs)("div",{className:"dsh-simple-office-ai-dialog",role:"dialog","aria-modal":"true","aria-labelledby":te,tabIndex:-1,children:[(0,t.jsxs)("div",{className:"dsh-simple-office-ai-header",children:[(0,t.jsx)("h2",{id:te,className:"dsh-simple-office-ai-title",children:u("ai.dialogTitle")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-ai-close","aria-label":u("ai.dialogClose"),onClick:()=>O(!0),children:(0,t.jsx)("span",{"aria-hidden":"true",children:"×"})})]}),(0,t.jsxs)("p",{className:"dsh-simple-office-ai-source",children:[(0,t.jsx)("span",{className:"dsh-simple-office-ai-source-path",children:p.filePath||p.fileName}),(0,t.jsxs)("label",{className:"dsh-simple-office-ai-checkbox",children:[(0,t.jsx)("input",{type:"checkbox",checked:q,onChange:s=>{let S=s.target.checked;ne(S),Ye(S)}}),(0,t.jsx)("span",{children:u("ai.applyFileLabel")})]})]}),(0,t.jsx)("textarea",{ref:ae,className:"dsh-simple-office-ai-textarea",rows:4,"aria-label":u("ai.instructionPlaceholder"),value:N,placeholder:u("ai.instructionPlaceholder"),onChange:s=>{M(s.target.value),l!==""&&I("")}}),l!==""?(0,t.jsx)("p",{className:"dsh-simple-office-ai-error",role:"alert",children:l}):null,(0,t.jsx)("div",{className:"dsh-simple-office-ai-footer",children:(0,t.jsxs)("div",{className:"dsh-simple-office-ai-actions",children:[(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:()=>O(!0),children:u("ai.cancel")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:W,disabled:N.trim()==="",children:u("ai.confirm")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:j,disabled:N.trim()===""||typeof a.actionsFor(p.sessionId)?.submit!="function",children:u("ai.sendNow")})]})})]})]})),H===null&&G===null)return null;let v=G===null?null:(0,t.jsxs)(t.Fragment,{children:[(0,t.jsx)("style",{"data-dsh-simple-office":"overlay",children:xe}),G]});return(0,t.jsxs)(t.Fragment,{children:[H,v===null?null:D===null?v:(0,t.jsx)(D,{children:v})]})}e.effect(()=>e.slots.inject("sidebar.right.tab.document",()=>e.slots.register({name:"sidebar.right.tab.document",key:ke,locale:ue},f)),"dsh-simple-office: docx preview body"),e.effect(()=>e.slots.inject("conversation.composer.dock",()=>e.slots.register({name:"conversation.composer.dock",id:"dsh-simple-office.composer-actions",order:900},z)),"dsh-simple-office: composer actions bridge"),e.effect(()=>e.slots.inject("shell.overlay",()=>e.slots.register({name:"shell.overlay",id:"dsh-simple-office.ai",order:100,locale:ue},B)),"dsh-simple-office: AI selection overlay")}

return module.exports;}});
