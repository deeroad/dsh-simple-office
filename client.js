window.__ModuleLoader__.load({id:"dsh-simple-office",factory:require=>{var module={exports:{}};var exports=module.exports;var je=Object.create;var ce=Object.defineProperty;var He=Object.getOwnPropertyDescriptor;var Be=Object.getOwnPropertyNames;var $e=Object.getPrototypeOf,qe=Object.prototype.hasOwnProperty;var Ue=(e,s)=>{for(var c in s)ce(e,c,{get:s[c],enumerable:!0})},Re=(e,s,c,b)=>{if(s&&typeof s=="object"||typeof s=="function")for(let a of Be(s))!qe.call(e,a)&&a!==c&&ce(e,a,{get:()=>s[a],enumerable:!(b=He(s,a))||b.enumerable});return e};var Oe=(e,s,c)=>(c=e!=null?je($e(e)):{},Re(s||!e||!e.__esModule?ce(c,"default",{value:e,enumerable:!0}):c,e)),Ke=e=>Re(ce({},"__esModule",{value:!0}),e);var tt={};Ue(tt,{appendQuoteToComposer:()=>Fe,apply:()=>et,inject:()=>Ye,parseSessionFileAddress:()=>ne});module.exports=Ke(tt);var o=Oe(require("react"),1);var ge=`.dsh-simple-office-root {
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
`;var fe={"renderer.title":"Simple Office","docx.loading":"正在打开文档…","docx.loadingEditor":"正在加载编辑器…","docx.readFailedTitle":"无法读取文档","docx.readFailedHint":"请检查文件是否仍然存在且可读取，然后重试。","docx.editorFailedTitle":"无法加载文档编辑器","docx.editorFailedHint":"文档内容已读取，但编辑器模块加载失败。请重试或刷新页面。","docx.badAddressTitle":"无法打开这个文档","docx.badAddressHint":"当前标签页没有指向本会话中的文件。","docx.badAddress":"无法识别当前会话中的文档地址。","docx.crashedTitle":"文档视图出现异常","docx.crashedHint":"请尝试重新加载文档；如果持续失败，文件可能包含暂不支持的格式。","docx.retry":"重试","docx.save":"保存","docx.refresh":"重新加载文档","docx.saving":"保存中…","docx.saved":"已保存","docx.unsaved":"未保存","docx.saveDenied":"当前会话没有写入这个文件的权限。","docx.fileMissing":"文件已不存在，无法保存。","docx.saveFailed":"保存失败，请重试。","docx.editorNotReady":"编辑器尚未准备好，请稍后再试。","docx.versionUnavailable":"无法获取当前文件版本，请重新打开文档后再试。","docx.externalChangeTitle":"文件已在外部修改","docx.externalChangeHint":"你还有未保存的修改。重新加载会丢弃这些修改；保留我的修改后，下次保存会覆盖磁盘上的版本。","docx.reloadDiscard":"重新加载（丢弃修改）","docx.keepMine":"保留我的修改","docx.conflictBusy":"正在处理…","ai.buttonLabel":"AI编辑","ai.buttonAria":"引用选中的文字并请 AI 编辑","ai.dialogTitle":"AI编辑","ai.dialogClose":"关闭","ai.sourceFile":"来源文件：","ai.selectedText":"选中的内容","ai.charUnit":"字符","ai.quoteTruncated":"（选区已截断到 8000 个字符）","ai.instructionPlaceholder":"说说你想怎么修改","ai.instructionPrefix":"修改意见：","ai.confirm":"加入输入框","ai.sendNow":"立即发送","ai.cancel":"取消","ai.quoteLabel":"引用","ai.applyFileLabel":"是否引用","ai.composerUnavailable":"当前会话的输入框尚未准备好，请稍后再试。","ai.insertFailed":"没能把引用加入输入框，请重试。"},ue={"renderer.title":"Simple Office","docx.loading":"Opening document…","docx.loadingEditor":"Loading the editor…","docx.readFailedTitle":"Couldn't read the document","docx.readFailedHint":"Check that the file still exists and is readable, then try again.","docx.editorFailedTitle":"Couldn't load the document editor","docx.editorFailedHint":"The document was read, but the editor module failed to load. Try again or refresh the page.","docx.badAddressTitle":"Can't open this document","docx.badAddressHint":"This tab doesn't point to a file in the current session.","docx.badAddress":"This document address isn't a file in the current session.","docx.crashedTitle":"The document view stopped","docx.crashedHint":"Try reloading the document. If it keeps failing, the file may use content that is not supported yet.","docx.retry":"Retry","docx.save":"Save","docx.refresh":"Reload document","docx.saving":"Saving…","docx.saved":"Saved","docx.unsaved":"Unsaved changes","docx.saveDenied":"This session can't write to this file.","docx.fileMissing":"The file no longer exists, so it could not be saved.","docx.saveFailed":"Couldn't save. Try again.","docx.editorNotReady":"The editor is not ready yet. Try again in a moment.","docx.versionUnavailable":"The current file version is unavailable. Reopen the document and try again.","docx.externalChangeTitle":"The file changed on disk","docx.externalChangeHint":"You still have unsaved edits. Reloading discards them; keeping your edits means the next save overwrites the version on disk.","docx.reloadDiscard":"Reload (discard edits)","docx.keepMine":"Keep my edits","docx.conflictBusy":"Working…","ai.buttonLabel":"AI Edit","ai.buttonAria":"Quote the selected text and ask AI to edit it","ai.dialogTitle":"AI Edit","ai.dialogClose":"Close","ai.sourceFile":"Source file: ","ai.selectedText":"Selected text","ai.charUnit":"characters","ai.quoteTruncated":"(selection truncated to 8,000 characters)","ai.instructionPlaceholder":"Tell me how you want it changed","ai.instructionPrefix":"Instruction: ","ai.confirm":"Add to message","ai.sendNow":"Send now","ai.cancel":"Cancel","ai.quoteLabel":"Quote","ai.applyFileLabel":"Reference file","ai.composerUnavailable":"This session's input box isn't ready yet. Try again in a moment.","ai.insertFailed":"Couldn't add the quote to the input box. Try again."};var t=require("react/jsx-runtime"),pe="simpleOffice",Se="dsh-simple-office/docx",_e="./client.docx.js",Ce="dsh-resource://file/",Qe="api/simple-office/save",Te=8e3,Ae="dsh-simple-office:ai-apply-file";function Ve(){try{return typeof localStorage>"u"?!0:localStorage.getItem(Ae)!=="false"}catch{return!0}}function Xe(e){try{typeof localStorage<"u"&&localStorage.setItem(Ae,e?"true":"false")}catch{}}var Ye=["slots","locale","documentPreviews","remote","remote.workspaceFiles","theme"],se;function Ge(){if(se!==void 0)return se;let e=Promise.resolve().then(()=>require.async(_e)).catch(s=>{throw se===e&&(se=void 0),s});return se=e,e}function ne(e){try{if(typeof e!="string"||!e.startsWith(Ce))return null;let s=e.search(/[?#]/),c=e.slice(Ce.length,s===-1?void 0:s).split("/");if(c[0]!=="session")return null;let[b,...a]=c.slice(1);return!b||a.length===0?null:{sessionId:decodeURIComponent(b),path:a.map(decodeURIComponent).join("/")}}catch{return null}}function Je(){let e={selection:null,actionsRevision:0},s=new Set,c=new Map,b=new Map,a=()=>{for(let f of[...s])f()};return{subscribe(f){return s.add(f),()=>{s.delete(f)}},getSnapshot(){return e},setSelection(f){e.selection!==f&&(e={...e,selection:f},a())},clearSelection(f){e.selection!==null&&(f!==void 0&&e.selection.owner!==f||(e={...e,selection:null},a()))},setActions(f,D){let G=c.get(f);if(D===void 0){if(G===void 0)return;c.delete(f)}else{if(G===D)return;c.set(f,D)}e={...e,actionsRevision:e.actionsRevision+1},a()},clearActions(f,D){c.get(f)===D&&(c.delete(f),e={...e,actionsRevision:e.actionsRevision+1},a())},actionsFor(f){return c.get(f)},setDraft(f,D){f&&b.set(f,String(D??""))},clearDraft(f,D){f&&b.get(f)===D&&b.delete(f)},draftFor(f){return b.get(f)??""}}}function Fe(e,s){if(!e)return!1;let c=String(s&&s.source||"").trim(),b=String(s&&s.text||"").trim(),a=String(s&&s.instruction||"").trim(),f=String(s&&s.instructionPrefix||"").trim();if(b===""||a==="")return!1;let D=c===""?"":`[${c}]
`,G=s&&s.truncatedNotice?`
${s.truncatedNotice}`:"",k=`${f}${a}${G}`;try{let p=()=>{try{return typeof e.captureInsertion=="function"?e.captureInsertion():null}catch{return null}},d=u=>{if(!u)return null;let r=typeof u.end=="number"?u.end:u.start;return typeof r!="number"?u:{...u,start:r,end:r}},I=u=>{if(typeof e.insertText!="function")return!1;for(let r=0;r<2;r+=1){let v=d(p());if(!v)return!1;if(e.insertText(u,v)!==!1)return!0}return!1};if((()=>{let u=p();return!!(u&&(typeof u.start=="number"&&u.start>0||typeof u.start=="number"&&typeof u.end=="number"&&u.end>u.start))})()&&I(`
`),D!==""&&!I(D))return!1;let T=!1;if(typeof e.insertQuote=="function")try{T=e.insertQuote(b,s&&s.summary)!==!1}catch(u){console.error("[dsh-simple-office] insertQuote failed",u),T=!1}if(T){if(typeof e.insertText=="function"){let u=!1;for(let r=0;r<3&&!u;r+=1){let v=d(p());if(!v)break;u=e.insertText(`
${k}`,v)!==!1}u||console.error("[dsh-simple-office] quote was added but the instruction was not; it can be typed after the quote")}return!0}let O=b.split(`
`).map(u=>u?`> ${u}`:">").join(`
`);return I(`${O}
${k}`)}catch(p){return console.error("[dsh-simple-office] adding the quote failed",p),!1}}function Ze(e,s){if(e.length<=s)return e;let c=s,b=e.charCodeAt(c-1);return b>=55296&&b<=56319&&(c-=1),e.slice(0,c)}function he(e){return e instanceof Error?e.message:typeof e=="string"?e:e&&typeof e.message=="string"?e.message:""}var ye=class extends o.Component{constructor(s){super(s),this.state={error:null}}static getDerivedStateFromError(s){return{error:s}}componentDidCatch(s){console.error("[dsh-simple-office] DOCX view crashed",s)}render(){return this.state.error!==null?this.props.fallback(this.state.error):this.props.children}};function Ne({label:e}){return(0,t.jsxs)("div",{className:"dsh-simple-office-state",role:"status","aria-live":"polite",children:[(0,t.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}),(0,t.jsx)("span",{children:e})]})}function ve({title:e,hint:s,detail:c,actionLabel:b,onAction:a}){return(0,t.jsxs)("div",{className:"dsh-simple-office-state",role:"alert",children:[(0,t.jsx)("div",{className:"dsh-simple-office-state-title",children:e}),s?(0,t.jsx)("p",{className:"dsh-simple-office-hint",children:s}):null,c?(0,t.jsx)("code",{className:"dsh-simple-office-detail",children:c}):null,a&&b?(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:a,children:b}):null]})}function et(e){e.effect(()=>e.locale.register(pe,{zh:fe,en:ue}),"dsh-simple-office: dictionaries");let s=e.locale.bind(pe);e.effect(()=>e.documentPreviews.register({id:Se,extensions:["docx"],binaryExtensions:["docx"],priority:"extension",title:()=>s("renderer.title"),loading:"renderer",wrap:!1}),"dsh-simple-office: docx preview definition");let c={subscribe:k=>e.on("theme/change",()=>{k()}),get:()=>e.theme.getTheme().active.colorScheme==="dark"?"dark":"light"},b={subscribe:k=>e.on("locale/change",()=>{k()}),get:()=>e.locale.getLocale().active},a=Je();function f(k){let{resourceAddress:p,content:d,t:I}=k,h=k.useTabInfo(),T=h.tab.signal,O=o.useSyncExternalStore(c.subscribe,c.get,c.get),u=o.useSyncExternalStore(b.subscribe,b.get,b.get),r=o.useMemo(()=>typeof I=="function"?I:i=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?fe:ue)[i]??i,[I]),v=o.useMemo(()=>ne(p),[p]),H=o.useId(),ae=o.useRef({});ae.current={owner:H,sessionId:k.sessionId??(v===null?null:v.sessionId),visible:h.tab.visible,filePath:v===null?"document.docx":v.path,fileName:v===null?"document.docx":v.path.split("/").pop()||v.path};let B=d&&d.kind==="renderer"?d:null,le=B===null?-1:B.revision,ee=d?d.kind:"none",[z,$]=o.useState({phase:"loading",bytes:null,error:"",problem:""}),te=o.useRef(z);te.current=z;let[R,_]=o.useState({phase:"loading",Component:null,error:"",retryable:!1}),[Q,me]=o.useState(0),[q,V]=o.useState(!1),U=o.useRef(!1),[P,oe]=o.useState(!1),M=o.useRef(!1),[X,y]=o.useState(""),[n,S]=o.useState(!1),[x,j]=o.useState(!1),L=o.useRef(!1);L.current=x;let g=o.useRef(B);g.current=B;let C=o.useRef(null),F=o.useRef(null),K=o.useRef(void 0),Y=o.useRef(null),we=o.useCallback(i=>{let l=ae.current;if(!i||!l.visible||!l.sessionId){a.clearSelection(l.owner);return}let E="",w=null;try{let m=typeof i.getSelectionRange=="function"?i.getSelectionRange():null,W=m!==null&&m.anchor.blockId===m.head.blockId&&m.anchor.offset===m.head.offset;if(!m||W){a.clearSelection(l.owner);return}E=typeof i.query=="function"?i.query({type:"selectedText"}):"",w=typeof i.getCaretRect=="function"?i.getCaretRect():null}catch(m){console.error("[dsh-simple-office] reading the selection failed",m),a.clearSelection(l.owner);return}let N=typeof E=="string"?E.trim():"";if(N===""||!w){a.clearSelection(l.owner);return}let A=N.length>Te,be=typeof i.retainSelection=="function"?()=>{try{return i.retainSelection()}catch(m){return console.error("[dsh-simple-office] retaining the selection failed",m),null}}:null,Z=typeof i.releaseSelection=="function"?m=>{try{i.releaseSelection(m)}catch(W){console.error("[dsh-simple-office] releasing the selection failed",W)}}:null;a.setSelection({owner:l.owner,sessionId:l.sessionId,filePath:l.filePath,fileName:l.fileName,text:A?Ze(N,Te):N,originalLength:N.length,truncated:A,rect:{x:w.x,y:w.y,width:w.width,height:w.height,top:w.top,right:w.right,bottom:w.bottom,left:w.left},retain:be,release:Z})},[]);o.useEffect(()=>{let i=!0;return _({phase:"loading",Component:null,error:"",retryable:!1}),Ge().then(l=>{if(!i)return;let E=l&&l.DocxEditorBody;if(typeof E!="function"){_({phase:"error",Component:null,retryable:!1,error:"client.docx.js did not export DocxEditorBody"});return}_({phase:"ready",Component:E,error:"",retryable:!1})},l=>{i&&_({phase:"error",Component:null,error:he(l),retryable:!0})}),()=>{i=!1}},[Q]),o.useEffect(()=>{if(B===null)return;let i=Y.current===p;if(te.current.phase==="ready"&&i){if(M.current){C.current=B;return}if(U.current){C.current=B,S(!0);return}}let l=!0,E=new AbortController,w=()=>{E.abort()};T.aborted?w():T.addEventListener("abort",w,{once:!0}),U.current=!1,M.current=!1,L.current=!1,C.current=null,F.current=null,K.current=void 0,V(!1),oe(!1),S(!1),y(""),j(!1),$({phase:"loading",bytes:null,error:"",problem:""}),a.clearSelection(H);let N=ne(p);return N===null?(g.current&&g.current.failed(),Y.current=p,$({phase:"error",bytes:null,error:"",problem:"address"})):e.remote.workspaceFiles.readBytes(N.sessionId,N.path,{},E.signal).then(A=>{!l||E.signal.aborted||(A.ok?(K.current=A.value.version,Y.current=p,C.current=null,g.current&&g.current.loaded(A.value.version),$({phase:"ready",bytes:A.value.data,error:"",problem:""})):(g.current&&g.current.failed(),Y.current=p,$({phase:"error",bytes:null,error:he(A.error&&A.error.message),problem:"read"})))},A=>{!l||E.signal.aborted||(g.current&&g.current.failed(),Y.current=p,$({phase:"error",bytes:null,error:he(A),problem:"read"}))}),()=>{l=!1,E.abort(),T.removeEventListener("abort",w)}},[ee,le,p,T,H]),o.useEffect(()=>()=>{a.clearSelection(H)},[z.phase,R.phase,h.tab.visible,H,a]),o.useEffect(()=>{if(!q||typeof window>"u")return;let i=l=>{l.preventDefault(),l.returnValue=""};return window.addEventListener("beforeunload",i),()=>window.removeEventListener("beforeunload",i)},[q]);let ie=o.useCallback(i=>{F.current=i},[]),Ee=o.useCallback(i=>{i&&i.source||(U.current||(U.current=!0,V(!0)),y(""))},[]),de=()=>{M.current||L.current||(U.current=!1,F.current=null,K.current=void 0,C.current=null,V(!1),S(!1),y(""),$({phase:"loading",bytes:null,error:"",problem:""}),a.clearSelection(H),g.current&&g.current.reload())},ze=()=>{if(M.current||L.current)return;let i=ne(p);if(i===null){y(r("docx.badAddress"));return}L.current=!0,j(!0),e.remote.workspaceFiles.stat(i.sessionId,i.path,T).then(l=>{if(!T.aborted){if(L.current=!1,j(!1),!l.ok){console.error("[dsh-simple-office] could not read the external file version",l.error),y(r("docx.versionUnavailable"));return}K.current=l.value.version,C.current=null,g.current&&g.current.loaded(l.value.version),S(!1),y("")}},l=>{T.aborted||(L.current=!1,j(!1),console.error("[dsh-simple-office] could not read the external file version",l),y(r("docx.versionUnavailable")))})};async function xe(){if(!U.current||M.current||L.current||n)return;let i=F.current,l=ne(p),E=K.current;if(!i||typeof i.save!="function"){y(r("docx.editorNotReady"));return}if(l===null){y(r("docx.badAddress"));return}if(typeof E!="string"||E===""){y(r("docx.versionUnavailable"));return}let w=null;try{w=typeof i.getDocumentHandle=="function"?i.getDocumentHandle():null}catch{w=null}M.current=!0,oe(!0),y("");let N="";try{let A=await i.save();if(!(A instanceof ArrayBuffer)||A.byteLength===0)throw new Error("the editor returned no DOCX bytes");let be=new URLSearchParams({sessionId:l.sessionId,path:l.path,expectedVersion:E}),Z=await fetch(`${Qe}?${be.toString()}`,{method:"POST",headers:{"content-type":"application/octet-stream"},body:A,signal:T}),m=null;try{m=await Z.json()}catch{m=null}if(!Z.ok||!m||m.ok!==!0){if(N=m&&typeof m.code=="string"?m.code:"",N!=="stale")if(N==="sandbox"||N==="permission")y(r("docx.saveDenied"));else if(N==="not-found")y(r("docx.fileMissing"));else{let Me=m&&typeof m.message=="string"&&m.message!==""?m.message:`HTTP ${Z.status}`;y(`${r("docx.saveFailed")} (${Me})`)}console.error("[dsh-simple-office] save failed",{status:Z.status,code:N,message:m&&m.message});return}let W=m.version;if(typeof W!="string"||W==="")throw new Error("the save response did not include a new file version");K.current=W,C.current=null,g.current&&g.current.loaded(W);let re=null;try{re=F.current&&typeof F.current.getDocumentHandle=="function"?F.current.getDocumentHandle():null}catch{re=null}w!==null&&re!==null&&w.loadId===re.loadId&&w.revision===re.revision&&(U.current=!1,V(!1)),y("")}catch(A){if(T.aborted)return;N===""&&(console.error("[dsh-simple-office] save request failed",A),y(r("docx.saveFailed")))}finally{M.current=!1,T.aborted||(oe(!1),(N==="stale"||C.current!==null)&&(C.current=null,S(!0)))}}let De=i=>{!(i.ctrlKey||i.metaKey)||i.altKey||i.shiftKey||i.key.toLowerCase()==="s"&&(i.preventDefault(),i.stopPropagation(),xe())},ke=q&&!P&&!x&&!n,Ie=()=>{xe()},J;if(z.phase==="error"){let i=z.problem==="address";J=(0,t.jsx)(ve,{title:r(i?"docx.badAddressTitle":"docx.readFailedTitle"),hint:r(i?"docx.badAddressHint":"docx.readFailedHint"),detail:z.error,actionLabel:i?void 0:r("docx.retry"),onAction:i?void 0:de})}else if(z.phase==="loading")J=(0,t.jsx)(Ne,{label:r("docx.loading")});else if(R.phase==="error")J=(0,t.jsx)(ve,{title:r("docx.editorFailedTitle"),hint:r("docx.editorFailedHint"),detail:R.error,actionLabel:R.retryable?r("docx.retry"):void 0,onAction:R.retryable?()=>{me(i=>i+1)}:void 0});else if(R.phase==="loading")J=(0,t.jsx)(Ne,{label:r("docx.loadingEditor")});else{let i=R.Component;J=(0,t.jsx)(ye,{fallback:l=>(0,t.jsx)(ve,{title:r("docx.crashedTitle"),hint:r("docx.crashedHint"),detail:he(l),actionLabel:r("docx.retry"),onAction:de}),children:(0,t.jsx)(i,{bytes:z.bytes,colorMode:O,locale:u,onReady:ie,onChange:Ee,onSelectionChange:we,onSave:Ie,canSave:ke})},p)}let Le=z.phase==="ready"&&R.phase==="ready",Pe=!ke;return(0,t.jsxs)("div",{className:"dsh-simple-office-root",onKeyDownCapture:De,onScrollCapture:()=>{a.clearSelection(H)},children:[(0,t.jsx)("style",{"data-dsh-simple-office":"shell",children:ge}),Le?(0,t.jsxs)("div",{className:"dsh-simple-office-bar",children:[(0,t.jsxs)("div",{className:"dsh-simple-office-status",children:[(0,t.jsx)("span",{className:"dsh-simple-office-dot","data-dirty":q?"true":void 0,"data-saving":P?"true":void 0,"aria-hidden":"true"}),(0,t.jsx)("span",{children:r(P?"docx.saving":q?"docx.unsaved":"docx.saved")})]}),(0,t.jsxs)("div",{className:"dsh-simple-office-bar-actions",children:[(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-icon-button",title:r("docx.refresh"),"aria-label":r("docx.refresh"),onClick:de,disabled:P||x,children:(0,t.jsxs)("svg",{viewBox:"0 0 24 24",width:"16",height:"16",fill:"none",stroke:"currentColor",strokeWidth:"1.8",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,t.jsx)("path",{d:"M20 11a8 8 0 0 0-13.7-5.7L4 8"}),(0,t.jsx)("path",{d:"M4 4v4h4"}),(0,t.jsx)("path",{d:"M4 13a8 8 0 0 0 13.7 5.7L20 16"}),(0,t.jsx)("path",{d:"M20 20v-4h-4"})]})}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-icon-button is-save",title:r(P?"docx.saving":"docx.save"),"aria-label":r(P?"docx.saving":"docx.save"),disabled:Pe,"aria-keyshortcuts":"Control+S Meta+S",onClick:()=>{xe()},children:P?(0,t.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}):(0,t.jsxs)("svg",{viewBox:"0 0 24 24",width:"16",height:"16",fill:"none",stroke:"currentColor",strokeWidth:"1.8",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,t.jsx)("path",{d:"M5 3h11l3 3v15H5z"}),(0,t.jsx)("path",{d:"M8 3v6h7V3"}),(0,t.jsx)("rect",{x:"8",y:"13",width:"8",height:"8",rx:"1"})]})})]})]}):null,n?(0,t.jsxs)("div",{className:"dsh-simple-office-conflict",role:"alert",children:[(0,t.jsx)("div",{className:"dsh-simple-office-conflict-title",children:r("docx.externalChangeTitle")}),(0,t.jsx)("p",{className:"dsh-simple-office-conflict-hint",children:r("docx.externalChangeHint")}),(0,t.jsxs)("div",{className:"dsh-simple-office-conflict-actions",children:[(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:de,disabled:P||x,children:r("docx.reloadDiscard")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:ze,disabled:P||x,children:r(x?"docx.conflictBusy":"docx.keepMine")})]})]}):null,X?(0,t.jsx)("div",{className:"dsh-simple-office-save-error",role:"alert",children:X}):null,J]})}function D(k){let p=k.sessionId,d=k.inputActions,I=k.useInput(h=>h.draft);return o.useEffect(()=>{if(!(!p||!d))return a.setActions(p,d),()=>{a.clearActions(p,d)}},[p,d]),o.useEffect(()=>{if(p)return a.setDraft(p,I),()=>{a.clearDraft(p,I)}},[p,I]),null}function G(k){let p=o.useSyncExternalStore(a.subscribe,a.getSnapshot,a.getSnapshot),d=typeof k.t=="function"?k.t:n=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?fe:ue)[n]??n,I=typeof k.useDocumentPortal=="function"?k.useDocumentPortal():null,[h,T]=o.useState(null),[O,u]=o.useState(""),[r,v]=o.useState(""),[H,ae]=o.useState(Ve),B=o.useRef(null),le=o.useRef(null),ee=o.useRef(null),z=o.useRef(!1),$=o.useRef(null),te=o.useId(),R=p.selection,_=R===null?void 0:a.actionsFor(R.sessionId),Q=o.useCallback(()=>{let n=$.current;$.current=null,n&&typeof n.selection.release=="function"&&n.selection.release(n.pin)},[]);o.useEffect(()=>()=>{Q()},[Q]),o.useEffect(()=>{if(!h)return;ee.current=typeof document>"u"?null:document.activeElement;let n=typeof requestAnimationFrame=="function"?requestAnimationFrame(()=>{le.current?.focus()}):null;return()=>{n!==null&&typeof cancelAnimationFrame=="function"&&cancelAnimationFrame(n)}},[h]),o.useEffect(()=>{if(h||!z.current)return;z.current=!1;let n=ee.current;ee.current=null,n&&n.isConnected&&typeof n.focus=="function"&&n.focus()},[h]);let me=()=>{if(!R||!_)return;Q();let n=typeof R.retain=="function"?R.retain():null;$.current=n==null?null:{selection:R,pin:n},u(""),v(""),z.current=!1,T(R)},q=n=>{Q(),z.current=n,v(""),T(null)},V=n=>{if(!h)return;let S=a.actionsFor(h.sessionId);if(!S){v(d("ai.composerUnavailable"));return}let x=O.trim();if(x==="")return;let j=h.filePath||h.fileName||"document.docx",L=["[来源文件：","[Source file: ",`[${d("ai.sourceFile")}`],g=a.draftFor(h.sessionId),C=L.some(ie=>g.includes(ie)),F=H&&!C,K=h.text.length>160?`${h.text.slice(0,160)}…`:h.text,Y={label:d("ai.quoteLabel"),title:j,detail:`${d("ai.selectedText")} · ${h.originalLength} ${d("ai.charUnit")}`,body:K};if(!Fe(S,{source:F?`${d("ai.sourceFile")}${j}`:"",text:h.text,summary:Y,instruction:x,instructionPrefix:d("ai.instructionPrefix"),truncatedNotice:h.truncated?d("ai.quoteTruncated"):""})){v(d("ai.insertFailed"));return}if(n===!0&&typeof S.submit=="function")try{S.submit()}catch(ie){console.error("[dsh-simple-office] submitting the composer failed",ie)}Q(),a.clearSelection(h.owner),z.current=!1,T(null),u(""),v("")},U=()=>{V(!1)},P=()=>{V(!0)},oe=n=>{if(n.key==="Escape"){n.preventDefault(),n.stopPropagation(),q(!0);return}if(n.key!=="Tab")return;let S=B.current;if(!S)return;let x=Array.from(S.querySelectorAll("button:not([disabled]), textarea:not([disabled])")).filter(F=>F instanceof HTMLElement);if(x.length===0){n.preventDefault();return}let j=x[0],L=x[x.length-1],g=typeof document>"u"?null:document.activeElement,C=g===null?-1:x.indexOf(g);n.shiftKey?C<=0&&(n.preventDefault(),L.focus()):(C===-1||C===x.length-1)&&(n.preventDefault(),j.focus())},M=null;if(R&&_&&R.rect){let n=typeof window>"u"?1024:window.innerWidth,S=typeof window>"u"?768:window.innerHeight,x=R.rect,j=typeof x.right=="number"?x.right:x.x+(x.width||0),L=typeof x.bottom=="number"?x.bottom:x.y+(x.height||0),g=Math.min(Math.max(8,j+4),Math.max(8,n-76)),C=L+6;C+30>S-8&&(C=Math.max(8,x.y-36)),M=(0,t.jsxs)("button",{type:"button",className:"dsh-simple-office-ai-button",style:{left:`${g}px`,top:`${C}px`},"aria-label":d("ai.buttonAria"),"aria-haspopup":"dialog",onPointerDown:F=>{F.pointerType==="mouse"&&F.preventDefault()},onMouseDown:F=>{F.preventDefault()},onClick:me,children:[(0,t.jsxs)("svg",{className:"dsh-simple-office-ai-icon",viewBox:"0 0 24 24",fill:"none",stroke:"currentColor",strokeWidth:"2",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,t.jsx)("path",{d:"M21 11.5a8.38 8.38 0 0 1-.9 3.8 8.5 8.5 0 0 1-7.6 4.7 8.38 8.38 0 0 1-3.8-.9L3 21l1.9-5.7a8.38 8.38 0 0 1-.9-3.8 8.5 8.5 0 0 1 4.7-7.6 8.38 8.38 0 0 1 3.8-.9h.5a8.48 8.48 0 0 1 8 8v.5z"}),(0,t.jsx)("circle",{cx:"8.5",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"}),(0,t.jsx)("circle",{cx:"12",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"}),(0,t.jsx)("circle",{cx:"15.5",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"})]}),d("ai.buttonLabel")]})}let X=null;if(h&&(X=(0,t.jsxs)("div",{ref:B,className:"dsh-simple-office-ai-layer",role:"presentation",onKeyDownCapture:oe,children:[(0,t.jsx)("div",{className:"dsh-simple-office-ai-mask","aria-hidden":"true",onMouseDown:n=>{n.target===n.currentTarget&&q(!0)}}),(0,t.jsxs)("div",{className:"dsh-simple-office-ai-dialog",role:"dialog","aria-modal":"true","aria-labelledby":te,tabIndex:-1,children:[(0,t.jsxs)("div",{className:"dsh-simple-office-ai-header",children:[(0,t.jsx)("h2",{id:te,className:"dsh-simple-office-ai-title",children:d("ai.dialogTitle")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-ai-close","aria-label":d("ai.dialogClose"),onClick:()=>q(!0),children:(0,t.jsx)("span",{"aria-hidden":"true",children:"×"})})]}),(0,t.jsxs)("p",{className:"dsh-simple-office-ai-source",children:[(0,t.jsx)("span",{className:"dsh-simple-office-ai-source-path",children:h.filePath||h.fileName}),(0,t.jsxs)("label",{className:"dsh-simple-office-ai-checkbox",children:[(0,t.jsx)("input",{type:"checkbox",checked:H,onChange:n=>{let S=n.target.checked;ae(S),Xe(S)}}),(0,t.jsx)("span",{children:d("ai.applyFileLabel")})]})]}),(0,t.jsx)("textarea",{ref:le,className:"dsh-simple-office-ai-textarea",rows:4,"aria-label":d("ai.instructionPlaceholder"),value:O,placeholder:d("ai.instructionPlaceholder"),onChange:n=>{u(n.target.value),r!==""&&v("")}}),r!==""?(0,t.jsx)("p",{className:"dsh-simple-office-ai-error",role:"alert",children:r}):null,(0,t.jsx)("div",{className:"dsh-simple-office-ai-footer",children:(0,t.jsxs)("div",{className:"dsh-simple-office-ai-actions",children:[(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:()=>q(!0),children:d("ai.cancel")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:U,disabled:O.trim()==="",children:d("ai.confirm")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:P,disabled:O.trim()===""||typeof a.actionsFor(h.sessionId)?.submit!="function",children:d("ai.sendNow")})]})})]})]})),M===null&&X===null)return null;let y=X===null?null:(0,t.jsxs)(t.Fragment,{children:[(0,t.jsx)("style",{"data-dsh-simple-office":"overlay",children:ge}),X]});return(0,t.jsxs)(t.Fragment,{children:[M,y===null?null:I===null?y:(0,t.jsx)(I,{children:y})]})}e.effect(()=>e.slots.inject("sidebar.right.tab.document",()=>e.slots.register({name:"sidebar.right.tab.document",key:Se,locale:pe},f)),"dsh-simple-office: docx preview body"),e.effect(()=>e.slots.inject("conversation.composer.dock",()=>e.slots.register({name:"conversation.composer.dock",id:"dsh-simple-office.composer-actions",order:900},D)),"dsh-simple-office: composer actions bridge"),e.effect(()=>e.slots.inject("shell.overlay",()=>e.slots.register({name:"shell.overlay",id:"dsh-simple-office.ai",order:100,locale:pe},G)),"dsh-simple-office: AI selection overlay")}

return module.exports;}});
