window.__ModuleLoader__.load({id:"dsh-simple-office",factory:require=>{var module={exports:{}};var exports=module.exports;var He=Object.create;var de=Object.defineProperty;var je=Object.getOwnPropertyDescriptor;var qe=Object.getOwnPropertyNames;var Pe=Object.getPrototypeOf,Be=Object.prototype.hasOwnProperty;var Ue=(e,n)=>{for(var c in n)de(e,c,{get:n[c],enumerable:!0})},we=(e,n,c,p)=>{if(n&&typeof n=="object"||typeof n=="function")for(let i of qe(n))!Be.call(e,i)&&i!==c&&de(e,i,{get:()=>n[i],enumerable:!(p=je(n,i))||p.enumerable});return e};var $e=(e,n,c)=>(c=e!=null?He(Pe(e)):{},we(n||!e||!e.__esModule?de(c,"default",{value:e,enumerable:!0}):c,e)),Oe=e=>we(de({},"__esModule",{value:!0}),e);var Je={};Ue(Je,{appendQuoteToComposer:()=>Te,apply:()=>Ye,inject:()=>Ve,parseSessionFileAddress:()=>se});module.exports=Oe(Je);var s=$e(require("react"),1);var be=`.dsh-simple-office-root {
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

.dsh-simple-office-ai-footer .dsh-simple-office-ai-hint {
  flex: 1 1 160px;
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
`;var ce={"renderer.title":"DOCX 编辑器","docx.loading":"正在打开文档…","docx.loadingEditor":"正在加载编辑器…","docx.readFailedTitle":"无法读取文档","docx.readFailedHint":"请检查文件是否仍然存在且可读取，然后重试。","docx.editorFailedTitle":"无法加载文档编辑器","docx.editorFailedHint":"文档内容已读取，但编辑器模块加载失败。请重试或刷新页面。","docx.badAddressTitle":"无法打开这个文档","docx.badAddressHint":"当前标签页没有指向本会话中的文件。","docx.badAddress":"无法识别当前会话中的文档地址。","docx.crashedTitle":"文档视图出现异常","docx.crashedHint":"请尝试重新加载文档；如果持续失败，文件可能包含暂不支持的格式。","docx.retry":"重试","docx.save":"保存","docx.refresh":"重新加载文档","docx.saving":"保存中…","docx.saved":"已保存","docx.unsaved":"未保存","docx.saveDenied":"当前会话没有写入这个文件的权限。","docx.fileMissing":"文件已不存在，无法保存。","docx.saveFailed":"保存失败，请重试。","docx.editorNotReady":"编辑器尚未准备好，请稍后再试。","docx.versionUnavailable":"无法获取当前文件版本，请重新打开文档后再试。","docx.externalChangeTitle":"文件已在外部修改","docx.externalChangeHint":"你还有未保存的修改。重新加载会丢弃这些修改；保留我的修改后，下次保存会覆盖磁盘上的版本。","docx.reloadDiscard":"重新加载（丢弃修改）","docx.keepMine":"保留我的修改","docx.conflictBusy":"正在处理…","ai.buttonLabel":"AI编辑","ai.buttonAria":"引用选中的文字并请 AI 编辑","ai.dialogTitle":"AI编辑","ai.dialogClose":"关闭","ai.sourceFile":"来源文件：","ai.selectedText":"选中的内容","ai.charUnit":"字符","ai.truncatedNotice":"选区超过 8000 个字符，已截断到 8000 个字符。","ai.quoteTruncated":"（选区已截断到 8000 个字符）","ai.instructionLabel":"希望 AI 怎么修改？","ai.instructionPlaceholder":"例如：把这段改得更简洁，并保留所有数字。","ai.confirm":"加入输入框","ai.sendNow":"立即发送","ai.cancel":"取消","ai.confirmHint":"加入输入框不会发送；立即发送会提交当前输入框的全部内容。","ai.quoteLabel":"引用","ai.composerUnavailable":"当前会话的输入框尚未准备好，请稍后再试。","ai.insertFailed":"没能把引用加入输入框，请重试。"},fe={"renderer.title":"DOCX editor","docx.loading":"Opening document…","docx.loadingEditor":"Loading the editor…","docx.readFailedTitle":"Couldn't read the document","docx.readFailedHint":"Check that the file still exists and is readable, then try again.","docx.editorFailedTitle":"Couldn't load the document editor","docx.editorFailedHint":"The document was read, but the editor module failed to load. Try again or refresh the page.","docx.badAddressTitle":"Can't open this document","docx.badAddressHint":"This tab doesn't point to a file in the current session.","docx.badAddress":"This document address isn't a file in the current session.","docx.crashedTitle":"The document view stopped","docx.crashedHint":"Try reloading the document. If it keeps failing, the file may use content that is not supported yet.","docx.retry":"Retry","docx.save":"Save","docx.refresh":"Reload document","docx.saving":"Saving…","docx.saved":"Saved","docx.unsaved":"Unsaved changes","docx.saveDenied":"This session can't write to this file.","docx.fileMissing":"The file no longer exists, so it could not be saved.","docx.saveFailed":"Couldn't save. Try again.","docx.editorNotReady":"The editor is not ready yet. Try again in a moment.","docx.versionUnavailable":"The current file version is unavailable. Reopen the document and try again.","docx.externalChangeTitle":"The file changed on disk","docx.externalChangeHint":"You still have unsaved edits. Reloading discards them; keeping your edits means the next save overwrites the version on disk.","docx.reloadDiscard":"Reload (discard edits)","docx.keepMine":"Keep my edits","docx.conflictBusy":"Working…","ai.buttonLabel":"AI Edit","ai.buttonAria":"Quote the selected text and ask AI to edit it","ai.dialogTitle":"AI Edit","ai.dialogClose":"Close","ai.sourceFile":"Source file: ","ai.selectedText":"Selected text","ai.charUnit":"characters","ai.truncatedNotice":"The selection exceeds 8,000 characters and was truncated to 8,000.","ai.quoteTruncated":"(selection truncated to 8,000 characters)","ai.instructionLabel":"How should AI revise it?","ai.instructionPlaceholder":"For example: make this more concise and keep every number.","ai.confirm":"Add to message","ai.sendNow":"Send now","ai.cancel":"Cancel","ai.confirmHint":"Add to message only fills the input; Send now submits everything in the input.","ai.quoteLabel":"Quote","ai.composerUnavailable":"This session's input box isn't ready yet. Try again in a moment.","ai.insertFailed":"Couldn't add the quote to the input box. Try again."};var t=require("react/jsx-runtime"),ue="simpleOffice",ke="dsh-simple-office/docx",We="./client.docx.js",Re="dsh-resource://file/",Qe="api/simple-office/save",Ce=8e3,Ve=["slots","locale","documentPreviews","remote","remote.workspaceFiles","theme"],ie;function Xe(){if(ie!==void 0)return ie;let e=Promise.resolve().then(()=>require.async(We)).catch(n=>{throw ie===e&&(ie=void 0),n});return ie=e,e}function se(e){try{if(typeof e!="string"||!e.startsWith(Re))return null;let n=e.search(/[?#]/),c=e.slice(Re.length,n===-1?void 0:n).split("/");if(c[0]!=="session")return null;let[p,...i]=c.slice(1);return!p||i.length===0?null:{sessionId:decodeURIComponent(p),path:i.map(decodeURIComponent).join("/")}}catch{return null}}function _e(){let e={selection:null,actionsRevision:0},n=new Set,c=new Map,p=()=>{for(let i of[...n])i()};return{subscribe(i){return n.add(i),()=>{n.delete(i)}},getSnapshot(){return e},setSelection(i){e.selection!==i&&(e={...e,selection:i},p())},clearSelection(i){e.selection!==null&&(i!==void 0&&e.selection.owner!==i||(e={...e,selection:null},p()))},setActions(i,F){let K=c.get(i);if(F===void 0){if(K===void 0)return;c.delete(i)}else{if(K===F)return;c.set(i,F)}e={...e,actionsRevision:e.actionsRevision+1},p()},clearActions(i,F){c.get(i)===F&&(c.delete(i),e={...e,actionsRevision:e.actionsRevision+1},p())},actionsFor(i){return c.get(i)}}}function Te(e,n){if(!e)return!1;let c=String(n&&n.quote||"").trim(),p=String(n&&n.instruction||"").trim();if(c===""||p==="")return!1;try{let i=()=>{try{return typeof e.captureInsertion=="function"?e.captureInsertion():null}catch{return null}},F=o=>{if(!o)return null;let y=typeof o.end=="number"?o.end:o.start;return typeof y!="number"?o:{...o,start:y,end:y}},K=o=>{if(typeof e.insertText!="function")return!1;for(let y=0;y<2;y+=1){let f=F(i());if(!f)return!1;if(e.insertText(o,f)!==!1)return!0}return!1};(()=>{let o=i();return!!(o&&(typeof o.start=="number"&&o.start>0||typeof o.start=="number"&&typeof o.end=="number"&&o.end>o.start))})()&&K(`
`);let x=!1;if(typeof e.insertQuote=="function")try{x=e.insertQuote(c,n&&n.summary)!==!1}catch(o){console.error("[dsh-simple-office] insertQuote failed",o),x=!1}if(x){if(typeof e.insertText=="function"){let o=!1;for(let y=0;y<3&&!o;y+=1){let f=F(i());if(!f)break;o=e.insertText(` ${p}`,f)!==!1}o||console.error("[dsh-simple-office] quote was added but the instruction was not; it can be typed after the quote")}return!0}let m=c.split(`
`).map(o=>o?`> ${o}`:">").join(`
`);return K(`${m}
${p}`)}catch(i){return console.error("[dsh-simple-office] adding the quote failed",i),!1}}function Ge(e,n){if(e.length<=n)return e;let c=n,p=e.charCodeAt(c-1);return p>=55296&&p<=56319&&(c-=1),e.slice(0,c)}function pe(e){return e instanceof Error?e.message:typeof e=="string"?e:e&&typeof e.message=="string"?e.message:""}var ge=class extends s.Component{constructor(n){super(n),this.state={error:null}}static getDerivedStateFromError(n){return{error:n}}componentDidCatch(n){console.error("[dsh-simple-office] DOCX view crashed",n)}render(){return this.state.error!==null?this.props.fallback(this.state.error):this.props.children}};function Se({label:e}){return(0,t.jsxs)("div",{className:"dsh-simple-office-state",role:"status","aria-live":"polite",children:[(0,t.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}),(0,t.jsx)("span",{children:e})]})}function xe({title:e,hint:n,detail:c,actionLabel:p,onAction:i}){return(0,t.jsxs)("div",{className:"dsh-simple-office-state",role:"alert",children:[(0,t.jsx)("div",{className:"dsh-simple-office-state-title",children:e}),n?(0,t.jsx)("p",{className:"dsh-simple-office-hint",children:n}):null,c?(0,t.jsx)("code",{className:"dsh-simple-office-detail",children:c}):null,i&&p?(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:i,children:p}):null]})}function Ye(e){e.effect(()=>e.locale.register(ue,{zh:ce,en:fe}),"dsh-simple-office: dictionaries");let n=e.locale.bind(ue);e.effect(()=>e.documentPreviews.register({id:ke,extensions:["docx"],binaryExtensions:["docx"],priority:"extension",title:()=>n("renderer.title"),loading:"renderer",wrap:!1}),"dsh-simple-office: docx preview definition");let c={subscribe:x=>e.on("theme/change",()=>{x()}),get:()=>e.theme.getTheme().active.colorScheme==="dark"?"dark":"light"},p={subscribe:x=>e.on("locale/change",()=>{x()}),get:()=>e.locale.getLocale().active},i=_e();function F(x){let{resourceAddress:m,content:o,t:y}=x,f=x.useTabInfo(),S=f.tab.signal,V=s.useSyncExternalStore(c.subscribe,c.get,c.get),Y=s.useSyncExternalStore(p.subscribe,p.get,p.get),l=s.useMemo(()=>typeof y=="function"?y:r=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?ce:fe)[r]??r,[y]),T=s.useMemo(()=>se(m),[m]),L=s.useId(),J=s.useRef({});J.current={owner:L,sessionId:x.sessionId??(T===null?null:T.sessionId),visible:f.tab.visible,filePath:T===null?"document.docx":T.path,fileName:T===null?"document.docx":T.path.split("/").pop()||T.path};let D=o&&o.kind==="renderer"?o:null,W=D===null?-1:D.revision,re=o?o.kind:"none",[I,N]=s.useState({phase:"loading",bytes:null,error:"",problem:""}),Z=s.useRef(I);Z.current=I;let[M,P]=s.useState({phase:"loading",Component:null,error:"",retryable:!1}),[ne,he]=s.useState(0),[B,U]=s.useState(!1),E=s.useRef(!1),[a,z]=s.useState(!1),u=s.useRef(!1),[$,h]=s.useState(""),[H,k]=s.useState(!1),[R,ee]=s.useState(!1),j=s.useRef(!1);j.current=R;let C=s.useRef(D);C.current=D;let O=s.useRef(null),Q=s.useRef(null),X=s.useRef(void 0),te=s.useRef(null),Ne=s.useCallback(r=>{let d=J.current;if(!r||!d.visible||!d.sessionId){i.clearSelection(d.owner);return}let w="",b=null;try{let q=typeof r.getSelectionRange=="function"?r.getSelectionRange():null,G=q!==null&&q.anchor.blockId===q.head.blockId&&q.anchor.offset===q.head.offset;if(!q||G){i.clearSelection(d.owner);return}w=typeof r.query=="function"?r.query({type:"selectedText"}):"",b=typeof r.getCaretRect=="function"?r.getCaretRect():null}catch(q){console.error("[dsh-simple-office] reading the selection failed",q),i.clearSelection(d.owner);return}let g=typeof w=="string"?w.trim():"";if(g===""||!b){i.clearSelection(d.owner);return}let v=g.length>Ce;i.setSelection({owner:d.owner,sessionId:d.sessionId,filePath:d.filePath,fileName:d.fileName,text:v?Ge(g,Ce):g,originalLength:g.length,truncated:v,rect:{x:b.x,y:b.y,width:b.width,height:b.height,top:b.top,right:b.right,bottom:b.bottom,left:b.left}})},[]);s.useEffect(()=>{let r=!0;return P({phase:"loading",Component:null,error:"",retryable:!1}),Xe().then(d=>{if(!r)return;let w=d&&d.DocxEditorBody;if(typeof w!="function"){P({phase:"error",Component:null,retryable:!1,error:"client.docx.js did not export DocxEditorBody"});return}P({phase:"ready",Component:w,error:"",retryable:!1})},d=>{r&&P({phase:"error",Component:null,error:pe(d),retryable:!0})}),()=>{r=!1}},[ne]),s.useEffect(()=>{if(D===null)return;let r=te.current===m;if(Z.current.phase==="ready"&&r){if(u.current){O.current=D;return}if(E.current){O.current=D,k(!0);return}}let d=!0,w=new AbortController,b=()=>{w.abort()};S.aborted?b():S.addEventListener("abort",b,{once:!0}),E.current=!1,u.current=!1,j.current=!1,O.current=null,Q.current=null,X.current=void 0,U(!1),z(!1),k(!1),h(""),ee(!1),N({phase:"loading",bytes:null,error:"",problem:""}),i.clearSelection(L);let g=se(m);return g===null?(C.current&&C.current.failed(),te.current=m,N({phase:"error",bytes:null,error:"",problem:"address"})):e.remote.workspaceFiles.readBytes(g.sessionId,g.path,{},w.signal).then(v=>{!d||w.signal.aborted||(v.ok?(X.current=v.value.version,te.current=m,O.current=null,C.current&&C.current.loaded(v.value.version),N({phase:"ready",bytes:v.value.data,error:"",problem:""})):(C.current&&C.current.failed(),te.current=m,N({phase:"error",bytes:null,error:pe(v.error&&v.error.message),problem:"read"})))},v=>{!d||w.signal.aborted||(C.current&&C.current.failed(),te.current=m,N({phase:"error",bytes:null,error:pe(v),problem:"read"}))}),()=>{d=!1,w.abort(),S.removeEventListener("abort",b)}},[re,W,m,S,L]),s.useEffect(()=>()=>{i.clearSelection(L)},[I.phase,M.phase,f.tab.visible,L,i]),s.useEffect(()=>{if(!B||typeof window>"u")return;let r=d=>{d.preventDefault(),d.returnValue=""};return window.addEventListener("beforeunload",r),()=>window.removeEventListener("beforeunload",r)},[B]);let ze=s.useCallback(r=>{Q.current=r},[]),Ae=s.useCallback(r=>{r&&r.source||(E.current||(E.current=!0,U(!0)),h(""))},[]),ae=()=>{u.current||j.current||(E.current=!1,Q.current=null,X.current=void 0,O.current=null,U(!1),k(!1),h(""),N({phase:"loading",bytes:null,error:"",problem:""}),i.clearSelection(L),C.current&&C.current.reload())},Ie=()=>{if(u.current||j.current)return;let r=se(m);if(r===null){h(l("docx.badAddress"));return}j.current=!0,ee(!0),e.remote.workspaceFiles.stat(r.sessionId,r.path,S).then(d=>{if(!S.aborted){if(j.current=!1,ee(!1),!d.ok){console.error("[dsh-simple-office] could not read the external file version",d.error),h(l("docx.versionUnavailable"));return}X.current=d.value.version,O.current=null,C.current&&C.current.loaded(d.value.version),k(!1),h("")}},d=>{S.aborted||(j.current=!1,ee(!1),console.error("[dsh-simple-office] could not read the external file version",d),h(l("docx.versionUnavailable")))})};async function me(){if(!E.current||u.current||j.current||H)return;let r=Q.current,d=se(m),w=X.current;if(!r||typeof r.save!="function"){h(l("docx.editorNotReady"));return}if(d===null){h(l("docx.badAddress"));return}if(typeof w!="string"||w===""){h(l("docx.versionUnavailable"));return}let b=null;try{b=typeof r.getDocumentHandle=="function"?r.getDocumentHandle():null}catch{b=null}u.current=!0,z(!0),h("");let g="";try{let v=await r.save();if(!(v instanceof ArrayBuffer)||v.byteLength===0)throw new Error("the editor returned no DOCX bytes");let q=new URLSearchParams({sessionId:d.sessionId,path:d.path,expectedVersion:w}),G=await fetch(`${Qe}?${q.toString()}`,{method:"POST",headers:{"content-type":"application/octet-stream"},body:v,signal:S}),A=null;try{A=await G.json()}catch{A=null}if(!G.ok||!A||A.ok!==!0){if(g=A&&typeof A.code=="string"?A.code:"",g!=="stale")if(g==="sandbox"||g==="permission")h(l("docx.saveDenied"));else if(g==="not-found")h(l("docx.fileMissing"));else{let Me=A&&typeof A.message=="string"&&A.message!==""?A.message:`HTTP ${G.status}`;h(`${l("docx.saveFailed")} (${Me})`)}console.error("[dsh-simple-office] save failed",{status:G.status,code:g,message:A&&A.message});return}let le=A.version;if(typeof le!="string"||le==="")throw new Error("the save response did not include a new file version");X.current=le,O.current=null,C.current&&C.current.loaded(le);let oe=null;try{oe=Q.current&&typeof Q.current.getDocumentHandle=="function"?Q.current.getDocumentHandle():null}catch{oe=null}b!==null&&oe!==null&&b.loadId===oe.loadId&&b.revision===oe.revision&&(E.current=!1,U(!1)),h("")}catch(v){if(S.aborted)return;g===""&&(console.error("[dsh-simple-office] save request failed",v),h(l("docx.saveFailed")))}finally{u.current=!1,S.aborted||(z(!1),(g==="stale"||O.current!==null)&&(O.current=null,k(!0)))}}let De=r=>{!(r.ctrlKey||r.metaKey)||r.altKey||r.shiftKey||r.key.toLowerCase()==="s"&&(r.preventDefault(),r.stopPropagation(),me())},ye=B&&!a&&!R&&!H,Ee=()=>{me()},_;if(I.phase==="error"){let r=I.problem==="address";_=(0,t.jsx)(xe,{title:l(r?"docx.badAddressTitle":"docx.readFailedTitle"),hint:l(r?"docx.badAddressHint":"docx.readFailedHint"),detail:I.error,actionLabel:r?void 0:l("docx.retry"),onAction:r?void 0:ae})}else if(I.phase==="loading")_=(0,t.jsx)(Se,{label:l("docx.loading")});else if(M.phase==="error")_=(0,t.jsx)(xe,{title:l("docx.editorFailedTitle"),hint:l("docx.editorFailedHint"),detail:M.error,actionLabel:M.retryable?l("docx.retry"):void 0,onAction:M.retryable?()=>{he(r=>r+1)}:void 0});else if(M.phase==="loading")_=(0,t.jsx)(Se,{label:l("docx.loadingEditor")});else{let r=M.Component;_=(0,t.jsx)(ge,{fallback:d=>(0,t.jsx)(xe,{title:l("docx.crashedTitle"),hint:l("docx.crashedHint"),detail:pe(d),actionLabel:l("docx.retry"),onAction:ae}),children:(0,t.jsx)(r,{bytes:I.bytes,colorMode:V,locale:Y,onReady:ze,onChange:Ae,onSelectionChange:Ne,onSave:Ee,canSave:ye})},m)}let Fe=I.phase==="ready"&&M.phase==="ready",Le=!ye;return(0,t.jsxs)("div",{className:"dsh-simple-office-root",onKeyDownCapture:De,onScrollCapture:()=>{i.clearSelection(L)},children:[(0,t.jsx)("style",{"data-dsh-simple-office":"shell",children:be}),Fe?(0,t.jsxs)("div",{className:"dsh-simple-office-bar",children:[(0,t.jsxs)("div",{className:"dsh-simple-office-status",children:[(0,t.jsx)("span",{className:"dsh-simple-office-dot","data-dirty":B?"true":void 0,"data-saving":a?"true":void 0,"aria-hidden":"true"}),(0,t.jsx)("span",{children:l(a?"docx.saving":B?"docx.unsaved":"docx.saved")})]}),(0,t.jsxs)("div",{className:"dsh-simple-office-bar-actions",children:[(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-icon-button",title:l("docx.refresh"),"aria-label":l("docx.refresh"),onClick:ae,disabled:a||R,children:(0,t.jsxs)("svg",{viewBox:"0 0 24 24",width:"16",height:"16",fill:"none",stroke:"currentColor",strokeWidth:"1.8",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,t.jsx)("path",{d:"M20 11a8 8 0 0 0-13.7-5.7L4 8"}),(0,t.jsx)("path",{d:"M4 4v4h4"}),(0,t.jsx)("path",{d:"M4 13a8 8 0 0 0 13.7 5.7L20 16"}),(0,t.jsx)("path",{d:"M20 20v-4h-4"})]})}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-icon-button is-save",title:l(a?"docx.saving":"docx.save"),"aria-label":l(a?"docx.saving":"docx.save"),disabled:Le,"aria-keyshortcuts":"Control+S Meta+S",onClick:()=>{me()},children:a?(0,t.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}):(0,t.jsxs)("svg",{viewBox:"0 0 24 24",width:"16",height:"16",fill:"none",stroke:"currentColor",strokeWidth:"1.8",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,t.jsx)("path",{d:"M5 3h11l3 3v15H5z"}),(0,t.jsx)("path",{d:"M8 3v6h7V3"}),(0,t.jsx)("rect",{x:"8",y:"13",width:"8",height:"8",rx:"1"})]})})]})]}):null,H?(0,t.jsxs)("div",{className:"dsh-simple-office-conflict",role:"alert",children:[(0,t.jsx)("div",{className:"dsh-simple-office-conflict-title",children:l("docx.externalChangeTitle")}),(0,t.jsx)("p",{className:"dsh-simple-office-conflict-hint",children:l("docx.externalChangeHint")}),(0,t.jsxs)("div",{className:"dsh-simple-office-conflict-actions",children:[(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:ae,disabled:a||R,children:l("docx.reloadDiscard")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:Ie,disabled:a||R,children:l(R?"docx.conflictBusy":"docx.keepMine")})]})]}):null,$?(0,t.jsx)("div",{className:"dsh-simple-office-save-error",role:"alert",children:$}):null,_]})}function K(x){let m=x.sessionId,o=x.inputActions;return s.useEffect(()=>{if(!(!m||!o))return i.setActions(m,o),()=>{i.clearActions(m,o)}},[m,o]),null}function ve(x){let m=s.useSyncExternalStore(i.subscribe,i.getSnapshot,i.getSnapshot),o=typeof x.t=="function"?x.t:a=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?ce:fe)[a]??a,y=typeof x.useDocumentPortal=="function"?x.useDocumentPortal():null,[f,S]=s.useState(null),[V,Y]=s.useState(""),[l,T]=s.useState(""),L=s.useRef(null),J=s.useRef(null),D=s.useRef(null),W=s.useRef(!1),re=s.useId(),I=s.useId(),N=m.selection,Z=N===null?void 0:i.actionsFor(N.sessionId);s.useEffect(()=>{if(!f)return;D.current=typeof document>"u"?null:document.activeElement;let a=typeof requestAnimationFrame=="function"?requestAnimationFrame(()=>{J.current?.focus()}):null;return()=>{a!==null&&typeof cancelAnimationFrame=="function"&&cancelAnimationFrame(a)}},[f]),s.useEffect(()=>{if(f||!W.current)return;W.current=!1;let a=D.current;D.current=null,a&&a.isConnected&&typeof a.focus=="function"&&a.focus()},[f]);let M=()=>{!N||!Z||(Y(""),T(""),W.current=!1,S(N))},P=a=>{W.current=a,T(""),S(null)},ne=(a=!1)=>{if(!f)return;let z=i.actionsFor(f.sessionId);if(!z){T(o("ai.composerUnavailable"));return}let u=V.trim();if(u==="")return;let $=f.filePath||f.fileName||"document.docx",h=f.truncated?`
${o("ai.quoteTruncated")}`:"",H=`[${o("ai.sourceFile")}${$}]
${f.text}${h}`,k=f.text.length>160?`${f.text.slice(0,160)}…`:f.text,R={label:o("ai.quoteLabel"),title:$,detail:`${o("ai.selectedText")} · ${f.originalLength} ${o("ai.charUnit")}`,body:k};if(!Te(z,{quote:H,summary:R,instruction:u})){T(o("ai.insertFailed"));return}if(a&&typeof z.submit=="function")try{z.submit()}catch(j){console.error("[dsh-simple-office] submitting the composer failed",j)}i.clearSelection(f.owner),W.current=!1,S(null),Y(""),T("")},he=a=>{if(a.key==="Escape"){a.preventDefault(),a.stopPropagation(),P(!0);return}if(a.key!=="Tab")return;let z=L.current;if(!z)return;let u=Array.from(z.querySelectorAll("button:not([disabled]), textarea:not([disabled])")).filter(R=>R instanceof HTMLElement);if(u.length===0){a.preventDefault();return}let $=u[0],h=u[u.length-1],H=typeof document>"u"?null:document.activeElement,k=H===null?-1:u.indexOf(H);a.shiftKey?k<=0&&(a.preventDefault(),h.focus()):(k===-1||k===u.length-1)&&(a.preventDefault(),$.focus())},B=null;if(N&&Z&&N.rect){let a=typeof window>"u"?1024:window.innerWidth,z=typeof window>"u"?768:window.innerHeight,u=N.rect,$=typeof u.right=="number"?u.right:u.x+(u.width||0),h=typeof u.bottom=="number"?u.bottom:u.y+(u.height||0),H=Math.min(Math.max(8,$+4),Math.max(8,a-76)),k=h+6;k+30>z-8&&(k=Math.max(8,u.y-36)),B=(0,t.jsxs)("button",{type:"button",className:"dsh-simple-office-ai-button",style:{left:`${H}px`,top:`${k}px`},"aria-label":o("ai.buttonAria"),title:o("ai.buttonAria"),"aria-haspopup":"dialog",onPointerDown:R=>{R.pointerType==="mouse"&&R.preventDefault()},onMouseDown:R=>{R.preventDefault()},onClick:M,children:[(0,t.jsxs)("svg",{className:"dsh-simple-office-ai-icon",viewBox:"0 0 24 24",fill:"none",stroke:"currentColor",strokeWidth:"2",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,t.jsx)("path",{d:"M21 11.5a8.38 8.38 0 0 1-.9 3.8 8.5 8.5 0 0 1-7.6 4.7 8.38 8.38 0 0 1-3.8-.9L3 21l1.9-5.7a8.38 8.38 0 0 1-.9-3.8 8.5 8.5 0 0 1 4.7-7.6 8.38 8.38 0 0 1 3.8-.9h.5a8.48 8.48 0 0 1 8 8v.5z"}),(0,t.jsx)("circle",{cx:"8.5",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"}),(0,t.jsx)("circle",{cx:"12",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"}),(0,t.jsx)("circle",{cx:"15.5",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"})]}),o("ai.buttonLabel")]})}let U=null;if(f&&(U=(0,t.jsxs)("div",{ref:L,className:"dsh-simple-office-ai-layer",role:"presentation",onKeyDownCapture:he,children:[(0,t.jsx)("div",{className:"dsh-simple-office-ai-mask","aria-hidden":"true",onMouseDown:a=>{a.target===a.currentTarget&&P(!0)}}),(0,t.jsxs)("div",{className:"dsh-simple-office-ai-dialog",role:"dialog","aria-modal":"true","aria-labelledby":re,tabIndex:-1,children:[(0,t.jsxs)("div",{className:"dsh-simple-office-ai-header",children:[(0,t.jsx)("h2",{id:re,className:"dsh-simple-office-ai-title",children:o("ai.dialogTitle")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-ai-close","aria-label":o("ai.dialogClose"),onClick:()=>P(!0),children:(0,t.jsx)("span",{"aria-hidden":"true",children:"×"})})]}),(0,t.jsxs)("p",{className:"dsh-simple-office-ai-source",children:[(0,t.jsx)("span",{children:o("ai.sourceFile")}),f.filePath||f.fileName]}),(0,t.jsxs)("p",{className:"dsh-simple-office-ai-meta",children:[o("ai.selectedText")," · ",f.originalLength," ",o("ai.charUnit")]}),(0,t.jsx)("pre",{className:"dsh-simple-office-ai-quote",children:f.text}),f.truncated?(0,t.jsx)("p",{className:"dsh-simple-office-ai-hint",children:o("ai.truncatedNotice")}):null,(0,t.jsx)("label",{className:"dsh-simple-office-ai-label",htmlFor:I,children:o("ai.instructionLabel")}),(0,t.jsx)("textarea",{id:I,ref:J,className:"dsh-simple-office-ai-textarea",rows:4,value:V,placeholder:o("ai.instructionPlaceholder"),onChange:a=>{Y(a.target.value),l!==""&&T("")}}),l!==""?(0,t.jsx)("p",{className:"dsh-simple-office-ai-error",role:"alert",children:l}):null,(0,t.jsxs)("div",{className:"dsh-simple-office-ai-footer",children:[(0,t.jsx)("p",{className:"dsh-simple-office-ai-hint",children:o("ai.confirmHint")}),(0,t.jsxs)("div",{className:"dsh-simple-office-ai-actions",children:[(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:()=>P(!0),children:o("ai.cancel")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:ne,disabled:V.trim()==="",children:o("ai.confirm")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:()=>{ne(!0)},disabled:V.trim()===""||typeof i.actionsFor(f.sessionId)?.submit!="function",children:o("ai.sendNow")})]})]})]})]})),B===null&&U===null)return null;let E=U===null?null:(0,t.jsxs)(t.Fragment,{children:[(0,t.jsx)("style",{"data-dsh-simple-office":"overlay",children:be}),U]});return(0,t.jsxs)(t.Fragment,{children:[B,E===null?null:y===null?E:(0,t.jsx)(y,{children:E})]})}e.effect(()=>e.slots.inject("sidebar.right.tab.document",()=>e.slots.register({name:"sidebar.right.tab.document",key:ke,locale:ue},F)),"dsh-simple-office: docx preview body"),e.effect(()=>e.slots.inject("conversation.composer.dock",()=>e.slots.register({name:"conversation.composer.dock",id:"dsh-simple-office.composer-actions",order:900},K)),"dsh-simple-office: composer actions bridge"),e.effect(()=>e.slots.inject("shell.overlay",()=>e.slots.register({name:"shell.overlay",id:"dsh-simple-office.ai",order:100,locale:ue},ve)),"dsh-simple-office: AI selection overlay")}

return module.exports;}});
