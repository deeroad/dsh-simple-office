window.__ModuleLoader__.load({id:"dsh-simple-office",factory:require=>{var module={exports:{}};var exports=module.exports;var Pe=Object.create;var de=Object.defineProperty;var He=Object.getOwnPropertyDescriptor;var je=Object.getOwnPropertyNames;var qe=Object.getPrototypeOf,Be=Object.prototype.hasOwnProperty;var $e=(e,n)=>{for(var f in n)de(e,f,{get:n[f],enumerable:!0})},we=(e,n,f,m)=>{if(n&&typeof n=="object"||typeof n=="function")for(let o of je(n))!Be.call(e,o)&&o!==f&&de(e,o,{get:()=>n[o],enumerable:!(m=He(n,o))||m.enumerable});return e};var Ue=(e,n,f)=>(f=e!=null?Pe(qe(e)):{},we(n||!e||!e.__esModule?de(f,"default",{value:e,enumerable:!0}):f,e)),Oe=e=>we(de({},"__esModule",{value:!0}),e);var Je={};$e(Je,{appendQuoteToComposer:()=>Te,apply:()=>Ye,inject:()=>Ve,parseSessionFileAddress:()=>se});module.exports=Oe(Je);var i=Ue(require("react"),1);var be=`.dsh-simple-office-root {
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
`;var ce={"renderer.title":"DOCX 编辑器","docx.loading":"正在打开文档…","docx.loadingEditor":"正在加载编辑器…","docx.readFailedTitle":"无法读取文档","docx.readFailedHint":"请检查文件是否仍然存在且可读取，然后重试。","docx.editorFailedTitle":"无法加载文档编辑器","docx.editorFailedHint":"文档内容已读取，但编辑器模块加载失败。请重试或刷新页面。","docx.badAddressTitle":"无法打开这个文档","docx.badAddressHint":"当前标签页没有指向本会话中的文件。","docx.badAddress":"无法识别当前会话中的文档地址。","docx.crashedTitle":"文档视图出现异常","docx.crashedHint":"请尝试重新加载文档；如果持续失败，文件可能包含暂不支持的格式。","docx.retry":"重试","docx.save":"保存","docx.refresh":"重新加载文档","docx.saving":"保存中…","docx.saved":"已保存","docx.unsaved":"未保存","docx.saveDenied":"当前会话没有写入这个文件的权限。","docx.fileMissing":"文件已不存在，无法保存。","docx.saveFailed":"保存失败，请重试。","docx.editorNotReady":"编辑器尚未准备好，请稍后再试。","docx.versionUnavailable":"无法获取当前文件版本，请重新打开文档后再试。","docx.externalChangeTitle":"文件已在外部修改","docx.externalChangeHint":"你还有未保存的修改。重新加载会丢弃这些修改；保留我的修改后，下次保存会覆盖磁盘上的版本。","docx.reloadDiscard":"重新加载（丢弃修改）","docx.keepMine":"保留我的修改","docx.conflictBusy":"正在处理…","ai.buttonLabel":"AI编辑","ai.buttonAria":"引用选中的文字并请 AI 编辑","ai.dialogTitle":"AI编辑","ai.dialogClose":"关闭","ai.sourceFile":"来源文件：","ai.selectedText":"选中的内容","ai.charUnit":"字符","ai.truncatedNotice":"选区超过 8000 个字符，已截断到 8000 个字符。","ai.quoteTruncated":"（选区已截断到 8000 个字符）","ai.instructionLabel":"希望 AI 怎么修改？","ai.instructionPlaceholder":"例如：把这段改成一句对账的古诗。","ai.instructionPrefix":"修改意见：","ai.confirm":"加入输入框","ai.sendNow":"立即发送","ai.cancel":"取消","ai.confirmHint":"加入输入框不会发送；立即发送会提交当前输入框的全部内容。","ai.quoteLabel":"引用","ai.composerUnavailable":"当前会话的输入框尚未准备好，请稍后再试。","ai.insertFailed":"没能把引用加入输入框，请重试。"},fe={"renderer.title":"DOCX editor","docx.loading":"Opening document…","docx.loadingEditor":"Loading the editor…","docx.readFailedTitle":"Couldn't read the document","docx.readFailedHint":"Check that the file still exists and is readable, then try again.","docx.editorFailedTitle":"Couldn't load the document editor","docx.editorFailedHint":"The document was read, but the editor module failed to load. Try again or refresh the page.","docx.badAddressTitle":"Can't open this document","docx.badAddressHint":"This tab doesn't point to a file in the current session.","docx.badAddress":"This document address isn't a file in the current session.","docx.crashedTitle":"The document view stopped","docx.crashedHint":"Try reloading the document. If it keeps failing, the file may use content that is not supported yet.","docx.retry":"Retry","docx.save":"Save","docx.refresh":"Reload document","docx.saving":"Saving…","docx.saved":"Saved","docx.unsaved":"Unsaved changes","docx.saveDenied":"This session can't write to this file.","docx.fileMissing":"The file no longer exists, so it could not be saved.","docx.saveFailed":"Couldn't save. Try again.","docx.editorNotReady":"The editor is not ready yet. Try again in a moment.","docx.versionUnavailable":"The current file version is unavailable. Reopen the document and try again.","docx.externalChangeTitle":"The file changed on disk","docx.externalChangeHint":"You still have unsaved edits. Reloading discards them; keeping your edits means the next save overwrites the version on disk.","docx.reloadDiscard":"Reload (discard edits)","docx.keepMine":"Keep my edits","docx.conflictBusy":"Working…","ai.buttonLabel":"AI Edit","ai.buttonAria":"Quote the selected text and ask AI to edit it","ai.dialogTitle":"AI Edit","ai.dialogClose":"Close","ai.sourceFile":"Source file: ","ai.selectedText":"Selected text","ai.charUnit":"characters","ai.truncatedNotice":"The selection exceeds 8,000 characters and was truncated to 8,000.","ai.quoteTruncated":"(selection truncated to 8,000 characters)","ai.instructionLabel":"How should AI revise it?","ai.instructionPlaceholder":"For example: rewrite this as a classical line about reconciling accounts.","ai.instructionPrefix":"Instruction: ","ai.confirm":"Add to message","ai.sendNow":"Send now","ai.cancel":"Cancel","ai.confirmHint":"Add to message only fills the input; Send now submits everything in the input.","ai.quoteLabel":"Quote","ai.composerUnavailable":"This session's input box isn't ready yet. Try again in a moment.","ai.insertFailed":"Couldn't add the quote to the input box. Try again."};var t=require("react/jsx-runtime"),ue="simpleOffice",ke="dsh-simple-office/docx",We="./client.docx.js",Re="dsh-resource://file/",Qe="api/simple-office/save",Ce=8e3,Ve=["slots","locale","documentPreviews","remote","remote.workspaceFiles","theme"],ie;function Xe(){if(ie!==void 0)return ie;let e=Promise.resolve().then(()=>require.async(We)).catch(n=>{throw ie===e&&(ie=void 0),n});return ie=e,e}function se(e){try{if(typeof e!="string"||!e.startsWith(Re))return null;let n=e.search(/[?#]/),f=e.slice(Re.length,n===-1?void 0:n).split("/");if(f[0]!=="session")return null;let[m,...o]=f.slice(1);return!m||o.length===0?null:{sessionId:decodeURIComponent(m),path:o.map(decodeURIComponent).join("/")}}catch{return null}}function _e(){let e={selection:null,actionsRevision:0},n=new Set,f=new Map,m=()=>{for(let o of[...n])o()};return{subscribe(o){return n.add(o),()=>{n.delete(o)}},getSnapshot(){return e},setSelection(o){e.selection!==o&&(e={...e,selection:o},m())},clearSelection(o){e.selection!==null&&(o!==void 0&&e.selection.owner!==o||(e={...e,selection:null},m()))},setActions(o,B){let K=f.get(o);if(B===void 0){if(K===void 0)return;f.delete(o)}else{if(K===B)return;f.set(o,B)}e={...e,actionsRevision:e.actionsRevision+1},m()},clearActions(o,B){f.get(o)===B&&(f.delete(o),e={...e,actionsRevision:e.actionsRevision+1},m())},actionsFor(o){return f.get(o)}}}function Te(e,n){if(!e)return!1;let f=String(n&&n.source||"").trim(),m=String(n&&n.text||"").trim(),o=String(n&&n.instruction||"").trim(),B=String(n&&n.instructionPrefix||"").trim();if(m===""||o==="")return!1;let K=f===""?"":`[${f}]
`,he=n&&n.truncatedNotice?`
${n.truncatedNotice}`:"",g=`${B}${o}${he}`;try{let h=()=>{try{return typeof e.captureInsertion=="function"?e.captureInsertion():null}catch{return null}},l=u=>{if(!u)return null;let r=typeof u.end=="number"?u.end:u.start;return typeof r!="number"?u:{...u,start:r,end:r}},M=u=>{if(typeof e.insertText!="function")return!1;for(let r=0;r<2;r+=1){let x=l(h());if(!x)return!1;if(e.insertText(u,x)!==!1)return!0}return!1};if((()=>{let u=h();return!!(u&&(typeof u.start=="number"&&u.start>0||typeof u.start=="number"&&typeof u.end=="number"&&u.end>u.start))})()&&M(`
`),K!==""&&!M(K))return!1;let v=!1;if(typeof e.insertQuote=="function")try{v=e.insertQuote(m,n&&n.summary)!==!1}catch(u){console.error("[dsh-simple-office] insertQuote failed",u),v=!1}if(v){if(typeof e.insertText=="function"){let u=!1;for(let r=0;r<3&&!u;r+=1){let x=l(h());if(!x)break;u=e.insertText(`
${g}`,x)!==!1}u||console.error("[dsh-simple-office] quote was added but the instruction was not; it can be typed after the quote")}return!0}let O=m.split(`
`).map(u=>u?`> ${u}`:">").join(`
`);return M(`${O}
${g}`)}catch(h){return console.error("[dsh-simple-office] adding the quote failed",h),!1}}function Ge(e,n){if(e.length<=n)return e;let f=n,m=e.charCodeAt(f-1);return m>=55296&&m<=56319&&(f-=1),e.slice(0,f)}function pe(e){return e instanceof Error?e.message:typeof e=="string"?e:e&&typeof e.message=="string"?e.message:""}var ve=class extends i.Component{constructor(n){super(n),this.state={error:null}}static getDerivedStateFromError(n){return{error:n}}componentDidCatch(n){console.error("[dsh-simple-office] DOCX view crashed",n)}render(){return this.state.error!==null?this.props.fallback(this.state.error):this.props.children}};function Se({label:e}){return(0,t.jsxs)("div",{className:"dsh-simple-office-state",role:"status","aria-live":"polite",children:[(0,t.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}),(0,t.jsx)("span",{children:e})]})}function ge({title:e,hint:n,detail:f,actionLabel:m,onAction:o}){return(0,t.jsxs)("div",{className:"dsh-simple-office-state",role:"alert",children:[(0,t.jsx)("div",{className:"dsh-simple-office-state-title",children:e}),n?(0,t.jsx)("p",{className:"dsh-simple-office-hint",children:n}):null,f?(0,t.jsx)("code",{className:"dsh-simple-office-detail",children:f}):null,o&&m?(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:o,children:m}):null]})}function Ye(e){e.effect(()=>e.locale.register(ue,{zh:ce,en:fe}),"dsh-simple-office: dictionaries");let n=e.locale.bind(ue);e.effect(()=>e.documentPreviews.register({id:ke,extensions:["docx"],binaryExtensions:["docx"],priority:"extension",title:()=>n("renderer.title"),loading:"renderer",wrap:!1}),"dsh-simple-office: docx preview definition");let f={subscribe:g=>e.on("theme/change",()=>{g()}),get:()=>e.theme.getTheme().active.colorScheme==="dark"?"dark":"light"},m={subscribe:g=>e.on("locale/change",()=>{g()}),get:()=>e.locale.getLocale().active},o=_e();function B(g){let{resourceAddress:h,content:l,t:M}=g,p=g.useTabInfo(),v=p.tab.signal,O=i.useSyncExternalStore(f.subscribe,f.get,f.get),u=i.useSyncExternalStore(m.subscribe,m.get,m.get),r=i.useMemo(()=>typeof M=="function"?M:s=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?ce:fe)[s]??s,[M]),x=i.useMemo(()=>se(h),[h]),P=i.useId(),Z=i.useRef({});Z.current={owner:P,sessionId:g.sessionId??(x===null?null:x.sessionId),visible:p.tab.visible,filePath:x===null?"document.docx":x.path,fileName:x===null?"document.docx":x.path.split("/").pop()||x.path};let E=l&&l.kind==="renderer"?l:null,W=E===null?-1:E.revision,re=l?l.kind:"none",[D,S]=i.useState({phase:"loading",bytes:null,error:"",problem:""}),ee=i.useRef(D);ee.current=D;let[H,$]=i.useState({phase:"loading",Component:null,error:"",retryable:!1}),[ne,me]=i.useState(0),[Q,_]=i.useState(!1),F=i.useRef(!1),[T,V]=i.useState(!1),a=i.useRef(!1),[A,d]=i.useState(""),[j,L]=i.useState(!1),[z,I]=i.useState(!1),w=i.useRef(!1);w.current=z;let C=i.useRef(E);C.current=E;let U=i.useRef(null),X=i.useRef(null),G=i.useRef(void 0),te=i.useRef(null),Ne=i.useCallback(s=>{let c=Z.current;if(!s||!c.visible||!c.sessionId){o.clearSelection(c.owner);return}let R="",b=null;try{let q=typeof s.getSelectionRange=="function"?s.getSelectionRange():null,J=q!==null&&q.anchor.blockId===q.head.blockId&&q.anchor.offset===q.head.offset;if(!q||J){o.clearSelection(c.owner);return}R=typeof s.query=="function"?s.query({type:"selectedText"}):"",b=typeof s.getCaretRect=="function"?s.getCaretRect():null}catch(q){console.error("[dsh-simple-office] reading the selection failed",q),o.clearSelection(c.owner);return}let y=typeof R=="string"?R.trim():"";if(y===""||!b){o.clearSelection(c.owner);return}let k=y.length>Ce;o.setSelection({owner:c.owner,sessionId:c.sessionId,filePath:c.filePath,fileName:c.fileName,text:k?Ge(y,Ce):y,originalLength:y.length,truncated:k,rect:{x:b.x,y:b.y,width:b.width,height:b.height,top:b.top,right:b.right,bottom:b.bottom,left:b.left}})},[]);i.useEffect(()=>{let s=!0;return $({phase:"loading",Component:null,error:"",retryable:!1}),Xe().then(c=>{if(!s)return;let R=c&&c.DocxEditorBody;if(typeof R!="function"){$({phase:"error",Component:null,retryable:!1,error:"client.docx.js did not export DocxEditorBody"});return}$({phase:"ready",Component:R,error:"",retryable:!1})},c=>{s&&$({phase:"error",Component:null,error:pe(c),retryable:!0})}),()=>{s=!1}},[ne]),i.useEffect(()=>{if(E===null)return;let s=te.current===h;if(ee.current.phase==="ready"&&s){if(a.current){U.current=E;return}if(F.current){U.current=E,L(!0);return}}let c=!0,R=new AbortController,b=()=>{R.abort()};v.aborted?b():v.addEventListener("abort",b,{once:!0}),F.current=!1,a.current=!1,w.current=!1,U.current=null,X.current=null,G.current=void 0,_(!1),V(!1),L(!1),d(""),I(!1),S({phase:"loading",bytes:null,error:"",problem:""}),o.clearSelection(P);let y=se(h);return y===null?(C.current&&C.current.failed(),te.current=h,S({phase:"error",bytes:null,error:"",problem:"address"})):e.remote.workspaceFiles.readBytes(y.sessionId,y.path,{},R.signal).then(k=>{!c||R.signal.aborted||(k.ok?(G.current=k.value.version,te.current=h,U.current=null,C.current&&C.current.loaded(k.value.version),S({phase:"ready",bytes:k.value.data,error:"",problem:""})):(C.current&&C.current.failed(),te.current=h,S({phase:"error",bytes:null,error:pe(k.error&&k.error.message),problem:"read"})))},k=>{!c||R.signal.aborted||(C.current&&C.current.failed(),te.current=h,S({phase:"error",bytes:null,error:pe(k),problem:"read"}))}),()=>{c=!1,R.abort(),v.removeEventListener("abort",b)}},[re,W,h,v,P]),i.useEffect(()=>()=>{o.clearSelection(P)},[D.phase,H.phase,p.tab.visible,P,o]),i.useEffect(()=>{if(!Q||typeof window>"u")return;let s=c=>{c.preventDefault(),c.returnValue=""};return window.addEventListener("beforeunload",s),()=>window.removeEventListener("beforeunload",s)},[Q]);let Ae=i.useCallback(s=>{X.current=s},[]),ze=i.useCallback(s=>{s&&s.source||(F.current||(F.current=!0,_(!0)),d(""))},[]),ae=()=>{a.current||w.current||(F.current=!1,X.current=null,G.current=void 0,U.current=null,_(!1),L(!1),d(""),S({phase:"loading",bytes:null,error:"",problem:""}),o.clearSelection(P),C.current&&C.current.reload())},Ie=()=>{if(a.current||w.current)return;let s=se(h);if(s===null){d(r("docx.badAddress"));return}w.current=!0,I(!0),e.remote.workspaceFiles.stat(s.sessionId,s.path,v).then(c=>{if(!v.aborted){if(w.current=!1,I(!1),!c.ok){console.error("[dsh-simple-office] could not read the external file version",c.error),d(r("docx.versionUnavailable"));return}G.current=c.value.version,U.current=null,C.current&&C.current.loaded(c.value.version),L(!1),d("")}},c=>{v.aborted||(w.current=!1,I(!1),console.error("[dsh-simple-office] could not read the external file version",c),d(r("docx.versionUnavailable")))})};async function xe(){if(!F.current||a.current||w.current||j)return;let s=X.current,c=se(h),R=G.current;if(!s||typeof s.save!="function"){d(r("docx.editorNotReady"));return}if(c===null){d(r("docx.badAddress"));return}if(typeof R!="string"||R===""){d(r("docx.versionUnavailable"));return}let b=null;try{b=typeof s.getDocumentHandle=="function"?s.getDocumentHandle():null}catch{b=null}a.current=!0,V(!0),d("");let y="";try{let k=await s.save();if(!(k instanceof ArrayBuffer)||k.byteLength===0)throw new Error("the editor returned no DOCX bytes");let q=new URLSearchParams({sessionId:c.sessionId,path:c.path,expectedVersion:R}),J=await fetch(`${Qe}?${q.toString()}`,{method:"POST",headers:{"content-type":"application/octet-stream"},body:k,signal:v}),N=null;try{N=await J.json()}catch{N=null}if(!J.ok||!N||N.ok!==!0){if(y=N&&typeof N.code=="string"?N.code:"",y!=="stale")if(y==="sandbox"||y==="permission")d(r("docx.saveDenied"));else if(y==="not-found")d(r("docx.fileMissing"));else{let Me=N&&typeof N.message=="string"&&N.message!==""?N.message:`HTTP ${J.status}`;d(`${r("docx.saveFailed")} (${Me})`)}console.error("[dsh-simple-office] save failed",{status:J.status,code:y,message:N&&N.message});return}let le=N.version;if(typeof le!="string"||le==="")throw new Error("the save response did not include a new file version");G.current=le,U.current=null,C.current&&C.current.loaded(le);let oe=null;try{oe=X.current&&typeof X.current.getDocumentHandle=="function"?X.current.getDocumentHandle():null}catch{oe=null}b!==null&&oe!==null&&b.loadId===oe.loadId&&b.revision===oe.revision&&(F.current=!1,_(!1)),d("")}catch(k){if(v.aborted)return;y===""&&(console.error("[dsh-simple-office] save request failed",k),d(r("docx.saveFailed")))}finally{a.current=!1,v.aborted||(V(!1),(y==="stale"||U.current!==null)&&(U.current=null,L(!0)))}}let De=s=>{!(s.ctrlKey||s.metaKey)||s.altKey||s.shiftKey||s.key.toLowerCase()==="s"&&(s.preventDefault(),s.stopPropagation(),xe())},ye=Q&&!T&&!z&&!j,Ee=()=>{xe()},Y;if(D.phase==="error"){let s=D.problem==="address";Y=(0,t.jsx)(ge,{title:r(s?"docx.badAddressTitle":"docx.readFailedTitle"),hint:r(s?"docx.badAddressHint":"docx.readFailedHint"),detail:D.error,actionLabel:s?void 0:r("docx.retry"),onAction:s?void 0:ae})}else if(D.phase==="loading")Y=(0,t.jsx)(Se,{label:r("docx.loading")});else if(H.phase==="error")Y=(0,t.jsx)(ge,{title:r("docx.editorFailedTitle"),hint:r("docx.editorFailedHint"),detail:H.error,actionLabel:H.retryable?r("docx.retry"):void 0,onAction:H.retryable?()=>{me(s=>s+1)}:void 0});else if(H.phase==="loading")Y=(0,t.jsx)(Se,{label:r("docx.loadingEditor")});else{let s=H.Component;Y=(0,t.jsx)(ve,{fallback:c=>(0,t.jsx)(ge,{title:r("docx.crashedTitle"),hint:r("docx.crashedHint"),detail:pe(c),actionLabel:r("docx.retry"),onAction:ae}),children:(0,t.jsx)(s,{bytes:D.bytes,colorMode:O,locale:u,onReady:Ae,onChange:ze,onSelectionChange:Ne,onSave:Ee,canSave:ye})},h)}let Fe=D.phase==="ready"&&H.phase==="ready",Le=!ye;return(0,t.jsxs)("div",{className:"dsh-simple-office-root",onKeyDownCapture:De,onScrollCapture:()=>{o.clearSelection(P)},children:[(0,t.jsx)("style",{"data-dsh-simple-office":"shell",children:be}),Fe?(0,t.jsxs)("div",{className:"dsh-simple-office-bar",children:[(0,t.jsxs)("div",{className:"dsh-simple-office-status",children:[(0,t.jsx)("span",{className:"dsh-simple-office-dot","data-dirty":Q?"true":void 0,"data-saving":T?"true":void 0,"aria-hidden":"true"}),(0,t.jsx)("span",{children:r(T?"docx.saving":Q?"docx.unsaved":"docx.saved")})]}),(0,t.jsxs)("div",{className:"dsh-simple-office-bar-actions",children:[(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-icon-button",title:r("docx.refresh"),"aria-label":r("docx.refresh"),onClick:ae,disabled:T||z,children:(0,t.jsxs)("svg",{viewBox:"0 0 24 24",width:"16",height:"16",fill:"none",stroke:"currentColor",strokeWidth:"1.8",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,t.jsx)("path",{d:"M20 11a8 8 0 0 0-13.7-5.7L4 8"}),(0,t.jsx)("path",{d:"M4 4v4h4"}),(0,t.jsx)("path",{d:"M4 13a8 8 0 0 0 13.7 5.7L20 16"}),(0,t.jsx)("path",{d:"M20 20v-4h-4"})]})}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-icon-button is-save",title:r(T?"docx.saving":"docx.save"),"aria-label":r(T?"docx.saving":"docx.save"),disabled:Le,"aria-keyshortcuts":"Control+S Meta+S",onClick:()=>{xe()},children:T?(0,t.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}):(0,t.jsxs)("svg",{viewBox:"0 0 24 24",width:"16",height:"16",fill:"none",stroke:"currentColor",strokeWidth:"1.8",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,t.jsx)("path",{d:"M5 3h11l3 3v15H5z"}),(0,t.jsx)("path",{d:"M8 3v6h7V3"}),(0,t.jsx)("rect",{x:"8",y:"13",width:"8",height:"8",rx:"1"})]})})]})]}):null,j?(0,t.jsxs)("div",{className:"dsh-simple-office-conflict",role:"alert",children:[(0,t.jsx)("div",{className:"dsh-simple-office-conflict-title",children:r("docx.externalChangeTitle")}),(0,t.jsx)("p",{className:"dsh-simple-office-conflict-hint",children:r("docx.externalChangeHint")}),(0,t.jsxs)("div",{className:"dsh-simple-office-conflict-actions",children:[(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:ae,disabled:T||z,children:r("docx.reloadDiscard")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:Ie,disabled:T||z,children:r(z?"docx.conflictBusy":"docx.keepMine")})]})]}):null,A?(0,t.jsx)("div",{className:"dsh-simple-office-save-error",role:"alert",children:A}):null,Y]})}function K(g){let h=g.sessionId,l=g.inputActions;return i.useEffect(()=>{if(!(!h||!l))return o.setActions(h,l),()=>{o.clearActions(h,l)}},[h,l]),null}function he(g){let h=i.useSyncExternalStore(o.subscribe,o.getSnapshot,o.getSnapshot),l=typeof g.t=="function"?g.t:a=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?ce:fe)[a]??a,M=typeof g.useDocumentPortal=="function"?g.useDocumentPortal():null,[p,v]=i.useState(null),[O,u]=i.useState(""),[r,x]=i.useState(""),P=i.useRef(null),Z=i.useRef(null),E=i.useRef(null),W=i.useRef(!1),re=i.useId(),D=i.useId(),S=h.selection,ee=S===null?void 0:o.actionsFor(S.sessionId);i.useEffect(()=>{if(!p)return;E.current=typeof document>"u"?null:document.activeElement;let a=typeof requestAnimationFrame=="function"?requestAnimationFrame(()=>{Z.current?.focus()}):null;return()=>{a!==null&&typeof cancelAnimationFrame=="function"&&cancelAnimationFrame(a)}},[p]),i.useEffect(()=>{if(p||!W.current)return;W.current=!1;let a=E.current;E.current=null,a&&a.isConnected&&typeof a.focus=="function"&&a.focus()},[p]);let H=()=>{!S||!ee||(u(""),x(""),W.current=!1,v(S))},$=a=>{W.current=a,x(""),v(null)},ne=a=>{if(!p)return;let A=o.actionsFor(p.sessionId);if(!A){x(l("ai.composerUnavailable"));return}let d=O.trim();if(d==="")return;let j=p.filePath||p.fileName||"document.docx",L=p.text.length>160?`${p.text.slice(0,160)}…`:p.text,z={label:l("ai.quoteLabel"),title:j,detail:`${l("ai.selectedText")} · ${p.originalLength} ${l("ai.charUnit")}`,body:L};if(!Te(A,{source:`${l("ai.sourceFile")}${j}`,text:p.text,summary:z,instruction:d,instructionPrefix:l("ai.instructionPrefix"),truncatedNotice:p.truncated?l("ai.quoteTruncated"):""})){x(l("ai.insertFailed"));return}if(a===!0&&typeof A.submit=="function")try{A.submit()}catch(w){console.error("[dsh-simple-office] submitting the composer failed",w)}o.clearSelection(p.owner),W.current=!1,v(null),u(""),x("")},me=()=>{ne(!1)},Q=()=>{ne(!0)},_=a=>{if(a.key==="Escape"){a.preventDefault(),a.stopPropagation(),$(!0);return}if(a.key!=="Tab")return;let A=P.current;if(!A)return;let d=Array.from(A.querySelectorAll("button:not([disabled]), textarea:not([disabled])")).filter(w=>w instanceof HTMLElement);if(d.length===0){a.preventDefault();return}let j=d[0],L=d[d.length-1],z=typeof document>"u"?null:document.activeElement,I=z===null?-1:d.indexOf(z);a.shiftKey?I<=0&&(a.preventDefault(),L.focus()):(I===-1||I===d.length-1)&&(a.preventDefault(),j.focus())},F=null;if(S&&ee&&S.rect){let a=typeof window>"u"?1024:window.innerWidth,A=typeof window>"u"?768:window.innerHeight,d=S.rect,j=typeof d.right=="number"?d.right:d.x+(d.width||0),L=typeof d.bottom=="number"?d.bottom:d.y+(d.height||0),z=Math.min(Math.max(8,j+4),Math.max(8,a-76)),I=L+6;I+30>A-8&&(I=Math.max(8,d.y-36)),F=(0,t.jsxs)("button",{type:"button",className:"dsh-simple-office-ai-button",style:{left:`${z}px`,top:`${I}px`},"aria-label":l("ai.buttonAria"),title:l("ai.buttonAria"),"aria-haspopup":"dialog",onPointerDown:w=>{w.pointerType==="mouse"&&w.preventDefault()},onMouseDown:w=>{w.preventDefault()},onClick:H,children:[(0,t.jsxs)("svg",{className:"dsh-simple-office-ai-icon",viewBox:"0 0 24 24",fill:"none",stroke:"currentColor",strokeWidth:"2",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,t.jsx)("path",{d:"M21 11.5a8.38 8.38 0 0 1-.9 3.8 8.5 8.5 0 0 1-7.6 4.7 8.38 8.38 0 0 1-3.8-.9L3 21l1.9-5.7a8.38 8.38 0 0 1-.9-3.8 8.5 8.5 0 0 1 4.7-7.6 8.38 8.38 0 0 1 3.8-.9h.5a8.48 8.48 0 0 1 8 8v.5z"}),(0,t.jsx)("circle",{cx:"8.5",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"}),(0,t.jsx)("circle",{cx:"12",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"}),(0,t.jsx)("circle",{cx:"15.5",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"})]}),l("ai.buttonLabel")]})}let T=null;if(p&&(T=(0,t.jsxs)("div",{ref:P,className:"dsh-simple-office-ai-layer",role:"presentation",onKeyDownCapture:_,children:[(0,t.jsx)("div",{className:"dsh-simple-office-ai-mask","aria-hidden":"true",onMouseDown:a=>{a.target===a.currentTarget&&$(!0)}}),(0,t.jsxs)("div",{className:"dsh-simple-office-ai-dialog",role:"dialog","aria-modal":"true","aria-labelledby":re,tabIndex:-1,children:[(0,t.jsxs)("div",{className:"dsh-simple-office-ai-header",children:[(0,t.jsx)("h2",{id:re,className:"dsh-simple-office-ai-title",children:l("ai.dialogTitle")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-ai-close","aria-label":l("ai.dialogClose"),onClick:()=>$(!0),children:(0,t.jsx)("span",{"aria-hidden":"true",children:"×"})})]}),(0,t.jsxs)("p",{className:"dsh-simple-office-ai-source",children:[(0,t.jsx)("span",{children:l("ai.sourceFile")}),p.filePath||p.fileName]}),(0,t.jsxs)("p",{className:"dsh-simple-office-ai-meta",children:[l("ai.selectedText")," · ",p.originalLength," ",l("ai.charUnit")]}),(0,t.jsx)("pre",{className:"dsh-simple-office-ai-quote",children:p.text}),p.truncated?(0,t.jsx)("p",{className:"dsh-simple-office-ai-hint",children:l("ai.truncatedNotice")}):null,(0,t.jsx)("label",{className:"dsh-simple-office-ai-label",htmlFor:D,children:l("ai.instructionLabel")}),(0,t.jsx)("textarea",{id:D,ref:Z,className:"dsh-simple-office-ai-textarea",rows:4,value:O,placeholder:l("ai.instructionPlaceholder"),onChange:a=>{u(a.target.value),r!==""&&x("")}}),r!==""?(0,t.jsx)("p",{className:"dsh-simple-office-ai-error",role:"alert",children:r}):null,(0,t.jsxs)("div",{className:"dsh-simple-office-ai-footer",children:[(0,t.jsx)("p",{className:"dsh-simple-office-ai-hint",children:l("ai.confirmHint")}),(0,t.jsxs)("div",{className:"dsh-simple-office-ai-actions",children:[(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:()=>$(!0),children:l("ai.cancel")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:me,disabled:O.trim()==="",children:l("ai.confirm")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:Q,disabled:O.trim()===""||typeof o.actionsFor(p.sessionId)?.submit!="function",children:l("ai.sendNow")})]})]})]})]})),F===null&&T===null)return null;let V=T===null?null:(0,t.jsxs)(t.Fragment,{children:[(0,t.jsx)("style",{"data-dsh-simple-office":"overlay",children:be}),T]});return(0,t.jsxs)(t.Fragment,{children:[F,V===null?null:M===null?V:(0,t.jsx)(M,{children:V})]})}e.effect(()=>e.slots.inject("sidebar.right.tab.document",()=>e.slots.register({name:"sidebar.right.tab.document",key:ke,locale:ue},B)),"dsh-simple-office: docx preview body"),e.effect(()=>e.slots.inject("conversation.composer.dock",()=>e.slots.register({name:"conversation.composer.dock",id:"dsh-simple-office.composer-actions",order:900},K)),"dsh-simple-office: composer actions bridge"),e.effect(()=>e.slots.inject("shell.overlay",()=>e.slots.register({name:"shell.overlay",id:"dsh-simple-office.ai",order:100,locale:ue},he)),"dsh-simple-office: AI selection overlay")}

return module.exports;}});
