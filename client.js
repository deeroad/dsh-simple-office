window.__ModuleLoader__.load({id:"dsh-simple-office",factory:require=>{var module={exports:{}};var exports=module.exports;var Pe=Object.create;var de=Object.defineProperty;var He=Object.getOwnPropertyDescriptor;var je=Object.getOwnPropertyNames;var qe=Object.getPrototypeOf,Be=Object.prototype.hasOwnProperty;var $e=(e,n)=>{for(var c in n)de(e,c,{get:n[c],enumerable:!0})},we=(e,n,c,m)=>{if(n&&typeof n=="object"||typeof n=="function")for(let o of je(n))!Be.call(e,o)&&o!==c&&de(e,o,{get:()=>n[o],enumerable:!(m=He(n,o))||m.enumerable});return e};var Ue=(e,n,c)=>(c=e!=null?Pe(qe(e)):{},we(n||!e||!e.__esModule?de(c,"default",{value:e,enumerable:!0}):c,e)),Oe=e=>we(de({},"__esModule",{value:!0}),e);var Je={};$e(Je,{appendQuoteToComposer:()=>Te,apply:()=>Ye,inject:()=>Ve,parseSessionFileAddress:()=>ie});module.exports=Oe(Je);var i=Ue(require("react"),1);var be=`.dsh-simple-office-root {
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
`;var ce={"renderer.title":"DOCX 编辑器","docx.loading":"正在打开文档…","docx.loadingEditor":"正在加载编辑器…","docx.readFailedTitle":"无法读取文档","docx.readFailedHint":"请检查文件是否仍然存在且可读取，然后重试。","docx.editorFailedTitle":"无法加载文档编辑器","docx.editorFailedHint":"文档内容已读取，但编辑器模块加载失败。请重试或刷新页面。","docx.badAddressTitle":"无法打开这个文档","docx.badAddressHint":"当前标签页没有指向本会话中的文件。","docx.badAddress":"无法识别当前会话中的文档地址。","docx.crashedTitle":"文档视图出现异常","docx.crashedHint":"请尝试重新加载文档；如果持续失败，文件可能包含暂不支持的格式。","docx.retry":"重试","docx.save":"保存","docx.refresh":"重新加载文档","docx.saving":"保存中…","docx.saved":"已保存","docx.unsaved":"未保存","docx.saveDenied":"当前会话没有写入这个文件的权限。","docx.fileMissing":"文件已不存在，无法保存。","docx.saveFailed":"保存失败，请重试。","docx.editorNotReady":"编辑器尚未准备好，请稍后再试。","docx.versionUnavailable":"无法获取当前文件版本，请重新打开文档后再试。","docx.externalChangeTitle":"文件已在外部修改","docx.externalChangeHint":"你还有未保存的修改。重新加载会丢弃这些修改；保留我的修改后，下次保存会覆盖磁盘上的版本。","docx.reloadDiscard":"重新加载（丢弃修改）","docx.keepMine":"保留我的修改","docx.conflictBusy":"正在处理…","ai.buttonLabel":"AI编辑","ai.buttonAria":"引用选中的文字并请 AI 编辑","ai.dialogTitle":"AI编辑","ai.dialogClose":"关闭","ai.sourceFile":"来源文件：","ai.selectedText":"选中的内容","ai.charUnit":"字符","ai.truncatedNotice":"选区超过 8000 个字符，已截断到 8000 个字符。","ai.quoteTruncated":"（选区已截断到 8000 个字符）","ai.instructionLabel":"希望 AI 怎么修改？","ai.instructionPlaceholder":"例如：把这段改成一句对账的古诗。","ai.instructionPrefix":"修改意见：","ai.confirm":"加入输入框","ai.sendNow":"立即发送","ai.cancel":"取消","ai.confirmHint":"加入输入框不会发送；立即发送会提交当前输入框的全部内容。","ai.quoteLabel":"引用","ai.composerUnavailable":"当前会话的输入框尚未准备好，请稍后再试。","ai.insertFailed":"没能把引用加入输入框，请重试。"},fe={"renderer.title":"DOCX editor","docx.loading":"Opening document…","docx.loadingEditor":"Loading the editor…","docx.readFailedTitle":"Couldn't read the document","docx.readFailedHint":"Check that the file still exists and is readable, then try again.","docx.editorFailedTitle":"Couldn't load the document editor","docx.editorFailedHint":"The document was read, but the editor module failed to load. Try again or refresh the page.","docx.badAddressTitle":"Can't open this document","docx.badAddressHint":"This tab doesn't point to a file in the current session.","docx.badAddress":"This document address isn't a file in the current session.","docx.crashedTitle":"The document view stopped","docx.crashedHint":"Try reloading the document. If it keeps failing, the file may use content that is not supported yet.","docx.retry":"Retry","docx.save":"Save","docx.refresh":"Reload document","docx.saving":"Saving…","docx.saved":"Saved","docx.unsaved":"Unsaved changes","docx.saveDenied":"This session can't write to this file.","docx.fileMissing":"The file no longer exists, so it could not be saved.","docx.saveFailed":"Couldn't save. Try again.","docx.editorNotReady":"The editor is not ready yet. Try again in a moment.","docx.versionUnavailable":"The current file version is unavailable. Reopen the document and try again.","docx.externalChangeTitle":"The file changed on disk","docx.externalChangeHint":"You still have unsaved edits. Reloading discards them; keeping your edits means the next save overwrites the version on disk.","docx.reloadDiscard":"Reload (discard edits)","docx.keepMine":"Keep my edits","docx.conflictBusy":"Working…","ai.buttonLabel":"AI Edit","ai.buttonAria":"Quote the selected text and ask AI to edit it","ai.dialogTitle":"AI Edit","ai.dialogClose":"Close","ai.sourceFile":"Source file: ","ai.selectedText":"Selected text","ai.charUnit":"characters","ai.truncatedNotice":"The selection exceeds 8,000 characters and was truncated to 8,000.","ai.quoteTruncated":"(selection truncated to 8,000 characters)","ai.instructionLabel":"How should AI revise it?","ai.instructionPlaceholder":"For example: rewrite this as a classical line about reconciling accounts.","ai.instructionPrefix":"Instruction: ","ai.confirm":"Add to message","ai.sendNow":"Send now","ai.cancel":"Cancel","ai.confirmHint":"Add to message only fills the input; Send now submits everything in the input.","ai.quoteLabel":"Quote","ai.composerUnavailable":"This session's input box isn't ready yet. Try again in a moment.","ai.insertFailed":"Couldn't add the quote to the input box. Try again."};var t=require("react/jsx-runtime"),ue="simpleOffice",ke="dsh-simple-office/docx",We="./client.docx.js",Re="dsh-resource://file/",Qe="api/simple-office/save",Ce=8e3,Ve=["slots","locale","documentPreviews","remote","remote.workspaceFiles","theme"],oe;function Xe(){if(oe!==void 0)return oe;let e=Promise.resolve().then(()=>require.async(We)).catch(n=>{throw oe===e&&(oe=void 0),n});return oe=e,e}function ie(e){try{if(typeof e!="string"||!e.startsWith(Re))return null;let n=e.search(/[?#]/),c=e.slice(Re.length,n===-1?void 0:n).split("/");if(c[0]!=="session")return null;let[m,...o]=c.slice(1);return!m||o.length===0?null:{sessionId:decodeURIComponent(m),path:o.map(decodeURIComponent).join("/")}}catch{return null}}function _e(){let e={selection:null,actionsRevision:0},n=new Set,c=new Map,m=()=>{for(let o of[...n])o()};return{subscribe(o){return n.add(o),()=>{n.delete(o)}},getSnapshot(){return e},setSelection(o){e.selection!==o&&(e={...e,selection:o},m())},clearSelection(o){e.selection!==null&&(o!==void 0&&e.selection.owner!==o||(e={...e,selection:null},m()))},setActions(o,j){let Q=c.get(o);if(j===void 0){if(Q===void 0)return;c.delete(o)}else{if(Q===j)return;c.set(o,j)}e={...e,actionsRevision:e.actionsRevision+1},m()},clearActions(o,j){c.get(o)===j&&(c.delete(o),e={...e,actionsRevision:e.actionsRevision+1},m())},actionsFor(o){return c.get(o)}}}function Te(e,n){if(!e)return!1;let c=String(n&&n.source||"").trim(),m=String(n&&n.text||"").trim(),o=String(n&&n.instruction||"").trim(),j=String(n&&n.instructionPrefix||"").trim();if(m===""||o==="")return!1;let Q=c===""?"":`[${c}]
`,he=n&&n.truncatedNotice?`
${n.truncatedNotice}`:"",v=`${j}${o}${he}`;try{let h=()=>{try{return typeof e.captureInsertion=="function"?e.captureInsertion():null}catch{return null}},l=f=>{if(!f)return null;let r=typeof f.end=="number"?f.end:f.start;return typeof r!="number"?f:{...f,start:r,end:r}},F=f=>{if(typeof e.insertText!="function")return!1;for(let r=0;r<2;r+=1){let b=l(h());if(!b)return!1;if(e.insertText(f,b)!==!1)return!0}return!1};if((()=>{let f=h();return!!(f&&(typeof f.start=="number"&&f.start>0||typeof f.start=="number"&&typeof f.end=="number"&&f.end>f.start))})()&&F(`
`),Q!==""&&!F(Q))return!1;let y=!1;if(typeof e.insertQuote=="function")try{y=e.insertQuote(m,n&&n.summary)!==!1}catch(f){console.error("[dsh-simple-office] insertQuote failed",f),y=!1}if(y){if(typeof e.insertText=="function"){let f=!1;for(let r=0;r<3&&!f;r+=1){let b=l(h());if(!b)break;f=e.insertText(`
${v}`,b)!==!1}f||console.error("[dsh-simple-office] quote was added but the instruction was not; it can be typed after the quote")}return!0}let K=m.split(`
`).map(f=>f?`> ${f}`:">").join(`
`);return F(`${K}
${v}`)}catch(h){return console.error("[dsh-simple-office] adding the quote failed",h),!1}}function Ge(e,n){if(e.length<=n)return e;let c=n,m=e.charCodeAt(c-1);return m>=55296&&m<=56319&&(c-=1),e.slice(0,c)}function pe(e){return e instanceof Error?e.message:typeof e=="string"?e:e&&typeof e.message=="string"?e.message:""}var ve=class extends i.Component{constructor(n){super(n),this.state={error:null}}static getDerivedStateFromError(n){return{error:n}}componentDidCatch(n){console.error("[dsh-simple-office] DOCX view crashed",n)}render(){return this.state.error!==null?this.props.fallback(this.state.error):this.props.children}};function Se({label:e}){return(0,t.jsxs)("div",{className:"dsh-simple-office-state",role:"status","aria-live":"polite",children:[(0,t.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}),(0,t.jsx)("span",{children:e})]})}function ge({title:e,hint:n,detail:c,actionLabel:m,onAction:o}){return(0,t.jsxs)("div",{className:"dsh-simple-office-state",role:"alert",children:[(0,t.jsx)("div",{className:"dsh-simple-office-state-title",children:e}),n?(0,t.jsx)("p",{className:"dsh-simple-office-hint",children:n}):null,c?(0,t.jsx)("code",{className:"dsh-simple-office-detail",children:c}):null,o&&m?(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:o,children:m}):null]})}function Ye(e){e.effect(()=>e.locale.register(ue,{zh:ce,en:fe}),"dsh-simple-office: dictionaries");let n=e.locale.bind(ue);e.effect(()=>e.documentPreviews.register({id:ke,extensions:["docx"],binaryExtensions:["docx"],priority:"extension",title:()=>n("renderer.title"),loading:"renderer",wrap:!1}),"dsh-simple-office: docx preview definition");let c={subscribe:v=>e.on("theme/change",()=>{v()}),get:()=>e.theme.getTheme().active.colorScheme==="dark"?"dark":"light"},m={subscribe:v=>e.on("locale/change",()=>{v()}),get:()=>e.locale.getLocale().active},o=_e();function j(v){let{resourceAddress:h,content:l,t:F}=v,u=v.useTabInfo(),y=u.tab.signal,K=i.useSyncExternalStore(c.subscribe,c.get,c.get),f=i.useSyncExternalStore(m.subscribe,m.get,m.get),r=i.useMemo(()=>typeof F=="function"?F:s=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?ce:fe)[s]??s,[F]),b=i.useMemo(()=>ie(h),[h]),L=i.useId(),J=i.useRef({});J.current={owner:L,sessionId:v.sessionId??(b===null?null:b.sessionId),visible:u.tab.visible,filePath:b===null?"document.docx":b.path,fileName:b===null?"document.docx":b.path.split("/").pop()||b.path};let D=l&&l.kind==="renderer"?l:null,V=D===null?-1:D.revision,se=l?l.kind:"none",[I,T]=i.useState({phase:"loading",bytes:null,error:"",problem:""}),Z=i.useRef(I);Z.current=I;let[M,q]=i.useState({phase:"loading",Component:null,error:"",retryable:!1}),[re,me]=i.useState(0),[B,$]=i.useState(!1),E=i.useRef(!1),[a,N]=i.useState(!1),p=i.useRef(!1),[U,x]=i.useState(""),[P,z]=i.useState(!1),[C,ne]=i.useState(!1),W=i.useRef(!1);W.current=C;let S=i.useRef(D);S.current=D;let O=i.useRef(null),X=i.useRef(null),_=i.useRef(void 0),ee=i.useRef(null),Ne=i.useCallback(s=>{let d=J.current;if(!s||!d.visible||!d.sessionId){o.clearSelection(d.owner);return}let R="",g=null;try{let H=typeof s.getSelectionRange=="function"?s.getSelectionRange():null,Y=H!==null&&H.anchor.blockId===H.head.blockId&&H.anchor.offset===H.head.offset;if(!H||Y){o.clearSelection(d.owner);return}R=typeof s.query=="function"?s.query({type:"selectedText"}):"",g=typeof s.getCaretRect=="function"?s.getCaretRect():null}catch(H){console.error("[dsh-simple-office] reading the selection failed",H),o.clearSelection(d.owner);return}let w=typeof R=="string"?R.trim():"";if(w===""||!g){o.clearSelection(d.owner);return}let k=w.length>Ce;o.setSelection({owner:d.owner,sessionId:d.sessionId,filePath:d.filePath,fileName:d.fileName,text:k?Ge(w,Ce):w,originalLength:w.length,truncated:k,rect:{x:g.x,y:g.y,width:g.width,height:g.height,top:g.top,right:g.right,bottom:g.bottom,left:g.left}})},[]);i.useEffect(()=>{let s=!0;return q({phase:"loading",Component:null,error:"",retryable:!1}),Xe().then(d=>{if(!s)return;let R=d&&d.DocxEditorBody;if(typeof R!="function"){q({phase:"error",Component:null,retryable:!1,error:"client.docx.js did not export DocxEditorBody"});return}q({phase:"ready",Component:R,error:"",retryable:!1})},d=>{s&&q({phase:"error",Component:null,error:pe(d),retryable:!0})}),()=>{s=!1}},[re]),i.useEffect(()=>{if(D===null)return;let s=ee.current===h;if(Z.current.phase==="ready"&&s){if(p.current){O.current=D;return}if(E.current){O.current=D,z(!0);return}}let d=!0,R=new AbortController,g=()=>{R.abort()};y.aborted?g():y.addEventListener("abort",g,{once:!0}),E.current=!1,p.current=!1,W.current=!1,O.current=null,X.current=null,_.current=void 0,$(!1),N(!1),z(!1),x(""),ne(!1),T({phase:"loading",bytes:null,error:"",problem:""}),o.clearSelection(L);let w=ie(h);return w===null?(S.current&&S.current.failed(),ee.current=h,T({phase:"error",bytes:null,error:"",problem:"address"})):e.remote.workspaceFiles.readBytes(w.sessionId,w.path,{},R.signal).then(k=>{!d||R.signal.aborted||(k.ok?(_.current=k.value.version,ee.current=h,O.current=null,S.current&&S.current.loaded(k.value.version),T({phase:"ready",bytes:k.value.data,error:"",problem:""})):(S.current&&S.current.failed(),ee.current=h,T({phase:"error",bytes:null,error:pe(k.error&&k.error.message),problem:"read"})))},k=>{!d||R.signal.aborted||(S.current&&S.current.failed(),ee.current=h,T({phase:"error",bytes:null,error:pe(k),problem:"read"}))}),()=>{d=!1,R.abort(),y.removeEventListener("abort",g)}},[se,V,h,y,L]),i.useEffect(()=>()=>{o.clearSelection(L)},[I.phase,M.phase,u.tab.visible,L,o]),i.useEffect(()=>{if(!B||typeof window>"u")return;let s=d=>{d.preventDefault(),d.returnValue=""};return window.addEventListener("beforeunload",s),()=>window.removeEventListener("beforeunload",s)},[B]);let ze=i.useCallback(s=>{X.current=s},[]),Ae=i.useCallback(s=>{s&&s.source||(E.current||(E.current=!0,$(!0)),x(""))},[]),ae=()=>{p.current||W.current||(E.current=!1,X.current=null,_.current=void 0,O.current=null,$(!1),z(!1),x(""),T({phase:"loading",bytes:null,error:"",problem:""}),o.clearSelection(L),S.current&&S.current.reload())},Ie=()=>{if(p.current||W.current)return;let s=ie(h);if(s===null){x(r("docx.badAddress"));return}W.current=!0,ne(!0),e.remote.workspaceFiles.stat(s.sessionId,s.path,y).then(d=>{if(!y.aborted){if(W.current=!1,ne(!1),!d.ok){console.error("[dsh-simple-office] could not read the external file version",d.error),x(r("docx.versionUnavailable"));return}_.current=d.value.version,O.current=null,S.current&&S.current.loaded(d.value.version),z(!1),x("")}},d=>{y.aborted||(W.current=!1,ne(!1),console.error("[dsh-simple-office] could not read the external file version",d),x(r("docx.versionUnavailable")))})};async function xe(){if(!E.current||p.current||W.current||P)return;let s=X.current,d=ie(h),R=_.current;if(!s||typeof s.save!="function"){x(r("docx.editorNotReady"));return}if(d===null){x(r("docx.badAddress"));return}if(typeof R!="string"||R===""){x(r("docx.versionUnavailable"));return}let g=null;try{g=typeof s.getDocumentHandle=="function"?s.getDocumentHandle():null}catch{g=null}p.current=!0,N(!0),x("");let w="";try{let k=await s.save();if(!(k instanceof ArrayBuffer)||k.byteLength===0)throw new Error("the editor returned no DOCX bytes");let H=new URLSearchParams({sessionId:d.sessionId,path:d.path,expectedVersion:R}),Y=await fetch(`${Qe}?${H.toString()}`,{method:"POST",headers:{"content-type":"application/octet-stream"},body:k,signal:y}),A=null;try{A=await Y.json()}catch{A=null}if(!Y.ok||!A||A.ok!==!0){if(w=A&&typeof A.code=="string"?A.code:"",w!=="stale")if(w==="sandbox"||w==="permission")x(r("docx.saveDenied"));else if(w==="not-found")x(r("docx.fileMissing"));else{let Me=A&&typeof A.message=="string"&&A.message!==""?A.message:`HTTP ${Y.status}`;x(`${r("docx.saveFailed")} (${Me})`)}console.error("[dsh-simple-office] save failed",{status:Y.status,code:w,message:A&&A.message});return}let le=A.version;if(typeof le!="string"||le==="")throw new Error("the save response did not include a new file version");_.current=le,O.current=null,S.current&&S.current.loaded(le);let te=null;try{te=X.current&&typeof X.current.getDocumentHandle=="function"?X.current.getDocumentHandle():null}catch{te=null}g!==null&&te!==null&&g.loadId===te.loadId&&g.revision===te.revision&&(E.current=!1,$(!1)),x("")}catch(k){if(y.aborted)return;w===""&&(console.error("[dsh-simple-office] save request failed",k),x(r("docx.saveFailed")))}finally{p.current=!1,y.aborted||(N(!1),(w==="stale"||O.current!==null)&&(O.current=null,z(!0)))}}let De=s=>{!(s.ctrlKey||s.metaKey)||s.altKey||s.shiftKey||s.key.toLowerCase()==="s"&&(s.preventDefault(),s.stopPropagation(),xe())},ye=B&&!a&&!C&&!P,Ee=()=>{xe()},G;if(I.phase==="error"){let s=I.problem==="address";G=(0,t.jsx)(ge,{title:r(s?"docx.badAddressTitle":"docx.readFailedTitle"),hint:r(s?"docx.badAddressHint":"docx.readFailedHint"),detail:I.error,actionLabel:s?void 0:r("docx.retry"),onAction:s?void 0:ae})}else if(I.phase==="loading")G=(0,t.jsx)(Se,{label:r("docx.loading")});else if(M.phase==="error")G=(0,t.jsx)(ge,{title:r("docx.editorFailedTitle"),hint:r("docx.editorFailedHint"),detail:M.error,actionLabel:M.retryable?r("docx.retry"):void 0,onAction:M.retryable?()=>{me(s=>s+1)}:void 0});else if(M.phase==="loading")G=(0,t.jsx)(Se,{label:r("docx.loadingEditor")});else{let s=M.Component;G=(0,t.jsx)(ve,{fallback:d=>(0,t.jsx)(ge,{title:r("docx.crashedTitle"),hint:r("docx.crashedHint"),detail:pe(d),actionLabel:r("docx.retry"),onAction:ae}),children:(0,t.jsx)(s,{bytes:I.bytes,colorMode:K,locale:f,onReady:ze,onChange:Ae,onSelectionChange:Ne,onSave:Ee,canSave:ye})},h)}let Fe=I.phase==="ready"&&M.phase==="ready",Le=!ye;return(0,t.jsxs)("div",{className:"dsh-simple-office-root",onKeyDownCapture:De,onScrollCapture:()=>{o.clearSelection(L)},children:[(0,t.jsx)("style",{"data-dsh-simple-office":"shell",children:be}),Fe?(0,t.jsxs)("div",{className:"dsh-simple-office-bar",children:[(0,t.jsxs)("div",{className:"dsh-simple-office-status",children:[(0,t.jsx)("span",{className:"dsh-simple-office-dot","data-dirty":B?"true":void 0,"data-saving":a?"true":void 0,"aria-hidden":"true"}),(0,t.jsx)("span",{children:r(a?"docx.saving":B?"docx.unsaved":"docx.saved")})]}),(0,t.jsxs)("div",{className:"dsh-simple-office-bar-actions",children:[(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-icon-button",title:r("docx.refresh"),"aria-label":r("docx.refresh"),onClick:ae,disabled:a||C,children:(0,t.jsxs)("svg",{viewBox:"0 0 24 24",width:"16",height:"16",fill:"none",stroke:"currentColor",strokeWidth:"1.8",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,t.jsx)("path",{d:"M20 11a8 8 0 0 0-13.7-5.7L4 8"}),(0,t.jsx)("path",{d:"M4 4v4h4"}),(0,t.jsx)("path",{d:"M4 13a8 8 0 0 0 13.7 5.7L20 16"}),(0,t.jsx)("path",{d:"M20 20v-4h-4"})]})}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-icon-button is-save",title:r(a?"docx.saving":"docx.save"),"aria-label":r(a?"docx.saving":"docx.save"),disabled:Le,"aria-keyshortcuts":"Control+S Meta+S",onClick:()=>{xe()},children:a?(0,t.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}):(0,t.jsxs)("svg",{viewBox:"0 0 24 24",width:"16",height:"16",fill:"none",stroke:"currentColor",strokeWidth:"1.8",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,t.jsx)("path",{d:"M5 3h11l3 3v15H5z"}),(0,t.jsx)("path",{d:"M8 3v6h7V3"}),(0,t.jsx)("rect",{x:"8",y:"13",width:"8",height:"8",rx:"1"})]})})]})]}):null,P?(0,t.jsxs)("div",{className:"dsh-simple-office-conflict",role:"alert",children:[(0,t.jsx)("div",{className:"dsh-simple-office-conflict-title",children:r("docx.externalChangeTitle")}),(0,t.jsx)("p",{className:"dsh-simple-office-conflict-hint",children:r("docx.externalChangeHint")}),(0,t.jsxs)("div",{className:"dsh-simple-office-conflict-actions",children:[(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:ae,disabled:a||C,children:r("docx.reloadDiscard")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:Ie,disabled:a||C,children:r(C?"docx.conflictBusy":"docx.keepMine")})]})]}):null,U?(0,t.jsx)("div",{className:"dsh-simple-office-save-error",role:"alert",children:U}):null,G]})}function Q(v){let h=v.sessionId,l=v.inputActions;return i.useEffect(()=>{if(!(!h||!l))return o.setActions(h,l),()=>{o.clearActions(h,l)}},[h,l]),null}function he(v){let h=i.useSyncExternalStore(o.subscribe,o.getSnapshot,o.getSnapshot),l=typeof v.t=="function"?v.t:a=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?ce:fe)[a]??a,F=typeof v.useDocumentPortal=="function"?v.useDocumentPortal():null,[u,y]=i.useState(null),[K,f]=i.useState(""),[r,b]=i.useState(""),L=i.useRef(null),J=i.useRef(null),D=i.useRef(null),V=i.useRef(!1),se=i.useId(),I=i.useId(),T=h.selection,Z=T===null?void 0:o.actionsFor(T.sessionId);i.useEffect(()=>{if(!u)return;D.current=typeof document>"u"?null:document.activeElement;let a=typeof requestAnimationFrame=="function"?requestAnimationFrame(()=>{J.current?.focus()}):null;return()=>{a!==null&&typeof cancelAnimationFrame=="function"&&cancelAnimationFrame(a)}},[u]),i.useEffect(()=>{if(u||!V.current)return;V.current=!1;let a=D.current;D.current=null,a&&a.isConnected&&typeof a.focus=="function"&&a.focus()},[u]);let M=()=>{!T||!Z||(f(""),b(""),V.current=!1,y(T))},q=a=>{V.current=a,b(""),y(null)},re=(a=!1)=>{if(!u)return;let N=o.actionsFor(u.sessionId);if(!N){b(l("ai.composerUnavailable"));return}let p=K.trim();if(p==="")return;let U=u.filePath||u.fileName||"document.docx",x=u.text.length>160?`${u.text.slice(0,160)}…`:u.text,P={label:l("ai.quoteLabel"),title:U,detail:`${l("ai.selectedText")} · ${u.originalLength} ${l("ai.charUnit")}`,body:x};if(!Te(N,{source:`${l("ai.sourceFile")}${U}`,text:u.text,summary:P,instruction:p,instructionPrefix:l("ai.instructionPrefix"),truncatedNotice:u.truncated?l("ai.quoteTruncated"):""})){b(l("ai.insertFailed"));return}if(a&&typeof N.submit=="function")try{N.submit()}catch(C){console.error("[dsh-simple-office] submitting the composer failed",C)}o.clearSelection(u.owner),V.current=!1,y(null),f(""),b("")},me=a=>{if(a.key==="Escape"){a.preventDefault(),a.stopPropagation(),q(!0);return}if(a.key!=="Tab")return;let N=L.current;if(!N)return;let p=Array.from(N.querySelectorAll("button:not([disabled]), textarea:not([disabled])")).filter(C=>C instanceof HTMLElement);if(p.length===0){a.preventDefault();return}let U=p[0],x=p[p.length-1],P=typeof document>"u"?null:document.activeElement,z=P===null?-1:p.indexOf(P);a.shiftKey?z<=0&&(a.preventDefault(),x.focus()):(z===-1||z===p.length-1)&&(a.preventDefault(),U.focus())},B=null;if(T&&Z&&T.rect){let a=typeof window>"u"?1024:window.innerWidth,N=typeof window>"u"?768:window.innerHeight,p=T.rect,U=typeof p.right=="number"?p.right:p.x+(p.width||0),x=typeof p.bottom=="number"?p.bottom:p.y+(p.height||0),P=Math.min(Math.max(8,U+4),Math.max(8,a-76)),z=x+6;z+30>N-8&&(z=Math.max(8,p.y-36)),B=(0,t.jsxs)("button",{type:"button",className:"dsh-simple-office-ai-button",style:{left:`${P}px`,top:`${z}px`},"aria-label":l("ai.buttonAria"),title:l("ai.buttonAria"),"aria-haspopup":"dialog",onPointerDown:C=>{C.pointerType==="mouse"&&C.preventDefault()},onMouseDown:C=>{C.preventDefault()},onClick:M,children:[(0,t.jsxs)("svg",{className:"dsh-simple-office-ai-icon",viewBox:"0 0 24 24",fill:"none",stroke:"currentColor",strokeWidth:"2",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,t.jsx)("path",{d:"M21 11.5a8.38 8.38 0 0 1-.9 3.8 8.5 8.5 0 0 1-7.6 4.7 8.38 8.38 0 0 1-3.8-.9L3 21l1.9-5.7a8.38 8.38 0 0 1-.9-3.8 8.5 8.5 0 0 1 4.7-7.6 8.38 8.38 0 0 1 3.8-.9h.5a8.48 8.48 0 0 1 8 8v.5z"}),(0,t.jsx)("circle",{cx:"8.5",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"}),(0,t.jsx)("circle",{cx:"12",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"}),(0,t.jsx)("circle",{cx:"15.5",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"})]}),l("ai.buttonLabel")]})}let $=null;if(u&&($=(0,t.jsxs)("div",{ref:L,className:"dsh-simple-office-ai-layer",role:"presentation",onKeyDownCapture:me,children:[(0,t.jsx)("div",{className:"dsh-simple-office-ai-mask","aria-hidden":"true",onMouseDown:a=>{a.target===a.currentTarget&&q(!0)}}),(0,t.jsxs)("div",{className:"dsh-simple-office-ai-dialog",role:"dialog","aria-modal":"true","aria-labelledby":se,tabIndex:-1,children:[(0,t.jsxs)("div",{className:"dsh-simple-office-ai-header",children:[(0,t.jsx)("h2",{id:se,className:"dsh-simple-office-ai-title",children:l("ai.dialogTitle")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-ai-close","aria-label":l("ai.dialogClose"),onClick:()=>q(!0),children:(0,t.jsx)("span",{"aria-hidden":"true",children:"×"})})]}),(0,t.jsxs)("p",{className:"dsh-simple-office-ai-source",children:[(0,t.jsx)("span",{children:l("ai.sourceFile")}),u.filePath||u.fileName]}),(0,t.jsxs)("p",{className:"dsh-simple-office-ai-meta",children:[l("ai.selectedText")," · ",u.originalLength," ",l("ai.charUnit")]}),(0,t.jsx)("pre",{className:"dsh-simple-office-ai-quote",children:u.text}),u.truncated?(0,t.jsx)("p",{className:"dsh-simple-office-ai-hint",children:l("ai.truncatedNotice")}):null,(0,t.jsx)("label",{className:"dsh-simple-office-ai-label",htmlFor:I,children:l("ai.instructionLabel")}),(0,t.jsx)("textarea",{id:I,ref:J,className:"dsh-simple-office-ai-textarea",rows:4,value:K,placeholder:l("ai.instructionPlaceholder"),onChange:a=>{f(a.target.value),r!==""&&b("")}}),r!==""?(0,t.jsx)("p",{className:"dsh-simple-office-ai-error",role:"alert",children:r}):null,(0,t.jsxs)("div",{className:"dsh-simple-office-ai-footer",children:[(0,t.jsx)("p",{className:"dsh-simple-office-ai-hint",children:l("ai.confirmHint")}),(0,t.jsxs)("div",{className:"dsh-simple-office-ai-actions",children:[(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:()=>q(!0),children:l("ai.cancel")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:re,disabled:K.trim()==="",children:l("ai.confirm")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:()=>{re(!0)},disabled:K.trim()===""||typeof o.actionsFor(u.sessionId)?.submit!="function",children:l("ai.sendNow")})]})]})]})]})),B===null&&$===null)return null;let E=$===null?null:(0,t.jsxs)(t.Fragment,{children:[(0,t.jsx)("style",{"data-dsh-simple-office":"overlay",children:be}),$]});return(0,t.jsxs)(t.Fragment,{children:[B,E===null?null:F===null?E:(0,t.jsx)(F,{children:E})]})}e.effect(()=>e.slots.inject("sidebar.right.tab.document",()=>e.slots.register({name:"sidebar.right.tab.document",key:ke,locale:ue},j)),"dsh-simple-office: docx preview body"),e.effect(()=>e.slots.inject("conversation.composer.dock",()=>e.slots.register({name:"conversation.composer.dock",id:"dsh-simple-office.composer-actions",order:900},Q)),"dsh-simple-office: composer actions bridge"),e.effect(()=>e.slots.inject("shell.overlay",()=>e.slots.register({name:"shell.overlay",id:"dsh-simple-office.ai",order:100,locale:ue},he)),"dsh-simple-office: AI selection overlay")}

return module.exports;}});
