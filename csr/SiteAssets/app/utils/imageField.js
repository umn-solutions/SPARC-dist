// ---------------------------------------------------------------------------
// imageField.js
//
// Reusable image field factory for admin forms.
// Returns a plain object (not a SPARC component class) with:
//   component   - Container to place in the form
//   file        - File | null: newly picked file (not yet uploaded)
//   removed     - boolean: user cleared the existing image
//   isDirty     - boolean: file picked or existing removed
//   setCurrent  - (url: string) => void: call after a successful save to
//                 show the uploaded URL and reset pending state
//
// Callers own all network operations (upload on save, delete on remove).
// This module only handles the UI: pick, preview, remove, caption.
//
// Implementation note -- Image._preloader()
// -----------------------------------------
// SPARC's Image component calls _preloader() from render(), which is the
// entry point for top-level components. When Image is used as a child of a
// Container (via children setter), _renderChildren eventually calls
// child.render() -- but only AFTER the outer Container is itself in the DOM.
//
// To avoid the "[Image._preloader] img element not found" warning that fires
// when _render() is called before the outer component is in the DOM (i.e.
// on the initial factory call, before the route renders), we pass the initial
// children directly to the Container constructor instead of calling children
// setter immediately. The children setter triggers _refresh() which runs
// _renderChildren even when the component is not yet alive, causing Image
// render() to run with no DOM target. Passing children to the constructor
// avoids this -- they are only rendered when the component itself is rendered.
// ---------------------------------------------------------------------------

import {
  Container,
  Text,
  Button,
  Image,
  Toast,
} from '../libs/nofbiz/nofbiz.base.js';
import { IMAGE_ACCEPT, MAX_IMAGE_BYTES, pickFile, readAsDataUrl } from './filePicker.js';

// ---------------------------------------------------------------------------
// Factory
// ---------------------------------------------------------------------------

/**
 * Creates an image field component for use in admin forms.
 *
 * @param {{ label?: string, help?: string, currentUrl?: string, placeholderUrl?: string }} opts
 * @returns {{ component: Container, file: File|null, removed: boolean, isDirty: boolean, setCurrent: (url: string) => void }}
 */
export function createImageField({ label = 'Image', help = '', currentUrl = '', placeholderUrl = '' } = {}) {
  // -------------------------------------------------------------------------
  // Internal state (plain variables -- no FormField, caller tracks dirty)
  // -------------------------------------------------------------------------

  let _currentUrl = currentUrl || '';
  let _pendingFile = null;    // File | null
  let _pendingDataUrl = '';   // data URL for instant preview
  let _removed = false;       // user clicked Remove

  // -------------------------------------------------------------------------
  // Handler refs (persistent closures; re-used across render calls so that
  // new Button instances created in _buildInner() can capture them without
  // adding new closures per render cycle)
  // -------------------------------------------------------------------------

  const handlePick = async () => {
    let picked;
    try {
      picked = await pickFile({ accept: IMAGE_ACCEPT, maxSizeBytes: MAX_IMAGE_BYTES });
    } catch (err) {
      console.error('[imageField] pickFile validation failed', err);
      Toast.error(err && err.message ? err.message : 'The file could not be accepted.');
      return;
    }
    if (!picked) return; // user cancelled

    let dataUrl;
    try {
      dataUrl = await readAsDataUrl(picked);
    } catch (err) {
      console.error('[imageField] readAsDataUrl failed', err);
      Toast.error('Could not read the file for preview.');
      return;
    }

    _pendingFile = picked;
    _pendingDataUrl = dataUrl;
    _removed = false;
    _refresh();
  };

  const handleRemove = () => {
    _pendingFile = null;
    _pendingDataUrl = '';
    _removed = true;
    _refresh();
  };

  // -------------------------------------------------------------------------
  // Build inner children array from current state
  // -------------------------------------------------------------------------

  const _buildInner = () => {
    // Determine preview src
    let previewSrc = placeholderUrl || '';
    if (_pendingFile && _pendingDataUrl) {
      previewSrc = _pendingDataUrl;
    } else if (!_removed && _currentUrl) {
      previewSrc = _currentUrl;
    }

    // Preview element
    const previewEl = previewSrc
      ? new Image(previewSrc, { alt: label, class: 'img-field__img' })
      : new Container(
          [new Text('No image', { type: 'span', class: 'img-field__no-preview' })],
          { class: 'img-field__placeholder' },
        );

    const hasAnything = !!(_pendingFile || (!_removed && _currentUrl));

    // Pick / Replace button
    const pickLabel = hasAnything ? 'Replace image' : 'Upload image';
    const pickBtn = new Button(pickLabel, {
      variant: 'secondary',
      class: 'img-field__pick-btn',
      onClickHandler: handlePick,
    });

    const ctrlChildren = [pickBtn];

    // Remove button (only when there is something to remove)
    if (hasAnything) {
      ctrlChildren.push(
        new Button('Remove image', {
          variant: 'secondary',
          class: 'img-field__remove-btn',
          onClickHandler: handleRemove,
        }),
      );
    }

    // File caption
    if (_pendingFile) {
      const sizeMB = (_pendingFile.size / (1024 * 1024)).toFixed(1);
      ctrlChildren.push(
        new Text(`${_pendingFile.name} (${sizeMB} MB)`, { type: 'span', class: 'img-field__caption' }),
      );
    }

    const inner = [
      new Container([previewEl], { class: 'img-field__preview-wrap' }),
      new Container(ctrlChildren, { class: 'img-field__controls' }),
    ];

    if (help) {
      inner.push(new Text(help, { type: 'p', class: 'img-field__help' }));
    }

    return inner;
  };

  // -------------------------------------------------------------------------
  // Persistent outer container -- returned to callers as `component`.
  //
  // Pass initial children via constructor (not via children setter) so that
  // Image._preloader() is not invoked until the Container is in the DOM.
  // The children setter triggers _refresh() which calls _renderChildren even
  // before the component is alive, causing Image.render() to run with no DOM
  // target and log "[Image._preloader] img element not found".
  // -------------------------------------------------------------------------

  const component = new Container(_buildInner(), { class: 'img-field' });

  // Post-construction updates use the children setter -- component IS alive
  // at that point because user interactions only happen after the form renders.
  const _refresh = () => {
    component.children = _buildInner();
  };

  // -------------------------------------------------------------------------
  // Public interface
  // -------------------------------------------------------------------------

  return {
    component,
    /** Newly picked File, not yet uploaded. Null if no pending selection. */
    get file() { return _pendingFile; },
    /** True when user clicked Remove on an existing image. */
    get removed() { return _removed; },
    /** True when there is a pending file or the existing image was removed. */
    get isDirty() { return _pendingFile !== null || _removed; },
    /**
     * Call after a successful upload/save. Shows the new URL as the current
     * image and clears all pending state so isDirty returns false.
     * Pass '' to clear the image entirely.
     *
     * @param {string} url - Server-relative URL of the uploaded file (or '').
     */
    setCurrent(url) {
      _currentUrl = url || '';
      _pendingFile = null;
      _pendingDataUrl = '';
      _removed = false;
      _refresh();
    },
  };
}
