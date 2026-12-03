// Keys pressed just after the editor takes focus move the caret as they should.
//
// ProseMirror puts the caret back where it was when the browser's caret lands at the very start of the document within
// 200ms of the editor taking focus: some browsers reset the selection there on focus. A key pressed in that time (a
// click into the text, then Ctrl+Home, or Home or Up on the first line) moves the caret there too, and was undone the
// same way: the caret stayed where the click put it. Once a key is down in the editor, the move is the reader's, so
// the check is turned off until the editor next takes focus. (view.input.lastFocus: prosemirror-view's own record of
// that focus, read by DOMObserver.flush; left alone if a later version has none.)
import { Plugin } from 'prosemirror-state';

export const keysAfterFocusPlugin = new Plugin({
  props: {
    handleKeyDown(view) {
      if (view.input && typeof view.input.lastFocus === 'number') view.input.lastFocus = 0;
      return false;
    },
  },
});
