import './setup.js';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { storyFrameOf, frameStyle } from '../src/editor/frames.js';

const para = (framePr) => ({ attrs: { extra: framePr ? [['framePr', framePr]] : [] } });
const PAGE = { width: 816, left: 96, right: 96 };

test('a header\'s or footer\'s frame that says where it goes is a frame; one that says nothing is an ordinary line', () => {
  // The "Page Numbers (Bottom of Page)" frame (hfframe-word f01).
  const num = '<w:framePr w:wrap="none" w:hAnchor="margin" w:vAnchor="text" w:xAlign="right" w:y="1"/>';
  assert.equal(storyFrameOf(para(num)), num);
  // At the page's foot by yAlign alone (f09).
  assert.ok(storyFrameOf(para('<w:framePr w:hSpace="187" w:wrap="around" w:hAnchor="text" w:vAnchor="page" w:xAlign="center" w:yAlign="bottom"/>')));
  // Nothing of where: wrap auto, set inline, no x, y or width (f10: an ordinary line in Word).
  assert.equal(storyFrameOf(para('<w:framePr w:hSpace="0" w:wrap="auto" w:yAlign="inline"/>')), null);
  // A drop cap isn't a frame here, and no framePr is none.
  assert.equal(storyFrameOf(para('<w:framePr w:dropCap="drop" w:lines="3" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/>')), null);
  assert.equal(storyFrameOf(para('')), null);
});

test('a frame centred with no width of its own is marked to be centred once its width is known', () => {
  const f = frameStyle('<w:framePr w:wrap="around" w:hAnchor="margin" w:vAnchor="text" w:xAlign="center" w:y="1"/>', false, PAGE);
  assert.equal(f.attrs['data-fxc'], '0 624');
  assert.equal(f.attrs['data-frame'], 'text');
  // With a width it is placed as it is, unmarked.
  const g = frameStyle('<w:framePr w:w="1440" w:wrap="around" w:hAnchor="margin" w:vAnchor="text" w:xAlign="center" w:y="1"/>', false, PAGE);
  assert.equal(g.attrs['data-fxc'], undefined);
  assert.ok(g.style.some((s) => s.startsWith('margin-left:calc(264px - var(--odx-bdl, 0pt))')), g.style.join(';'));
});
