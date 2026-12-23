"""Patch Toast UI Editor 3.2.2 (dist/esm/index.js) so the WYSIWYG view follows
the Word / CommonMark paragraph model:

  * Enter makes a real paragraph, saved with a blank line between paragraphs
    (stock Toast UI saves a single newline, which GitHub and pandoc
    read as the SAME paragraph).
  * Hard-wrapped lines inside one paragraph stay one paragraph and keep their
    line breaks on save (stock Toast UI splits each line into its own paragraph).
  * No phantom empty paragraphs between paragraphs.
  * Hard line breaks ("two spaces" or Shift+Enter) survive a round trip.
"""
import sys
p = sys.argv[1]
s = open(p, encoding="utf-8").read()

def rep(old, new):
    global s
    n = s.count(old)
    if n != 1:
        sys.exit(f"patch target found {n} times, expected 1:\n{old[:120]}")
    s = s.replace(old, new)

rep("""            if (((_b = node.prev) === null || _b === void 0 ? void 0 : _b.type) === 'paragraph') {
                state.openNode(paragraph, customAttrs);
                state.closeNode();
            }
            state.openNode(paragraph, customAttrs);""",
"""            state.openNode(paragraph, customAttrs); /* MDEDIT: no phantom empty paragraph */""")

rep("""    softbreak: function (state, node) {
        if (node.parent.type === 'paragraph') {
            var prev = node.prev, next = node.next;
            if (prev && !isBRTag(prev)) {""",
"""    linebreak: function (state) {
        state.addText('\\u2028\\n'); /* MDEDIT: hard break = U+2028 marker + visible newline; written back as two spaces + newline */
    },
    softbreak: function (state, node) {
        if (node.parent.type !== 'paragraph' || (!(node.prev && isBRTag(node.prev)) && !(node.next && isBRTag(node.next)))) {
            state.addText('\\n'); /* MDEDIT: a wrapped line stays inside its paragraph */
            return;
        }
        if (node.parent.type === 'paragraph') {
            var prev = node.prev, next = node.next;
            if (prev && !isBRTag(prev)) {""")

rep("""            var emptyNode = node.childCount === 0;
            if (emptyNode && prevEmptyNode) {
                state.write('<br>\\n');
            }
            else if (emptyNode && !prevEmptyNode && !firstChildNode) {
                if ((parent === null || parent === void 0 ? void 0 : parent.type.name) === 'listItem') {
                    var prevDelim = state.getDelim();
                    state.setDelim('');
                    state.write('<br>');
                    state.setDelim(prevDelim);
                }
                state.write('\\n');
            }
            else {
                state.convertInline(node);
                if (nextParaNode) {
                    state.write('\\n');
                }
                else {
                    state.closeBlock(node);
                }
            }""",
"""            var emptyNode = node.childCount === 0;
            if (emptyNode) {
                /* MDEDIT: Markdown has no empty paragraph; blocks are already blank-line separated */
                if ((parent === null || parent === void 0 ? void 0 : parent.type.name) === 'listItem' && !firstChildNode && !prevEmptyNode && !nextParaNode) {
                    var prevDelim = state.getDelim();
                    state.setDelim('');
                    state.write('<br>');
                    state.setDelim(prevDelim);
                    state.write('\\n');
                }
            }
            else {
                state.convertInline(node);
                state.closeBlock(node);
            }""")
rep("""        if ((node.marks || []).some(function (mark) { return mark.type.name === 'link'; })) {
            state.text(escapeTextForLink(text), false);
        }
        else {
            state.text(text);
        }""",
"""        var isLink = (node.marks || []).some(function (mark) { return mark.type.name === 'link'; });
        /* MDEDIT: U+2028 is a hard line break; write it raw so escaping cannot collapse the two spaces */
        text.split(/\\u2028\\n?/).forEach(function (seg, i) {
            if (i) { state.result += '  \\n'; }
            if (isLink) { state.text(escapeTextForLink(seg), false); }
            else { state.text(seg); }
        });""")
rep("""                content: 'inline*',
                group: 'block',
                attrs: __assign$1({}, getDefaultCustomAttrs()),
                parseDOM: [{ tag: 'p' }],""",
"""                content: 'inline*',
                group: 'block',
                whitespace: 'pre', /* MDEDIT: keep line breaks when ProseMirror re-reads typed text */
                attrs: __assign$1({}, getDefaultCustomAttrs()),
                parseDOM: [{ tag: 'p' }],""")
open(p, "w", encoding="utf-8").write(s)
print("patched", p)
