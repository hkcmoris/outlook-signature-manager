/// <reference types="node" />
import { doesNotMatch, match, strictEqual } from 'node:assert/strict';
import { test } from 'node:test';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { PendingReview, ReviewChecks } from './Review.js';

void test('pending preview distinguishes the displayed draft from the offered version', () => {
    const render = (offered: number, demo = false) =>
        renderToStaticMarkup(
            createElement(PendingReview, {
                displayed: 3,
                offered,
                demo,
                edit: true,
                verify: () => {},
            }),
        );
    const draft = render(2);
    match(draft, /neověřená verze 3/);
    match(draft, /nabízí doplňku ověřenou verzi 2/);
    match(draft, /Podpis uložený v Outlooku se nemění/);
    match(render(0), /žádnou ověřenou verzi/);
    doesNotMatch(render(2, true), /ověřenou verzi 2/);
});

void test('both checks are mandatory and edits confirm intent including disabled replies', () => {
    const render = (source: 'edit' | 'web') =>
        renderToStaticMarkup(
            createElement(ReviewChecks, {
                version: { name: 'Test', source, newHtml: 'New', replyHtml: null },
            }),
        );
    const edit = render('edit');
    strictEqual(edit.match(/type="checkbox" required/g)?.length, 2);
    match(edit, /nové zprávy odpovídá zamýšlené úpravě/);
    match(edit, /odpovědi a přeposílání má být vkládání podpisu doplňkem vypnuté/);
    doesNotMatch(edit, /Outlooku/);
    match(render('web'), /odpovídá Outlooku/);
});
