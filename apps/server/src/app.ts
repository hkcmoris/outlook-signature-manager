import type { Express } from 'express';
import express from 'express';
import { pinoHttp } from 'pino-http';
import { fileURLToPath } from 'node:url';

import { officeIcon } from './addin/icon.js';
import { logger } from './logger.js';
import { errorHandler } from './middleware/errorHandler.js';
import { createApiRouter } from './routes/apiRouter.js';
import { signatureRouter, type Imports } from './routes/signatureRouter.js';
import { SignatureStore } from './signatures/store.js';
import type { Authenticate } from './signatures/identity.js';
import type { MailboxDirectory } from './signatures/directory.js';

const addinFiles = [
    '/manifest.xml',
    '/addin/runtime.html',
    '/addin/runtime.js',
    '/addin/icon.bmp',
    '/.well-known/microsoft-officeaddins-allowed.json',
];

const toolbarIcons = new Map([
    ['16', officeIcon(16)],
    ['32', officeIcon(32)],
    ['80', officeIcon(80)],
]);

export function createApp(
    store = new SignatureStore('demo', ':memory:'),
    authenticate?: Authenticate,
    assets = fileURLToPath(new URL('../dist/public/', import.meta.url)),
    directory?: Pick<MailboxDirectory, 'record'>,
    imports?: Imports,
): Express {
    const app = express();
    app.disable('x-powered-by');
    app.disable('etag');

    app.use(
        pinoHttp({
            logger,
            serializers: {
                req: (req: { id: string; method: string }) => ({ id: req.id, method: req.method }),
            },
        }),
    );

    if (store.addinOnly) {
        app.use((req, res, next) => {
            const read = req.method === 'GET' || req.method === 'HEAD';
            if (read && (req.path === '/api/v1/signature' || addinFiles.includes(req.path))) {
                next();
                return;
            }
            res.sendStatus(404);
        });
    } else {
        app.use('/api', createApiRouter());
    }
    app.use('/api/v1', signatureRouter(store, authenticate, directory, imports));
    app.get('/addin/icon.bmp', (req, res, next) => {
        const { size } = req.query;
        if (size === undefined) return next(); // The static asset is the 64px add-in icon.
        const icon = typeof size === 'string' && toolbarIcons.get(size);
        if (!icon) return res.sendStatus(404);
        res.type('image/bmp').send(icon);
    });
    app.use(express.static(assets, { dotfiles: 'allow' }));
    if (!store.addinOnly) {
        app.use(
            (req, res, next) => {
                if (!/^(localhost|127\.0\.0\.1)(:\d+)?$/i.test(req.get('host') ?? '')) {
                    res.sendStatus(404);
                    return;
                }
                res.set('X-Frame-Options', 'DENY');
                next();
            },
            express.static(fileURLToPath(new URL('../../client/dist/', import.meta.url))),
        );
    }

    app.use(errorHandler);

    return app;
}
