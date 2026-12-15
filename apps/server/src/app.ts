import type { Express } from 'express';
import express from 'express';
import { pinoHttp } from 'pino-http';
import { fileURLToPath } from 'node:url';

import { logger } from './logger.js';
import { errorHandler } from './middleware/errorHandler.js';
import { createApiRouter } from './routes/apiRouter.js';
import { signatureRouter } from './routes/signatureRouter.js';
import { SignatureStore } from './signatures/store.js';
import type { Authenticate } from './signatures/identity.js';

export function createApp(
    store = new SignatureStore('demo', ':memory:'),
    authenticate?: Authenticate,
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

    app.use('/api', createApiRouter());
    app.use('/api/v1', signatureRouter(store, authenticate));
    const assets = fileURLToPath(new URL('../dist/public/', import.meta.url));
    app.use(express.static(assets, { dotfiles: 'allow' }));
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

    app.use(errorHandler);

    return app;
}
