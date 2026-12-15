import type { NextFunction, Request, Response } from 'express';

import { logger } from '../logger.js';
import { Problem } from '../signatures/html.js';

export function errorHandler(
    error: unknown,
    _req: Request,
    res: Response,
    _next: NextFunction,
): void {
    if (error instanceof Problem) {
        res.status(error.status).json({ error: { message: error.message } });
        return;
    }
    if (
        error &&
        typeof error === 'object' &&
        'status' in error &&
        (error.status === 400 || error.status === 413 || error.status === 415)
    ) {
        res.status(error.status).json({ error: { message: 'Poškozený nebo příliš velký vstup.' } });
        return;
    }
    logger.error('Unhandled request error');
    res.status(500).json({ error: { message: 'Vnitřní chyba služby.' } });
}
