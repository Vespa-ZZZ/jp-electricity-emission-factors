import { Actor, log } from 'apify';
import { runActor } from './run.js';
import { sanitize } from './source.js';

await Actor.init();
try {
    const count = await runActor(await Actor.getInput() ?? {}, { actor: Actor, warn: (message) => log.warning(message) });
    log.info(`Pushed ${count} electricity emission factor records.`);
    await Actor.exit();
} catch (error) {
    const message = sanitize(error?.message ?? error);
    log.error(message);
    await Actor.fail(message);
}
