import { reportStartupError, startBridge } from './startup.js';

process.env.OFFICEBRIDGE_DOUBAO_TRANSPORT = 'fast';
void startBridge().catch(reportStartupError);
