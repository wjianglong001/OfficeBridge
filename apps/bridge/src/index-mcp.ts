import { reportStartupError, startBridge } from './startup.js';

process.env.OFFICEBRIDGE_DOUBAO_TRANSPORT = 'mcp';
void startBridge().catch(reportStartupError);
