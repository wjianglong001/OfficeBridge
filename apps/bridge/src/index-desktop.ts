import { desktopMain, desktopError } from './desktop-entry.js';
void desktopMain('standard').catch(desktopError);
