// Punto de entrada: conecta cada parte con la página y arranca en el paso 1.
// Los archivos se procesan en este equipo: la hoja de cálculo, la plantilla y los documentos
// no se envían al servidor. Solo el PDF necesita enviarlos, y se pide confirmación antes.
//
// Reglas de dependencia:
// - features/ importa de core/ y shared/, nunca de otra feature.
// - Si un paso afecta a otro, pasa por core/workflow.js.
// - shared/ no importa nada de core/ ni de features/.
import { initNavigation } from './core/navigation.js';
import { initFileDrop } from './core/file-drop.js';
import { initReset, startApp } from './core/workflow.js';
import { initProgress } from './core/progress.js';
import { initStageScrollbar } from './core/screen.js';
import { initSidebarMotion } from './core/sidebar-motion.js';
import { initBrandMotion } from './core/brand-motion.js';
import { initData } from './features/data/data.js';
import { initTemplate } from './features/template/template.js';
import { initMapping } from './features/mapping/mapping.js';
import { initNaming } from './features/naming/naming.js';
import { initDownload } from './features/download/download.js';
import { initHelp } from './features/help/help.js';
import { initPrivacy } from './features/privacy/privacy.js';
import { initPrivacyMotion } from './features/privacy/privacy-motion.js';
import { initPolicyViewer } from './features/privacy/policy-viewer.js';
import { initThemeMotion } from './features/theme/theme-motion.js';

initStageScrollbar();
initPrivacy();
initPolicyViewer();
initData();
initTemplate();
initFileDrop();
initNavigation();
initMapping();
initNaming();
initDownload();
initHelp();
initReset();
initProgress();
initThemeMotion();
initPrivacyMotion();
initSidebarMotion();
initBrandMotion();
startApp();
