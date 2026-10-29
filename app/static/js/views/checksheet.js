// 目視チェックシート(VBA は 高精度公差.xlsx の「目視チェックシート」をそのまま印刷していた)
import { reportUrl } from "../app.js";

document.getElementById("csFrame").src = reportUrl("/report/checksheet", { embed: 1, zoom: 0.62 });
document.getElementById("btnPrint").addEventListener("click", () => window.open(reportUrl("/report/checksheet", {}), "_blank"));
