const fs=require("fs");
const msg=[
"Acceso a la app desde la barra de Bombeo + respaldo de motivos (v15.71)",
"",
"ACCESO A LA APP",
"  Enlace 'Acceso a la app' al lado de Documentos en la barra de pestanas de",
"  Bombeo.aspx. Va como <a>, no como pestana: navega a Acceso-Bombeo.aspx en",
"  lugar de cambiar de panel. Se excluye de .bombeo-tab con :not() para que el",
"  conmutador no lo marque como activo ni le ponga aria-current.",
"",
"RESPALDO DE MOTIVOS",
"  codigosParaEstado() cae a CONFIG.historico.codigosMotivo si BomCod no se",
"  ha descargado. Sin esto el desplegable de motivo quedaba vacio y el tecnico",
"  no podia reportar Standby ni Down.",
"",
"SELLO DE LISTA AUSENTE",
"  getSelloLista() recuerda las listas que fallaron y deja de consultarlas en",
"  cada tick. Evita una peticion fallida cada 10 s mientras BomCod no exista.",
"",
"Co-authored-by: Copilot <223556219+Copilot@users.noreply.github.com>",
""].join("\n");
fs.writeFileSync("_cm.txt", msg, "utf8");
