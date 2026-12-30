/* ============================================================================
   LIBRO XLSX MÍNIMO — sin dependencias ni build (v17.63)
   ----------------------------------------------------------------------------
   Genera un .xlsx real (ZIP de OOXML) con hojas de celdas simples. Se usa en
   Estado de Activos para «Exportar a Excel» respetando los filtros aplicados.

   · ZIP con entradas STORE (sin compresión): es válido para Excel y evita
     implementar DEFLATE a mano. El CRC32 sí es obligatorio.
   · Cadenas como `inlineStr` (no se necesita sharedStrings.xml).
   · Números como valor numérico; el resto, texto.
   · Sin estilos ni fórmulas: el objetivo es que Excel abra el libro y el
     usuario pueda filtrar y sumar.
   ============================================================================ */
(function (root) {
    "use strict";

    /* ---------- CRC32 ---------------------------------------------------- */
    var TABLA = (function () {
        var t = [], c, n, k;
        for (n = 0; n < 256; n++) {
            c = n;
            for (k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
            t[n] = c >>> 0;
        }
        return t;
    })();
    function crc32(bytes) {
        var c = 0xFFFFFFFF;
        for (var i = 0; i < bytes.length; i++) c = TABLA[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
        return (c ^ 0xFFFFFFFF) >>> 0;
    }

    /* ---------- ZIP (STORE) ---------------------------------------------- */
    function u16(n) { return [n & 0xFF, (n >>> 8) & 0xFF]; }
    function u32(n) { return [n & 0xFF, (n >>> 8) & 0xFF, (n >>> 16) & 0xFF, (n >>> 24) & 0xFF]; }
    function utf8(s) {
        if (typeof TextEncoder !== "undefined") return new TextEncoder().encode(s);
        /* Respaldo antiguo (navegadores sin TextEncoder): escape UTF-8. */
        var esc = unescape(encodeURIComponent(s));
        var out = new Array(esc.length);
        for (var i = 0; i < esc.length; i++) out[i] = esc.charCodeAt(i);
        return out;
    }
    function zipStore(archivos) {
        var partes = [], central = [], offset = 0;
        archivos.forEach(function (a) {
            var nombre = utf8(a.nombre);
            var datos = typeof a.contenido === "string" ? utf8(a.contenido) : a.contenido;
            var crc = crc32(datos);
            var local = [].concat(
                u32(0x04034b50), u16(20), u16(0x0800), u16(0),
                u16(0), u16(0),             /* hora/fecha: Excel no las exige */
                u32(crc), u32(datos.length), u32(datos.length),
                u16(nombre.length), u16(0));
            partes.push(new Uint8Array(local), new Uint8Array(nombre), new Uint8Array(datos));
            central.push([].concat(
                u32(0x02014b50), u16(20), u16(20), u16(0x0800), u16(0),
                u16(0), u16(0),
                u32(crc), u32(datos.length), u32(datos.length),
                u16(nombre.length), u16(0), u16(0), u16(0), u16(0),
                u32(0), u32(offset)));
            central.push(new Uint8Array(nombre));
            offset += local.length + nombre.length + datos.length;
        });
        var cdr = [];
        central.forEach(function (c) {
            cdr.push(c instanceof Uint8Array ? c : new Uint8Array(c));
        });
        var tamCentral = cdr.reduce(function (a, b) { return a + b.length; }, 0);
        var fin = [].concat(
            u32(0x06054b50), u16(0), u16(0),
            u16(archivos.length), u16(archivos.length),
            u32(tamCentral), u32(offset), u16(0));
        var todo = partes.concat(cdr, [new Uint8Array(fin)]);
        var total = todo.reduce(function (a, b) { return a + b.length; }, 0);
        var salida = new Uint8Array(total), p = 0;
        todo.forEach(function (b) { salida.set(b, p); p += b.length; });
        return salida;
    }

    /* ---------- XML ------------------------------------------------------ */
    function xmlEsc(s) {
        return String(s == null ? "" : s)
            .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;").replace(/'/g, "&apos;")
            /* Caracteres de control no válidos en XML 1.0. */
            .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "");
    }
    function colNombre(n) {
        var s = "";
        n = n + 1;
        while (n > 0) {
            var r = (n - 1) % 26;
            s = String.fromCharCode(65 + r) + s;
            n = Math.floor((n - 1) / 26);
        }
        return s;
    }
    function esNumero(v) {
        return typeof v === "number" && isFinite(v);
    }
    /* Estilo 1 = cabecera (negrita + fondo); estilo 2 = cabecera numerica.
       Si la hoja no trae `anchos`, se calcula uno razonable por columna. */
    function anchoDe(label, filas, c) {
        var max = String(label || "").length;
        for (var r = 1; r < filas.length; r++) {
            var v = filas[r] && filas[r][c];
            var l = String(v == null ? "" : v).length;
            if (l > max) max = l;
        }
        return Math.min(60, Math.max(10, max + 2));
    }

    function hojaXml(filas, opciones) {
        var o = opciones || {};
        var anchoMax = 0;
        filas.forEach(function (f) { if (f.length > anchoMax) anchoMax = f.length; });
        var cols = "";
        for (var c = 0; c < anchoMax; c++) {
            var w = o.anchos && o.anchos[c] ? o.anchos[c] : anchoDe(filas[0] && filas[0][c], filas, c);
            cols += "<col min='" + (c + 1) + "' max='" + (c + 1) + "' width='" + w + "' customWidth='1'/>";
        }
        var body = filas.map(function (fila, r) {
            var celdas = fila.map(function (v, c) {
                var ref = colNombre(c) + (r + 1);
                var s = r === 0 ? " s='1'" : "";
                if (esNumero(v)) return "<c r='" + ref + "'" + s + "><v>" + v + "</v></c>";
                var t = String(v == null ? "" : v);
                if (!t) return "";
                return "<c r='" + ref + "'" + s + " t='inlineStr'><is><t xml:space='preserve'>"
                    + xmlEsc(t) + "</t></is></c>";
            }).join("");
            return "<row r='" + (r + 1) + "'>" + celdas + "</row>";
        }).join("");
        var extra = "";
        if (o.panel === true && filas.length > 1) {
            extra += "<sheetViews><sheetView workbookViewId='0'>"
                + "<pane ySplit='1' topLeftCell='A2' activePane='bottomLeft' state='frozen'/>"
                + "</sheetView></sheetViews>";
        }
        if (o.autofiltro === true && anchoMax > 0) {
            extra += "<autoFilter ref='A1:" + colNombre(anchoMax - 1) + Math.max(1, filas.length) + "'/>";
        }
        return "<?xml version='1.0' encoding='UTF-8' standalone='yes'?>"
            + "<worksheet xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'>"
            + (extra || "<sheetViews><sheetView workbookViewId='0'/></sheetViews>")
            + "<cols>" + cols + "</cols>"
            + "<sheetData>" + body + "</sheetData>"
            + "</worksheet>";
    }

    /* Construye el .xlsx. `hojas` = [{ nombre, filas: [[...], ...] }] */
    function construir(hojas) {
        var lista = (hojas && hojas.length) ? hojas : [{ nombre: "Hoja1", filas: [] }];
        var defs = lista.map(function (h, i) {
            var n = String(h.nombre || ("Hoja" + (i + 1))).replace(/[\\\/\?\*\[\]:]/g, " ").slice(0, 31);
            return {
                nombre: n || ("Hoja" + (i + 1)),
                contenido: hojaXml(h.filas || [], { anchos: h.anchos, panel: h.panel, autofiltro: h.autofiltro })
            };
        });
        var ct = "<?xml version='1.0' encoding='UTF-8' standalone='yes'?>"
            + "<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'>"
            + "<Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/>"
            + "<Default Extension='xml' ContentType='application/xml'/>"
            + "<Override PartName='/xl/workbook.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'/>"
            + defs.map(function (d, i) {
                return "<Override PartName='/xl/worksheets/sheet" + (i + 1)
                    + ".xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'/>";
            }).join("")
            + "<Override PartName='/xl/styles.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml'/>"
            + "</Types>";
        var rels = "<?xml version='1.0' encoding='UTF-8' standalone='yes'?>"
            + "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>"
            + "<Relationship Id='rId1' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument' Target='xl/workbook.xml'/>"
            + "</Relationships>";
        var wb = "<?xml version='1.0' encoding='UTF-8' standalone='yes'?>"
            + "<workbook xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'"
            + " xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'><sheets>"
            + defs.map(function (d, i) {
                return "<sheet name='" + xmlEsc(d.nombre) + "' sheetId='" + (i + 1)
                    + "' r:id='rId" + (i + 1) + "'/>";
            }).join("")
            + "</sheets></workbook>";
        var wbRels = "<?xml version='1.0' encoding='UTF-8' standalone='yes'?>"
            + "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>"
            + defs.map(function (d, i) {
                return "<Relationship Id='rId" + (i + 1)
                    + "' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet'"
                    + " Target='worksheets/sheet" + (i + 1) + ".xml'/>";
            }).join("")
            + "<Relationship Id='rId" + (defs.length + 1)
            + "' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles'"
            + " Target='styles.xml'/>"
            + "</Relationships>";
        var archivos = [
            { nombre: "[Content_Types].xml", contenido: ct },
            { nombre: "_rels/.rels", contenido: rels },
            { nombre: "xl/workbook.xml", contenido: wb },
            { nombre: "xl/_rels/workbook.xml.rels", contenido: wbRels }
        ];
        defs.forEach(function (d, i) {
            archivos.push({ nombre: "xl/worksheets/sheet" + (i + 1) + ".xml", contenido: d.contenido });
        });
        archivos.push({
            nombre: "xl/styles.xml",
            contenido: "<?xml version='1.0' encoding='UTF-8' standalone='yes'?>"
                + "<styleSheet xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'>"
                + "<fonts count='2'>"
                + "<font><sz val='11'/><name val='Calibri'/></font>"
                + "<font><b/><sz val='11'/><name val='Calibri'/></font>"
                + "</fonts>"
                + "<fills count='3'>"
                + "<fill><patternFill patternType='none'/></fill>"
                + "<fill><patternFill patternType='gray125'/></fill>"
                + "<fill><patternFill patternType='solid'><fgColor rgb='FFE8F7F5'/><bgColor indexed='64'/></patternFill></fill>"
                + "</fills>"
                + "<borders count='1'><border><left/><right/><top/><bottom/><diagonal/></border></borders>"
                + "<cellStyleXfs count='1'><xf numFmtId='0' fontId='0' fillId='0' borderId='0'/></cellStyleXfs>"
                + "<cellXfs count='2'>"
                + "<xf numFmtId='0' fontId='0' fillId='0' borderId='0' xfId='0'/>"
                + "<xf numFmtId='0' fontId='1' fillId='2' borderId='0' xfId='0' applyFont='1' applyFill='1'/>"
                + "</cellXfs>"
                + "</styleSheet>"
        });
        return zipStore(archivos);
    }

    /* Descarga directa en el navegador. */
    function descargar(nombreArchivo, hojas) {
        var bytes = construir(hojas);
        var blob = new Blob([bytes], {
            type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        });
        var url = URL.createObjectURL(blob);
        var a = document.createElement("a");
        a.href = url;
        a.download = nombreArchivo;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        setTimeout(function () { URL.revokeObjectURL(url); }, 2000);
        return bytes.length;
    }

    root.XlsxEscritor = {
        construir: construir,
        descargar: descargar,
        crc32: crc32,
        xmlEsc: xmlEsc,
        colNombre: colNombre
    };
})(typeof window !== "undefined" ? window : globalThis);
