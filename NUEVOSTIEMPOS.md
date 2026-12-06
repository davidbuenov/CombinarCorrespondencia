# NUEVOS TIEMPOS — Hoja de Ruta de Evolución para DBV Combinar Correspondencia

> Documento puente generado tras la auditoría inicial del código VBA de **v2.0** (`DBVMacrosCombinarCorrespondenciav2.0 sin clave.dotm`) para arrancar una nueva etapa del repositorio bajo **dbv-specs-ops**.

---

## 1. Estrategia en Dos Etapas (Manteniendo el Valor de los Vídeos Actuales)

Dado que existen numerosos videotutoriales explicando el flujo de trabajo clásico de Word con la herramienta actual, la evolución del proyecto se divide en **dos etapas claras**:

1. **Etapa 1 — Versión `v2.1` (Mantenimiento evolutivo VBA, 100% compatible con los vídeos actuales):**
   - Mantener la misma filosofía de uso y etiquetas (`DBV_NOMBRE`, `DBV_CORREO`, `DBV_CONTRA`, `DBV_FECHA`, 1 Fase y 2 Fases).
   - **Abrir completamente el proyecto (GPL v3.0):** distribuir el `.dotm` **sin contraseña** en las macros y añadir una carpeta `src/` con los módulos VBA exportados (`DBVMacros.bas`, `FCombinarCorrespondencia.frm`, `ThisDocument.cls`) para control de versiones en Git, transparencia y facilidad de mantenimiento.
   - Corregir los bugs reales detectados en `v2.0` y dar un lavado de cara moderno (*Flat UI* con Segoe UI) al formulario `UserForm`.
2. **Etapa 2 — Versión `v3.0` (Reconstrucción moderna con `dbv-specs-ops`):**
   - Proyecto independiente y moderno gestionado íntegramente con el framework **`dbv-specs-ops`**.
   - Cubrir todas las capacidades clásicas de la v2.x y superarlas ampliamente, explorando las mejores arquitecturas actuales:
     - **Aplicación de escritorio en Rust** (por ejemplo, **Tauri + frontend moderno** o **egui/iced**): binarios ligeros, acceso nativo a carpetas locales, generación/cifrado/firma de PDFs (sin depender de PDFCreator), automatización de Outlook/SMTP/Microsoft Graph, soporte nativo para adjuntos individuales por destinatario (Excel/CSV + carpeta de PDFs generados externamente como Typst/Word), modo *Borradores* y vista previa.
     - Valorar si tiene sentido un **Office Web Add-in** complementario (teniendo en cuenta las limitaciones de *sandbox* de Office.js para acceso al sistema de archivos local y COM de Outlook).

---

## 2. Diagnóstico Técnico de `v2.0` y Mejoras Definidas para `v2.1`

Tras inspeccionar los módulos extraídos de `DBVMacrosCombinarCorrespondenciav2.0 sin clave.dotm` (`DBVMacros`: 497 líneas, `FCombinarCorrespondencia`: 510 líneas), se han identificado los siguientes bugs y mejoras concretas para **v2.1**:

### A. Corrección de Bugs Críticos (`DBVMacros.bas`)
1. **Bug en la búsqueda de etiquetas con `miRango.Find` (líneas 100–149 y 397–435):**
   - Al buscar `DBV_NOMBRE*DBV_FIN` y ejecutar `miRango.Delete`, el rango `miRango` queda colapsado a 0 caracteres en la posición del borrado. Al buscar a continuación `DBV_CORREO*DBV_FIN` sin reiniciar `Set miRango = ActiveDocument.Content`, si `DBV_CORREO` está antes que `DBV_NOMBRE` (o en otra región del documento), **no se encuentra**, `correo` queda vacío (`""`) y Outlook lanza error COM `-2147467259`.
   - **Solución:** Reiniciar el rango de búsqueda (o buscar acotado a la página/sección actual) antes de cada marca, aplicar `Trim()` en `QuitarMarcas` para limpiar espacios/saltos accidentales, y en **Fase 2 (`EnviarFirmados`)** leer las marcas **sin borrarlas** (avanzando con `Collapse wdCollapseEnd`) para que el documento combinado quede intacto y reutilizable sin necesidad de pulsar `Ctrl+Z`.
2. **Validación previa y manejador `ControlErrores` engañoso (líneas 263 y 474):**
   - Actualmente `Case -2147467259` muestra siempre *"La carpeta no existe o se está intentando generar un archivo que ya está abierto"*, incluso cuando el error `-2147467259` (`E_FAIL`) proviene de Outlook (correo vacío, cuenta inválida o adjunto inexistente).
   - **Solución:** Validar explícitamente antes de enviar que `correo <> ""` y que `Dir(ficheroSalida) <> ""` (con mensajes claros indicando exactamente qué falta), y mostrar siempre `Err.Description` junto a `Err.Number`.
3. **Fallo silencioso si la cuenta de Outlook no coincide (`EnviarCorreo3`, línea 318):**
   - Si `ComboCorreo.Value` no coincide con ninguna cuenta activa en Outlook, el bucle `For Each olAccount` termina sin enviar el correo y sin avisar.
   - **Solución:** Añadir una bandera `cuentaEncontrada` y lanzar aviso/error claro si no se localiza la cuenta.

### B. Nuevas Funcionalidades Compatibles en `v2.1`
4. **Adjunto individual variable por destinatario (`DBV_ADJUNTO...DBV_FIN`):**
   - Permitir que cada fila/página pueda especificar opcionalmente su propio archivo adjunto (ruta completa o relativa a la carpeta destino), ideal para enviar correcciones de exámenes o informes individuales generados con herramientas externas (p. ej. Typst).
5. **Modo de seguridad "Guardar en Borradores" (`.Save` vs `.Send`):**
   - Añadir un checkbox *"Solo guardar en Borradores"* para poder revisar varios correos generados en Outlook antes de lanzarlos masivamente.
6. **Correcciones menores de detalle (`FCombinarCorrespondencia` y `DBVMacros`):**
   - Corregir el texto `"desde" + "Nombres diferentes"` en la consola de `BFase2_Click` (línea 215).
   - Corregir `CrearListaHoras` de `0 To 24` a `0 To 23` (línea 111).
   - Corregir el typo en la firma del correo (`"DBV Combinar Corresponencia"` → `"DBV Combinar Correspondencia"`).
   - Actualizar el enlace del botón Ayuda a `https://davidbuenov.github.io/CombinarCorrespondencia/Ayuda.html`.

### C. Maquillaje Moderno de la Interfaz (`FCombinarCorrespondencia`)
- Mantener la misma estructura funcional para no invalidar los videotutoriales existentes, pero actualizar el estilo visual a **Flat UI**:
  - Fondo blanco limpio (`#FFFFFF`), tipografía **Segoe UI**.
  - Sustituir relieves clásicos (`Sunken`/`Etched`) por bordes planos suaves (`fmSpecialEffectFlat`).
  - Botones planos en color corporativo (`#003366` con texto blanco para acciones principales, gris suave para secundarias) y mejor espaciado.

---

## 3. Primeros Pasos al Abrir este Repositorio

1. Revisar la estructura actual de `D:\Programacion\github-davidbuenov\CombinarCorrespondencia`.
2. Exportar/incorporar el código fuente abierto de `v2.0` en `src/` como línea base en Git.
3. Implementar y probar **`v2.1`** (`.dotm` sin contraseña + `src/` + `Ayuda.md`/`README.md` actualizados).
4. Inicializar **`dbv-specs-ops`** para diseñar la especificación y arquitectura de **`v3.0`** (evaluando Rust/Tauri frente a alternativas) con soporte completo para:
   - Lectura directa de Excel/CSV sin pasar por Word cuando ya existan los PDFs individuales.
   - Generación de PDFs desde plantillas (Word / Typst / HTML).
   - Cifrado nativo de PDFs (sin PDFCreator) y firma electrónica.
   - Envío por Outlook, SMTP o Microsoft Graph, con programación diferida, modo *Borradores*, personalización de cuerpo/asunto con campos `{{Nombre}}`, `{{Nota}}`, etc.
