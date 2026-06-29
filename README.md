# Tecnoteca Rosario - IA para la automatización 1C 2026
## Grupo RCP Automatizaciones - Proyecto final
### Integrantes:
- Ludmila Goytea
- Pablo Uccelli
- Martin Mena
- Lucas Ferrari
## Cliente: MUCAR - Movimiento de Unidad de Ciegos y Amblíopes de Rosario

---

# Sistema automatizado de pedidos — MUCAR

---

## ¿Qué hace?

Automatiza el ciclo completo de un pedido: desde que el cliente llena el formulario web hasta que recibe la factura en PDF por mail, sin que los encargados de la ONG (personas ciegas) tengan que abrir ninguna planilla ni escribir nada manualmente.

---

## Stack tecnológico

| Componente | Tecnología |
|---|---|
| Formulario web | HTML + Netlify Forms |
| Recepción del webhook | n8n (self-hosted) |
| Lógica de negocio | Google Apps Script |
| Base de datos | Google Sheets (4 hojas) |
| Generación de PDF | html2pdf.app API (headless Chrome) |
| Envío de emails | GmailApp |

---

## Flujo completo

```
1. CLIENTE llena el formulario en mucar.org.ar
         ↓
2. N8N recibe el webhook de Netlify
   → Agrega la fila en la hoja PEDIDOS (cols 1–11, ESTADO vacío)
         ↓
3. GOOGLE APPS SCRIPT — trigger cada 1 minuto
   Detecta filas con ESTADO vacío → por cada una:
   → Consulta la hoja PRECIOS y calcula el total
   → Genera código de referencia único: MUC-{fila}-{4dígitos}
   → Escribe ESTADO="PENDIENTE PAGO" y el NRO REF en el sheet
   → Mail al CLIENTE:
       Alias de transferencia + monto exacto + código de referencia
       "En el concepto escribí: MUC-5-8742"
   → Mail a ENCARGADOS:
       Resumen del pedido + botón verde "Confirmar pago recibido"
         ↓
4. La transferencia llega al banco
   El encargado abre el mail y clickea el botón verde
   (sin necesidad de abrir el sheet — diseñado para lector de pantalla)
         ↓
5. GOOGLE APPS SCRIPT — doGet (Web App endpoint)
   → Verifica que el pedido esté en PENDIENTE PAGO (evita doble procesamiento)
   → Escribe ESTADO="PROCESADO"
   → Descuenta la cantidad del STOCK
   → Agrega la fila en VENTAS (producto, cantidad, precio)
   → Genera la factura en PDF via html2pdf.app
       (Factura C con datos reales: CUIT, punto de venta, IVA Sujeto Exento)
   → Mail al CLIENTE: confirmación de pago + factura PDF adjunta
   → Mail a ENCARGADOS: aviso de que la venta fue procesada
   → Página de respuesta: "Pago confirmado. La factura fue enviada."
```

---

## Hojas de Google Sheets necesarias

| Hoja | Columnas |
|---|---|
| PEDIDOS | 1–11: datos del pedido · 12: ESTADO · 13: NRO REF |
| PRECIOS | A: PRODUCTO · B: PRECIO |
| STOCK | A: PRODUCTO · B: CANTIDAD |
| VENTAS | A: VENTAS (producto) · B: CANTIDAD · C: PRECIO |

### Estados posibles en columna ESTADO

| Valor | Quién lo escribe | Qué significa |
|---|---|---|
| *(vacío)* | n8n al agregar la fila | Pedido nuevo, sin procesar |
| PENDIENTE PAGO | Script automático | Mail enviado al cliente, esperando transferencia |
| PROCESADO | Script automático | Pago confirmado, factura enviada |

---

## Decisiones de diseño destacadas

- **Trigger de tiempo (1 min) en lugar de onChange**: el trigger onChange de Apps Script dispara múltiples veces cuando n8n escribe via API, causando doble envío. El trigger de tiempo ejecuta secuencialmente y evita condiciones de carrera.
- **Botón en mail para confirmar pago**: los encargados de MUCAR son ciegos. Editar una celda en una planilla es inaccesible con lector de pantalla; un link en el mail es completamente accesible.
- **html2pdf.app en lugar del conversor de Google Docs**: el conversor nativo de Google ignora CSS Grid/Flex y rompe el layout de la factura. html2pdf.app usa headless Chrome y soporta todo CSS moderno.
- **Asuntos de mail en texto plano**: los emoji en el asunto activan filtros de spam en Gmail. Formato `"MUCAR - Descripción"` llega a la bandeja de entrada.
- **NRO REF formato `MUC-{fila}-{4dígitos}`**: permite identificar el pedido en la planilla y sirve como concepto de la transferencia bancaria.

---

## Archivos del repositorio

| Archivo | Descripción |
|---|---|
| `mucar-apps-script.gs` | Script principal — pegar en Google Apps Script |
| `MUCAR 1.json` | Workflow de n8n — importar en n8n |
| `index.html` + `estyle.css` | Formulario web (deployado en Netlify) |
| `factura_mucar_template.html` | Template visual de la factura |
| `ESTADO_PROYECTO.md` | Documentación del estado actual y pasos para producción |
| `ROADMAP_N8N.md` | Plan futuro para migrar toda la lógica a n8n |

---

## Cómo probar el sistema

1. Agregar fila manual en PEDIDOS (cols 1–11 completas, L y M vacías)
2. Esperar hasta 1 minuto
3. Verificar que llegan 2 mails: uno al cliente, uno a encargados con el botón
4. Clickear "Confirmar pago recibido" desde el mail de encargados
5. Verificar que el cliente recibe la factura PDF
6. Verificar que VENTAS tiene la nueva fila y STOCK se decrementó

Si algo falla: **Apps Script → Ver → Registros** muestra el log con el error exacto.

---

## Pendiente antes de producción

- [ ] Reemplazar `ALIAS_PAGO: "MUCAR.ONG"` por el alias real en `mucar-apps-script.gs`
- [ ] Crear hoja STOCK con los ~40 productos y sus cantidades iniciales
- [ ] Confirmar que el trigger de 1 minuto está activo en Apps Script
- [ ] Hacer prueba completa del flujo end-to-end
- [ ] Reimplementar el Web App tras cada cambio de código (Implementar → Administrar implementaciones → Nueva versión)
