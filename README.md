# ARYS_TICKETS_WEB

Ticket virtual de venta 58 mm; impresión directa RawBT y envío por WhatsApp al teléfono del cliente registrado en la venta. Solo consulta la fila de VENTAS cuyo id_venta y Token_Ticket coinciden. No se generan PDF ni se toca CIERRES_REPARTO, promociones o liquidaciones.

Configuración: propiedad de script REPARTO_SPREADSHEET_ID; encabezados VENTAS Token_Ticket, Precio_Agua_Ticket y Precio_SuperIce_Ticket y telefono_cliente (para envío por WhatsApp); ejecutar autorizarVentas desde el editor para conceder lectura. URL: /exec?venta=<id_venta>&token=<Token_Ticket>. El token es UUID v4, no se publica con otros registros. Si el desglose no concuerda con el importe registrado, no se muestra el ticket.

Despliegue por GitHub Actions desde main, con APPS_SCRIPT_ID y CLASP_CREDENTIALS. No incluir identificadores privados de datos ni credenciales en Git.
