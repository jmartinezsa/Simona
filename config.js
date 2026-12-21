// Configuración de la app de Simona.
// Solo hay que tocar este archivo.

window.APP_CONFIG = {
  // Identificador de la aplicación registrada en Microsoft (Azure / Entra ID),
  // «Id. de aplicación (cliente)». Mientras esté vacío, la app funciona en
  // MODO EJEMPLO: enseña datos de prueba y no envía nada a OneDrive.
  clientId: "88d0d2c3-f07c-44a5-976d-3c75d05e15ad",

  // Carpeta de OneDrive (desde la raíz) donde el Excel deja datos_app.json
  // y donde la app deja los gastos (subcarpeta «Entrada»).
  // Se puede cambiar también desde Ajustes, dentro de la app.
  carpeta: "Control clases/App",

  // Versión de la app (sale en Ajustes).
  version: "2.7.2"
};
