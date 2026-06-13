# 📋 Notas del Proyecto - Automatización CompuTrabajo

## ✅ Lo que ya funciona

- [x] Python, VS Code y Playwright instalados y funcionando
- [x] Script abre CompuTrabajo correctamente
- [x] Click en botón "Login"
- [x] Click en "Ingresar"
- [x] Completa email y click en "Continuar"
- [x] Completa contraseña y click en "Iniciar sesión" (login exitoso)
- [x] Busca "Atención al cliente" y extrae los títulos de las ofertas

## 🔄 En proceso

- [ ] Agregar extracción de más datos (empresa, fecha, link de cada oferta)
- [ ] Guardar resultados en Excel

## 💡 Próximos pasos / ideas

- [ ] Repetir el mismo proceso para BuscoJobs
- [ ] Agregar filtro inteligente (descartar ofertas con mucha experiencia requerida, fuera de Montevideo, sin inglés)
- [ ] Asistente de postulación: mostrar ofertas y elegir cuáles abrir/postular
- [ ] Avisos automáticos por Telegram o WhatsApp cuando aparezca algo nuevo

## 🔑 Selectores útiles (CompuTrabajo)

- Buscador principal: `#prof-cat-search-input`
- Botón Login (header): `span.b_primary_inv[data-login-button-desktop]`
- Botón Ingresar: `span.b_primary_inv.js_login`
- Campo email: `input#Email`
- Botón Continuar (email): `button#continueWithMailButton`
- Campo contraseña: `input#password`
- Botón Iniciar sesión: `a#btnSubmitPass`
- Cada oferta: `article.box_offer`
- Título de oferta: `h2.fs18`

## 📝 Notas generales

- Las credenciales (email y contraseña) están guardadas en el archivo `.env` (NO compartir ni subir a internet)
- Para ejecutar el script: `py test_playwright.py`
- Si algo da error, revisar primero si los selectores de la página cambiaron (inspeccionar elemento)

## ✍️ Bitácora (ir agregando fecha + qué hiciste)

- **12/06** - Login funcionando + extracción de títulos de ofertas funcionando 🎉
