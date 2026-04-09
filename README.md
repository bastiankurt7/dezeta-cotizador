# DEZETA Cotizador - Equipos Medicos Mindray

## Instalacion

```bash
npm install
```

## Uso

```bash
npm start
```

Abrir en el browser: http://localhost:3000

## Estructura

```
dezeta-cotizador/
├── server.js          # Servidor Express (API + archivos estaticos)
├── src/
│   ├── catalogo.js    # Equipos, transductores, precios 2026
│   ├── generador.js   # Generador de DOCX (logo + fotos + specs)
│   ├── logo_dezeta.jpg
│   ├── equipo_foto1.png
│   └── equipo_foto2.png
└── public/
    └── index.html     # SPA del cotizador
```

## API

- `POST /api/generar`  → recibe datos de cotizacion, devuelve DOCX
- `POST /api/guardar`  → guarda cotizacion en historial (memoria)
- `GET  /api/historial` → lista de cotizaciones guardadas

## Deploy (produccion)

Para deploy en servidor propio:
- Instalar Node.js 18+
- Copiar la carpeta completa al servidor
- `npm install && npm start`
- Usar nginx/Apache como reverse proxy apuntando a puerto 3000
- Para persistencia del historial, conectar una base de datos (SQLite recomendado)

