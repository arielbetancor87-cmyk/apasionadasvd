# 🚀 Cómo publicar Stock Manager Pro en la web

## Opción A — Vercel (RECOMENDADO, gratis, 5 minutos)

### Paso 1: Subir el código a GitHub
1. Crear cuenta en https://github.com
2. Crear nuevo repositorio (ej: `stock-manager-pro`)
3. Subir esta carpeta completa al repositorio

### Paso 2: Publicar en Vercel
1. Ir a https://vercel.com y crear cuenta con tu GitHub
2. Click en **"Add New Project"**
3. Elegir tu repositorio `stock-manager-pro`
4. Vercel detecta Vite automáticamente — click **"Deploy"**
5. En 2 minutos tenés una URL pública: `https://stock-manager-pro.vercel.app`

---

## Opción B — Netlify (también gratis)

1. Ir a https://netlify.com → **"Add new site"**
2. Arrastrar la carpeta `/dist` después de correr `npm run build`
3. URL pública inmediata: `https://nombre-aleatorio.netlify.app`

---

## Para ejecutar localmente (desarrollo)

```bash
npm install
npm run dev
```
Abre http://localhost:5173

---

## ¿Qué guarda la app?

Los datos se guardan en el **localStorage del navegador** de cada usuario:
- Usuarios registrados
- Productos del catálogo  
- Stock e inventario
- Historial de movimientos
- Contactos

⚠️ Cada usuario guarda sus datos EN SU PROPIO dispositivo/navegador.
Para datos compartidos entre dispositivos → necesitás una base de datos real (Supabase, Firebase).

---

## Dominio personalizado (ej: stockmanager.tuempresa.com)

En Vercel: Settings → Domains → agregar tu dominio
Costo: ~$15/año por el dominio (en Namecheap o GoDaddy)

