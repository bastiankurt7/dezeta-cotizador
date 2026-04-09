const express = require("express");
const path    = require("path");
const { generarDocx } = require("./src/generador");

const app  = express();
const PORT = process.env.PORT || 3000;

app.use(express.json({ limit: "2mb" }));
app.use(express.static(path.join(__dirname, "public")));

// ─── API: Generar DOCX ────────────────────────────────────────────────────
app.post("/api/generar", async function(req, res) {
  try {
    var cot = req.body;
    if (!cot || !cot.equipo) {
      return res.status(400).json({ error: "Datos de cotizacion incompletos." });
    }

    var buffer = await generarDocx(cot);

    // Nombre de archivo: Cotizacion_EQUIPO_CLIENTE_FECHA.docx
    var cliente = (cot.cliente || "cliente").replace(/[^a-zA-Z0-9]/g, "_").substring(0, 20);
    var equipo  = (cot.equipo.label || "equipo").replace(/\s/g, "_");
    var fecha   = new Date().toISOString().split("T")[0];
    var filename = "Cotizacion_" + equipo + "_" + cliente + "_" + fecha + ".docx";

    res.set({
      "Content-Type":        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      "Content-Disposition": "attachment; filename=\"" + filename + "\"",
      "Content-Length":      buffer.length,
    });
    res.send(buffer);

  } catch (err) {
    console.error("Error generando DOCX:", err);
    res.status(500).json({ error: "Error al generar el documento: " + err.message });
  }
});

// ─── Historial en memoria (en produccion usar DB) ─────────────────────────
var historial = [];

app.post("/api/guardar", function(req, res) {
  var cot = req.body;
  cot.id        = Date.now();
  cot.guardadoEn = new Date().toISOString();
  historial.unshift(cot);
  if (historial.length > 100) historial.pop();
  res.json({ ok: true, id: cot.id });
});

app.get("/api/historial", function(req, res) {
  res.json(historial.map(function(c) {
    return {
      id:         c.id,
      cliente:    c.cliente,
      equipo:     c.equipo ? c.equipo.label : "-",
      especialidad: c.especialidad,
      totalUSD:   c.totalUSD,
      ejecutivo:  c.ejecutivo,
      fecha:      c.fecha,
      condPago:   c.condPago,
    };
  }));
});

app.listen(PORT, function() {
  console.log("DEZETA Cotizador corriendo en http://localhost:" + PORT);
});
