function parsearNumero(valor) {
    if (!valor) return 0;
    let limpio = String(valor).replace(/[^0-9.,-]/g, "").trim();
    if (!limpio) return 0;

    if (limpio.includes(",") && limpio.includes(".")) {
        if (limpio.lastIndexOf(",") > limpio.lastIndexOf(".")) {
            limpio = limpio.replace(/\./g, "").replace(",", ".");
        } else {
            limpio = limpio.replace(/,/g, "");
        }
    } else if (limpio.includes(",")) {
        limpio = limpio.replace(",", ".");
    }
    const num = parseFloat(limpio);
    return isNaN(num) ? 0 : Math.round(num * 100) / 100;
}

function validarYFormatearCuit(cuitRaw) {
    const digitos = String(cuitRaw || "").replace(/\D/g, "");
    if (digitos.length !== 11) {
        return { cuit: cuitRaw || "No detectado", cuitValido: false };
    }
    const pesos = [5, 4, 3, 2, 7, 6, 5, 4, 3, 2];
    let suma = 0;
    for (let i = 0; i < 10; i++) {
        suma += parseInt(digitos[i], 10) * pesos[i];
    }
    const resto = suma % 11;
    const verificadorEsperado = resto === 0 ? 0 : resto === 1 ? 9 : 11 - resto;
    const valido = verificadorEsperado === parseInt(digitos[10], 10);
    const formateado = `${digitos.slice(0, 2)}-${digitos.slice(2, 10)}-${digitos.slice(10)}`;
    return { cuit: formateado, cuitValido: valido };
}

function armarAsientoYBalanceo(datos) {
    const asiento = [];
    const esFacturaA = /factura\s*a/i.test(datos.tipoComprobante);

    if (esFacturaA && datos.iva > 0) {
        if (datos.netoGravado > 0) {
            asiento.push({ cuenta: "Compras / Gastos", debe: datos.netoGravado, haber: 0 });
        }
        asiento.push({ cuenta: "IVA Crédito Fiscal", debe: datos.iva, haber: 0 });
        if (datos.otrosTributos > 0) {
            asiento.push({ cuenta: "Percepciones / Otros Tributos", debe: datos.otrosTributos, haber: 0 });
        }
    } else if (datos.total > 0) {
        asiento.push({ cuenta: "Gastos Generales / Compras", debe: datos.total, haber: 0 });
    }

    if (datos.total > 0) {
        asiento.push({ cuenta: "Proveedores / Caja", debe: 0, haber: datos.total });
    }

    const totalDebe = Math.round(asiento.reduce((acc, a) => acc + (a.debe || 0), 0) * 100) / 100;
    const totalHaber = Math.round(asiento.reduce((acc, a) => acc + (a.haber || 0), 0) * 100) / 100;
    const diferencia = Math.round((totalDebe - totalHaber) * 100) / 100;

    return {
        asiento,
        balanceo: {
            totalDebe,
            totalHaber,
            diferencia,
            balanceado: Math.abs(diferencia) < 0.01 && totalDebe > 0
        }
    };
}

export async function onRequestPost(context) {
    try {
        if (!context.env.AI) {
            return new Response(
                JSON.stringify({ error: "Falta vincular Workers AI en Cloudflare (Settings -> Bindings -> Variable name: AI)." }),
                { status: 500, headers: { "Content-Type": "application/json" } }
            );
        }

        const { imageBase64, mimeType } = await context.request.json();
        const dataUri = `data:${mimeType || 'image/jpeg'};base64,${imageBase64}`;

        const prompt = `Extraé únicamente los datos de esta factura o ticket argentino. Completá estas 9 líneas exactas sin agregar explicaciones:

RAZON_SOCIAL: [Nombre de la empresa emisora]
CUIT: [11 dígitos del CUIT del emisor]
TIPO: [Factura A / Factura B / Factura C / Ticket]
NUMERO: [Punto de venta y número completo, formato 00001-00012345]
FECHA: [DD/MM/AAAA]
NETO: [Importe Subtotal o Neto Gravado, solo número]
IVA: [Importe de IVA, solo número, 0 si no discrimina]
OTROS: [Importe de Percepciones u Otros Tributos, solo número, 0 si no hay]
TOTAL: [Importe Total final, solo número]`;

        const aiResponse = await context.env.AI.run("@cf/meta/llama-3.2-11b-vision-instruct", {
            messages: [
                {
                    role: "user",
                    content: [
                        { type: "text", text: prompt },
                        { type: "image_url", image_url: { url: dataUri } }
                    ]
                }
            ],
            temperature: 0.1,
            max_tokens: 512
        });

        const rawText = String(aiResponse?.response || aiResponse?.choices?.[0]?.message?.content || "");

        const resultado = {
            razonSocial: "No detectado",
            cuit: "No detectado",
            cuitValido: false,
            tipoComprobante: "Comprobante",
            numeroComprobante: "",
            fecha: "-",
            netoGravado: 0,
            iva: 0,
            otrosTributos: 0,
            total: 0,
            asientoSugerido: [],
            balanceo: { totalDebe: 0, totalHaber: 0, diferencia: 0, balanceado: false }
        };

        for (const linea of rawText.split("\n")) {
            const limpia = linea.replace(/\*\*/g, "").trim();
            if (!limpia.includes(":")) continue;

            const idx = limpia.indexOf(":");
            const clave = limpia.slice(0, idx).trim().toUpperCase();
            const valor = limpia.slice(idx + 1).trim();

            if (clave.includes("RAZON")) resultado.razonSocial = valor;
            else if (clave === "CUIT") {
                const { cuit, cuitValido } = validarYFormatearCuit(valor);
                resultado.cuit = cuit;
                resultado.cuitValido = cuitValido;
            }
            else if (clave === "TIPO") resultado.tipoComprobante = valor;
            else if (clave.includes("NUMERO") || clave.includes("NÚMERO")) resultado.numeroComprobante = valor;
            else if (clave === "FECHA") resultado.fecha = valor;
            else if (clave === "NETO") resultado.netoGravado = parsearNumero(valor);
            else if (clave === "IVA") resultado.iva = parsearNumero(valor);
            else if (clave === "OTROS") resultado.otrosTributos = parsearNumero(valor);
            else if (clave === "TOTAL") resultado.total = parsearNumero(valor);
        }

        // Si faltó el Neto pero tenemos Total, lo calculamos por diferencia
        if (resultado.netoGravado === 0 && resultado.total > 0) {
            const calculado = resultado.total - resultado.iva - resultado.otrosTributos;
            resultado.netoGravado = calculado > 0 ? Math.round(calculado * 100) / 100 : resultado.total;
        }

        // Armamos el asiento y calculamos sumas iguales (balanceo)
        const { asiento, balanceo } = armarAsientoYBalanceo(resultado);
        resultado.asientoSugerido = asiento;
        resultado.balanceo = balanceo;

        return new Response(JSON.stringify(resultado), {
            headers: { "Content-Type": "application/json" }
        });

    } catch (error) {
        return new Response(
            JSON.stringify({ error: "Error en Workers AI: " + error.message }),
            { status: 500, headers: { "Content-Type": "application/json" } }
        );
    }
}