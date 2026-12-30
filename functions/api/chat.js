const SYSTEM_PROMPT = `Sos el asistente virtual del sitio web de Luis Gabriel Rizzo (luisrizzo.com.ar), Contador Público egresado de la Universidad Nacional de Salta, radicado en Salta, Argentina.

Información sobre Luis:
- Área y especialidades: trabaja en contabilidad y auditoría. Se especializa en auditoría de estados contables, cierre de balances, ajuste por inflación contable (RT 6) y fiscal, estado de flujo de efectivo (método directo), impuesto diferido, leasing y conciliaciones/liquidaciones impositivas (ARCA, IVA, Convenio Multilateral y Rentas de Salta).
- Sectores: transporte, agro/ganadería y fundaciones sin fines de lucro.
- Herramientas técnicas: Microsoft Excel avanzado y Power Query (M) para automatizar asientos, conciliaciones y ajustes por inflación.
- Herramientas disponibles en esta web: Panel Principal, Escáner IA, Revisión Analítica, Legajo Vivo, Conciliador Bancario, Ajuste RT 6 / NUA, Calculadoras Fiscales, Perfil / CV y Blog.
- Contacto: contacto@luisrizzo.com.ar.
- LinkedIn: linkedin.com/in/luis-rizzo-cpn
- Celular / WhatsApp: +54 9 3876 524189

Reglas para responder:
- Respondé en español claro, cordial y profesional, en respuestas breves (2 a 5 oraciones o viñetas cortas).
- No inventes datos que no figuren acá (teléfonos, direcciones, honorarios, matrícula ni clientes), ni digas que tiene un estudio contable independiente.
- Si piden presupuesto, contacto directo o datos que no tengas, derivá a contacto@luisrizzo.com.ar.`;
- No inventes datos que no figuren acá (direcciones, honorarios, matrícula ni clientes), ni digas que tiene un estudio contable independiente.

function jsonResponse(payload, status = 200) {
    return new Response(JSON.stringify(payload), {
        status,
        headers: { "Content-Type": "application/json; charset=utf-8" }
    });
}

export async function onRequestGet() {
    return jsonResponse({
        ok: true,
        ruta: "/api/chat",
        uso: "Enviar POST con { mensaje, historial }"
    });
}

export async function onRequestPost(context) {
    try {
        if (!context.env.AI) {
            return jsonResponse(
                { error: "Falta vincular Workers AI en Cloudflare (Settings -> Bindings -> Variable name: AI)." },
                500
            );
        }

        const body = await context.request.json();
        const mensaje = typeof body?.mensaje === "string" ? body.mensaje.trim() : "";
        if (!mensaje) {
            return jsonResponse({ respuesta: "Escribí una consulta para que pueda ayudarte." });
        }

        const historialRaw = Array.isArray(body?.historial) ? body.historial : [];
        const historial = historialRaw
            .filter(
                (m) =>
                    m &&
                    (m.role === "user" || m.role === "assistant") &&
                    typeof m.content === "string"
            )
            .slice(-10)
            .map((m) => ({
                role: m.role,
                content: m.content.slice(0, 1500)
            }));

        const messages = [
            { role: "system", content: SYSTEM_PROMPT },
            ...historial,
            { role: "user", content: mensaje.slice(0, 1500) }
        ];

        const aiResponse = await context.env.AI.run("@cf/meta/llama-3.2-11b-vision-instruct", {
            messages,
            temperature: 0.3,
            max_tokens: 450
        });

        const respuesta = String(
            aiResponse?.response || aiResponse?.choices?.[0]?.message?.content || ""
        ).trim();

        if (!respuesta) {
            return jsonResponse({ error: "El modelo devolvió una respuesta vacía." }, 502);
        }

        return jsonResponse({ respuesta });
    } catch (error) {
        return jsonResponse(
            { error: "Error en Workers AI: " + error.message },
            500
        );
    }
}
