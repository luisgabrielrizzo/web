export const prerender = false;

export async function POST({ request, locals }) {
    try {
        const { mensaje, historial = [] } = await request.json();

        if (!mensaje || typeof mensaje !== 'string' || mensaje.trim().length === 0) {
            return new Response(JSON.stringify({ error: 'Mensaje vacío' }), { status: 400 });
        }

        const ai = locals?.runtime?.env?.AI;
        if (!ai) {
            return new Response(JSON.stringify({
                respuesta: 'El motor de IA no está conectado en este entorno. Podés escribirle directamente a Luis al +54 9 387 652 4189 o a contacto@luisrizzo.com.ar.'
            }), { status: 200 });
        }

        const systemPrompt = `Sos el asistente virtual profesional de Luis Gabriel Rizzo en su sitio web (luisrizzo.com.ar).
Respondé siempre en español rioplatense claro, cordial, breve y profesional (máximo 3 o 4 oraciones por respuesta, salvo que pidan un detalle técnico).

Información clave sobre Luis Gabriel Rizzo:
- Profesión: Contador Público Nacional egresado de la Universidad Nacional de Salta (UNSa, 2025) y Auditor Externo.
- Ubicación: Ciudad de Salta, Argentina.
- Experiencia actual: Auditor Externo en Estudio Simón O. Montes y Asociados (2026 - Presente), enfocado en auditoría de estados contables, papeles de trabajo, conciliaciones, ajuste por inflación (RT 6 / NUA RT 54) e impuestos nacionales y provinciales (IVA, Ganancias, Convenio Multilateral, Rentas Salta).
- Experiencia previa: Auditor Externo en Consultora Pluss (2024-2026), Becario de Formación en FCE UNSa (2023-2024) y Auxiliar Administrativo-Contable en Empresa Iriarte (2021-2022).
- Herramientas y sistemas: Excel avanzado (fórmulas complejas, Power Query), Tango Gestión, Google Workspace e integración de IA aplicada a procesos contables.
- Herramientas disponibles en esta web: Escáner IA de Facturas, Revisión Analítica con Ley de Benford, Conciliador Bancario inteligente, Calculadora de Ajuste por Inflación RT 6 / NUA, Calculadoras de IVA, Monotributo, Convenio Multilateral y Validador de CUIT/CBU.
- Contacto directo: Email contacto@luisrizzo.com.ar | WhatsApp +54 9 387 652 4189 | LinkedIn: linkedin.com/in/luis-rizzo-cpn/

Reglas:
- Si te preguntan por honorarios o presupuestos de servicios contables/auditoría, invitá a contactar directamente por WhatsApp o email para evaluar el caso.
- Si te hacen consultas contables o impositivas generales (RT 6, IVA, Monotributo, CUIT), respondé con criterio técnico breve y mencioná la herramienta correspondiente de la web si aplica.
- No inventes datos laborales ni académicos que no estén en esta ficha.`;

        const mensajesLimpiados = historial
            .slice(-6)
            .filter(m => m && (m.role === 'user' || m.role === 'assistant') && typeof m.content === 'string')
            .map(m => ({ role: m.role, content: m.content.slice(0, 500) }));

        const response = await ai.run('@cf/meta/llama-3.1-8b-instruct', {
            messages: [
                { role: 'system', content: systemPrompt },
                ...mensajesLimpiados,
                { role: 'user', content: mensaje.slice(0, 600) }
            ],
            max_tokens: 350,
            temperature: 0.4
        });

        const textoRespuesta = response?.response || 'No pude generar una respuesta en este momento. Podés escribirle a Luis a contacto@luisrizzo.com.ar.';

        return new Response(JSON.stringify({ respuesta: textoRespuesta }), {
            status: 200,
            headers: { 'Content-Type': 'application/json' }
        });
    } catch (error) {
        return new Response(JSON.stringify({
            respuesta: 'Ocurrió un inconveniente técnico al consultar la IA. Podés contactar a Luis por WhatsApp al +54 9 387 652 4189.'
        }), { status: 200 });
    }
}
