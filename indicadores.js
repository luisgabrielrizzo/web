export async function onRequestGet() {
    try {
        const [dolaresRes, uvaRes] = await Promise.all([
            fetch("https://dolarapi.com/v1/dolares"),
            fetch("https://api.argentinadatos.com/v1/finanzas/indices/uva")
        ]);

        const dolares = dolaresRes.ok ? await dolaresRes.json() : [];
        const uvas = uvaRes.ok ? await uvaRes.json() : [];

        const buscarDolar = (casa) => dolares.find(d => d.casa === casa) || null;
        const ultimoUva = uvas.length > 0 ? uvas[uvas.length - 1] : null;

        const payload = {
            actualizado: new Date().toISOString(),
            dolares: {
                oficial: buscarDolar("oficial"),
                blue: buscarDolar("blue"),
                mep: buscarDolar("bolsa"),
                ccl: buscarDolar("contadoconliqui")
            },
            uva: ultimoUva
        };

        return new Response(JSON.stringify(payload), {
            headers: {
                "Content-Type": "application/json",
                "Cache-Control": "public, max-age=900"
            }
        });
    } catch (error) {
        return new Response(
            JSON.stringify({ error: "No se pudieron obtener los indicadores: " + error.message }),
            { status: 500, headers: { "Content-Type": "application/json" } }
        );
    }
}