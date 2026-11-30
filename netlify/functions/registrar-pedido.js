exports.handler = async function (event) {
  if (event.httpMethod !== 'POST') {
    return respond(405, { ok: false, message: 'Método no permitido.' });
  }

  const scriptUrl = process.env.APPS_SCRIPT_URL;
  const secret = process.env.APPS_SCRIPT_SECRET;
  if (!scriptUrl || !secret) {
    return respond(503, { ok: false, message: 'El registro de pedidos todavía no está configurado.' });
  }

  let order;
  try {
    order = JSON.parse(event.body || '{}');
  } catch (error) {
    return respond(400, { ok: false, message: 'Los datos del pedido no tienen un formato válido.' });
  }

  const allowedFields = [
    'folio', 'name', 'phone', 'quantity', 'delivery', 'payment',
    'notes', 'redeem', 'privacyAccepted'
  ];
  const payload = {};
  allowedFields.forEach(function (field) {
    payload[field] = order[field];
  });
  payload.secret = secret;

  try {
    const upstream = await fetch(scriptUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
      redirect: 'follow'
    });
    const result = await upstream.json();
    return respond(result.ok ? 200 : 400, result);
  } catch (error) {
    return respond(502, {
      ok: false,
      message: 'No se pudo contactar el registro de pedidos. Intenta de nuevo más tarde.'
    });
  }
};

function respond(statusCode, body) {
  return {
    statusCode: statusCode,
    headers: {
      'Content-Type': 'application/json; charset=utf-8',
      'Cache-Control': 'no-store'
    },
    body: JSON.stringify(body)
  };
}
