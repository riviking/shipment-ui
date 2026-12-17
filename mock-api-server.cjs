const http = require('http')

let shipments = [
  { id: '67a100000000000000000001', senderName: 'Sandip Perera', receiverName: 'Navod Gunasinghe', destination: 'Colombo', status: 'PENDING' },
  { id: '67a100000000000000000002', senderName: 'Amara Senarath', receiverName: 'Dilini Fernando', destination: 'Singapore', status: 'IN_TRANSIT' },
  { id: '67a100000000000000000003', senderName: 'Ruwan Jayasuriya', receiverName: 'Kasun Silva', destination: 'Dubai', status: 'DELIVERED' },
]

const server = http.createServer((req, res) => {
  res.setHeader('Access-Control-Allow-Origin', 'http://localhost:3000')
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type')
  res.setHeader('Access-Control-Allow-Methods', 'GET,POST,PUT,DELETE,OPTIONS')
  res.setHeader('Content-Type', 'application/json')

  if (req.method === 'OPTIONS') {
    res.writeHead(204)
    res.end()
    return
  }

  const url = new URL(req.url, 'http://localhost:8080')
  const parts = url.pathname.split('/').filter(Boolean)
  const id = parts[2]

  let body = ''
  req.on('data', (chunk) => { body += chunk })
  req.on('end', () => {
    if (url.pathname === '/api/shipments' && req.method === 'GET') {
      res.end(JSON.stringify(shipments))
      return
    }
    if (url.pathname === '/api/shipments' && req.method === 'POST') {
      const data = JSON.parse(body || '{}')
      const shipment = { id: `67a10000000000000000000${shipments.length + 1}`, ...data }
      shipments.push(shipment)
      res.writeHead(201)
      res.end(JSON.stringify(shipment))
      return
    }
    if (parts.length === 3 && req.method === 'GET') {
      const shipment = shipments.find((item) => item.id === id)
      if (!shipment) { res.writeHead(404); res.end(); return }
      res.end(JSON.stringify(shipment))
      return
    }
    if (parts.length === 3 && req.method === 'PUT') {
      const data = JSON.parse(body || '{}')
      const index = shipments.findIndex((item) => item.id === id)
      if (index === -1) { res.writeHead(404); res.end(); return }
      shipments[index] = { ...shipments[index], ...data }
      res.end(JSON.stringify(shipments[index]))
      return
    }
    if (parts.length === 3 && req.method === 'DELETE') {
      const index = shipments.findIndex((item) => item.id === id)
      if (index === -1) { res.writeHead(404); res.end(); return }
      shipments.splice(index, 1)
      res.writeHead(204)
      res.end()
      return
    }
    res.writeHead(404)
    res.end()
  })
})

server.listen(8080, '127.0.0.1', () => {
  console.log('Mock shipment API listening on http://127.0.0.1:8080')
})
