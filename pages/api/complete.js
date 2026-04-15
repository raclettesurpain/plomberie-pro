import Anthropic from '@anthropic-ai/sdk'
import formidable from 'formidable'
import fs from 'fs'

export const config = { api: { bodyParser: false } }

const anthropic = new Anthropic({ apiKey: process.env.ANTHROPIC_API_KEY })

export default async function handler(req, res) {
  if (req.method !== 'POST') return res.status(405).end()

  try {
    const form = formidable({ maxFileSize: 20 * 1024 * 1024 })
    const [fields, files] = await form.parse(req)

    const lignesStr = fields.lignes?.[0] || ''
    const catalogue = fields.catalogue?.[0] || ''
    const batchStart = parseInt(fields.batchStart?.[0] || '0')

    // Construire le message
    const userText = `CATALOGUE:\n${catalogue}\n\nLIGNES DPGF (index|désignation|unité|qté|pu — ?=manquant):\n${lignesStr}\n\nComplète toutes les lignes. JSON uniquement.`

    const messages = []

    // Ajouter le CCTP si présent (seulement premier lot)
    if (files.cctp && batchStart === 0) {
      const cctpFile = Array.isArray(files.cctp) ? files.cctp[0] : files.cctp
      const cctpData = fs.readFileSync(cctpFile.filepath)
      const cctpB64 = cctpData.toString('base64')
      messages.push({
        role: 'user',
        content: [
          { type: 'document', source: { type: 'base64', media_type: 'application/pdf', data: cctpB64 } },
          { type: 'text', text: 'CCTP joint pour contexte technique.\n\n' + userText }
        ]
      })
    } else {
      messages.push({ role: 'user', content: userText })
    }

    const response = await anthropic.messages.create({
      model: 'claude-sonnet-4-20250514',
      max_tokens: 4000,
      system: `Expert chiffrage plomberie/CVC France. Complète les lignes DPGF manquantes avec le catalogue fourni.
Réponds UNIQUEMENT en JSON valide, rien d'autre:
{"lignes":[{"idx":0,"unite":"ml","qte":120,"pu":18.50,"confiance":"haute","source":"catalogue"}],"fiches":["WC suspendu"]}
confiance: haute=catalogue exact, moyenne=similaire, basse=estimation.
fiches: liste équipements principaux (premier lot uniquement).`,
      messages
    })

    const text = response.content.find(b => b.type === 'text')?.text || ''
    const jsonMatch = text.match(/\{[\s\S]*\}/)
    if (!jsonMatch) return res.status(500).json({ error: 'Réponse IA invalide', raw: text })

    return res.status(200).json(JSON.parse(jsonMatch[0]))
  } catch (err) {
    console.error(err)
    return res.status(500).json({ error: err.message })
  }
}
