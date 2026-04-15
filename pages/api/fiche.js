import Anthropic from '@anthropic-ai/sdk'

const anthropic = new Anthropic({ apiKey: process.env.ANTHROPIC_API_KEY })

export default async function handler(req, res) {
  if (req.method !== 'POST') return res.status(405).end()
  const { nom } = req.body
  if (!nom) return res.status(400).json({ error: 'Nom manquant' })

  try {
    const response = await anthropic.messages.create({
      model: 'claude-sonnet-4-20250514',
      max_tokens: 800,
      messages: [{
        role: 'user',
        content: `Génère une fiche technique concise pour un appel d'offre plomberie/sanitaire BTP France : "${nom}".
Inclure : caractéristiques principales, normes NF applicables, points d'attention à la pose.
Format clair, 150 mots max.`
      }]
    })
    const text = response.content.find(b => b.type === 'text')?.text || ''
    return res.status(200).json({ fiche: text })
  } catch (err) {
    return res.status(500).json({ error: err.message })
  }
}
