# Declarative importer

Use `defineImporter` to declare column aliases, formula handling, row validation and duplicate
classification once, then reuse the `CsvImporter` across preview, apply and template endpoints.

```ts
import vine from '@vinejs/vine'
import { defineImporter } from '@kevinjohn/adonisjs-simple-spreadsheet'

export const clientsImporter = defineImporter({
  columns: {
    name: { required: true, aliases: ['Company Name'], example: 'Acme Ltd' },
    phone: { formulaHandling: 'allow', example: '+44 20 7946 0000' },
    email: { required: true, aliases: ['Contact Email'], example: 'ops@acme.example' },
  },
  rowValidator: vine.create(
    vine.object({
      name: vine.string().trim().minLength(1),
      phone: vine.string().trim().optional(),
      email: vine.string().trim().email(),
    })
  ),
  classify(validated, existingEmails: Set<string>) {
    if (existingEmails.has(validated.email.toLowerCase())) {
      return { kind: 'skip', reason: 'Already exists.' }
    }
    return { kind: 'create', value: validated }
  },
})
```
