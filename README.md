# Cobrança WhatsApp · Di Solle

Tela do financeiro para o fluxo de cobrança no n8n.

- **Acompanhamento**: contatos chamados, enviados, telefones errados (corrige no CIGAM e reenvia), boletos faltando.
- **Enviar boletos**: arraste PDFs avulsos ou em lote; a página separa por boleto, nomeia pelo nº do documento e envia ao Google Drive (com opção *Prorrogado*).

## Como funciona

```
Tela (GitHub Pages) ──► Apps Script (planilha "Cobrança WhatsApp" + pasta do Drive) ◄── n8n (PC di-mkt01)
                                                                                         │
                                                                     SQL Server (CIGAM) ◄┤► Evolution API (WhatsApp)
```

- A tela grava pedidos (corrigir telefone / reenviar) e boletos via Apps Script.
- O n8n busca os pedidos a cada 20 s, grava o telefone no `GEEMPRES.Fone`, reenvia pelo WhatsApp e devolve o resultado.
- O disparo diário (9h, dias úteis) também grava o histórico na planilha.

`apps-script/Codigo.gs` é o código da planilha. O token real **não** fica neste repositório.
