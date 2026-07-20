# Aplicativo Laudo de Avaliação — Santos Engenharia

Aplicativo de página única para montar o **Laudo de Avaliação de imóvel** preenchendo
as informações **seção por seção** e gerando o arquivo **Word (.docx)**. Dois formatos:

- **Judicial** — padrão pericial (perito nomeado): capa com vara/comarca, sumário,
  quadro-resumo, seções I a X em romanos, quesitos, declarações — NBR 14653 / CPC 473.
- **Extrajudicial** — reproduz o modelo real da Santos Engenharia (ex.:
  GALPÃO-VOT-105-R00): página RESUMO em tabelas, seções 1 a 11 (Times New Roman,
  títulos sublinhados), campo de arbítrio, custo de reedição (CUB/BDI/VEIU),
  conclusão (AT + AB) × FC e Anexos I a V.

## Como usar (sem instalar nada)

1. Baixe o arquivo **`dist/LaudoSantosEngenharia.html`**.
2. Dê dois cliques nele — abre em qualquer navegador (Chrome, Edge...), sem internet.
3. Preencha as seções pelo menu lateral. Tudo é **salvo automaticamente** no navegador.
4. Na seção **"Gerar o Laudo (.docx)"**, confira as pendências e clique em
   **Gerar arquivo Word** — o .docx baixa pronto para abrir no Word.
5. No Word: clique no Sumário e pressione **F9** para atualizar os campos, e insira
   logo e marca d'água manualmente (como de costume).

## As seções do aplicativo

| Seção | O que vai nela |
|---|---|
| Capa e Identificação | Modo judicial/extrajudicial, processo ou solicitante, imóvel, assinatura |
| Considerações Preliminares | Antecedentes da lide (judicial) — resumo neutro do processo |
| Da Vistoria | Data, hora, acompanhantes, ciência das partes, constatações |
| Documentos Analisados | DOC 01, DOC 02... com origem e fls./ID |
| Região e Imóvel | Contextualização, infraestrutura, polos, áreas, descrição, ônus |
| Registro Fotográfico | Upload das fotos com legenda descritiva (FOTO 1, 2...) |
| Pesquisa e Amostra | Elementos comparáveis com informante, contato e fonte |
| SisDEA e Resultado | Função estimativa literal, R², IC 80 %, valores (com extenso automático) |
| Benfeitorias | Só para método evolutivo (CUB + Ross-Heidecke) |
| Especificação NBR | Tabela de fundamentação — pontua e enquadra o grau sozinho |
| Quesitos | Grupos por origem (Juízo/partes), pergunta literal + resposta |
| Conclusões e Anexos | Bullets de síntese e lista de anexos (ART obrigatória) |
| Gerar o Laudo | Checklist de pendências + geração do .docx + backup |

## Backup / trocar de computador

Na seção "Gerar o Laudo": **Exportar dados (.json)** salva todo o trabalho
(fotos incluídas) num arquivo; **Importar dados** restaura em qualquer máquina.

## Para desenvolvedores

```bash
npm install        # dependências (docx, esbuild)
npm test           # gera test/laudo-exemplo.docx (judicial) e valida o pacote
npm run test:extra # gera test/laudo-exemplo-extra.docx (padrão extrajudicial real)
npm run build      # empacota tudo em dist/LaudoSantosEngenharia.html
```

- `src/laudo.js` — gerador judicial (layout pericial, textos-padrão, tabelas NBR)
- `src/laudo-extra.js` — gerador extrajudicial (modelo real RESUMO → 11 seções → Anexos)
- `src/app.js` — interface por seções, salvamento automático, validação
- `src/index.html` — casca visual (cores Santos Engenharia)
