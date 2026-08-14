# Mini-CV (PPTX/PDF)

Claude Skill desenvolvida por **Pedro Rocha**.

## O que faz

Gera o "Mini CV" / "Resumo Profissional" da Flow Executive Finders a partir de um ou mais PDFs de perfil do LinkedIn. Use SEMPRE que o usuário pedir para "criar mini cv", "gerar resumo profissional", "fazer apresentação do candidato", "montar profile da Flow", "transformar esse LinkedIn em mini cv" — ou anexar um ou mais PDFs do LinkedIn (Profile.pdf, Profile (1).pdf, etc.) com a intenção de produzir o resumo no template Flow. Aciona inclusive quando o usuário só diz "monta o mini cv do fulano" ou anexa PDFs sem dar mais contexto. O output é um único PDF ou PPTX seguindo fielmente o layout Flow (foto circular + nome + ícone LinkedIn no topo, logo Flow no canto, "Formação Acadêmica" e…

## Como usar

1. Baixe este repositório como `.zip` (ou clone).
2. Compacte a pasta contendo `SKILL.md` na raiz.
3. No Claude, vá em **Settings → Capabilities → Skills** e faça o upload.

A skill é ativada automaticamente quando o pedido casa com a descrição acima, ou chamando `/mini-cv`.

## Estrutura

- `SKILL.md`
- `assets/linkedin_icon.png`
- `scripts/generate_pdf.py`
- `scripts/generate_pptx.py`

## Sobre esta versão pública

E-mails, nomes de pessoas e identificadores internos foram substituídos por equivalentes fictícios (`@suaempresa.com`). Ativos de marca proprietários (logos, fontes licenciadas, templates `.docx`/`.pptx`) foram removidos — substitua pelos seus antes de usar.

## Licença

MIT — veja `LICENSE`.
