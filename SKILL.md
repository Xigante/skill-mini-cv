---
name: mini-cv
description: Gera o "Mini CV" / "Resumo Profissional" da Flow Executive Finders a partir de um ou mais PDFs de perfil do LinkedIn. Use SEMPRE que o usuário pedir para "criar mini cv", "gerar resumo profissional", "fazer apresentação do candidato", "montar profile da Flow", "transformar esse LinkedIn em mini cv" — ou anexar um ou mais PDFs do LinkedIn (Profile.pdf, Profile (1).pdf, etc.) com a intenção de produzir o resumo no template Flow. Aciona inclusive quando o usuário só diz "monta o mini cv do fulano" ou anexa PDFs sem dar mais contexto. O output é um único PDF ou PPTX seguindo fielmente o layout Flow (foto circular + nome + ícone LinkedIn no topo, logo Flow no canto, "Formação Acadêmica" e "Experiência Profissional" em duas colunas).
---

# Mini CV — Flow Executive Finders

Gera o "Resumo Profissional" da Flow no template oficial: uma pessoa por página/slide em paisagem, com header (foto, nome, LinkedIn, logo Flow), seção de Formação Acadêmica e seção de Experiência Profissional em duas colunas.

## O fluxo

1. **Identifique os inputs** — um ou mais PDFs de perfil do LinkedIn (formato "Profile.pdf" exportado do LinkedIn, com seções Experience/Experiência e Education/Formação).
2. **Pergunte ao usuário** (usando AskUserQuestion, todas de uma vez):
   - **Formato**: PDF ou PPTX?
   - **Agrupamento**: arquivo único consolidado (uma pessoa por página) ou um arquivo por pessoa?
   - **Logo Flow**: caminho do PNG/JPG do logo (opcional — a skill já vem com `assets/flow_logo.png` extraído do Resumo Profissional original, então pode pular esta pergunta se o usuário não tiver um arquivo próprio).
   - **Fotos**: para cada pessoa, caminho da foto (PNG/JPG). Se não tiver, vai com avatar cinza placeholder com as iniciais.
3. **Parseie cada LinkedIn PDF** — use `Read` para abrir o PDF, depois extraia mentalmente:
   - Nome completo (primeira linha de texto grande)
   - **URL do LinkedIn** (na seção "Contato"/"Contact" do PDF — algo como `www.linkedin.com/in/usuario` ou `https://linkedin.com/in/usuario`). Esta URL vira o link clicável no ícone do LinkedIn de cada Mini CV.
   - Para cada empresa em "Experience"/"Experiência": nome da empresa, range de anos da empresa (ex: "2013 - Atual"), e cada cargo dentro dela com seu range de anos
   - Para cada item em "Education"/"Formação": tipo de formação (MBA, Graduação, Pós-Graduação, Mestrado, Curso Extracurricular), curso/área, instituição, range de anos
4. **Monte um JSON** com a estrutura abaixo e salve em `/tmp/mini_cv_data.json` (ou na sua pasta de outputs).
5. **Rode o script** apropriado: `scripts/generate_pdf.py` ou `scripts/generate_pptx.py`.
6. **Apresente o arquivo final** ao usuário via `present_files`.

## Formato do JSON

```json
{
  "logo_path": "/caminho/para/flow_logo.png",
  "people": [
    {
      "name": "Marcelo Maia",
      "photo_path": "/caminho/para/foto.jpg",
      "linkedin_url": "www.linkedin.com/in/nome-sobrenome-1a2b3c4d",
      "education": [
        {"degree": "MBA", "course": null, "institution": "Insper", "years": "2012 - 2013"},
        {"degree": "Pós-Graduação", "course": "Business Administration", "institution": "Insper", "years": "2006 - 2008"},
        {"degree": "Graduação", "course": "Engenharia Elétrica", "institution": "Universidade Estadual de Campinas", "years": "2001 - 2005"}
      ],
      "experience": [
        {
          "company": "Petz",
          "years": "2013 - Atual",
          "positions": [
            {"title": "VP Digital, Marketing, IT and Supply Chain at Petz", "years": "2023 - Atual"},
            {"title": "VP Digital, IT and Supply Chain", "years": "2022 - 2023"}
          ]
        }
      ]
    }
  ]
}
```

### Regras de formatação do conteúdo

- **Não inclua** descrições de cargo, resumo, idiomas, skills, contato — só nome, formação e experiência (igual ao exemplo).
- **Education**: o label visual é "`{degree} - {course} - {institution}`" quando há curso, ou "`{degree} - {institution}`" quando o degree já é específico (ex: MBA). Mantenha o style: bold em tudo antes da data, dates entre parênteses em regular.
- **Experience**: nome da empresa em bold com `(years)` ao lado, depois cada position como bullet abaixo no formato "`{title} ({years})`" em regular. NÃO inclua descrições de cargo.
- **Anos**: use sempre o formato curto "YYYY - YYYY" ou "YYYY - Atual". Converta "Present" → "Atual", "January 2023 - Present" → "2023 - Atual", "March 2006 - December 2009" → "2006 - 2009".
- **Range da empresa**: pegue o ano mais antigo de início e o mais recente de fim entre todos os cargos da empresa. Se algum cargo for "Atual", o range da empresa termina em "Atual".
- **Ordem**: formações da mais recente para a mais antiga; experiências da mais recente para a mais antiga; dentro de cada empresa, cargos do mais recente para o mais antigo.
- **LinkedIn URL**: extraia da seção "Contato" do PDF do LinkedIn. Se não houver, deixe `linkedin_url` vazio (a skill renderiza o ícone sem link).
- **Agrupe cargos** que estão na mesma empresa (LinkedIn às vezes lista a empresa duas vezes; consolide).

## Por que pedir foto e logo a cada execução

O LinkedIn PDF não traz a foto extraível de forma confiável e o template é da Flow — então essas duas peças sempre vêm de fora. Sempre pergunte, mesmo que pareça óbvio. Aceite caminhos absolutos ou só os nomes dos arquivos se estiverem na pasta de uploads.

## Rodando os scripts

```bash
# PDF (arquivo único consolidado, uma pessoa por página + página final só com logo)
python3 scripts/generate_pdf.py --data /tmp/mini_cv_data.json --output "/caminho/de/saida/Resumo Profissional.pdf"

# PDF (um por pessoa)
python3 scripts/generate_pdf.py --data /tmp/mini_cv_data.json --output-dir "/caminho/de/saida" --split

# PPTX (mesmas opções)
python3 scripts/generate_pptx.py --data /tmp/mini_cv_data.json --output "/caminho/de/saida/Resumo Profissional.pptx"
python3 scripts/generate_pptx.py --data /tmp/mini_cv_data.json --output-dir "/caminho/de/saida" --split
```

Os scripts cuidam de toda a parte visual:

- Página 900x600pt landscape (mesmas medidas do template oficial `Mini CV PPT.pptx`)
- Fonte **Fira Sans** (Bold 15pt para nome, Bold 10.5pt para títulos de seção, 9pt para body)
- Cores cinza #666666 (texto), #d1d1d1 (réguas), bullets 4.5pt cinza
- Ícone LinkedIn real (PNG extraído do template, em `assets/linkedin_icon.png`)
- Logo Flow real (PNG extraído do template, em `assets/flow_logo.png`)
- Layout em duas colunas para Experiência, com a regra de split "encher esquerda até 50% das linhas" igual ao Resumo Profissional original

Você não precisa se preocupar com layout — só com os dados.

> **Fontes:** Para que o Fira Sans renderize corretamente no PowerPoint, a fonte precisa estar instalada na máquina do usuário. Se ela não estiver, o PowerPoint substitui por uma fonte equivalente. O PDF gerado no sandbox da Cowork pode cair em um fallback (Open Sans / system sans-serif) se o ambiente não tiver Fira Sans, mas o `font-family` está declarado para que, ao abrir/converter localmente, use Fira Sans.

## Quando o usuário quiser ajustes

- **"Quero incluir resumo/idiomas/skills"** → o template padrão é fiel ao exemplo Flow e não tem esses campos. Se o usuário insistir, ofereça mas avise que vai sair do template padrão.
- **"Mudar a foto/logo depois"** → é só rodar de novo apontando para os arquivos novos.
- **"Adicionar mais uma pessoa"** → adicione no JSON e rode de novo.
