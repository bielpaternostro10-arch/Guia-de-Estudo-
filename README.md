onst {
  Document, Packer, Paragraph, TextRun, HeadingLevel,
  AlignmentType, LevelFormat, BorderStyle
} = require('docx');
const fs = require('fs');

const accentBlue = "1F4E79";
const lightBlue = "2E75B6";
const darkText = "1A1A1A";

function h1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    children: [new TextRun({ text, bold: true, color: accentBlue, size: 36 })],
    spacing: { before: 400, after: 160 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: lightBlue, space: 1 } }
  });
}

function h2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    children: [new TextRun({ text, bold: true, color: lightBlue, size: 28 })],
    spacing: { before: 280, after: 100 }
  });
}

function h3(text) {
  return new Paragraph({
    children: [new TextRun({ text, bold: true, color: "444444", size: 24 })],
    spacing: { before: 200, after: 80 }
  });
}

function body(text) {
  return new Paragraph({
    children: [new TextRun({ text, color: darkText, size: 22 })],
    spacing: { before: 60, after: 60 }
  });
}

function bullet(text) {
  return new Paragraph({
    numbering: { reference: "bullets", level: 0 },
    children: [new TextRun({ text, color: darkText, size: 22 })],
    spacing: { before: 40, after: 40 }
  });
}

function italicNote(text) {
  return new Paragraph({
    children: [new TextRun({ text, italics: true, color: "555555", size: 20 })],
    spacing: { before: 60, after: 60 }
  });
}

function quote(text) {
  return new Paragraph({
    children: [new TextRun({ text: "${text}", italics: true, color: lightBlue, size: 22 })],
    indent: { left: 720 },
    spacing: { before: 80, after: 80 }
  });
}

function spacer() {
  return new Paragraph({ children: [new TextRun("")], spacing: { before: 80, after: 80 } });
}

const doc = new Document({
  numbering: {
    config: [
      {
        reference: "bullets",
        levels: [{
          level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } }
        }]
      },
      {
        reference: "numbers",
        levels: [{
          level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } }
        }]
      }
    ]
  },
  styles: {
    default: { document: { run: { font: "Arial", size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 36, bold: true, font: "Arial", color: accentBlue },
        paragraph: { spacing: { before: 400, after: 160 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 28, bold: true, font: "Arial", color: lightBlue },
        paragraph: { spacing: { before: 280, after: 100 }, outlineLevel: 1 } }
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 11906, height: 16838 },
        margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
      }
    },
    children: [

      // CAPA
      new Paragraph({
        children: [new TextRun({ text: "Engenharia de Prompt", bold: true, size: 56, color: accentBlue })],
        alignment: AlignmentType.CENTER,
        spacing: { before: 1200, after: 200 }
      }),
      new Paragraph({
        children: [new TextRun({ text: "Guia Completo de Técnicas e Estratégias para IA", size: 28, color: "666666" })],
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 80 }
      }),
      new Paragraph({
        children: [new TextRun({ text: "Baseado em anotações de estudo — 2026", size: 22, italics: true, color: "999999" })],
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 1200 }
      }),

      // ─────────────────────────────────────────────
      // 1. FUNDAMENTOS
      // ─────────────────────────────────────────────
      h1("1. Fundamentos da Engenharia de Prompt"),

      h2("1.1 O que é Engenharia de Prompt?"),
      body("Engenharia de Prompt é a ciência empírica de planejar, criar e refinar prompts para obter as melhores respostas dos modelos de linguagem (LLMs). É a habilidade que 'destrava' todas as outras."),
      spacer(),

      h2("1.2 Estrutura Básica — P.R.O.M.P.T."),
      body("Cada letra representa um componente essencial de um prompt bem estruturado:"),
      bullet("P — Persona: Quem você quer que a IA seja"),
      bullet("R — Roteiro: O que você quer que ela faça"),
      bullet("O — Objetivo: O resultado desejado"),
      bullet("M — Modelo: O formato/estilo da resposta"),
      bullet("P — Panorama: O contexto/cenário"),
      bullet("T — Tentativa: Exemplos e referências"),
      spacer(),

      h2("1.3 Prompt do Sistema"),
      body("O Prompt do Sistema é a mensagem onde você define como o sistema deve se comportar — é a 'configuração mestre' da IA. Pode incluir:"),
      bullet("Instruções e objetivos da tarefa"),
      bullet("Traços de personalidade e tom"),
      bullet("Informações contextuais para a entrada do usuário"),
      bullet("Restrições de criatividade e orientação de estilo"),
      bullet("Conhecimento externo, dados ou material de referência"),
      bullet("Regras, diretrizes e proibições"),
      bullet("Padrões e requisitos de verificação de saída"),
      spacer(),

      // ─────────────────────────────────────────────
      // 2. TÉCNICAS BÁSICAS
      // ─────────────────────────────────────────────
      h1("2. Técnicas Básicas"),

      h2("2.1 Zero-Shot"),
      body("Um modelo de prompt sem referência — 'uma ordem simples no prompt'. É o ponto de partida: enviar uma instrução direta sem fornecer exemplos."),
      italicNote("Exemplo: 'Explique o que é aprendizado de máquina.'"),
      spacer(),

      h2("2.2 Few-Shot"),
      body("Método com mais de um exemplo. O prompt é fortalecido com exemplos práticos (keywords) que contextualizam melhor a tarefa — como mostrar ao modelo alguns cartões-exemplo antes de pedir que ele resolva novos casos."),
      italicNote("Estrutura: Prompt + {Keywords} → (Ajuda a trabalhar com grandes componentes)"),
      spacer(),

      h2("2.3 Prompt Maiêutico"),
      body("Baseado no método socrático: pedir à IA que justifique sua resposta. Ao fazer isso, a IA procura identificar os erros que está cometendo, melhorando a resposta por conta própria."),
      quote("Ideia: Justifique sua resposta."),
      spacer(),

      // ─────────────────────────────────────────────
      // 3. TÉCNICAS AVANÇADAS
      // ─────────────────────────────────────────────
      h1("3. Técnicas Avançadas"),

      h2("3.1 Cadeia de Pensamento (Chain of Thought)"),
      body("Fazer a IA criar um processo de raciocínio passo a passo, raciocinando de como você quer que o modelo pense para chegar a um bom resultado."),
      h3("Zero-Shot com Cadeia de Pensamento"),
      body("Fazer o modelo inferir um pensamento de como você quer que ele raciocine. A escolha do modelo certo faz muita diferença — use exemplos para alcançar o resultado final desejado."),
      h3("Cadeia de Pensamento Construtiva"),
      body("Criar um passo a passo de cadeia de pensamento quando você tem um Problema Lógico maior. Modelos pensam explicitamente para resolver melhor o problema."),
      body("Regra de ouro: pensar da melhor forma para resolver o problema. Para um prompt de uma forma separada, ajuda melhor a IA a raciocinar."),
      spacer(),

      h2("3.2 Consistência Própria"),
      body("Método de elaborar mais de uma resposta, para obter o melhor resultado. Incorporar técnicas mais avançadas talvez ajude — gerando múltiplas respostas e escolhendo as que têm maior chance de estar corretas."),
      spacer(),

      h2("3.3 Árvore de Pensamento"),
      body("Método de expandir o pensamento na cadeia de pensamentos. A ideia é: gerar múltiplas respostas e escolher as que têm a maior chance de estar corretas."),
      spacer(),

      h2("3.4 Esqueleto do Pensamento"),
      body("Uma base de ideias que o prompt gera — funciona como um brainstorm de ideias. É o treinamento para os modelos de como tomar boas decisões."),
      italicNote("Ideia: Treinamento para os modelos, mas para a agente tomar boas decisões — com feedback da IA e feedback humano."),
      spacer(),

      h2("3.5 Linguagem Programática Assistida"),
      body("Técnica utilizada na linguagem de programação, mas aplicável ao prompt. A ideia é criar variáveis para ajudar na cadeia de raciocínio."),
      spacer(),

      // ─────────────────────────────────────────────
      // 4. REACT e ALUCINAÇÕES
      // ─────────────────────────────────────────────
      h1("4. React e Controle de Qualidade"),

      h2("4.1 Técnica React (Razão + Ação)"),
      body("Questionar e ver o que cada uma das ações implica, para decidir os próximos passos. O modelo reage com razão antes de agir."),
      spacer(),

      h2("4.2 Alucinações"),
      bullet("Deixar o modelo avisado para que, se não souber a resposta, ele informe."),
      bullet("Temperatura baixa: evita criatividade excessiva."),
      bullet("Consistência própria: ajuda a elaborar mais de uma resposta, chegando ao resultado adequado."),
      spacer(),

      h2("4.3 Exemplos Práticos"),
      bullet("Crie sessões auto-aplicativas para produzir o melhor resultado."),
      bullet("Quando o GPT passa do ponto de sugestões essencial, use arquivos."),
      bullet("Crie um passo a passo de cadeia de pensamento (Arquivo JSON)."),
      italicNote("Sintaxe útil: ![Texto](Link da Imagem)"),
      spacer(),

      // ─────────────────────────────────────────────
      // 5. PROCESSO DE CRIAÇÃO DE PROMPTS
      // ─────────────────────────────────────────────
      h1("5. Processo de Criação de Prompts"),

      h2("5.1 Passos para Criar um Bom Prompt"),
      new Paragraph({
        numbering: { reference: "numbers", level: 0 },
        children: [new TextRun({ text: "Defina a tarefa: os critérios do sucesso — 'desempenho e precisão'.", color: darkText, size: 22 })],
        spacing: { before: 40, after: 40 }
      }),
      new Paragraph({
        numbering: { reference: "numbers", level: 0 },
        children: [new TextRun({ text: "Intenção: qual é o tempo de resposta acessível para o modelo? Isso dependerá do tipo de requisição em tempo real.", color: darkText, size: 22 })],
        spacing: { before: 40, after: 40 }
      }),
      new Paragraph({
        numbering: { reference: "numbers", level: 0 },
        children: [new TextRun({ text: "Preço: qual é o argumento para executar o modelo? Considere fatores como o custo por chamadas de API, o tamanho do modelo e a frequência de uso.", color: darkText, size: 22 })],
        spacing: { before: 40, after: 40 }
      }),
      new Paragraph({
        numbering: { reference: "numbers", level: 0 },
        children: [new TextRun({ text: "Desenvolver casos de teste.", color: darkText, size: 22 })],
        spacing: { before: 40, after: 40 }
      }),
      new Paragraph({
        numbering: { reference: "numbers", level: 0 },
        children: [new TextRun({ text: "Escreva o prompt inicial.", color: darkText, size: 22 })],
        spacing: { before: 40, after: 40 }
      }),
      new Paragraph({
        numbering: { reference: "numbers", level: 0 },
        children: [new TextRun({ text: "Teste o prompt contra exemplos.", color: darkText, size: 22 })],
        spacing: { before: 40, after: 40 }
      }),
      new Paragraph({
        numbering: { reference: "numbers", level: 0 },
        children: [new TextRun({ text: "Refine o prompt.", color: darkText, size: 22 })],
        spacing: { before: 40, after: 40 }
      }),
      new Paragraph({
        numbering: { reference: "numbers", level: 0 },
        children: [new TextRun({ text: "Coloque em produção.", color: darkText, size: 22 })],
        spacing: { before: 40, after: 40 }
      }),
      spacer(),

      h2("5.2 Regra de Ouro"),
      quote("Que instruções você daria para alguém fazer isso?"),
      body("Prompt simples → Simples. Não complique além do necessário. Um prompt simples não é batata — começa com os melhores modelos, depois refina para a escala."),
      quote("A IA significa que os computadores estão aprendendo nossa linguagem em vez de termos que aprender a deles. — Naval Ravikant"),
      spacer(),

      // ─────────────────────────────────────────────
      // 6. FERRAMENTAS E LINGUAGENS
      // ─────────────────────────────────────────────
      h1("6. Ferramentas e Linguagens"),

      h2("6.1 Markdown / XML"),
      bullet("Markdown: ferramenta para formação de texto — cheat sheet é uma boa referência."),
      bullet("XML (eXtensible Markup Language): para transcrição do texto, com variáveis."),
      bullet("Atalhos resumidos e bem detalhados."),
      bullet("Uso de referenciais reais e confiáveis."),
      bullet("Prompts bem organizados e escolhidos a dedo."),
      spacer(),

      h2("6.2 Grimoire"),
      body("Conjunto de técnicas e boas práticas para criar prompts de alta qualidade:"),
      bullet("XML/Extensive Language: para transcrição de texto com marcação estruturada."),
      bullet("Atalhos resumidos e bem detalhados."),
      bullet("Uso de referenciais reais e confiáveis."),
      bullet("Prompts bem organizados e escolhidos a dedo."),
      spacer(),

      h2("6.3 RAG — Geração Aumentada de Recuperação"),
      body("Simplifica a criação de modelos inteligentes de Processamento de Linguagem Natural. É um conceito de sugestões de qual o próximo passo a ser seguido pela IA."),
      spacer(),

      h2("6.4 Geração de Conhecimento"),
      body("Gerar um conhecimento pela própria IA para usar como base nas próximas respostas. Esse conceito tecnológico explora o potencial dos dados sintéticos para acelerar a consecução dos ODS através da IA no sul global."),
      spacer(),

      // ─────────────────────────────────────────────
      // 7. IA NO APRENDIZADO (JoA)
      // ─────────────────────────────────────────────
      h1("7. IA no Aprendizado (JoA)"),
      body("Três maneiras principais para usar IA no aprendizado:"),

      h2("7.1 Co-Piloto (Ferramenta)"),
      body("Assistência da IA integrada no fluxo de trabalho:"),
      bullet("IDEs focadas em coding com IA."),
      bullet("IDEs com ferramentas com coding com IA."),
      italicNote("IDE = Programa que você usa para codar."),
      spacer(),

      h2("7.2 Professor"),
      body("ChatGPT: o generalista. Ótimo para explicações conceituais e analogias."),
      body("Claude (Anthropic): essencial mencionar. Atualmente é considerado o melhor para lógica de programação, código limpo. É menos 'robótico' que o GPT."),
      body("Perplexity AI: para quando você precisa de documentação atualizada — o ChatGPT às vezes tem dados antigos."),
      spacer(),

      h2("7.3 Ajudante — Técnicas e Truques Práticos"),
      body("O Método 'Feynman' com IA: 'Explique-me como se fosse uma criança de 6 anos'."),
      body("Cenário: você não entende → Ação: pedir uma analogia do mundo real."),
      italicNote("Exemplo ao vivo: 'Explique a analogia do JavaScript como se estivesse pedindo pizza'."),
      spacer(),

      h2("7.4 Ferramentas Complementares"),
      bullet("Google Stitch: ferramenta focada em design."),
      bullet("Untitled Notebook: navegador de informações complexas."),
      spacer(),

      // ─────────────────────────────────────────────
      // 8. EXEMPLOS PRÁTICOS DE PROMPTS
      // ─────────────────────────────────────────────
      h1("8. Exemplos Práticos de Prompts"),

      h2("8.1 Prompt para Aprendizado de Tecnologia"),
      quote("Quero aprender [Tecnologia, Ex: React hooks]. Crie um roteiro de estudos. Passo do Iniciante ao Avançado, tocando no 80% do conteúdo que traz 80% dos resultados, incluindo pequenos projetos práticos para cada etapa."),
      spacer(),

      h2("8.2 Prompt Tradutor de Linguagem"),
      quote("Eu sei programar em [linguagem A, Ex: Java]. Explique o conceito [B, Ex: JavasScript] explique o conceito em [linguagem A]."),
      spacer(),

      h2("8.3 O Gerador de Desafios"),
      quote("Gere um desafio de código para meu nível [Atual / Iniciante em 0/10]. O desafio deve desenvolver [Tópico, Ex: lista e jobs]. Não me dê a solução, apenas enunciado e os casos de teste."),
      spacer(),

      h2("8.4 O Debugger Explicativo"),
      quote("O código abaixo está dando o erro [X]. Não apenas corrija. Explique o que está errado, dando o erro [X], onde a lógica falhou. Por que esse é o melhor passo e a forma de corrigir."),
      spacer(),

      h2("8.5 IA como Cliente Chato"),
      quote("Finja ser um cliente não técnico que quer um site. Me passe requisitos vagos como cliente. Reais que fazem você confuso, que você realmente precisa. Depois eu vou fazer perguntas para extrair."),
      spacer(),

      h2("8.6 IA como Tech Lead em Code Review"),
      quote("Revise meu código como se fosse um Tech Lead Sênior. Exigente, da forma que seja crítico, mas educativo. Aponte coisas que eu nem sabia que existiam."),
      italicNote("Empresas de referência: Facebook, Amazon, Google, Apple, Nvidia."),
      spacer(),

      h2("8.7 Prompt P.R.O.M.P.T. Completo — Exemplo de Marketing"),
      body("Um exemplo completo usando a estrutura P.R.O.M.P.T.:"),
      bullet("Persona: Você é um especialista em marketing, redes sociais e psicologia humana."),
      bullet("Roteiro: Quero ajuda para criar um roteiro para os Reels no Instagram."),
      bullet("Objetivo: Chamar a atenção com histórias cativantes e depois fazer chamadas para fazer se increver em nossos sites."),
      bullet("Modelo: Quero o resultado dividido em 8 slides com sugestões de imagem e design para cada um."),
      bullet("Panorama: Meu cliente é um Expert que vende cursos online e está com dificuldade em escalar seu curso para além dos 4 e 5 dígitos. Inclua exemplos aqui."),
      spacer(),

      h2("8.8 Simulação de Entrevista com Pressão"),
      quote("Me entreviste para a vaga de [Cargo]. Faça perguntas técnicas. Se eu errar, não corrija na hora. Progressivamente mais difíceis. Pressione como entrevistador real faria ao final me dê feedback completo."),
      spacer(),

      // ─────────────────────────────────────────────
      // RODAPÉ / RESUMO
      // ─────────────────────────────────────────────
      h1("9. Resumo dos Módulos do Curso"),
      body("Estrutura completa dos tópicos estudados em Engenharia de Prompt — Parte 2:"),
      bullet("Fundamentos: Parte básica e como trabalhar da maneira certa com prompts longos."),
      bullet("P.R.O.M.P.T.: Estrutura básica de prompt."),
      bullet("Processo: Pensar dentro e fora do prompt."),
      bullet("Técnicas Básicas: Aprender a manusiar os prompts."),
      bullet("Técnicas Avançadas: Modos iterativos."),
      bullet("Exemplos: Formas de trabalho."),
      bullet("Ferramentas: Melhores prompts."),
      spacer(),
      italicNote("Engenharia de Prompt: A ciência empírica de Planejamento, criar e refinar Prompts para gerar melhores respostas em grandes modelos de linguagem (LLMs)."),
      quote("É a mela habilidade que destrava todas as outras."),
    ]
  }]
});

Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync('/home/claude/engenharia_de_prompt.docx', buf);
  console.log('Done!');
});
