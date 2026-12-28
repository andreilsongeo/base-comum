# Base Comum Escolar — Portal de Módulos

A base que alimenta os módulos do **Escola em Módulos**: turmas,
estudantes e professores cadastrados uma vez só, numa planilha Google da
própria escola, para nenhum módulo pedir a mesma digitação de novo.

## Para quem é

Escolas públicas que querem usar os módulos em conjunto — EduPonto,
AlocaSim, CDD, Edutime, Eletiva WEB, Visto! — lendo os mesmos cadastros.
Quem prefere começar por um módulo avulso, com preenchimento próprio,
também pode: a Base Comum é o caminho recomendado, não uma obrigação.
A exceção é o Edutime, que só funciona pela Base Comum.

## O que o portal faz

- Cadastros em massa, com prévia e checkboxes: pessoas e papéis, turmas,
  disciplinas, matrículas, salas, matriz de alocação e horário.
- Importação com prévia classificada: nada entra sem conferência, e
  reimportar os mesmos arquivos não duplica.
- Login próprio do portal, com perfis de gestão, coordenação e
  secretaria; senha guardada só como hash com salt.
- Apoio ao estudante em duas camadas: a restrita (atipia, laudo, CIDs)
  fica só com coordenação/AEE e nunca é impressa; os módulos leem a
  camada operacional (sala especial, atendimento individualizado,
  adaptações, tempo extra).

## Privacidade e propriedade dos dados

- **Cada escola copia e é dona dos dados.** A aplicação roda numa
  planilha Google da própria escola, com Apps Script na conta da escola.
  Não há servidor central nem cadastro em serviço de terceiros.
- Este repositório contém apenas o código e as instruções — **nenhum
  dado real de estudante ou professor**.

## Como instalar

Veja [INSTALAR.md](INSTALAR.md): copiar a planilha-modelo, colar backend
e frontend no Apps Script da cópia e implantar como aplicativo da web.

---

Elaborado por professores, para professores e escolas públicas.
