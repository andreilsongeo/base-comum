# Instalar a Base Comum Escolar na sua escola

Você precisa de uma conta Google da escola (ou do professor responsável
pela instalação). Nada é instalado em servidor de terceiros: a base mora
numa planilha da sua conta, e os dados ficam nela. Quem instala é quem
fica dono da base — prefira uma conta institucional da escola, não a
conta pessoal de alguém que pode sair dela.

## 1. Copie a planilha-modelo

Abra o link de cópia e clique em **Fazer uma cópia**:

> https://docs.google.com/spreadsheets/d/1AbRLkPvlGslewnrd6HJ96Y_h7j-R8lMFj1pEZC1uoIE/copy

Renomeie para algo como **Base Comum Escolar — nome da escola** e guarde
na pasta da escola no Drive. Não compartilhe a planilha com estudantes:
quem acessa é só a aplicação e a equipe de gestão/coordenação.

## 2. Cole o backend e o frontend no Apps Script

1. Na planilha copiada, abra **Extensões → Apps Script**.
2. No arquivo de código (`Code.gs`), apague todo o conteúdo e cole todo
   o conteúdo de [`backend/Code.gs`](backend/Code.gs). Salve.
3. Crie um arquivo HTML chamado exatamente **Portal** (menu **+ → HTML**,
   P maiúsculo, sem extensão), apague o conteúdo de exemplo e cole todo
   o conteúdo de [`frontend/Portal.html`](frontend/Portal.html). Salve.

## 3. Implante como aplicativo da web

1. No Apps Script, clique em **Implantar → Nova implantação**.
2. Tipo: **Aplicativo da web**.
3. Executar como: **Eu** (a conta dona da planilha).
4. Quem pode acessar: conforme a política da escola — o portal tem login
   próprio, então o link sozinho não abre dado nenhum.
5. Clique em **Implantar**, autorize o acesso quando o Google pedir e
   copie o endereço terminado em **`/exec`** — é o link do portal da sua
   escola.

> Ao atualizar o código depois, salvar não basta: use
> **Implantar → Gerenciar implantações → editar → Versão: Nova versão**.
> O endereço `/exec` continua o mesmo.

## 4. Primeiro acesso e cadastros

1. Abra o link `/exec` e crie o administrador inicial (gestão), com
   senha de pelo menos 8 caracteres.
2. Cadastre na ordem: ano letivo e períodos, turmas, disciplinas,
   pessoas e papéis (professores, estudantes), matrículas e matriz.
   Use a importação com prévia e checkboxes para entrar em massa —
   confira a prévia antes de confirmar; nada entra sem a sua
   conferência.
3. Registre os apoios operacionais dos estudantes que precisam (sala
   especial, atendimento individualizado, adaptações). A camada
   restrita (atipia, laudo, CIDs) é só da coordenação/AEE.
4. Faça um teste curto: saia, entre de novo, confira uma turma e um
   professor na matriz.

Pronto: com a base de pé, cada módulo instalado lê dela os cadastros —
sem redigitar turmas, estudantes e professores em cada ferramenta.

## Tropeços comuns

- **O Google pede autorização e mostra aviso de aplicativo não
  verificado:** é o comportamento normal de Apps Script da própria
  escola; avance pelas opções avançadas e autorize com a conta dona da
  planilha.
- **Atualizei o código e nada mudou:** faltou reimplantar em nova
  versão (passo 3, observação).
- **Arquivo HTML com nome errado:** precisa ser exatamente **Portal**,
  senão o portal não abre.
