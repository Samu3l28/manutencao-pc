<p align="center"><img src="docs/icone-512.png" width="110" alt="Ícone do Manutenção do PC"></p>

<h1 align="center">Manutenção do PC</h1>

<p align="center">
Analise qualquer disco, ache arquivos duplicados, organize pastas, limpe caches com segurança,<br>
confira o antivírus e atualize o Windows: tudo numa janela só, grátis e em 12 idiomas.
</p>

<p align="center"><a href="README.md">English</a> · <b>Português</b></p>

<p align="center"><img src="docs/pt/1-inicio.png" width="820" alt="Tela inicial com os discos"></p>

## O que ele faz

| | |
|---|---|
| **Início** | Cartões com o uso de cada disco, o status do Windows Defender e a versão do Windows. |
| **Analisar disco** | Varre qualquer disco ou pasta e mostra as maiores pastas (com barra de uso), os maiores arquivos, os **arquivos duplicados** e os **compactados que já foram extraídos**. Dois cliques numa pasta entram nela. Dá para abrir o local ou mandar para a lixeira. |
| **Limpar disco** | Mede e apaga caches (Chrome, Edge, Opera, Firefox, npm, pip, Gradle), temporários, despejos de travamento, dados gigantes de sites, imagens antigas do Android SDK e a lixeira de cada disco. |
| **Organizar pastas** | Junta pastas e arquivos de qualquer disco **por tipo** (Imagens, Documentos, Vídeos, Instaladores…) ou **por uma lista de nomes** (clientes, projetos, empresas). Reconhece nomes parecidos e mostra uma prévia editável antes de mover. |
| **Segurança** | Relatório do Defender, ameaças já detectadas, programas que iniciam com o Windows, tarefas agendadas, serviços, processos sem assinatura e o arquivo hosts. Varredura rápida e completa. |
| **Atualizar Windows** | Procura e instala atualizações do sistema e de drivers (pede permissão de administrador). |

<p align="center">
<img src="docs/pt/2-analisar.png" width="410" alt="Analisar disco">
<img src="docs/pt/4-organizar.png" width="410" alt="Organizar pastas">
</p>

## 12 idiomas

O app abre no idioma do seu Windows e dá para trocar a qualquer momento na barra lateral: português, inglês, espanhol, francês, alemão, italiano, árabe (da direita para a esquerda), russo, turco, hindi, chinês e japonês.

## Segurança em primeiro lugar

- **Nada é movido ou apagado sem você confirmar.** Sempre aparece uma prévia antes.
- Ao organizar, **nada é sobrescrito**, e cada movimentação fica registrada em `_log_movimentacao.txt`.
- Os itens apagados na tela de análise vão para a **lixeira**, então dá para restaurar.
- O app se recusa a apagar a raiz do disco e as pastas do Windows.
- **Nada é enviado para a internet.** Tudo roda no seu PC.

## Como usar

1. Baixe o `.zip` na [página do itch.io](https://r4ndom-28.itch.io/pc-maintenance) ou em [Releases](https://github.com/Samu3l28/manutencao-pc/releases).
2. Extraia numa pasta, por exemplo `Documentos\ManutencaoPC`.
3. Dê dois cliques em **`ManutencaoPC.exe`**. Nenhuma janela de console aparece.
4. Na tela **Sobre**, clique em **Criar atalho na área de trabalho**.

> O `.exe` é um iniciador pequeno e de código aberto ([código](ferramentas/iniciador.cs)) e não tem assinatura digital, então o SmartScreen pode mostrar *"O Windows protegeu o computador"*. Clique em **Mais informações → Executar assim mesmo**. Também dá para clicar com o botão direito no `.zip`, ir em **Propriedades** e marcar **Desbloquear** antes de extrair.

**Requisitos:** Windows 10 ou 11. Usa o PowerShell 5.1, que já vem no Windows. Nada para instalar.

## Organizar por lista de nomes

Clique em **Editar a lista de nomes** e coloque um nome por linha (o arquivo é `instancias.txt`). O app encontra pastas e arquivos:

- com o **mesmo nome** (`acme`, `ACME`, `acme_db_2026-01-10`);
- que **contêm** o nome (`Relatorio ACME março.pdf`);
- que são **parte** do nome (`aurora` → `projeto-aurora`);
- com **nome parecido** (`padaria-centrl` → `padaria-central`).

Quando um item combina com mais de um nome, ele aparece como **ambíguo** e desmarcado, para você decidir.

## Para desenvolvedores

- Tudo está em [`ManutencaoPC.ps1`](ManutencaoPC.ps1): PowerShell e Windows Forms, com um motor de varredura em C# compilado na hora (`Add-Type`) para ler discos inteiros rápido e sem travar a janela.
- As traduções ficam em [`idiomas/`](idiomas), um JSON por idioma.
- O ícone e a capa são gerados por [`ferramentas/gerar-icone.ps1`](ferramentas/gerar-icone.ps1), e o iniciador por [`ferramentas/gerar-iniciador.ps1`](ferramentas/gerar-iniciador.ps1).
- Capturas de tela: `ManutencaoPC.ps1 -Idioma pt -Captura docs\pt -CapturaDemo <pasta com arquivos de exemplo>`.

## Licença

[MIT](LICENSE) © 2026 Samuel Ribeiro
