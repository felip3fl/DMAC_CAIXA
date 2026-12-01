
<h3 align="center"> <img src="https://user-images.githubusercontent.com/20684484/211394469-42e0ba5f-961c-4093-a3ab-be28cd57d702.png" width="250px" align="center" ><BR>CAIXA<BR><BR>

<img src="https://img.shields.io/badge/STATUS-FINALIZADO-0000d9">
<img src="https://img.shields.io/badge/PROJECT%20VERSION-1.0.0-dbae01">
<BR><BR>
</h3>

## 📃 Descrição do projeto

<p align="justify">
O DMAC Caixa é um sistema de automação comercial desenvolvido em Visual Basic 6 (VB6), seguindo os padrões dos projetos DMAC (De Meo Automação Comercial). A aplicação é responsável pelo gerenciamento das operações de frente de caixa, integrando processos de vendas, movimentações financeiras, emissão de documentos fiscais e comunicação com equipamentos e serviços de pagamento.
</p>

<BR>

<img src="https://github.com/ssj4dofuturo/DMAC_CAIXA/blob/Felipe/Material/Tela/DMAC%20Caixa.gif?raw=true" >

<BR>

## :hammer: Funcionalidades do projeto

- `Funcionalidade 1`: **Operações de caixa e vendas** — realização de vendas, consulta de pedidos, inclusão de produtos, gerenciamento de formas de pagamento e processamento de transações.
- `Funcionalidade 2`: **Controle financeiro e movimentações** — abertura e fechamento de caixa, fechamento geral, consulta de movimentações, sangria, suprimento e manutenção de movimentos.
- `Funcionalidade 3`: **Emissão e gerenciamento de documentos fiscais** — emissão e reemissão de notas fiscais, operações com NFC-e/SAT, emissão de romaneios, cancelamentos e integração com equipamentos fiscais.
- `Funcionalidade 4`: **Integração com TEF** — processamento de pagamentos eletrônicos, comunicação com serviços de transferência eletrônica de fundos e gerenciamento de operações com cartões.
- `Funcionalidade 5`: **Controle de estoque** — atualização de movimentações de estoque relacionadas às operações de venda, devolução e transferência.
- `Funcionalidade 6`: **Garantia estendida** — gerenciamento e emissão de documentos relacionados à contratação de garantia estendida.
- `Funcionalidade 7`: **Integração com equipamentos fiscais** — comunicação com impressoras fiscais Bematech, incluindo operações de leitura X, redução Z, emissão e cancelamento de cupons fiscais.
- `Funcionalidade 8`: **Gerenciamento e configuração do sistema** — autenticação de operadores, controle de permissões, parâmetros do caixa, atualização do sistema e controle de contingência.

<BR>
  
## 📁 Acesso ao projeto

Todo o código-fonte se encontra na pasta **Source**.

A estrutura principal do projeto contém:

- `DMAC_Caixa.vbp`: arquivo de projeto do Visual Basic 6.
- `*.frm`: formulários responsáveis pelas interfaces e operações do sistema.
- `*.bas`: módulos com funções, declarações, variáveis globais e regras de negócio.
- `*.cls`: classes utilizadas pelo sistema.
- `*.ctl`: controles personalizados utilizados nas interfaces.
- `*.frx`: arquivos de recursos associados aos formulários.
- `Material/`: imagens, bibliotecas, exemplos de integração, scripts SQL e demais recursos utilizados pelo projeto.

<BR>
  
## 🛠️ Abrir e rodar o projeto

Use o ``Visual Basic 6`` para abrir o arquivo `Source/DMAC_Caixa.vbp` e executar ou compilar o projeto.

Para utilizar o sistema corretamente, é necessário considerar suas dependências externas, incluindo:

- Bibliotecas de componentes ActiveX (OCX) utilizadas pelas interfaces.
- Bibliotecas de acesso a dados ADO e RDO.
- Componentes de terceiros, como VSFlexGrid e controles adicionais utilizados pelo projeto.
- Biblioteca `BemaFI32.dll` para integração com equipamentos fiscais Bematech.
- Componentes e bibliotecas necessários para as integrações TEF.
- Configurações de conexão com o banco de dados e demais serviços utilizados pelo ambiente DMAC.

O ambiente deve possuir as dependências devidamente instaladas e registradas no Windows, além das configurações necessárias para comunicação com os equipamentos e serviços externos.

<BR>  
  
## ✔️ Técnicas e tecnologias utilizadas
<p align="justify">
<img width="90" src="https://user-images.githubusercontent.com/20684484/211395907-114a8ead-0352-4896-9d66-5f3c6f2da1c2.png">
&nbsp;&nbsp;<img width="90" src="https://cdn.jsdelivr.net/gh/devicons/devicon/icons/git/git-original.svg">
&nbsp;&nbsp;<img width="90"  src="https://cdn.jsdelivr.net/gh/devicons/devicon/icons/dot-net/dot-net-plain-wordmark.svg">
&nbsp;&nbsp;<img width="90" src="https://cdn.jsdelivr.net/gh/devicons/devicon/icons/vscode/vscode-original.svg">
</p>
 
- ``Visual Basic 6 (VB6)``
- ``Windows Forms``
- ``Visual Basic Forms (FRM)``
- ``ADO (ActiveX Data Objects)``
- ``RDO (Remote Data Objects)``
- ``SQL``
- ``ActiveX / OCX``
- ``Integração com DLLs``
- ``Integração fiscal Bematech``
- ``Integração TEF``
- ``Git``
 
<BR>  
  
## Autor

| [<img src="https://github.com/felip3fl/felip3fl/blob/main/Material/Nick/nick1.jpg?raw=true" width=115><br><sub>Felipe Lima</sub>](https://github.com/felip3fl) | 
| :---: 
  
<BR>
    
## Licença

Docusaurus is [MIT licensed](./LICENSE).

The Docusaurus documentation (e.g., `.md` files in the `/docs` folder) is [Creative Commons licensed](./LICENSE-docs).
