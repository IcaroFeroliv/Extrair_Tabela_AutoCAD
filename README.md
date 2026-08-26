# Extrair Tabela AutoCAD (`Extrair_Tabela_AutoCAD`)

Plugin desenvolvido em C# (.NET Framework) para a API do AutoCAD, criado para automatizar a extração de tabelas de detalhamento de armaduras (aço) diretamente de arquivos DWG para planilhas estruturadas do Excel (`.xlsx`), com formatação profissional, ordenação inteligente e preservação de múltiplos elementos.

---

## 🚀 Sobre o Projeto

Extrair quantitativos de pranchas de engenharia utilizando OCR ou leituras de PDF costuma gerar erros devido a fontes condensadas e vetorização de CAD. Este plugin resolve o problema indo direto à fonte: **o arquivo DWG nativo**.

Ele lê os textos de forma espacial, agrupa linhas de texto alinhadas, interpreta nomenclaturas complexas de elementos (como `BA4`, `BM1`, `B3=B5=B11`), ignora ruídos e gera um relatório gerencial limpo.

---

## ✨ Principais Funcionalidades

* **Leitura Nativa de DWG:** Lê entidades `DBText` e `MText` diretamente, eliminando erros de OCR.
* **Agrupamento Espacial Dinâmico:** Organiza automaticamente os textos de cima para baixo e da esquerda para a direita, independentemente da escala do desenho.
* **Suporte a Cabeçalhos Múltiplos:** Preserva o formato original da prancha quando uma linha de aço atende a múltiplos blocos (ex: `B3=B5=B11=B33`).
* **Suporte a Nomes Complexos:** Compatível com blocos, pilares, vigas e cintas de nomenclaturas variadas (`BA`, `BM`, `P`, `V`, `C`, etc.).
* **Tratamento de Comprimentos Variáveis:** Reconhece e lida perfeitamente com valores numéricos ou marcações textuais como `--VAR-`.
* **Exportação Organizada com Abas:** Separa automaticamente os dados em abas no Excel (`Pilares`, `Vigas`, `Blocos`, `Cintas`).
* **Design Profissional (Zebra Striping):** Planilhas geradas com cabeçalho azul metálico, alternância de cores de alto contraste e bordas de destaque para facilitar a conferência visual.
* **Segurança contra Sobrescrita:** Caso já exista um arquivo Excel com o mesmo nome na pasta, o plugin gera automaticamente uma nova versão numerada (ex: `_2.xlsx`, `_3.xlsx`).

---

## 📋 Pré-requisitos

* **AutoCAD** (versão 2021 ou superior compatível com .NET Framework 4.8).
* **Visual Studio** (para compilar o código-fonte, se desejado).
* **EPPlus** (Biblioteca LGPL para manipulação de arquivos Excel).

---

## 🛠️ Como Compilar e Estruturar o Projeto

1. Clone ou baixe este repositório.
2. Certifique-se de que o projeto está configurado como **Class Library (.NET Framework 4.8)**.
3. Adicione as referências das DLLs do AutoCAD (`acmgd.dll`, `acdbmgd.dll`, `accoremgd.dll`) configurando **Copy Local = False**.
4. Instale a biblioteca **EPPlus** (versão `4.5.3.3` ou compatível) via Gerenciador de Pacotes NuGet.
5. Compile o projeto (`Ctrl + Shift + B`) para gerar a DLL na pasta `bin/Debug`.

---

## 📖 Como Utilizar na sua Empresa

1. Abra o arquivo **DWG** no AutoCAD contendo as tabelas de armadura.
2. Digite o comando **`NETLOAD`** na linha de comando e pressione **Enter**.
3. Navegue até a pasta que contém a DLL compilada do plugin, selecione-a e clique em **Abrir**.
4. Digite o comando **`EXTRAIR_ACO`** e pressione **Enter**.
5. Selecione com uma janela o trecho da prancha contendo a tabela de aço desejada e aperte **Enter**.
6. O arquivo Excel será gerado instantaneamente **na mesma pasta onde o DWG está salvo**.

---

## 📂 Descrição Curta para o Repositório do GitHub (About)

> **Plugin em C# (.NET) para AutoCAD que automatiza a extração de tabelas de armaduras de arquivos DWG diretamente para planilhas Excel formatadas e organizadas por elementos estruturais.**

---

### Dica para o seu GitHub:

Lembre-se de criar um arquivo `.gitignore` selecionando o template do **VisualStudio** antes de subir o código, para que pastas temporárias como `bin/` e `obj/` fiquem de fora do repositório público ou privado da empresa.
