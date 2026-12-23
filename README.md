# PST MBOX Converter

Converte caixas de correio entre o **Outlook** (`.pst` e `.ost`) e o **Thunderbird** (MBOX), nos dois sentidos, mantendo pastas, mensagens, anexos e marcações. Funciona no Windows 10 e 11 de 64 bits e não precisa do Outlook nem do Thunderbird instalados.

![Tela principal](docs/tela.png)

## Instalar

1. Baixe `PST-MBOX-Converter-Setup-x.y.z.exe` em [Releases](../../releases/latest).
2. Execute o arquivo. A instalação é feita só para o seu usuário e não pede senha de administrador, a menos que você escolha instalar para todos.

O instalador ainda não tem assinatura digital, então o Windows pode mostrar o aviso do SmartScreen. Para conferir o download, compare o resultado de `Get-FileHash <arquivo>` com o arquivo `.sha256` da mesma página.

## Usar

**Do Outlook para o Thunderbird**

1. Escolha o arquivo `.pst` ou `.ost`. Se ele estiver em uso, feche o Outlook.
2. Desmarque as pastas que não quer converter.
3. Escolha uma pasta de destino ou **Colocar direto no Thunderbird**, que grava em *Pastas locais*. O Thunderbird precisa estar fechado nesse caso.

Se você salvou em uma pasta, copie o arquivo e a pasta `.sbd` de mesmo nome para o diretório *Local Folders* do perfil, com o Thunderbird fechado. O caminho aparece em *Configurações da conta > Pastas locais > Diretório local*.

**Do Thunderbird para o Outlook**

1. Escolha uma conta do Thunderbird, uma pasta com arquivos MBOX ou um único arquivo MBOX.
2. Informe o nome do novo `.pst`.
3. No Outlook, use *Arquivo > Abrir e exportar > Abrir arquivo de dados do Outlook*.

Cada conversão gera um relatório com a contagem de cada pasta na origem, no destino e na conferência, além de qualquer ocorrência.

## O que é preservado

| Item | PST/OST → MBOX | MBOX → PST |
|---|---|---|
| Árvore de pastas, inclusive vazias | Sim | Sim |
| Texto, HTML e RTF | Sim | Sim |
| Anexos, imagens no corpo e mensagens anexadas | Sim | Sim |
| Remetente, destinatários (com Cco), datas e cabeçalhos originais | Sim | Sim |
| Lida, respondida, encaminhada, com estrela ou sinalizador | Sim | Sim |
| Categorias e etiquetas | Sim | Sim |
| Contatos e agenda | Como mensagens, mais arquivos `.vcf` e `.ics` para importar | Voltam a ser itens do Outlook quando vieram de um PST convertido por este programa |

O que só existe no Outlook, como lembretes, campos personalizados e tarefas, é guardado em cabeçalhos privados (`X-PstMbox-*`) e restaurado ao converter de volta para PST.

Os arquivos de origem são abertos somente para leitura, e o destino nunca é sobrescrito. O resultado só recebe o nome definitivo depois de completo; se você cancelar, nada pela metade fica no disco. Nenhum dado sai do computador.

## Limites

- **Contas IMAP:** o Thunderbird só tem em disco as mensagens que baixou por inteiro. Antes de converter, ative a sincronização de todas as mensagens da conta. O mesmo vale para itens de um `.ost` dos quais o Outlook baixou apenas o cabeçalho; o relatório indica quantos são.
- **Nomes de pasta:** o Windows não aceita caracteres como `/` e `:` em nomes de arquivo. No Thunderbird eles aparecem como `／` e `：`; na volta para PST o nome original é restaurado.
- **Mensagens excluídas no Thunderbird**, mas ainda não compactadas, ficam de fora, a menos que você marque a opção correspondente.
- **Catálogo de endereços e calendário do próprio Thunderbird** não ficam em MBOX e não são convertidos.
- **Regras, assinaturas e configurações de conta** não são convertidas.
- **Tamanho:** o Outlook recusa arquivos acima de 50 GB na configuração padrão. O relatório avisa se isso acontecer.
- **Mensagens criptografadas** (S/MIME ou PGP) são copiadas como estão e continuam exigindo a chave.
- **Arquivos `.ost` recentes** usam uma variação do formato que a Microsoft não documenta. O suporte existe, mas foi testado apenas com arquivos gerados nos testes, não com um `.ost` real. O mesmo vale para `.pst` do Outlook 97 a 2002.

## Linha de comando

```
pstmbox info     caixa.pst
pstmbox pst2mbox caixa.pst  C:\destino
pstmbox mbox2pst C:\correio C:\destino\caixa.pst
```

Execute `pstmbox --help` para ver as opções. O código de saída é 0 sem perdas, 1 com pendências descritas no relatório e 2 em caso de erro.

## Compilar

Requer o [SDK do .NET 10](https://dotnet.microsoft.com/download) e o [Inno Setup 6](https://jrsoftware.org/isinfo.php).

```powershell
dotnet test tests/PstMbox.Tests
.\build.ps1 -Version 1.0.0   # gera dist\PST-MBOX-Converter-Setup-1.0.0.exe
```

| Pasta | Conteúdo |
|---|---|
| `src/PstMbox.Core` | Leitura e gravação de PST, conversão MAPI/MIME e MBOX |
| `src/PstMbox.App` | Programa com janelas (WPF) |
| `src/PstMbox.Cli` | Comando `pstmbox` |
| `installer` | Script do instalador |

Os arquivos PST gerados são verificados durante o desenvolvimento com o SCANPST e o MAPI da Microsoft, e os MBOX com o Thunderbird 162.

## Licença

[MIT](LICENSE). Componentes de terceiros em [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md). Outlook é marca da Microsoft e Thunderbird é marca da Mozilla Foundation; este projeto não tem vínculo com nenhuma das duas.
