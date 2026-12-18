# OCR de tickets de pesagem para Excel

Macro VBA que lê **fotos de tickets de balança** (tirados pelo celular) e preenche uma planilha do Excel com:

| Coluna | Campo |
|---|---|
| A | Data |
| B | Hora de entrada |
| D | Número do MTR (Manifesto de Transporte de Resíduos, 10 dígitos) |
| K | Peso líquido (kg) |
| L | Placa (padrão antigo ou Mercosul) |
| N | Primeiro nome do motorista, em caixa alta e sem acento |

Não precisa de serviço na nuvem nem de chave de API: usa o **OCR que já vem no Windows** e, opcionalmente, o **Tesseract** para reforçar a leitura do MTR e do motorista.

## Como funciona

1. A macro junta todas as fotos da pasta `C:\FOTOS\` e grava um script PowerShell numa pasta temporária.
2. **Dois processos PowerShell** dividem as fotos entre si e leem em paralelo:
   - aplica a orientação EXIF e testa rotações (0°, 90°, 270°, 180°) até achar a que tem mais palavras esperadas do ticket;
   - lê a melhor rotação com o OCR do Windows (`Windows.Media.Ocr`) e mais duas versões com contraste reforçado;
   - remonta as linhas pela posição das palavras (o OCR do Windows às vezes embaralha a ordem);
   - recorta a linha do **MTR** e lê só dígitos com o Tesseract em 6 variações (escala e contraste), em paralelo;
   - quando o Windows não acha o rótulo **Motorista** (impressão clara costuma sumir), recorta a linha logo abaixo do Peso Líquido e lê com o Tesseract.
3. De volta ao VBA, cada campo é extraído do texto por regras próprias:
   - **MTR:** votação dígito a dígito entre todas as leituras (Tesseract no recorte vale 2 votos).
   - **Peso:** vem **somente** do campo *Peso Líquido*. Bruto e Tara servem apenas para conferir (Bruto − Tara ≈ Líquido). Quando o OCR lê o ponto do milhar como dígito (10.310 → 100310), o dígito extra só é removido se o resultado bater com Bruto − Tara.
   - **Motorista:** com leituras do Tesseract, precisa de pelo menos 2 iguais (um nome que começa com outro soma os votos, ex.: JOS → JOSE).
   - **Na dúvida, não chuta:** o campo fica como `Não lido`, em amarelo, e o nome da foto vai num comentário da coluna A.
4. As linhas são ordenadas pelo horário de entrada e as fotos são apagadas da pasta.

## Desempenho

Num notebook com Core i5 de 2 núcleos: cerca de **2,5 s por foto** (8 fotos em ~30 s).

Uma lição do projeto: em algumas instalações do Office, **cada chamada a objeto COM dentro da macro** (como `VBScript.RegExp` e `Scripting.Dictionary`) leva ~1 ms, provavelmente por causa da varredura de macros do Office ou do antivírus. Por isso o código:

- cria um objeto `RegExp` por padrão e o reaproveita, em vez de trocar o `.Pattern` a cada uso;
- filtra as linhas com `InStr` (VBA puro) antes de chamar o `RegExp`;
- faz a votação do motorista só com arrays e strings do VBA.

Isso derrubou a interpretação de ~5,5 s para menos de 1 s por foto.

## Requisitos

- Windows 10 ou 11 com o pacote de idioma **Português (Brasil)** (o OCR do Windows usa os idiomas do perfil do usuário).
- Microsoft Excel (testado no Microsoft 365, 64 bits).
- Windows PowerShell 5.1 (já vem no Windows).
- Opcional, mas recomendado: [Tesseract OCR](https://github.com/UB-Mannheim/tesseract/wiki) instalado em `C:\Program Files\Tesseract-OCR\` (só precisa do idioma `eng`).

## Instalação

1. Abra uma pasta de trabalho habilitada para macro (`.xlsm`).
2. No editor do VBA (`Alt+F11`): **Arquivo → Importar arquivo...** e escolha `src/ImportarTicketsOCR.bas`.
3. Crie um botão ligado à macro `ExtrairDadosFotosOCR_Forcado`.
4. Coloque as fotos em `C:\FOTOS\` e clique no botão.

> **Atenção:** a macro **apaga o conteúdo da planilha ativa (linha 2 em diante) e apaga as fotos** depois de importar. Teste primeiro com cópias.

O arquivo `src/ocr_lote.ps1` é o mesmo script que a macro gera em tempo de execução (função `MontarScriptPowerShell`). Ele está aqui só para facilitar a leitura e o teste fora do Excel:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File src\ocr_lote.ps1 -listPath lista.txt -outDir saida -worker 0 -workers 1
```

`lista.txt` tem um caminho de foto por linha; o texto lido de cada foto sai em `saida\1.txt`, `saida\2.txt`...

## Adaptando para o seu ticket

As regras foram feitas para um modelo específico de ticket de balança, mas os pontos de ajuste estão concentrados:

- `Score-Text` (no script PowerShell): palavras que indicam que a rotação está certa.
- `LimparNumerosNaoPeso`: números fixos do ticket que não podem ser confundidos com peso (CNPJ, código do resíduo, contrato...).
- `ExtrairPlaca`: palavras de 7 letras do seu ticket que parecem placa e devem ser ignoradas.
- `Start-MtrTesseract` e `Start-MotTesseract`: posição dos recortes, relativa às linhas que o OCR do Windows encontrou.

## Licença

[MIT](LICENSE)
