## Nota para o futuro eu: como atualizar o Handy no computador do trabalho

Quando o Handy não conseguir baixar modelos no computador Bosch por causa de proxy, atualizar manualmente usando o pacote pronto no Google Drive (`C:\Users\eduev\Meu Drive\16 - Softwares\Handy\`) ou copiando os arquivos do computador pessoal para o computador do trabalho.

> **Fluxo validado (PC pessoal → Google Drive → PC Bosch):**  
> Em `C:\Users\eduev\Meu Drive\16 - Softwares\Handy\` já estão `App\`, `AppData\`, `Models\` (os 2 modelos atuais) e `Restore-HandyOnWorkPC.ps1`. No computador do trabalho, depois que o Google Drive terminar de sincronizar a pasta, rode:
> ```powershell
> powershell -ExecutionPolicy Bypass -File ".\Restore-HandyOnWorkPC.ps1"
> ```
>
> **Quando trocar de modelos no futuro (atualizar o pacote no PC pessoal):**
> 1. Baixar/testar os novos modelos no Handy do PC pessoal.
> 2. Atualizar `C:\Users\eduev\Meu Drive\16 - Softwares\Handy\Models\` copiando apenas as pastas `models--handy-computer--*` desejadas de `C:\Users\eduev\.cache\huggingface\hub\` (e apagar modelos antigos de `Models\` para não sincronizar GBs desnecessários).
> 3. Se o Handy ou as configs mudaram, atualizar `App\` (de `OneDrive\Documentos\Handy`) e `AppData\` (`%AppData%\com.pais.handy` e `%LocalAppData%\com.pais.handy`).
> 4. No PC do trabalho, esperar o Google Drive sincronizar e rodar `Restore-HandyOnWorkPC.ps1` novamente. *(Não colocar modelos `.gguf` no repo Git `scripts` — o GitHub bloqueia arquivos > 100 MB.)*

### Modelos atuais (linha de 2 modelos)

| Uso | Nome no Handy (`#!+C`) | Pasta no cache Hugging Face | Arquivo `.gguf` |
| --- | --- | --- | --- |
| Live dictation (Slot 1) | `Nemotron Streaming 3.5` | `models--handy-computer--nemotron-3.5-asr-streaming-0.6b-gguf` | `nemotron-3.5-asr-streaming-0.6b-Q8_0.gguf` |
| Detailed transcription / translation (Slot 2) | `Voxtral Mini 3B` | `models--handy-computer--Voxtral-Mini-3B-2507-gguf` | `Voxtral-Mini-3B-2507-Q8_0.gguf` |

---

### 1. Copiar a pasta principal do Handy (se o app foi atualizado)

No computador pessoal, copiar a pasta principal do Handy:

```text
C:\Users\eduev\Documents\Handy
```

No computador do trabalho, colar em:

```text
C:\Users\fie7ca\Documents\Handy
```

Essa pasta contém o executável e recursos locais do Handy, mas provavelmente **não contém todos os modelos baixados**.

---

### 2. Copiar dados do AppData do Handy

A versão Windows do Handy pode salvar modelos e configurações fora da pasta portátil, especialmente em `AppData` e `LocalAppData`. Há um issue do Handy indicando que a versão portable escreve dados em `%AppData%\com.pais.handy` e `%LocalAppData%\com.pais.handy`.

No computador pessoal, verificar e copiar:

```text
C:\Users\eduev\AppData\Roaming\com.pais.handy
C:\Users\eduev\AppData\Local\com.pais.handy
```

No computador do trabalho, colar nos caminhos equivalentes:

```text
C:\Users\fie7ca\AppData\Roaming\com.pais.handy
C:\Users\fie7ca\AppData\Local\com.pais.handy
```

Também dá para abrir esses caminhos pelo Executar do Windows:

```text
%AppData%\com.pais.handy
%LocalAppData%\com.pais.handy
```

---

### 3. Copiar os modelos do cache do Hugging Face

O Handy baixa modelos do Hugging Face no cache padrão do Windows em `C:\Users\<usuario>\.cache\huggingface\hub`.

Em vez de copiar a pasta `hub` inteira (que pode conter modelos antigos não usados), copiar apenas as pastas dos **2 modelos atuais** de:

```text
C:\Users\eduev\.cache\huggingface\hub\models--handy-computer--nemotron-3.5-asr-streaming-0.6b-gguf
C:\Users\eduev\.cache\huggingface\hub\models--handy-computer--Voxtral-Mini-3B-2507-gguf
```

Para dentro de:

```text
C:\Users\fie7ca\.cache\huggingface\hub\
```

---

### 4. Comando para encontrar modelos `.gguf` (se precisar conferir)

No computador pessoal, rodar no PowerShell:

```powershell
Get-ChildItem -Path "$env:USERPROFILE\.cache\huggingface\hub" -Recurse -Include *.gguf -ErrorAction SilentlyContinue | Select-Object FullName, Length
```

---

### 5. Arquivos `.gguf` que preciso garantir que foram copiados

```text
nemotron-3.5-asr-streaming-0.6b-Q8_0.gguf
Voxtral-Mini-3B-2507-Q8_0.gguf
```

---

### 6. Depois de copiar tudo

No computador do trabalho:

1. Fechar o Handy completamente.
2. Verificar se saiu também da bandeja do Windows.
3. Abrir novamente.
4. Ir em **Models**.
5. Verificar se `Nemotron Streaming 3.5` e `Voxtral Mini 3B` aparecem como instalados.
6. Se ainda aparecerem como disponíveis para download, clicar uma vez no download para o Handy validar os arquivos locais.
7. Rodar `git pull` no repo `scripts` e testar `Win+Alt+Shift+0` (1-tap: Voxtral Mini 3B no trabalho / Nemotron Streaming 3.5 no pessoal) e `Ctrl+Alt+Win+4` (2-tap: Nemotron Streaming 3.5 no trabalho / Voxtral Mini 3B no pessoal).

---

### Resumo rápido

Copiar do computador pessoal:

```text
C:\Users\eduev\Documents\Handy
C:\Users\eduev\AppData\Roaming\com.pais.handy
C:\Users\eduev\AppData\Local\com.pais.handy
C:\Users\eduev\.cache\huggingface\hub\models--handy-computer--nemotron-3.5-asr-streaming-0.6b-gguf
C:\Users\eduev\.cache\huggingface\hub\models--handy-computer--Voxtral-Mini-3B-2507-gguf
```

Para o computador Bosch (`fie7ca`):

```text
C:\Users\fie7ca\Documents\Handy
C:\Users\fie7ca\AppData\Roaming\com.pais.handy
C:\Users\fie7ca\AppData\Local\com.pais.handy
C:\Users\fie7ca\.cache\huggingface\hub\models--handy-computer--nemotron-3.5-asr-streaming-0.6b-gguf
C:\Users\fie7ca\.cache\huggingface\hub\models--handy-computer--Voxtral-Mini-3B-2507-gguf
```
