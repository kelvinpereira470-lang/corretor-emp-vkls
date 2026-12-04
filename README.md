# Corretor Automático em Lote — Arquivos EMP (Protocolo VKLS / VE1S)

Ferramenta desktop desenvolvida em **PowerShell (Windows Forms)** para análise estrutural, recuperação cronológica e correção em lote de timestamps em arquivos binários `.emp` utilizados em sistemas de bilhetagem eletrônica e telemetria veicular (**SIGOM / Vision / BodyVal**).

---

## 🎯 Por que a ferramenta foi desenvolvida?

Na operação diária de coleta de dados embarcados (validadores veiculares), falhas momentâneas de sincronização de relógio (GPS/NTP ou perda de bateria de RTC) fazem com que o equipamento gere arquivos `.emp` com registros datados no marco zero do protocolo (**01/01/2000**) ou com saltos isolados de relógio para datas futuras.

Antes desta solução:
* Os arquivos com data zerada eram rejeitados na importação com erros como `DATA DE ARQUIVO FORA DO PRAZO PERMITIDO` ou `DATA DO EVENTO MENOR QUE A DATA DO HEADER`.
* A análise e correção precisavam ser feitas **manualmente, arquivo por arquivo**, exigindo inspeção individual de horários de abertura de turno e movimentação constante de pastas.
* O processo consumia tempo operacional crítico e estava sujeito a erros humanos e duplicidade de importação.

---

## 🛡️ Governança e Proteção Contra Duplicidade (BodyVal / SIGOM)

O importador utiliza os dados do **Header** (Cidade, Empresa, Veículo e Data/Hora) como chave única para impedir a importação duplicada de movimentos. Para garantir 100% de conformidade operacional:

1. **Preservação de Header Válido:** A ferramenta **nunca altera** o Header de arquivos que já possuem data válida — a correção atua exclusivamente quando o cabeçalho está zerado em `01/01/2000` (cenário em que o importador recusa o arquivo na linha 1).
2. **Cálculo Cronológico Determinístico:** A reconstrução da data/hora do Header é calculada de forma fixa a partir da primeira sincronia interna válida do próprio arquivo, evitando variações arbitrárias de segundos entre execuções.
3. **Bloqueio por Hash SHA-256 e Auditoria:** Cada arquivo original processado tem seu hash criptográfico registrado em `log_correcoes.txt` (com usuário, máquina, timestamp e quantidade de registros ajustados), impedindo reprocessamentos acidentais.

---

## ⚙️ Como a ferramenta funciona?

A aplicação realiza a leitura direta dos bytes do arquivo binário `.emp` e aplica quatro etapas automatizadas:

1. **Varredura Binária:** Lê o cabeçalho (`HEADER` — bytes `0..29`) e percorre os eventos sequenciais (`0x08`, `0x03`, `0x05`, `0x41`, etc.) a partir do offset `30`, identificando o primeiro timestamp válido sincronizado.
2. **Cálculo Cronológico Reverso:** Desconta o tempo decorrido em `01/01/2000` a partir do primeiro evento sincronizado para reconstruir o segundo exato de abertura da viagem (com fallback automático pelo carimbo `_DDMMAAHHMMSS` do nome do arquivo quando necessário).
3. **Nivelamento de Saltos:** Atualiza os **bytes `3..6` (Little-Endian)** do `HEADER` apenas quando zerados e nivela saltos isolados de relógio (`> +1h` no futuro em eventos como `INI.JORN.`).
4. **Integridade dos Originais:** Preserva o trailler (`0xFFFF`), os payloads de transação e os arquivos originais intactos, gravando os resultados na subpasta `Corrigidos/`.

---

## 🛠️ Tecnologias Utilizadas
* **PowerShell 5.1+ / .NET Framework** (`System.IO`, `BitConverter`, `SHA256`)
* **Windows Forms (`System.Windows.Forms` / `System.Drawing`)**
* **Git / GitHub** para versionamento e rastreabilidade

---

## 👨‍💻 Autor
Desenvolvido por **Kelvin Pereira**.