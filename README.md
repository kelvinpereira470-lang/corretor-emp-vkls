# Corretor Automático em Lote — Arquivos EMP (Protocolo VKLS / VE1S)

Ferramenta desktop desenvolvida em **PowerShell (Windows Forms)** para análise estrutural, recuperação cronológica e correção em lote de timestamps em arquivos binários `.emp` utilizados em sistemas de bilhetagem eletrônica e telemetria veicular (**SIGOM / Vision**).

---

## 🎯 Por que a ferramenta foi desenvolvida?

Na operação diária de coleta de dados embarcados (validadores veiculares), falhas momentâneas de sincronização de relógio (GPS/NTP ou perda de bateria de RTC) fazem com que o equipamento gere arquivos `.emp` com registros datados no marco zero do protocolo (**01/01/2000**) ou com saltos isolados de relógio para datas futuras.

Antes desta solução:
* Os arquivos com data zerada eram rejeitados na importação com erros como `DATA DE ARQUIVO FORA DO PRAZO PERMITIDO` ou `DATA DO EVENTO MENOR QUE A DATA DO HEADER`.
* A análise e correção precisavam ser feitas **manualmente, arquivo por arquivo**, exigindo inspeção individual de horários de abertura de turno e movimentação constante de pastas.
* O processo consumia tempo operacional crítico e estava sujeito a erros humanos e duplicidade de importação.

---

## ⚙️ Como a ferramenta funciona?

A aplicação realiza a leitura direta dos bytes do arquivo binário `.emp` (sem depender de conversão para texto) e aplica quatro etapas automatizadas:

### 1. Varredura e Engenharia Reversa Binária
* Lê o cabeçalho (`HEADER` — bytes `0..29`) e percorre dinamicamente os eventos sequenciais (`0x08`, `0x03`, `0x05`, `0x41`, etc.) a partir do offset `30`, respeitando o tamanho variável de cada tipo de registro e auto-sincronizando eventos extensos (como transações PIX).
* Identifica o **primeiro timestamp válido sincronizado** no interior do arquivo.

### 2. Cálculo Cronológico Reverso (Multi-Data e Multi-Turno)
* **Modo Cronológico Exato:** Calcula o tempo decorrido enquanto o equipamento operou em `01/01/2000` e desconta essa duração a partir do primeiro evento sincronizado, reconstruindo o segundo exato de abertura da viagem sem sobrepor eventos.
* **Fallbacks Inteligentes:** Caso o arquivo não tenha sincronizado internamente até o fechamento do turno, a ferramenta extrai automaticamente a data/hora do carimbo no nome do arquivo (`_DDMMAAHHMMSS`) ou utiliza a data de gravação do arquivo como base editável em grade.

### 3. Nivelamento de Saltos e Alinhamento de Cabeçalho
* Atualiza os **bytes `3..6` (Little-Endian)** do `HEADER` aplicando margem de segurança para garantir que nenhum evento interno tenha timestamp anterior à abertura do arquivo.
* Detecta e nivela saltos isolados de relógio (`> +1h` no futuro em eventos como `INI.JORN.`), evitando conflitos de chave única no banco de dados durante a importação.

### 4. Governança, Segurança e Trilha de Auditoria
* **Integridade:** Preserva o trailler (`0xFFFF`), os payloads de transação e os arquivos originais intactos (gravando os resultados em subpasta dedicada `Corrigidos/`).
* **Anti-Duplicidade (SHA-256):** Calcula o hash criptográfico de cada arquivo processado para impedir reprocessamentos acidentais.
* **Log de Auditoria:** Registra máquina, usuário, data/hora, quantidade de registros alterados e hash original em `log_correcoes.txt`.

---

## 🛠️ Tecnologias Utilizadas
* **PowerShell 5.1+ / .NET Framework** (`System.IO`, `BitConverter`, `SHA256`)
* **Windows Forms (`System.Windows.Forms` / `System.Drawing`)** para interface gráfica em lote com `DataGridView` editável
* **Git / GitHub** para versionamento e proteção do código-fonte

---

## 👨‍💻 Autor
Desenvolvido por **Kelvin Pereira**.