# Organizy — Uma nova visão de planejamento financeiro pessoal

Aplicativo desktop local (**Python + Flask + PyWebView + HTML5/CSS3/JS + Chart.js 100% offline**) para controle financeiro pessoal com multiplanilhas, saldos por banco e dinheiro físico, movimentações entre contas, custos/receitas fixas mensais, backup automático no OneDrive e modelagem **Star Schema** pronta para Power BI.

> **Experiência de Novo Usuário:** Este repositório **não contém** dados financeiros, contas conectadas nem `config.json`. Ao abrir o aplicativo pela primeira vez em qualquer computador Windows, o **Organizy** inicia automaticamente na tela de boas-vindas para você conectar a sua própria conta Microsoft do OneDrive e criar a sua primeira planilha.

---

## Como Executar

### Opção 1 — Executável Direto (Sem precisar instalar Python)
1. Baixe ou clone este repositório.
2. Execute **`Organizy.exe`** na pasta raiz do projeto.
3. Na primeira abertura, o aplicativo cria automaticamente o atalho **`Organizy.lnk`** na sua Área de Trabalho e inicia no fluxo de configuração inicial.

### Opção 2 — Executar a partir do Código-Fonte (Python 3.11+)
```powershell
python -m venv .venv
.\.venv\Scripts\activate
pip install -r requirements.txt
python -m src.main
```

### Recompilar o Executável (`Organizy.exe`)
```powershell
.\.venv\Scripts\python.exe build_exe.py
```

---

## Principais Funcionalidades
- **Contas Microsoft isoladas por OneDrive:** apenas contas Microsoft efetivamente conectadas ao OneDrive do computador podem ser vinculadas, salvando cada usuário exclusivamente na sua própria pasta (`<OneDrive>\Organizy\<usuario>\`).
- **Multiplanilhas e Anos configuráveis:** crie múltiplas planilhas (até 25 caracteres), alterne em 1 clique e adicione ou remova anos livremente.
- **Bancos, Cartões e Dinheiro Físico:** cadastre, edite (com propagação automática nas planilhas) ou exclua cartões (inclusive operando com zero cartões), configure dias de fechamento de fatura, acompanhe saldo individual por conta/banco + saldo total e registre movimentações entre contas.
- **Custos e Receitas Fixas Mensais:** cadastre assinaturas ou receitas recorrentes com geração automática mensal, edição propagável e pausa/reativação.
- **Lançamentos e Análises:** parcelamento automático, filtros avançados e ordenação, Análise de Pareto (80/20), médias, projeção de fechamento mensal e gráficos interativos 100% offline.
- **Modelagem Star Schema (`.xlsx`):** gera planilhas com abas estruturais (`Base_Dados`, `Dim_Categorias`, `Dim_Calendario`, `Resumo_Mensal`, `Transferencias`, `Fixos_Mensais`) + abas espelho mensais, prontas para conexão direta no Power BI.
- **Tela Cheia rápida:** pressione **`F11`** a qualquer momento para entrar ou sair do modo tela cheia.

---

## Arquitetura de Segurança e Privacidade
- **Isolamento Estrito de Rede Local (`127.0.0.1`):** servidor vinculado exclusivamente ao loopback com **Handshake Criptográfico de Uso Único (`One-Time Launch Nonce` 256-bit) + Cookie `HttpOnly; SameSite=Strict`** exclusivo da janela oficial do aplicativo, bloqueando acessos externos na máquina com `403 Forbidden`.
- **Defesa em Profundidade HTTP:** validação de `Host` (anti-DNS Rebinding), `Sec-Fetch-Site`, `Origin`/`Referer`, token efêmero `X-Organizy-Token` (anti-CSRF), `Content-Security-Policy` offline estrita, `Cross-Origin-Opener-Policy`, `Cross-Origin-Resource-Policy`, `Permissions-Policy`, `Cache-Control: no-store` e *cooldown* anti-abuso em rotas de sistema.
- **Segurança de Dados e Arquivos:** gravações atômicas (`os.replace` + `fsync`), backups rotativos automáticos (últimos 20) locais e no OneDrive, proteção contra *Path Traversal*, *Zip Bomb*, *XML Bomb / XXE* (`DOCTYPE`/`ENTITY`), *Excel Formula/DDE Injection* e tratamento seguro de planilhas abertas no Microsoft Excel.
- **100% Local e Privado:** nenhuma telemetria, nenhuma nuvem de terceiros e nenhuma dependência externa de CDN em tempo de execução.

---

## Testes Automatizados
```powershell
.\.venv\Scripts\python.exe -m pytest -v tests\test_system.py
```

## Atualização Rápida para o GitHub
Para rodar testes, recompilar `Organizy.exe`, verificar ausência total de dados pessoais e enviar uma atualização limpa ao repositório remoto:
```powershell
.\sync_github.ps1 -Message "Descrição da atualização"
```
