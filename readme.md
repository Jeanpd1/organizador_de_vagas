# Monitor de Vagas de Emprego

Um aplicativo de desktop simples, construído em Python com a biblioteca PyQt6, para ajudar a organizar e monitorar candidaturas de emprego.

Este projeto foi desenvolvido para centralizar o processo de busca por vagas, oferecendo uma interface gráfica intuitiva para cadastrar, editar, excluir e acompanhar o status de cada oportunidade.

---

## ✨ Funcionalidades Principais

- **Cadastro de Vagas:** Adicione novas vagas com informações detalhadas, como local da divulgação, nome da vaga, empresa, link, data de postagem e data de inscrição.
- **Visualização Centralizada:** Uma tabela exibe todas as vagas cadastradas, com colunas que podem ser redimensionadas e reordenadas.
- **Lembretes Visuais:** O aplicativo destaca automaticamente em vermelho as vagas que precisam de um acompanhamento (a cada 3 dias após a inscrição ou última verificação).
- **Ações Rápidas:**
    - **Editar e Excluir:** Selecione uma vaga na tabela para editar suas informações ou excluí-la permanentemente.
    - **Marcar como Verificado:** Um botão aparece nas vagas destacadas para resetar o lembrete por mais 3 dias.
    - **Links Clicáveis:** Dê um duplo-clique no link de uma vaga na tabela para abri-la diretamente no seu navegador.
- **Persistência de Dados:** Todas as suas vagas são salvas automaticamente em um arquivo `dados_vagas.xlsx`, garantindo que nenhuma informação seja perdida ao fechar o programa.
- **Exportação Formatada:** Exporte uma cópia profissional da sua lista de vagas para um arquivo Excel (.xlsx) com cabeçalho formatado, colunas autoajustadas e filtros ativados.

---

## 🚀 Como Executar o Projeto

Siga os passos abaixo para configurar e rodar a aplicação em sua máquina.

### 1. Pré-requisitos

- **Python 3:** Certifique-se de que você tem o Python 3 instalado. Você pode baixá-lo em [python.org](https://www.python.org/downloads/).

### 2. Clone o Repositório

Abra seu terminal ou Git Bash e clone este repositório:
```bash
git clone [https://github.com/jeanpedersoli/Job-Tracker.git](https://github.com/jeanpedersoli/Job-Tracker.git)
cd Job-Tracker