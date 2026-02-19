# Iventa — Sistema de Gestão de Inventário de TI

Sistema web desenvolvido para gerenciar o patrimônio de TI de organizações: equipamentos, transferências entre departamentos, manutenções e usuários, com controle de acesso por perfil.

---

## Tecnologias

- **Backend:** PHP 8.2 · Laravel 10
- **Banco de dados:** MySQL 8.0
- **Cache / Sessões / Filas:** Redis 7
- **Frontend:** Bootstrap 5 · DataTables · SweetAlert2
- **Infraestrutura:** Docker · Docker Compose · Apache
- **Arquitetura:** Domain-Driven Design (DDD) com Repository Pattern e Service Layer

---

## Funcionalidades

- Dashboard com KPIs em tempo real e gráficos por situação e departamento
- Cadastro e gestão completa de equipamentos (CRUD com filtros e busca)
- Controle de localização via histórico de transferências entre setores
- Registro e acompanhamento de manutenções
- Gestão de usuários com dois perfis: **Administrador** e **Operacional**
- Gestão de departamentos da organização
- Controle de acesso por middleware de perfil
- API REST com autenticação via Laravel Sanctum

---

## Telas do sistema

### Dashboard
Visão geral do patrimônio com indicadores de total de equipamentos, operacionais, em manutenção e inativos, além de gráficos por situação e por departamento.

![Dashboard](assets/img/public/tela_inicial.png)

---

### Equipamentos
Listagem completa do patrimônio com filtros por situação e setor, busca por tombamento/especificação, e ações de edição e exclusão.

![Equipamentos](assets/img/public/equipamentos.png)

---

### Usuários
Gerenciamento de usuários do sistema com controle de perfil (Administrador / Operacional), vínculo a departamentos e status de conta.

![Usuários](assets/img/public/usuarios.png)

---

### Departamentos
Cadastro dos setores da organização com descrição, localização e status, utilizados para classificar equipamentos e usuários.

![Departamentos](assets/img/public/departamentos.png)

---

## Como executar localmente

**Pré-requisitos:** Docker e Docker Compose instalados.

```bash
# Clone o repositório
git clone https://github.com/denilsude/gestao-ti.git
cd gestao-ti

# Suba os containers
docker compose up -d

# Acesse o sistema em http://localhost:8080
```

Credenciais padrão (seed de desenvolvimento):

| Perfil | E-mail | Senha |
|--------|--------|-------|
| Administrador | admin@gestao-ti.local | password |
| Operacional | operacional@gestao-ti.local | password |

---

## Estrutura do projeto

```
laravel/
├── app/
│   ├── Domain/          # Entidades e interfaces de repositório (DDD)
│   ├── Infrastructure/  # Implementações Eloquent dos repositórios
│   ├── Services/        # Camada de serviço com regras de negócio
│   ├── Http/
│   │   ├── Controllers/
│   │   │   ├── Api/     # Controllers da API REST
│   │   │   └── Web/     # Controllers das views Blade
│   │   └── Resources/   # API Resources para serialização
│   └── Models/
├── resources/views/     # Templates Blade
docker/
├── php/
│   ├── Dockerfile
│   └── entrypoint.sh
docker-compose.yml       # Ambiente de desenvolvimento
docker-compose.prod.yml  # Ambiente de produção
```

---

## Autor

**Denilson Oliveira da Silva**

[![LinkedIn](https://img.shields.io/badge/-LinkedIn-blue?style=flat-square&logo=Linkedin&logoColor=white)](https://www.linkedin.com/in/denilsonso/)
[![GitHub](https://img.shields.io/badge/-GitHub-181717?style=flat-square&logo=github)](https://github.com/denilsude)
