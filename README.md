# Ferramentas de Logística — Aplicação Unificada

Aplicação React que une dois projetos em uma única interface com navegação por abas:

## Módulos

### 1. Consolidado TMS x SAP
- Cole dados brutos separados por `|`
- Visualize em tabela com filtro e busca
- Exporte para Excel (.xlsx) ou copie como CSV

### 2. Conversor Intelipost → VTEX
- Faça upload da planilha Intelipost (v2.5)
- Mapeamento automático de colunas (CEP, Prazo, GRIS, Seguro, Pesos)
- Configuração manual de faixas de peso e colunas
- Preview paginado da planilha VTEX gerada
- Download da planilha no formato padrão VTEX

## Como rodar

```bash
npm install
npm run dev
```

Acesse: http://localhost:3000

## Tecnologias
- React 19 + TypeScript
- Vite + Tailwind CSS v4
- xlsx (SheetJS) para leitura e escrita de planilhas
- lucide-react para ícones
