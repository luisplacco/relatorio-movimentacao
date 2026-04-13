# Relatório de Movimentação

Aplicação desktop em Python/CustomTkinter para processar relatórios de movimentação de aparelhos, cruzar com estoque de seriais e gerar agrupamentos por fluxo.

## Funcionalidades

- **Carregamento de movimentação**: Suporte a Excel (.xlsx/.xls) e CSV.
- **Auto-carregamento de estoque**: Busca automaticamente CSV de estoque na mesma pasta.
- **Cruzamento de IMEI**: Normaliza IMEIs e cruza com estoque para obter referências APS.
- **Agrupamento por fluxo**: Organiza por origem → destino, com grupos por referência/modelo.
- **Interface expansível**: Cards com detalhes de IMEIs, referências e modelos.
- **Busca e filtros**: Busca por IMEI, referência ou fluxo; filtro por destino e data.
- **Exportação**: TXT simples e XLSX estruturado.
- **Pendências**: Lista aparelhos sem referência encontrada.

## Formato dos Arquivos

### Movimentação (Excel/CSV)
Colunas obrigatórias: `IMEI`, `ORIGEM`, `DESTINO`  
Colunas opcionais: `DATA`, `MODELO`, `MARCA`, `CAPACIDADE`, `IMEI2`

### Estoque (CSV)
Coluna obrigatória: `Serial`  
Colunas para referência: `RFID`, `Produto`, `Codigo Comercial`, `Descricao`

## Instalação

1. Instale Python 3.8+.
2. Clone ou baixe o repositório.
3. Instale dependências:
   ```bash
   pip install -r requirements.txt
   ```
4. Execute:
   ```bash
   python relatorio_app.py
   ```

## Como Usar

1. **Selecione movimentação**: Clique em "📂 Selecionar movimentação" e escolha o arquivo Excel/CSV.
2. **Confirme estoque**: O app tenta carregar automaticamente o CSV de estoque mais recente.
3. **Configure filtros**: Selecione destino e data opcional.
4. **Gere relatório**: Clique em "⚡ Gerar Relatório".
5. **Explore resultados**: Expanda cards, copie IMEIs/referências, busque termos.
6. **Exporte**: Use "📄 Exportar TXT" ou "📊 Exportar XLSX".
7. **Verifique pendências**: Clique em "⚠️ Sem referência" para ver aparelhos sem referência.

## Geração do Executável

Para criar um .exe standalone:

1. Instale PyInstaller:
   ```bash
   pip install pyinstaller
   ```
2. Execute:
   ```bash
   pyinstaller --onefile --windowed relatorio_app.py
   ```
3. O executável estará em `dist/relatorio_app.exe`.

## Atalhos

- **Ctrl+F**: Focar na busca.
- **Esc**: Limpar busca.
- **Abrir todos/Fechar todos**: Expandir/recolher cards.

## Desenvolvimento

- **Interface**: CustomTkinter para UI moderna.
- **Processamento**: Pandas para manipulação de dados.
- **IMEI**: Normalização para remover formatação científica e inconsistências.
- **Referência**: Prioriza códigos APS, depois outros campos.

## Suporte

Para dúvidas ou bugs, verifique os formatos dos arquivos e logs de erro.