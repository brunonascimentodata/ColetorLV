# COLETORLV — Leilão VIP Coletor (GUI)

Aplicativo simples em **Tkinter** para coletar lotes do site **Leilão VIP** e exportar para **Excel**.

## Funcionalidades
- Campo para **colar a URL do evento**.
- Botão **Coletar** (faz o request e parse).
- Tabela com as **11 colunas exatas**:
  **Leilão | Status | Categoria | Local | UF | Tipo | Visitas | 1º Leilão | 2º Leilão | Lote | Lances**
- **Exportar Excel** (aba “Lotes” no mesmo layout acima e “ResumoEvento”).
- **Fallback robusto**: se os cards não estiverem no HTML (ex.: carregados via AJAX), o coletor busca os links `/evento/anuncio/...` e extrai os campos a partir de cada anúncio.
- **Ajuda**: abre o WhatsApp configurado na GUI.
- **Logo**: usa `logolv.png` como ícone da janela (opcional).

## Requisitos
- **Windows + Python 3.11+** (funciona no 3.13 também).
- Instale as dependências:
```bash
pip install -r requirements.txt
