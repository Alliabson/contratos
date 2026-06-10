import streamlit as st
from docxtpl import DocxTemplate
from num2words import num2words
import io
from datetime import datetime

# Configuração da página
st.set_page_config(page_title="Gerador de Contratos", layout="wide")

st.title("📝 Sistema Próprio de Automação de Contratos")
st.markdown("---")

# ==========================================
# 1. FORMULÁRIO DE DADOS
# ==========================================
st.header("1. Preencha os Dados da Proposta")

col1, col2 = st.columns(2)

with col1:
    st.subheader("👤 Dados do Cliente")
    nome_cliente = st.text_input("Nome Completo / Razão Social")
    cpf_cnpj = st.text_input("CPF ou CNPJ")
    email_cliente = st.text_input("E-mail do Cliente")
    estado_civil = st.selectbox("Estado Civil", ["Solteiro(a)", "Casado(a)", "Divorciado(a)", "Viúvo(a)", "Empresa (PJ)"])
    profissao = st.text_input("Profissão")

with col2:
    st.subheader("💼 Dados do Negócio")
    codigo_negocio = st.text_input("Código do Negócio (Ex: VEND-123)")
    valor_negocio = st.number_input("Valor do Negócio (R$)", min_value=0.0, format="%.2f")
    aplicar_extenso = st.checkbox("Gerar valor por extenso?", value=True)
    data_venda = st.date_input("Data da Venda")
    observacoes = st.text_area("Observações Adicionais")

st.markdown("---")

# ==========================================
# 2. UPLOAD DO TEMPLATE WORD
# ==========================================
st.header("2. Upload do Template do Documento")
st.info("Faça o upload do seu arquivo Word (.docx). Use tags como {{ nome_cliente }} e {{ valor_negocio }} no documento.")

arquivo_template = st.file_uploader("Selecione o modelo em Word", type=["docx"])

# ==========================================
# 3. PROCESSAMENTO E GERAÇÃO
# ==========================================
if arquivo_template:
    st.success("Template carregado com sucesso! Preencha os dados acima e clique no botão abaixo.")
    
    if st.button("🔥 Gerar Documento Final", type="primary"):
        try:
            # Lógica para gerar o valor por extenso (se marcado)
            valor_extenso = ""
            if aplicar_extenso and valor_negocio > 0:
                valor_extenso = num2words(valor_negocio, lang='pt_BR', to='currency')
            
            # Formata o valor monetário para o padrão brasileiro (Ex: 1.500,50)
            valor_formatado = f"R$ {valor_negocio:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
            
            # Mapeamento: Conecta o formulário com as tags do Word
            dados_para_o_word = {
                "codigo_negocio": codigo_negocio,
                "valor_negocio": valor_formatado,
                "valor_extenso": valor_extenso,
                "aplicar_extenso": aplicar_extenso,
                "data_venda": data_venda.strftime("%d/%m/%Y"),
                "nome_cliente": nome_cliente.upper(),
                "cpf_cliente": cpf_cnpj,
                "email_cliente": email_cliente,
                "estado_civil_cliente": estado_civil,
                "profissao_cliente": profissao,
                "observacoes_unidade": observacoes
            }
            
            # Lê o modelo Word enviado pelo usuário
            doc = DocxTemplate(arquivo_template)
            
            # Substitui as tags {{ }} pelos dados preenchidos
            doc.render(dados_para_o_word)
            
            # Salva o arquivo na memória (melhor prática para aplicativos na nuvem)
            buffer = io.BytesIO()
            doc.save(buffer)
            buffer.seek(0)
            
            # Nome do arquivo de saída
            nome_arquivo_saida = f"Contrato_{codigo_negocio}_{nome_cliente.split()[0] if nome_cliente else 'Documento'}.docx"
            
            # Botão para download do arquivo gerado
            st.download_button(
                label="📥 Clique aqui para baixar o Contrato Preenchido",
                data=buffer,
                file_name=nome_arquivo_saida,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
            
            st.balloons()
            
        except Exception as e:
            st.error(f"Ocorreu um erro ao processar o documento: {e}")
