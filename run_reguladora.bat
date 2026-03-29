@echo off
echo =======================================================
echo Instalando/Verificando pacotes necessarios (incluindo openpyxl para Excel)...
echo Aguarde...
python -m pip install --upgrade pip >nul 2>&1
python -m pip install streamlit pandas plotly openpyxl
echo =======================================================
echo Iniciando o Dashboard da Reguladora...
echo =======================================================
echo Feche essa janela para encerrar o dashboard quando quiser.
echo.

:: Iniciar o Streamlit para o app_reguladora (permitindo na rede local)
python -m streamlit run dashboard_reguladora.py --server.address 0.0.0.0
pause
