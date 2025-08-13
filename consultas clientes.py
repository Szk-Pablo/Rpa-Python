'''O PROJETO CONSISTE EM, PEGAR OS DADOS NO CLIENTE NA PLANILHA DE CLIENTES, ABRIR O SITE 
E CONFERIR SE FOI PAGO OU SE ESTA ATRASADO, O PASSO 4 E 5 VAO ADICIONANDO OS DADOS EM UMA 
SEGUNDA PLANILHA ATÉ FINALIZAR OS CLIENTES DA PLANILHA DE CLIENTES.
'''

import openpyxl
from selenium import webdriver
from selenium.webdriver.common.by import By
from time import sleep

#1 - Entrar na planilha e extrair o cpf do cliente

planilha_clientes = openpyxl.load_workbook('dados_clientes.xlsx')
pagina_clientes = planilha_clientes['Sheet1']

driver = webdriver.Chrome()
driver.get('https://consultcpf-devaprender.netlify.app/')

for linha in pagina_clientes.iter_rows(min_row=2,values_only=True):
    nome, valor, cpf, vencimento = linha 
    
#2 - Entro no site https://consultcpf-devaprender.netlify.app/ e uso o cpf da planilha para pesquisar o status do 
#pagamento daquele cliente
    
    sleep(5)
    campo_pesquisa = driver.find_element(By.XPATH,"//input[@id='cpfInput']")
    sleep(1)
    campo_pesquisa.clear()
    campo_pesquisa.send_keys(cpf)
    sleep(1)
#3 - Verificar se está em dia ou atrasado
    botao = driver.find_element(By.XPATH, "//button[@class='btn btn-custom btn-lg btn-block mt-3']")
    sleep(1)
    botao.click()
    sleep(4)



    status = driver.find_element(By.XPATH, "//span[@id='statusLabel']")
    if status.text == 'em dia':

    #4 - Se estiver em dia, pegar a data do pagamento e o método do pagamento
        data = driver.find_element(By.XPATH,"//p[@id='paymentDate']")
        metodo_pagamento = driver.find_element(By.XPATH,"//p[@id='paymentMethod']")
        data_pagamento = data.text.split()[3]
        metodo = metodo_pagamento.text.split()[3]

        planilha_fechamento = openpyxl.load_workbook('planilha fechamento.xlsx')
        fechamento = planilha_fechamento['Sheet1']

        pag_fechamento.append([nome, valor, cpf, vencimento, 'em dia', data_pagamento, metodo])

        planilha_fechamento.save('planilha fechamento.xlsx')

    else:
    #5 - Caso contrario, colocar o status como pendente
        planilha_fechamento = openpyxl.load_workbook('planilha fechamento.xlsx')
        pag_fechamento = planilha_fechamento['Sheet1']

        pag_fechamento.append([nome, valor, cpf, vencimento, 'pendente'])
        planilha_fechamento.save('planilha fechamento.xlsx')