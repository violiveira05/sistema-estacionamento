from datetime import datetime , timedelta
from time import sleep
from openpyxl import Workbook, load_workbook 
import emoji
import math
import os 
print('-'*55)
print('  --'*3,emoji.emojize(':automobile: BEM VINDO AO PARK :automobile:'),' --'*3)
print('-'*55)
print('''                  TABELA DE PREÇOS

                1 HORA --- R$ 10,00
                2 HORAS --- R$ 17,00
                3 HORAS --- R$ 22,00
                ADICIONAIS --- R$ 5,00
                MENSALISTA --- R$ 300,00
''')


ARQUIVO='park.xlsx'

def salvar_saida(linha):
  if os.path.exists(ARQUIVO):
    wb= load_workbook(ARQUIVO)
    ws= wb['historico']
  else:
    wb = Workbook()
    ws= wb.active
    ws.title = 'historico'
    ws.append(['PLACA', 'TIPO','MODELO','ENTRADA','SAIDA','TEMPO_TOTAL','VALOR'])
  ws.append(linha)
  wb.save(ARQUIVO)
vlr_h=5
recebe=0
estacionamento=[]
mensalista=[]
faturamento_total = 0
faturamento_mensalista= 0
faturamento_avulso = 0

print('-'*55)

while True:
  print('''
  [1] Registrar entrada de veiculo
  [2] Registrar saída de veiculo
  [3] Consultar faturamento do dia
  [4] Encerrar o programa''')

  print('')
  opção=int(input('Qual opção deseja prosseguir: '))
  print('-'*55)

  # -------------------------------------------------------------------
  #  OPÇÃO 1: REGISTRAR ENTRADA
  # -------------------------------------------------------------------
  if opção == 1:
    placa=input('Digite a placa do veiculo: ').upper()
    tipo=input('Mensalista (M) ou Avulso (A): ').upper()

    # Verifica se a placa já está dentro do estacionamento
    ja_esta_dentro = False
    for veiculo in estacionamento:
      if veiculo['PLACA'] == placa:
        ja_esta_dentro = True
        break

    if ja_esta_dentro:
      print('Já existe essa placa dentro do estacionamento')
      continue

    # -----------------------------------------------------------------
    #  BLOCO MENSALISTA
    # -----------------------------------------------------------------
    if tipo == 'M':


      cli_mensal= False
      for cliente in mensalista:
        if cliente['PLACA'] == placa:
          cli_mensal = True
          break

      if cli_mensal:
        print('-'*20)
        print('cliente liberado')
        print('-'*20)
      else:
        print('cliente não cadastrado')
        cadastrar=input('Deseja se cadastrar como cliente mensalista Sim (S) ou Não (N): ').upper()

        if cadastrar == 'S':
          mensal_novo= {
            'PLACA':placa,
            'MODELO':input('Digite o modelo: '),
            'COR':input('Digite a cor: '),
          }
          mensalista.append(mensal_novo)
          faturamento_mensalista += 300
          print('Mensalista novo cadastrado!')
        else:
          print('Cadastro recusado. Retornando ao menu principal.')
          continue

      hora_e = input('Horario de entrada (HH:MM): ')
      info = {
        'PLACA': placa,
        'TIPO': 'M',
        'HORA_E':datetime.combine(datetime.today(),datetime.strptime(hora_e, '%H:%M').time()),
        'CLIENTE':'Mensalista',
        'COR': 'N/A'
      }
      estacionamento.append(info)
      print('Entrada de mensalista registrada!')

    # -----------------------------------------------------------------
    #  BLOCO AVULSO
    # -----------------------------------------------------------------
    elif tipo == 'A':
      hora_e = input('Horário de entrada (HH:MM): ')
      info={
        'PLACA':placa,
        'TIPO':'A',
        'HORA_E': datetime.combine(datetime.today(),datetime.strptime(hora_e, '%H:%M').time()),
        'CLIENTE': 'Avulso',
      }
      estacionamento.append(info)
      print('Veículo avulso registrado!')

    else:
      print('OPÇÃO INVÁLIDA! Escolha M ou A')

  # -------------------------------------------------------------------
  # OPÇÃO 2: REGISTRAR SAÍDA
  # -------------------------------------------------------------------
  elif opção == 2:
    placa = input('Digite a placa para liberar a saída: ').upper()

    carro_encontrado = None
    for carro in estacionamento:
      if carro['PLACA'] == placa:
        carro_encontrado = carro
        break

    if carro_encontrado:
      hora_s=input('Horario de saída (HH:MM): ')
      hora_saida= datetime.combine(datetime.today(),datetime.strptime(hora_s, '%H:%M').time())
      hora_e= carro_encontrado['HORA_E']
            
      if hora_saida < hora_e:
        hora_saida = hora_saida + timedelta(days=1)

      hora_f= hora_saida - hora_e

      hora_t= hora_f.total_seconds() /3600

      if carro_encontrado['TIPO'] == 'M':
        valor_pagar = 0.0
      else:
        if hora_t <= 1:
          valor_pagar = 10.0
        elif hora_t <= 2:
          valor_pagar= 17.0
        elif hora_t <= 3:
          valor_pagar= 22.0
        else:
          horas_adicionais = math.ceil(hora_t -3)
          valor_pagar = 22.0 +(horas_adicionais *vlr_h)

      faturamento_avulso += valor_pagar
      salvar_saida([
          carro_encontrado['PLACA'],
          carro_encontrado['TIPO'],
          carro_encontrado['CLIENTE'],
          hora_e,
          hora_saida,
          round(hora_t, 2),
          valor_pagar,
      ])

      total_min = int(hora_f.total_seconds() // 60)
      h, m = divmod(total_min, 60)


      print('-'*55)
      print(f"Veículo {carro_encontrado['CLIENTE']} liberado.")
      print('')
      print(f'Tempo permanência: {h}h{m:02d}min. Valor a pagar R$: {valor_pagar:.2f}')

      salvar_saida([])
      estacionamento.remove(carro_encontrado)

    else:
      print('Veiculo não encontrado')

  # -------------------------------------------------------------------
  # OPÇÃO 3: CONSULTAR FATURAMENTO
  # -------------------------------------------------------------------
  elif opção == 3:
    print('-'*55)
    print(f'O valor do faturamento avulso -> R$:{faturamento_avulso:.2f}')
    print(f'O valor do faturamento mensalita -> R$:{faturamento_mensalista:.2f}')
    faturamento_total = faturamento_mensalista + faturamento_avulso
    print(f'O faturamento total é de -> R${faturamento_total:.2f}')
    print('-'*55)

  # -------------------------------------------------------------------
  # OPÇÃO 4: ENCERRAR O PROGRAMA
  # -------------------------------------------------------------------
  elif opção == 4:
    print('Encerrando programa', end='')
    for _ in range(3):
      sleep(0.5)
      print('.', end='')
    sleep(0.5)
    print(emoji.emojize(' :gear:'))
    print('Programa encerrado com sucesso!')
    break

  # -------------------------------------------------------------------
  # QUALQUER OUTRO NÚMERO
  # -------------------------------------------------------------------
  else:
    print('-'*55)
    print('                  OPÇÃO INVÁLIDA!')
    print('-'*55)



