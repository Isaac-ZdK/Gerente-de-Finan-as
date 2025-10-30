import pandas as pd

print("Bem-vindo ao gerador de tabela de gastos")
print("Utilize esse aplicativo para gerar uma planilha de controle dos seus gastos atuais.")

# entrada dos ganhos
while True:
    try:
        ganhos_totais = float(input("Insira o valor dos seus ganhos atuais: R$ "))
        break
    except ValueError:
        print("Por favor, insira um número válido.")

# entrada dos gastos
print("\nAdicione todos os seus gastos no formato nome=valor (exemplo: aluguel=1200)")
print("Digite 'fim' para encerrar a inserção.\n")

gastos = []
while True:
    entrada = input("Gasto: ")
    if entrada.lower() == "fim":
        break

    if "=" in entrada:
        nome, valor = entrada.split("=")
        try:
            valor = float(valor)
            gastos.append((nome.strip().capitalize(), valor))
        except ValueError:
            print("Valor inválido. Use números no valor do gasto.")
    else:
        print("Formato inválido. Use nome=valor.")

# mostrar gastos antes de calcular
print("\nGastos cadastrados:")
for i, (nome, valor) in enumerate(gastos, start=1):
    print(f"{i}. {nome:<20} R$ {valor:.2f}")

# permitir correções
while True:
    corrigir = input("\nDeseja corrigir algum gasto? (s/n): ").strip().lower()
    if corrigir == "s":
        try:
            num = int(input("Digite o número do gasto que deseja corrigir: "))
            if 1 <= num <= len(gastos):
                nome_antigo, valor_antigo = gastos[num - 1]
                novo_nome = input(f"Novo nome (pressione Enter para manter '{nome_antigo}'): ").strip()
                novo_valor = input(f"Novo valor (pressione Enter para manter {valor_antigo}): ").strip()

                if novo_nome:
                    nome_antigo = novo_nome.capitalize()
                if novo_valor:
                    valor_antigo = float(novo_valor)

                gastos[num - 1] = (nome_antigo, valor_antigo)
                print("✅ Gasto atualizado com sucesso!")
            else:
                print("Número inválido.")
        except ValueError:
            print("Entrada inválida.")
    elif corrigir == "n":
        break
    else:
        print("Digite apenas 's' ou 'n'.")

# cálculo dos gastos
total_gastos = sum(valor for _, valor in gastos)
saldo = ganhos_totais - total_gastos

df = pd.DataFrame(gastos, columns=["Categoria", "Valor"])


# exibir relatório final
print("\nResumo final dos gastos:")
print("-" * 30)
for nome, valor in gastos:
    print(f"{nome:<20} R$ {valor:.2f}")
print("-" * 30)
print(f"{'Total de gastos:':<20} R$ {total_gastos:.2f}")
print(f"{'Saldo restante:':<20} R$ {saldo:.2f}")
user_input = input("deseja criar uma planilha baseada neste dados? se sim digite 'sim' caso não deseje digite 'não'")
if user_input == "sim":

    df.to_excel('planilha de controle gastos.xlsx', index=False)
    print("sua planilha foi criada!!")
elif user_input == "não":
    print("obrigado por usar nosso sitema, tenha um otimo dia")

