vendedor = input()
salario = float(input())
total_vendas = float(input())
bonus = 15 #Percentual de comissão

comissao = total_vendas * (bonus/100)
total = salario+comissao

print(f'TOTAL = R$ {total:.2f}')