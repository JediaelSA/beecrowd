consumo_carro = 12 #km/h
tempo_viagem= int(input())
velocidade=int(input())

distancia= velocidade*tempo_viagem

litros_gastos= distancia/consumo_carro

print(f'{litros_gastos:.3f}')