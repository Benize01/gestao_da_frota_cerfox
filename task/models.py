from django.db import models

#Create your models here.
class importacao(models.Model):
    registro = models.DateTimeField(auto_now_add=True, blank=True)
    def __str__(self):
        return f"{self.id} Importacao - {self.registro}"
    class Meta:
            ordering = ['-registro']
            
class abastecimentos(models.Model):
    Cartao = models.CharField(max_length=16)
    Placa = models.CharField(max_length=7)
    Modelo = models.CharField(max_length=255)
    Data_Hora = models.DateTimeField()
    Motorista = models.CharField(max_length=255)
    Matricula = models.IntegerField()
    Estabelecimento = models.CharField(max_length=6)
    Cidade = models.CharField(max_length=255)
    Quilometragem = models.IntegerField(default=0)
    Servico = models.CharField(max_length=255)
    Valor = models.FloatField()
    Km_Rodados = models.IntegerField()
    Litros = models.FloatField()
    Km_litro = models.FloatField(default=0)
    Valor_Litro = models.FloatField()
    centro_de_custo = models.IntegerField()
    importacao = models.ForeignKey(importacao, on_delete=models.CASCADE)


class centros_de_custos(models.Model):
    codigo = models.IntegerField(3)
    descricao = models.CharField(max_length=255)
    observacoes = models.TextField()   
#abastecimentos_com_importacao_10 = Abastecimento.objects.filter(importacao__id=10)

#abastecimentos_acima_de_50 = Abastecimento.objects.filter(Valor__gt=50)
