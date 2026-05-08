from django.contrib import admin

# Register your models here.

from .models import abastecimentos
from .models import importacao

admin.site.register(abastecimentos)
admin.site.register(importacao)

# # Substitua 'nova_senha' pela nova senha desejada
# admin_user.set_password('nova_senha')
# admin_user.save()
