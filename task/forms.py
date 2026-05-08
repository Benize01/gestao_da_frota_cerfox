from django import forms
# from .models import abastecimentos

class UploadXLSForm(forms.Form):
    file = forms.FileField()
    Competência = forms.CharField(max_length=6)
    Referência = forms.CharField(max_length=20)
    Usuário = forms.CharField(max_length=20)
    Nota = forms.CharField(max_length=20)
    Valor_software = forms.FloatField()
    Taxa_bancaria = forms.FloatField()



class RenameXMLForm(forms.Form):
    file = forms.FileField()
