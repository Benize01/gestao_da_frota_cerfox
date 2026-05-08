from django.shortcuts import render, get_object_or_404, redirect
from django.http import HttpResponse
from .forms import UploadXLSForm
from .forms import RenameXMLForm
from openpyxl import load_workbook
import pandas as pd
from .models import abastecimentos
from .models import importacao
from datetime import datetime    
from django.template import loader
import xml.etree.ElementTree as ET
import os
from zipfile import ZipFile
from io import BytesIO



def formXML(request):
    formXML = RenameXMLForm()
    return render(request, 'principal.html', {'formXML': formXML})

def import_view(request):
    if request.method == 'POST':
        form = UploadXLSForm(request.POST, request.FILES)
        refer = request.POST.get('Competência')
        Referência = request.POST.get('Referência')
        Usuário = request.POST.get('Usuário')
        Nota = request.POST.get('Nota')
        Software = request.POST.get('Valor_software')
        Taxa = request.POST.get('Taxa_bancaria')
        if form.is_valid():
            registro_importacao = importacao()
            registro_importacao.save()     
            xls_file = form.cleaned_data['file']
            xls_data = pd.read_excel(xls_file)
            xls_data['CONTA CONTÁBIL'] = ''
            xls_data['HISTORICO'] = ''
            xls_data['NOTA'] = Nota
            xls_data['Referência'] = "COMB" + str(refer) + " "
            #VLR. REF. NOTA TICKET  44142235 COMBUSTIVEL MARÇO V. 83
            response = HttpResponse(content_type = 'text/plain')
            response['Content-Disposition'] = 'attachment; filename="importacao_comb_e2adm.txt"'

            primeira_linha = "C00000" + str(Referência) + str(Referência[-8:]) + Usuário.upper() + "\n"
            response.write(primeira_linha)
            for index, row in xls_data.iterrows():
                if row['Placa'] == 'ITO6G43':
                    row['CONTA CONTÁBIL'] = '7383'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 72"
                elif row['Placa'] == 'ITV4107':
                    row['CONTA CONTÁBIL'] = '9886'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 75"
                elif row['Placa'] == 'IUA1373':
                    row['CONTA CONTÁBIL'] = '19209'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 83"
                elif row['Placa'] == 'IUT7157':
                    row['CONTA CONTÁBIL'] = '9886'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 86"
                elif row['Placa'] == 'IUT7191':
                    row['CONTA CONTÁBIL'] = '11984'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 87"
                elif row['Placa'] == 'HJA8H52':
                    row['CONTA CONTÁBIL'] = '11544'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 88"
                elif row['Placa'] == 'HNO4765':
                    row['CONTA CONTÁBIL'] = '7387'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 89"
                elif row['Placa'] == 'AUK5905':
                    row['CONTA CONTÁBIL'] = '11679'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 95"
                elif row['Placa'] == 'IWN2120':
                    row['CONTA CONTÁBIL'] = '9886'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 97"
                elif row['Placa'] == 'IWN2122':
                    row['CONTA CONTÁBIL'] = '12128'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 98"
                elif row['Placa'] == 'IWQ9859':
                    row['CONTA CONTÁBIL'] = '12272'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 100"
                elif row['Placa'] == 'IWQ9952':
                    row['CONTA CONTÁBIL'] = '11984'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 101"
                elif row['Placa'] == 'IWW3061':
                    row['CONTA CONTÁBIL'] = '11984'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 106"
                elif row['Placa'] == 'IWW3A67':
                    row['CONTA CONTÁBIL'] = '7383'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 107"
                elif row['Placa'] == 'IXS3291':
                    row['CONTA CONTÁBIL'] = '12128'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 109"
                elif row['Placa'] == 'IXS2657':
                    row['CONTA CONTÁBIL'] = '11984'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 110"
                elif row['Placa'] == 'IXV8547':
                    row['CONTA CONTÁBIL'] = '12128'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 111"
                elif row['Placa'] == 'IXX1783':
                    row['CONTA CONTÁBIL'] = '20618'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 113"
                elif row['Placa'] == 'IRR7506':
                    row['CONTA CONTÁBIL'] = '7383'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 114"
                elif row['Placa'] == 'MLN1B61':
                    row['CONTA CONTÁBIL'] = '7383'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 115"
                elif row['Placa'] == 'FKN4992':
                    row['CONTA CONTÁBIL'] = '7383'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 117"
                elif row['Placa'] == 'IZB8F36':
                    row['CONTA CONTÁBIL'] = '9886'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 120"
                elif row['Placa'] == 'IZE0C60':
                    row['CONTA CONTÁBIL'] = '12128'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 122"
                elif row['Placa'] == 'IZE0B43':
                    row['CONTA CONTÁBIL'] = '9886'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 123"
                elif row['Placa'] == 'IZF0J59':
                    row['CONTA CONTÁBIL'] = '7383'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 125"
                elif row['Placa'] == 'IZF1A17':
                    row['CONTA CONTÁBIL'] = '7383'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 126"
                elif row['Placa'] == 'IZH2I92':
                    row['CONTA CONTÁBIL'] = '12272'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 127"
                elif row['Placa'] == 'IZL6A79':
                    row['CONTA CONTÁBIL'] = '9886'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 129"
                elif row['Placa'] == 'IZP5H05':
                    row['CONTA CONTÁBIL'] = '9886'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 130"
                elif row['Placa'] == 'IZU5J87':
                    row['CONTA CONTÁBIL'] = '11984'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 132"
                elif row['Placa'] == 'IZU5J46':
                    row['CONTA CONTÁBIL'] = '9886'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 133"
                elif row['Placa'] == 'MOU1D07':
                    row['CONTA CONTÁBIL'] = '19209'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 135"
                elif row['Placa'] == 'JAI4G91':
                    row['CONTA CONTÁBIL'] = '20618'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 137"
                elif row['Placa'] == 'JAK8H39':
                    row['CONTA CONTÁBIL'] = '9886'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 139"
                elif row['Placa'] == 'JAT1B63':
                    row['CONTA CONTÁBIL'] = '7387'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 140"
                elif row['Placa'] == 'MBM2A04':
                    row['CONTA CONTÁBIL'] = '19209'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 141"
                elif row['Placa'] == 'JBC5A82':
                    row['CONTA CONTÁBIL'] = '12272'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 142"
                elif row['Placa'] == 'JBC6J56':
                    row['CONTA CONTÁBIL'] = '7382'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 148"
                elif row['Placa'] == 'JBE2F58':
                    row['CONTA CONTÁBIL'] = '7383'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 149"
                elif row['Placa'] == 'JBD2E26':
                    row['CONTA CONTÁBIL'] = '8630'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 151"
                elif row['Placa'] == 'JBE4H89':
                    row['CONTA CONTÁBIL'] = '7382'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 157"
                elif row['Placa'] == 'JBT1D15':
                    row['CONTA CONTÁBIL'] = '12272'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 165"
                elif row['Placa'] == 'JBT1D04':
                    row['CONTA CONTÁBIL'] = '7383'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 166"
                elif row['Placa'] == 'JBU9B04':
                    row['CONTA CONTÁBIL'] = '12128'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 169"
                elif row['Placa'] == 'JBY2G61':
                    row['CONTA CONTÁBIL'] = '11984'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 170"
                elif row['Placa'] == 'SHS0B11':
                    row['CONTA CONTÁBIL'] = '19209'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 172"
                elif row['Placa'] == 'SHS0B10':
                    row['CONTA CONTÁBIL'] = '19209'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 173"
                elif row['Placa'] == 'JCB9D52':
                    row['CONTA CONTÁBIL'] = '12128'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 174"
                elif row['Placa'] == 'JCC5B99':
                    row['CONTA CONTÁBIL'] = '7384'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 175"
                elif row['Placa'] == 'ROC0001':
                    row['CONTA CONTÁBIL'] = '19237'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " ROÇADEIRA"
                elif row['Placa'] == 'ADM0001':
                    row['CONTA CONTÁBIL'] = '1541'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " GERADOR"
                elif row['Placa'] == 'EMP0001':
                    row['CONTA CONTÁBIL'] = '1541'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " EMPILHADEIRA"
                elif row['Placa'] == 'JCF4E64':
                    row['CONTA CONTÁBIL'] = '12128'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 176"
                elif row['Placa'] == 'JCU2J11':
                    row['CONTA CONTÁBIL'] = '9886'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 188"
                elif row['Placa'] == 'JCU3B00':
                    row['CONTA CONTÁBIL'] = '9886'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 189"
                elif row['Placa'] == 'JCU3C61':
                    row['CONTA CONTÁBIL'] = '9886'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 190"
                elif row['Placa'] == 'JCS2D11':
                    row['CONTA CONTÁBIL'] = '8632'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 191"
                elif row['Placa'] == 'JCU6J53':
                    row['CONTA CONTÁBIL'] = '8630'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 204"
                elif row['Placa'] == 'TQO3H18':
                    row['CONTA CONTÁBIL'] = '11814'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 206"
                elif row['Placa'] == 'JDJ8F10':
                    row['CONTA CONTÁBIL'] = '7383'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 210"
                elif row['Placa'] == 'JDN3G18':
                    row['CONTA CONTÁBIL'] = '7383'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 211"
                elif row['Placa'] == 'JDL2I91':
                    row['CONTA CONTÁBIL'] = '12128'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 213"
                elif row['Placa'] == 'JDJ3G27':
                    row['CONTA CONTÁBIL'] = '8632'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 216"
                elif row['Placa'] == 'JDM2C47':
                    row['CONTA CONTÁBIL'] = '20134'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 218"
                elif row['Placa'] == 'JDM3D63':
                    row['CONTA CONTÁBIL'] = '8630'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 219"
                elif row['Placa'] == 'TQU0A79':
                    row['CONTA CONTÁBIL'] = '8632'
                    row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " COMBUSTIVEL " + refer + " V. 225"
                else:
                    row['CONTA CONTÁBIL'] = 'Não cadastrado'
                if row["Servico"] == 'Oleo':
                    if row["Placa"] == 'ITO6G43':
                        row['CONTA CONTÁBIL'] = '7419'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 72"
                    if row["Placa"] == 'ITV4107':
                        row['CONTA CONTÁBIL'] = '9922'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 75"
                    elif row['Placa'] == 'IUA1373':
                        row['CONTA CONTÁBIL'] = '19239'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 83"
                    elif row['Placa'] == 'IUT7157':
                        row['CONTA CONTÁBIL'] = '9922'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 86"
                    elif row['Placa'] == 'IUT7191':
                        row['CONTA CONTÁBIL'] = '12025'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 87"
                    elif row['Placa'] == 'HJA8H52':
                        row['CONTA CONTÁBIL'] = '11548'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 88"
                    elif row['Placa'] == 'HNO4765':
                        row['CONTA CONTÁBIL'] = '7423'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 89"
                    elif row['Placa'] == 'AUK5905':
                        row['CONTA CONTÁBIL'] = '11683'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 95"
                    elif row['Placa'] == 'IWN2120':
                        row['CONTA CONTÁBIL'] = '9922'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 97"
                    elif row['Placa'] == 'IWN2122':
                        row['CONTA CONTÁBIL'] = '12169'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 98"
                    elif row['Placa'] == 'IWQ9859':
                        row['CONTA CONTÁBIL'] = '12313'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 100"
                    elif row['Placa'] == 'IWQ9952':
                        row['CONTA CONTÁBIL'] = '12025'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 101"
                    elif row['Placa'] == 'IWW3061':
                        row['CONTA CONTÁBIL'] = '12025'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 106"
                    elif row['Placa'] == 'IWW3A67':
                        row['CONTA CONTÁBIL'] = '7419'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 107"
                    elif row['Placa'] == 'IXS3291':
                        row['CONTA CONTÁBIL'] = '12169'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 109"
                    elif row['Placa'] == 'IXS2657':
                        row['CONTA CONTÁBIL'] = '12025'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 110"
                    elif row['Placa'] == 'IXV8547':
                        row['CONTA CONTÁBIL'] = '12169'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 111"
                    elif row['Placa'] == 'IXX1783':
                        row['CONTA CONTÁBIL'] = '20626'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 113"
                    elif row['Placa'] == 'IRR7506':
                        row['CONTA CONTÁBIL'] = '7419'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 114"
                    elif row['Placa'] == 'MLN1B61':
                        row['CONTA CONTÁBIL'] = '7419'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 115"
                    elif row['Placa'] == 'FKN4992':
                        row['CONTA CONTÁBIL'] = '7419'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 117"
                    elif row['Placa'] == 'IZB8F36':
                        row['CONTA CONTÁBIL'] = '9922'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 120"
                    elif row['Placa'] == 'IZE0C60':
                        row['CONTA CONTÁBIL'] = '12169'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 122"
                    elif row['Placa'] == 'IZE0B43':
                        row['CONTA CONTÁBIL'] = '9922'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 123"
                    elif row['Placa'] == 'IZF0J59':
                        row['CONTA CONTÁBIL'] = '7419'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 125"
                    elif row['Placa'] == 'IZF1A17':
                        row['CONTA CONTÁBIL'] = '7419'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 126"
                    elif row['Placa'] == 'IZH2I92':
                        row['CONTA CONTÁBIL'] = '12313'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 127"
                    elif row['Placa'] == 'IZL6A79':
                        row['CONTA CONTÁBIL'] = '9922'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 129"
                    elif row['Placa'] == 'IZP5H05':
                        row['CONTA CONTÁBIL'] = '9922'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 130"
                    elif row['Placa'] == 'IZU5J87':
                        row['CONTA CONTÁBIL'] = '12025'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 132"
                    elif row['Placa'] == 'IZU5J46':
                        row['CONTA CONTÁBIL'] = '9922'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 133"
                    elif row['Placa'] == 'MOU1D07':
                        row['CONTA CONTÁBIL'] = '19239'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 135"
                    elif row['Placa'] == 'JAI4G91':
                        row['CONTA CONTÁBIL'] = '20626'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 137"
                    elif row['Placa'] == 'JAK8H39':
                        row['CONTA CONTÁBIL'] = '9922'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 139"
                    elif row['Placa'] == 'JAT1B63':
                        row['CONTA CONTÁBIL'] = '7423'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 140"
                    elif row['Placa'] == 'MBM2A04':
                        row['CONTA CONTÁBIL'] = '19239'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 141"
                    elif row['Placa'] == 'JBC5A82':
                        row['CONTA CONTÁBIL'] = '12313'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 142"
                    elif row['Placa'] == 'JBC6J56':
                        row['CONTA CONTÁBIL'] = '7418'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 148"
                    elif row['Placa'] == 'JBE2F58':
                        row['CONTA CONTÁBIL'] = '7419'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 149"
                    elif row['Placa'] == 'JBD2E26':
                        row['CONTA CONTÁBIL'] = '8658'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 151"
                    elif row['Placa'] == 'JBE4H89':
                        row['CONTA CONTÁBIL'] = '7418'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 157"
                    elif row['Placa'] == 'JBT1D15':
                        row['CONTA CONTÁBIL'] = '12313'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 165"
                    elif row['Placa'] == 'JBT1D04':
                        row['CONTA CONTÁBIL'] = '7419'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 166"
                    elif row['Placa'] == 'JBU9B04':
                        row['CONTA CONTÁBIL'] = '12169'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 169"
                    elif row['Placa'] == 'JBY2G61':
                        row['CONTA CONTÁBIL'] = '12025'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 170"
                    elif row['Placa'] == 'SHS0B11':
                        row['CONTA CONTÁBIL'] = '19239'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 172"
                    elif row['Placa'] == 'SHS0B10':
                        row['CONTA CONTÁBIL'] = '19239'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 173"
                    elif row['Placa'] == 'JCB9D52':
                        row['CONTA CONTÁBIL'] = '12169'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 174"
                    elif row['Placa'] == 'JCC5B99':
                        row['CONTA CONTÁBIL'] = '7420'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 175"
                    elif row['Placa'] == 'JCF4E64':
                        row['CONTA CONTÁBIL'] = '12169'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 176"
                    elif row['Placa'] == 'JCU2J11':
                        row['CONTA CONTÁBIL'] = '9922'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 188"
                    elif row['Placa'] == 'JCU3B00':
                        row['CONTA CONTÁBIL'] = '9922'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 189"
                    elif row['Placa'] == 'JCU3C61':
                        row['CONTA CONTÁBIL'] = '9922'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 190"
                    elif row['Placa'] == 'JCS2D11':
                        row['CONTA CONTÁBIL'] = '8660'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 191"
                    elif row['Placa'] == 'JCU6J53':
                        row['CONTA CONTÁBIL'] = '8658'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 204"
                    elif row['Placa'] == 'JDJ3G27':
                        row['CONTA CONTÁBIL'] = '8660'
                        row['HISTORICO'] = "VLR. REF. NOTA TICKET " + row['NOTA'] + " ÓLEO " + refer + " V. 216"
                    else:
                        row['CONTA CONTÁBIL'] = 'Não cadastrado'

                zeros = ""
                if len(str(row["CONTA CONTÁBIL"])) == 4:
                    zeros = "00000"
                if len(str(row["CONTA CONTÁBIL"])) == 5:
                    zeros = "0000"
                if len(str(row["CONTA CONTÁBIL"])) == 6:
                    zeros = "000"

                valor = str(row['Valor'])
                partes = str(valor).split('.')[1]
                if len(partes) == 1:
                    valor = valor.replace(".", "") + "0"
                    valor = "0" * (15 - len(valor)) + valor
                    print(valor)
                else:
                    valor = valor.replace(".", "")
                    valor = "0" * (15 - len(valor)) + valor
                nf = row["NOTA"]
                tamanho_nf = len(str(nf))
                diferenca_tamanho_nf = (8 - tamanho_nf) * "0"
            
                espacos3 = " " * 3
                
                linha = "D1" + zeros + str(row["CONTA CONTÁBIL"]) + "                     " +"0"+ valor + row["Referência"] + "  " + diferenca_tamanho_nf+str(row["NOTA"]) + espacos3 + "0000102" + row["HISTORICO"]
                linha2 = "D2000004491" + "                     " + valor + row["Referência"] + "  " + diferenca_tamanho_nf+str(row["NOTA"]) + espacos3 + "0000102" + row["HISTORICO"]
                
                response.write("D1"+ zeros + str(row["CONTA CONTÁBIL"]) + "                     " + valor + row["Referência"] + "  " + diferenca_tamanho_nf+str(row["NOTA"])+espacos3 + "0000102" + row["HISTORICO"] + "\n")
                response.write(linha2 +"\n"  )
                
                registro_abastecimento = abastecimentos(Cartao = row['Cartao'], Placa = row['Placa'], Modelo = row['Modelo'], Data_Hora=row['Data/Hora'], Motorista=row['Motorista'], Matricula=row['Matricula'], Estabelecimento= row['Estabelecimento'], Cidade=row['Cidade'], Quilometragem=row['Quilometragem'], Servico=row['Servico'], Valor=row['Valor'], Km_Rodados=row['Km Rodados'], Litros=row['Litros'], Km_litro=row['Km/litro'], Valor_Litro=row['Valor/Litro'], centro_de_custo=row['InformacaoAdicional1Veiculo'], importacao=registro_importacao)
                registro_abastecimento.save()
                
            valor_total_software = float(Software)
            valor_taxa_bancaria = float(Taxa)
            df_tabela_comb = pd.read_excel(xls_file)
            df_tabela_comb = df_tabela_comb.dropna(how='all', axis=1)
            df_tabela_software = df_tabela_comb[['Placa', 'Valor']].copy()
            df = pd.DataFrame(df_tabela_software)
            nova_tabela = df.groupby('Placa').sum().reset_index()
            valor_total_comb = nova_tabela['Valor'].sum()
            nova_tabela['Software'] = nova_tabela['Valor'] * valor_total_software / valor_total_comb
            nova_tabela['Conta'] = ''
            nova_tabela['Cc'] = ''


            nova_tabela.loc[nova_tabela['Placa'] == 'AUK5905', 'Conta'] = '11701'
            nova_tabela.loc[nova_tabela['Placa'] == 'AUK5905', 'Cc'] = '372'

            nova_tabela.loc[nova_tabela['Placa'] == 'FKN4992', 'Conta'] = '7582'
            nova_tabela.loc[nova_tabela['Placa'] == 'FKN4992', 'Cc'] = '330'

            nova_tabela.loc[nova_tabela['Placa'] == 'HJA8H52', 'Conta'] = '11566'
            nova_tabela.loc[nova_tabela['Placa'] == 'HJA8H52', 'Cc'] = '371'

            nova_tabela.loc[nova_tabela['Placa'] == 'IRR7506', 'Conta'] = '7582'
            nova_tabela.loc[nova_tabela['Placa'] == 'IRR7506', 'Cc'] = '330'

            nova_tabela.loc[nova_tabela['Placa'] == 'ITO6G43', 'Conta'] = '7582'
            nova_tabela.loc[nova_tabela['Placa'] == 'ITO6G43', 'Cc'] = '330'

            nova_tabela.loc[nova_tabela['Placa'] == 'ITV4107', 'Conta'] = '10036'
            nova_tabela.loc[nova_tabela['Placa'] == 'ITV4107', 'Cc'] = '338'

            nova_tabela.loc[nova_tabela['Placa'] == 'IUA1373', 'Conta'] = '19184'
            nova_tabela.loc[nova_tabela['Placa'] == 'IUA1373', 'Cc'] = '334'

            nova_tabela.loc[nova_tabela['Placa'] == 'IUT7157', 'Conta'] = '10036'
            nova_tabela.loc[nova_tabela['Placa'] == 'IUT7157', 'Cc'] = '338'

            nova_tabela.loc[nova_tabela['Placa'] == 'IUT7191', 'Conta'] = '12100'
            nova_tabela.loc[nova_tabela['Placa'] == 'IUT7191', 'Cc'] = '331'

            nova_tabela.loc[nova_tabela['Placa'] == 'IWN2120', 'Conta'] = '10036'
            nova_tabela.loc[nova_tabela['Placa'] == 'IWN2120', 'Cc'] = '338'

            nova_tabela.loc[nova_tabela['Placa'] == 'IWN2122', 'Conta'] = '12244'
            nova_tabela.loc[nova_tabela['Placa'] == 'IWN2122', 'Cc'] = '332'

            nova_tabela.loc[nova_tabela['Placa'] == 'IWQ9859', 'Conta'] = '12388'
            nova_tabela.loc[nova_tabela['Placa'] == 'IWQ9859', 'Cc'] = '333'

            nova_tabela.loc[nova_tabela['Placa'] == 'IWQ9952', 'Conta'] = '12100'
            nova_tabela.loc[nova_tabela['Placa'] == 'IWQ9952', 'Cc'] = '331'

            nova_tabela.loc[nova_tabela['Placa'] == 'IXS2657', 'Conta'] = '12100'
            nova_tabela.loc[nova_tabela['Placa'] == 'IXS2657', 'Cc'] = '331'

            nova_tabela.loc[nova_tabela['Placa'] == 'IWW3061', 'Conta'] = '12100'
            nova_tabela.loc[nova_tabela['Placa'] == 'IWW3061', 'Cc'] = '331'

            nova_tabela.loc[nova_tabela['Placa'] == 'IXS3291', 'Conta'] = '12244'
            nova_tabela.loc[nova_tabela['Placa'] == 'IXS3291', 'Cc'] = '332'

            nova_tabela.loc[nova_tabela['Placa'] == 'IXV8547', 'Conta'] = '12244'
            nova_tabela.loc[nova_tabela['Placa'] == 'IXV8547', 'Cc'] = '332'

            nova_tabela.loc[nova_tabela['Placa'] == 'IXX1783', 'Conta'] = '20652'
            nova_tabela.loc[nova_tabela['Placa'] == 'IXX1783', 'Cc'] = '432'

            nova_tabela.loc[nova_tabela['Placa'] == 'IZB8F36', 'Conta'] = '10036'
            nova_tabela.loc[nova_tabela['Placa'] == 'IZB8F36', 'Cc'] = '338'

            nova_tabela.loc[nova_tabela['Placa'] == 'IZE0B43', 'Conta'] = '10036'
            nova_tabela.loc[nova_tabela['Placa'] == 'IZE0B43', 'Cc'] = '338'

            nova_tabela.loc[nova_tabela['Placa'] == 'IZE0C60', 'Conta'] = '12244'
            nova_tabela.loc[nova_tabela['Placa'] == 'IZE0C60', 'Cc'] = '332'

            nova_tabela.loc[nova_tabela['Placa'] == 'IZF0J59', 'Conta'] = '7582'
            nova_tabela.loc[nova_tabela['Placa'] == 'IZF0J59', 'Cc'] = '330'

            nova_tabela.loc[nova_tabela['Placa'] == 'IZF1A17', 'Conta'] = '7582'
            nova_tabela.loc[nova_tabela['Placa'] == 'IZF1A17', 'Cc'] = '330'

            nova_tabela.loc[nova_tabela['Placa'] == 'IZH2I92', 'Conta'] = '12388'
            nova_tabela.loc[nova_tabela['Placa'] == 'IZH2I92', 'Cc'] = '333'

            nova_tabela.loc[nova_tabela['Placa'] == 'IZL6A79', 'Conta'] = '10036'
            nova_tabela.loc[nova_tabela['Placa'] == 'IZL6A79', 'Cc'] = '338'

            nova_tabela.loc[nova_tabela['Placa'] == 'IZP5H05', 'Conta'] = '10036'
            nova_tabela.loc[nova_tabela['Placa'] == 'IZP5H05', 'Cc'] = '338'

            nova_tabela.loc[nova_tabela['Placa'] == 'IZU5J46', 'Conta'] = '10036'
            nova_tabela.loc[nova_tabela['Placa'] == 'IZU5J46', 'Cc'] = '338'

            nova_tabela.loc[nova_tabela['Placa'] == 'IZU5J87', 'Conta'] = '12100'
            nova_tabela.loc[nova_tabela['Placa'] == 'IZU5J87', 'Cc'] = '331'

            nova_tabela.loc[nova_tabela['Placa'] == 'JAI4G91', 'Conta'] = '20652'
            nova_tabela.loc[nova_tabela['Placa'] == 'JAI4G91', 'Cc'] = '432'

            nova_tabela.loc[nova_tabela['Placa'] == 'JAK8H39', 'Conta'] = '10036'
            nova_tabela.loc[nova_tabela['Placa'] == 'JAK8H39', 'Cc'] = '338'

            nova_tabela.loc[nova_tabela['Placa'] == 'JAT1B63', 'Conta'] = '7586'
            nova_tabela.loc[nova_tabela['Placa'] == 'JAT1B63', 'Cc'] = '370'

            nova_tabela.loc[nova_tabela['Placa'] == 'JBC5A82', 'Conta'] = '12388'
            nova_tabela.loc[nova_tabela['Placa'] == 'JBC5A82', 'Cc'] = '333'
                
            nova_tabela.loc[nova_tabela['Placa'] == 'JBC6J56', 'Conta'] = '7581'
            nova_tabela.loc[nova_tabela['Placa'] == 'JBC6J56', 'Cc'] = '320'

            nova_tabela.loc[nova_tabela['Placa'] == 'JBD2E26', 'Conta'] = '8750'
            nova_tabela.loc[nova_tabela['Placa'] == 'JBD2E26', 'Cc'] = '410'

            nova_tabela.loc[nova_tabela['Placa'] == 'JBE2F58', 'Conta'] = '7582'
            nova_tabela.loc[nova_tabela['Placa'] == 'JBE2F58', 'Cc'] = '330'

            nova_tabela.loc[nova_tabela['Placa'] == 'JBE4H89', 'Conta'] = '7581'
            nova_tabela.loc[nova_tabela['Placa'] == 'JBE4H89', 'Cc'] = '320'

            nova_tabela.loc[nova_tabela['Placa'] == 'JBT1D04', 'Conta'] = '7582'
            nova_tabela.loc[nova_tabela['Placa'] == 'JBT1D04', 'Cc'] = '330'

            nova_tabela.loc[nova_tabela['Placa'] == 'JBT1D15', 'Conta'] = '12388'
            nova_tabela.loc[nova_tabela['Placa'] == 'JBT1D15', 'Cc'] = '333'

            nova_tabela.loc[nova_tabela['Placa'] == 'JBU9B04', 'Conta'] = '12244'
            nova_tabela.loc[nova_tabela['Placa'] == 'JBU9B04', 'Cc'] = '332'

            nova_tabela.loc[nova_tabela['Placa'] == 'JBY2G61', 'Conta'] = '12100'
            nova_tabela.loc[nova_tabela['Placa'] == 'JBY2G61', 'Cc'] = '331'

            nova_tabela.loc[nova_tabela['Placa'] == 'MBM2A04', 'Conta'] = '19184'
            nova_tabela.loc[nova_tabela['Placa'] == 'MBM2A04', 'Cc'] = '334'

            nova_tabela.loc[nova_tabela['Placa'] == 'MOU1D07', 'Conta'] = '19184'
            nova_tabela.loc[nova_tabela['Placa'] == 'MOU1D07', 'Cc'] = '334'

            nova_tabela.loc[nova_tabela['Placa'] == 'ROC0001', 'Conta'] = '19184'
            nova_tabela.loc[nova_tabela['Placa'] == 'ROC0001', 'Cc'] = '334'

            nova_tabela.loc[nova_tabela['Placa'] == 'HNO4765', 'Conta'] = '7586'
            nova_tabela.loc[nova_tabela['Placa'] == 'HNO4765', 'Cc'] = '370'

            nova_tabela.loc[nova_tabela['Placa'] == 'IWW3A67', 'Conta'] = '7582'
            nova_tabela.loc[nova_tabela['Placa'] == 'IWW3A67', 'Cc'] = '330'

            nova_tabela.loc[nova_tabela['Placa'] == 'MLN1B61', 'Conta'] = '7582'
            nova_tabela.loc[nova_tabela['Placa'] == 'MLN1B61', 'Cc'] = '330'

            nova_tabela.loc[nova_tabela['Placa'] == 'SHS0B10', 'Conta'] = '19184'
            nova_tabela.loc[nova_tabela['Placa'] == 'SHS0B10', 'Cc'] = '334'

            nova_tabela.loc[nova_tabela['Placa'] == 'SHS0B11', 'Conta'] = '19184'
            nova_tabela.loc[nova_tabela['Placa'] == 'SHS0B11', 'Cc'] = '334'

            nova_tabela.loc[nova_tabela['Placa'] == 'JCB9D52', 'Conta'] = '12244'
            nova_tabela.loc[nova_tabela['Placa'] == 'JCB9D52', 'Cc'] = '332'

            nova_tabela.loc[nova_tabela['Placa'] == 'JCC5B99', 'Conta'] = '7583'
            nova_tabela.loc[nova_tabela['Placa'] == 'JCC5B99', 'Cc'] = '340'

            nova_tabela.loc[nova_tabela['Placa'] == 'ADM0001', 'Conta'] = '8752'
            nova_tabela.loc[nova_tabela['Placa'] == 'ADM0001', 'Cc'] = '430'

            nova_tabela.loc[nova_tabela['Placa'] == 'EMP0001', 'Conta'] = '8752'
            nova_tabela.loc[nova_tabela['Placa'] == 'EMP0001', 'Cc'] = '430'

            nova_tabela.loc[nova_tabela['Placa'] == 'JCF4E64', 'Conta'] = '12244'
            nova_tabela.loc[nova_tabela['Placa'] == 'JCF4E64', 'Cc'] = '332'
            
            nova_tabela.loc[nova_tabela['Placa'] == 'JCU2J11', 'Conta'] = '10036'
            nova_tabela.loc[nova_tabela['Placa'] == 'JCU2J11', 'Cc'] = '338'

            nova_tabela.loc[nova_tabela['Placa'] == 'JCU3B00', 'Conta'] = '10036'
            nova_tabela.loc[nova_tabela['Placa'] == 'JCU3B00', 'Cc'] = '338'

            nova_tabela.loc[nova_tabela['Placa'] == 'JCS2D11', 'Conta'] = '8752'
            nova_tabela.loc[nova_tabela['Placa'] == 'JCS2D11', 'Cc'] = '430'

            nova_tabela.loc[nova_tabela['Placa'] == 'JCU6J53', 'Conta'] = '8750'
            nova_tabela.loc[nova_tabela['Placa'] == 'JCU6J53', 'Cc'] = '410'

            nova_tabela.loc[nova_tabela['Placa'] == 'JCU3C61', 'Conta'] = '10036'
            nova_tabela.loc[nova_tabela['Placa'] == 'JCU3C61', 'Cc'] = '338'

            nova_tabela.loc[nova_tabela['Placa'] == 'TQO3H18', 'Conta'] = '11836'
            nova_tabela.loc[nova_tabela['Placa'] == 'TQO3H18', 'Cc'] = '373'

            nova_tabela.loc[nova_tabela['Placa'] == 'JDJ8F10', 'Conta'] = '7582'
            nova_tabela.loc[nova_tabela['Placa'] == 'JDJ8F10', 'Cc'] = '330'

            nova_tabela.loc[nova_tabela['Placa'] == 'JDN3G18', 'Conta'] = '7582'
            nova_tabela.loc[nova_tabela['Placa'] == 'JDN3G18', 'Cc'] = '330'

            nova_tabela.loc[nova_tabela['Placa'] == 'JDL2I91', 'Conta'] = '12244'
            nova_tabela.loc[nova_tabela['Placa'] == 'JDL2I91', 'Cc'] = '332'

            nova_tabela.loc[nova_tabela['Placa'] == 'JDM2C47', 'Conta'] = '20309'
            nova_tabela.loc[nova_tabela['Placa'] == 'JDM2C47', 'Cc'] = '382'

            nova_tabela.loc[nova_tabela['Placa'] == 'JDM3D63', 'Conta'] = '8750'
            nova_tabela.loc[nova_tabela['Placa'] == 'JDM3D63', 'Cc'] = '410'

            nova_tabela.loc[nova_tabela['Placa'] == 'TQU0A79', 'Conta'] = '8752'
            nova_tabela.loc[nova_tabela['Placa'] == 'TQU0A79', 'Cc'] = '430'

            nova_tabela.loc[nova_tabela['Placa'] == 'JDJ3G27', 'Conta'] = '8752'
            nova_tabela.loc[nova_tabela['Placa'] == 'JDJ3G27', 'Cc'] = '430'

            df_sf_cc = pd.DataFrame(nova_tabela[['Cc', 'Software']])
            df_tabela_software_por_cc = df_sf_cc.groupby('Cc').sum().reset_index()
            df_tabela_software_por_cc['Software'] = df_tabela_software_por_cc['Software'].round(2)
            df_tabela_software_por_cc['Conta'] = ''
            df_tabela_software_por_cc['Referencia'] = "COMB" + str(refer)
            df_tabela_software_por_cc['Nota'] = Nota
            df_tabela_software_por_cc.loc[df_tabela_software_por_cc['Cc'] == '320', 'Conta'] = '7581'
            df_tabela_software_por_cc.loc[df_tabela_software_por_cc['Cc'] == '330', 'Conta'] = '7582'
            df_tabela_software_por_cc.loc[df_tabela_software_por_cc['Cc'] == '331', 'Conta'] = '12100'
            df_tabela_software_por_cc.loc[df_tabela_software_por_cc['Cc'] == '332', 'Conta'] = '12244'
            df_tabela_software_por_cc.loc[df_tabela_software_por_cc['Cc'] == '333', 'Conta'] = '12388'
            df_tabela_software_por_cc.loc[df_tabela_software_por_cc['Cc'] == '334', 'Conta'] = '19184'
            df_tabela_software_por_cc.loc[df_tabela_software_por_cc['Cc'] == '335', 'Conta'] = '20306'
            df_tabela_software_por_cc.loc[df_tabela_software_por_cc['Cc'] == '338', 'Conta'] = '10036'
            df_tabela_software_por_cc.loc[df_tabela_software_por_cc['Cc'] == '340', 'Conta'] = '7583'
            df_tabela_software_por_cc.loc[df_tabela_software_por_cc['Cc'] == '370', 'Conta'] = '7586'
            df_tabela_software_por_cc.loc[df_tabela_software_por_cc['Cc'] == '371', 'Conta'] = '11566'
            df_tabela_software_por_cc.loc[df_tabela_software_por_cc['Cc'] == '372', 'Conta'] = '11701'
            df_tabela_software_por_cc.loc[df_tabela_software_por_cc['Cc'] == '373', 'Conta'] = '11836'
            df_tabela_software_por_cc.loc[df_tabela_software_por_cc['Cc'] == '382', 'Conta'] = '20309'
            df_tabela_software_por_cc.loc[df_tabela_software_por_cc['Cc'] == '410', 'Conta'] = '8750'
            df_tabela_software_por_cc.loc[df_tabela_software_por_cc['Cc'] == '430', 'Conta'] = '8752'
            df_tabela_software_por_cc.loc[df_tabela_software_por_cc['Cc'] == '432', 'Conta'] = '20652'


            for index, row in df_tabela_software_por_cc.iterrows():
                zerossoft = ""
                if len(str(row["Conta"])) == 4:
                    zerossoft = "00000"
                if len(str(row["Conta"])) == 5:
                    zerossoft = "0000"
                if len(str(row["Conta"])) == 6:
                    zerossoft = "000"



                valor = row['Software']
                if row['Cc'] == '430':
                    valor = valor
                partes = str(float(valor)).split('.')[1]
                if len(partes) == 1:
                    valor = str(valor).replace(".", "") + "0"
                    valor = "0" * (15 - len(valor)) + valor
                else:
                    valor = str(valor).replace(".", "")
                    valor = "0" * (15 - len(valor)) + valor


                #linha3 = "D1" + zerossoft + str(row["Conta"]) + "                     " +"0"+ valor +  xls_data['Referência']  
                response.write("D1" + zerossoft + str(row["Conta"]) + "                     "  + valor + row["Referencia"] +  "   " + row["Nota"] + "   0000102VLR. REF. NOTA TICKET " + str(row['Nota']) + " GASTOS COM SOFTWARE " + refer  + " - CC " + row['Cc']+ "\n")
                response.write("D2000004491" + "                     "  + valor + row["Referencia"] +  "   " + row["Nota"] + "   0000102VLR. REF. NOTA TICKET " + str(row["Nota"]) + " GASTOS COM SOFTWARE " + refer  + " - CC " + row['Cc']+ "\n")
        
            taxa_bancaria = float(Taxa)
            divisaotaxa = str(taxa_bancaria).split('.')[1]
            if len(divisaotaxa) == 1:
                taxa_bancaria = str(taxa_bancaria).replace(".", "") + "0"
                taxa_bancaria = "0" * (15 - len(taxa_bancaria)) + taxa_bancaria
            else:
                taxa_bancaria = str(taxa_bancaria).replace(".", "")
                taxa_bancaria = "0" * (15 - len(taxa_bancaria)) + taxa_bancaria
            response.write("D1000009292                     " + str(taxa_bancaria) +  row["Referencia"] +  "   " + row["Nota"] + "   0000102VLR. REF. NOTA TICKET " + str(row['Nota']) + " TAXA BANCARIA " + refer+ "\n")
            response.write("D2000004491                     " + str(taxa_bancaria) +  row["Referencia"] +  "   " + row["Nota"] + "   0000102VLR. REF. NOTA TICKET " + str(row['Nota']) + " TAXA BANCARIA " + refer+ "\n")
        return response

    else:
        form = UploadXLSForm()

    return render(request, 'principal.html', {'form': form})

def home(request):
    importacoes = importacao.objects.all()
    form = UploadXLSForm()
    formXML = RenameXMLForm()
    template = loader.get_template("principal.html")
    context = {
        "importacoes" : importacoes,
        "form": form,
        "formXML": formXML,

    }
    return HttpResponse(template.render(context, request))

def import_xml(request):
    if request.method == 'POST':
        formXML = RenameXMLForm(request.POST, request.FILES)
        if formXML.is_valid():
            files = request.FILES.getlist('xmlfile')  # Correção aqui para obter todos os arquivos enviados
            zip_buffer = BytesIO()
            
            with ZipFile(zip_buffer, 'w') as zip_file:
                for f in files:
                    try:
                        tree = ET.parse(f)
                        root = tree.getroot()
                        
                        nNF = root.findtext('.//nNF')
                        xNome = root.findtext('.//xNome')
                        
                        if nNF and xNome:
                            new_filename = f"{nNF} - {xNome}.xml"
                            zip_file.writestr(new_filename, f.read())
                        else:
                            # Caso as tags não sejam encontradas
                            continue
                    except ET.ParseError:
                        # Lidar com XML malformado
                        continue
            
            if zip_file.namelist():
                response = HttpResponse(zip_buffer.getvalue(), content_type='application/zip')
                response['Content-Disposition'] = 'attachment; filename=arquivos_xml.zip'
            else:
                response = HttpResponse("Nenhum arquivo válido encontrado.", content_type='text/plain')

            return respons
        

    else:
        formXML = RenameXMLForm()

    return render(request, 'principal.html', {'form': formXML})
