from django.urls import path
from . import views

urlpatterns = [
    path('import_view/', views.import_view, name='import_view'),
    path('import_xml/', views.import_xml, name='import_xml'),
    path('', views.home, name='home'),

]

