from django.urls import path

from . import views

urlpatterns = [
    path('', views.index, name='index'),
    path('pagina_para_impressao', views.pagina_para_impressao, name='pagina_para_impressao'),
    path('imprimir_loec', views.imprimir_loec, name='imprimir_loec'),
    path('index', views.index, name='index'),
    path('login', views.login, name='login'),
    path('logout', views.logout, name='logout'),
]
