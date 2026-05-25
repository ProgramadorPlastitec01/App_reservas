from django.urls import path
from . import views

app_name = 'reservas'

urlpatterns = [
    # --- Vistas públicas ---
    path('', views.home, name='home'),
    path('calendario/', views.calendario_general, name='calendario_general'),
    path('reservar/process/', views.process_booking, name='process_booking'),
    path('reservar/<str:room_email>/', views.room_reserve, name='room_reserve'),
    path('api/availability/', views.api_room_availability, name='api_availability'),

    # --- Vistas de administrador (legacy) ---
    path('mis-reservas/', views.mis_reservas, name='mis_reservas'),
    path('cancelar/<int:booking_id>/', views.cancel_booking, name='cancel_booking'),
    path('configuracion/microsoft/', views.microsoft_config, name='microsoft_config'),

    # --- Panel Administrativo Corporativo ---
    path('panel/', views.admin_dashboard, name='admin_dashboard'),
    path('panel/reservas/', views.admin_reservas, name='admin_reservas'),
    path('panel/microsoft/', views.admin_microsoft, name='admin_microsoft'),
    path('panel/salas/', views.admin_salas, name='admin_salas'),
    path('panel/reportes/', views.admin_reportes, name='admin_reportes'),
    path('panel/configuracion/', views.admin_configuracion, name='admin_configuracion'),
    
    # --- Configuración Extendida ---
    path('panel/configuracion/elementos/', views.admin_elementos_list, name='admin_elementos_list'),
    path('panel/configuracion/elementos/crear/', views.admin_elemento_edit, name='admin_elemento_create'),
    path('panel/configuracion/elementos/<int:id>/editar/', views.admin_elemento_edit, name='admin_elemento_edit'),
    
    path('panel/configuracion/salas-admin/', views.admin_sala_config, name='admin_sala_config'),
    path('panel/configuracion/salas-admin/<str:room_email>/editar/', views.admin_sala_edit, name='admin_sala_edit'),

    # --- API del panel administrativo ---
    path('api/booking/<int:booking_id>/', views.api_booking_detail, name='api_booking_detail'),
    path('api/booking/<int:booking_id>/cancel/', views.api_admin_cancel_booking, name='api_admin_cancel_booking'),
    path('api/elemento/<int:id>/toggle/', views.api_elemento_toggle, name='api_elemento_toggle'),
]

