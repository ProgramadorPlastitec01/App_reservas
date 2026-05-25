import json
import sys
from django.shortcuts import render, redirect, get_object_or_404
from django.contrib.auth.views import LoginView, LogoutView
from django.contrib.auth.decorators import login_required, user_passes_test
from django.contrib import messages
from django.http import JsonResponse
from django.utils import timezone
from django.db.models import Count
from django.db.models.functions import ExtractHour
from datetime import datetime, timedelta
from .models import Room, Booking, Elemento, RoomProfile
from .microsoft_utils import MicrosoftGraphClient

def is_admin(user):
    return user.is_authenticated and user.is_staff

def validate_corporate_email(email):
    if not email: return False
    allowed_domains = ['@plastitec-sa.com', '@plastitec.co']
    return any(email.lower().strip().endswith(domain) for domain in allowed_domains)

def home(request):
    client = MicrosoftGraphClient()
    success, _ = client.authenticate()
    rooms_data = []
    if success:
        ms_rooms, _ = client.get_rooms()
        if ms_rooms:
            profiles = {p.room_email: p for p in RoomProfile.objects.all()}
            for room in ms_rooms:
                email = room.get('emailAddress')
                profile = profiles.get(email)
                
                # Si hay perfil y está inactivo, no mostrar
                if profile and not profile.is_active:
                    continue
                
                rooms_data.append({
                    'id': room.get('id'),
                    'name': profile.display_name if (profile and profile.display_name) else room.get('displayName'),
                    'email': email,
                    'capacity': profile.capacity_override if (profile and profile.capacity_override) else room.get('capacity', 'N/A'),
                    'location': profile.location_display if (profile and profile.location_display) else (room.get('building') or 'Plastitec'),
                    'description': profile.description if profile else '',
                    'color': profile.color if profile else '#4A5568',
                    'is_microsoft': True
                })
    return render(request, 'reservas/home.html', {'rooms': rooms_data, 'ms_connected': success})

def room_reserve(request, room_email):
    room_name = request.GET.get('name', 'Sala de Reuniones')
    elementos = Elemento.objects.filter(is_active=True)
    return render(request, 'reservas/reservar.html', {
        'room_email': room_email,
        'room_name': room_name,
        'today': datetime.now().strftime('%Y-%m-%d'),
        'elementos_disponibles': elementos
    })

def api_room_availability(request):
    room_email = request.GET.get('email')
    date_str = request.GET.get('date')
    if not room_email or not date_str:
        return JsonResponse({'error': 'Parámetros inválidos'}, status=400)
    start_iso = f"{date_str}T00:00:00-05:00"
    end_iso = f"{date_str}T23:59:59-05:00"
    client = MicrosoftGraphClient()
    events, message = client.get_calendar_view(room_email, start_iso, end_iso)
    if events is None: return JsonResponse({'error': message}, status=500)
    return JsonResponse({'events': events})

def process_booking(request):
    if request.method != 'POST': return redirect('reservas:home')
    room_email = request.POST.get('room_email')
    room_name = request.POST.get('room_name')
    user_name = request.POST.get('user_name')
    user_email = request.POST.get('user_email')
    subject = request.POST.get('subject')
    date = request.POST.get('date')
    start_time = request.POST.get('start_time')
    end_time = request.POST.get('end_time')
    description = request.POST.get('description', '')
    elementos_ids = request.POST.getlist('elementos')
    elementos = Elemento.objects.filter(id__in=elementos_ids)

    # Añadir elementos a la descripción para Graph API
    graph_description = description
    if elementos.exists():
        lista_elem = ", ".join([e.name for e in elementos])
        graph_description = f"{description}\n\n[Elementos Requeridos: {lista_elem}]".strip()

    if not validate_corporate_email(user_email):
        messages.error(request, "Correo no corporativo.")
        return redirect(request.META.get('HTTP_REFERER', 'reservas:home'))

    client = MicrosoftGraphClient()
    success, result = client.create_event(
        room_email, subject, f"{date}T{start_time}:00", f"{date}T{end_time}:00", 
        user_name, user_email, graph_description
    )

    if success:
        booking = Booking.objects.create(
            room_name=room_name, room_email=room_email,
            user_name=user_name, user_email=user_email,
            subject=subject, description=description,
            start_time=datetime.fromisoformat(f"{date}T{start_time}:00"),
            end_time=datetime.fromisoformat(f"{date}T{end_time}:00"),
            microsoft_event_id=result.get('id')
        )
        if elementos.exists():
            booking.elementos.set(elementos)
            
        messages.success(request, f"Reserva exitosa en {room_name}.")
        return redirect('reservas:mis_reservas') if is_admin(request.user) else redirect('reservas:home')
    else:
        messages.error(request, f"Error M365: {result}")
        return redirect(request.META.get('HTTP_REFERER', 'reservas:home'))

@login_required
@user_passes_test(is_admin)
def cancel_booking(request, booking_id):
    booking = get_object_or_404(Booking, id=booking_id)
    if booking.status == 'cancelled':
        messages.warning(request, "Ya cancelada.")
        return redirect('reservas:mis_reservas')
    client = MicrosoftGraphClient()
    success, msg = client.delete_event(booking.room_email, booking.microsoft_event_id)
    if success:
        booking.status = 'cancelled'
        booking.cancelled_at = timezone.now()
        booking.cancelled_by = request.user
        booking.save()
        messages.success(request, f"Reserva cancelada.")
    else:
        messages.error(request, f"Error: {msg}")
    return redirect('reservas:mis_reservas')

def calendario_general(request):
    """Weekly Calendar View (Mon-Fri) with navigation support."""
    client = MicrosoftGraphClient()
    success, _ = client.authenticate()
    if not success:
        messages.error(request, "No se pudo conectar con Microsoft 365.")
        return redirect('reservas:home')

    ms_rooms, _ = client.get_rooms()
    current_room_email = request.GET.get('room')
    if not current_room_email and ms_rooms:
        current_room_email = ms_rooms[0].get('emailAddress')
    
    current_room_name = next((r.get('displayName') for r in ms_rooms if r.get('emailAddress') == current_room_email), "Sala")

    # Get start date from params or today
    date_param = request.GET.get('date')
    if date_param:
        try:
            base_date = datetime.strptime(date_param, '%Y-%m-%d')
        except:
            base_date = datetime.now()
    else:
        base_date = datetime.now()

    # Calculate Monday of the selected week
    monday = base_date - timedelta(days=base_date.weekday())
    
    # Navigation links
    prev_week = (monday - timedelta(days=7)).strftime('%Y-%m-%d')
    next_week = (monday + timedelta(days=7)).strftime('%Y-%m-%d')

    days_data = []
    day_names = ["LUN", "MAR", "MIÉ", "JUE", "VIE"]
    
    week_start_iso = monday.strftime('%Y-%m-%dT00:00:00-05:00')
    week_end_iso = (monday + timedelta(days=4)).strftime('%Y-%m-%dT23:59:59-05:00')
    
    events, _ = client.get_calendar_view(current_room_email, week_start_iso, week_end_iso)
    
    for i in range(5): # Mon-Fri
        day_date = monday + timedelta(days=i)
        day_iso = day_date.strftime('%Y-%m-%d')
        
        day_bookings = []
        if events:
            for event in events:
                e_start = datetime.fromisoformat(event['start']['dateTime'].replace('Z',''))
                if e_start.strftime('%Y-%m-%d') == day_iso:
                    day_bookings.append({'hour': e_start.hour, 'is_mine': False})

        days_data.append({
            'name': day_names[i],
            'number': day_date.day,
            'iso': day_iso,
            'is_today': day_date.date() == datetime.now().date(),
            'bookings': day_bookings
        })

    week_range = f"{monday.strftime('%d %b')} – {(monday + timedelta(days=4)).strftime('%d %b %Y')}"

    return render(request, 'reservas/calendario_general.html', {
        'all_rooms': ms_rooms,
        'current_room_email': current_room_email,
        'current_room_name': current_room_name,
        'days_data': days_data,
        'hours_range': range(6, 18),
        'week_range': week_range,
        'prev_week': prev_week,
        'next_week': next_week
    })

@login_required
@user_passes_test(is_admin)
def mis_reservas(request):
    bookings = Booking.objects.all().order_by('-created_at')
    return render(request, 'reservas/mis_reservas.html', {'bookings': bookings})

@login_required
@user_passes_test(is_admin)
def microsoft_config(request):
    client = MicrosoftGraphClient()
    success, message = client.authenticate()
    rooms, _ = client.get_rooms() if success else ([], "Error")
    return render(request, 'reservas/microsoft_config.html', {
        'connection_success': success, 'connection_message': message, 'ms_rooms': rooms
    })

class CustomLoginView(LoginView): template_name = 'login.html'
class CustomLogoutView(LogoutView): pass


# =====================================================================
# PANEL ADMINISTRATIVO
# =====================================================================

@login_required
@user_passes_test(is_admin)
def admin_dashboard(request):
    """Dashboard principal con KPIs y datos para gráficas Chart.js."""
    today = timezone.now()
    today_date = today.date()
    month_start = today_date.replace(day=1)

    # --- KPIs ---
    bookings_today = Booking.objects.filter(
        start_time__date=today_date, status='confirmed'
    ).count()

    bookings_month = Booking.objects.filter(
        start_time__date__gte=month_start, status='confirmed'
    ).count()

    cancelled_month = Booking.objects.filter(
        start_time__date__gte=month_start, status='cancelled'
    ).count()

    total_active = Booking.objects.filter(status='confirmed').count()

    rooms_occupied_now = Booking.objects.filter(
        start_time__lte=today, end_time__gte=today, status='confirmed'
    ).count()

    month_bookings_qs = Booking.objects.filter(
        start_time__date__gte=month_start, status='confirmed'
    )
    total_hours_month = sum(
        int((b.end_time - b.start_time).total_seconds() // 3600)
        for b in month_bookings_qs
    )

    top_user = (
        Booking.objects.filter(status='confirmed')
        .values('user_email', 'user_name')
        .annotate(cnt=Count('id'))
        .order_by('-cnt')
        .first()
    )

    most_used_room = (
        Booking.objects.filter(start_time__date__gte=month_start, status='confirmed')
        .values('room_name')
        .annotate(cnt=Count('id'))
        .order_by('-cnt')
        .first()
    )

    # --- Datos para Chart.js ---
    # 1. Reservas por mes (últimos 6 meses)
    months_data = []
    for i in range(5, -1, -1):
        ref = today_date - timedelta(days=30 * i)
        m_start = ref.replace(day=1)
        if i == 0:
            m_end = today_date + timedelta(days=1)
        else:
            next_ref = today_date - timedelta(days=30 * (i - 1))
            m_end = next_ref.replace(day=1)
        cnt = Booking.objects.filter(
            start_time__date__gte=m_start,
            start_time__date__lt=m_end,
            status='confirmed'
        ).count()
        months_data.append({'month': m_start.strftime('%b'), 'count': cnt})

    # 2. Uso por sala del mes (donut)
    room_usage = list(
        Booking.objects.filter(start_time__date__gte=month_start, status='confirmed')
        .values('room_name')
        .annotate(cnt=Count('id'))
        .order_by('-cnt')[:6]
    )

    # 3. Distribución horaria
    hour_dist_raw = (
        Booking.objects.filter(status='confirmed')
        .annotate(hour=ExtractHour('start_time'))
        .values('hour')
        .annotate(cnt=Count('id'))
        .order_by('hour')
    )
    hour_map = {h: 0 for h in range(6, 19)}
    for item in hour_dist_raw:
        if item['hour'] in hour_map:
            hour_map[item['hour']] = item['cnt']
    hour_dist = [{'hour': f"{h}:00", 'count': v} for h, v in hour_map.items()]

    # 4. Estados de reservas
    total_all = Booking.objects.count()
    status_dist = [
        {'label': 'Confirmadas', 'count': total_active},
        {'label': 'En Proceso', 'count': rooms_occupied_now},
        {'label': 'Canceladas', 'count': Booking.objects.filter(status='cancelled').count()},
    ]

    recent_bookings = Booking.objects.order_by('-created_at')[:8]

    return render(request, 'admin/dashboard.html', {
        'bookings_today': bookings_today,
        'bookings_month': bookings_month,
        'cancelled_month': cancelled_month,
        'total_active': total_active,
        'rooms_occupied_now': rooms_occupied_now,
        'total_hours_month': total_hours_month,
        'top_user': top_user,
        'most_used_room': most_used_room,
        'months_data_json': json.dumps(months_data),
        'room_usage_json': json.dumps(room_usage),
        'hour_dist_json': json.dumps(hour_dist),
        'status_dist_json': json.dumps(status_dist),
        'recent_bookings': recent_bookings,
        'active_menu': 'dashboard',
    })


@login_required
@user_passes_test(is_admin)
def admin_reservas(request):
    """Calendario semanal administrativo con todas las reservas locales."""
    date_param = request.GET.get('date')
    room_filter = request.GET.get('room', '')
    status_filter = request.GET.get('status', '')

    try:
        base_date = datetime.strptime(date_param, '%Y-%m-%d') if date_param else datetime.now()
    except ValueError:
        base_date = datetime.now()

    monday = base_date - timedelta(days=base_date.weekday())
    friday = monday + timedelta(days=4)
    prev_week = (monday - timedelta(days=7)).strftime('%Y-%m-%d')
    next_week = (monday + timedelta(days=7)).strftime('%Y-%m-%d')
    today_iso = datetime.now().strftime('%Y-%m-%d')

    bookings_qs = Booking.objects.filter(
        start_time__date__gte=monday.date(),
        start_time__date__lte=friday.date()
    )
    if room_filter:
        bookings_qs = bookings_qs.filter(room_email=room_filter)
    if status_filter:
        bookings_qs = bookings_qs.filter(status=status_filter)

    now = timezone.now()
    bookings_data = []
    for b in bookings_qs:
        duration_min = int((b.end_time - b.start_time).total_seconds() / 60)
        # Determine actual display status
        if b.status == 'cancelled':
            display_status = 'cancelled'
        elif b.start_time <= now <= b.end_time:
            display_status = 'in-progress'
        else:
            display_status = 'confirmed'
        bookings_data.append({
            'id': b.id,
            'room_name': b.room_name,
            'room_email': b.room_email,
            'user_name': b.user_name,
            'user_email': b.user_email,
            'subject': b.subject,
            'description': b.description,
            'start_time': timezone.localtime(b.start_time).strftime('%Y-%m-%dT%H:%M:%S'),
            'end_time': timezone.localtime(b.end_time).strftime('%Y-%m-%dT%H:%M:%S'),
            'status': b.status,
            'display_status': display_status,
            'microsoft_event_id': b.microsoft_event_id or '',
            'duration_min': duration_min,
        })

    # Salas para filtro
    client = MicrosoftGraphClient()
    ms_connected, _ = client.authenticate()
    all_rooms = []
    if ms_connected:
        rooms_list, _ = client.get_rooms()
        all_rooms = rooms_list or []

    day_shorts = ['LUN', 'MAR', 'MIÉ', 'JUE', 'VIE']
    day_longs = ['Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes']
    days_data = []
    for i in range(5):
        day_date = monday + timedelta(days=i)
        days_data.append({
            'name': day_longs[i],
            'short': day_shorts[i],
            'number': day_date.day,
            'month': day_date.strftime('%b'),
            'iso': day_date.strftime('%Y-%m-%d'),
            'is_today': day_date.strftime('%Y-%m-%d') == today_iso,
            'weekday': i,
        })

    return render(request, 'admin/reservas.html', {
        'days_data': days_data,
        'hours_range': range(6, 19),
        'bookings_json': json.dumps(bookings_data),
        'week_range': f"{monday.strftime('%d %b')} – {friday.strftime('%d %b %Y')}",
        'prev_week': prev_week,
        'next_week': next_week,
        'current_date': base_date.strftime('%Y-%m-%d'),
        'today_iso': today_iso,
        'all_rooms': all_rooms,
        'room_filter': room_filter,
        'status_filter': status_filter,
        'total_bookings_week': len(bookings_data),
        'active_menu': 'reservas',
    })


@login_required
@user_passes_test(is_admin)
def admin_microsoft(request):
    """Monitor de integración Microsoft 365 y Graph API."""
    client = MicrosoftGraphClient()
    success, message = client.authenticate()
    ms_rooms = []
    if success:
        rooms_list, _ = client.get_rooms()
        ms_rooms = rooms_list or []

    recent_bookings = Booking.objects.order_by('-created_at')[:10]
    synced_count = Booking.objects.exclude(microsoft_event_id='').exclude(
        microsoft_event_id__isnull=True
    ).count()

    return render(request, 'admin/microsoft.html', {
        'connection_success': success,
        'connection_message': message,
        'ms_rooms': ms_rooms,
        'rooms_count': len(ms_rooms),
        'recent_bookings': recent_bookings,
        'synced_count': synced_count,
        'timezone_display': 'SA Pacific Standard Time (UTC-5, Bogotá)',
        'active_menu': 'microsoft',
    })


@login_required
@user_passes_test(is_admin)
def admin_salas(request):
    """Gestión y monitoreo de salas con datos enriquecidos de la BD local."""
    client = MicrosoftGraphClient()
    success, _ = client.authenticate()
    ms_rooms = []
    if success:
        rooms_list, _ = client.get_rooms()
        ms_rooms = rooms_list or []

    now = timezone.now()
    month_start = now.date().replace(day=1)

    rooms_enriched = []
    profiles = {p.room_email: p for p in RoomProfile.objects.all()}
    for room in ms_rooms:
        email = room.get('emailAddress', '')
        profile = profiles.get(email)
        bookings_month = Booking.objects.filter(
            room_email=email, start_time__date__gte=month_start, status='confirmed'
        ).count()
        total_bookings = Booking.objects.filter(
            room_email=email, status='confirmed'
        ).count()
        cancelled_count = Booking.objects.filter(
            room_email=email, status='cancelled'
        ).count()
        is_occupied = Booking.objects.filter(
            room_email=email, start_time__lte=now, end_time__gte=now, status='confirmed'
        ).exists()
        rooms_enriched.append({
            'id': room.get('id', ''),
            'name': profile.display_name if (profile and profile.display_name) else room.get('displayName', ''),
            'email': email,
            'capacity': profile.capacity_override if (profile and profile.capacity_override) else room.get('capacity', 'N/A'),
            'location': profile.location_display if (profile and profile.location_display) else (room.get('building') or 'Plastitec'),
            'color': profile.color if profile else '#4A5568',
            'is_active': profile.is_active if profile else True,
            'bookings_month': bookings_month,
            'total_bookings': total_bookings,
            'cancelled_count': cancelled_count,
            'is_occupied': is_occupied,
        })

    return render(request, 'admin/salas.html', {
        'rooms': rooms_enriched,
        'ms_connected': success,
        'total_rooms': len(ms_rooms),
        'active_menu': 'salas',
    })


@login_required
@user_passes_test(is_admin)
def admin_reportes(request):
    """Módulo de reportes y estadísticas del sistema."""
    total_confirmed = Booking.objects.filter(status='confirmed').count()
    total_cancelled = Booking.objects.filter(status='cancelled').count()
    recent_bookings = Booking.objects.order_by('-created_at')[:20]
    rooms_list = Booking.objects.values('room_name', 'room_email').distinct()

    return render(request, 'admin/reportes.html', {
        'total_confirmed': total_confirmed,
        'total_cancelled': total_cancelled,
        'total_bookings': total_confirmed + total_cancelled,
        'recent_bookings': recent_bookings,
        'rooms_list': rooms_list,
        'active_menu': 'reportes',
    })


@login_required
@user_passes_test(is_admin)
def admin_configuracion(request):
    """Información de configuración del sistema."""
    from django import __version__ as django_version
    return render(request, 'admin/configuracion.html', {
        'django_version': django_version,
        'python_version': sys.version.split(' ')[0],
        'allowed_domains': ['@plastitec-sa.com', '@plastitec.co'],
        'timezone': 'America/Bogota',
        'ms_timezone': 'SA Pacific Standard Time',
        'active_menu': 'configuracion',
    })


# --- API Endpoints para el panel admin ---

@login_required
@user_passes_test(is_admin)
def api_booking_detail(request, booking_id):
    """Retorna el detalle completo de una reserva en formato JSON para el modal."""
    booking = get_object_or_404(Booking, id=booking_id)
    duration_min = int((booking.end_time - booking.start_time).total_seconds() / 60)
    duration_str = f"{duration_min // 60}h {duration_min % 60:02d}min"
    return JsonResponse({
        'id': booking.id,
        'room_name': booking.room_name,
        'room_email': booking.room_email,
        'user_name': booking.user_name,
        'user_email': booking.user_email,
        'subject': booking.subject,
        'description': booking.description or '—',
        'start_time': timezone.localtime(booking.start_time).strftime('%H:%M'),
        'end_time': timezone.localtime(booking.end_time).strftime('%H:%M'),
        'date': timezone.localtime(booking.start_time).strftime('%d de %B de %Y'),
        'full_range': f"{timezone.localtime(booking.start_time).strftime('%H:%M')} – {timezone.localtime(booking.end_time).strftime('%H:%M')}",
        'duration': duration_str,
        'status': booking.status,
        'status_display': booking.get_status_display(),
        'elementos': [{'id': e.id, 'name': e.name, 'icon': e.icon} for e in booking.elementos.all()],
        'microsoft_event_id': booking.microsoft_event_id or '—',
        'created_at': timezone.localtime(booking.created_at).strftime('%d/%m/%Y a las %H:%M'),
        'cancelled_at': timezone.localtime(booking.cancelled_at).strftime('%d/%m/%Y a las %H:%M') if booking.cancelled_at else None,
    })


@login_required
@user_passes_test(is_admin)
def api_admin_cancel_booking(request, booking_id):
    """Cancela una reserva vía AJAX desde el panel admin. Devuelve JSON."""
    if request.method != 'POST':
        return JsonResponse({'success': False, 'message': 'Método no permitido.'}, status=405)

    booking = get_object_or_404(Booking, id=booking_id)
    if booking.status == 'cancelled':
        return JsonResponse({'success': False, 'message': 'Esta reserva ya fue cancelada anteriormente.'})

    client = MicrosoftGraphClient()
    ok, msg = client.delete_event(booking.room_email, booking.microsoft_event_id)
    if ok:
        booking.status = 'cancelled'
        booking.cancelled_at = timezone.now()
        booking.cancelled_by = request.user
        booking.save()
        return JsonResponse({'success': True, 'message': 'Reserva cancelada correctamente en M365.'})
    else:
        return JsonResponse({'success': False, 'message': f"Error de M365: {msg}"})


# =====================================================================
# GESTIÓN DE ELEMENTOS (NUEVO)
# =====================================================================

@login_required
@user_passes_test(is_admin)
def admin_elementos_list(request):
    elementos = Elemento.objects.all()
    return render(request, 'admin/elementos_list.html', {
        'elementos': elementos,
        'active_menu': 'configuracion'
    })

@login_required
@user_passes_test(is_admin)
def admin_elemento_edit(request, id=None):
    if id:
        elemento = get_object_or_404(Elemento, id=id)
        title = "Editar Elemento"
    else:
        elemento = None
        title = "Nuevo Elemento"

    if request.method == 'POST':
        name = request.POST.get('name')
        icon = request.POST.get('icon')
        description = request.POST.get('description')
        order = request.POST.get('order', 0)
        is_active = request.POST.get('is_active') == 'on'

        if elemento:
            elemento.name = name
            elemento.icon = icon
            elemento.description = description
            elemento.order = order
            elemento.is_active = is_active
            elemento.save()
            messages.success(request, "Elemento actualizado correctamente.")
        else:
            Elemento.objects.create(
                name=name, icon=icon, description=description, 
                order=order, is_active=is_active
            )
            messages.success(request, "Elemento creado correctamente.")
        return redirect('reservas:admin_elementos_list')

    return render(request, 'admin/elemento_form.html', {
        'elemento': elemento,
        'title': title,
        'active_menu': 'configuracion'
    })

@login_required
@user_passes_test(is_admin)
def api_elemento_toggle(request, id):
    if request.method == 'POST':
        elemento = get_object_or_404(Elemento, id=id)
        elemento.is_active = not elemento.is_active
        elemento.save()
        return JsonResponse({'success': True, 'is_active': elemento.is_active})
    return JsonResponse({'success': False}, status=400)


# =====================================================================
# CONFIGURACIÓN DE SALAS (NUEVO)
# =====================================================================

@login_required
@user_passes_test(is_admin)
def admin_sala_config(request):
    client = MicrosoftGraphClient()
    success, _ = client.authenticate()
    ms_rooms = []
    if success:
        rooms_list, _ = client.get_rooms()
        ms_rooms = rooms_list or []

    profiles = {p.room_email: p for p in RoomProfile.objects.all()}
    
    rooms_data = []
    for room in ms_rooms:
        email = room.get('emailAddress')
        profile = profiles.get(email)
        rooms_data.append({
            'email': email,
            'ms_name': room.get('displayName'),
            'ms_capacity': room.get('capacity', 'N/A'),
            'has_profile': bool(profile),
            'profile': profile
        })

    return render(request, 'admin/salas_config.html', {
        'rooms': rooms_data,
        'ms_connected': success,
        'active_menu': 'configuracion'
    })

@login_required
@user_passes_test(is_admin)
def admin_sala_edit(request, room_email):
    profile, created = RoomProfile.objects.get_or_create(room_email=room_email)
    
    if request.method == 'POST':
        profile.display_name = request.POST.get('display_name', '')
        profile.description = request.POST.get('description', '')
        cap_str = request.POST.get('capacity_override')
        profile.capacity_override = int(cap_str) if cap_str and cap_str.isdigit() else None
        profile.location_display = request.POST.get('location_display', '')
        profile.equipment_notes = request.POST.get('equipment_notes', '')
        profile.color = request.POST.get('color', '#4A5568')
        profile.is_active = request.POST.get('is_active') == 'on'
        profile.save()
        messages.success(request, "Configuración de sala actualizada.")
        return redirect('reservas:admin_sala_config')

    client = MicrosoftGraphClient()
    client.authenticate()
    ms_rooms, _ = client.get_rooms()
    ms_room = next((r for r in ms_rooms if r.get('emailAddress') == room_email), None) if ms_rooms else None

    return render(request, 'admin/sala_form.html', {
        'profile': profile,
        'ms_room': ms_room,
        'active_menu': 'configuracion'
    })
