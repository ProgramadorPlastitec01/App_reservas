from django.db import models
from django.contrib.auth.models import User

class Room(models.Model):
    name = models.CharField(max_length=100, verbose_name="Nombre de la Sala")
    capacity = models.IntegerField(verbose_name="Capacidad")
    location = models.CharField(max_length=200, verbose_name="Ubicación")
    description = models.TextField(blank=True, verbose_name="Descripción")
    is_available = models.BooleanField(default=True, verbose_name="Disponible")
    image_url = models.URLField(blank=True, null=True, verbose_name="URL de Imagen")
    microsoft_email = models.EmailField(blank=True, null=True, verbose_name="Correo Microsoft de la Sala")

    def __str__(self):
        return self.name

    class Meta:
        verbose_name = "Sala"
        verbose_name_plural = "Salas"

class Elemento(models.Model):
    name = models.CharField(max_length=100, verbose_name="Nombre del Elemento")
    icon = models.CharField(max_length=60, verbose_name="Icono Bootstrap")
    description = models.TextField(blank=True, verbose_name="Descripción")
    is_active = models.BooleanField(default=True, verbose_name="Activo")
    order = models.IntegerField(default=0, verbose_name="Orden")

    def __str__(self):
        return self.name

    class Meta:
        verbose_name = "Elemento"
        verbose_name_plural = "Elementos"
        ordering = ['order', 'name']

class RoomProfile(models.Model):
    room_email = models.EmailField(unique=True, verbose_name="Correo Microsoft de la Sala")
    display_name = models.CharField(max_length=100, blank=True, verbose_name="Nombre Visible")
    description = models.TextField(blank=True, verbose_name="Descripción")
    capacity_override = models.IntegerField(null=True, blank=True, verbose_name="Capacidad Manual")
    location_display = models.CharField(max_length=200, blank=True, verbose_name="Ubicación Visible")
    equipment_notes = models.TextField(blank=True, verbose_name="Notas de Equipamiento")
    color = models.CharField(max_length=7, default='#4A5568', verbose_name="Color Identificador")
    is_active = models.BooleanField(default=True, verbose_name="Activa en Sistema")

    def __str__(self):
        return self.display_name or self.room_email

    class Meta:
        verbose_name = "Perfil de Sala"
        verbose_name_plural = "Perfiles de Salas"

class Booking(models.Model):
    STATUS_CHOICES = [
        ('confirmed', 'Confirmada'),
        ('cancelled', 'Cancelada'),
    ]
    room_name = models.CharField(max_length=100)
    room_email = models.EmailField()
    user_name = models.CharField(max_length=200)
    user_email = models.EmailField()
    subject = models.CharField(max_length=255)
    description = models.TextField(blank=True)
    start_time = models.DateTimeField()
    end_time = models.DateTimeField()
    created_at = models.DateTimeField(auto_now_add=True)
    microsoft_event_id = models.CharField(max_length=255, blank=True, null=True)
    status = models.CharField(max_length=20, choices=STATUS_CHOICES, default='confirmed')
    cancelled_at = models.DateTimeField(null=True, blank=True)
    cancelled_by = models.ForeignKey(User, on_delete=models.SET_NULL, null=True, blank=True, related_name='cancelled_bookings')
    elementos = models.ManyToManyField(Elemento, blank=True, verbose_name="Elementos solicitados")

    def __str__(self):
        return f"{self.room_name} - {self.start_time.strftime('%Y-%m-%d %H:%M')} ({self.get_status_display()})"

    class Meta:
        verbose_name = "Reserva"
        verbose_name_plural = "Reservas"
        ordering = ['-start_time']
