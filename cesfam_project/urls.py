from django.contrib import admin
from django.urls import path, include
from django.conf import settings
from django.conf.urls.static import static

urlpatterns = [
    path('admin/', admin.site.urls),
    path('', include('reportes.urls')),
    path('auth/', include('accounts.urls')),
    path('metas/', include('metas.urls')),
    path('rem/', include('rem_loader.urls')),
    path('sistema/', include('auditoria.urls')),
]

if settings.DEBUG:
    urlpatterns += static(settings.STATIC_URL, document_root=settings.STATICFILES_DIRS[0])
    urlpatterns += static(settings.MEDIA_URL, document_root=settings.MEDIA_ROOT)
