from django.contrib import admin
from django.urls import path, include, re_path
from django.conf import settings
from django.http import FileResponse
from pathlib import Path
from django.conf.urls.static import static
from accounts.views import custom_404_view

urlpatterns = [
    path('favicon.ico', lambda request: FileResponse(
        open(Path(settings.BASE_DIR) / 'static' / 'images' / 'hospital.png', 'rb'),
        content_type='image/png',
    )),
    path('admin/', admin.site.urls),
    path('', include('reportes.urls')),
    path('auth/', include('accounts.urls')),
    path('metas/', include('metas.urls')),
    path('rem/', include('rem_loader.urls')),
    path('sistema/', include('auditoria.urls')),
]

handler404 = 'accounts.views.custom_404_view'

if settings.DEBUG:
    urlpatterns += static(settings.STATIC_URL, document_root=settings.STATICFILES_DIRS[0])
    urlpatterns += static(settings.MEDIA_URL, document_root=settings.MEDIA_ROOT)

urlpatterns += [
    re_path(r'^(?P<path>.*)$', custom_404_view),
]
