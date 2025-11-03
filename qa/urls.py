from django.urls import path
from . import views


urlpatterns = [
    path('', views.login_view, name='login'),
    path('register/', views.register, name='register'),
    path('logout/', views.logout_view, name='logout'),
    path('upload/', views.upload_docx_folder, name='upload_docx_folder'),
    path('stream-upload/', views.stream_upload_docx, name='stream_upload'),
    path('download/', views.download_excel, name='download_excel'),
]
