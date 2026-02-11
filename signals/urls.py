from django.urls import path
from django.contrib.auth import views as auth_views
from django.views.generic.base import RedirectView
from . import views

urlpatterns = [
    path('login', RedirectView.as_view(pattern_name='login', permanent=False)),
    path('logout', RedirectView.as_view(pattern_name='logout', permanent=False)),
    path('admin-dashboard', RedirectView.as_view(pattern_name='admin_dashboard', permanent=False)),
    path('', views.public_home, name='home'),
    path('admin-login/', auth_views.LoginView.as_view(
        template_name='signals/login.html',
        redirect_authenticated_user=True,
    ), name='admin_login'),
    path('admin-dashboard/', views.admin_dashboard, name='admin_dashboard'),
    path(
        'login/',
        auth_views.LoginView.as_view(
            template_name='signals/login.html',
            redirect_authenticated_user=True,
        ),
        name='login',
    ),
    path(
        'logout/',
        auth_views.LogoutView.as_view(),
        name='logout',
    ),
    path(
        'password-change/',
        auth_views.PasswordChangeView.as_view(
            template_name='signals/password_change.html',
        ),
        name='password_change',
    ),
    path(
        'password-change/done/',
        auth_views.PasswordChangeDoneView.as_view(
            template_name='signals/password_change_done.html',
        ),
        name='password_change_done',
    ),
    path('save-trade-ajax/', views.save_trade_ajax, name='save_trade_ajax'),
    path('export-excel/', views.export_to_excel, name='export_to_excel'),
    path('stocks/add/', views.add_stock, name='add_stock'),
    path('stocks/delete/', views.delete_stock, name='delete_stock'),
]
