
from django.urls import path
from django.contrib.auth import views as auth_views

from . import views


urlpatterns = [
    path("", views.home, name="home"),

    path("register/", views.register, name="register"),

    path(
        "login/",
        auth_views.LoginView.as_view(
            template_name="login.html"
        ),
        name="login"
    ),

    path(
        "logout/",
        auth_views.LogoutView.as_view(),
        name="logout"
    ),

    path(
        "dashboard/",
        views.dashboard,
        name="dashboard"
    ),

    path(
        "case/new/",
        views.create_case,
        name="create_case"
    ),

    path(
        "case/<int:case_id>/",
        views.case_detail,
        name="case_detail"
    ),

    path(
        "case/<int:case_id>/delete/<int:evidence_id>/",
        views.delete_evidence,
        name="delete_evidence"
    ),

    path(
        "case/<int:case_id>/zip/",
        views.export_zip,
        name="export_zip"
    ),

    path(
        "case/<int:case_id>/indicators/add/",
        views.add_performance_record,
        name="add_performance_record"
    ),

    path(
        "case/<int:case_id>/indicators/delete/<int:record_id>/",
        views.delete_performance_record,
        name="delete_performance_record"
    ),
]
