from django.urls import path

from .views import diamond_prediction_view


app_name = "Diamond_Model_1"

urlpatterns = [
    path("", diamond_prediction_view, name="predict"),
]
