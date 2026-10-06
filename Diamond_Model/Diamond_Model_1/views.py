from functools import lru_cache
from pathlib import Path
import pickle

from django.conf import settings
from django.shortcuts import render

from .forms import DiamondPredictionForm


CUT_ENCODING = {
    "Fair": 0,
    "Good": 1,
    "Ideal": 2,
    "Premium": 3,
    "Very Good": 4,
}

COLOR_ENCODING = {
    "D": 0,
    "E": 1,
    "F": 2,
    "G": 3,
    "H": 4,
    "I": 5,
    "J": 6,
}

CLARITY_ENCODING = {
    "I1": 0,
    "IF": 1,
    "SI1": 2,
    "SI2": 3,
    "VS1": 4,
    "VS2": 5,
    "VVS1": 6,
    "VVS2": 7,
}

MODEL_PATH = Path(settings.BASE_DIR) / "Diamond_Model.pkl"
FEATURE_COUNT = 9


@lru_cache(maxsize=1)
def load_model():
    if not MODEL_PATH.exists():
        raise FileNotFoundError(f"Model file not found at {MODEL_PATH}.")

    try:
        with MODEL_PATH.open("rb") as model_file:
            return pickle.load(model_file)
    except ModuleNotFoundError as exc:
        raise RuntimeError(
            "The saved model depends on scikit-learn. Install it before running predictions."
        ) from exc


@lru_cache(maxsize=1)
def load_polynomial_transformer():
    try:
        from sklearn.preprocessing import PolynomialFeatures
    except ImportError as exc:
        raise RuntimeError(
            "scikit-learn is not installed. Install it before running predictions."
        ) from exc

    transformer = PolynomialFeatures(degree=3)
    transformer.fit([[0.0] * FEATURE_COUNT])
    return transformer


def build_feature_vector(cleaned_data):
    return [
        CUT_ENCODING[cleaned_data["cut"]],
        COLOR_ENCODING[cleaned_data["color"]],
        CLARITY_ENCODING[cleaned_data["clarity"]],
        cleaned_data["depth"],
        cleaned_data["table"],
        cleaned_data["price"],
        cleaned_data["x"],
        cleaned_data["y"],
        cleaned_data["z"],
    ]


def predict_carat(cleaned_data):
    model = load_model()
    transformer = load_polynomial_transformer()
    sample = build_feature_vector(cleaned_data)
    transformed_sample = transformer.transform([sample])
    prediction = model.predict(transformed_sample)[0]
    return round(max(float(prediction), 0.0), 3)


def diamond_prediction_view(request):
    form = DiamondPredictionForm(request.POST or None)
    prediction = None
    prediction_error = None

    if request.method == "POST" and form.is_valid():
        try:
            prediction = predict_carat(form.cleaned_data)
        except Exception as exc:
            prediction_error = str(exc)

    context = {
        "form": form,
        "prediction": prediction,
        "prediction_error": prediction_error,
    }
    return render(request, "Diamond_Model_1/predict.html", context)
