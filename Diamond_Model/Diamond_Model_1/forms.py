from django import forms


CUT_CHOICES = [
    ("Fair", "Fair"),
    ("Good", "Good"),
    ("Ideal", "Ideal"),
    ("Premium", "Premium"),
    ("Very Good", "Very Good"),
]

COLOR_CHOICES = [
    ("D", "D"),
    ("E", "E"),
    ("F", "F"),
    ("G", "G"),
    ("H", "H"),
    ("I", "I"),
    ("J", "J"),
]

CLARITY_CHOICES = [
    ("I1", "I1"),
    ("IF", "IF"),
    ("SI1", "SI1"),
    ("SI2", "SI2"),
    ("VS1", "VS1"),
    ("VS2", "VS2"),
    ("VVS1", "VVS1"),
    ("VVS2", "VVS2"),
]


class DiamondPredictionForm(forms.Form):
    cut = forms.ChoiceField(
        choices=CUT_CHOICES,
        initial="Ideal",
        widget=forms.Select(attrs={"class": "form-control"}),
    )
    color = forms.ChoiceField(
        choices=COLOR_CHOICES,
        initial="E",
        widget=forms.Select(attrs={"class": "form-control"}),
    )
    clarity = forms.ChoiceField(
        choices=CLARITY_CHOICES,
        initial="SI2",
        widget=forms.Select(attrs={"class": "form-control"}),
    )
    depth = forms.FloatField(
        min_value=0,
        initial=61.5,
        widget=forms.NumberInput(attrs={"class": "form-control", "step": "0.1"}),
    )
    table = forms.FloatField(
        min_value=0,
        initial=55.0,
        widget=forms.NumberInput(attrs={"class": "form-control", "step": "0.1"}),
    )
    price = forms.IntegerField(
        min_value=0,
        initial=326,
        widget=forms.NumberInput(attrs={"class": "form-control", "step": "1"}),
    )
    x = forms.FloatField(
        min_value=0,
        initial=3.95,
        widget=forms.NumberInput(attrs={"class": "form-control", "step": "0.01"}),
    )
    y = forms.FloatField(
        min_value=0,
        initial=3.98,
        widget=forms.NumberInput(attrs={"class": "form-control", "step": "0.01"}),
    )
    z = forms.FloatField(
        min_value=0,
        initial=2.43,
        widget=forms.NumberInput(attrs={"class": "form-control", "step": "0.01"}),
    )

    def clean(self):
        cleaned_data = super().clean()

        for dimension in ("x", "y", "z"):
            value = cleaned_data.get(dimension)
            if value is not None and value <= 0:
                self.add_error(dimension, "Dimensions must be greater than zero.")

        return cleaned_data
