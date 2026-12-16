# empaques/forms.py
from django import forms
from django.forms import ModelForm
from django.forms.models import BaseInlineFormSet
from django.core.exceptions import ValidationError
from .models import Shipment, ShipmentItem, Presentation

class BaseShipmentItemFormSet(BaseInlineFormSet):
    def clean(self):
        super().clean()
        for form in self.forms:
            if getattr(form, 'cleaned_data', None) is None or form.cleaned_data.get('DELETE', False):
                continue

            filled = any([
                form.cleaned_data.get('tarima'),
                form.cleaned_data.get('type'),
                form.cleaned_data.get('quantity'),
            ])
            if filled:
                for field in ['tarima', 'type', 'size', 'quantity']:
                    if not form.cleaned_data.get(field):
                        form.add_error(field, "Este campo es requerido.")
            else:
                form.cleaned_data['DELETE'] = True


# empaques/forms.py

class ShipmentForm(forms.ModelForm):
    date = forms.DateField(
        label="Fecha",
        widget=forms.DateInput(attrs={'type': 'date'})
    )
    tarimas_peco = forms.IntegerField(
        label="Tarimas PECO",
        min_value=0,
        required=False,
        widget=forms.NumberInput(attrs={'placeholder': 'Ej: 3'})
    )
    departure_time = forms.TimeField(
        label="Horario de salida",
        widget=forms.TimeInput(attrs={'type': 'time'})
    )

    # (Opcional) Fuerza que sean opcionales en el form, por si en el modelo no tienen blank=True
    order_lacima   = forms.CharField(label='Núm. orden CIMA',           required=False)
    order_rc       = forms.CharField(label='Núm. orden RC',             required=False)
    order_gourmet  = forms.CharField(label='Núm. orden Gourmet Baja',   required=False)
    order_gbf      = forms.CharField(label='Núm. orden GBF Farms',      required=False)
    order_gh      = forms.CharField(label='Núm. orden GH Farms',      required=False)
    order_dhg      = forms.CharField(label='Núm. orden AGRICOLA DH & G', required=False)
    order_dhg_gonzalo      = forms.CharField(label='Núm. orden AGRICOLA DH & G GONZALO', required=False)
    order_dhg_cruces       = forms.CharField(label='Núm. orden AGRICOLA DH&G CRUCES',   required=False)
    order_el_garal         = forms.CharField(label='Núm. orden PRODUCTORA EL GARAL',    required=False)
    order_dhg_avila        = forms.CharField(label='Núm. orden AGRICOLA DH&G AVILA',    required=False)
    order_dhg_otates       = forms.CharField(label='Núm. orden AGRICOLA DH&G OTATES',   required=False)
    order_dhg_lopez        = forms.CharField(label='Núm. orden AGRICOLA DH&G LOPEZ',    required=False)
    order_dhg_ventura      = forms.CharField(label='Núm. orden AGRICOLA DH&G VENTURA',  required=False)
    order_dhg_favela       = forms.CharField(label='Núm. orden AGRICOLA DH&G FAVELA',   required=False)
    order_dhg_crisoforo    = forms.CharField(label='Núm. orden AGRICOLA DH&G CRISOFORO', required=False)
    order_angel_norte      = forms.CharField(label='Núm. orden AGRICOLA ANGEL DEL NORTE', required=False)

    # --- Números de factura por cliente ---
    invoice_lacima       = forms.CharField(label='Núm. factura CIMA',                  required=False)
    invoice_rc           = forms.CharField(label='Núm. factura RC',                    required=False)
    invoice_gourmet      = forms.CharField(label='Núm. factura Gourmet Baja',          required=False)
    invoice_gbf          = forms.CharField(label='Núm. factura GBF Farms',             required=False)
    invoice_gh           = forms.CharField(label='Núm. factura GH Farms',              required=False)
    invoice_dhg          = forms.CharField(label='Núm. factura AGRICOLA DH & G',       required=False)
    invoice_dhg_gonzalo  = forms.CharField(label='Núm. factura AGRICOLA DH&G GONZALO', required=False)
    invoice_dhg_cruces   = forms.CharField(label='Núm. factura AGRICOLA DH&G CRUCES',  required=False)
    invoice_el_garal     = forms.CharField(label='Núm. factura PRODUCTORA EL GARAL',   required=False)
    invoice_dhg_avila    = forms.CharField(label='Núm. factura AGRICOLA DH&G AVILA',   required=False)
    invoice_dhg_otates   = forms.CharField(label='Núm. factura AGRICOLA DH&G OTATES',  required=False)
    invoice_dhg_lopez    = forms.CharField(label='Núm. factura AGRICOLA DH&G LOPEZ',   required=False)
    invoice_dhg_ventura  = forms.CharField(label='Núm. factura AGRICOLA DH&G VENTURA', required=False)
    invoice_dhg_favela   = forms.CharField(label='Núm. factura AGRICOLA DH&G FAVELA',  required=False)
    invoice_dhg_crisoforo = forms.CharField(label='Núm. factura AGRICOLA DH&G CRISOFORO', required=False)
    invoice_angel_norte   = forms.CharField(label='Núm. factura AGRICOLA ANGEL DEL NORTE', required=False)

    class Meta:
        model = Shipment
        fields = [
            'tracking_number','date','carrier','tractor_plates','box_plates',
            'driver','departure_time','box','box_conditions','box_free_of_odors',
            'ryan','seal_1','seal_2','seal_3','seal_4','chismografo',
            'delivery_signature','driver_signature','invoice_number','tarimas_peco', "is_national",


            'order_lacima','order_rc','order_gourmet','order_gbf','order_gh', 'order_dhg','order_dhg_gonzalo','order_dhg_cruces','order_el_garal','order_dhg_avila','order_dhg_otates','order_dhg_lopez','order_dhg_ventura','order_dhg_favela','order_dhg_crisoforo','order_angel_norte',

            'invoice_lacima','invoice_rc','invoice_gourmet','invoice_gbf','invoice_gh','invoice_dhg','invoice_dhg_gonzalo','invoice_dhg_cruces','invoice_el_garal','invoice_dhg_avila','invoice_dhg_otates','invoice_dhg_lopez','invoice_dhg_ventura','invoice_dhg_favela','invoice_dhg_crisoforo','invoice_angel_norte',
        ]
        widgets = {
            "is_national": forms.CheckboxInput(attrs={"id":"id_is_national"})
        }
        labels = {
            'order_lacima':   'Núm. orden CIMA',
            'order_rc':       'Núm. orden RC',
            'order_gourmet':  'Núm. orden Gourmet Baja',
            'order_gbf':      'Núm. orden GBF Farms',
            'order_gh':      'Núm. orden GH Farms',
            'order_dhg':      'Núm. orden AGRICOLA DH & G',
            'order_dhg_gonzalo':      'Núm. orden AGRICOLA DH & G GONZALO',
            'order_dhg_cruces':       'Núm. orden AGRICOLA DH&G CRUCES',
            'order_el_garal':         'Núm. orden PRODUCTORA EL GARAL',
            'order_dhg_avila':        'Núm. orden AGRICOLA DH&G AVILA',
            'order_dhg_otates':       'Núm. orden AGRICOLA DH&G OTATES',
            'order_dhg_lopez':        'Núm. orden AGRICOLA DH&G LOPEZ',
            'order_dhg_ventura':      'Núm. orden AGRICOLA DH&G VENTURA',
            'order_dhg_favela':       'Núm. orden AGRICOLA DH&G FAVELA',
            'order_dhg_crisoforo':    'Núm. orden AGRICOLA DH&G CRISOFORO',
            'order_angel_norte':      'Núm. orden AGRICOLA ANGEL DEL NORTE',

            'invoice_lacima':      'Núm. factura CIMA',
            'invoice_rc':          'Núm. factura RC',
            'invoice_gourmet':     'Núm. factura Gourmet Baja',
            'invoice_gbf':         'Núm. factura GBF Farms',
            'invoice_gh':          'Núm. factura GH Farms',
            'invoice_dhg':         'Núm. factura AGRICOLA DH & G',
            'invoice_dhg_gonzalo': 'Núm. factura AGRICOLA DH&G GONZALO',
            'invoice_dhg_cruces':  'Núm. factura AGRICOLA DH&G CRUCES',
            'invoice_el_garal':    'Núm. factura PRODUCTORA EL GARAL',
            'invoice_dhg_avila':   'Núm. factura AGRICOLA DH&G AVILA',
            'invoice_dhg_otates':  'Núm. factura AGRICOLA DH&G OTATES',
            'invoice_dhg_lopez':   'Núm. factura AGRICOLA DH&G LOPEZ',
            'invoice_dhg_ventura': 'Núm. factura AGRICOLA DH&G VENTURA',
            'invoice_dhg_favela':  'Núm. factura AGRICOLA DH&G FAVELA',
            'invoice_dhg_crisoforo': 'Núm. factura AGRICOLA DH&G CRISOFORO',
            'invoice_angel_norte':   'Núm. factura AGRICOLA ANGEL DEL NORTE',

            "is_national": "Nacional",
        }



CLIENTE_CHOICES = [
    ('La Cima Produce', 'La Cima Produce'),
    ('RC Organics', 'RC Organics'),
    ('GH Farms', 'GH Farms'),
    ('Gourmet Baja Farms', 'Gourmet Baja Farms'),
    ('GBF Farms', 'GBF Farms'),
    ('AGRICOLA DH & G', 'AGRICOLA DH & G'),
    ("AGRICOLA DH&G GONZALO", "AGRICOLA DH&G GONZALO"),
    ("AGRICOLA DH&G CRUCES",   "AGRICOLA DH&G CRUCES"),
    ("PRODUCTORA EL GARAL",    "PRODUCTORA EL GARAL"),
    ("AGRICOLA DH&G AVILA",    "AGRICOLA DH&G AVILA"),
    ("AGRICOLA DH&G OTATES",   "AGRICOLA DH&G OTATES"),
    ("AGRICOLA DH&G LOPEZ",    "AGRICOLA DH&G LOPEZ"),
    ("AGRICOLA DH&G VENTURA",  "AGRICOLA DH&G VENTURA"),
    ("AGRICOLA DH&G FAVELA",   "AGRICOLA DH&G FAVELA"),
    ("AGRICOLA DH&G CRISOFORO", "AGRICOLA DH&G CRISOFORO"),
    ("AGRICOLA ANGEL DEL NORTE", "AGRICOLA ANGEL DEL NORTE"),
]

class ShipmentItemForm(ModelForm):
    tarima = forms.IntegerField(label="Tarima", min_value=1, max_value=26)

    # 👇 Evitamos query en import: arrancamos con .none() y lo rellenamos en __init__
    type = forms.ModelChoiceField(
        queryset=Presentation.objects.none(),
        label="Tipo"
    )

    cliente = forms.ChoiceField(
        choices=CLIENTE_CHOICES,
        required=False,
        label="Cliente"
    )

    temperatura = forms.DecimalField(
        required=False,
        label="Temperatura (°F)",
        max_digits=5,
        decimal_places=1,
        widget=forms.NumberInput(attrs={'step': '0.1', 'placeholder': 'Ej: 36.2'})
    )

    class Meta:
        model = ShipmentItem
        fields = ['type', 'size', 'quantity', 'tarima', 'cliente', 'temperatura']

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        # ❗ Aquí ya es seguro asignar el queryset
        self.fields['type'].queryset = Presentation.objects.order_by('name')

    def clean(self):
        cleaned = super().clean()
        # mantén tu lógica si necesitas setear instance.presentation, etc.
        self.instance.presentation = cleaned.get('type')
        return cleaned




