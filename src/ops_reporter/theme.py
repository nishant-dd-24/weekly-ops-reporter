"""Color and type tokens shared by the workbook and the email digest."""

# Hex without "#", as Excel expects. The digest template adds the "#".
INK = "1B282D"
MUTED = "54646A"
RULE = "D5DDDF"
PANEL = "F0F4F4"
SURFACE = "FFFFFF"

ACCENT = "00608A"
BASELINE = "82969D"

ALERT = "A3291D"
ALERT_TINT = "FBECE9"
CAUTION = "7F5200"
CAUTION_TINT = "FBF2DC"

FONT = "Calibri"
EMAIL_FONT_STACK = "Calibri, Carlito, Arial, sans-serif"

SEVERITY_COLORS = {"HIGH": (ALERT, ALERT_TINT), "MEDIUM": (CAUTION, CAUTION_TINT)}
