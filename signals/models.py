from django.db import models

class Trade(models.Model):
    stock = models.CharField(max_length=50)
    buy_date = models.DateField(null=True, blank=True)
    buy_qty = models.FloatField(null=True, blank=True)
    buy_price = models.FloatField(null=True, blank=True)

    def __str__(self):
        return self.stock
