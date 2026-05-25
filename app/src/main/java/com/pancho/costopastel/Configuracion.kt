package com.pancho.costopastel.model

data class Configuracion(
    val moneda: String = "$",
    val costoHora: Double = 0.0,
    val envase: Double = 0.0,
    val envio: Double = 0.0,
    val margenDefault: Double = 40.0
)