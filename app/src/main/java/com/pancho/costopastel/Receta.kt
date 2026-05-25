package com.pancho.costopastel.model

data class Receta(
    val id: Int,
    val nombre: String,
    val tiempoHs: Double,
    val porciones: Int,
    val margen: Double
)