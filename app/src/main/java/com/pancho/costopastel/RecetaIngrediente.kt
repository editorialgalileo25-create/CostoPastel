package com.pancho.costopastel.model

data class RecetaIngrediente(
    val recetaId: Int,
    val ingrediente: String,
    val cantidad: Double,
    val unidad: String
)