package com.pancho.costopastel

import android.content.Context
import android.net.Uri
import com.pancho.costopastel.model.Configuracion
import com.pancho.costopastel.model.Ingrediente
import com.pancho.costopastel.model.Receta
import com.pancho.costopastel.model.RecetaIngrediente
import org.apache.poi.ss.usermodel.CellType
import org.apache.poi.xssf.usermodel.XSSFWorkbook
import java.io.InputStream
import java.io.OutputStream

class ExcelManager(private val context: Context) {

    private var workbook: XSSFWorkbook = XSSFWorkbook()
    private var fileUri: Uri? = null

    companion object {
        const val HOJA_INGREDIENTES = "ingredientes"
        const val HOJA_RECETAS = "recetas"
        const val HOJA_RECETA_INGREDIENTES = "receta_ingredientes"
        const val HOJA_CONFIGURACION = "configuracion"
    }

    fun crearNuevoArchivo(uri: Uri) {
        fileUri = uri
        workbook = XSSFWorkbook()
        crearHojaIngredientes()
        crearHojaRecetas()
        crearHojaRecetaIngredientes()
        crearHojaConfiguracion()
        guardar()
    }

    fun abrirArchivo(uri: Uri) {
        fileUri = uri
        val stream: InputStream = context.contentResolver.openInputStream(uri)!!
        workbook = XSSFWorkbook(stream)
        stream.close()
    }

    fun guardar() {
        val uri = fileUri ?: return
        val stream: OutputStream = context.contentResolver.openOutputStream(uri, "wt")!!
        workbook.write(stream)
        stream.close()
    }

    // ---- CREAR HOJAS ----

    private fun crearHojaIngredientes() {
        val hoja = workbook.createSheet(HOJA_INGREDIENTES)
        val fila = hoja.createRow(0)
        fila.createCell(0).setCellValue("nombre")
        fila.createCell(1).setCellValue("precio")
        fila.createCell(2).setCellValue("unidad")
        fila.createCell(3).setCellValue("stock")
    }

    private fun crearHojaRecetas() {
        val hoja = workbook.createSheet(HOJA_RECETAS)
        val fila = hoja.createRow(0)
        fila.createCell(0).setCellValue("id")
        fila.createCell(1).setCellValue("nombre")
        fila.createCell(2).setCellValue("tiempo_hs")
        fila.createCell(3).setCellValue("porciones")
        fila.createCell(4).setCellValue("margen")
    }

    private fun crearHojaRecetaIngredientes() {
        val hoja = workbook.createSheet(HOJA_RECETA_INGREDIENTES)
        val fila = hoja.createRow(0)
        fila.createCell(0).setCellValue("receta_id")
        fila.createCell(1).setCellValue("ingrediente")
        fila.createCell(2).setCellValue("cantidad")
        fila.createCell(3).setCellValue("unidad")
    }

    private fun crearHojaConfiguracion() {
        val hoja = workbook.createSheet(HOJA_CONFIGURACION)
        val configs = listOf(
            Pair("moneda", "$"),
            Pair("costo_hora", "0.0"),
            Pair("envase", "0.0"),
            Pair("envio", "0.0"),
            Pair("margen_default", "40.0")
        )
        configs.forEachIndexed { index, (clave, valor) ->
            val fila = hoja.createRow(index)
            fila.createCell(0).setCellValue(clave)
            fila.createCell(1).setCellValue(valor)
        }
    }

    // ---- INGREDIENTES ----

    fun leerIngredientes(): MutableList<Ingrediente> {
        val lista = mutableListOf<Ingrediente>()
        val hoja = workbook.getSheet(HOJA_INGREDIENTES) ?: return lista
        for (i in 1..hoja.lastRowNum) {
            val fila = hoja.getRow(i) ?: continue
            lista.add(
                Ingrediente(
                    nombre = fila.getCell(0)?.stringCellValue ?: "",
                    precio = fila.getCell(1)?.numericCellValue ?: 0.0,
                    unidad = fila.getCell(2)?.stringCellValue ?: "",
                    stock = fila.getCell(3)?.numericCellValue ?: 0.0
                )
            )
        }
        return lista
    }

    fun guardarIngredientes(lista: List<Ingrediente>) {
        val hojaIndex = workbook.getSheetIndex(HOJA_INGREDIENTES)
        workbook.removeSheetAt(hojaIndex)
        val hoja = workbook.createSheet(HOJA_INGREDIENTES)
        workbook.setSheetOrder(HOJA_INGREDIENTES, hojaIndex)
        val header = hoja.createRow(0)
        header.createCell(0).setCellValue("nombre")
        header.createCell(1).setCellValue("precio")
        header.createCell(2).setCellValue("unidad")
        header.createCell(3).setCellValue("stock")
        lista.forEachIndexed { index, ing ->
            val fila = hoja.createRow(index + 1)
            fila.createCell(0).setCellValue(ing.nombre)
            fila.createCell(1).setCellValue(ing.precio)
            fila.createCell(2).setCellValue(ing.unidad)
            fila.createCell(3).setCellValue(ing.stock)
        }
    }

    // ---- RECETAS ----

    fun leerRecetas(): MutableList<Receta> {
        val lista = mutableListOf<Receta>()
        val hoja = workbook.getSheet(HOJA_RECETAS) ?: return lista
        for (i in 1..hoja.lastRowNum) {
            val fila = hoja.getRow(i) ?: continue
            lista.add(
                Receta(
                    id = fila.getCell(0)?.numericCellValue?.toInt() ?: 0,
                    nombre = fila.getCell(1)?.stringCellValue ?: "",
                    tiempoHs = fila.getCell(2)?.numericCellValue ?: 0.0,
                    porciones = fila.getCell(3)?.numericCellValue?.toInt() ?: 1,
                    margen = fila.getCell(4)?.numericCellValue ?: 40.0
                )
            )
        }
        return lista
    }

    fun guardarRecetas(lista: List<Receta>) {
        val hojaIndex = workbook.getSheetIndex(HOJA_RECETAS)
        workbook.removeSheetAt(hojaIndex)
        val hoja = workbook.createSheet(HOJA_RECETAS)
        workbook.setSheetOrder(HOJA_RECETAS, hojaIndex)
        val header = hoja.createRow(0)
        header.createCell(0).setCellValue("id")
        header.createCell(1).setCellValue("nombre")
        header.createCell(2).setCellValue("tiempo_hs")
        header.createCell(3).setCellValue("porciones")
        header.createCell(4).setCellValue("margen")
        lista.forEachIndexed { index, rec ->
            val fila = hoja.createRow(index + 1)
            fila.createCell(0).setCellValue(rec.id.toDouble())
            fila.createCell(1).setCellValue(rec.nombre)
            fila.createCell(2).setCellValue(rec.tiempoHs)
            fila.createCell(3).setCellValue(rec.porciones.toDouble())
            fila.createCell(4).setCellValue(rec.margen)
        }
    }

    // ---- RECETA INGREDIENTES ----

    fun leerRecetaIngredientes(recetaId: Int): MutableList<RecetaIngrediente> {
        val lista = mutableListOf<RecetaIngrediente>()
        val hoja = workbook.getSheet(HOJA_RECETA_INGREDIENTES) ?: return lista
        for (i in 1..hoja.lastRowNum) {
            val fila = hoja.getRow(i) ?: continue
            val id = fila.getCell(0)?.numericCellValue?.toInt() ?: continue
            if (id == recetaId) {
                lista.add(
                    RecetaIngrediente(
                        recetaId = id,
                        ingrediente = fila.getCell(1)?.stringCellValue ?: "",
                        cantidad = fila.getCell(2)?.numericCellValue ?: 0.0,
                        unidad = fila.getCell(3)?.stringCellValue ?: ""
                    )
                )
            }
        }
        return lista
    }

    fun guardarRecetaIngredientes(recetaId: Int, lista: List<RecetaIngrediente>) {
        val hoja = workbook.getSheet(HOJA_RECETA_INGREDIENTES) ?: return
        // Eliminamos las filas de esta receta
        val filasMantener = mutableListOf<RecetaIngrediente>()
        for (i in 1..hoja.lastRowNum) {
            val fila = hoja.getRow(i) ?: continue
            val id = fila.getCell(0)?.numericCellValue?.toInt() ?: continue
            if (id != recetaId) {
                filasMantener.add(
                    RecetaIngrediente(
                        recetaId = id,
                        ingrediente = fila.getCell(1)?.stringCellValue ?: "",
                        cantidad = fila.getCell(2)?.numericCellValue ?: 0.0,
                        unidad = fila.getCell(3)?.stringCellValue ?: ""
                    )
                )
            }
        }
        filasMantener.addAll(lista)
        val hojaIndex = workbook.getSheetIndex(HOJA_RECETA_INGREDIENTES)
        workbook.removeSheetAt(hojaIndex)
        val hojaNew = workbook.createSheet(HOJA_RECETA_INGREDIENTES)
        workbook.setSheetOrder(HOJA_RECETA_INGREDIENTES, hojaIndex)
        val header = hojaNew.createRow(0)
        header.createCell(0).setCellValue("receta_id")
        header.createCell(1).setCellValue("ingrediente")
        header.createCell(2).setCellValue("cantidad")
        header.createCell(3).setCellValue("unidad")
        filasMantener.forEachIndexed { index, ri ->
            val fila = hojaNew.createRow(index + 1)
            fila.createCell(0).setCellValue(ri.recetaId.toDouble())
            fila.createCell(1).setCellValue(ri.ingrediente)
            fila.createCell(2).setCellValue(ri.cantidad)
            fila.createCell(3).setCellValue(ri.unidad)
        }
    }

    // ---- CONFIGURACION ----

    fun leerConfiguracion(): Configuracion {
        val hoja = workbook.getSheet(HOJA_CONFIGURACION) ?: return Configuracion()
        val mapa = mutableMapOf<String, String>()
        for (i in 0..hoj