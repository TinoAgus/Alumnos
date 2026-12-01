Imports System.IO
Imports System.Diagnostics
Imports MySqlConnector

Public Class Form1
    ' 1. Cargar los datos automáticamente al abrir el formulario
    Private Sub Form1_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        CargarDatos()
    End Sub

    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click
        Dim miFormulario As New Form2()
        miFormulario.Show()
    End Sub

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        If String.IsNullOrWhiteSpace(TextBox1.Text) OrElse
           String.IsNullOrWhiteSpace(TextBox2.Text) OrElse
           String.IsNullOrWhiteSpace(TextBox3.Text) OrElse
           String.IsNullOrWhiteSpace(TextBox4.Text) OrElse
           String.IsNullOrWhiteSpace(TextBox5.Text) Then
            MessageBox.Show("Por favor, completa todos los campos", "Aviso", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' Validar que la edad sea un número entero válido
        Dim edadValida As Integer
        If Not Integer.TryParse(TextBox2.Text, edadValida) Then
            MessageBox.Show("Ingrese un número entero válido para la edad.", "Error de formato", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' Conexión con la base de datos (corregido User ID)
        Dim conectaConexion As String =
            "Server=localhost;" &
            "Port=3307;" &
            "User ID=root;" &
            "Password=1234;" &
            "Database=Escuela;"

        Dim insertarAlumnos As String =
            "INSERT INTO Escuela.Alumnos (Nombre, Edad, Correo, Carrera, Universidad) " &
            "VALUES (@Nombre, @Edad, @Correo, @Carrera, @Universidad);"

        Try
            Using conexion As New MySqlConnection(conectaConexion)
                conexion.Open()

                Using comando As New MySqlCommand(insertarAlumnos, conexion)
                    comando.Parameters.AddWithValue("@Nombre", TextBox1.Text.Trim())
                    comando.Parameters.AddWithValue("@Edad", edadValida)
                    comando.Parameters.AddWithValue("@Correo", TextBox3.Text.Trim())
                    comando.Parameters.AddWithValue("@Carrera", TextBox4.Text.Trim())
                    comando.Parameters.AddWithValue("@Universidad", TextBox5.Text.Trim())

                    Dim filasAfectadas As Integer = comando.ExecuteNonQuery()

                    If filasAfectadas > 0 Then
                        ' Corregidas las comas en lugar de &
                        MessageBox.Show("¡Alumno registrado correctamente!",
                                        "Éxito",
                                        MessageBoxButtons.OK,
                                        MessageBoxIcon.Information)

                        ' Limpiar los textos después de guardar
                        TextBox1.Clear()
                        TextBox2.Clear()
                        TextBox3.Clear()
                        TextBox4.Clear()
                        TextBox5.Clear()

                        ' 2. Actualizar el DataGridView con el nuevo alumno
                        CargarDatos()
                    End If
                End Using
            End Using

            ' Corregido: MySqlException primero, Exception después
        Catch ex As MySqlException
            MessageBox.Show("Error de MySQL: " & ex.Message,
                            "Error de Base de Datos",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
        Catch ex As Exception
            MessageBox.Show("Ocurrió un error: " & ex.Message,
                            "Error General",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub CargarDatos()
        Dim conectaConexion As String =
            "Server=localhost;" &
            "Port=3307;" &
            "User ID=root;" &
            "Password=1234;" &
            "Database=Escuela;"

        Dim consultaSQL As String = "SELECT IdAlumno, Nombre, Edad, Correo, Carrera, Universidad FROM Escuela.Alumnos;"

        Try
            Using conexion As New MySqlConnection(conectaConexion)
                Using adaptador As New MySqlDataAdapter(consultaSQL, conexion)
                    Dim tablaAlumnos As New DataTable()
                    adaptador.Fill(tablaAlumnos)

                    DataGridView1.DataSource = tablaAlumnos
                End Using
            End Using

        Catch ex As MySqlException
            MessageBox.Show("Error de MySQL al cargar datos: " & ex.Message,
                            "Error de Base de Datos",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
        Catch ex As Exception
            MessageBox.Show("Ocurrió un error: " & ex.Message,
                            "Error General",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub Button3_Click(sender As Object, e As EventArgs) Handles Button3.Click
        Dim conectaConexion As String =
        "Server=localhost;" &
        "Port=3307;" &
        "User ID=root;" &
        "Password=1234;" &
        "Database=Escuela;"

        Dim consultaSQL As String = "SELECT IdAlumno, Nombre, Edad, Correo, Carrera, Universidad FROM Escuela.Alumnos;"
        Dim consultaGrafica As String = "SELECT Carrera, COUNT(*) AS Total FROM Escuela.Alumnos GROUP BY Carrera ORDER BY Total DESC;"

        Try
            Dim tablaAlumnos As New DataTable()
            Dim tablaCarreras As New DataTable()

            Using conexion As New MySqlConnection(conectaConexion)
                ' 1. Obtener todos los alumnos para la tabla detallada
                Using adaptador As New MySqlDataAdapter(consultaSQL, conexion)
                    adaptador.Fill(tablaAlumnos)
                End Using

                ' 2. Obtener el conteo agrupado por carrera para la gráfica
                Using adaptadorGrafica As New MySqlDataAdapter(consultaGrafica, conexion)
                    adaptadorGrafica.Fill(tablaCarreras)
                End Using
            End Using

            If tablaAlumnos.Rows.Count = 0 Then
                MessageBox.Show("No hay alumnos registrados para generar el reporte.", "Aviso", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Exit Sub
            End If

            ' Calcular el valor máximo para escalar las barras al 100% del ancho disponible
            Dim maxAlumnos As Integer = 1
            For Each filaCarrera As DataRow In tablaCarreras.Rows
                Dim cantidad As Integer = Convert.ToInt32(filaCarrera("Total"))
                If cantidad > maxAlumnos Then maxAlumnos = cantidad
            Next

            ' Construir el contenido HTML del reporte
            Dim html As New System.Text.StringBuilder()
            html.AppendLine("<!DOCTYPE html><html><head><meta charset='UTF-8'>")
            html.AppendLine("<title>Reporte de Alumnos</title>")
            html.AppendLine("<style>")
            html.AppendLine("body { font-family: Arial, sans-serif; margin: 30px; color: #222; }")
            html.AppendLine("h1 { color: #1b396a; margin-bottom: 5px; }")
            html.AppendLine("h2 { color: #1b396a; font-size: 18px; margin-top: 25px; border-bottom: 2px solid #1b396a; padding-bottom: 5px; }")
            html.AppendLine("p.meta { color: #555; margin-top: 0; }")

            ' Estilos de la gráfica de barras
            html.AppendLine(".grafica-contenedor { background: #f8f9fa; border: 1px solid #ddd; border-radius: 6px; padding: 15px 20px; margin-top: 15px; }")
            html.AppendLine(".barra-fila { display: flex; align-items: center; margin-bottom: 10px; }")
            html.AppendLine(".barra-etiqueta { width: 220px; font-weight: bold; font-size: 14px; padding-right: 10px; }")
            html.AppendLine(".barra-fondo { flex: 1; background-color: #e2e8f0; border-radius: 4px; height: 24px; overflow: hidden; }")
            html.AppendLine(".barra-relleno { background-color: #1b396a; height: 100%; color: white; font-size: 12px; font-weight: bold; line-height: 24px; padding-left: 8px; box-sizing: border-box; print-color-adjust: exact; -webkit-print-color-adjust: exact; }")
            html.AppendLine(".barra-valor { width: 70px; text-align: right; font-size: 14px; font-weight: bold; color: #1b396a; }")

            ' Estilos de la tabla
            html.AppendLine("table { width: 100%; border-collapse: collapse; margin-top: 15px; }")
            html.AppendLine("th, td { border: 1px solid #ccc; padding: 8px; text-align: left; font-size: 14px; }")
            html.AppendLine("th { background-color: #1b396a; color: white; print-color-adjust: exact; -webkit-print-color-adjust: exact; }")
            html.AppendLine("tr:nth-child(even) { background-color: #f2f2f2; }")
            html.AppendLine("</style></head><body>")

            ' Encabezado
            html.AppendLine("<h1>Reporte General de Alumnos</h1>")
            html.AppendLine("<p class='meta'>Fecha de emisión: " & DateTime.Now.ToString("dd/MM/yyyy HH:mm") & " | Total de registros: " & tablaAlumnos.Rows.Count & "</p>")

            ' Sección de Gráfica de Barras
            html.AppendLine("<h2>Comparativa de Alumnos por Carrera</h2>")
            html.AppendLine("<div class='grafica-contenedor'>")

            For Each filaCarrera As DataRow In tablaCarreras.Rows
                Dim nombreCarrera As String = filaCarrera("Carrera").ToString()
                Dim totalCarrera As Integer = Convert.ToInt32(filaCarrera("Total"))
                Dim porcentajeAncho As Double = (totalCarrera / maxAlumnos) * 100
                Dim porcentajeTotal As Double = (totalCarrera / tablaAlumnos.Rows.Count) * 100

                html.AppendLine("<div class='barra-fila'>")
                html.AppendLine("  <div class='barra-etiqueta'>" & nombreCarrera & "</div>")
                html.AppendLine("  <div class='barra-fondo'>")
                html.AppendLine("    <div class='barra-relleno' style='width: " & porcentajeAncho.ToString("0.0", System.Globalization.CultureInfo.InvariantCulture) & "%;'>" & porcentajeTotal.ToString("0.0") & "%</div>")
                html.AppendLine("  </div>")
                html.AppendLine("  <div class='barra-valor'>" & totalCarrera & " alum.</div>")
                html.AppendLine("</div>")
            Next

            html.AppendLine("</div>")

            ' Sección de Tabla Detallada
            html.AppendLine("<h2>Listado Detallado de Alumnos</h2>")
            html.AppendLine("<table><tr>")
            html.AppendLine("<th>ID</th><th>Nombre</th><th>Edad</th><th>Correo</th><th>Carrera</th><th>Universidad</th>")
            html.AppendLine("</tr>")

            For Each fila As DataRow In tablaAlumnos.Rows
                html.AppendLine("<tr>")
                html.AppendLine("<td>" & fila("IdAlumno").ToString() & "</td>")
                html.AppendLine("<td>" & fila("Nombre").ToString() & "</td>")
                html.AppendLine("<td>" & fila("Edad").ToString() & "</td>")
                html.AppendLine("<td>" & fila("Correo").ToString() & "</td>")
                html.AppendLine("<td>" & fila("Carrera").ToString() & "</td>")
                html.AppendLine("<td>" & fila("Universidad").ToString() & "</td>")
                html.AppendLine("</tr>")
            Next

            html.AppendLine("</table></body></html>")

            ' Guardar archivo y abrirlo automáticamente
            Dim rutaArchivo As String = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop), "Reporte_Alumnos.html")
            File.WriteAllText(rutaArchivo, html.ToString(), System.Text.Encoding.UTF8)

            Dim psi As New ProcessStartInfo(rutaArchivo) With {.UseShellExecute = True}
            Process.Start(psi)

        Catch ex As Exception
            MessageBox.Show("Error al generar el reporte: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub
End Class