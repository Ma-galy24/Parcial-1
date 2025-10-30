Imports MySql.Data.MySqlClient

Public Class ABMProductos
    Private prod As New Producto()

    Private idOriginalProducto As Integer

    Private Sub ABMProductos_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        CargarProductos()
    End Sub

    Private Sub CargarProductos()
        DgvProductos.DataSource = prod.ObtenerTodos()
        LimpiarCampos()
    End Sub

    Private Sub LimpiarCampos()
        TxtId.Clear()
        TxtNombre.Clear()
        TxtPrecio.Clear()
        TxtCategoria.Clear()
    End Sub

    Private Sub BtnAlta_Click(sender As Object, e As EventArgs) Handles BtnAlta.Click
        If String.IsNullOrWhiteSpace(TxtId.Text) OrElse
           String.IsNullOrWhiteSpace(TxtNombre.Text) OrElse
           String.IsNullOrWhiteSpace(TxtPrecio.Text) OrElse
           String.IsNullOrWhiteSpace(TxtCategoria.Text) Then

            MessageBox.Show("Complete todos los campos antes de agregar un producto.", "Atención",
                            MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Dim precio As Decimal
        If Not Decimal.TryParse(TxtPrecio.Text, precio) Then
            MessageBox.Show("El precio debe ser un número válido.", "Error",
                            MessageBoxButtons.OK, MessageBoxIcon.Error)
            Return
        End If

        Dim p As New Producto(CInt(TxtId.Text), TxtNombre.Text, TxtPrecio.Text, TxtCategoria.Text)
        p.Agregar()
        MessageBox.Show("Producto agregado correctamente.", "Éxito", MessageBoxButtons.OK, MessageBoxIcon.Information)
        CargarProductos()
    End Sub

    Private Sub BtnBaja_Click(sender As Object, e As EventArgs) Handles BtnBaja.Click
        If String.IsNullOrWhiteSpace(TxtId.Text) Then
            MessageBox.Show("Seleccione un producto para eliminar.", "Atención",
                            MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        If MessageBox.Show("¿Está seguro de eliminar este producto?", "Confirmar",
                           MessageBoxButtons.YesNo, MessageBoxIcon.Question) = DialogResult.Yes Then

            Dim p As New Producto()
            p.Id = CInt(TxtId.Text)
            p.Eliminar()
            MessageBox.Show("Producto eliminado correctamente.", "Éxito", MessageBoxButtons.OK, MessageBoxIcon.Information)
            CargarProductos()
        End If
    End Sub

    Private Sub BtnModificar_Click(sender As Object, e As EventArgs) Handles BtnModificar.Click
        If String.IsNullOrWhiteSpace(TxtId.Text) OrElse
           String.IsNullOrWhiteSpace(TxtNombre.Text) OrElse
           String.IsNullOrWhiteSpace(TxtPrecio.Text) OrElse
           String.IsNullOrWhiteSpace(TxtCategoria.Text) Then

            MessageBox.Show("Complete todos los campos antes de modificar el producto.", "Atención",
                            MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Dim precio As Decimal
        If Not Decimal.TryParse(TxtPrecio.Text, precio) Then
            MessageBox.Show("El precio debe ser un número válido.", "Error",
                            MessageBoxButtons.OK, MessageBoxIcon.Error)
            Return
        End If

        Dim p As New Producto(CInt(TxtId.Text), TxtNombre.Text, precio, TxtCategoria.Text)
        p.Modificar()
        MessageBox.Show("Producto modificado correctamente.", "Éxito", MessageBoxButtons.OK, MessageBoxIcon.Information)
        CargarProductos()
    End Sub

    Private Sub DgvProductos_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles DgvProductos.CellClick
        If e.RowIndex >= 0 Then
            Dim fila As DataGridViewRow = DgvProductos.Rows(e.RowIndex)

            TxtId.Text = fila.Cells("Id").Value
            TxtNombre.Text = fila.Cells("Nombre").Value.ToString()
            TxtPrecio.Text = fila.Cells("Precio").Value
            TxtCategoria.Text = fila.Cells("Categoria").Value.ToString()
            idOriginalProducto = CInt(fila.Cells("id").Value)
        End If
    End Sub

    Private Sub BtnVolver_Click(sender As Object, e As EventArgs) Handles BtnVolver.Click
        Form1.Show()
        Me.Hide()
    End Sub
End Class
