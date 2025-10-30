Public Class Form1
    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles BtnABM.Click
        Dim opcion As DialogResult = MessageBox.Show("¿Desea administrar CLIENTES? (Si = Clientes / No = Productos)",
                                                    "Seleccionar ABM",
                                                    MessageBoxButtons.YesNo,
                                                    MessageBoxIcon.Question)
        If opcion = DialogResult.Yes Then
            Dim cli As New ABMClientes()
            cli.ShowDialog()
        ElseIf opcion = DialogResult.No Then
            Dim pro As New ABMProductos()
            pro.ShowDialog()
        End If
    End Sub

    Private Sub Button5_Click(sender As Object, e As EventArgs) Handles BtnSalir.Click
        End
    End Sub
End Class
