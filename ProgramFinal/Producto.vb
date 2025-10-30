Imports MySql.Data.MySqlClient

Public Class Producto
    Private _id As Integer
    Private _nombre As String
    Private _precio As Decimal
    Private _categoria As String
    Private _idOriginal As Integer

    Private connectionString As String = "server=localhost;user id=root;password=;database=bd-ventas"

    Public Property Id As Integer
        Get
            Return _id
        End Get
        Set(value As Integer)
            _id = value
        End Set
    End Property

    Public Property Nombre As String
        Get
            Return _nombre
        End Get
        Set(value As String)
            _nombre = value
        End Set
    End Property

    Public Property Precio As Decimal
        Get
            Return _precio
        End Get
        Set(value As Decimal)
            _precio = value
        End Set
    End Property

    Public Property Categoria As String
        Get
            Return _categoria
        End Get
        Set(value As String)
            _categoria = value
        End Set
    End Property

    Public Property IdOriginal As Integer
        Get
            Return _idOriginal
        End Get
        Set(value As Integer)
            _idOriginal = value
        End Set
    End Property

    Public Sub New()
    End Sub

    Public Sub New(id As Integer, nombre As String, precio As Decimal, categoria As String)
        _id = id
        _nombre = nombre
        _precio = precio
        _categoria = categoria
    End Sub

    Public Function ObtenerTodos() As DataTable
        Dim tabla As New DataTable()
        Try
            Using con As New MySqlConnection(connectionString)
                con.Open()
                Dim sql As String = "SELECT Id, Nombre, Precio, Categoria FROM productos"
                Dim da As New MySqlDataAdapter(sql, con)
                da.Fill(tabla)
            End Using
        Catch ex As Exception
            MessageBox.Show("Error al obtener productos: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
        Return tabla
    End Function

    Public Sub Agregar()
        Try
            Using con As New MySqlConnection(connectionString)
                con.Open()
                Dim sql As String = "INSERT INTO productos (Id, Nombre, Precio, Categoria) VALUES (@Id, @Nombre, @Precio, @Categoria)"
                Using cmd As New MySqlCommand(sql, con)
                    cmd.Parameters.AddWithValue("@Id", _id)
                    cmd.Parameters.AddWithValue("@Nombre", _nombre)
                    cmd.Parameters.AddWithValue("@Precio", _precio)
                    cmd.Parameters.AddWithValue("@Categoria", _categoria)
                    cmd.ExecuteNonQuery()
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Error al agregar producto: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Public Sub Modificar()
        Try
            Using con As New MySqlConnection(connectionString)
                con.Open()

                Dim sql As String = "UPDATE productos SET Id=@IdNuevo, Nombre=@Nombre, Precio=@Precio, Categoria=@Categoria WHERE Id=@IdOriginal"

                Using cmd As New MySqlCommand(sql, con)
                    cmd.Parameters.AddWithValue("@IdNuevo", _id)
                    cmd.Parameters.AddWithValue("@Nombre", _nombre)
                    cmd.Parameters.AddWithValue("@Precio", _precio)
                    cmd.Parameters.AddWithValue("@Categoria", _categoria)
                    cmd.Parameters.AddWithValue("@IdOriginal", _idOriginal)
                    cmd.ExecuteNonQuery()
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Error al modificar producto: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Public Sub Eliminar()
        Try
            Using con As New MySqlConnection(connectionString)
                con.Open()
                Dim sql As String = "DELETE FROM productos WHERE Id=@Id"
                Using cmd As New MySqlCommand(sql, con)
                    cmd.Parameters.AddWithValue("@Id", _id)
                    cmd.ExecuteNonQuery()
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Error al eliminar producto: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub
End Class
