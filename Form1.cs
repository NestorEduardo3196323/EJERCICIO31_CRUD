using System;
using System.Data;
using System.Data.OleDb;
using System.Windows.Forms;

namespace Imprimir_forma_ascendente_3196323
{
    public partial class Form1 : Form
    {
        string connStr = @"Provider=Microsoft.ACE.OLEDB.12.0;Data Source=C:\Users\nesto\Desktop\DSA 3°\Prof. Arcides\Modulo 1\Practica 3\CRUDS\Bases de datos\Imprimir_forma_ascendente_3196323.accdb;";

        public Form1()
        {
            InitializeComponent();
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            CargarGrid();
        }

        private void btnOrdenar_Click(object sender, EventArgs e)
        {
            double a, b, c, tmp;
            if (!double.TryParse(txtN1.Text, out a) ||
                !double.TryParse(txtN2.Text, out b) ||
                !double.TryParse(txtN3.Text, out c))
            {
                MessageBox.Show("Ingresa tres números válidos.");
                return;
            }
            if (a > b) { tmp = a; a = b; b = tmp; }
            if (a > c) { tmp = a; a = c; c = tmp; }
            if (b > c) { tmp = b; b = c; c = tmp; }
            txtO1.Text = a.ToString();
            txtO2.Text = b.ToString();
            txtO3.Text = c.ToString();
        }

        private void btnGuardar_Click(object sender, EventArgs e)
        {
            btnOrdenar_Click(sender, e);
            if (txtO1.Text == "") return;
            try
            {
                OleDbConnection conn = new OleDbConnection(connStr);
                conn.Open();
                OleDbCommand cmd = new OleDbCommand(
                    "INSERT INTO Orden3Numeros_3196323 (Numero1,Numero2,Numero3,Orden1,Orden2,Orden3,Fecha) VALUES (?,?,?,?,?,?,?)", conn);
                cmd.Parameters.AddWithValue("?", double.Parse(txtN1.Text));
                cmd.Parameters.AddWithValue("?", double.Parse(txtN2.Text));
                cmd.Parameters.AddWithValue("?", double.Parse(txtN3.Text));
                cmd.Parameters.AddWithValue("?", double.Parse(txtO1.Text));
                cmd.Parameters.AddWithValue("?", double.Parse(txtO2.Text));
                cmd.Parameters.AddWithValue("?", double.Parse(txtO3.Text));
                cmd.Parameters.AddWithValue("?", DateTime.Now.ToString("MM/dd/yyyy HH:mm:ss"));
                cmd.ExecuteNonQuery();
                conn.Close();
                MessageBox.Show("Guardado correctamente.");
                Limpiar();
                CargarGrid();
            }
            catch (Exception ex) { MessageBox.Show("Error: " + ex.Message); }
        }

        private void btnConsultar_Click(object sender, EventArgs e)
        {
            if (txtId.Text == "") { CargarGrid(); return; }
            try
            {
                OleDbConnection conn = new OleDbConnection(connStr);
                conn.Open();
                OleDbCommand cmd = new OleDbCommand(
                    "SELECT * FROM Orden3Numeros_3196323 WHERE Id=?", conn);
                cmd.Parameters.AddWithValue("?", int.Parse(txtId.Text));
                OleDbDataReader dr = cmd.ExecuteReader();
                if (dr.Read())
                {
                    txtN1.Text = dr["Numero1"].ToString();
                    txtN2.Text = dr["Numero2"].ToString();
                    txtN3.Text = dr["Numero3"].ToString();
                    txtO1.Text = dr["Orden1"].ToString();
                    txtO2.Text = dr["Orden2"].ToString();
                    txtO3.Text = dr["Orden3"].ToString();
                }
                else { MessageBox.Show("No se encontró el ID."); }
                conn.Close();
            }
            catch (Exception ex) { MessageBox.Show("Error: " + ex.Message); }
        }

        private void btnActualizar_Click(object sender, EventArgs e)
        {
            if (txtId.Text == "") { MessageBox.Show("Ingresa un ID."); return; }
            btnOrdenar_Click(sender, e);
            if (txtO1.Text == "") return;
            try
            {
                OleDbConnection conn = new OleDbConnection(connStr);
                conn.Open();
                OleDbCommand cmd = new OleDbCommand(
                    "UPDATE Orden3Numeros_3196323 SET Numero1=?,Numero2=?,Numero3=?,Orden1=?,Orden2=?,Orden3=?,Fecha=? WHERE Id=?", conn);
                cmd.Parameters.AddWithValue("?", double.Parse(txtN1.Text));
                cmd.Parameters.AddWithValue("?", double.Parse(txtN2.Text));
                cmd.Parameters.AddWithValue("?", double.Parse(txtN3.Text));
                cmd.Parameters.AddWithValue("?", double.Parse(txtO1.Text));
                cmd.Parameters.AddWithValue("?", double.Parse(txtO2.Text));
                cmd.Parameters.AddWithValue("?", double.Parse(txtO3.Text));
                cmd.Parameters.AddWithValue("?", DateTime.Now.ToString("MM/dd/yyyy HH:mm:ss"));
                cmd.Parameters.AddWithValue("?", int.Parse(txtId.Text));
                cmd.ExecuteNonQuery();
                conn.Close();
                MessageBox.Show("Actualizado correctamente.");
                Limpiar();
                CargarGrid();
            }
            catch (Exception ex) { MessageBox.Show("Error: " + ex.Message); }
        }

        private void btnEliminar_Click(object sender, EventArgs e)
        {
            if (txtId.Text == "") { MessageBox.Show("Ingresa un ID."); return; }
            if (MessageBox.Show("¿Eliminar ID " + txtId.Text + "?", "Confirmar",
                MessageBoxButtons.YesNo) == DialogResult.No) return;
            try
            {
                OleDbConnection conn = new OleDbConnection(connStr);
                conn.Open();
                OleDbCommand cmd = new OleDbCommand(
                    "DELETE FROM Orden3Numeros_3196323 WHERE Id=?", conn);
                cmd.Parameters.AddWithValue("?", int.Parse(txtId.Text));
                cmd.ExecuteNonQuery();
                conn.Close();
                MessageBox.Show("Eliminado correctamente.");
                Limpiar();
                CargarGrid();
            }
            catch (Exception ex) { MessageBox.Show("Error: " + ex.Message); }
        }

        private void btnLimpiar_Click(object sender, EventArgs e)
        {
            Limpiar();
        }

        private void dgvDatos_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;
            DataGridViewRow r = dgvDatos.Rows[e.RowIndex];
            txtId.Text = r.Cells["Id"].Value.ToString();
            txtN1.Text = r.Cells["Numero1"].Value.ToString();
            txtN2.Text = r.Cells["Numero2"].Value.ToString();
            txtN3.Text = r.Cells["Numero3"].Value.ToString();
            txtO1.Text = r.Cells["Orden1"].Value.ToString();
            txtO2.Text = r.Cells["Orden2"].Value.ToString();
            txtO3.Text = r.Cells["Orden3"].Value.ToString();
        }

        private void CargarGrid()
        {
            try
            {
                OleDbConnection conn = new OleDbConnection(connStr);
                OleDbDataAdapter da = new OleDbDataAdapter(
                    "SELECT * FROM Orden3Numeros_3196323 ORDER BY Id DESC", conn);
                DataTable dt = new DataTable();
                da.Fill(dt);
                dgvDatos.DataSource = dt;
            }
            catch (Exception ex) { MessageBox.Show("Error al cargar: " + ex.Message); }
        }

        private void Limpiar()
        {
            txtId.Text = txtN1.Text = txtN2.Text = txtN3.Text = "";
            txtO1.Text = txtO2.Text = txtO3.Text = "";
        }
    }
}
