using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using ClosedXML.Excel;

namespace EXTRA_INFO
{
    public partial class GENERADOR : Form
    {
        private DataTable facturasEncontradas = null;
        public GENERADOR()
        {
            InitializeComponent();
            InicializarTablaFacturas();
        }

        private void button1_Click(object sender, EventArgs e)
        {

            if (string.IsNullOrWhiteSpace(fac.Text))
            {



                MessageBox.Show("CAMPO VACIO", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            string factura = fac.Text.Trim(); // TextBox donde se escribe la factura
            BuscarFactura(factura);
            fac.Text = "";
        }
        private void BuscarFactura(string numeroFactura)
        {

            // Obtener la ruta del escritorio del usuario actual
            string escritorio = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);

            // Nombre del archivo Excel que debe estar directamente en el escritorio
            string nombreArchivo = "COMPRAS TRANSLORSA ULTIMOS 12 MESES.xlsx";

            // Combinar la ruta del escritorio con el nombre del archivo
            string rutaArchivo = Path.Combine(escritorio, nombreArchivo);

            if (!File.Exists(rutaArchivo))
            {
                MessageBox.Show("El archivo no fue encontrado.");
                return;
            }

            try
            {
                using (var workbook = new XLWorkbook(rutaArchivo))
                {
                    var hoja = workbook.Worksheet("DimacoMiscelaneaDatosXML_Result");

                    if (!hoja.Tables.Contains("DimacoMiscelaneaDatosXML_Result"))
                    {
                        MessageBox.Show("La tabla no fue encontrada en la hoja.");
                        return;
                    }

                    var tabla = hoja.Table("DimacoMiscelaneaDatosXML_Result");




                    // Filtrar todas las filas que tienen el número de factura solicitado
                    var filasFactura = tabla.DataRange.Rows()
                        .Where(f => f.Field("NO. FACTURA").GetString().Equals(numeroFactura, StringComparison.OrdinalIgnoreCase))
                        .ToList();

                    if (filasFactura.Count == 0)
                    {
                        MessageBox.Show("No se encontró esa factura.");
                        return;
                    }

                    bool facturaYaAgregada = facturasEncontradas.AsEnumerable()
    .Any(row => row.Field<string>("NO. FACTURA").Equals(numeroFactura, StringComparison.OrdinalIgnoreCase));

                    if (facturaYaAgregada)
                    {
                        MessageBox.Show("La factura ya ha sido agregada anteriormente.", "Factura Duplicada", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                    // Sumar los valores de TOTAL de todas esas filas
                    decimal sumaTotalFactura = filasFactura.Sum(f => f.Field("TOTAL").GetValue<decimal>());

                    // Evaluar si esa suma supera el umbral
                    bool esAltoValor = sumaTotalFactura >= 2500;

                    // Agregar cada fila al DataTable
                    for (int i = 0; i < filasFactura.Count; i++)
                    {
                        var fila = filasFactura[i];
                        DataRow dr = facturasEncontradas.NewRow();

                        dr["FECHA REGISTRO"] = fila.Field("FECHA REGISTRO").GetDateTime().ToString("dd/MM/yyyy HH:mm");
                        dr["FECHA"] = fila.Field("FECHA").GetDateTime().ToShortDateString();
                        dr["NO. FACTURA"] = fila.Field("NO. FACTURA").GetString();
                        dr["PROVEEDOR"] = fila.Field("PROVEEDOR").GetString();
                        dr["PRODUCTO"] = fila.Field("PRODUCTO").GetString();
                        dr["CANTIDAD"] = fila.Field("CANTIDAD").GetValue<int>();
                        dr["COSTO"] = fila.Field("COSTO").GetValue<decimal>();
                        dr["TOTAL"] = fila.Field("TOTAL").GetValue<decimal>();
                        dr["DEPARTAMENTO"] = fila.Field("DEPARTAMENTO").GetString();
                        dr["VEHICULO"] = fila.Field("VEHICULO").GetString();
                       

                        // Solo al último registro se le asigna "ALTO VALOR" si corresponde
                        if (i == filasFactura.Count - 1 && sumaTotalFactura >= 2500)
                        {

                            DialogResult resultado = MessageBox.Show(
             "¿Factua con Total mayor a Q2,500.00 deseas colocarle ISR?",       
               "Confirmación",                           
            MessageBoxButtons.YesNo,                    
               MessageBoxIcon.Question                    
);

                            if (resultado == DialogResult.Yes)
                            {

                                decimal operacion = Math.Round((((decimal)sumaTotalFactura / 1.12m) * 0.12m) * 0.15m, 2);

                                dr["ISR CALCULO"] = operacion.ToString();

                            }
                            else
                            {
                                dr["ISR CALCULO"] = DBNull.Value;
                            }


                           
                        }
                        else
                        {
                            dr["ISR CALCULO"] = DBNull.Value;
                        }
                       
                        facturasEncontradas.Rows.Add(dr);
                    }
                   
                    dataGridView1.Refresh();
                }

                // Refrescar vista por si acaso
                dataGridView1.Refresh();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ocurrió un error: " + ex.Message);
            }
        }
        private void InicializarTablaFacturas()
        {
            facturasEncontradas = new DataTable();
            facturasEncontradas.Columns.Add("FECHA REGISTRO");
            facturasEncontradas.Columns.Add("FECHA");
            facturasEncontradas.Columns.Add("NO. FACTURA");
            facturasEncontradas.Columns.Add("PROVEEDOR");
            facturasEncontradas.Columns.Add("PRODUCTO");
            facturasEncontradas.Columns.Add("CANTIDAD", typeof(int));
            facturasEncontradas.Columns.Add("COSTO", typeof(decimal));
            facturasEncontradas.Columns.Add("TOTAL", typeof(decimal));
            facturasEncontradas.Columns.Add("DEPARTAMENTO");
            facturasEncontradas.Columns.Add("VEHICULO");

            // ✅ Agregar columna que está dando error
            facturasEncontradas.Columns.Add("ISR CALCULO", typeof(decimal));

            dataGridView1.AutoGenerateColumns = false;

            string[] columnas = { "FECHA REGISTRO", "FECHA", "NO. FACTURA", "PROVEEDOR", "PRODUCTO", "CANTIDAD", "COSTO", "TOTAL", "DEPARTAMENTO", "VEHICULO", "ISR CALCULO" };
            foreach (var col in columnas)
            {
                dataGridView1.Columns.Add(new DataGridViewTextBoxColumn()
                {
                    Name = col.Replace(" ", "_"),
                    HeaderText = col,
                    DataPropertyName = col
                });
            }

            dataGridView1.DataSource = facturasEncontradas;

            
        }

        private void Form1_Load(object sender, EventArgs e)
        {
          



        }

        private void button2_Click(object sender, EventArgs e)
        {

            decimal sumaTotal = 0m;
            decimal sumaISR = 0m;

            // Recorrer todas las filas del DataGridView
            foreach (DataGridViewRow fila in dataGridView1.Rows)
            {
                if (!fila.IsNewRow)
                {
                    // Sumar la columna "TOTAL"
                    if (fila.Cells["TOTAL"].Value != null && decimal.TryParse(fila.Cells["TOTAL"].Value.ToString(), out decimal total))
                    {
                        sumaTotal += total;
                    }

                    // Sumar la columna "ISR CALCULO"
                    if (fila.Cells["ISR_CALCULO"].Value != null && decimal.TryParse(fila.Cells["ISR_CALCULO"].Value.ToString(), out decimal isr))
                    {
                        sumaISR += isr;
                    }
                }
            }

            decimal totalAPagar = sumaTotal - sumaISR;

            // Agregar filas al DataTable (que es el origen del DataGridView)
            DataTable dt = (DataTable)dataGridView1.DataSource;

            // Fila 1: Total Factura
            DataRow fila1 = dt.NewRow();
            fila1["PRODUCTO"] = "TOTAL FACTURAS";
            fila1["TOTAL"] = sumaTotal.ToString("F2");
            dt.Rows.Add(fila1);

            // Fila 2: Total Retenciones
            DataRow fila2 = dt.NewRow();
            fila2["PRODUCTO"] = "TOTAL RETENCIONES";
            fila2["TOTAL"] = sumaISR.ToString("F2");
            dt.Rows.Add(fila2);

            // Fila 3: Total a Pagar
            DataRow fila3 = dt.NewRow();
            fila3["PRODUCTO"] = "TOTAL A PAGAR";
            fila3["TOTAL"] = totalAPagar.ToString("F2");
            dt.Rows.Add(fila3);



        }

        private void button3_Click(object sender, EventArgs e)
        {
            CopiarDataGridViewAlPortapapeles(dataGridView1);
            MessageBox.Show("Datos copiados al portapapeles.");
        }
        private void CopiarDataGridViewAlPortapapeles(DataGridView dgv)
        {
            // Construir texto con encabezados y filas separados por tabulaciones
            StringBuilder sb = new StringBuilder();

            // Agregar encabezados
            for (int i = 0; i < dgv.Columns.Count; i++)
            {
                sb.Append(dgv.Columns[i].HeaderText);
                if (i < dgv.Columns.Count - 1)
                    sb.Append("\t");
            }
            sb.AppendLine();

            // Agregar filas
            foreach (DataGridViewRow row in dgv.Rows)
            {
                if (row.IsNewRow) continue; // ignorar la fila para nueva entrada

                for (int i = 0; i < dgv.Columns.Count; i++)
                {
                    var valor = row.Cells[i].Value;
                    sb.Append(valor?.ToString() ?? "");
                    if (i < dgv.Columns.Count - 1)
                        sb.Append("\t");
                }
                sb.AppendLine();
            }

            // Copiar al portapapeles
            Clipboard.SetText(sb.ToString());
        }

        private void button4_Click(object sender, EventArgs e)
        {
            facturasEncontradas.Clear();
        }

        private void fac_TextChanged(object sender, EventArgs e)
        {

        }
    }
    }
    

