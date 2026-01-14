// PanelCentral.cs
using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using ClosedXML.Excel;

namespace ExcelFinanzas
{
    public partial class PanelCentral : Form
    {
        private TextBox txtIngresoFacMovil;
        private TextBox txtIngresoFacRedFija;
        private TextBox txtIngresoIngMovil;
        private TextBox txtIngresoIngRedFija;

        private Button btnCargarIngresoFacMovil;
        private Button btnCargarIngresoFacRedFija;
        private Button btnCargarIngresoIngMovil;
        private Button btnCargarIngresoIngRedFija;

        // UI Controls
        private TextBox txtModificar;
        private TextBox txtGastosIngenieria;
        private TextBox txtGastosFacilities;
        private Label lblResultado;
        private Label lblResultadoGastos;
        private Label lblEstado;
        private Button btnComparar;
        private Button btnCargarModificar;
        private Button btnCargarGastosIngenieria;
        private Button btnCargarGastosFacilities;
        private ListBox comboMes;
        private DateTimePicker pickerAnio;
        private Button btnDiscrepanciasIng;
        private Button btnDiscrepanciasFac;
        private Button btnRestablecer;

        // Paths
        private string pathModificar;
        private string pathGastosIngenieria;
        private string pathGastosFacilities;
        // Paths nuevos para los ingresos
        private string pathIngresosFacMovil;
        private string pathIngresosFacRedFija;
        private string pathIngresosIngMovil;
        private string pathIngresosIngRedFija;

        private class DiscrepanciaRecord
        {
            public string Proyecto { get; set; }
            public string Etiquetas { get; set; }
            public string Reporte { get; set; }
            public DateTime Fecha { get; set; }
            public decimal Importe { get; set; }
        }
        public PanelCentral()
        {
            InitializeComponent();
            this.MaximizeBox = false;
            this.FormBorderStyle = FormBorderStyle.FixedSingle;
        }

        private void InitializeComponent()
        {
            // Form
            this.BackColor = Color.Black;
            this.ForeColor = Color.White;
            this.ClientSize = new Size(1200, 1000);
            this.Text = "PanelCentral";



            // Panel contenedor principal
            var mainPanel = new Panel
            {
                BorderStyle = BorderStyle.FixedSingle,
                Location = new Point(100, 50),
                Size = new Size(700, 850),
                BackColor = Color.Black,
                AutoScroll = true
            };
            this.Controls.Add(mainPanel);

            btnRestablecer = new Button
            {
                Text = "Restablecer",
                Size = new Size(100, 25),
                // mainPanel tiene Width = 600, así que 600 - 100 - 10 = 490
                Location = new Point(490, 10),
                Anchor = AnchorStyles.Top | AnchorStyles.Right
            };
            btnRestablecer.Click += BtnRestablecer_Click;
            mainPanel.Controls.Add(btnRestablecer);

            // Label + TextBox + botón para fichero a modificar
            var lblModificar = new Label
            {
                Text = "Excel a modificar:",
                Location = new Point(100, 0),
                ForeColor = Color.White,
                AutoSize = true
            };
            mainPanel.Controls.Add(lblModificar);

            txtModificar = new TextBox
            {
                Location = new Point(100, 20),
                Size = new Size(300, 25),
                ReadOnly = true,
                Text = "Cargar fichero a modificar",
                ForeColor = Color.Gray
            };
            mainPanel.Controls.Add(txtModificar);

            btnCargarModificar = new Button
            {
                Text = "📁",
                Location = new Point(410, 20),
                Size = new Size(40, 25)
            };
            btnCargarModificar.Click += BtnCargarModificar_Click;
            mainPanel.Controls.Add(btnCargarModificar);

            // ─────────────────────────────────────────────────────────────────
            // Label + TextBox + botón para fichero gastos Ingeniería
            var lblGastosIng = new Label
            {
                Text = "Gastos Ingeniería:",
                Location = new Point(100, 50),
                ForeColor = Color.White,
                AutoSize = true
            };
            mainPanel.Controls.Add(lblGastosIng);

            txtGastosIngenieria = new TextBox
            {
                Location = new Point(100, 70),
                Size = new Size(300, 25),
                ReadOnly = true,
                Text = "Cargar fichero gastos Ingeniería",
                ForeColor = Color.Gray
            };
            mainPanel.Controls.Add(txtGastosIngenieria);

            btnCargarGastosIngenieria = new Button
            {
                Text = "📁",
                Location = new Point(410, 70),
                Size = new Size(40, 25)
            };
            btnCargarGastosIngenieria.Click += BtnCargarGastosIngenieria_Click;
            mainPanel.Controls.Add(btnCargarGastosIngenieria);

            // ─────────────────────────────────────────────────────────────────
            // Label + TextBox + botón para fichero gastos Facilities
            var lblGastosFac = new Label
            {
                Text = "Gastos Facilities:",
                Location = new Point(100, 100),
                ForeColor = Color.White,
                AutoSize = true
            };
            mainPanel.Controls.Add(lblGastosFac);

            txtGastosFacilities = new TextBox
            {
                Location = new Point(100, 120),
                Size = new Size(300, 25),
                ReadOnly = true,
                Text = "Cargar fichero gastos Facilities",
                ForeColor = Color.Gray
            };
            mainPanel.Controls.Add(txtGastosFacilities);

            btnCargarGastosFacilities = new Button
            {
                Text = "📁",
                Location = new Point(410, 120),
                Size = new Size(40, 25)
            };
            btnCargarGastosFacilities.Click += BtnCargarGastosFacilities_Click;
            mainPanel.Controls.Add(btnCargarGastosFacilities);

            int topBase = 200; // altura inicial después de los primeros bloques (modificar + gastos)
            int spacing = 50;

            // ----------------------------- Ingresos Facilities Móvil -----------------------------
            var lblIngresoFacMovil = new Label
            {
                Text = "Ingresos Facilities Móvil:",
                Location = new Point(100, topBase),
                ForeColor = Color.White,
                AutoSize = true
            };
            mainPanel.Controls.Add(lblIngresoFacMovil);

            txtIngresoFacMovil = new TextBox
            {
                Location = new Point(100, topBase + 20),
                Size = new Size(300, 25),
                ReadOnly = true,
                Text = "Cargar Ingresos Facilities Móvil",
                ForeColor = Color.Gray
            };
            mainPanel.Controls.Add(txtIngresoFacMovil);

            btnCargarIngresoFacMovil = new Button
            {
                Text = "📁",
                Location = new Point(410, topBase + 20),
                Size = new Size(40, 25)
            };
            btnCargarIngresoFacMovil.Click += BtnCargarIngresoFacMovil_Click;
            mainPanel.Controls.Add(btnCargarIngresoFacMovil);

            topBase += spacing;

            // ----------------------------- Ingresos Facilities Red Fija -----------------------------
            var lblIngresoFacRedFija = new Label
            {
                Text = "Ingresos Facilities Red Fija:",
                Location = new Point(100, topBase),
                ForeColor = Color.White,
                AutoSize = true
            };
            mainPanel.Controls.Add(lblIngresoFacRedFija);

            txtIngresoFacRedFija = new TextBox
            {
                Location = new Point(100, topBase + 20),
                Size = new Size(300, 25),
                ReadOnly = true,
                Text = "Cargar Ingresos Facilities Red Fija",
                ForeColor = Color.Gray
            };
            mainPanel.Controls.Add(txtIngresoFacRedFija);

            btnCargarIngresoFacRedFija = new Button
            {
                Text = "📁",
                Location = new Point(410, topBase + 20),
                Size = new Size(40, 25)
            };
            btnCargarIngresoFacRedFija.Click += BtnCargarIngresoFacRedFija_Click;
            mainPanel.Controls.Add(btnCargarIngresoFacRedFija);

            topBase += spacing;

            // ----------------------------- Ingresos Ingeniería Móvil -----------------------------
            var lblIngresoIngMovil = new Label
            {
                Text = "Ingresos Ingeniería Móvil:",
                Location = new Point(100, topBase),
                ForeColor = Color.White,
                AutoSize = true
            };
            mainPanel.Controls.Add(lblIngresoIngMovil);

            txtIngresoIngMovil = new TextBox
            {
                Location = new Point(100, topBase + 20),
                Size = new Size(300, 25),
                ReadOnly = true,
                Text = "Cargar Ingresos Ingeniería Móvil",
                ForeColor = Color.Gray
            };
            mainPanel.Controls.Add(txtIngresoIngMovil);

            btnCargarIngresoIngMovil = new Button
            {
                Text = "📁",
                Location = new Point(410, topBase + 20),
                Size = new Size(40, 25)
            };
            btnCargarIngresoIngMovil.Click += BtnCargarIngresoIngMovil_Click;
            mainPanel.Controls.Add(btnCargarIngresoIngMovil);

            topBase += spacing;

            // ----------------------------- Ingresos Ingeniería Red Fija -----------------------------
            var lblIngresoIngRedFija = new Label
            {
                Text = "Ingresos Ingeniería Red Fija:",
                Location = new Point(100, topBase),
                ForeColor = Color.White,
                AutoSize = true
            };
            mainPanel.Controls.Add(lblIngresoIngRedFija);

            txtIngresoIngRedFija = new TextBox
            {
                Location = new Point(100, topBase + 20),
                Size = new Size(300, 25),
                ReadOnly = true,
                Text = "Cargar Ingresos Ingeniería Red Fija",
                ForeColor = Color.Gray
            };
            mainPanel.Controls.Add(txtIngresoIngRedFija);

            btnCargarIngresoIngRedFija = new Button
            {
                Text = "📁",
                Location = new Point(410, topBase + 20),
                Size = new Size(40, 25)
            };
            btnCargarIngresoIngRedFija.Click += BtnCargarIngresoIngRedFija_Click;
            mainPanel.Controls.Add(btnCargarIngresoIngRedFija);

        

        // ─────────────────────────────────────────────────────────────────
        // Selector de año
        pickerAnio = new DateTimePicker
            {
                Format = DateTimePickerFormat.Custom,
                CustomFormat = "yyyy",
                ShowUpDown = true,
                Location = new Point(100, 170),
                Size = new Size(100, 25)
            };
            mainPanel.Controls.Add(pickerAnio);

            var lblAnio = new Label
            {
                Text = "AÑO",
                Location = new Point(100, 150),
                ForeColor = Color.White
            };
            mainPanel.Controls.Add(lblAnio);

            // Selector de mes
            comboMes = new ListBox
            {
                SelectionMode = SelectionMode.MultiSimple,
                Location = new Point(250, 170),
                Size = new Size(150, 40)
            };
            var meses = new[]
            {
    "Enero","Febrero","Marzo","Abril","Mayo","Junio",
    "Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre"
};
            comboMes.Items.AddRange(meses);
            comboMes.SetSelected(DateTime.Now.Month - 1, true); // seleccionar mes actual por defecto
            mainPanel.Controls.Add(comboMes);


            var lblMes = new Label
            {
                Text = "MES",
                Location = new Point(250, 150),
                ForeColor = Color.White
            };
            mainPanel.Controls.Add(lblMes);

          

            // ─────────────────────────────────────────────────────────────────
            // Botón ejecutar
            btnComparar = new Button
            {
                Text = "Ejecutar",
                Location = new Point(200, 400),
                Size = new Size(200, 30)
            };
            btnComparar.Click += BtnComparar_Click;
            mainPanel.Controls.Add(btnComparar);

            // Label de estado
            lblEstado = new Label
            {
                Text = "",
                Location = new Point(320, 360),
                Size = new Size(250, 30),
                ForeColor = Color.Yellow
            };
            mainPanel.Controls.Add(lblEstado);

            // Label de sumas
            lblResultadoGastos = new Label
            {
                Text = "",
                AutoSize = true,
                ForeColor = Color.White,
                BackColor = Color.Black,
                Location = new Point(100, 410)
            };
            mainPanel.Controls.Add(lblResultadoGastos);


            // Botón Discrepancias Ingeniería
            btnDiscrepanciasIng = new Button
            {
                Text = "Discrepancias Ingeniería",
                Location = new Point(100, 450),
                Size = new Size(200, 30)
            };
            btnDiscrepanciasIng.Click += BtnDiscrepanciasIng_Click;
            mainPanel.Controls.Add(btnDiscrepanciasIng);

            // Botón Discrepancias Facilities
            btnDiscrepanciasFac = new Button
            {
                Text = "Discrepancias Facilities",
                Location = new Point(320, 450),
                Size = new Size(200, 30)
            };
            btnDiscrepanciasFac.Click += BtnDiscrepanciasFac_Click;
            mainPanel.Controls.Add(btnDiscrepanciasFac);

            // ─────────────────────────────────────────────────────────────────
            // Panel de resultados (Proyectos que faltan) al final del todo
            var lblTituloResultado = new Label
            {
                Text = "🔍 Proyectos que faltan:",
                Location = new Point(100, 500),
                ForeColor = Color.Yellow,
                AutoSize = true
            };
            mainPanel.Controls.Add(lblTituloResultado);

            var panelResultado = new Panel
            {
                Location = new Point(100, 515), // Ajusta según tu contenido real
                Size = new Size(500, 200),
                BorderStyle = BorderStyle.FixedSingle,
                AutoScroll = true,
                BackColor = Color.Black
            };
            mainPanel.Controls.Add(panelResultado);

            lblResultado = new Label
            {
                Text = "",
                AutoSize = true,
                ForeColor = Color.White,
                BackColor = Color.Black,
                Location = new Point(5, 5)
            };
            panelResultado.Controls.Add(lblResultado);

        }

        private void BtnCargarIngresoFacMovil_Click(object sender, EventArgs e)
        {
            using (var dlg = new OpenFileDialog { Filter = "Excel Files|*.xls;*.xlsx" })
            {
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    pathIngresosFacMovil = dlg.FileName;
                    txtIngresoFacMovil.Text = pathIngresosFacMovil;
                    txtIngresoFacMovil.ForeColor = Color.White;
                }
            }
        }

        private void BtnCargarIngresoFacRedFija_Click(object sender, EventArgs e)
        {
            using (var dlg = new OpenFileDialog { Filter = "Excel Files|*.xls;*.xlsx" })
            {
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    pathIngresosFacRedFija = dlg.FileName;
                    txtIngresoFacRedFija.Text = pathIngresosFacRedFija;
                    txtIngresoFacRedFija.ForeColor = Color.White;
                }
            }
        }

        private void BtnCargarIngresoIngMovil_Click(object sender, EventArgs e)
        {
            using (var dlg = new OpenFileDialog { Filter = "Excel Files|*.xls;*.xlsx" })
            {
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    pathIngresosIngMovil = dlg.FileName;
                    txtIngresoIngMovil.Text = pathIngresosIngMovil;
                    txtIngresoIngMovil.ForeColor = Color.White;
                }
            }
        }

        private void BtnCargarIngresoIngRedFija_Click(object sender, EventArgs e)
        {
            using (var dlg = new OpenFileDialog { Filter = "Excel Files|*.xls;*.xlsx" })
            {
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    pathIngresosIngRedFija = dlg.FileName;
                    txtIngresoIngRedFija.Text = pathIngresosIngRedFija;
                    txtIngresoIngRedFija.ForeColor = Color.White;
                }
            }
        }
        private void BtnRestablecer_Click(object sender, EventArgs e)
        {
            // Limpiar rutas internas
            pathModificar = null;
            pathGastosIngenieria = null;
            pathGastosFacilities = null;

            // Restaurar textos y colores de los TextBox
            txtModificar.Text = "Cargar fichero a modificar";
            txtModificar.ForeColor = Color.Gray;

            txtGastosIngenieria.Text = "Cargar fichero gastos Ingeniería";
            txtGastosIngenieria.ForeColor = Color.Gray;

            txtGastosFacilities.Text = "Cargar fichero gastos Facilities";
            txtGastosFacilities.ForeColor = Color.Gray;

            // Limpiar resultados y estado
            lblResultado.Text = "";
            lblResultadoGastos.Text = "";
            lblEstado.Text = "";

            // Rehabilitar botón de ejecutar en caso de que estuviera deshabilitado
            btnComparar.Enabled = true;

            // (Opcional) Restaurar selector de mes/año a hoy
            pickerAnio.Value = DateTime.Now;
            comboMes.SelectedIndex = DateTime.Now.Month - 1;
        }



        // ─────────────────────────────────────────────────────────────────
        // Carga fichero a modificar
        private void BtnCargarModificar_Click(object sender, EventArgs e)
        {
            using (var dlg = new OpenFileDialog { Filter = "Excel Files|*.xls;*.xlsx" })
            {
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    pathModificar = dlg.FileName;
                    txtModificar.Text = pathModificar;
                    txtModificar.ForeColor = Color.White;
                }
            }
        }

        // Carga fichero gastos Ingeniería
        private void BtnCargarGastosIngenieria_Click(object sender, EventArgs e)
        {
            using (var dlg = new OpenFileDialog { Filter = "Excel Files|*.xls;*.xlsx" })
            {
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    pathGastosIngenieria = dlg.FileName;
                    txtGastosIngenieria.Text = pathGastosIngenieria;
                    txtGastosIngenieria.ForeColor = Color.White;
                }
            }
        }

        // Carga fichero gastos Facilities
        private void BtnCargarGastosFacilities_Click(object sender, EventArgs e)
        {
            using (var dlg = new OpenFileDialog { Filter = "Excel Files|*.xls;*.xlsx" })
            {
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    pathGastosFacilities = dlg.FileName;
                    txtGastosFacilities.Text = pathGastosFacilities;
                    txtGastosFacilities.ForeColor = Color.White;
                }
            }
        }

        // ─────────────────────────────────────────────────────────────────
        // Click en "Ejecutar"
        private async void BtnComparar_Click(object sender, EventArgs e)
        {
            // Creamos una copia temporal del fichero original a modificar
            string rutaTemporal = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString() + ".xlsx");
            File.Copy(pathModificar, rutaTemporal, true); // Sobrescribimos si ya existiera


            if (string.IsNullOrEmpty(pathModificar)
                || string.IsNullOrEmpty(pathGastosIngenieria)
                || string.IsNullOrEmpty(pathGastosFacilities))
            {
                MessageBox.Show("Por favor selecciona el fichero a modificar y ambos ficheros de gastos antes de ejecutar.");
                return;
            }

          
            btnComparar.Enabled = false;

            try
            {
                // 1) Comparar proyectos (Ingeniería)
                var resultadoIng = await Task.Run(() =>
                    CompararProyectos(pathGastosIngenieria, pathModificar, "DATOS", "Prod Sociedad 1", "Ingeniería")
                );

                // 2) Comparar proyectos (Facilities)
                var resultadoFac = await Task.Run(() =>
                    CompararProyectos(pathGastosFacilities, pathModificar, "DATOS", "Prod Sociedad 2", "Facilities")
                );

                lblResultado.Text = resultadoIng + Environment.NewLine + resultadoFac;

                // 3) Procesar sumas y actualizar costes/ingresos por mes
              
                int anioSel = pickerAnio.Value.Year;
                var mesesSeleccionados = comboMes.SelectedIndices.Cast<int>().Select(i => i + 1).ToList();

                if (mesesSeleccionados.Count == 0)
                {
                    MessageBox.Show("Debes seleccionar al menos un mes.");
                    return;
                }

                var saveDlg = new SaveFileDialog
                {
                    Filter = "Excel Files|*.xlsx",
                    FileName = "Salida_Costes_Ingresos.xlsx"
                };

                if (saveDlg.ShowDialog() != DialogResult.OK)
                    return;

                string rutaSalida = saveDlg.FileName;
                int nCambios = 0;

                foreach (var mesSel in mesesSeleccionados)
                {
                    // COSTES Ingeniería
                    var sumasIng = await Task.Run(() =>
                        LeerGastosAgrupados(pathGastosIngenieria, anioSel, mesSel, hoja: "DATOS")
                    );
                    var posIng = await Task.Run(() =>
                        LeerProyectosModificar(pathModificar, "Prod Sociedad 1")
                    );
                    nCambios += await Task.Run(() =>
                        ActualizarCostes(rutaTemporal, rutaTemporal, posIng, sumasIng, mesSel, anioSel, "Prod Sociedad 1")
                    );

                    // COSTES Facilities
                    var sumasFac = await Task.Run(() =>
                        LeerGastosAgrupados(pathGastosFacilities, anioSel, mesSel, hoja: "DATOS")
                    );
                    var posFac = await Task.Run(() =>
                        LeerProyectosModificar(pathModificar, "Prod Sociedad 2")
                    );
                    nCambios += await Task.Run(() =>
                        ActualizarCostes(rutaTemporal, rutaTemporal, posFac, sumasFac, mesSel, anioSel, "Prod Sociedad 2")
                    );

                    // INGRESOS
                    var ingresosAProcesar = new List<(string path, string hoja, string descripcion)>
            {
                (pathIngresosFacMovil,   "Prod Sociedad 2", "Ingresos Facilities Móvil"),
                (pathIngresosFacRedFija, "Prod Sociedad 2", "Ingresos Facilities Red Fija"),
                (pathIngresosIngMovil,   "Prod Sociedad 1", "Ingresos Ingeniería Móvil"),
                (pathIngresosIngRedFija, "Prod Sociedad 1", "Ingresos Ingeniería Red Fija")
            };

                    foreach (var (pathIngreso, hojaDestino, descripcion) in ingresosAProcesar)
                    {
                        if (string.IsNullOrEmpty(pathIngreso)) continue;

                        try
                        {
                            var datosIngreso = await Task.Run(() =>
                                LeerIngresosPorProyectoYMes(pathIngreso, anioSel, mesSel)
                            );

                            var posiciones = await Task.Run(() =>
                                LeerProyectosModificar(pathModificar, hojaDestino)
                            );

                            nCambios += await Task.Run(() =>
                                ActualizarIngresos(
                                    inputRuta: rutaTemporal,
                                    outputRuta: rutaTemporal,
                                    posiciones: posiciones,
                                    ingresos: datosIngreso,
                                    mes: mesSel,
                                    anio: anioSel,
                                    hoja: hojaDestino
                                )
                            );
                        }
                        catch (Exception ex)
                        {
                            MessageBox.Show(
                                $"Error al procesar {descripcion} (mes {mesSel}):\n{ex.Message}",
                                "Error de ingreso",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Warning
                            );
                        }
                    }
                }
                // Al finalizar, guardamos la versión final en la ruta elegida por el usuario
                File.Copy(rutaTemporal, rutaSalida, true); // Sobrescribe si ya existía
                File.Delete(rutaTemporal); // Limpiamos el fichero temporal

                // Mensaje final
                MessageBox.Show(
                    this,
                    $"✅ Fichero guardado correctamente en:\n{rutaSalida}\n\n" +
                    $"🔢 Se han actualizado {nCambios} celdas con valores de costes e ingresos.\n" +
                    "✔️ Ingresos aplicados según tipo (Ingeniería → Prod Sociedad 1, Facilities → Prod Sociedad 2).",
                    "Proceso completado",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                );

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error en el proceso: " + ex.Message);
            }
            finally
            {
                lblEstado.Text = "";
                btnComparar.Enabled = true;
            }
        }


        // ─────────────────────────────────────────────────────────────────
        // Método general para comparar proyectos de dos hojas
        private string CompararProyectos(
     string rutaBusqueda,
     string rutaModificar,
     string hojaBusqueda,
     string hojaModificar,
     string titulo)
        {
            // 1) Leemos los proyectos de búsqueda y de modificar
            var busqueda = LeerProyectosBusqueda(rutaBusqueda, hojaBusqueda);
            var modificar = LeerProyectosModificar(rutaModificar, hojaModificar);

            // 2) Calculamos los que faltan
            var faltan = busqueda
                .Where(p => !modificar.ContainsKey(p))
                .OrderBy(p => p)
                .ToList();

            var sb = new StringBuilder();

            if (faltan.Count == 0)
            {
                sb.AppendLine($"✅ Todos los proyectos de {titulo} están presentes.");
            }
            else
            {
                sb.AppendLine($"🔍 Proyectos que faltan en {titulo}:");
                faltan.ForEach(p => sb.AppendLine($"- {p}"));
            }

            return sb.ToString();
        }


        // ─────────────────────────────────────────────────────────────────
        // Lee proyectos de la hoja especificada y devuelve sus códigos
        private HashSet<string> LeerProyectosBusqueda(string ruta, string hoja)
        {
            var resultado = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            using (var wb = new XLWorkbook(ruta))
            {
                var ws = wb.Worksheet(hoja);
                int col = ws.Row(1).Cells()
                             .First(c => c.GetString().Trim() == "Cuenta Analítica")
                             .Address.ColumnNumber;
                int last = ws.LastRowUsed().RowNumber();
                for (int r = 2; r <= last; r++)
                {
                    var v = ws.Cell(r, col).GetString().Trim();
                    if (!string.IsNullOrEmpty(v))
                        resultado.Add(v);
                }
            }
            return resultado;
        }

        // ─────────────────────────────────────────────────────────────────
        // Lee posiciones de CECO+2 lógicas en la hoja especificada
        private Dictionary<string, List<ProjectPosition>> LeerProyectosModificar(string ruta, string hoja)
        {
            var dict = new Dictionary<string, List<ProjectPosition>>(StringComparer.OrdinalIgnoreCase);
            using (var wb = new XLWorkbook(ruta))
            {
                var ws = wb.Worksheet(hoja);
                int lastRow = ws.LastRowUsed().RowNumber();
                int lastCol = ws.LastColumnUsed().ColumnNumber();

                for (int r = 1; r <= lastRow; r++)
                {
                    for (int c = 1; c <= lastCol; c++)
                    {
                        if (ws.Cell(r, c).GetString().Trim().Equals("CECO", StringComparison.OrdinalIgnoreCase))
                        {
                            int proyectoCol = c + 3;
                            if (proyectoCol <= lastCol)
                            {
                                var valor = ws.Cell(r, proyectoCol).GetString().Trim();
                                if (!string.IsNullOrEmpty(valor))
                                {
                                    var proyectos = valor
                                        .Split(new[] { '+' }, StringSplitOptions.RemoveEmptyEntries)
                                        .Select(x => x.Trim());
                                    foreach (var nombre in proyectos)
                                    {
                                        if (!dict.TryGetValue(nombre, out var lista))
                                        {
                                            lista = new List<ProjectPosition>();
                                            dict[nombre] = lista;
                                        }
                                        lista.Add(new ProjectPosition(r, proyectoCol));
                                    }
                                }
                            }
                        }
                    }
                }
            }
            return dict;
        }
        // Mapea los tipos de REPORTE del fichero de gastos
        // a las categorías usadas en el Excel de costes (destino).
        private static readonly Dictionary<string, string> _mapReporteToCategoria =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
    { "PERSONAL",         "Salario Empresa"   },
    { "COSTE 3 COCHES",   "Coches"            },
    { "COSTE 4 VIAJES",   "Hoteles+Billetes"  },
    { "COSTE 5 TROES",    "TROE"              },
    { "COSTE 6 OTROS",    "Otros"             }
                // Dietas e Intercompany no vienen del fichero de gastos → siempre 0.
        };


        // ─────────────────────────────────────────────────────────────────
        // Lee, filtra por mes/año, agrupa y suma importes de la hoja indicada
        private Dictionary<string, Dictionary<string, decimal>> LeerGastosAgrupados(
      string ruta, int year, int month, string hoja)
        {
            var resultado = new Dictionary<string, Dictionary<string, decimal>>(StringComparer.OrdinalIgnoreCase);

            using (var wb = new XLWorkbook(ruta))
            {
                var ws = wb.Worksheet(hoja);
                var header = ws.Row(1);

                int colFecha = header.Cells().First(c => c.GetString().Trim() == "Fecha").Address.ColumnNumber;
                int colReporte = header.Cells().First(c => c.GetString().Trim() == "REPORTE").Address.ColumnNumber;
                int colCuenta = header.Cells().First(c => c.GetString().Trim() == "Cuenta Analítica").Address.ColumnNumber;
                int colImporte = header.Cells().First(c => c.GetString().Trim() == "Importe moneda").Address.ColumnNumber;

                int lastRow = ws.LastRowUsed().RowNumber();

                for (int r = 2; r <= lastRow; r++)
                {
                    // Fecha
                    DateTime fecha;
                    var cellF = ws.Cell(r, colFecha);
                    if (cellF.DataType == XLDataType.DateTime)
                    {
                        fecha = cellF.GetDateTime();
                    }
                    else if (cellF.DataType == XLDataType.Number)
                    {
                        fecha = DateTime.FromOADate(cellF.GetDouble());
                    }
                    else if (!DateTime.TryParse(cellF.GetString().Trim(), out fecha))
                    {
                        continue;
                    }

                    if (fecha.Year != year || fecha.Month != month)
                        continue;

                    // Tipo de gasto (REPORTE)
                    var reporte = ws.Cell(r, colReporte).GetString().Trim();
                    if (!_mapReporteToCategoria.TryGetValue(reporte, out var categoriaDestino))
                    {
                        // No es uno de los tipos que nos interesan
                        continue;
                    }

                    // Proyecto
                    var proyecto = ws.Cell(r, colCuenta).GetString().Trim();
                    if (string.IsNullOrEmpty(proyecto))
                        continue;

                    // Importe
                    decimal importe;
                    try
                    {
                        importe = Convert.ToDecimal(ws.Cell(r, colImporte).GetDouble());
                    }
                    catch
                    {
                        continue;
                    }

                    if (!resultado.TryGetValue(proyecto, out var dictCostes))
                    {
                        dictCostes = new Dictionary<string, decimal>(StringComparer.OrdinalIgnoreCase);
                        resultado[proyecto] = dictCostes;
                    }

                    if (!dictCostes.ContainsKey(categoriaDestino))
                    {
                        dictCostes[categoriaDestino] = 0m;
                    }

                    dictCostes[categoriaDestino] += importe;
                }
            }

            return resultado;
        }

        /// <summary>
        /// Lee un Excel de ingresos (hoja "Ingresos") y devuelve un diccionario con:
        /// nombre del proyecto → importe de PRODUCCIÓN del mes indicado.
        /// </summary>
        private Dictionary<string, decimal> LeerIngresosPorProyectoYMes(
            string ruta,
            int year,
            int month)
        {
            var resultado = new Dictionary<string, decimal>(StringComparer.OrdinalIgnoreCase);

            using (var wb = new XLWorkbook(ruta))
            {
                var nombreHoja = year.ToString(); // por ejemplo: "2025"
                var ws = wb.Worksheets.FirstOrDefault(w => w.Name.Equals(nombreHoja, StringComparison.OrdinalIgnoreCase));
                if (ws == null)
                    throw new Exception($"No se encontró la hoja '{nombreHoja}' en el archivo de ingresos.");


                // Buscar columna "NOMBRE" en fila 6
                int filaProyectos = 6;
                int colNombre = ws.Row(filaProyectos).Cells()
                    .FirstOrDefault(c => c.GetString().Trim().Equals("NOMBRE", StringComparison.OrdinalIgnoreCase))
                    ?.Address.ColumnNumber ?? -1;

                if (colNombre == -1)
                    throw new Exception("No se encontró la columna 'NOMBRE' en la fila 6.");

                // Leer nombres de proyectos (a partir de fila 7)
                var filaInicio = filaProyectos + 1;
                int lastRow = ws.LastRowUsed().RowNumber();

                var proyectos = new Dictionary<int, string>(); // fila → nombre
                for (int r = filaInicio; r <= lastRow; r++)
                {
                    var nombre = ws.Cell(r, colNombre).GetString().Trim();
                    if (!string.IsNullOrEmpty(nombre))
                        proyectos[r] = nombre;
                }

                // Buscar columna del mes en fila 5
                int filaMes = 5;
                int lastCol = ws.LastColumnUsed().ColumnNumber();
                int colMes = -1;

                for (int c = 1; c <= lastCol; c++)
                {
                    var cell = ws.Cell(filaMes, c);
                    DateTime fecha;
                    if (cell.DataType == XLDataType.DateTime)
                        fecha = cell.GetDateTime();
                    else if (cell.DataType == XLDataType.Number)
                        fecha = DateTime.FromOADate(cell.GetDouble());
                    else if (!DateTime.TryParse(cell.GetString().Trim(), out fecha))
                        continue;

                    if (fecha.Month == month && fecha.Year == year)
                    {
                        colMes = c;
                        break;
                    }
                }

                if (colMes == -1)
                    throw new Exception($"No se encontró una columna con el mes {month}/{year} en la fila 5.");

                // Desde colMes, buscar "PRODUCCIÓN" en fila 6 o más a la derecha
                int colProduccion = -1;
                for (int c = colMes; c <= lastCol; c++)
                {
                    var valor = ws.Cell(filaProyectos, c).GetString().Trim();
                    if (valor.Equals("PRODUCCION", StringComparison.OrdinalIgnoreCase))
                    {
                        colProduccion = c;
                        break;
                    }
                }

                if (colProduccion == -1)
                    throw new Exception($"No se encontró la cabecera 'PRODUCCIÓN' a partir de la columna del mes.");

                // Extraer datos cruzando proyectos y columna de PRODUCCIÓN
                foreach (var kvp in proyectos)
                {
                    int fila = kvp.Key;
                    string nombre = kvp.Value;

                    var celda = ws.Cell(fila, colProduccion);
                    decimal valor;
                    try { valor = Convert.ToDecimal(celda.GetDouble()); }
                    catch { continue; }

                    if (!resultado.ContainsKey(nombre))
                        resultado[nombre] = 0m;

                    resultado[nombre] += valor;
                }
            }

            return resultado;
        }

        /// <summary>
        /// Inserta los importes de ingresos en el Excel de modificación
        /// usando las posiciones de proyecto y la columna del mes/año seleccionado.
        /// Baja 2 filas desde la cabecera de fecha y escribe el valor.
        /// </summary>
        private int ActualizarIngresos(
            string inputRuta,
            string outputRuta,
            Dictionary<string, List<ProjectPosition>> posiciones,
            Dictionary<string, decimal> ingresos,
            int mes,
            int anio,
            string hoja)
        {
            int cambios = 0;

            using (var wb = new XLWorkbook(inputRuta))
            {
                var ws = wb.Worksheet(hoja);
                int lastRow = ws.LastRowUsed().RowNumber();
                int lastCol = ws.LastColumnUsed().ColumnNumber();

                foreach (var kv in ingresos)
                {
                    string proyecto = kv.Key;
                    decimal valor = kv.Value;

                    if (!posiciones.TryGetValue(proyecto, out var listaPos)) continue;

                    foreach (var pos in listaPos)
                    {
                        // Buscar cabecera de fecha (celda que contenga un DateTime coincidente)
                        int headerRow = 0, headerCol = 0;

                        for (int r = pos.Row + 1; r <= lastRow; r++)
                        {
                            bool found = false;
                            for (int c = pos.Column; c <= lastCol; c++)
                            {
                                DateTime? dt = null;
                                var cell = ws.Cell(r, c);
                                if (cell.DataType == XLDataType.DateTime)
                                    dt = cell.GetDateTime();
                                else if (cell.DataType == XLDataType.Number)
                                    dt = DateTime.FromOADate(cell.GetDouble());
                                else if (DateTime.TryParse(cell.GetString().Trim(), out var tmp))
                                    dt = tmp;

                                if (dt.HasValue && dt.Value.Month == mes && dt.Value.Year == anio)
                                {
                                    headerRow = r;
                                    headerCol = c;
                                    found = true;
                                    break;
                                }
                            }
                            if (found) break;
                        }

                        if (headerRow == 0) continue; // no se encontró columna con fecha válida

                        // Bajamos 2 filas desde la cabecera y escribimos el valor
                        int filaDestino = headerRow + 1;
                        var celdaDestino = ws.Cell(filaDestino, headerCol);

                        celdaDestino.Value = Math.Ceiling(valor);
                        celdaDestino.Style.NumberFormat.Format = "#,##0";

                        // Color verde claro para marcar cambios
                        celdaDestino.Style.Fill.SetBackgroundColor(XLColor.LightSkyBlue);

                        cambios++;
                    }
                }

                wb.SaveAs(outputRuta);
            }

            return cambios;
        }


        // ─────────────────────────────────────────────────────────────────
        // Formatea el diccionario de sumas en un texto legible
        private string FormatSumas(
            Dictionary<string, Dictionary<string, decimal>> sumas,
            string titulo, string mes, int anio)
        {
            var sb = new StringBuilder();
            sb.AppendLine($"📊 Gastos {titulo} de {mes} {anio}:");
            if (sumas.Count == 0)
                sb.AppendLine("No hay datos para ese mes/año.");
            else
            {
                foreach (var kvp in sumas.OrderBy(k => k.Key))
                {
                    sb.AppendLine($"➡️ {kvp.Key}:");
                    foreach (var tipo in kvp.Value)
                        sb.AppendLine($"   • {tipo.Key}: {tipo.Value:C}");
                }
            }
            return sb.ToString();
        }

        // ─────────────────────────────────────────────────────────────────
        // Actualiza los costes en la hoja indicada, devolviendo el nº de celdas modificadas
        private int ActualizarCostes(
      string inputRuta,
      string outputRuta,
      Dictionary<string, List<ProjectPosition>> posiciones,
      Dictionary<string, Dictionary<string, decimal>> sumas,
      int mes, int anio,
      string hoja)
        {
            int cambios = 0;

            using (var wb = new XLWorkbook(inputRuta))
            {
                var ws = wb.Worksheet(hoja);
                int lastRow = ws.LastRowUsed().RowNumber();
                int lastCol = ws.LastColumnUsed().ColumnNumber();

                // Offsets respecto a la fila donde está la fecha
                // (ajusta si en tu Excel real empiezan en otra fila)
                var costOffsets = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase)
        {
            { "Salario Empresa",   2 }, // viene de PERSONAL
            { "Dietas",            3 }, // siempre 0
            { "Coches",            4 }, // viene de COSTE 3 COCHES
            { "Hoteles+Billetes",  5 }, // viene de COSTE 4 VIAJES
            { "TROE",              6 }, // viene de COSTE 5 TROES
            { "Otros",             7 }, // viene de COSTE 6 OTROS
            { "Intercompany",      8 }  // siempre 0
        };

                // Recorremos TODOS los proyectos del Excel a modificar
                foreach (var kvPos in posiciones)
                {
                    string proyecto = kvPos.Key;
                    List<ProjectPosition> listaPos = kvPos.Value;

                    // Sumas de ese proyecto (puede ser null o no existir)
                    Dictionary<string, decimal> dictCostes;
                    if (!sumas.TryGetValue(proyecto, out dictCostes) || dictCostes == null)
                    {
                        dictCostes = new Dictionary<string, decimal>(StringComparer.OrdinalIgnoreCase);
                    }

                    foreach (var pos in listaPos)
                    {
                        int headerRow = 0;
                        int headerCol = 0;

                        // Buscar la celda de fecha del mes/año seleccionado
                        for (int r = pos.Row + 1; r <= lastRow && headerRow == 0; r++)
                        {
                            for (int c = pos.Column; c <= lastCol && headerCol == 0; c++)
                            {
                                DateTime? dt = null;
                                var cell = ws.Cell(r, c);

                                if (cell.DataType == XLDataType.DateTime)
                                {
                                    dt = cell.GetDateTime();
                                }
                                else if (cell.DataType == XLDataType.Number)
                                {
                                    dt = DateTime.FromOADate(cell.GetDouble());
                                }
                                else
                                {
                                    DateTime tmp;
                                    if (DateTime.TryParse(cell.GetString().Trim(), out tmp))
                                    {
                                        dt = tmp;
                                    }
                                }

                                if (dt.HasValue && dt.Value.Month == mes && dt.Value.Year == anio)
                                {
                                    headerRow = r;
                                    headerCol = c;
                                }
                            }
                        }

                        // Si no se encontró fecha, no escribimos nada para esta posición
                        if (headerRow == 0 || headerCol == 0)
                        {
                            // No usamos 'continue', simplemente pasamos a la siguiente iteración
                        }
                        else
                        {
                            // Para cada categoría de costes del Excel destino
                            foreach (var kvOffset in costOffsets)
                            {
                                string categoria = kvOffset.Key;
                                int offset = kvOffset.Value;

                                // Si no hay suma → 0 (esto cubre Dietas e Intercompany)
                                decimal total = 0m;
                                decimal calculado;
                                if (dictCostes.TryGetValue(categoria, out calculado))
                                {
                                    total = calculado;
                                }

                                int filaDest = headerRow + offset;
                                var destCell = ws.Cell(filaDest, headerCol);

                                destCell.Value = Math.Ceiling(total);
                                destCell.Style.NumberFormat.Format = "#,##0";

                                if (total > 0)
                                {
                                    // Solo marcar en verde cuando realmente se están editando gastos reales
                                    destCell.Style.Fill.SetBackgroundColor(XLColor.LightGreen);
                                }

                                cambios++;

                            }
                        }
                    }
                }

                wb.SaveAs(outputRuta);
            }

            return cambios;
        }



        // Estructura para las posiciones
        public struct ProjectPosition
        {
            public int Row { get; }
            public int Column { get; }
            public ProjectPosition(int row, int col)
            {
                Row = row;
                Column = col;
            }
        }
        /// <summary>
        /// Crea un Excel con las discrepancias: columnas
        /// Cuenta Analítica, Etiquetas, REPORTE, Fecha, Importe Moneda.
        /// </summary>
        private void ExportarDiscrepanciasAExcel(
            string outputPath,
            List<DiscrepanciaRecord> lista)
        {
            // Creamos un libro nuevo
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet("Discrepancias");

                // Escribimos encabezados
                ws.Cell(1, 1).Value = "Cuenta Analítica";
                ws.Cell(1, 2).Value = "Etiquetas";
                ws.Cell(1, 3).Value = "REPORTE";
                ws.Cell(1, 4).Value = "Fecha";
                ws.Cell(1, 5).Value = "Importe Moneda";

                // Volcamos fila a fila
                for (int i = 0; i < lista.Count; i++)
                {
                    var d = lista[i];
                    int row = i + 2;
                    ws.Cell(row, 1).Value = d.Proyecto;
                    ws.Cell(row, 2).Value = d.Etiquetas;
                    ws.Cell(row, 3).Value = d.Reporte;
                    ws.Cell(row, 4).Value = d.Fecha;
                    ws.Cell(row, 4).Style.DateFormat.Format = "yyyy-mm-dd";
                    ws.Cell(row, 5).Value = d.Importe;
                    ws.Cell(row, 5).Style.NumberFormat.Format = "#,##0";
                }

                // Ajustamos ancho de columnas
                ws.Columns().AdjustToContents();

                // Guardamos en la ruta indicada
                wb.SaveAs(outputPath);
            }
        }



        // Event handler Ingeniería
        private async void BtnDiscrepanciasIng_Click(object sender, EventArgs e)
        {
            await GenerarDiscrepancias(
                rutaGastos: pathGastosIngenieria,
                rutaModificar: pathModificar,
                DATOS: "DATOS",
                hojaModificar: "Prod Sociedad 1",
                defaultFileName: "Discrepancias_Ingenieria.xlsx"
            );
        }

        // Event handler Facilities
        private async void BtnDiscrepanciasFac_Click(object sender, EventArgs e)
        {
            await GenerarDiscrepancias(
                rutaGastos: pathGastosFacilities,
                rutaModificar: pathModificar,
                DATOS: "DATOS",
                hojaModificar: "Prod Sociedad 2",
                defaultFileName: "Discrepancias_Facilities.xlsx"
            );
        }

        /// <summary>
        /// Lee los proyectos del fichero a modificar, compara con los gastos
        /// y exporta un Excel con las filas discrepantes.
        /// </summary>
        private async Task GenerarDiscrepancias(
            string rutaGastos,
            string rutaModificar,
            string DATOS,
            string hojaModificar,
            string defaultFileName)
        {
            if (string.IsNullOrEmpty(rutaGastos) || string.IsNullOrEmpty(rutaModificar))
            {
                MessageBox.Show("Selecciona ambos ficheros primero.");
                return;
            }

            // 1) Sacamos la lista de proyectos válidos del fichero a modificar
            var proyectosModificar = (await Task.Run(() =>
                LeerProyectosModificar(rutaModificar, hojaModificar)
            )).Keys.ToHashSet(StringComparer.OrdinalIgnoreCase);

            // 2) Leemos discrepancias del Excel de gastos
            var discrepancias = await Task.Run(() =>
            {
                var list = new List<DiscrepanciaRecord>();
                using (var wb = new XLWorkbook(rutaGastos))
                {
                    var ws = wb.Worksheet(DATOS);
                    var header = ws.Row(1);

                    int colCuenta = header.Cells().First(c => c.GetString().Trim() == "Cuenta Analítica").Address.ColumnNumber;
                    int colEtiquetas = header.Cells().First(c => c.GetString().Trim() == "Etiquetas").Address.ColumnNumber;
                    int colReporte = header.Cells().First(c => c.GetString().Trim() == "REPORTE").Address.ColumnNumber;
                    int colFecha = header.Cells().First(c => c.GetString().Trim() == "Fecha").Address.ColumnNumber;
                    int colImporte = header.Cells().First(c => c.GetString().Trim() == "Importe moneda").Address.ColumnNumber;

                    int lastRow = ws.LastRowUsed().RowNumber();
                    for (int r = 2; r <= lastRow; r++)
                    {
                        var proyecto = ws.Cell(r, colCuenta).GetString().Trim();
                        if (string.IsNullOrEmpty(proyecto) || proyectosModificar.Contains(proyecto))
                            continue;

                        var etiquetas = ws.Cell(r, colEtiquetas).GetString().Trim();
                        var reporte = ws.Cell(r, colReporte).GetString().Trim();

                        // Parseamos fecha
                        DateTime fecha;
                        var cellF = ws.Cell(r, colFecha);
                        if (cellF.DataType == XLDataType.DateTime) fecha = cellF.GetDateTime();
                        else if (cellF.DataType == XLDataType.Number) fecha = DateTime.FromOADate(cellF.GetDouble());
                        else if (!DateTime.TryParse(cellF.GetString().Trim(), out fecha)) continue;

                        // Parseamos importe
                        decimal importe;
                        try { importe = Convert.ToDecimal(ws.Cell(r, colImporte).GetDouble()); }
                        catch { continue; }

                        list.Add(new DiscrepanciaRecord
                        {
                            Proyecto = proyecto,
                            Etiquetas = etiquetas,
                            Reporte = reporte,
                            Fecha = fecha,
                            Importe = importe
                        });
                    }
                }
                return list;
            });

            // 3) Si no hay discrepancias, aviso
            if (discrepancias.Count == 0)
            {
                MessageBox.Show("No hay discrepancias.", "Discrepancias",
                                MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            // 4) Guardar Excel de discrepancias
            using (var saveDlg = new SaveFileDialog
            {
                Filter = "Excel Files|*.xlsx",
                FileName = defaultFileName
            })
            {
                if (saveDlg.ShowDialog() == DialogResult.OK)
                {
                    ExportarDiscrepanciasAExcel(saveDlg.FileName, discrepancias);
                    MessageBox.Show(
                        $"Excel de discrepancias guardado en:\n{saveDlg.FileName}",
                        "Exportación completada",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information
                    );
                }
            }
        }

    }
}


