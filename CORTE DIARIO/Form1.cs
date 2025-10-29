using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.Common;
using System.Data.Odbc;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace CORTE_DIARIO
{
    public partial class Form1 : Form
    {
        DateTime fecha;
        public Form1()
        {
            InitializeComponent();
        }

        private void SELECCION(object sender, DateRangeEventArgs e)
        {
            fecha = monthCalendar1.SelectionStart;
            richTextBox1.AppendText(fecha.ToString("dd.MM.yyyy") + Environment.NewLine);
            OdbcConnection conecta = new OdbcConnection("DSN=sae8;UID=SYSDBA;PWD=masterkey;");
            OdbcDataAdapter adap1 = new OdbcDataAdapter("SELECT CVE_VEND, CVE_DOC, CAN_TOT, IMP_TOT4, IMPORTE FROM FACTR01 WHERE FECHA_DOC='" + fecha.ToString("dd.MM.yyyy") + "' AND CVE_VEND=    1", conecta);
            adap1.Fill(dataSet1, "EFECTIVO");
            richTextBox1.AppendText("Registros encontrados: " + dataSet1.Tables["EFECTIVO"].Rows.Count + Environment.NewLine);
            dataGridView1.DataSource = dataSet1.Tables["EFECTIVO"];
            OdbcDataAdapter adap2 = new OdbcDataAdapter("SELECT CVE_VEND, CVE_DOC, CAN_TOT, IMP_TOT4, IMPORTE FROM FACTR01 WHERE FECHA_DOC='" + fecha.ToString("dd.MM.yyyy") + "' AND CVE_VEND=    2 AND STATUS!='C'", conecta);
            adap2.Fill(dataSet1, "TARJETADEB");
            richTextBox1.AppendText("Registros encontrados: " + dataSet1.Tables["TARJETADEB"].Rows.Count + Environment.NewLine);
            dataGridView2.DataSource = dataSet1.Tables["TARJETADEB"];
            OdbcDataAdapter adap3 = new OdbcDataAdapter("SELECT CVE_VEND, CVE_DOC, CAN_TOT, IMP_TOT4, IMPORTE FROM FACTR01 WHERE FECHA_DOC='" + fecha.ToString("dd.MM.yyyy") + "' AND CVE_VEND=    3 AND STATUS!='C'", conecta);
            adap3.Fill(dataSet1, "TARJETACRED");
            richTextBox1.AppendText("Registros encontrados: " + dataSet1.Tables["TARJETACRED"].Rows.Count + Environment.NewLine);
            dataGridView3.DataSource = dataSet1.Tables["TARJETACRED"];
            OdbcDataAdapter adap4 = new OdbcDataAdapter("SELECT CVE_VEND, CVE_DOC, CAN_TOT, IMP_TOT4, IMPORTE FROM FACTR01 WHERE FECHA_DOC='" + fecha.ToString("dd.MM.yyyy") + "' AND CVE_VEND=    4 AND STATUS!='C'", conecta);
            adap4.Fill(dataSet1, "TRANSF");
            richTextBox1.AppendText("Registros encontrados: " + dataSet1.Tables["TRANSF"].Rows.Count + Environment.NewLine);
            dataGridView4.DataSource = dataSet1.Tables["TRANSF"];
            OdbcDataAdapter adap5 = new OdbcDataAdapter("SELECT CVE_VEND, CVE_DOC, CAN_TOT, IMP_TOT4, IMPORTE FROM FACTR01 WHERE FECHA_DOC='" + fecha.ToString("dd.MM.yyyy") + "' AND CVE_VEND=    5 AND STATUS!='C'", conecta);
            adap5.Fill(dataSet1, "COTIZA");
            richTextBox1.AppendText("Registros encontrados: " + dataSet1.Tables["COTIZA"].Rows.Count + Environment.NewLine);
            dataGridView5.DataSource = dataSet1.Tables["COTIZA"];
            OdbcDataAdapter adap6 = new OdbcDataAdapter("SELECT CVE_VEND, CVE_DOC, CAN_TOT, IMP_TOT4, IMPORTE FROM FACTR01 WHERE FECHA_DOC='" + fecha.ToString("dd.MM.yyyy") + "' AND CVE_VEND=    6 AND STATUS!='C'", conecta);
            adap6.Fill(dataSet1, "CRED");
            richTextBox1.AppendText("Registros encontrados: " + dataSet1.Tables["CRED"].Rows.Count + Environment.NewLine);
            dataGridView6.DataSource = dataSet1.Tables["CRED"];
            OdbcDataAdapter adap7 = new OdbcDataAdapter("SELECT CVE_DOC, CAN_TOT, IMP_TOT4, IMPORTE, FORMADEPAGOSAT FROM FACTF01 WHERE FECHA_DOC='" + fecha.ToString("dd.MM.yyyy") + "' AND STATUS!='C'", conecta);
            adap7.Fill(dataSet1, "FACT");
            dataGridView7.DataSource = dataSet1.Tables["FACT"];
            richTextBox1.AppendText("Registros encontrados: " + dataSet1.Tables["FACT"].Rows.Count + Environment.NewLine);
            llenardatos();
        }

        private void llenardatos()
        {
            double subtotal = 0, iva = 0, total = 0;
            for (int i = 0; i < dataSet1.Tables["EFECTIVO"].Rows.Count; i++)
            {
                richTextBox2.AppendText(dataSet1.Tables["EFECTIVO"].Rows[i]["CVE_VEND"].ToString() + "\t" +
                                        dataSet1.Tables["EFECTIVO"].Rows[i]["CVE_DOC"].ToString() + "\t" +
                                        dataSet1.Tables["EFECTIVO"].Rows[i]["CAN_TOT"].ToString() + "\t" +
                                        dataSet1.Tables["EFECTIVO"].Rows[i]["IMP_TOT4"].ToString() + "\t" +
                                        dataSet1.Tables["EFECTIVO"].Rows[i]["IMPORTE"].ToString() + Environment.NewLine);
                subtotal += Convert.ToDouble(dataSet1.Tables["EFECTIVO"].Rows[i]["CAN_TOT"]);
                iva += Convert.ToDouble(dataSet1.Tables["EFECTIVO"].Rows[i]["IMP_TOT4"]);
                total += Convert.ToDouble(dataSet1.Tables["EFECTIVO"].Rows[i]["IMPORTE"]);
            }
            richTextBox2.AppendText("Subtotal: " + subtotal.ToString("C") +"\t"+"iva: "+iva.ToString("C")+"\t"+"importe: "+total.ToString("C")+"\t" + Environment.NewLine+"\n");

            double subtotal2 = 0, iva2 = 0, total2 = 0;
            for (int i = 0; i < dataSet1.Tables["TARJETADEB"].Rows.Count; i++)
            {
                richTextBox2.AppendText(dataSet1.Tables["TARJETADEB"].Rows[i]["CVE_VEND"].ToString() + "\t" +
                                        dataSet1.Tables["TARJETADEB"].Rows[i]["CVE_DOC"].ToString() + "\t" +
                                        dataSet1.Tables["TARJETADEB"].Rows[i]["CAN_TOT"].ToString() + "\t" +
                                        dataSet1.Tables["TARJETADEB"].Rows[i]["IMP_TOT4"].ToString() + "\t" +
                                        dataSet1.Tables["TARJETADEB"].Rows[i]["IMPORTE"].ToString() + Environment.NewLine);
                subtotal2 += Convert.ToDouble(dataSet1.Tables["TARJETADEB"].Rows[i]["CAN_TOT"]);
                iva2 += Convert.ToDouble(dataSet1.Tables["TARJETADEB"].Rows[i]["IMP_TOT4"]);
                total2 += Convert.ToDouble(dataSet1.Tables["TARJETADEB"].Rows[i]["IMPORTE"]);
            }
            richTextBox2.AppendText("Subtotal: " + subtotal2.ToString("C") + "\t" + "iva: " + iva2.ToString("C") + "\t" + "importe: " + total2.ToString("C") + "\t" + Environment.NewLine+"\n");

            double subtotal3 = 0, iva3 = 0, total3 = 0;
            for (int i = 0; i < dataSet1.Tables["TARJETACRED"].Rows.Count; i++)
            {
                richTextBox2.AppendText(dataSet1.Tables["TARJETACRED"].Rows[i]["CVE_VEND"].ToString() + "\t" +
                                        dataSet1.Tables["TARJETACRED"].Rows[i]["CVE_DOC"].ToString() + "\t" +
                                        dataSet1.Tables["TARJETACRED"].Rows[i]["CAN_TOT"].ToString() + "\t" +
                                        dataSet1.Tables["TARJETACRED"].Rows[i]["IMP_TOT4"].ToString() + "\t" +
                                        dataSet1.Tables["TARJETACRED"].Rows[i]["IMPORTE"].ToString() + Environment.NewLine);
                subtotal3 += Convert.ToDouble(dataSet1.Tables["TARJETACRED"].Rows[i]["CAN_TOT"]);
                iva3 += Convert.ToDouble(dataSet1.Tables["TARJETACRED"].Rows[i]["IMP_TOT4"]);
                total3 += Convert.ToDouble(dataSet1.Tables["TARJETACRED"].Rows[i]["IMPORTE"]);
            }
            richTextBox2.AppendText("Subtotal: " + subtotal3.ToString("C") + "\t" + "iva: " + iva3.ToString("C") + "\t" + "importe: " + total3.ToString("C") + "\t" + Environment.NewLine + "\n");

            double subtotal4 = 0, iva4 = 0, total4 = 0;
            for (int i = 0; i < dataSet1.Tables["TRANSF"].Rows.Count; i++)
            {
                richTextBox2.AppendText(dataSet1.Tables["TRANSF"].Rows[i]["CVE_VEND"].ToString() + "\t" +
                                        dataSet1.Tables["TRANSF"].Rows[i]["CVE_DOC"].ToString() + "\t" +
                                        dataSet1.Tables["TRANSF"].Rows[i]["CAN_TOT"].ToString() + "\t" +
                                        dataSet1.Tables["TRANSF"].Rows[i]["IMP_TOT4"].ToString() + "\t" +
                                        dataSet1.Tables["TRANSF"].Rows[i]["IMPORTE"].ToString() + Environment.NewLine);
                subtotal4 += Convert.ToDouble(dataSet1.Tables["TRANSF"].Rows[i]["CAN_TOT"]);
                iva4 += Convert.ToDouble(dataSet1.Tables["TRANSF"].Rows[i]["IMP_TOT4"]);
                total4 += Convert.ToDouble(dataSet1.Tables["TRANSF"].Rows[i]["IMPORTE"]);
            }
            richTextBox2.AppendText("Subtotal: " + subtotal4.ToString("C") + "\t" + "iva: " + iva4.ToString("C") + "\t" + "importe: " + total4.ToString("C") + "\t" + Environment.NewLine + "\n");

            double subtotal5 = 0, iva5 = 0, total5 = 0;
            for (int i = 0; i < dataSet1.Tables["COTIZA"].Rows.Count; i++)
            {
                richTextBox2.AppendText(dataSet1.Tables["COTIZA"].Rows[i]["CVE_VEND"].ToString() + "\t" +
                                        dataSet1.Tables["COTIZA"].Rows[i]["CVE_DOC"].ToString() + "\t" +
                                        dataSet1.Tables["COTIZA"].Rows[i]["CAN_TOT"].ToString() + "\t" +
                                        dataSet1.Tables["COTIZA"].Rows[i]["IMP_TOT4"].ToString() + "\t" +
                                        dataSet1.Tables["COTIZA"].Rows[i]["IMPORTE"].ToString() + Environment.NewLine);
                subtotal5 += Convert.ToDouble(dataSet1.Tables["COTIZA"].Rows[i]["CAN_TOT"]);
                iva5 += Convert.ToDouble(dataSet1.Tables["COTIZA"].Rows[i]["IMP_TOT4"]);
                total5 += Convert.ToDouble(dataSet1.Tables["COTIZA"].Rows[i]["IMPORTE"]);
            }
            richTextBox2.AppendText("Subtotal: " + subtotal5.ToString("C") + "\t" + "iva: " + iva5.ToString("C") + "\t" + "importe: " + total5.ToString("C") + "\t" + Environment.NewLine + "\n");

            double subtotal6 = 0, iva6 = 0, total6 = 0;
            for (int i = 0; i < dataSet1.Tables["CRED"].Rows.Count; i++)
            {
                richTextBox2.AppendText(dataSet1.Tables["CRED"].Rows[i]["CVE_VEND"].ToString() + "\t" +
                                        dataSet1.Tables["CRED"].Rows[i]["CVE_DOC"].ToString() + "\t" +
                                        dataSet1.Tables["CRED"].Rows[i]["CAN_TOT"].ToString() + "\t" +
                                        dataSet1.Tables["CRED"].Rows[i]["IMP_TOT4"].ToString() + "\t" +
                                        dataSet1.Tables["CRED"].Rows[i]["IMPORTE"].ToString() + Environment.NewLine);
                subtotal6+= Convert.ToDouble(dataSet1.Tables["CRED"].Rows[i]["CAN_TOT"]);
                iva6 += Convert.ToDouble(dataSet1.Tables["CRED"].Rows[i]["IMP_TOT4"]);
                total6 += Convert.ToDouble(dataSet1.Tables["CRED"].Rows[i]["IMPORTE"]);
            }
            richTextBox2.AppendText("Subtotal: " + subtotal6.ToString("C") + "\t" + "iva: " + iva6.ToString("C") + "\t" + "importe: " + total6.ToString("C") + "\t" + Environment.NewLine + "\n");

            double subtotal7 = 0, iva7 = 0, total7 = 0;
            for (int i = 0; i < dataSet1.Tables["FACT"].Rows.Count; i++)
            {
                richTextBox2.AppendText(dataSet1.Tables["FACT"].Rows[i]["CVE_DOC"].ToString() + "\t" +
                                        dataSet1.Tables["FACT"].Rows[i]["CAN_TOT"].ToString() + "\t" +
                                        dataSet1.Tables["FACT"].Rows[i]["IMP_TOT4"].ToString() + "\t" +
                                        dataSet1.Tables["FACT"].Rows[i]["IMPORTE"].ToString() + Environment.NewLine);
                subtotal7 += Convert.ToDouble(dataSet1.Tables["FACT"].Rows[i]["CAN_TOT"]);
                iva7 += Convert.ToDouble(dataSet1.Tables["FACT"].Rows[i]["IMP_TOT4"]);
                total7 += Convert.ToDouble(dataSet1.Tables["FACT"].Rows[i]["IMPORTE"]);
            }
            richTextBox2.AppendText("Subtotal: " + subtotal7.ToString("C") + "\t" + "iva: " + iva7.ToString("C") + "\t" + "importe: " + total7.ToString("C") + "\t" + Environment.NewLine + "\n");

        }
    }
}
