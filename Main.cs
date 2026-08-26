using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Geometry;
using Autodesk.AutoCAD.Runtime;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using System.Drawing;

namespace ExtratorArmadurasCAD
{
    public class ExtratorTabela
    {
        [CommandMethod("EXTRAIR_ACO")]
        public void ExtrairAco()
        {
            Document doc = Application.DocumentManager.MdiActiveDocument;
            Database db = doc.Database;
            Editor ed = doc.Editor;

            PromptSelectionOptions pso = new PromptSelectionOptions();
            pso.MessageForAdding = "\nSelecione a tabela de armaduras (Textos): ";

            TypedValue[] tvs = new TypedValue[] {
                new TypedValue((int)DxfCode.Start, "TEXT,MTEXT")
            };
            SelectionFilter filter = new SelectionFilter(tvs);

            PromptSelectionResult psr = ed.GetSelection(pso, filter);
            if (psr.Status != PromptStatus.OK) return;

            List<TextoCapturado> textosLidos = new List<TextoCapturado>();

            using (Transaction tr = db.TransactionManager.StartTransaction())
            {
                foreach (SelectedObject so in psr.Value)
                {
                    Entity ent = (Entity)tr.GetObject(so.ObjectId, OpenMode.ForRead);
                    string conteudo = "";
                    Point3d posicao = new Point3d();
                    double altura = 1.0;

                    if (ent is DBText dbText)
                    {
                        conteudo = dbText.TextString;
                        posicao = dbText.Position;
                        altura = dbText.Height;
                    }
                    else if (ent is MText mText)
                    {
                        conteudo = mText.Text;
                        posicao = mText.Location;
                        altura = mText.TextHeight;
                    }

                    conteudo = Regex.Replace(conteudo, @"\\[A-Za-z0-9~|]+;", "");
                    conteudo = conteudo.Replace("\r", "").Replace("\n", " ").Trim();

                    if (!string.IsNullOrEmpty(conteudo))
                    {
                        textosLidos.Add(new TextoCapturado
                        {
                            Texto = conteudo,
                            X = posicao.X,
                            Y = posicao.Y,
                            Altura = altura
                        });
                    }
                }
                tr.Commit();
            }

            if (textosLidos.Count == 0) return;

            double alturaMedia = textosLidos.Average(t => t.Altura);
            double toleranciaY = alturaMedia * 0.5;

            var linhasReconstruidas = textosLidos
                .GroupBy(t => Math.Round(t.Y / toleranciaY))
                .OrderByDescending(g => g.Key)
                .Select(g => string.Join(" ", g.OrderBy(t => t.X).Select(t => t.Texto)))
                .ToList();

            Regex padraoElementoInicio = new Regex(@"^[PBVC][a-z]*\s*-?\s*\d+[a-z]*", RegexOptions.IgnoreCase);
            Regex padraoArmadura = new Regex(@"(?:^|\s)(\d+)\s+(4[,.]2|5|6[,.]3|8|10|12[,.]5|16|20|25|32|40)\s+(\d+)\s+(\S+)\s+(\S+)", RegexOptions.IgnoreCase);

            List<LinhaArmadura> dadosExtraidos = new List<LinhaArmadura>();
            string elementoAtual = "DESCONHECIDO";

            foreach (string linha in linhasReconstruidas)
            {
                if (padraoElementoInicio.IsMatch(linha))
                {
                    elementoAtual = linha.Trim();
                    continue;
                }

                Match matchArmadura = padraoArmadura.Match(linha);
                if (matchArmadura.Success)
                {
                    dadosExtraidos.Add(new LinhaArmadura
                    {
                        Elemento = elementoAtual,
                        Posicao = matchArmadura.Groups[1].Value,
                        Bitola = matchArmadura.Groups[2].Value.Replace(",", "."),
                        Quantidade = matchArmadura.Groups[3].Value,
                        Unitario = matchArmadura.Groups[4].Value,
                        Total = matchArmadura.Groups[5].Value,
                        Tipo = elementoAtual.Substring(0, 1).ToUpper()
                    });
                }
            }

            if (dadosExtraidos.Count == 0)
            {
                ed.WriteMessage("\n❌ AVISO: Nenhum dado bateu com o padrão numérico de aço.");
                return;
            }

            ExportarParaExcel(dadosExtraidos, ed, doc.Name);
        }

        private void ExportarParaExcel(List<LinhaArmadura> dados, Editor ed, string caminhoDwg)
        {
            string pasta = Path.GetDirectoryName(caminhoDwg);
            if (string.IsNullOrEmpty(pasta)) pasta = @"C:\";

            // =========================================================
            // LÓGICA DE VERIFICAÇÃO DE ARQUIVO EXISTENTE
            // =========================================================
            string nomeBase = Path.GetFileNameWithoutExtension(caminhoDwg) + "_Quantitativo_Nativo";
            string caminhoExcel = Path.Combine(pasta, nomeBase + ".xlsx");

            int contador = 1;
            while (File.Exists(caminhoExcel))
            {
                contador++;
                caminhoExcel = Path.Combine(pasta, $"{nomeBase}_{contador}.xlsx");
            }

            try
            {
                using (ExcelPackage package = new ExcelPackage())
                {
                    var grupos = dados.GroupBy(d => d.Tipo);

                    foreach (var grupo in grupos)
                    {
                        string nomeAba = ObterNomeAba(grupo.Key);
                        ExcelWorksheet ws = package.Workbook.Worksheets.Add(nomeAba);

                        var headerRange = ws.Cells[1, 1, 1, 6];
                        headerRange.Style.Font.Bold = true;
                        headerRange.Style.Font.Color.SetColor(Color.White);
                        headerRange.Style.Fill.PatternType = ExcelFillStyle.Solid;
                        headerRange.Style.Fill.BackgroundColor.SetColor(Color.FromArgb(44, 62, 80));
                        headerRange.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                        headerRange.Style.VerticalAlignment = ExcelVerticalAlignment.Center;

                        ws.Cells[1, 1].Value = "Elemento";
                        ws.Cells[1, 2].Value = "Posição";
                        ws.Cells[1, 3].Value = "Bitola (mm)";
                        ws.Cells[1, 4].Value = "Quantidade";
                        ws.Cells[1, 5].Value = "Comp. Unitário";
                        ws.Cells[1, 6].Value = "Comp. Total";

                        var itensOrdenados = grupo
                            .OrderBy(item => Regex.Match(item.Elemento, @"^[A-Z]+").Value)
                            .ThenBy(item => {
                                Match m = Regex.Match(item.Elemento, @"\d+");
                                return m.Success ? int.Parse(m.Value) : int.MaxValue;
                            })
                            .ThenBy(item => int.TryParse(item.Posicao, out int pos) ? pos : int.MaxValue)
                            .ToList();

                        int row = 2;
                        string ultimoElemento = "";

                        Color corZebra1 = Color.White;
                        Color corZebra2 = Color.FromArgb(200, 214, 229);
                        Color corAtual = corZebra1;

                        foreach (var item in itensOrdenados)
                        {
                            bool mudouElemento = false;

                            if (item.Elemento != ultimoElemento)
                            {
                                corAtual = (corAtual == corZebra1) ? corZebra2 : corZebra1;
                                ultimoElemento = item.Elemento;
                                mudouElemento = true;
                            }

                            var rowRange = ws.Cells[row, 1, row, 6];
                            rowRange.Style.Fill.PatternType = ExcelFillStyle.Solid;
                            rowRange.Style.Fill.BackgroundColor.SetColor(corAtual);
                            rowRange.Style.Border.BorderAround(ExcelBorderStyle.Thin, Color.DarkGray);

                            if (mudouElemento && row > 2)
                            {
                                rowRange.Style.Border.Top.Style = ExcelBorderStyle.Medium;
                                rowRange.Style.Border.Top.Color.SetColor(Color.Black);
                            }

                            ws.Cells[row, 1].Style.Font.Bold = true;
                            ws.Cells[row, 1].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                            ws.Cells[row, 1].Value = item.Elemento;

                            if (int.TryParse(item.Posicao, out int pos)) ws.Cells[row, 2].Value = pos;
                            else ws.Cells[row, 2].Value = item.Posicao;

                            if (double.TryParse(item.Bitola, out double bit)) ws.Cells[row, 3].Value = bit;
                            else ws.Cells[row, 3].Value = item.Bitola;

                            if (int.TryParse(item.Quantidade, out int qtd)) ws.Cells[row, 4].Value = qtd;
                            else ws.Cells[row, 4].Value = item.Quantidade;

                            if (double.TryParse(item.Unitario.Replace(".", ","), out double unitario)) ws.Cells[row, 5].Value = unitario;
                            else ws.Cells[row, 5].Value = item.Unitario;

                            if (double.TryParse(item.Total.Replace(".", ","), out double total)) ws.Cells[row, 6].Value = total;
                            else ws.Cells[row, 6].Value = item.Total;

                            row++;
                        }

                        ws.Cells.AutoFitColumns();
                    }

                    FileInfo fi = new FileInfo(caminhoExcel);
                    package.SaveAs(fi);
                    ed.WriteMessage($"\n✅ SUCESSO! {dados.Count} linhas extraídas.\nSalvo em: {caminhoExcel}\n");
                }
            }
            catch (System.Exception ex)
            {
                ed.WriteMessage($"\n❌ Erro ao salvar Excel: {ex.Message}");
            }
        }

        private string ObterNomeAba(string tipo)
        {
            switch (tipo)
            {
                case "P": return "Pilares";
                case "V": return "Vigas";
                case "B": return "Blocos";
                case "C": return "Cintas";
                default: return "Outros";
            }
        }
    }

    public class TextoCapturado
    {
        public string Texto { get; set; }
        public double X { get; set; }
        public double Y { get; set; }
        public double Altura { get; set; }
    }

    public class LinhaArmadura
    {
        public string Elemento { get; set; }
        public string Posicao { get; set; }
        public string Bitola { get; set; }
        public string Quantidade { get; set; }
        public string Unitario { get; set; }
        public string Total { get; set; }
        public string Tipo { get; set; }
    }
}