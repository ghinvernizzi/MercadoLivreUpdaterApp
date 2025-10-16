namespace MercadoLivreUpdaterApp
{
    using System;
    using System.Collections.Generic; // Necessário para Dictionary
    using System.Data;
    using System.Data.OleDb; // Para conexão com o Access
    using System.IO;
    using System.Windows.Forms; // Para OpenFileDialog e MessageBox
    using Excel = Microsoft.Office.Interop.Excel; // Alias para a biblioteca do Excel
    using System.Runtime.InteropServices; // Para liberar objetos COM do Excel

    namespace MercadoLivreUpdaterApp
    {
        public class MercadoLivreUpdater
        {
            private string _accessDbPath = string.Empty;
            private string _excelFilePath = string.Empty;

            // Colunas relevantes no Excel (baseadas em 1)
            private const int EXCEL_COLUMN_COD_ANUNCIO = 1; // Coluna A: "Código do anúncio"
            private const int EXCEL_COLUMN_TITULO = 4;       // Coluna D: "Título"
            private const int EXCEL_COLUMN_ESTOQUE = 6;      // Coluna F: "Estoque no depósito"
            private const int EXCEL_COLUMN_PRECO = 7;        // Coluna G: "Preço"
            private const int EXCEL_COLUMN_ESTADO = 13;      // Coluna M: "Estado"

            public MercadoLivreUpdater()
            {
                // O construtor pode ficar vazio ou ter outras inicializações
            }

            public void IniciarAtualizacao()
            {
                // 1. Selecionar o Banco de Dados Access
                if (!SelecionarBancoDadosAccess())
                {
                    MessageBox.Show("Nenhum banco de dados Access selecionado. Processamento cancelado.", "Alerta", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                // 2. Selecionar a Planilha Excel
                if (!SelecionarPlanilhaExcel())
                {
                    MessageBox.Show("Nenhuma planilha Excel selecionada. Processamento cancelado.", "Alerta", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                // 3. Obter dados do Access
                DataTable dadosEstoque = ObterDadosEstoqueDoAccess();
                if (dadosEstoque == null || dadosEstoque.Rows.Count == 0)
                {
                    MessageBox.Show("Não foram encontrados dados para atualização no banco de dados Access.", "Informação", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                // 4. Processar e atualizar a planilha Excel
                bool excelAtualizadoComSucesso = AtualizarPlanilhaExcel(dadosEstoque);

                if (excelAtualizadoComSucesso)
                {
                    // 5. Aguardar confirmação do operador para upload ao Mercado Livre
                    DialogResult resultadoConfirmacao = MessageBox.Show(
                        "A atualização dos anúncios na planilha foi realizada. Por favor, faça o upload da planilha atualizada para o Mercado Livre.\n\nA atualização dos anúncios foi bem-sucedida? (Sim ou Não)",
                        "Confirmação de Upload",
                        MessageBoxButtons.YesNo,
                        MessageBoxIcon.Question
                    );

                    if (resultadoConfirmacao == DialogResult.Yes)
                    {
                        // 6. Executar queries de reset no Access se a atualização for bem-sucedida
                        ExecutarQueriesPosAtualizacao();
                        MessageBox.Show("Processo de atualização concluído e flags resetadas no Access com registro da data/hora de atualização.", "Sucesso", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        MessageBox.Show("Processamento deverá ser reiniciado posteriormente.", "Informação", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                else
                {
                    MessageBox.Show("Falha ao atualizar a planilha Excel. Verifique o arquivo e tente novamente.", "Erro", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }

            private bool SelecionarBancoDadosAccess()
            {
                OpenFileDialog openFileDialog = new OpenFileDialog();
                openFileDialog.Filter = "Arquivos de Banco de Dados Access (*.mdb;*.accdb)|*.mdb;*.accdb|Todos os arquivos (*.*)|*.*";
                openFileDialog.Title = "Selecione o Banco de Dados Access (x86)";

                if (openFileDialog.ShowDialog() == DialogResult.OK)
                {
                    _accessDbPath = openFileDialog.FileName;
                    return true;
                }
                return false;
            }

            private bool SelecionarPlanilhaExcel()
            {
                OpenFileDialog openFileDialog = new OpenFileDialog();
                string downloadsPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Downloads");
                if (Directory.Exists(downloadsPath))
                {
                    openFileDialog.InitialDirectory = downloadsPath;
                }
                else
                {
                    openFileDialog.InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
                }

                openFileDialog.Filter = "Arquivos Excel (*.xlsx;*.xls)|*.xlsx;*.xls|Todos os arquivos (*.*)|*.*";
                openFileDialog.Title = "Selecione a Planilha de Atualização do Mercado Livre";
                openFileDialog.FileName = "Anuncios-2025_10_09-16_49.xlsx";

                if (openFileDialog.ShowDialog() == DialogResult.OK)
                {
                    _excelFilePath = openFileDialog.FileName;
                    return true;
                }
                return false;
            }

            private DataTable ObterDadosEstoqueDoAccess()
            {
                DataTable dataTable = new DataTable();
                string connectionString = $"Provider=Microsoft.ACE.OLEDB.12.0;Data Source={_accessDbPath};Persist Security Info=False;";
                // Para versões mais antigas do Access ou se o driver ACE não estiver disponível, usar:
                // string connectionString = $"Provider=Microsoft.Jet.OLEDB.4.0;Data Source={_accessDbPath};Persist Security Info=False;";

                string query = @"
                SELECT 
                    EstoqueInput.ML_CodAnuncio, 
                    EstoqueInput.Especificacao, 
                    EstoqueInput.Qtd, 
                    EstoqueInput.Preco
                FROM 
                    EstoqueInput
                WHERE 
                    (((EstoqueInput.Flg_AtualizarML)=True) AND ((IsNull([EstoqueInput]![ML_CodAnuncio]))=False));
            ";

                try
                {
                    using (OleDbConnection connection = new OleDbConnection(connectionString))
                    {
                        connection.Open();
                        using (OleDbDataAdapter adapter = new OleDbDataAdapter(query, connection))
                        {
                            adapter.Fill(dataTable);
                        }
                    }
                    //MessageBox.Show($"Dados de estoque obtidos com sucesso do Access. {dataTable.Rows.Count} registros encontrados.", "Sucesso", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    Console.WriteLine($"Dados de estoque obtidos com sucesso do Access. {dataTable.Rows.Count} registros encontrados.");
                    return dataTable;

                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Erro ao obter dados do Access: {ex.Message}\nVerifique se o banco de dados está no formato correto (x86) e se os drivers OLEDB estão instalados.", "Erro de Banco de Dados", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return null;
                }
            }

            // INÍCIO DA ALTERAÇÃO AtualizarPlanilhaExcel
            private bool AtualizarPlanilhaExcel(DataTable dadosEstoque)
            {
                Excel.Application excelApp = null;
                Excel.Workbooks workbooks = null;
                Excel.Workbook workbook = null;
                Excel.Sheets worksheets = null;
                Excel.Worksheet worksheet = null;
                Excel.Range usedRange = null;

                // Dicionário para mapear 'Código do anúncio' para o número da linha no Excel
                Dictionary<string, int> excelCodAnuncioMap = new Dictionary<string, int>();

                try
                {
                    if (string.IsNullOrEmpty(_excelFilePath) || !File.Exists(_excelFilePath))
                    {
                        Console.WriteLine($"O arquivo Excel não foi selecionado ou não existe em '{_excelFilePath}'.");
                        return false;
                    }

                    excelApp = new Excel.Application();
                    excelApp.Visible = true; // Mantemos visível para depuração

                    workbooks = excelApp.Workbooks;
                    workbook = workbooks.Open(_excelFilePath);

                    worksheets = workbook.Sheets;
                    // CORREÇÃO 1: Acessa a planilha pelo nome "Anúncios"
                    worksheet = (Excel.Worksheet)worksheets["Anúncios"];// Obtém a planilha pelo nome

                    usedRange = worksheet.UsedRange;
                    int rowCount = usedRange.Rows.Count;

                    // --- 1. Pré-processamento: Construir o mapa de Códigos de Anúncio do Excel ---
                    // CORREÇÃO 2: Inicia a leitura a partir da linha 6, que é a primeira com dados
                    for (int i = 6; i <= rowCount; i++)
                    {
                        Excel.Range cellCodAnuncio = null;
                        try
                        {
                            cellCodAnuncio = (Excel.Range)worksheet.Cells[i, EXCEL_COLUMN_COD_ANUNCIO];
                            string excelCodAnuncio = cellCodAnuncio.Value2?.ToString();

                            if (!string.IsNullOrEmpty(excelCodAnuncio) && !excelCodAnuncioMap.ContainsKey(excelCodAnuncio))
                            {
                                excelCodAnuncioMap.Add(excelCodAnuncio, i);
                            }
                        }
                        finally
                        {
                            ReleaseComObject(cellCodAnuncio);
                        }
                    }
                    Console.WriteLine($"Pré-processamento da planilha Excel concluído. {excelCodAnuncioMap.Count} códigos de anúncio mapeados.");


                    // --- 2. Atualizar a planilha com base nos dados do Access e no mapa ---
                    int updatedRows = 0;
                    foreach (DataRow drAccess in dadosEstoque.Rows)
                    {
                        string mlCodAnuncio = drAccess["ML_CodAnuncio"]?.ToString();

                        if (!string.IsNullOrEmpty(mlCodAnuncio) && excelCodAnuncioMap.TryGetValue(mlCodAnuncio, out int excelRow))
                        {
                            Excel.Range cellTitulo = null;
                            Excel.Range cellEstoque = null;
                            Excel.Range cellPreco = null;
                            Excel.Range cellEstado = null;

                            try
                            {
                                string especificacao = drAccess["Especificacao"]?.ToString();
                                int qtd = Convert.ToInt32(drAccess["Qtd"]);
                                double preco = Convert.ToDouble(drAccess["Preco"]);

                                cellTitulo = (Excel.Range)worksheet.Cells[excelRow, EXCEL_COLUMN_TITULO];
                                cellTitulo.Value = especificacao;

                                cellEstoque = (Excel.Range)worksheet.Cells[excelRow, EXCEL_COLUMN_ESTOQUE];
                                cellEstoque.Value = qtd;

                                cellPreco = (Excel.Range)worksheet.Cells[excelRow, EXCEL_COLUMN_PRECO];
                                cellPreco.Value = preco;

                                if (qtd == 0)
                                {
                                    cellEstado = (Excel.Range)worksheet.Cells[excelRow, EXCEL_COLUMN_ESTADO];
                                    cellEstado.Value = "Inativo";
                                }
                                updatedRows++;
                            }
                            finally
                            {
                                ReleaseComObject(cellTitulo);
                                ReleaseComObject(cellEstoque);
                                ReleaseComObject(cellPreco);
                                ReleaseComObject(cellEstado);
                            }
                        }
                    }

                    workbook.Save();
                    Console.WriteLine($"{updatedRows} anúncios atualizados com sucesso na planilha Excel '{Path.GetFileName(_excelFilePath)}'.");
                    return true;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Erro ao atualizar a planilha Excel: {ex.Message}");
                    return false;
                }
                finally
                {
                    ReleaseComObject(usedRange);
                    ReleaseComObject(worksheet);
                    ReleaseComObject(worksheets);
                    ReleaseComObject(workbook);
                    ReleaseComObject(workbooks);

                    if (excelApp != null)
                    {
                        excelApp.Quit();
                        ReleaseComObject(excelApp);
                    }

                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                }
            }
            // FIM DA ALTERAÇÃO
            private void ExecutarQueriesPosAtualizacao()
            {
                string connectionString = $"Provider=Microsoft.ACE.OLEDB.12.0;Data Source={_accessDbPath};Persist Security Info=False;";
                // Ou "Provider=Microsoft.Jet.OLEDB.4.0;" se for o caso

                string queryResetarMLAtivoZerado = @"
                UPDATE 
                    EstoqueInput 
                SET 
                    EstoqueInput.ML_Ativo = False
                WHERE 
                    (((EstoqueInput.Qtd)=0) And ((EstoqueInput.Flg_AtualizarML)=True) And ((IsNull(EstoqueInput!ML_CodAnuncio))=False));
            ";

                string queryResetarFlagAtualizarML = @"
                UPDATE 
                    EstoqueInput 
                SET 
                    EstoqueInput.Flg_AtualizarML = False, 
                    EstoqueInput.DH_UpdateML = ? 
                WHERE 
                    (((EstoqueInput.Flg_AtualizarML)=True) AND ((IsNull([EstoqueInput]![ML_CodAnuncio]))=False));
            ";

                try
                {
                    using (OleDbConnection connection = new OleDbConnection(connectionString))
                    {
                        connection.Open();

                        using (OleDbCommand command1 = new OleDbCommand(queryResetarMLAtivoZerado, connection))
                        {
                            int rowsAffected1 = command1.ExecuteNonQuery();
                            MessageBox.Show($"Query 'ResetarML_AtivoZerado' executada. {rowsAffected1} linhas afetadas.", "Sucesso", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }

                        using (OleDbCommand command2 = new OleDbCommand(queryResetarFlagAtualizarML, connection))
                        {
                            command2.Parameters.Add("?", OleDbType.DBTimeStamp).Value = DateTime.Now;
                            int rowsAffected2 = command2.ExecuteNonQuery();
                            MessageBox.Show($"Query 'ResetarFlag_AtualizarML' executada. {rowsAffected2} linhas afetadas, com registro de data/hora.", "Sucesso", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Erro ao executar queries de pós-atualização no Access: {ex.Message}", "Erro de Banco de Dados", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }

            private void ReleaseComObject(object obj)
            {
                try
                {
                    if (obj != null && Marshal.IsComObject(obj))
                    {
                        Marshal.ReleaseComObject(obj);
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Erro ao liberar objeto COM: {ex.Message}");
                }
            }
        }
    }
    internal static class Program
    {
        /// <summary>
        ///  The main entry point for the application.
        /// </summary>
        [STAThread]
        static void Main()
        {
            // To customize application configuration such as set high DPI settings or default font,
            // see https://aka.ms/applicationconfiguration.
            ApplicationConfiguration.Initialize();
            Application.Run(new Form1());
        }
    }

}