using System;
using System.Drawing.Printing;
using System.IO;
using System.Windows.Forms;

namespace DoAtena
{
    /// <summary>
    /// 画面クラス
    /// </summary>
    internal partial class FrmMain : Form
    {
        /// <summary>定数：テンプレートファイルパス</summary>
        private const string C_TEMPLATE = @"\Template.xlsx";

        /// <summary>定数：出力先フォルダパス</summary>
        private const string C_OUT_DIR = @"\Output";

        /// <summary>定数：データファイルのヘッダ行</summary>
        private const int C_ROW_HEADER = 7;

        /// <summary>
        /// コンストラクタ
        /// </summary>
        internal FrmMain()
        {
            InitializeComponent();
        }

        /// <summary>
        /// 画面ロード
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void FrmMain_Load(object sender, EventArgs e)
        {
            try
            {
                //タイトル設定
                this.Text = Program._sFrmTitle;
            }
            catch (Exception ex)
            {
                if (ex.Message != string.Empty) { MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error); }
            }
        }

        /// <summary>
        /// データファイルパスのダブルクリックイベント
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void TxtPath_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                var oFd = new OpenFileDialog
                {
                    InitialDirectory = Environment.CurrentDirectory,
                    Filter = "Excelファイル(*.xlsx*;)|*.xlsx*;",
                    Title = "開くファイルを選択してください"
                };

                //ファイル選択ダイアログ表示、入力欄設定
                if (oFd.ShowDialog() == DialogResult.OK) { this.TxtPath.Text = oFd.FileName; }
            }
            catch (Exception ex)
            {
                if (ex.Message != string.Empty) { MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error); }
            }
        }

        /// <summary>
        /// データファイルパスのドラッグアンドドロップイベント
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void TxtPath_DragEnter(object sender, DragEventArgs e)
        {
            try
            {
                string[] sFileName = (string[])e.Data.GetData(DataFormats.FileDrop, false);

                this.TxtPath.Text = sFileName[0];
            }
            catch (Exception ex)
            {
                if (ex.Message != string.Empty) { MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error); }
            }
        }

        /// <summary>
        /// データファイルパスのドラッグアンドドロップイベント
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void TxtPath_DragDrop(object sender, DragEventArgs e)
        {
            try
            {
                string[] sFileName = (string[])e.Data.GetData(DataFormats.FileDrop, false);

                this.TxtPath.Text = sFileName[0];
            }
            catch (Exception ex)
            {
                if (ex.Message != string.Empty) { MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error); }
            }
        }

        /// <summary>
        /// 作成実行ボタンクリック
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void BtnExec_Click(object sender, EventArgs e)
        {
            try
            {
                //はがきの印刷設定（ペーパーサイズ値）の取得
                var iPs = CheckJapanPostCard();

                //出力共通処理前チェック
                if (CheckInput(iPs) == false) { throw new Exception(string.Empty); }

                //出力共通処理
                ExecuteOutput(iPs);

                //完了ダイアログ表示
                MessageBox.Show("一括作成完了！！", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                if (ex.Message != string.Empty) { MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error); }
            }
        }

        /// <summary>
        /// 出力共通処理前チェック
        /// </summary>
        /// <param name="iPs">ぺーバーサイズ値</param>
        /// <returns>続行、中断</returns>
        private bool CheckInput(int iPs)
        {
            //ファイル存在チェック
            if (File.Exists(this.TxtPath.Text) == false)
            {
                //中断ダイアログ表示、中断
                MessageBox.Show("指定されたファイルがありません。", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Warning); return false;
            }

            //ファイル形式チェック
            if (Path.GetExtension(this.TxtPath.Text).IndexOf(".xls") == -1)
            {
                //中断ダイアログ表示、中断
                MessageBox.Show("Excelファイルではありません。", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Warning); return false;
            }

            //はがきの印刷設定（ペーパーサイズ値）の存在チェック
            if (iPs == 0)
            {
                //中断ダイアログ表示、中断
                MessageBox.Show("通常使うプリンターを、はがきの印刷設定が存在するものに変更して下さい。", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Warning); return false;
            }

            //続行
            return true;
        }

        /// <summary>
        /// 出力共通処理
        /// </summary>
        /// <param name="iPs">ぺーバーサイズ値</param>
        private void ExecuteOutput(int iPs)
        {
            ExcelHandler xHl = null;

            try
            {
                //画面UI無効
                this.Enabled = false;

                //生成
                xHl = new ExcelHandler();

                //データ読込（差出元、宛先）
                var oVl = xHl.ReadExcelData(this.TxtPath.Text);

                //テンプレ実体化
                CreateTemplate();

                //差出人情報書き出し
                xHl.WriteTemplateFrom(oVl, Environment.CurrentDirectory + C_TEMPLATE, iPs);

                //出力先フォルダ作成（一階層下）
                Directory.CreateDirectory(Environment.CurrentDirectory + C_OUT_DIR);

                //宛先件数分作成
                CreateReports(xHl, oVl);

                //テンプレ削除
                File.Delete(Environment.CurrentDirectory + C_TEMPLATE);
            }
            catch
            {
                throw;
            }
            finally
            {
                //解放
                xHl?.Dispose();

                //進捗バー初期化
                this.PrgBar.Value = PrgBar.Minimum;

                //画面UI有効
                this.Enabled = true;
            }
        }

        /// <summary>
        /// 出力ファイルの作成
        /// </summary>
        /// <param name="xHl">ExcelHandlerインスタンス</param>
        /// <param name="oVl">配列データ</param>
        private void CreateReports(ExcelHandler xHl, object[,] oVl)
        {
            PrgBar.Minimum = 0;
            PrgBar.Maximum = 100;
            PrgBar.Value = PrgBar.Minimum;

            //各行
            for (int i = C_ROW_HEADER + 1; i < C_ROW_HEADER + 101; i++)
            {
                //宛先件数分ループ終了判定
                if (oVl[i, 3] != null)
                {
                    //出力ファイル名作成
                    var dst = oVl[i, 3].ToString();
                    if (oVl[i, 2] != null) { dst = oVl[i, 2].ToString() + "_" + dst; }
                    dst = dst.Replace("　", string.Empty);
                    dst = Environment.CurrentDirectory + C_OUT_DIR + @"\" + DateTime.Now.ToString("yyyyMMdd_HHmmss_") + dst + ".xlsx";

                    //テンプレコピー
                    File.Copy(Environment.CurrentDirectory + C_TEMPLATE, dst);

                    //書き出し保存
                    xHl.WriteReports(oVl, i, dst);

                    //Excel出力ファイル削除
                    File.Delete(dst);
                }

                //プログレスバー更新
                this.PrgBar.Value = i - C_ROW_HEADER;
                this.PrgBar.Update();

                //Windowsメッセージ処理（応答無し防ぐ用）
                Application.DoEvents();
            }
        }

        /// <summary>
        /// テンプレートファイルの実体化
        /// </summary>
        private void CreateTemplate()
        {
            //リソースデータを取得
            var bDt = Properties.Resources.Template;

            //ファイルを作成して書き込む（ファイルが存在しているときは、上書きする）
            using (var fs = new FileStream(Environment.CurrentDirectory + C_TEMPLATE, FileMode.Create, FileAccess.Write))
            {
                //バイト型配列の内容をすべて書き込む
                fs.Write(bDt, 0, bDt.Length);

                //閉じる
                fs.Close();

                //解放
                fs.Dispose();
            }
        }

        /// <summary>
        /// はがきの印刷設定（ペーパーサイズ値）の取得
        /// </summary>
        /// <returns>0以外:設定有り、0:設定無し</returns>
        private int CheckJapanPostCard()
        {
            //プリンター設定を取得
            var printerSettings = new PrinterSettings();
            var paperSizes = printerSettings.PaperSizes;

            //用紙サイズ
            for (int i = 0; i < paperSizes.Count; i++)
            {
                //サイズ値が該当する場合、それの設定値を返却
                if (paperSizes[i].Width == 394 && paperSizes[i].Height == 583) { return paperSizes[i].RawKind; }

                //用紙サイズ名が該当する場合、それの設定値を返却
                if (paperSizes[i].PaperName == "ハガキ" || paperSizes[i].PaperName == "はがき" || paperSizes[i].PaperName == "葉書") { return paperSizes[i].RawKind; }

                //元の設定（用紙サイズ名にWHが含まれている場合、それの設定値を返却）
                if (paperSizes[i].PaperName.IndexOf("100") > -1 && paperSizes[i].PaperName.IndexOf("148") > -1) { return paperSizes[i].RawKind; }
            }

            //返却（設定無し）
            return 0;
        }
    }
}
