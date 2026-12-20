using System;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;

namespace DoAtena
{
    /// <summary>
    /// ExcelHandlerクラス
    /// </summary>
    internal class ExcelHandler
    {
        /// <summary>クラス変数</summary>
        private Excel.Application xAp;

        /// <summary>
        /// コンストラクタ
        /// </summary>
        internal ExcelHandler()
        {
            //生成
            xAp = new Excel.Application();
        }

        /// <summary>
        /// 解放処理（デストラクタの代わり）
        /// </summary>
        internal void Dispose()
        {
            //閉じる
            xAp?.Quit();

            //解放
            if (xAp != null) { Marshal.ReleaseComObject(xAp); }
            GC.Collect();
        }

        /// <summary>
        /// データファイル読込
        /// </summary>
        /// <param name="sFileName">データファイルパス</param>
        /// <returns>配列データ</returns>
        internal object[,] ReadExcelData(string sFileName)
        {
            Excel.Workbook xWb = null;
            Excel.Worksheet xWs = null;
            Excel.Range xRg = null;

            try
            {
                //開く
                xWb = xAp.Workbooks.Open(sFileName);
                xWs = (Excel.Worksheet)xWb.Sheets[1];
                xRg = xWs.get_Range("A1", "F107");

                //返却
                return (object[,])xRg.get_Value();
            }
            catch
            {
                throw;
            }
            finally
            {
                //閉じる
                xWb?.Close();

                //解放
                if (xRg != null) { Marshal.ReleaseComObject(xRg); }
                if (xWs != null) { Marshal.ReleaseComObject(xWs); }
                if (xWb != null) { Marshal.ReleaseComObject(xWb); }
                GC.Collect();
            }
        }

        /// <summary>
        /// テンプレートに差出人情報を書き込む
        /// </summary>
        /// <param name="oVl">配列データ</param>
        /// <param name="sFileName">テンプレートファイルパス</param>
        /// <param name="iPs">用紙サイズ情報</param>
        internal void WriteTemplateFrom(object[,] oVl, string sFileName, int iPs)
        {
            Excel.Workbook xWb = null;
            Excel.Worksheet xWs1 = null;
            Excel.Worksheet xWs2 = null;

            try
            {
                //未入力変換
                if (oVl[2, 3] == null) { oVl[2, 3] = string.Empty; }    //差出人名
                if (oVl[3, 3] == null) { oVl[3, 3] = string.Empty; }    //差出人郵便番号
                if (oVl[4, 3] == null) { oVl[4, 3] = string.Empty; }    //差出人住所1
                if (oVl[5, 3] == null) { oVl[5, 3] = string.Empty; }    //差出人住所2（マンション名等）

                //開く
                xWb = xAp.Workbooks.Open(sFileName);
                xWs1 = (Excel.Worksheet)xWb.Sheets[1];
                xWs2 = (Excel.Worksheet)xWb.Sheets[2];

                //書き出し（法人宛テンプレート）
                WriteTemplateFrom(xWs1, oVl, iPs);

                //書き出し（個人宛テンプレート）
                WriteTemplateFrom(xWs2, oVl, iPs);

                //保存
                xWb.Save();
            }
            catch
            {
                throw;
            }
            finally
            {
                //閉じる
                xWb?.Close();

                //解放
                if (xWs2 != null) { Marshal.ReleaseComObject(xWs2); }
                if (xWs1 != null) { Marshal.ReleaseComObject(xWs1); }
                if (xWb != null) { Marshal.ReleaseComObject(xWb); }
                GC.Collect();
            }
        }

        /// <summary>
        /// テンプレートに差出人情報を書き込む（シート別）
        /// </summary>
        /// <param name="xWs">対象シート</param>
        /// <param name="oVl">配列データ</param>
        /// <param name="iPs">用紙サイズ情報</param>
        private void WriteTemplateFrom(Excel.Worksheet xWs, object[,] oVl, int iPs)
        {
            //書き出し
            xWs.Cells[14, 1] = oVl[2, 3].ToString();    //差出人名
            xWs.Cells[29, 1] = ConvertPostCode(oVl[3, 3].ToString());   //差出人郵便番号

            if (oVl[5, 3].ToString() == string.Empty)
            {
                xWs.Cells[11, 4] = ConvertAddress(oVl[4, 3].ToString());    //差出人住所1
            }
            else
            {
                xWs.Cells[11, 4] = ConvertAddress(oVl[4, 3].ToString()) + "\n　　　" + ConvertAddress(oVl[5, 3].ToString());    //差出人住所1、差出人住所2（マンション名等）
            }

            //用紙サイズ情報の設定
            xWs.PageSetup.PaperSize = (Excel.XlPaperSize)iPs;
        }

        /// <summary>
        /// 出力ファイルに宛先情報を書き込む
        /// </summary>
        /// <param name="oVl">配列データ</param>
        /// <param name="iRow">データ行</param>
        /// <param name="sFileName">出力ファイルパス</param>
        internal void WriteReports(object[,] oVl, int iRow, string sFileName)
        {
            Excel.Workbook xWb = null;
            Excel.Worksheet xWs = null;

            try
            {
                //未入力変換
                if (oVl[iRow, 2] == null) { oVl[iRow, 2] = string.Empty; }  //宛先組織名
                if (oVl[iRow, 3] == null) { oVl[iRow, 3] = string.Empty; }  //宛先名
                if (oVl[iRow, 4] == null) { oVl[iRow, 4] = string.Empty; }  //宛先郵便番号
                if (oVl[iRow, 5] == null) { oVl[iRow, 5] = string.Empty; }  //宛先住所1
                if (oVl[iRow, 6] == null) { oVl[iRow, 6] = string.Empty; }  //宛先住所2（マンション名等）

                //宛先組織名の有無でテンプレートのシートを選択
                var templateName = oVl[iRow, 2].ToString() == string.Empty ? "personal" : "company";

                //開く
                xWb = xAp.Workbooks.Open(sFileName);
                xWs = (Excel.Worksheet)xWb.Sheets[templateName];

                //書き出し
                xWs.Cells[2, 8] = ConvertPostCode(oVl[iRow, 4].ToString()); //宛先郵便番号
                xWs.Cells[6, 18] = ConvertAddress(oVl[iRow, 5].ToString()); //宛先住所1
                xWs.Cells[7, 16] = ConvertAddress(oVl[iRow, 6].ToString()); //宛先住所2（マンション名等）

                //書き出し（テンプレート別）
                if (templateName == "company")
                {
                    xWs.Cells[7, 12] = oVl[iRow, 2].ToString(); //宛先組織名
                    xWs.Cells[9, 9] = oVl[iRow, 3].ToString();  //宛先名
                }
                else
                {
                    xWs.Cells[6, 9] = oVl[iRow, 3].ToString();  //宛先名
                }

                //保存（PDF形式）
                xWs.ExportAsFixedFormat(
                    Excel.XlFixedFormatType.xlTypePDF,
                    Path.ChangeExtension(sFileName, "pdf"),
                    Excel.XlFixedFormatQuality.xlQualityStandard,
                    true,
                    true,
                    Type.Missing,
                    Type.Missing,
                    false,
                    Type.Missing
                );

                //保存（Excel形式）
                xWb.Save();
            }
            catch
            {
                throw;
            }
            finally
            {
                //閉じる
                xWb?.Close();

                //解放
                if (xWs != null) { Marshal.ReleaseComObject(xWs); }
                if (xWb != null) { Marshal.ReleaseComObject(xWb); }
                GC.Collect();
            }
        }

        /// <summary>
        /// 住所文字列を縦書き用に変換
        /// </summary>
        /// <param name="sAddress">住所文字列（横書き）</param>
        /// <returns>住所文字列（縦書き）</returns>
        private string ConvertAddress(string sAddress)
        {
            string[] srcZ = { "－", "１", "２", "３", "４", "５", "６", "７", "８", "９", "０" };
            string[] srcH = { "-", "1", "2", "3", "4", "5", "6", "7", "8", "9", "0" };
            string[] dstN = { "ー", "一", "二", "三", "四", "五", "六", "七", "八", "九", "〇" };

            for (int i = 0; i < dstN.Count(); i++)
            {
                sAddress = sAddress.Replace(srcZ[i], dstN[i]).Replace(srcH[i], dstN[i]);
            }

            return sAddress;
        }

        /// <summary>
        /// 郵便番号文字列を出力用に変換
        /// </summary>
        /// <param name="sPostCode">変換前郵便番号文字列</param>
        /// <returns>変換後郵便番号文字列</returns>
        private string ConvertPostCode(string sPostCode)
        {
            //ハイフン除去
            var postCode = sPostCode.Replace("-", string.Empty);

            //一文字づつ配列に代入
            var postCodeArray = postCode.Select(x => x.ToString()).ToArray();

            //空白で連結して返却
            return string.Join(" ", postCodeArray);
        }
    }
}
