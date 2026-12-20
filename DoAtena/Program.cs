using System;
using System.Threading;
using System.Windows.Forms;

namespace DoAtena
{
    /// <summary>
    /// 主クラス
    /// </summary>
    internal static class Program
    {
        /// <summary>画面タイトル</summary>
        internal static string _sFrmTitle = string.Empty;

        /// <summary>バージョン前置表示</summary>
        private const string C_VERSION = " v";

        /// <summary>二重起動メッセージ</summary>
        private const string C_MUTEX_MSG = "It is already running.";

        /// <summary>
        /// アプリケーションのメイン エントリ ポイントです。
        /// </summary>
        [STAThread]
        static void Main()
        {
            Mutex mutex = null;

            try
            {
                //タイトル取得
                _sFrmTitle = Application.ProductName + C_VERSION + Application.ProductVersion;

                //二重起動チェック
                mutex = new Mutex(false, Application.ProductName);

                // 二重起動を禁止する
                if (mutex.WaitOne(0, false) == false) { throw new Exception(C_MUTEX_MSG); }

                //画面起動
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                Application.Run(new FrmMain());
            }
            catch (Exception ex)
            {
                switch (ex.Message)
                {
                    case C_MUTEX_MSG:
                        MessageBox.Show(ex.Message, _sFrmTitle, MessageBoxButtons.OK, MessageBoxIcon.Information); break;
                    default: MessageBox.Show(ex.Message, _sFrmTitle, MessageBoxButtons.OK, MessageBoxIcon.Error); break;
                }
            }
            finally
            {
                //閉じる（Mutex）
                mutex.Close();
                mutex.Dispose();

                //解放
                GC.Collect();
            }
        }
    }
}
