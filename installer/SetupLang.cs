using System;
using System.Collections.Generic;
using System.Globalization;

namespace NovaOfficeSetup
{
    /// <summary>安装器独立语言表：按地区优先、系统 UI 语言回退，支持十语手动切换。</summary>
    internal static class SetupLang
    {
        public const string ZhCN = "zh-CN";
        public const string EnUS = "en-US";
        public const string ZhTW = "zh-TW";
        public const string RuRU = "ru-RU";
        public const string JaJP = "ja-JP";
        public const string KoKR = "ko-KR";
        public const string DeDE = "de-DE";
        public const string FrFR = "fr-FR";
        public const string ArSA = "ar-SA";
        public const string PtBR = "pt-BR";

        public static readonly string[] Codes = {
            ZhCN, EnUS, ZhTW, RuRU, JaJP, KoKR, DeDE, FrFR, ArSA, PtBR
        };

        // 顺序必须与 Keys 一致。
        private static readonly string[] Keys = {
            "appTitle", "ready", "installTitle", "doneTitle", "doneSub",
            "installSub", "location", "options", "desktop", "startmenu",
            "shell", "note", "install", "retry", "cancel",
            "launch", "close", "browse", "arch", "auto64",
            "auto32", "archHint", "archReady", "archDone", "prep",
            "wait", "installed", "failed", "chooseDir", "rootDir",
            "invalidDir", "running", "stillRunning", "launchFail", "chooseFolder",
            "language", "win64", "win32", "x64native", "x86native"
        };

        private static readonly Dictionary<string, string[]> Values =
            new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase);

        private static string _code = Detect();

        static SetupLang()
        {
            Add(ZhCN,
                "NOVA OFFICE 安装程序|准备就绪|安装 NOVA OFFICE|安装完成|NOVA OFFICE 已安装到下方目录，可直接启动。|" +
                "单文件安装程序 · 自动匹配 x86 / x64 原生程序 · MIT 开源|安装位置|安装选项|创建桌面快捷方式|" +
                "创建开始菜单快捷方式（含卸载入口）|注册右键“新建”与“用 NOVA OFFICE 打开”（当前用户）|" +
                "安装器只写入程序目录、快捷方式和 Windows 卸载信息；文档与 AI Key 不受影响。|安装|重试安装|取消|" +
                "启动 NOVA OFFICE|关闭|浏览…|系统架构|自动选择 x64|自动选择 x86|" +
                "32 位系统安装 x86，64 位系统安装 x64；安装器本身可在两种系统运行。|程序文件已就绪|安装完成|" +
                "正在准备安装…|正在安装，请等待完成…|NOVA OFFICE 已安装|安装未完成|请选择安装目录。|" +
                "不能直接安装到磁盘根目录，请选择子目录。|安装目录无效：|" +
                "NOVA OFFICE 正在运行。安装前需要关闭它，未保存的文档会丢失。\r\n\r\n是否关闭并继续？|" +
                "NOVA OFFICE 仍未关闭，请手动退出后再安装。|无法启动 NOVA OFFICE：|选择 NOVA OFFICE 安装目录|语言|" +
                "Windows 64 位|Windows 32 位|x64 原生版|x86 32 位版");

            Add(EnUS,
                "NOVA OFFICE Setup|Ready|Install NOVA OFFICE|Installation complete|" +
                "NOVA OFFICE has been installed to the folder below. You can launch it now.|" +
                "Single-file installer · automatically matches x86 / x64 native build · MIT open source|" +
                "Install location|Install options|Create a desktop shortcut|" +
                "Create a Start menu shortcut (includes uninstall entry)|" +
                "Register \"New\" context menu and \"Open with NOVA OFFICE\" (current user)|" +
                "The installer only writes program files, shortcuts and Windows uninstall information; " +
                "documents and AI keys are untouched.|Install|Retry|Cancel|Launch NOVA OFFICE|Close|Browse…|" +
                "System architecture|Auto-select x64|Auto-select x86|" +
                "32-bit systems install x86; 64-bit systems install x64. The installer itself runs on both.|" +
                "Program files are ready|Installed|Preparing installation…|Installing, please wait…|" +
                "NOVA OFFICE is installed|Installation did not complete|Please choose an install folder.|" +
                "You cannot install directly into a drive root. Please choose a subfolder.|Invalid install folder:|" +
                "NOVA OFFICE is running. It must be closed before installation; unsaved documents will be lost." +
                "\r\n\r\nClose it and continue?|" +
                "NOVA OFFICE is still running. Please exit it manually and try again.|Unable to launch NOVA OFFICE:|" +
                "Choose the NOVA OFFICE install folder|Language|Windows 64-bit|Windows 32-bit|x64 native build|x86 32-bit build");

            Add(ZhTW,
                "NOVA OFFICE 安裝程式|準備就緒|安裝 NOVA OFFICE|安裝完成|NOVA OFFICE 已安裝到下方資料夾，可直接啟動。|" +
                "單一檔案安裝程式 · 自動選擇 x86 / x64 · MIT 開源|安裝位置|安裝選項|建立桌面捷徑|" +
                "建立開始功能表捷徑（含解除安裝入口）|登錄右鍵「新增」與「用 NOVA OFFICE 開啟」（目前使用者）|" +
                "安裝程式只會寫入程式檔案、捷徑與 Windows 解除安裝資訊；文件與 AI Key 不受影響。|安裝|重試|取消|" +
                "啟動 NOVA OFFICE|關閉|瀏覽…|系統架構|自動選擇 x64|自動選擇 x86|" +
                "32 位元系統安裝 x86，64 位元系統安裝 x64；安裝程式本身可在兩者執行。|程式檔案已就緒|已安裝|" +
                "正在準備安裝…|正在安裝，請稍候…|NOVA OFFICE 已安裝|安裝未完成|請選擇安裝資料夾。|" +
                "不能直接安裝到磁碟根目錄，請選擇子資料夾。|安裝資料夾無效：|" +
                "NOVA OFFICE 正在執行。安裝前需要關閉，未儲存的文件會遺失。\r\n\r\n是否關閉並繼續？|" +
                "NOVA OFFICE 仍未關閉，請手動結束後再安裝。|無法啟動 NOVA OFFICE：|選擇 NOVA OFFICE 安裝資料夾|語言|" +
                "Windows 64 位元|Windows 32 位元|x64 原生版|x86 32 位元版");

            Add(RuRU,
                "Установка NOVA OFFICE|Готово|Установить NOVA OFFICE|Установка завершена|" +
                "NOVA OFFICE установлен в указанную ниже папку. Можно запускать.|" +
                "Однофайловый установщик · автоматически выбирает x86 / x64 · MIT|" +
                "Папка установки|Параметры установки|Создать ярлык на рабочем столе|" +
                "Создать ярлык в меню «Пуск» (с удалением)|" +
                "Добавить «Создать» и «Открыть с NOVA OFFICE» в контекстное меню (текущий пользователь)|" +
                "Установщик записывает только файлы программы, ярлыки и сведения об удалении; " +
                "документы и ключи AI не затрагиваются.|Установить|Повторить|Отмена|Запустить NOVA OFFICE|Закрыть|Обзор…|" +
                "Архитектура системы|Авто: x64|Авто: x86|" +
                "На 32-битных системах — x86, на 64-битных — x64. Установщик работает в обеих.|" +
                "Файлы программы готовы|Установлено|Подготовка к установке…|Установка, подождите…|" +
                "NOVA OFFICE установлен|Установка не завершена|Выберите папку установки.|" +
                "Нельзя устанавливать в корень диска. Выберите подпапку.|Недопустимая папка установки:|" +
                "NOVA OFFICE запущен. Перед установкой его нужно закрыть; несохранённые документы будут потеряны." +
                "\r\n\r\nЗакрыть и продолжить?|" +
                "NOVA OFFICE всё ещё запущен. Закройте его вручную и повторите.|Не удалось запустить NOVA OFFICE:|" +
                "Выберите папку установки NOVA OFFICE|Язык|Windows 64-бит|Windows 32-бит|x64 native|x86 32-бит");

            Add(JaJP,
                "NOVA OFFICE セットアップ|準備完了|NOVA OFFICE のインストール|インストール完了|" +
                "NOVA OFFICE は下のフォルダーにインストールされました。すぐ起動できます。|" +
                "単一ファイルインストーラー · x86 / x64 を自動選択 · MIT オープンソース|" +
                "インストール先|インストールオプション|デスクトップにショートカットを作成|" +
                "スタートメニューにショートカットを作成（アンインストールを含む）|" +
                "右クリックの「新規作成」と「NOVA OFFICE で開く」を登録（現在のユーザー）|" +
                "インストーラーはプログラム、ショートカット、Windows のアンインストール情報のみを書き込みます。" +
                "文書と AI キーは変更しません。|インストール|再試行|キャンセル|NOVA OFFICE を起動|閉じる|参照…|" +
                "システムアーキテクチャ|x64 を自動選択|x86 を自動選択|" +
                "32 ビットは x86、64 ビットは x64 をインストールします。インストーラー自体は両方で動作します。|" +
                "プログラムファイルの準備完了|インストール済み|インストールを準備中…|インストール中です。お待ちください…|" +
                "NOVA OFFICE をインストールしました|インストールが完了しませんでした|インストール先を選択してください。|" +
                "ドライブのルートにはインストールできません。サブフォルダーを選択してください。|インストール先が無効です:|" +
                "NOVA OFFICE が実行中です。インストール前に終了してください。保存されていない文書は失われます。" +
                "\r\n\r\n終了して続行しますか？|" +
                "NOVA OFFICE がまだ実行中です。手動で終了してから再試行してください。|NOVA OFFICE を起動できません:|" +
                "NOVA OFFICE のインストール先を選択|言語|Windows 64 ビット|Windows 32 ビット|x64 ネイティブ版|x86 32 ビット版");

            Add(KoKR,
                "NOVA OFFICE 설치|준비 완료|NOVA OFFICE 설치|설치 완료|NOVA OFFICE가 아래 폴더에 설치되었습니다. 바로 실행할 수 있습니다.|" +
                "단일 파일 설치 프로그램 · x86 / x64 자동 선택 · MIT 오픈 소스|" +
                "설치 위치|설치 옵션|바탕 화면 바로 가기 만들기|시작 메뉴 바로 가기 만들기(제거 항목 포함)|" +
                "마우스 오른쪽 \"새로 만들기\" 및 \"NOVA OFFICE로 열기\" 등록(현재 사용자)|" +
                "설치 프로그램은 프로그램 파일, 바로 가기, Windows 제거 정보만 기록합니다. 문서와 AI 키는 변경되지 않습니다.|" +
                "설치|다시 시도|취소|NOVA OFFICE 실행|닫기|찾아보기…|시스템 아키텍처|x64 자동 선택|x86 자동 선택|" +
                "32비트는 x86, 64비트는 x64를 설치합니다. 설치 프로그램은 둘 다에서 실행됩니다.|" +
                "프로그램 파일 준비 완료|설치됨|설치 준비 중…|설치 중입니다. 기다려 주세요…|NOVA OFFICE가 설치되었습니다|" +
                "설치가 완료되지 않았습니다|설치 폴더를 선택하세요.|드라이브 루트에는 설치할 수 없습니다. 하위 폴더를 선택하세요.|" +
                "설치 폴더가 잘못되었습니다:|" +
                "NOVA OFFICE가 실행 중입니다. 설치 전에 종료해야 하며 저장하지 않은 문서는 사라집니다." +
                "\r\n\r\n종료하고 계속할까요?|" +
                "NOVA OFFICE가 아직 실행 중입니다. 직접 종료한 후 다시 시도하세요.|NOVA OFFICE를 실행할 수 없습니다:|" +
                "NOVA OFFICE 설치 폴더 선택|언어|Windows 64비트|Windows 32비트|x64 네이티브|x86 32비트");

            Add(DeDE,
                "NOVA OFFICE Setup|Bereit|NOVA OFFICE installieren|Installation abgeschlossen|" +
                "NOVA OFFICE wurde in den untenstehenden Ordner installiert. Sie können es jetzt starten.|" +
                "Einzeldatei-Installer · wählt automatisch x86 / x64 · MIT Open Source|" +
                "Installationsort|Installationsoptionen|Desktopverknüpfung erstellen|" +
                "Startmenüverknüpfung erstellen (mit Deinstallations-Eintrag)|" +
                "\"Neu\" und \"Mit NOVA OFFICE öffnen\" im Kontextmenü registrieren (aktueller Benutzer)|" +
                "Der Installer schreibt nur Programmdateien, Verknüpfungen und Windows-Deinstallationsinformationen; " +
                "Dokumente und AI-Schlüssel bleiben unberührt.|Installieren|Wiederholen|Abbrechen|NOVA OFFICE starten|" +
                "Schließen|Durchsuchen…|Systemarchitektur|x64 automatisch wählen|x86 automatisch wählen|" +
                "32-Bit-Systeme installieren x86, 64-Bit-Systeme x64. Der Installer läuft auf beiden.|" +
                "Programmdateien bereit|Installiert|Installation wird vorbereitet…|Installation läuft, bitte warten…|" +
                "NOVA OFFICE ist installiert|Installation nicht abgeschlossen|Bitte wählen Sie einen Installationsordner.|" +
                "Eine Installation direkt in das Laufwerksstammverzeichnis ist nicht möglich. Bitte wählen Sie einen Unterordner.|" +
                "Ungültiger Installationsordner:|" +
                "NOVA OFFICE läuft. Es muss vor der Installation geschlossen werden; nicht gespeicherte Dokumente gehen verloren." +
                "\r\n\r\nSchließen und fortfahren?|" +
                "NOVA OFFICE läuft noch. Bitte beenden Sie es manuell und versuchen Sie es erneut.|" +
                "NOVA OFFICE konnte nicht gestartet werden:|NOVA OFFICE-Installationsordner wählen|Sprache|" +
                "Windows 64 Bit|Windows 32 Bit|x64 native|x86 32 Bit");

            Add(FrFR,
                "Installation de NOVA OFFICE|Prêt|Installer NOVA OFFICE|Installation terminée|" +
                "NOVA OFFICE a été installé dans le dossier ci-dessous. Vous pouvez le lancer.|" +
                "Installateur monofichier · sélectionne automatiquement x86 / x64 · open source MIT|" +
                "Dossier d'installation|Options d'installation|Créer un raccourci sur le Bureau|" +
                "Créer un raccourci dans le menu Démarrer (avec entrée de désinstallation)|" +
                "Enregistrer « Nouveau » et « Ouvrir avec NOVA OFFICE » (utilisateur actuel)|" +
                "L'installateur n'écrit que les fichiers du programme, les raccourcis et les informations de désinstallation Windows ; " +
                "les documents et clés AI ne sont pas modifiés.|Installer|Réessayer|Annuler|Lancer NOVA OFFICE|Fermer|Parcourir…|" +
                "Architecture du système|Sélection auto x64|Sélection auto x86|" +
                "Les systèmes 32 bits installent x86, les systèmes 64 bits x64. L'installateur fonctionne sur les deux.|" +
                "Fichiers du programme prêts|Installé|Préparation de l'installation…|Installation en cours, veuillez patienter…|" +
                "NOVA OFFICE est installé|L'installation n'est pas terminée|Veuillez choisir un dossier d'installation.|" +
                "Impossible d'installer directement à la racine du disque. Choisissez un sous-dossier.|" +
                "Dossier d'installation non valide :|" +
                "NOVA OFFICE est en cours d'exécution. Il faut le fermer avant l'installation ; les documents non enregistrés seront perdus." +
                "\r\n\r\nFermer et continuer ?|" +
                "NOVA OFFICE est toujours en cours d'exécution. Quittez-le manuellement puis réessayez.|" +
                "Impossible de lancer NOVA OFFICE :|Choisir le dossier d'installation de NOVA OFFICE|Langue|" +
                "Windows 64 bits|Windows 32 bits|x64 native|x86 32 bits");

            Add(ArSA,
                "إعداد NOVA OFFICE|جاهز|تثبيت NOVA OFFICE|اكتمل التثبيت|تم تثبيت NOVA OFFICE في المجلد أدناه. يمكنك تشغيله الآن.|" +
                "مثبّت بملف واحد · يختار x86 / x64 تلقائيًا · مفتوح المصدر MIT|" +
                "موقع التثبيت|خيارات التثبيت|إنشاء اختصار على سطح المكتب|" +
                "إنشاء اختصار في قائمة ابدأ (مع إدخال إزالة التثبيت)|" +
                "تسجيل \"جديد\" و\"فتح باستخدام NOVA OFFICE\" (المستخدم الحالي)|" +
                "يكتب المثبّت ملفات البرنامج والاختصارات ومعلومات إزالة التثبيت فقط؛ لن تتأثر المستندات ومفاتيح AI.|" +
                "تثبيت|إعادة المحاولة|إلغاء|تشغيل NOVA OFFICE|إغلاق|استعراض…|" +
                "بنية النظام|اختيار x64 تلقائيًا|اختيار x86 تلقائيًا|" +
                "أنظمة 32 بت تثبّت x86، وأنظمة 64 بت تثبّت x64. المثبّت يعمل على كليهما.|" +
                "ملفات البرنامج جاهزة|مثبّت|جارٍ تحضير التثبيت…|جارٍ التثبيت، يرجى الانتظار…|" +
                "تم تثبيت NOVA OFFICE|لم يكتمل التثبيت|يرجى اختيار مجلد التثبيت.|" +
                "لا يمكن التثبيت مباشرة في جذر القرص. يرجى اختيار مجلد فرعي.|مجلد التثبيت غير صالح:|" +
                "NOVA OFFICE قيد التشغيل. يجب إغلاقه قبل التثبيت؛ ستفقد المستندات غير المحفوظة." +
                "\r\n\r\nهل تريد الإغلاق والمتابعة؟|" +
                "NOVA OFFICE ما زال قيد التشغيل. أغلقه يدويًا ثم أعد المحاولة.|تعذّر تشغيل NOVA OFFICE:|" +
                "اختر مجلد تثبيت NOVA OFFICE|اللغة|Windows 64 بت|Windows 32 بت|إصدار x64 الأصلي|إصدار x86 32 بت");

            Add(PtBR,
                "Instalação do NOVA OFFICE|Pronto|Instalar o NOVA OFFICE|Instalação concluída|" +
                "O NOVA OFFICE foi instalado na pasta abaixo. Você já pode iniciá-lo.|" +
                "Instalador de arquivo único · seleciona automaticamente x86 / x64 · código aberto MIT|" +
                "Local de instalação|Opções de instalação|Criar atalho na área de trabalho|" +
                "Criar atalho no Menu Iniciar (com entrada de desinstalação)|" +
                "Registrar \"Novo\" e \"Abrir com o NOVA OFFICE\" (usuário atual)|" +
                "O instalador grava apenas arquivos do programa, atalhos e informações de desinstalação do Windows; " +
                "documentos e chaves de IA não são afetados.|Instalar|Tentar novamente|Cancelar|Iniciar o NOVA OFFICE|" +
                "Fechar|Procurar…|Arquitetura do sistema|Selecionar x64 automaticamente|Selecionar x86 automaticamente|" +
                "Sistemas de 32 bits instalam x86; de 64 bits, x64. O instalador funciona nos dois.|" +
                "Arquivos do programa prontos|Instalado|Preparando a instalação…|Instalando, aguarde…|" +
                "O NOVA OFFICE está instalado|A instalação não foi concluída|Escolha uma pasta de instalação.|" +
                "Não é possível instalar diretamente na raiz da unidade. Escolha uma subpasta.|Pasta de instalação inválida:|" +
                "O NOVA OFFICE está em execução. É preciso fechá-lo antes da instalação; documentos não salvos serão perdidos." +
                "\r\n\r\nFechar e continuar?|" +
                "O NOVA OFFICE ainda está em execução. Saia manualmente e tente novamente.|" +
                "Não foi possível iniciar o NOVA OFFICE:|Escolha a pasta de instalação do NOVA OFFICE|Idioma|" +
                "Windows 64 bits|Windows 32 bits|x64 nativo|x86 32 bits");
        }

        public static string Code { get { return _code; } }

        public static string Detect()
        {
            string region = "";
            try { region = RegionInfo.CurrentRegion.TwoLetterISORegionName.ToUpperInvariant(); }
            catch { }

            switch (region)
            {
                case "CN": return ZhCN;
                case "TW": case "HK": case "MO": return ZhTW;
                case "RU": case "BY": case "KZ": return RuRU;
                case "JP": return JaJP;
                case "KR": return KoKR;
                case "DE": case "AT": case "CH": case "LI": return DeDE;
                case "FR": case "BE": case "LU": case "MC": return FrFR;
                case "SA": case "AE": case "EG": case "DZ": case "MA": case "TN":
                case "IQ": case "JO": case "KW": case "QA": case "BH": case "OM":
                case "YE": case "LB": case "SY": case "LY": return ArSA;
                case "BR": case "PT": return PtBR;
                case "US": case "GB": case "AU": case "CA": case "NZ": case "IE":
                case "SG": case "IN": case "ZA": case "PH": return EnUS;
            }

            return FromCulture();
        }

        private static string FromCulture()
        {
            try
            {
                string name = CultureInfo.CurrentUICulture.Name;
                if (name.StartsWith("zh", StringComparison.OrdinalIgnoreCase))
                {
                    if (name.IndexOf("Hant", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        name.IndexOf("TW", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        name.IndexOf("HK", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        name.IndexOf("MO", StringComparison.OrdinalIgnoreCase) >= 0)
                        return ZhTW;
                    return ZhCN;
                }
                if (name.StartsWith("en", StringComparison.OrdinalIgnoreCase)) return EnUS;
                if (name.StartsWith("ru", StringComparison.OrdinalIgnoreCase)) return RuRU;
                if (name.StartsWith("ja", StringComparison.OrdinalIgnoreCase)) return JaJP;
                if (name.StartsWith("ko", StringComparison.OrdinalIgnoreCase)) return KoKR;
                if (name.StartsWith("de", StringComparison.OrdinalIgnoreCase)) return DeDE;
                if (name.StartsWith("fr", StringComparison.OrdinalIgnoreCase)) return FrFR;
                if (name.StartsWith("ar", StringComparison.OrdinalIgnoreCase)) return ArSA;
                if (name.StartsWith("pt", StringComparison.OrdinalIgnoreCase)) return PtBR;
            }
            catch { }
            return EnUS;
        }

        public static void Set(string code)
        {
            if (string.IsNullOrEmpty(code)) return;
            foreach (string c in Codes)
                if (string.Equals(c, code, StringComparison.OrdinalIgnoreCase)) { _code = c; return; }
        }

        public static string T(string key)
        {
            int index = -1;
            for (int i = 0; i < Keys.Length; i++)
                if (Keys[i] == key) { index = i; break; }
            if (index < 0) return key;
            string[] pack = Values[_code];
            if (pack != null && index < pack.Length && !string.IsNullOrEmpty(pack[index])) return pack[index];
            pack = Values[EnUS];
            if (pack != null && index < pack.Length) return pack[index];
            return key;
        }

        public static string F(string key, params object[] args)
        {
            string text = T(key);
            try { return string.Format(text, args); }
            catch { return text; }
        }

        private static readonly Dictionary<string, string> ProgressZh = new Dictionary<string, string>
        {
            { "unpack", "正在解压 {0} 程序包…" }, { "writing", "正在写入程序文件…" },
            { "uninstaller", "正在安装卸载程序…" }, { "shortcuts", "正在创建快捷方式…" },
            { "uninstallInfo", "正在写入卸载信息…" }, { "shell", "正在注册右键新建与打开方式…" },
            { "complete", "安装完成" }, { "uninstallPrep", "正在准备卸载…" },
            { "removingShell", "正在取消右键菜单与文件关联…" }, { "removingShortcuts", "正在删除快捷方式…" },
            { "cleaningInfo", "正在清理卸载信息…" }, { "removingFiles", "正在删除程序文件…" },
            { "finishing", "正在完成清理…" }, { "uninstallDone", "卸载完成" },
            { "notFound", "未找到 NOVA OFFICE 的安装信息。" },
            { "confirm", "确定要卸载 NOVA OFFICE 吗？\r\n\r\n{0}\r\n\r\n文档和用户数据不会被删除。" },
            { "uninstalled", "NOVA OFFICE 已卸载。" },
            { "uninstallFailed", "卸载失败：" }
        };

        private static readonly Dictionary<string, string> ProgressEn = new Dictionary<string, string>
        {
            { "unpack", "Extracting the {0} package…" }, { "writing", "Writing program files…" },
            { "uninstaller", "Installing the uninstaller…" }, { "shortcuts", "Creating shortcuts…" },
            { "uninstallInfo", "Writing uninstall information…" }, { "shell", "Registering context menu and file associations…" },
            { "complete", "Installation complete" }, { "uninstallPrep", "Preparing uninstall…" },
            { "removingShell", "Removing context menu and file associations…" }, { "removingShortcuts", "Removing shortcuts…" },
            { "cleaningInfo", "Cleaning uninstall information…" }, { "removingFiles", "Removing program files…" },
            { "finishing", "Finishing cleanup…" }, { "uninstallDone", "Uninstall complete" },
            { "notFound", "NOVA OFFICE installation information was not found." },
            { "confirm", "Uninstall NOVA OFFICE?\r\n\r\n{0}\r\n\r\nDocuments and user data will not be deleted." },
            { "uninstalled", "NOVA OFFICE has been uninstalled." },
            { "uninstallFailed", "Uninstall failed: " }
        };

        /// <summary>安装引擎的进度文案：中日韩等语言回退英文，避免出现空白。</summary>
        public static string P(string key, params object[] args)
        {
            bool chinese = string.Equals(_code, ZhCN, StringComparison.OrdinalIgnoreCase) ||
                           string.Equals(_code, ZhTW, StringComparison.OrdinalIgnoreCase);
            string text;
            if (!(chinese ? ProgressZh : ProgressEn).TryGetValue(key, out text))
                ProgressEn.TryGetValue(key, out text);
            if (text == null) text = key;
            try { return string.Format(text, args); }
            catch { return text; }
        }

        public static string NativeName(string code)
        {
            switch (code)
            {
                case ZhCN: return "简体中文";
                case EnUS: return "English";
                case ZhTW: return "繁體中文";
                case RuRU: return "Русский";
                case JaJP: return "日本語";
                case KoKR: return "한국어";
                case DeDE: return "Deutsch";
                case FrFR: return "Français";
                case ArSA: return "العربية";
                case PtBR: return "Português";
            }
            return code;
        }

        private static void Add(string code, string packed)
        {
            string[] parts = packed.Split('|');
            if (parts.Length != Keys.Length)
                throw new InvalidOperationException("SetupLang field count mismatch for " + code +
                    ": " + parts.Length + " / " + Keys.Length);
            Values[code] = parts;
        }
    }
}
