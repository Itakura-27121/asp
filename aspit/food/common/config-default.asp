<!-- Rev 24.9.13 config -->
<%
'**************************************************************
'*  共通グローバル変数宣言2   環境により変更あり
'*  更新履歴    : 2008/12/15 Rev 8.12.15 FDB用ﾊﾟｽ追加 by 北原
'*              : 2009/04/16 Rev 9.4.16 ﾒｰﾙｻｰﾊﾞｰIPｱﾄﾞﾚｽ追加 by 土井
'*              : 2009/12/3  Rev 9.12.3  FDB用ﾊﾟｽ変更 by Seike
'*              : 2010/01/11 Rev 10.1.11 SVF用JAVA実行環境パス追加 by 東嶋
'*              : 2010/11/19 Rev 10.11.19 MAIL_ADDRESS_FROM追加 by M.Iiduka 
'*              : 2012/11/22 Rev 12.10.26 No.12_008 国分(見積作成支援) SVF用JAVA実行環境パス(追加接続用)追加 by M.Iiduka 
'*              : Rev 13.6.21  No.13_002 アイビー向け開発 レシピ展開DLL用のP_CON_COM_NAME_RECIPEを追加 by 吉村
'*              : Rev 13.7.11  アップロードファイルパス追加 by tamura 
'*              : Rev 13.10.28 受発注DB接続用の「DB_CONNECTSTRING_MSSQL_FOR_ORDER」追加 by 吉村
'*              : Rev 13.12.18 受発注exe起動用の「SERVER_EXEPATH_ORDER」追加 by 吉村
'*              : Rev 14.2.20  リンクサーバ（国分）用の「LINK_SERVER_PREFIX_2ND」追加 by 吉村
'*              : Rev 14.10.8  RDF_DIRの値を本番に合わせて変更 by 田坂
'*              : Rev 14.10.16 モニターログ利用ユーザリスト「MONITOR_USERS」を追加 by 吉村
'*              : Rev 15.02.16 アップロードサーバー対応を追加 by 樋野
'*              : Rev 15.4.24  レシピ展開DLL・食材調理利用量の追加 by 吉村
'*              : Rev 15.6.3   レシピ展開DLL・食材単価の取得方法を修正 by 吉村
'*              : Rev 16.3.15  No.15_069 個人情報アクセスログ取得・管理者アクセスIPアドレスリストを追加 by 吉村
'*              : Rev 17.1.10  レシピ展開DLL・半製品原価取得部修正 by tamura
'*              : Rev 17.2.16  レシピ展開DLL・原価計算の修正 by 吉村
'*              : Rev 17.2.20  DL時のバッファサイズを追加 by 末永
'*              : Rev 17.3.10  No.16_059 レシピPJ(調理工程表) 「G_CON_FILE_UPLOAD_FOLDER」を追加 by 吉村
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 「LOAD_MAPPATH_2」を追加 by 吉村
'*              : Rev 18.7.23  No.18_014 ポータル機能強化 「PORTAL_TOP_URL」を追加 by 鈴木
'*              : Rev 18.8.31  No.18_039 レシピ展開DLL・各テーブルの項目に「サーバー名」を追加 by 松尾
'*              : Rev 19.10.19 サーバ名変更 by 末永
'*              : Rev 19.11.13 バージョン管理ファイル名を「config-default.asp」に変更・初期値を再変更・コメントを見直し by 吉村
'*              : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'*              : Rev 23.9.20  V2A9-397 ASPITシステム　次期システムへの移行（s-1177） サーバー移行(2012→2019)に伴う改修 by 川上
'*              : Rev 24.2.26 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'*              : Rev 24.9.13  V2A9-1053 チャットボット、Fullstarの画面埋込共通化の改修（s-1053） by 吉村
'**************************************************************

'DB 設定
    '(通常接続)
    Const DB_CONNECTSTRING_MSSQL           = "User ID=sa;Password=sa;Database=aspit;Server=ASPITDBDEV2019"
    '(ORDER用接続・※現状通常接続と差異無し)
    Const DB_CONNECTSTRING_MSSQL_FOR_ORDER = "User ID=sa;Password=sa;Database=aspit;Server=ASPITDBDEV2019"
    '(追加接続(国分機能用DB接続))
    Const DB_CONNECTSTRING_MSSQL_2ND       = "User ID=sa;Password=sa;Database=aspitdb;Server=ASPITDBEXT2019"
    '(追加接続(請求用接続DB接続))
    Const DB_CONNECTSTRING_MSSQL_SEIKYU    = "User ID=sa;Password=sa;Database=aspit_seikyu;Server=ASPITDBEXT2019"
    'リンクサーバ設定(国分機能用)
    Const LINK_SERVER_PREFIX_2ND = "[ASPITDBEXT2019].[aspitdb].[dbo]."
    'リンクサーバ設定(請求DB接続)
    Const LINK_SERVER_SEIKYU = "[ASPITDBEXT2019].[aspit_seikyu].[dbo]."

'アクティブレポート情報
    'DB接続設定
    Const DB_CONNECTSTRING_ARPT = "Provider=SQLOLEDB;Persist Security Info=False;User ID=sa;Data Source=ASPITDBDEV2019;password=sa;Database=aspit"
    'ＲＤＦ出力フォルダ
    Dim RPT_OUTPUT_PATH
    RPT_OUTPUT_PATH = server.MapPath("/temprdf")
    Const RDF_DIR   = "C:\aspitpj\asp\aspit\food\rdf\"    '絶対パス 
    Dim RPX_PATH
    RPX_PATH        = server.MapPath("/aspit/food/rpx")
    Dim FDBRPX_PATH 
    FDBRPX_PATH     = server.MapPath("/aspit/Safetyfood/rpx")

'アップロード、ダウンロード情報
    Const LOAD_DRIVE = "M:"
    Const LOAD_NETWORKPATH = "\\ASPITFSDEV2019\ftpdata_Kaihatsu"
    Const LOAD_USER = "ASPITFSDEV2019\Administrator"
    Const LOAD_PASSWORD = "aspit2006"

'パス設定
    '(ASP用)
    Const LOAD_MAPPATH = "/aspit"
    '(PHP用)
    Const LOAD_MAPPATH_2 = "/aspit2"

'環境種別
    '"1":本番、"2":デモ、"3":テスト
    Const ASPIT_TYPE = "1"

'ポータルパス（相対パス）
    Const PORTAL_TOP_URL = "aspit2/portal/top"

'DL時のバッファサイズ（Byte）
    '※IIS設定のASP/制限プロパティにある『応答バッファー処理の制限』の値を超えないこと
    Const G_CON_SERVER_BUFFER_SIZE = 3900000

'汎用ファイルアップロード（cfInsertUploadFile）用のフォルダ
    Const G_CON_FILE_UPLOAD_FOLDER = "\\ASPITFSDEV2019\file_upload_Kaihatsu"


'サーバー起動のVB実行ファイル先パス
    Const SERVER_EXEPATH       = "C:\SRC\"
    Const SERVER_EXEPATH_ORDER = "C:\src\ORDER\"
    '(FDBの場合のSERVER_EXEPATH以降のフォルダ)
    Const SERVER_EXEPATH_FDB   = "FDB\"

'操作監視履歴スイッチ
    '"ON"：書込みＯＮ、"OFF"：書込みＯＦＦ
    Const PG_KANSHI = "ON"

'ＳＶＦ用Java設定
    'APサーバー:Javaインストールフォルダパス
    Const P_CON_CMD_JAVA_HOME = "C:\Java\jdk-17.0.7\bin\java"
    'APサーバー:帳票作成エンジンJARファイルパス
    Const P_CON_CMD_ENGINE_PATH         = "C:\src\SVF\CreateReport.jar"
    Const P_CON_CMD_ENGINE_PATH_2ND     = "C:\src\SVF2nd\CreateReport.jar"
    'APサーバー:SVFクライアントJARファイルパス
    Const P_CON_CMD_SVF_JAR_PATH        = "C:\src\SVF\svfrclient.jar"
    Const P_CON_CMD_SVF_JAR_PATH_2ND    = "C:\src\SVF2nd\svfrclient.jar"
    'APサーバー:SQLServer JDBCドライバJARファイルパス
    Const P_CON_CMD_JAVA_CLASS_PATH     = "C:\src\SVF\sqljdbc4.jar"
    
    '帳票エンジンの実行関数名
    Const P_CON_EXEC_FUNCTION_NAME = "jp.co.aspit.report.output.CreateReport"

'COMの名称
    'レシピ展開DLL
    Const P_CON_COM_NAME_RECIPE = "Recipe_18_9_4.RecipeManagerForAsp"

'メール関連設定
    'メールサーバーIPアドレス
    Const MAIL_SV_ADDRESS   = "af142.secure.ne.jp"
    'メール送信元
    Const MAIL_ADDRESS_FROM = "aspit@cosmicb.co.jp"
    
'ファイルアップロードサーバー
    '※現在未使用の模様
    Const UPLOAD_SERVER_PATH = "http://192.168.99.136:8080/aspit/"
    'アップロードファイルパス(エイリアス)
    Const G_CON_ALIAS_FILE_BACKUP = "/AspFileBackup_Kaihatsu/"

'チャットボット関連の設定
    Const CHATBOT_ID = "8b8f9609164a451eb206"
'Fullstar関連の設定
    Const FULLSTAR_ID = "48452144-e98c-4903-af9c-43ec1ca8c41a"

'ユーザーID
    '(モニターログ利用ユーザリスト)
    Dim MONITOR_USERS
    MONITOR_USERS = Array("cossys", "cossys2", "cossys3")
    
'管理者アクセスIPアドレスリスト
    '(アクセスログの管理者判定用)
    Dim ADMIN_ACCESS_IP_LIST
    ADMIN_ACCESS_IP_LIST = Array("")

%>
