<!-- Revision 11.4.18 const -->
<%
'**************************************************************
'共通グローバル変数宣言
'**************************************************************
'データベース接続用変数
	Dim objConn			'Connectionオブジェクト
	Dim objRS			'RecordSetオブジェクト

'データベース共通変数
	Dim xStr			'SQL文
	Dim dbSQL			'SQL文
	Dim xWhere			'Where文
	
'関数戻り値
	Const SQL_SUCCESS = 0
	Const SQL_CANCEL = -300
	Const SQL_FAILD = -1
	Const SQL_NG = -99
	Const SQL_DATA_NONE = -100
	Const SQL_LOCK = -200
	Const SQL_DATA_DEL = -400
	Const BUTTON_NONE = 100
	Const BUTTON_NEXT = 200
	Const BUTTON_BACK = 300
	Const BUTTON_BOTH = 400

'スタイルシート
	'PDA専用(解像度：320 * 240 用)
	Const PDA_PORTAL_S_STYLESHEET = "../food/common/ss_pp_S.css"		'PDAログイン管理用
	Const PDA_MENU_S_STYLESHEET = "../common/ss_Pmenu_S.css" 'PDAメニュー画面用
	Const PDA_GHF_S_STYLESHEET = "../../common/ss_pgh_S.css" '発注画面用
	
	
	'PDA専用(解像度：640 * 480 他用)
	Const PDA_PORTAL_B_STYLESHEET = "../food/common/ss_pp_B.css"		'PDAログイン管理用
	Const PDA_MENU_B_STYLESHEET = "../common/ss_Pmenu_B.css" 'PDAメニュー画面用
	Const PDA_GHF_B_STYLESHEET = "../../common/ss_pgh_B.css" '発注画面用
	

'テーブルカラー
	'発注管理用gh
	Const ORDER_TABLE_BORDERCOLOR = "DarkKhaki"
	Const ORDER_TABLE_BORDERCOLORDARK = "Gray"
	Const ORDER_TABLE_BORDERCOLORLIGHT = "#9999cc"
	Const ORDER_TABLE_TITLE = "RoyalBlue"
	Const ORDER_TABLE_FIELD = "Gainsboro"
	Const ORDER_TABLE_HATTYUCOLOR = "#CECFFF"
	Const ORDER_TABLE_HATTYUCOLORDARK = "#CEFFFF"


'検索結果最大件数
	Const MASTER_MAXKENSU = 10		'マスタメンテ用
		

'利用者区分
	CONST CON_ASPIT = "1"
	CONST CON_SIIRE = "2"
	CONST CON_HONBU = "3"
	CONST CON_TENPO = "4"

'ストアドタイムアウトの時間
	CONST SQL_TIMEOUT = 120			
'帳票コマンドタイムアウト
    CONST RPT_TIMEOUT = 60
    
'使用デバイス   add sta Rev 11.1.26
	Const G_CON_IPAD   = "1"
	Const G_CON_IPHONE = "2"
%>
