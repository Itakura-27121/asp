<!-- Rev12.11.6 common_vbs.asp -->
<!--#INCLUDE FILE="../sff230/common_vbs_sff230.asp"-->
<%
Response.Charset = "Shift_JIS"

'■定数宣言

'プログラムID
Const P_CON_PGID = "SFF230"

'処理モード
Const P_CON_SHORI_MODE_JYOKEN   = 0	'条件入力画面表示(初期値)
Const P_CON_SHORI_MODE_MEISAI   = 2	'明細画面表示
Const P_CON_SHORI_MODE_DOWNLOAD = 3	'ダウンロード


'●●各種定数●●●●●

'アクセスランキングに加味する日数
Const P_CON_ACCESS_RANKING_SPAN = 60
'バッチ処理チェック間隔(msec)
Const P_CON_BATCH_CHECK_RANGE = 3000
'バッチ処理チェック回数
Const P_CON_BATCH_CHECK_COUNT = 40
'DBタイムアウト(sec)
Const P_CON_DB_COMMAND_TIMEOUT = 120
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000


'●●画像●●●●●

'画像パス(エイリアス)
Const P_CON_IMAGE_ALIAS = "../files/"

'画像パス - コマンドボタン
Const P_CON_IMG_CMD_SHOW_MITUMORI     = "../sff230/images/cmd_mitumori.gif"			'見積一覧
Const P_CON_IMG_CMD_SHOW_SHOHIN       = "../sff230/images/cmd_shohin.gif"			'商品一覧
Const P_CON_IMG_CMD_RESEARCH          = "../sff230/images/cmd_research.gif"			'再検索
Const P_CON_IMG_CMD_MORESEARCH        = "../sff230/images/cmd_moresearch.gif"		'さらに検索
Const P_CON_IMG_CMD_CSV_EXCEL_DL      = "../sff230/images/cmd_CsvExcelDownload.gif"	'CSV編集エクセルDL
'画像パス - 大ブロックトグルボタン
Const P_CON_IMG_LARGE_TOGGLE_OPEN     = "../sff230/images/toggle_open.gif"
Const P_CON_IMG_LARGE_TOGGLE_CLOSE    = "../sff230/images/toggle_close.gif"
'画像パス - 中ブロックトグルボタン
Const P_CON_IMG_MID_TOGGLE_HEADER_ON  = "../sff230/images/toggle_header_on.gif"		'ヘッダー情報(ON)
Const P_CON_IMG_MID_TOGGLE_HEADER_OFF = "../sff230/images/toggle_header_off.gif"	'ヘッダー情報(OFF)
Const P_CON_IMG_MID_TOGGLE_MEISAI_ON  = "../sff230/images/toggle_meisai_on.gif"		'明細情報(ON)
Const P_CON_IMG_MID_TOGGLE_MEISAI_OFF = "../sff230/images/toggle_meisai_off.gif"	'明細情報(OFF)
'画像パス - ボタン
Const P_CON_IMG_BUTTON_PAGE_PREV      = "../sff230/images/btn_page_prev.gif"		'前のページ
Const P_CON_IMG_BUTTON_PAGE_NEXT      = "../sff230/images/btn_page_next.gif"		'次のページ
Const P_CON_IMG_BUTTON_PAGE_FIRST     = "../sff230/images/btn_page_prev2.gif"		'最初のページ
Const P_CON_IMG_BUTTON_PAGE_LAST      = "../sff230/images/btn_page_next2.gif"		'最後のページ

'画像パス - その他アイコン
Const P_CON_IMG_ICON_GOGLE            = "../sff230/images/icon_gogle.gif"
Const P_CON_IMG_ICON_GOGLE_MINI       = "../sff230/images/icon_gogle_mini.gif"
Const P_CON_IMG_ICON_HEADER_PAGE      = "../sff230/images/icon_header_page.gif"
Const P_CON_IMG_ICON_HEADER_SELECT    = "../sff230/images/icon_header_select.gif"
Const P_CON_IMG_ICON_SAIYOU           = "../sff230/images/icon_saiyou.gif"
Const P_CON_IMG_ICON_FUSAIYOU         = "../sff230/images/icon_fusaiyou.gif"

'メッセージ
Const P_CON_MSG_MIT_NOSELECT     = "見積書が選択されていません。見積書を選択して再度実行してください。"
Const P_CON_MSG_UPLOAD_DATA_NONE = "アップロード対象データが存在しません。"
%>
