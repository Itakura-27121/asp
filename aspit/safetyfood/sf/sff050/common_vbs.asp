<!-- Rev 20.7.31 common_vbs.asp -->
<%
'************************************************************************
'*  ファイル名  : common_vbs.asp
'*  機能概要    : 共通処理
'*  備考        :
'*  更新履歴    : Rev 11.7.24  新規作成 by 鈴木
'*              : Rev 12.11.13 見積作成支援対応 by 田坂
'*              : Rev 13.8.8   国分ｸﾞﾙｰﾌﾟ外表示対応 by tamura
'*              : Rev 13.9.24 項目選択ダウンロード対応 by 成尾
'*              : Rev 13.9.26  検索条件追加、画像無し商品一覧追加 by 吉村
'*              : Rev 16.9.26  No.16_037 国分商品検索画面改修 表示順に「指定コード順(該当無し表示)」追加 by 末永
'*              : Rev 16.11.16 No.16_037 国分商品検索画面改修(「品質属性２」に関して一時的に非表示にするため定数値を追加) by 藤本
'*              : Rev 17.6.8   No.17_032  国分商品情報検索改修（営業問合先）要注意仕入先画像変更 by 西野
'*              : Rev18.8.22  PBサインの区分値変更への対応漏れ修正、空白をキーワード登録しない by 鈴木
'*              : Rev 19.1.7  No.18_050 国分様商品情報検索機能改修(s-892) by 松尾み
'*              : Rev 20.7.31  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
Response.Charset = "Shift_JIS"

'■定数宣言

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True

'プログラムID
Const P_CON_PGID = "SFF050"
Const P_CON_PGID_SSO = "SFF059"

'処理モード
Const P_CON_SHORI_MODE_JYOKEN = 0	'条件入力画面表示(初期値)
Const P_CON_SHORI_MODE_MEISAI = 2	'明細画面表示
Const P_CON_SHORI_MODE_DOWNLOAD = 3	'ダウンロード

'明細区分
Const P_CON_MEISAI_KUBUN_SHOHIN       = 1	'商品一覧
Const P_CON_MEISAI_KUBUN_MAKER        = 2	'ﾒｰｶｰ一覧
Const P_CON_MEISAI_KUBUN_MAKER_KOKUBU = 3	'ﾒｰｶｰ一覧(国分)
Const P_CON_MEISAI_KUBUN_CATEGORY     = 4	'ｶﾃｺﾞﾘ一覧

'検索区分(コード)
Const P_CON_SEARCH_KUBUN_CODE_SINGLE  = 1	'値指定
Const P_CON_SEARCH_KUBUN_CODE_MULTI   = 2	'複数指定
Const P_CON_SEARCH_KUBUN_CODE_FORWARD = 3	'前方一致
Const P_CON_SEARCH_KUBUN_CODE_RANGE   = 4	'範囲指定

'検索区分(テキスト)
Const P_CON_SEARCH_KUBUN_TEXT_AND  = 1	'AND
Const P_CON_SEARCH_KUBUN_TEXT_OR   = 2	'OR
Const P_CON_SEARCH_KUBUN_TEXT_NONE = 3	'含まない

'CSV出力区分
Const P_CON_CSV_DOWNLOAD_KUBUN_SHOHIN = 1      '商品
Const P_CON_CSV_DOWNLOAD_KUBUN_ZENKOUMOKU = 3  '全項目

'コード検索複数指定可能件数
Const P_CON_MAX_JYOKEN_MULTI = 2000
'表示可能最大明細数
Const P_CON_MAX_MEISAI_COUNT = 2000
'ダウンロード可能最大商品数
Const P_CON_MAX_DOWNLOAD_COUNT = 2000
'カタログ出力可能最大商品数
Const P_CON_MAX_CATALOG_COUNT = 100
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
'国分ｸﾞﾙｰﾌﾟ
Const P_CON_KOKUBU_GROUPTYPE_GROUP    = "0"		'国分ｸﾞﾙｰﾌﾟ
Const P_CON_KOKUBU_GROUPTYPE_GROUPOUT = "1"		'国分ｸﾞﾙｰﾌﾟ外


'表示順
Const P_CON_HYOJIJUN_PRODUCT_CODE = 1           '商品コード
Const P_CON_HYOJIJUN_MAKER_NAME = 2             'ﾒｰｶｰ名
Const P_CON_HYOJIJUN_ACCESS_RANKING = 3         'アクセスランキング
Const P_CON_HYOJIJUN_UPDATE_JUN = 4             '更新順
Const P_CON_HYOJIJUN_JAN_CODE = 5               'JANコード
Const P_CON_HYOJIJUN_SHITEI_CODE = 6            '指定コード順

'画像パス(エイリアス)
Const P_CON_IMAGE_ALIAS = "../files/"

'画像パス - コマンドボタン
Const P_CON_IMG_CMD_SHOHIN              = "../sff050/images/cmd_shohin.gif"				'商品一覧
Const P_CON_IMG_CMD_MAKER               = "../sff050/images/cmd_maker.gif"				'JANﾒｰｶｰ一覧
Const P_CON_IMG_CMD_MAKER_KOKUBU        = "../sff050/images/cmd_maker_k.gif"			'ﾒｰｶｰ一覧
Const P_CON_IMG_CMD_CATEGORY            = "../sff050/images/cmd_category.gif"			'ｶﾃｺﾞﾘ一覧
Const P_CON_IMG_CMD_RESEARCH            = "../sff050/images/cmd_research.gif"			'再検索
Const P_CON_IMG_CMD_MORESEARCH          = "../sff050/images/cmd_moresearch.gif"			'さらに絞込
Const P_CON_IMG_CMD_SHOSAI              = "../sff050/images/cmd_shosai.gif"				'詳細表示
Const P_CON_IMG_CMD_CATALOG             = "../sff050/images/cmd_catalog.gif"			'エクセル出力
Const P_CON_IMG_CMD_HAN_JISSEKI         = "../sff050/images/cmd_salejisseki.gif"		'販売実績
'画像パス - 大ブロックトグルボタン
Const P_CON_IMG_LARGE_TOGGLE_OPEN       = "../sff050/images/toggle_open.gif"
Const P_CON_IMG_LARGE_TOGGLE_CLOSE      = "../sff050/images/toggle_close.gif"
'画像パス - 中ブロックトグルボタン
Const P_CON_IMG_MID_TOGGLE_KIHON_ON     = "../sff050/images/toggle_kihon_on.gif"		'基本情報(ON)
Const P_CON_IMG_MID_TOGGLE_KIHON_OFF    = "../sff050/images/toggle_kihon_off.gif"		'基本情報(OFF)
Const P_CON_IMG_MID_TOGGLE_BUNRUI_ON    = "../sff050/images/toggle_bunrui_on.gif"		'商品分類(ON)
Const P_CON_IMG_MID_TOGGLE_BUNRUI_OFF   = "../sff050/images/toggle_bunrui_off.gif"		'商品分類(OFF)
Const P_CON_IMG_MID_TOGGLE_SHOSAI_ON    = "../sff050/images/toggle_shosai_on.gif"		'商品詳細(ON)
Const P_CON_IMG_MID_TOGGLE_SHOSAI_OFF   = "../sff050/images/toggle_shosai_off.gif"		'商品詳細(OFF)
Const P_CON_IMG_MID_TOGGLE_KAIKEI_ON    = "../sff050/images/toggle_kaikeitanni_on.gif"	'会計単位情報(ON)
Const P_CON_IMG_MID_TOGGLE_KAIKEI_OFF   = "../sff050/images/toggle_kaikeitanni_off.gif"	'会計単位情報(OFF)
Const P_CON_IMG_MID_TOGGLE_SHURUI_ON    = "../sff050/images/toggle_shurui_on.gif"		'酒類情報(ON)
Const P_CON_IMG_MID_TOGGLE_SHURUI_OFF   = "../sff050/images/toggle_shurui_off.gif"		'酒類情報(OFF)
Const P_CON_IMG_MID_TOGGLE_ALLERGEN_ON  = "../sff050/images/toggle_allergen_on.gif"		'アレルゲン(ON)
Const P_CON_IMG_MID_TOGGLE_ALLERGEN_OFF = "../sff050/images/toggle_allergen_off.gif"	'アレルゲン(OFF)
Const P_CON_IMG_MID_TOGGLE_GENSAN_ON    = "../sff050/images/toggle_gensan_on.gif"		'原産地情報(ON)
Const P_CON_IMG_MID_TOGGLE_GENSAN_OFF   = "../sff050/images/toggle_gensan_off.gif"		'原産地情報(OFF)
Const P_CON_IMG_MID_TOGGLE_RICE_ON      = "../sff050/images/toggle_rice_on.gif"			'米ﾄﾚｰｻﾋﾞﾘﾃｨ(ON)
Const P_CON_IMG_MID_TOGGLE_RICE_OFF     = "../sff050/images/toggle_rice_off.gif"		'米ﾄﾚｰｻﾋﾞﾘﾃｨ(OFF)
'画像パス - ボタン
Const P_CON_IMG_BUTTON_PAGE_PREV        = "../sff050/images/btn_page_prev.gif"			'前のページ
Const P_CON_IMG_BUTTON_PAGE_NEXT        = "../sff050/images/btn_page_next.gif"			'次のページ
Const P_CON_IMG_BUTTON_PAGE_FIRST       = "../sff050/images/btn_page_prev2.gif"			'最初のページ
Const P_CON_IMG_BUTTON_PAGE_LAST        = "../sff050/images/btn_page_next2.gif"			'最後のページ

'画像パス - その他アイコン
Const P_CON_IMG_ICON_GOGLE              = "../sff050/images/icon_gogle.gif"
Const P_CON_IMG_ICON_GOGLE_MINI         = "../sff050/images/icon_gogle_mini.gif"
Const P_CON_IMG_ICON_HEADER_PAGE        = "../sff050/images/icon_header_page.gif"
Const P_CON_IMG_ICON_HEADER_SELECT      = "../sff050/images/icon_header_select.gif"

'メッセージ

Const P_CON_MSG_SHN_NOSELECT = "商品が選択されていません。商品を選択して再度実行してください"

'項目ｶﾃｺﾞﾘ特定値
Const P_CON_DATA_CATEGORY_HINSHITSU_ZOKUSEI_2 = 4    '品質属性２


Function afRegistKensakuWord(xWord)
'************************************************************************
'*  関数名		: Function afRegistKensakuWord() 
'*  機能概要	: 検索キーワード登録処理
'*  引数		: xWord ：登録対象文字列
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*  更新履歴	: Rev11.7.24 新規作成 by 鈴木
'*              : Rev18.8.22 空白をキーワード登録しない by 鈴木
'************************************************************************
	Dim xSql
	Dim xarrWord
	
On Error Resume Next
	
	afRegistKensakuWord = False
	
	'空文字の場合処理を行わない
	If Trim(xWord) = "" Then
		afRegistKensakuWord = True
		Exit Function
	End If
	
	'スペースで文字を区切る
	xWord = Replace(Trim(xWord), "　", " ")
	xarrWord = Split(xWord, " ")
	
	'区切り文字ごとに登録を実行
	For xIdx = 0 To UBound(xarrWord)
		If Trim(xarrWord(xIdx)) <> "" Then
            xSql = ""
		    xSql = xSql & "INSERT INTO L_検索履歴_検索ｷｰﾜｰﾄﾞ"
		    xSql = xSql & "     ( 検索日付"
		    xSql = xSql & "     , 利用者区分"
		    xSql = xSql & "     , 企業CD"
		    xSql = xSql & "     , ｷｰﾜｰﾄﾞ"
		    xSql = xSql & "     , ﾕｰｻﾞID"
		    xSql = xSql & "     , POSTﾕｰｻﾞID"
		    xSql = xSql & "     , SESSIONID"
		    xSql = xSql & "     , 作成日時"
		    xSql = xSql & "     )"
		    xSql = xSql & " VALUES "
		    xSql = xSql & "     ( '" & Left(cfSetDatetime(), 10) & "'"
		    xSql = xSql & "     , " & Session("wk_ComType")
		    xSql = xSql & "     , " & Session("wk_ComCd")
		    xSql = xSql & "     , '" & Trim(xarrWord(xIdx)) & "'"
		    xSql = xSql & "     , '" & Session("LogonID") & "'"
		    xSql = xSql & "     , '" & Session("SSOLogonID") & "'"
		    xSql = xSql & "     , '" & Session.SessionID & "'"
		    xSql = xSql & "     , '" & cfSetDatetime() & "'"
		    xSql = xSql & "     )"
		    'SQL実行
		    objConn.execute xSql
		    If err <> 0 Then
			    Call csOutputLogTxt(err.number, "afRegistKensakuWord(common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			    Exit Function
		    End If
        End If
	Next
	
	'正常終了
	afRegistKensakuWord = True
	
End Function

Function afRegistAccessShohin(xSessionId, xWorkDateTime)
'************************************************************************
'*  関数名		: Function afRegistAccessShohin() 
'*  機能概要	: アクセス商品の登録処理を行う
'*  引数		: xSessionId   ：セッションID
'*				: xWorkDateTime：作成日時
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*  更新履歴	: Rev11.7.24 新規作成 by 鈴木
'*              : Rev 20.7.31  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
	Dim xSql
	
On Error Resume Next
	
	afRegistAccessShohin = False
	
	xSql = ""
	xSql = xSql & "INSERT INTO L_検索履歴_商品ｱｸｾｽ"
	xSql = xSql & "     ( 検索日付"
	xSql = xSql & "     , 利用者区分"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , グループコード"
	xSql = xSql & "     , 商品区分"
	xSql = xSql & "     , JICD"
	xSql = xSql & "     , ﾕｰｻﾞID"
	xSql = xSql & "     , POSTﾕｰｻﾞID"
	xSql = xSql & "     , SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     )"
	xSql = xSql & "SELECT '" & Left(cfSetDatetime(), 10) & "'"
	xSql = xSql & "     , " & Session("wk_ComType")
	xSql = xSql & "     , " & Session("wk_ComCd")
	xSql = xSql & "     , IsNull(UM_K商品マスタ基本属性部.グループコード, '')"
	'                   ↓2：PB、9:企業PB はアクセスランキングの集計対象外(2)
	xSql = xSql & "     , CASE WHEN IsNull(UM_K商品マスタ基本属性部.PBサイン, '') = '2' THEN '2'"
	xSql = xSql & "            WHEN IsNull(UM_K商品マスタ基本属性部.PBサイン, '') = '9' THEN '2'"
	xSql = xSql & "            WHEN IsNull(UM_K商品マスタ基本属性部.PBサイン, '') <> '' THEN '1'"
	xSql = xSql & "            ELSE CASE WHEN IsNull(M_DFS商品情報_基本.[ＰＢ／ＮＢ分類コード], '') = '2' THEN '2'"
	xSql = xSql & "                      WHEN IsNull(M_DFS商品情報_基本.[ＰＢ／ＮＢ分類コード], '') = '9' THEN '2'"
	xSql = xSql & "                      ELSE '1'"
	xSql = xSql & "                  END "
	xSql = xSql & "        END "
	xSql = xSql & "     , WM_DFS検索結果.JIｺｰﾄﾞ"
	xSql = xSql & "     , '" & Session("LogonID") & "'"
	xSql = xSql & "     , '" & Session("SSOLogonID") & "'"
	xSql = xSql & "     , '" & xSessionId & "'"
	xSql = xSql & "     , '" & xWorkDateTime & "'"
	xSql = xSql & "  FROM WM_DFS検索結果 WITH(NOLOCK)"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       UM_K商品マスタ基本属性部 WITH(NOLOCK)"
	xSql = xSql & "    ON UM_K商品マスタ基本属性部.仕入先CD = " & Session("wk_ComCd")
	xSql = xSql & "   AND UM_K商品マスタ基本属性部.グループコード = WM_DFS検索結果.グループコード"
	xSql = xSql & "   AND UM_K商品マスタ基本属性部.JIコード = WM_DFS検索結果.JIｺｰﾄﾞ"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_DFS商品情報_基本"
	xSql = xSql & "    ON WM_DFS検索結果.JIｺｰﾄﾞ = M_DFS商品情報_基本.JIコード"
	xSql = xSql & " WHERE WM_DFS検索結果.SESSIONID ='" & xSessionId & "'"
	xSql = xSql & "   AND WM_DFS検索結果.作成日時 = '" & xWorkDateTime & "'"
	xSql = xSql & "   AND WM_DFS検索結果.出力順 <> 0"
	xSql = xSql & "   AND WM_DFS検索結果.JIｺｰﾄﾞ <> ''"
	xSql = xSql & "   AND NOT EXISTS ("
	xSql = xSql & "           SELECT 'X'"
	xSql = xSql & "             FROM L_検索履歴_商品ｱｸｾｽ"
	xSql = xSql & "            WHERE 検索日付 = '" & Left(cfSetDatetime(), 10) & "'"
	xSql = xSql & "              AND 利用者区分 = " & Session("wk_ComType")
	xSql = xSql & "              AND 企業CD = " & Session("wk_ComCd")
	xSql = xSql & "              AND L_検索履歴_商品ｱｸｾｽ.グループコード = IsNull(WM_DFS検索結果.グループコード, '')"
	xSql = xSql & "              AND L_検索履歴_商品ｱｸｾｽ.JICD = WM_DFS検索結果.JIｺｰﾄﾞ"
	xSql = xSql & "              AND ﾕｰｻﾞID = '" & Session("LogonID") & "'"
	xSql = xSql & "              AND POSTﾕｰｻﾞID = '" & Session("SSOLogonID") & "'"
	xSql = xSql & "              AND SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "              AND 作成日時 = '" & xWorkDateTime & "'"
	xSql = xSql & "       )"
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afRegistAccessShohin(common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Exit Function
	End If
	
	'正常終了
	afRegistAccessShohin = True
	
End Function

Function afChkMakeSqlFlg(vShiteiCodeKbn)
'************************************************************************
'*  関数名		: Function afChkMakeSqlFlg() 
'*  機能概要	: ワーク登録チェック処理
'*  引数		: vShiteiCodeKbn   ：指定コード区分（1:JANコード,2:KKコード,3:JIコード,4:メーカー商品コード）
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*              : Rev 16.9.26  No.16_037 国分商品検索画面改修 表示順に「指定コード順(該当無し表示)」追加 by 末永
'************************************************************************
    afChkMakeSqlFlg = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & " 指定順"
    Select Case vShiteiCodeKbn
    Case 1
        xSql = xSql & " FROM WM_DFS検索条件_JANコード WITH(NOLOCK)"
    Case 2
        xSql = xSql & " FROM WM_DFS検索条件_自社商品コード WITH(NOLOCK)"
    Case 3
        xSql = xSql & " FROM WM_DFS検索条件_JIコード WITH(NOLOCK)"
    Case 4
        xSql = xSql & " FROM WM_DFS検索条件_メーカープライベートコード WITH(NOLOCK)"
    End Select

    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
	Call xParameterList.AddVarchar(xstrSessionId, 20)		'SESSIONID:Varchar(20)
	Call xParameterList.AddVarchar(xstrWorkDateTime, 19)	'作成日時:Varchar(19)

	xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afChkMakeSqlFlg(common_vbs.asp)", SESSION("PROCID"), apblnConst_DebugMode)
        Case SQL_SUCCESS
            xMakeSqlFlg = True
        Case SQL_DATA_NONE
            xMakeSqlFlg = False
		Case SQL_NG
			Set xSqlControler = Nothing
			Exit Function
	End Select
	Set xParameterList = Nothing
    afChkMakeSqlFlg = True
End Function

Function afGetGroupCd(vKaikeiTanni)
'************************************************************************
'*  関数名      : Function afGetGroupCd()
'*  機能概要    : 指定会計単位のグループコードを取得
'*  引数        : vKaikeiTanni：会計単位
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*              : Rev 20.7.31  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
	afGetGroupCd = ""
	
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT グループコード"
	xSql = xSql & "  FROM UM_K会計単位マスタ WITH(NOLOCK)"
	xSql = xSql & " WHERE 仕入先CD = " & Session("wk_ComCd")
	xSql = xSql & "   AND 会計単位 = '" & vKaikeiTanni & "'"
	xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetGroupCd(common_vbs.asp)", SESSION("PROCID"), apblnConst_DebugMode)
		Case SQL_SUCCESS
			afGetGroupCd = xTempTbl(0, 0)
	End Select
	Set xParameterList = Nothing
End Function

%>
