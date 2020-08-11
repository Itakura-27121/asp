<!-- Rev 20.7.23 common_vbs.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名  : common_vbs.asp
'*  機能概要    : 
'*  備考        : 更新履歴コメント部追記（Rev 20.7.23）
'*  更新履歴    : Rev 20.7.23  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
'■定数宣言
'プログラムID
Const P_CON_PGID = "SFF010"
Const P_CON_PGID_SSO = "SFF059"
'タイトル
Const P_CON_TITLE_SFF010 = "商品情報詳細"
'画像パス(エイリアス)
Const P_CON_IMAGE_ALIAS = "../files/"
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 10000
'バッチ処理チェック間隔(msec)
Const P_CON_BATCH_CHECK_RANGE = 3000
'表示可能最大明細数
Const P_CON_MAX_MEISAI_COUNT = 2000
'ダウンロード可能最大商品数
Const P_CON_MAX_DOWNLOAD_COUNT = 2000
'カタログ出力可能最大商品数
Const P_CON_MAX_CATALOG_COUNT = 100
'処理モード
Const P_CON_SHORI_MODE_JYOKEN = 0	'条件入力画面表示(初期値)
Const P_CON_SHORI_MODE_MEISAI = 2	'明細画面表示
Const P_CON_SHORI_MODE_DOWNLOAD = 3	'ダウンロード
'明細区分
Const P_CON_MEISAI_KUBUN_SHOHIN       = 1	'商品一覧
Const P_CON_MEISAI_KUBUN_MAKER        = 2	'ﾒｰｶｰ一覧
Const P_CON_MEISAI_KUBUN_MAKER_KOKUBU = 3	'ﾒｰｶｰ一覧(国分)
Const P_CON_MEISAI_KUBUN_CATEGORY     = 4	'ｶﾃｺﾞﾘ一覧
'国分ｸﾞﾙｰﾌﾟ
Const P_CON_KOKUBU_GROUPTYPE_GROUP    = "0"		'国分ｸﾞﾙｰﾌﾟ
Const P_CON_KOKUBU_GROUPTYPE_GROUPOUT = "1"		'国分ｸﾞﾙｰﾌﾟ外
'CSV出力区分
Const P_CON_CSV_DOWNLOAD_KUBUN_SHOHIN = 1      '商品
Const P_CON_CSV_DOWNLOAD_KUBUN_ZENKOUMOKU = 3  '全項目
'画像パス - 大ブロックトグルボタン
Const P_CON_IMG_LARGE_TOGGLE_OPEN       = "../sff050/images/toggle_open.gif"
Const P_CON_IMG_LARGE_TOGGLE_CLOSE      = "../sff050/images/toggle_close.gif"

'■変数宣言
'タイトル
Dim apTitle

%>

<%
Sub asRegistAccessShohin()
'************************************************************************
'*  関数名		: Sub asRegistAccessShohin() 
'*  機能概要	: アクセス商品の登録処理を行う
'*  引数		: なし
'*  戻り値		: なし
'*  備考		: 
'*  更新履歴	: Rev11.10.11 新規作成 by 土井
'************************************************************************
	Dim xSearchDate		'検索日付
	Dim xJICode			'JIコード
	Dim xPBNB			'商品区分
	Dim xIndex
		
	'変数に値をセット
	xSearchDate = Left(cfSetDatetime(), 10)
	
	'表示データ分、登録処理を行う
	For xIndex = 0 to apWork_RecordCnt -1

		'JIコードセット
		If agstrJICode <> "0" Then
			xJICode = agstrJICode
		Else
			xJICode = apWork_RecordTbl(0, xIndex)
		End If
		
		'商品区分取得
		xPBNB = afGetPBNBKubun(xJICode)
		
		'アクセス情報の登録(DELETE→INSERT) ※エラーは無視
		Call afDelToInsertAccessShohin(xSearchDate, agstrDefault_WorkDateTime, xJICode, xPBNB)
		
	Next
	
End Sub
%>

<%
Function afGetPBNBKubun(xJICode)
'************************************************************************
'*  関数名		: Function afGetPBNBKubun() 
'*  機能概要	: アクセス商品の登録処理を行う
'*  引数		: xJICode：JIコード
'*  戻り値		: 商品区分(0:データ無し　1:PB以外⇒集計対象　2:PB⇒アクセスランキング集計対象外)
'*  備考		: 
'*  更新履歴	: Rev11.10.11 新規作成 by 土井
'*              : Rev18.8.22  PBサインの区分値変更への対応漏れ修正 by 鈴木
'*              : Rev20.7.23  グループコードを条件に追加 by 鈴木
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	
	'初期値セット
	afGetPBNBKubun = "0"
	
	'-------------------------------------------------------------------
	' 国分用テーブルから優先して検索
	'-------------------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT IsNull(PBサイン,'')"
	xSql = xSql & "  FROM UM_K商品マスタ基本属性部"
	xSql = xSql & " WHERE 仕入先CD = " & CLng(Session("Wk_ComCd"))
	xSql = xSql & "   AND グループコード = '" & agstrGroupCd & "'"
	xSql = xSql & "   AND JIコード = '" & xJICode & "'"
	'SQL実行
	Select Case cfMkArraySearchDataSecond(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			'ログを出力して次の処理へ
			Call csOutputLogTxt(err.number, "afGetPBNBKubun(common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Case SQL_DATA_NONE
			'次の処理へ
		Case Else
			If (xTempTbl(0, 0) = "2") Or (xTempTbl(0, 0) = "9") Then
                '2：PB、9:企業PBは集計対象外
                afGetPBNBKubun = "2"
			Else
                'それ以外は集計対象
				afGetPBNBKubun = "1"	'NB
			End If
			Exit Function
	End Select

	'-------------------------------------------------------------------
	' DFS用テーブルから検索
	'-------------------------------------------------------------------
	xSql = ""
	xSql = xSql & " SELECT IsNull([ＰＢ／ＮＢ分類コード],'') FROM M_DFS商品情報_基本"
	xSql = xSql & " WHERE JIコード = '" & xJICode & "'"
	'SQL実行
	Select Case cfMkArraySearchDataSecond(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetPBNBKubun(common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Case SQL_DATA_NONE
		Case Else
			If (xTempTbl(0, 0) = "2") Or (xTempTbl(0, 0) = "9") Then
                '2：PB、9:企業PBは集計対象外
				afGetPBNBKubun = "2"
			Else
                'それ以外は集計対象
				afGetPBNBKubun = "1"
			End If
	End Select

End Function
%>


<%
Function afDelToInsertAccessShohin(xSearchDate, xWorkDateTime, xJICode, xPBNB)
'************************************************************************
'*  関数名		: Function afDelToInsertAccessShohin() 
'*  機能概要	: アクセス商品の登録処理を行う
'*  引数		: xSearchDate　：検索日付
'*				: xWorkDateTime：作成日時
'*  			: xJICode　　　：JIコード
'*  			: xPBNB　　　　：商品区分
'*  戻り値		: なし
'*  備考		: 
'*  更新履歴	: Rev11.10.11 新規作成 by 土井
'*              : Rev20.7.23  グループコードを条件に追加 by 鈴木
'************************************************************************
	Dim xSql

On Error Resume Next
	
	afDelToInsertAccessShohin = False
	
	
	'--------------------------------------------------------------------
	' トランザクション処理（Delete→Insert）
	'--------------------------------------------------------------------
	objConn.BeginTrans

	'DELETE処理
	xSql = ""
	xSql = xSql & " DELETE FROM L_検索履歴_商品ｱｸｾｽ"
	xSql = xSql & "  WHERE 検索日付   = '" & xSearchDate & "'"
	xSql = xSql & "	   AND 利用者区分 = " & CInt(Session("Wk_ComType"))
	xSql = xSql & "	   AND 企業CD     = " & CLng(Session("Wk_ComCd"))
	xSql = xSql & "	   AND グループコード   = '" & agstrGroupCd & "'"
	xSql = xSql & "	   AND 商品区分   = '" & xPBNB & "'"
	xSql = xSql & "	   AND JICD       = '" & xJICode & "'"
	xSql = xSql & "	   AND ﾕｰｻﾞID     = '" & CStr(Session("LogonID")) & "'"
	xSql = xSql & "	   AND POSTﾕｰｻﾞID = '" & CStr(Session("SSOLogonID")) & "'"
	xSql = xSql & "	   AND SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "	   AND 作成日時 = '" & xWorkDateTime & "'"
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
		'ロールバック
	    objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afDelToInsertAccessShohin(common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Exit Function
	End If
	
	'INSERT処理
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
	xSql = xSql & " VALUES ("
	xSql = xSql & "		'" & xSearchDate & "'"
	xSql = xSql & ",	" & CInt(Session("Wk_ComType"))
	xSql = xSql & ",	" & CLng(Session("Wk_ComCd"))
	xSql = xSql & ",	'" & agstrGroupCd & "'"
	xSql = xSql & ",	'" & xPBNB & "'"
	xSql = xSql & ",	'" & xJICode & "'"
	xSql = xSql & ",	'" & CStr(Session("LogonID")) & "'"
	xSql = xSql & ",	'" & CStr(Session("SSOLogonID")) & "'"
	xSql = xSql & ",	'" & Session.SessionID & "'"
	xSql = xSql & ",	'" & xWorkDateTime & "'"
	xSql = xSql & "     )"
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
		'ロールバック
	    objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afDelToInsertAccessShohin(common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Exit Function
	End If

	'コミット
	objConn.CommitTrans

	afDelToInsertAccessShohin = True
		
End Function
%>


<%
Sub asCreateWorkData()
'************************************************************************
'*  関数名		: Sub asCreateWorkData() 
'*  機能概要	: WS_DFS検索結果の登録処理を行う
'*  引数		: なし
'*  戻り値		: なし
'*  備考		: 
'*  更新履歴	: Rev11.10.11 新規作成 by 土井
'*              : Rev20.7.23  会計単位、グループコードをセット by 鈴木
'************************************************************************
	Dim xSql
	
	'変数にセット
	agstrSessionID = Session.SessionID

	xSql = ""
	xSql = xSql & "INSERT INTO WM_DFS検索結果"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , JIコード"
	xSql = xSql & "     , JANメーカーコード"
	xSql = xSql & "     , メーカーコード"
	xSql = xSql & "     , カテゴリーコード_大"
	xSql = xSql & "     , カテゴリーコード_中"
	xSql = xSql & "     , カテゴリーコード_小"
	xSql = xSql & "     , 会計単位"
	xSql = xSql & "     , グループコード"
	xSql = xSql & "     , 選択ﾌﾗｸﾞ"
	xSql = xSql & "     , 件数"
	xSql = xSql & "     , 表示順"
	xSql = xSql & "     , 出力順"
	xSql = xSql & ") VALUES ("
	xSql = xSql & "       '" & agstrSessionID & "'"
	xSql = xSql & "     , '" & agstrDefault_WorkDateTime & "'"
	xSql = xSql & "     , '" & agstrJICode & "'"
	xSql = xSql & "     , '0'"
	xSql = xSql & "     , '0'"
	xSql = xSql & "     , '0'"
	xSql = xSql & "     , '0'"
	xSql = xSql & "     , '0'"
	xSql = xSql & "     , '" & agstrKaikeiUnit & "'"
	xSql = xSql & "     , '" & agstrGroupCd & "'"
	xSql = xSql & "     , 1"
	xSql = xSql & "     , 1"
	xSql = xSql & "     , 1"
	xSql = xSql & "     , 1"
	xSql = xSql & ")"
	
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "asCreateWorkData(common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Exit Sub
	End If
	
End Sub
%>

<%
Sub asUpdateWorkData()
'************************************************************************
'*  関数名		: Sub asUpdateWorkData() 
'*  機能概要	: WS_DFS検索結果の更新処理を行う
'*  引数		: なし
'*  戻り値		: なし
'*  備考		: 
'*  更新履歴	: Rev11.10.11 新規作成 by 土井
'************************************************************************
	Dim xCount
	Dim xSql
	
	xSql = ""
	xSql = xSql & " UPDATE WM_DFS検索結果 SET"
	xSql = xSql & " 出力順 = 1"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "	  AND 作成日時  = '" & agstrDefault_WorkDateTime & "'"
	xSql = xSql & "   AND JIコード  = '" & agstrJICode & "'"
	
	'SQL実行
	objConn.execute xSql, xCount
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "asUpdateWorkData(common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Exit Sub
	End If
	
	'調査用ログ
	Call csPutActionLog("debug_action_sql_asp", "調査ログ", "[" & Session.SessionID & "]【SQL】" & xSql, SESSION("PROCID"), "S", Session("wk_ComCD"))
	Call csPutActionLog("debug_action_sql_asp", "調査ログ", "[" & Session.SessionID & "]更新対象：" & xCount & "件", SESSION("PROCID"), "S", Session("wk_ComCD"))
	
End Sub
%>

<%
Sub asUpdateWorkData2()
'************************************************************************
'*  関数名		: Sub asUpdateWorkData2() 
'*  機能概要	: WS_DFS検索結果の更新処理を行う(出力順を更新)
'*  引数		: なし
'*  戻り値		: なし
'*  備考		: 
'*  更新履歴	: Rev11.10.11 新規作成 by 土井
'************************************************************************
	Dim xCount
	Dim xSql
	
	xSql = ""
	xSql = xSql & " UPDATE WM_DFS検索結果 SET"
	xSql = xSql & " 出力順 = 0"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "	  AND 作成日時  = '" & agstrDefault_WorkDateTime & "'"
	xSql = xSql & "   AND 選択ﾌﾗｸﾞ  = 0"
	xSql = xSql & "   AND 出力順	<> 0"	
	'SQL実行
	objConn.execute xSql, xCount
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "asUpdateWorkData2(common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Exit Sub
	End If
	
	'調査用ログ
	Call csPutActionLog("debug_action_sql_asp", "調査ログ", "[" & Session.SessionID & "]【SQL】" & xSql, SESSION("PROCID"), "S", Session("wk_ComCD"))
	Call csPutActionLog("debug_action_sql_asp", "調査ログ", "[" & Session.SessionID & "]更新対象：" & xCount & "件", SESSION("PROCID"), "S", Session("wk_ComCD"))
	
	xSql = ""
	xSql = xSql & " UPDATE WM_DFS検索結果 SET"
	xSql = xSql & " 出力順 = 表示順"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "	  AND 作成日時  = '" & agstrDefault_WorkDateTime & "'"
	xSql = xSql & "   AND 選択ﾌﾗｸﾞ  = 1"
	xSql = xSql & "   AND 表示順	<> 0"
	'SQL実行
	objConn.execute xSql, xCount
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "asUpdateWorkData2(common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Exit Sub
	End If
	
	'調査用ログ
	Call csPutActionLog("debug_action_sql_asp", "調査ログ", "[" & Session.SessionID & "]【SQL】" & xSql, SESSION("PROCID"), "S", Session("wk_ComCD"))
	Call csPutActionLog("debug_action_sql_asp", "調査ログ", "[" & Session.SessionID & "]更新対象：" & xCount & "件", SESSION("PROCID"), "S", Session("wk_ComCD"))
	
End Sub
%>


<%
Function afGetUserKaikeiUnit()
'************************************************************************
'*  関数名		: Function afGetUserKaikeiUnit() 
'*  機能概要	: ユーザの所属会計単位を取得
'*  引数		: 無し
'*  戻り値		: 会計単位
'*  備考		: 
'*  更新履歴	: Rev 20.7.23  新規作成 by 鈴木
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	
	'初期値セット
	afGetUserKaikeiUnit = ""
	
	'-------------------------------------------------------------------
	' 国分用テーブルから優先して検索
	'-------------------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT IsNull(会計単位, '')"
	xSql = xSql & "  FROM UM_Kユーザーマスタ WITH(NOLOCK)"
	xSql = xSql & " WHERE 仕入先CD = " & CLng(Session("Wk_ComCd"))
	xSql = xSql & "   AND ユーザーID = '" & CStr(Session("SSOLogonID")) & "'"
	'SQL実行
	Select Case cfMkArraySearchDataSecond(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetUserKaikeiUnit(common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Case SQL_DATA_NONE
			'管理者ログオンの場合など、SSOしていない場合は取得できない
		Case Else
			afGetUserKaikeiUnit = Trim(CStr(xTempTbl(0, 0)))
	End Select

End Function
%>


<%
Function afGetGroupCd()
'************************************************************************
'*  関数名		: Function afGetGroupCd() 
'*  機能概要	: 会計単位のグループコードを取得
'*  引数		: 無し
'*  戻り値		: 会計単位
'*  備考		: 
'*  更新履歴	: Rev 20.7.23  新規作成 by 鈴木
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	
	'初期値セット
	afGetGroupCd = ""
	
	xSql = ""
	xSql = xSql & "SELECT グループコード"
	xSql = xSql & "  FROM UM_K会計単位マスタ "
	xSql = xSql & " WHERE 仕入先CD = " & CLng(Session("Wk_ComCd"))
	xSql = xSql & "   AND 会計単位 = '" & agstrKaikeiUnit & "'"
	'SQL実行
	Select Case cfMkArraySearchDataSecond(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetGroupCd(common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Case SQL_DATA_NONE
		Case Else
			afGetGroupCd = Trim(CStr(xTempTbl(0, 0)))
	End Select

End Function
%>


