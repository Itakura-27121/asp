<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../tmf080/const.asp"-->
<!--#INCLUDE FILE="../tmf080/default_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisaiTouroku_layer_ajax.asp
'*  機能概要    : 明細テストレイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.9.11 新規作成 by安田
'************************************************************************
	'■変数宣言
	Dim apintModeFlug				'1:登録、2:更新、3:削除

	Dim apintKamokuCd_L				'科目コード
	Dim apstrKamokuNm_L				'科目名称
	Dim apintSyukeiKubun_L			'集計区分
	Dim apintSyukeiKamoku_L			'集計科目
	Dim apintHyojiGyomu_L			'表示業務区分
	Dim apintKeihi_L				'経費区分
	Dim apintYosan_L				'予算区分
	Dim apstrHiritu_L				'比率
	Dim apintKanrihi_L				'管理費区分
	Dim apintGyoNum_L				'行番号
	
	Dim objBASP
	Dim apListTbl()
	Dim aplngLinkCode				'明細表示されている科目名
	Dim apintRcdCount
	Dim apintResult
	
	Dim apstrErr_HyoujiMeisyou		'削除前チェック時、エラーメッセージ
	
	Dim aparrMeisai_KamokuList()	'科目リスト配列
	Dim apintMeisai_KamokuListCnt	'科目リスト配列件数
	
	'POSTされた値を取得
On Error Resume Next
	Set objBASP 		= Server.CreateObject("BASP21")
	apstrLogName     	= cfRequestToCStr("strLogName")

	apintKamokuCd_L 	= cfRequestToCInt("intKamokuCd",0)
	apstrKamokuNm_L		= cfRequestToCStrWithBASP("intKamokuNm", objBASP)
	apintSyukeiKubun_L 	= cfRequestToCInt("intSyukeiKubun",0)
	apintSyukeiKamoku_L = cfRequestToCInt("intSyukeiKamoku",0)
	apintHyojiGyomu_L 	= cfRequestToCInt("intHyojiGyomu",0)
	apintKeihi_L 		= cfRequestToCInt("intKeihi",0)
	apintYosan_L 		= cfRequestToCInt("intYosan",0)
	apstrHiritu_L 		= cfRequestToCStr("strHiritu")
	apintKanrihi_L 		= cfRequestToCInt("intKanrihi",0)
	apintGyoNum_L 		= cfRequestToCInt("intGyoNum",0)
	apintModeFlug		= cfRequestToCInt("intModeFlug",0)				'モード	
	
	aplngLinkCode	 = cfRequestToCLng("LngLinkCode", 0) '初期登録…99999、リンク…科目CD
	Set objBASP = Nothing
On Error GoTo 0
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
		
	'----------------------------------------------
	'　セレクトボックス
	'----------------------------------------------	        
	Call asCreate_SelectBox
		
	'----------------------------------------------
	'　ワークテーブル・明細表示
	'----------------------------------------------	   
	Select Case apintModeFlug
	Case 0											'◆レイヤー表示◆
		If aplngLinkCode <> P_CON_NO_SELECT Then
			If Not(afLayer_Hyouji()) Then      		'レイヤー表示データ作成
		    	Call asSetErrResult()	
	    	End If
	    End If
	Case 1											'◆登録◆
		If Not(afTourok_Kousin_Check(1)) Then      	'登録・更新チェック
		    Call asSetErrResult()
	    End If
	    
	    '▼▼▼トランザクション開始▼▼▼
		objConn.BeginTrans
	    If Not(afTourokTb()) Then      				'INSERT
		    'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
		    Call asSetErrResult()	
	    End If
	    '***** ｺﾐｯﾄ *****
		objConn.CommitTrans
		'▲▲▲トランザクション終了▲▲▲
	    
	Case 2											'◆更新◆
		If Not(afTourok_Kousin_Check(2)) Then      	'登録・更新チェック
		    Call asSetErrResult()	
	    End If
	    
	    If apintSyukeiKubun_L = 0 Then
	    	If Not(afKousin_Check()) Then      		'更新前チェック
		    	Call asSetErrResult()	
	    	End If
	    End If
	    
	    '▼▼▼トランザクション開始▼▼▼
		objConn.BeginTrans
	    If Not(afUpdateTb()) Then
	    	'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans      				'UPDATE
		    Call asSetErrResult()	
	    End If
	    '***** ｺﾐｯﾄ *****
		objConn.CommitTrans
		'▲▲▲トランザクション終了▲▲▲
	
	Case 3											'◆削除◆
		If Not(afDelete_Check()) Then      			'削除前チェック
		    Call asSetErrResult()	
	    End If
	    If (apintResult = SQL_SUCCESS) Then
			If Not(afDelete_Check2()) Then      	'削除前チェック
		    	Call asSetErrResult()	
	    	End If
	    End If
	    
	    '▼▼▼トランザクション開始▼▼▼
		objConn.BeginTrans
	    If Not(afDeleteTb()) Then      				'DELETE
	    	'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
		    Call asSetErrResult()
	    End If
	    '***** ｺﾐｯﾄ *****
		objConn.CommitTrans
		'▲▲▲トランザクション終了▲▲▲
	
	End Select
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintModeFlug
	Case 1
		'登録終了
		Call asCreateHtml_CreateMessageHtml(MSG_INF001)
		Response.End
	Case 2
		'更新終了
		Call asCreateHtml_CreateMessageHtml(MSG_INF003)
		Response.End
	Case 3
		'削除終了
		Call asCreateHtml_CreateMessageHtml(MSG_INF002)
		Response.End
	Case Else
		'詳細内容表示
		Call asCreateHtml_MeisaiTest_layer()
	End Select

%>


<%
Sub asSetErrResult()
'************************************************************************
'*  関数名　　: asSetErrResult()
'*  機能概要　: エラー時の画面表示セット
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.9.11 新規作成 by安田
'************************************************************************

	Dim xMessage
	Select Case apintResult
	Case SQL_NG 'エラー発生
		Response.Clear()
		Call asCreateHtml_CreateMessageHtml(MSG_ERR001)
		Response.End
		
	'「ユーザーによりデータが削除されています。検索をやり直してください。」
	Case SQL_DATA_NONE,SQL_DATA_DEL  '検索結果無し
		Response.Clear()
		Call asCreateHtml_CreateMessageHtml(MSG_ERR002)
		Response.End
		
	'「科目コード「{XXXX}」はすでに登録済みです。」	
	Case P_CON_ERR_TOUROKU
		Response.Clear()
		Call asCreateHtml_CreateMessageHtml("科目コード「" & apintKamokuCd_L & "」はすでに登録済みです。")
		Response.End
		
	'「科目コード「{XXXX}」は集計科目のため、変更できません。」
	Case P_CON_ERR_SYUKEIKAMOKU
		Response.Clear()
		Call asCreateHtml_CreateMessageHtml("科目コード「" & apintKamokuCd_L & "」は集計科目のため、変更できません。")
		Response.End
		
	'「科目コード「{XXXX}」は「ZZZZ」で使用されているため、削除できません。」
	Case P_CON_ERR_SAKUJO_JOKEN
		Response.Clear()
		Call asCreateHtml_CreateMessageHtml("科目コード「" & apintKamokuCd_L & "」は「" & apstrErr_HyoujiMeisyou & "」で使用されているため、削除できません。")
		Response.End	

	End Select

End Sub
%>	


<%
function afTourok_Kousin_Check(xFlag)
'************************************************************************
'*  関数名      : afTourok_Kousin_Check
'*  機能概要    : 登録・更新・削除前チェック
'*  引数        : xFlug(1:登録、2:更新、3:削除)
'*  戻り値      : True:成功 False:失敗
'*  備考        : cfMkArraySearchData_Param
'*				: (SQL_NG、 SQL_DATA_NONE、 SQL_SUCCESS)
'*  更新履歴　　: Rev 13.9.11 新規作成 by安田
'************************************************************************	

	afTourok_Kousin_Check = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql

	Set xParameterList = New ParameterList
	
   '明細
   	xSql = ""
   	xSql = xSql & "SELECT "
   	xSql = xSql & "		 企業CD "
   	xSql = xSql & "FROM M_科目 "
	xSql = xSql & "WHERE M_科目.企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "AND  科目CD = ? "
	Call xParameterList.AddNumeric(apintKamokuCd_L , 4, 0)
	
	apintResult =  cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, apListTbl, "afTourok_Kousin_Check(meisaiTouroku_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	

		'登録
		If xFlag = 1 Then
			If apintResult = SQL_SUCCESS Then
				apintResult = P_CON_ERR_TOUROKU
				Set xParameterList = Nothing 
				Exit Function
			ElseIf apintResult = SQL_DATA_NONE Then
				afTourok_Kousin_Check = true
				Set xParameterList = Nothing 
				Exit Function
			End If
		'更新
		Else
			If apintResult = SQL_DATA_NONE Then
				Set xParameterList = Nothing 
				Exit Function
			ElseIf apintResult = SQL_SUCCESS Then
				afTourok_Kousin_Check = true
				Set xParameterList = Nothing 
				Exit Function
			End If
		End If
		

	Set xParameterList = Nothing    
    
End function
%>



<%
function afKousin_Check()
'************************************************************************
'*  関数名      : afKousin_Check
'*  機能概要    : 更新前チェック(集計科目存在チェック)
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        : cfMkArraySearchData_Paramの戻り値
'*				: (SQL_NG、 SQL_DATA_NONE、 SQL_SUCCESS)
'*  更新履歴　　: Rev 13.9.11 新規作成 by安田
'************************************************************************	

	afKousin_Check = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	
	Set xParameterList = New ParameterList
	
   '明細
   	xSql = ""
   	xSql = xSql & "SELECT "
   	xSql = xSql & "		 企業CD "
   	xSql = xSql & "FROM M_科目 "
	xSql = xSql & "WHERE M_科目.企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "AND  科目CD = ? "
	Call xParameterList.AddNumeric(apintKamokuCd_L , 4, 0)
	xSql = xSql & "AND  集計区分 = 1 "

	
	apintResult =  cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, apListTbl, "afKousin_Check(meisaiTouroku_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	
	If apintResult = SQL_SUCCESS Or apintResult = SQL_DATA_NONE Then
		If xListCnt > 0 Then
			apintResult = P_CON_ERR_SYUKEIKAMOKU
			Set xParameterList = Nothing 
			Exit Function
		End If
		afKousin_Check = true
	End If
	Set xParameterList = Nothing	

End function
%>


<%
function afDelete_Check()
'************************************************************************
'*  関数名      : afDelete_Check
'*  機能概要    : 削除前チェック(データ使用確認チェック)
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        : cfMkArraySearchData_Paramの戻り値
'*				: (SQL_NG、SQL_DATA_NONE、 SQL_SUCCESS)
'*  更新履歴　　: Rev 13.9.11 新規作成 by安田
'************************************************************************	

	afDelete_Check = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	
	Set xParameterList = New ParameterList
	
   '明細
   	xSql = ""
   	xSql = xSql & "SELECT "
   	xSql = xSql & "		 Key項目1 "
   	xSql = xSql & "		 ,テーブル名 "
   	xSql = xSql & "		 ,表示名称 "
   	xSql = xSql & "FROM MNT_削除条件 "
	xSql = xSql & "WHERE テーブル番号 = 1 "

	apintResult =  cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, apListTbl, "afDelete_Check(meisaiTouroku_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	
	If apintResult =  SQL_NG Then
		Set xParameterList = Nothing 
		Exit function
	End If
	Set xParameterList = Nothing 
	afDelete_Check = true

End function
%>

<%
function afDelete_Check2()
'************************************************************************
'*  関数名      : afDelete_Check2
'*  機能概要    : 削除前チェック(データ使用確認チェック)
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        : cfMkArraySearchData_Paramの戻り値
'*              : (SQL_NG、SQL_DATA_NONE、SQL_SUCCESS)
'*  更新履歴　　: Rev 13.9.11 新規作成 by安田
'************************************************************************	

	afDelete_Check2 = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	Dim xListTbl()
	Dim xIdx
	
	Set xParameterList = New ParameterList
	
	for xIdx = 0 to ubound(apListTbl, 2)
		xParameterList.Clear()
 
   		xSql = ""
   		xSql = xSql & " SELECT "
   		xSql = xSql & " 		TOP 1 * "
   		xSql = xSql & " FROM " & apListTbl(P_CON_COL_TABLE_NAME,xIdx)
		xSql = xSql & " WHERE 企業CD = ? "
			Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
		xSql = xSql & " AND " & apListTbl(P_CON_COL_KEY_KOUMOKU1,xIdx) & "= ? "
			Call xParameterList.AddNumeric(apintKamokuCd_L, 4, 0)
		
		apintResult =  cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xListTbl, "afDelete_Check2(meisaiTouroku_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
		
		If apintResult = SQL_SUCCESS Then
			apintResult = P_CON_ERR_SAKUJO_JOKEN
			apstrErr_HyoujiMeisyou = apListTbl(P_CON_COL_HYOUJI_NAME,xIdx)
			Set xParameterList = Nothing 
			Exit Function
		ElseIf apintResult = SQL_NG Then
			Set xParameterList = Nothing 
			Exit Function
		End If
	Next
	
	Set xParameterList = Nothing    
	afDelete_Check2 = true

End function
%>

<%
function afTourokTb()
'************************************************************************
'*  関数名      : afTourokuTb
'*  機能概要    : 登録処理
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        : cfExecSql_Paramの戻り値(True, False)
'*  更新履歴　　: Rev 13.9.11 新規作成 by安田
'************************************************************************	

	afTourokTb = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	Dim xstrSysDate
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
    xstrSysDate = cfSetDatetime()
    
	Set xParameterList = New ParameterList
	
   	xSql = ""
   	xSql = xSql & "INSERT INTO M_科目( "
   	xSql = xSql & "					 企業CD "
   	xSql = xSql & "					,科目CD "
   	xSql = xSql & "					,集計区分 "
   	xSql = xSql & "					,集計科目CD "
   	xSql = xSql & "					,科目名称 "
   	xSql = xSql & "					,経費区分 "
   	xSql = xSql & "					,予算区分 " 
   	xSql = xSql & "					,人件費区分 " 
   	xSql = xSql & "					,行番号 " 
   	xSql = xSql & "					,利率 " 
   	xSql = xSql & "					,表示業務区分 " 
   	xSql = xSql & "					,ユーザID " 
   	xSql = xSql & "					,更新日付) " 
   	xSql = xSql & "VALUES( "
   	xSql = xSql & "					 ? "
   		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
   	xSql = xSql & "					,? "
   		Call xParameterList.AddNumeric(apintKamokuCd_L, 4, 0)
   	xSql = xSql & "					,? "
   		Call xParameterList.AddNumeric(apintSyukeiKubun_L, 1, 0)
   	xSql = xSql & "					,? "
   	   	Call xParameterList.AddNumeric(apintSyukeiKamoku_L, 4, 0)
   	xSql = xSql & "					,? "
   	   	Call xParameterList.AddVarchar(apstrKamokuNm_L, 50)
   	xSql = xSql & "					,? "
   	   	Call xParameterList.AddNumeric(apintKeihi_L, 1, 0)
   	xSql = xSql & "					,? " 
   	   	Call xParameterList.AddNumeric(apintYosan_L, 1, 0)
   	xSql = xSql & "					,? " 
   	   	Call xParameterList.AddNumeric(apintKanrihi_L, 1, 0)
   	xSql = xSql & "					,? " 
   	   	Call xParameterList.AddNumeric(apintGyoNum_L, 2, 0)
   	xSql = xSql & "					,? " 
   	   	Call xParameterList.AddNumeric(apstrHiritu_L,5,2)
   	xSql = xSql & "					,? " 
   		Call xParameterList.AddNumeric(apintHyojiGyomu_L, 1, 0)
   	xSql = xSql & "					,? " 
   		Call xParameterList.AddVarchar(apstrLogonUserId, 8)
   	xSql = xSql & "					,?) " 
   	   	Call xParameterList.AddVarchar(xstrSysDate, 19)

	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afTourokTb(meisaiTouroku_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)) Then
		'DBアクセスエラー
		call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		Set xParameterList = Nothing   
		apintResult = SQL_NG
		exit function
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xListCnt)
	Set xParameterList = Nothing    
	afTourokTb = true

End function
%>


<%
function afUpdateTb()
'************************************************************************
'*  関数名      : afUpdateTb
'*  機能概要    : 更新処理
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        : cfExecSql_Paramの戻り値(True, False)
'*  更新履歴　　: Rev 13.9.11 新規作成 by安田
'************************************************************************	

	afUpdateTb = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	Dim xstrSysDate
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
    xstrSysDate = cfSetDatetime()
	
	Set xParameterList = New ParameterList

   	xSql = ""
   	xSql = xSql & "UPDATE M_科目 "
   	xSql = xSql & "SET "
   	xSql = xSql & "		集計区分 = ? "
   		Call xParameterList.AddNumeric(apintSyukeiKubun_L, 1, 0)
   	xSql = xSql & "		,集計科目CD = ? "
   	   	Call xParameterList.AddNumeric(apintSyukeiKamoku_L, 4, 0)
   	xSql = xSql & "		,科目名称 = ? "
   	   	Call xParameterList.AddVarchar(apstrKamokuNm_L, 50)
   	xSql = xSql & "		,経費区分 = ? "
   	   	Call xParameterList.AddNumeric(apintKeihi_L, 1, 0)
   	xSql = xSql & "		,予算区分 = ? " 
   	   	Call xParameterList.AddNumeric(apintYosan_L, 1, 0)
   	xSql = xSql & "		,人件費区分 = ? " 
   	   	Call xParameterList.AddNumeric(apintKanrihi_L, 1, 0)
   	xSql = xSql & "		,行番号 = ? " 
   	   	Call xParameterList.AddNumeric(apintGyoNum_L, 2, 0)
   	xSql = xSql & "		,利率 = ? " 
   		Call xParameterList.AddNumeric(apstrHiritu_L,5,2)
   	xSql = xSql & "		,表示業務区分 = ? " 
   		Call xParameterList.AddNumeric(apintHyojiGyomu_L, 1, 0)
   	xSql = xSql & "		,ユーザID = ? " 
   		Call xParameterList.AddVarchar(apstrLogonUserId, 8)
   	xSql = xSql & "		,更新日付 = ? " 
		Call xParameterList.AddVarchar(xstrSysDate, 19)
	xSql = xSql & "WHERE 企業CD = ? "
   		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
   	xSql = xSql & "AND 科目CD = ? "
		Call xParameterList.AddNumeric(apintKamokuCd_L, 4, 0)

	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afUpdateTb(meisaiTouroku_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)) Then
		'DBアクセスエラー
		call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		Set xParameterList = Nothing   
		apintResult = SQL_NG
		exit function
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xListCnt)
	Set xParameterList = Nothing    
    
	afUpdateTb = true

End function
%>


<%
function afDeleteTb()
'************************************************************************
'*  関数名      : afDeleteTb
'*  機能概要    : 削除処理
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        : cfExecSql_Paramの戻り値(True, False)
'*  更新履歴　　: Rev 13.9.11 新規作成 by安田
'************************************************************************	

	afDeleteTb = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	Dim xstrSysDate
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
    xstrSysDate = cfSetDatetime()
	
	Set xParameterList = New ParameterList
	
   	xSql = ""
   	xSql = xSql & "DELETE FROM M_科目 "
	xSql = xSql & "WHERE 企業CD = ? "
   		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
   	xSql = xSql & "AND 科目CD = ? "
		Call xParameterList.AddNumeric(apintKamokuCd_L, 4, 0)

	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afDeleteTb(meisaiTouroku_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)) Then
		'DBアクセスエラー
		call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		Set xParameterList = Nothing   
		apintResult = SQL_NG
		exit function
	End If

	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xListCnt)
	Set xParameterList = Nothing    
	afDeleteTb = true
End function
%>

<%
function afLayer_Hyouji()
'************************************************************************
'*  関数名      : afLayer_Hyouji()
'*  機能概要    : 明細表示
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        : cfMkArraySearchData_Param
'*				: (SQL_NG、 SQL_DATA_NONE、 SQL_SUCCESS)
'*  更新履歴　　: Rev 13.9.11 新規作成 by安田
'************************************************************************	

	afLayer_Hyouji = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	
	Set xParameterList = New ParameterList
	
   '明細
   	xSql = ""
   	xSql = xSql & "SELECT "
   	xSql = xSql & "		 科目名称 "
   	xSql = xSql & "		,集計区分 "
   	xSql = xSql & "		,集計科目CD "
   	xSql = xSql & "		,経費区分 "
   	xSql = xSql & "		,予算区分 " 
   	xSql = xSql & "		,利率 " 
   	xSql = xSql & "		,人件費区分 " 
   	xSql = xSql & "		,行番号 " 
   	xSql = xSql & "		,表示業務区分 " 
   	xSql = xSql & "FROM M_科目 "
	xSql = xSql & "WHERE M_科目.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "AND  科目CD = ? "
		Call xParameterList.AddNumeric(aplngLinkCode , 4, 0)

	apintResult =  cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, apListTbl, "afLayeri_Hyouji(meisaiTouroku_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	
	If apintResult = SQL_SUCCESS Then
		apintRcdCount = xListCnt 
		Set xParameterList = Nothing
		afLayer_Hyouji = true
		exit function
	End If
	
	Set xParameterList = Nothing
End function
%>


<%
Sub asCreateHtml_MeisaiTest_layer()
'--------------------------------------------------------
' レイヤ内HTMLを作成
'--------------------------------------------------------

%>
<div id="divSyousai" class="divSyousaiFrame" style="height:auto;">
<table class="tbl_radius tbl_shadow tbl_border" style="width:500px;">
<form name="frmChange" id="idFrmChange">
<colgroup>
	<col width="150px">
	<col width="*">
</colgroup>
	<tr>
		<td class="sub_cell_header cell_center">
			科目コード
		</td>
		<td class="sub_cell_field cell_left">
			<%If aplngLinkCode =  P_CON_NO_SELECT Then%>
				<input type="text" id="txtKamokuCd_Layer" name="txtKamokuCd_Layer" value="" maxlength="4" class="txtNum5" />
				<img name="imgCmdHissu"  alt="必須"     src="<%= G_CON_IMG_ICON_REQUIRED%>">
			<%Else%>
				<label type="text" id="txtKamokuCd_Layer" name="txtKamokuCd_Layer"><% =aplngLinkCode %></label>
			<%End If%>
		</td>
	</tr>
	<tr>
		<td class="sub_cell_header cell_center">
			科目名称
		</td>
		<td class="sub_cell_field cell_left">
			<%If aplngLinkCode =  P_CON_NO_SELECT Then%>
				<input type="text" id="txtKamokuNm_Layer" name="txtKamokuNm_Layer" 
				 value="" maxlength="20" style="width:180px;" />
				<img name="imgCmdHissu"  alt="必須"     src="<%= G_CON_IMG_ICON_REQUIRED%>">
			<%Else%>
				<input type="text" id="txtKamokuNm_Layer" name="txtKamokuNm_Layer" 
				 value="<%= apListTbl(P_CON_COL_KAMOKU_Nm_L,0)%>" maxlength="20" style="width:180px;" />
				<img name="imgCmdHissu"  alt="必須"     src="<%= G_CON_IMG_ICON_REQUIRED%>">
			<%End If%>
		</td>
	</tr>
	<tr>
		<td class="sub_cell_header cell_center">
<!--
			<span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this,'Kamoku_TotalKubun')">
-->
				集計区分
<!--
			</span>
-->
		</td>
		<td class="sub_cell_field cell_left">
			<%If aplngLinkCode =  P_CON_NO_SELECT Then%>	
				<input type="checkbox" id="chkSyukeiKubun_Layer" class="chkSyukei_Layer_Flg" value="checked"/>
			<%Else%>
				<input type="checkbox" id="chkSyukeiKubun_Layer" class="chkSyukei_Layer_Flg" 
				  <% = cfCompareToChecked(apListTbl( P_CON_COL_SYUKEI_KUBUN_L,0), 1) %> />
			<%End If%>
			<label for="chkSyukeiKubun_Layer">集計科目</label>
		</td>
	</tr>
	<tr>
		<td class="sub_cell_header cell_center">
<!--
			<span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this,'Kamoku_TotalKamoku')">
-->
				集計科目
<!--
			</span>
-->
		</td>
		<td class="sub_cell_field cell_left">
			<select id="selSyukeiKamoku_Layer" name="selSyukeiKamoku_Layer" style="width:180px">
			<%If aplngLinkCode =  P_CON_NO_SELECT Then%>
				<%Call csMakeTblList3(aparrMeisai_KamokuList, apintMeisai_KamokuListCnt, 0, 1, 0, 0 ,"" )%>
			<%Else%>
				<%Call csMakeTblList3(aparrMeisai_KamokuList, apintMeisai_KamokuListCnt, 0, 1,apListTbl( P_CON_COL_SYUKEI_KAMOKU_CD_L,0) , 0 ,"" )%>
			<%End If%>
			</select>
		</td>
	</tr>
	<tr>
		<td class="sub_cell_header cell_center">
			<span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this,'Kamoku_HyoujiGyoumuKubun')">
				表示業務区分
			</span>
		</td>
		<td class="sub_cell_field cell_left">
			<%If aplngLinkCode =  P_CON_NO_SELECT Then%>
				<input type="radio" value="1" name="rdoHyojiGyomu_Layer" id="rdoHyojiGyomu_Layer_1">
				<label for="rdoHyojiGyomu_Layer_1">発注・仕入・在庫管理以外で使用</label>
				<input type="radio" value="0" name="rdoHyojiGyomu_Layer" id="rdoHyojiGyomu_Layer_0" checked>
				<label for="rdoHyojiGyomu_Layer_0">全てで使用</label>
			<%Else%>
				<input type="radio" value="1" name="rdoHyojiGyomu_Layer" id="rdoHyojiGyomu_Layer_1" 
					<% = cfCompareToChecked(apListTbl( P_CON_COL_HYOJI_KAMOKU_KUBUN_L,0), 1) %>>
				<label for="rdoHyojiGyomu_Layer_1">発注・仕入・在庫管理以外で使用</label>
				<input type="radio" value="0" name="rdoHyojiGyomu_Layer" id="rdoHyojiGyomu_Layer_0" 
					<% = cfCompareToChecked(apListTbl( P_CON_COL_HYOJI_KAMOKU_KUBUN_L,0), 0) %>>
				<label for="rdoHyojiGyomu_Layer_0">全てで使用</label>
			<%End If%>
		</td>
	</tr>
	<tr>
		<td class="sub_cell_header cell_center">
<!--
			<span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this,'Kamoku_KeihiKubun')">
-->
				経費区分
<!--
			</span>
-->
		</td>
		<td class="sub_cell_field cell_left">
			<%If aplngLinkCode =  P_CON_NO_SELECT Then%>
				<input type="radio" value="0" name="rdoKeihi_Layer" id="rdoKeihi_Layer_0" checked>
				<label for="rdoKeihi_Layer_0">仕入科目</label>
				<input type="radio" value="1" name="rdoKeihi_Layer" id="rdoKeihi_Layer_1">
				<label for="rdoKeihi_Layer_1">経費科目</label>
				<input type="radio" value="2" name="rdoKeihi_Layer" id="rdoKeihi_Layer_2">
				<label for="rdoKeihi_Layer_2">原価科目</label>
			<%Else%>
				<input type="radio" value="0" name="rdoKeihi_Layer" id="rdoKeihi_Layer_0" 
					<% = cfCompareToChecked(apListTbl( P_CON_COL_KEIHI_KUBUN_L,0), 0) %>>
				<label for="rdoKeihi_Layer_0">仕入科目</label>
				<input type="radio" value="1" name="rdoKeihi_Layer" id="rdoKeihi_Layer_1" 
					<% = cfCompareToChecked(apListTbl( P_CON_COL_KEIHI_KUBUN_L,0), 1) %>>
				<label for="rdoKeihi_Layer_1">経費科目</label>
				<input type="radio" value="2" name="rdoKeihi_Layer" id="rdoKeihi_Layer_2" 
					<% = cfCompareToChecked(apListTbl( P_CON_COL_KEIHI_KUBUN_L,0), 2) %>>
				<label for="rdoKeihi_Layer_2">原価科目</label>
			<%End If%>
		</td>
	</tr>
	<tr>
		<td class="sub_cell_header cell_center">
<!--
			<span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this,'Kamoku_YosanKubun')">
-->
				予算区分
<!--
			</span>
-->
		</td>
		<td class="sub_cell_field cell_left">
			<%If aplngLinkCode =  P_CON_NO_SELECT Then%>
				<select id="selYosan_Layer" name="selYosan_Layer" class="selNum10">
				<option value="1">固定</option>
				<option value="2">比率</option>
				<option value="3">入力</option>
				</select>
			<%Else%>
				<select id="selYosan_Layer" name="selYosan_Layer" class="selNum10">
				<option value="1" <% =cfCompareToSelected(apListTbl( P_CON_COL_YOSAN_KUBUN_L,0), 1) %>>固定</option>
				<option value="2" <% =cfCompareToSelected(apListTbl( P_CON_COL_YOSAN_KUBUN_L,0), 2) %>>比率</option>
				<option value="3" <% =cfCompareToSelected(apListTbl( P_CON_COL_YOSAN_KUBUN_L,0), 3) %>>入力</option>
				</select>
			<%End If%>
		</td>
	</tr>
	<tr>
		<td class="sub_cell_header cell_center">
<!--
			<span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this,'Kamoku_Hiritu')">
-->
				比率
<!--
			</span>
-->
		</td>
		<td class="sub_cell_field cell_left">
			<%If aplngLinkCode =  P_CON_NO_SELECT Then%>
				<input type="text" id="txtHiritu_Layer" name="txtHiritu_Layer" value="0" maxlength="6" class="txtNum6" />	％
			<%Else%>
				<input type="text" id="txtHiritu_Layer" name="txtHiritu_Layer" value="<%= apListTbl(P_CON_COL_RIRITU_L,0)%>" maxlength="6" class="txtNum6" />	％
			<%End If%>
		</td>
	</tr>
	<tr>
		<td class="sub_cell_header cell_center">
<!--
			<span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this,'Kamoku_KanrihiKubun')">
-->
				管理費区分
<!--
			</span>
-->
		</td>
		<td class="sub_cell_field cell_left">
			<%If aplngLinkCode =  P_CON_NO_SELECT Then%>
				<select id="selKanrihi_Layer" name="selKanrihi_Layer" class="selNum10">
				<option value="0">販売管理費</option>
				<option value="1">人件費</option>
				</select>
			<%Else%>
				<select id="selKanrihi_Layer" name="selKanrihi_Layer" class="selNum10">
				<option value="0" <% =cfCompareToSelected(apListTbl( P_CON_COL_JINKENHI_KUBUN_L,0), 0) %>>販売管理費</option>
				<option value="1" <% =cfCompareToSelected(apListTbl( P_CON_COL_JINKENHI_KUBUN_L,0), 1) %>>人件費</option>
				</select>
			<%End If%>
		</td>
	</tr>
	<tr>
		<td class="sub_cell_header cell_center">
<!--
			<span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this,'Kamoku_GyoNumber')">
-->
				行番号
<!--
			</span>
-->
		</td>
		<td class="sub_cell_field cell_left">
			<%If aplngLinkCode =  P_CON_NO_SELECT Then%>
				<input type="text" id="txtGyoNum_Layer" name="txtGyoNum_Layer" value="" maxlength="2" class="txtNum3" />&nbsp;(1～99まで)&nbsp;※損益計算書の出力順
			<%Else%>
				<input type="text" id="txtGyoNum_Layer" name="txtGyoNum_Layer" value="<%= apListTbl(P_CON_COL_GYO_NO_L,0)%>" maxlength="2" class="txtNum3" />&nbsp;(1～99まで)&nbsp;※損益計算書の出力順
			<%End If%>
		</td>
	</tr>
</form>
</table>
	<%If aplngLinkCode =  P_CON_NO_SELECT Then%>
			<img class="img_right img_button" name="imgCmdTouroku"  id="imgCmdTouroku" alt="登録"     src="<%= G_CON_IMG_BTN_SUB_INSERT%>">
	<%Else%>
			<img class="img_right img_button" name="imgCmdUudate"  alt="更新"     src="<%= G_CON_IMG_BTN_SUB_UPDATE%>">
		<img class="img_right img_button" name="imgCmdDelete"  alt="削除"     src="<%= G_CON_IMG_BTN_SUB_DELETE%>">
	<%End If%>
	
</div>
<%
End Sub
%>


<%
Sub asCreate_SelectBox()
'************************************************************************
'*  関数名      : Sub asCreate_SelectBox() 
'*  機能概要    : セレクトボックス用データの取得
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.9.11 新規作成 by安田
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xParameterList
	
	Set xParameterList = New ParameterList

	'--------------------------------------------------
	'　科目セレクトデータの取得
	'--------------------------------------------------
	xSql = ""
	xSql = "SELECT "
	xSql = xSql & "  M_科目.科目CD "
	xSql = xSql & " ,M_科目.科目名称 "
	xSql = xSql & "  FROM M_科目 "
	xSql = xSql & " WHERE M_科目.企業CD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "   AND 集計区分 = 1 "
	If aplngLinkCode <>  P_CON_NO_SELECT Then
	xSql = xSql & "   AND 科目CD <> ? "
	Call xParameterList.AddNumeric(aplngLinkCode , 4, 0)
	End If

	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintMeisai_KamokuListCnt, aparrMeisai_KamokuList,"（asCreate_SelectBox(meisaiTouroku_layer_ajax.asp)）",SESSION("PROCID"),apblnConst_DebugMode)
		case SQL_NG
			Call asCreateHtml_CreateMessageHtml(MSG_ERR001)
			Set xParameterList = Nothing
			Response.End
			Exit Sub
	End Select
	
	Set xParameterList = Nothing
End Sub
%>
