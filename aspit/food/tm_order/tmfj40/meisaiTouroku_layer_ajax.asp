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
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../tmfj40/const.asp"-->
<!--#INCLUDE FILE="../tmfj40/default_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisaiTouroku_layer_ajax.asp
'*  機能概要    : 明細テストレイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by安田
'*              : Rev 21.12.6  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No36 by 吉村
'************************************************************************
	'■変数宣言
	Dim objBASP
	Dim apintModeFlug				'1:登録、2:更新、3:削除
	Dim aplngHaisouPatternCd		'入力された配送パターンコード
	Dim apstrHaisouPatternName		'入力された配送パターン名称
	Dim aplngLinkCode				'リンク押下時、登録・更新・削除時配送パターンCD
	Dim apstrLinkName				'リンク押下時、登録・更新・削除時配送パターン名称
	Dim apintResult
	Dim apHaisouSetteiFlag			'配送設定(0:存在しない、1:存在する)
	
	'POSTされた値を取得
	On Error Resume Next
		Set objBASP 		= Server.CreateObject("BASP21")
		apstrLogName     	= cfRequestToCStr("strLogName")
		aplngLinkCode		= cfRequestToCLng("lngLinkCode", 0) '初期登録:99999、リンク:配送パターンCD
		apstrLinkName		= cfRequestToCStrWithBASP("strLinkName", objBASP)	'配送パターン名称
		apintModeFlug		= cfRequestToCInt("intModeFlug",0)	 'モード(0:レイヤー表示、1:登録、2:更新、3:削除)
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
	' レイヤー表示・登録/更新/削除処理
	'----------------------------------------------	   
	Select Case apintModeFlug
	'▼レイヤー表示
	Case 0
		'配送設定のチェック
		If aplngLinkCode <> P_CON_NO_SELECT Then
			If Not(afHaisouSettei_Check()) Then
		    	Call asSetErrResult()
	    	End If
	   	End If
	    
	'▼登録ボタン押下時
	Case 1
		'登録・更新・削除チェック
		If Not(afTourok_Kousin_Check(1)) Then
		    Call asSetErrResult()
	    End If
	    
	    '▼▼▼トランザクション開始▼▼▼
		objConn.BeginTrans
	    If Not(afTourokTb()) Then
		    'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
		    Call asSetErrResult()	
	    End If
	    '***** ｺﾐｯﾄ *****
		objConn.CommitTrans
		'▲▲▲トランザクション終了▲▲▲
	    
	'▼更新ボタン押下時
	Case 2
		'登録・更新・削除チェック
		If Not(afTourok_Kousin_Check(2)) Then
		    Call asSetErrResult()	
	    End If
	    
	    '▼▼▼トランザクション開始▼▼▼
		objConn.BeginTrans
	    If Not(afUpdateTb()) Then
	    	'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
		    Call asSetErrResult()	
	    End If
	    '***** ｺﾐｯﾄ *****
		objConn.CommitTrans
		'▲▲▲トランザクション終了▲▲▲
	
	'▼削除
	Case 3
		'登録・更新・削除チェック
		If Not(afTourok_Kousin_Check(3)) Then
		    Call asSetErrResult()	
	    End If
	
	
	    '▼▼▼トランザクション開始▼▼▼
		objConn.BeginTrans
	    If Not(afDeleteTb()) Then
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
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴　: Rev 13.12.4 新規作成 by安田
'************************************************************************

	Dim xMessage
	Select Case apintResult
	Case SQL_NG 'エラー発生
		Response.Clear()
		Call asCreateHtml_CreateMessageHtml(MSG_ERR001)
		Response.End
		
	Case SQL_DATA_NONE,SQL_DATA_DEL  '検索結果無し
		Response.Clear()
		'「ユーザーによりデータが削除されています。検索をやり直してください。」
		Call asCreateHtml_CreateMessageHtml(MSG_ERR002)
		Response.End
		
	Case P_CON_ERR_TOUROKU
		Response.Clear()
		'「配送ﾊﾟﾀｰﾝコード「{XXXX}」はすでに登録済みです。」
		xMessage = Replace(MSG_ERR042,"{0}","配送パターン")
        xMessage = Replace(xMessage,"{1}",aplngLinkCode)
		Call asCreateHtml_CreateMessageHtml(xMessage)
		Response.End
	End Select

End Sub


function afHaisouSettei_Check()
'************************************************************************
'*  関数名      : afHaisouSettei_Check
'*  機能概要    : 配送設定のチェック
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴　　: Rev 13.12.4 新規作成 by安田
'************************************************************************	

	afHaisouSettei_Check = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	Dim xstrSysDate
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
    xstrSysDate = cfSetDatetime()
	
	Set xParameterList = New ParameterList
	
   	xSql = ""
   	xSql = xSql & " SELECT 企業CD "
   	xSql = xSql & " FROM   M_配送部門用配送基本2014 "
	xSql = xSql & " WHERE 企業CD = ? "
   		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
   	xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD = ? "
		Call xParameterList.AddNumeric(aplngLinkCode, 4, 0)

	apintResult = cfIsExistData_Param(xSql, xParameterList, "afHaisouSettei_Check(meisaiTouroku_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	
	Select Case apintResult
	Case SQL_NG
		'DBアクセスエラー
		Set xParameterList = Nothing 
		exit function
	Case SQL_DATA_NONE,SQL_DATA_DEL
		apHaisouSetteiFlag = 0
	Case SQL_SUCCESS
		apHaisouSetteiFlag = 1
	End Select

	Set xParameterList = Nothing    
	afHaisouSettei_Check = true
End function

function afTourok_Kousin_Check(xFlag)
'************************************************************************
'*  関数名      : afTourok_Kousin_Check				★★★3-2(1)
'*  機能概要    : 登録・更新・削除前チェック
'*  引数        : xFlug(1:登録、2:更新、3:削除)
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴　　: Rev 13.12.4 新規作成 by安田
'************************************************************************	

	afTourok_Kousin_Check = false
	
	Dim xParameterList
	Dim xSql

	Set xParameterList = New ParameterList
	
   '明細
   	xSql = ""
   	xSql = xSql & "SELECT "
   	xSql = xSql & "		 配送ﾊﾟﾀｰﾝCD "
   	xSql = xSql & "FROM M_配送ﾊﾟﾀｰﾝ "
	xSql = xSql & "WHERE 企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "AND  配送ﾊﾟﾀｰﾝCD = ? "
	Call xParameterList.AddNumeric(aplngLinkCode , 4, 0)
	
	apintResult =  cfIsExistData_Param(xSql, xParameterList, "afTourok_Kousin_Check(meisaiTouroku_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	
	'▼登録
	Select Case xFlag
	Case 1
		If apintResult = SQL_SUCCESS Then
			apintResult = P_CON_ERR_TOUROKU
			Set xParameterList = Nothing 
			Exit Function
		ElseIf apintResult = SQL_DATA_NONE Then
			afTourok_Kousin_Check = true
			Set xParameterList = Nothing 
			Exit Function
		End If

	'▼更新
	Case 2 , 3
		If apintResult = SQL_DATA_NONE Then
			Set xParameterList = Nothing 
			Exit Function
		ElseIf apintResult = SQL_SUCCESS Then
			afTourok_Kousin_Check = true
			Set xParameterList = Nothing 
			Exit Function
		End If
	End Select

	Set xParameterList = Nothing    
    
End function


function afTourokTb()
'************************************************************************
'*  関数名      : afTourokuTb
'*  機能概要    : 登録処理
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴　　: Rev 13.12.4 新規作成 by安田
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
   	xSql = xSql & " INSERT INTO M_配送パターン( "
   	xSql = xSql & "					 企業CD "
   	xSql = xSql & "					,配送部門CD "
   	xSql = xSql & "					,配送ﾊﾟﾀｰﾝCD "
   	xSql = xSql & "					,配送ﾊﾟﾀｰﾝ名称 "
   	xSql = xSql & "					,ユーザID " 
   	xSql = xSql & "					,更新日付) " 
   	xSql = xSql & " VALUES( "
   	xSql = xSql & "					 ? "
   		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
   	xSql = xSql & "					,0 "
   	xSql = xSql & "					,? "
   		Call xParameterList.AddNumeric(aplngLinkCode, 4, 0)
   	xSql = xSql & "					,? "
   	   	Call xParameterList.AddVarchar(apstrLinkName, 20)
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

function afUpdateTb()
'************************************************************************
'*  関数名      : afUpdateTb
'*  機能概要    : 更新処理
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴　　: Rev 13.12.4 新規作成 by安田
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
   	xSql = xSql & "UPDATE M_配送ﾊﾟﾀｰﾝ "
   	xSql = xSql & "SET "
   	xSql = xSql & "		 配送ﾊﾟﾀｰﾝ名称 = ? "
   	   	Call xParameterList.AddVarchar(apstrLinkName, 20)
   	xSql = xSql & "		,ユーザID = ? " 
   		Call xParameterList.AddVarchar(apstrLogonUserId, 8)
   	xSql = xSql & "		,更新日付 = ? " 
		Call xParameterList.AddVarchar(xstrSysDate, 19)
	xSql = xSql & "WHERE 企業CD = ? "
   		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
   	xSql = xSql & "AND 配送ﾊﾟﾀｰﾝCD = ? "
		Call xParameterList.AddNumeric(aplngLinkCode, 4, 0)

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

function afDeleteTb()
'************************************************************************
'*  関数名      : afDeleteTb
'*  機能概要    : 削除処理
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴　　: Rev 13.12.4 新規作成 by安田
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
   	xSql = xSql & "DELETE FROM M_配送ﾊﾟﾀｰﾝ "
	xSql = xSql & "WHERE 企業CD = ? "
   		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
   	xSql = xSql & "AND 配送ﾊﾟﾀｰﾝCD = ? "
		Call xParameterList.AddNumeric(aplngLinkCode, 4, 0)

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



Sub asCreateHtml_MeisaiTest_layer()
'************************************************************************
'*  関数名      : asCreateHtml_MeisaiTest_layer
'*  機能概要    : レイヤ内HTMLを作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by安田
'*              : Rev 21.12.6  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No36 by 吉村
'************************************************************************	
%>
<div id="divSyousai" class="divSyousaiFrame" style="height:auto;">
<form name="frmLayer" id="idFrmLayer">
	<table style="width:500px;">
	<%If apHaisouSetteiFlag = 1 Then%>
		<tr><td>
			<b style="color:red" class="cell_gray_tekiyou">※配送締時間設定データあり</b>
		</td></tr>
	<%End If%>
	<tr><td>
		<table class="tbl_radius tbl_shadow tbl_border" style="width:100%;">
			<colgroup>
				<col width="150px">
				<col width="*">
			</colgroup>
			<tr>
				<td class="sub_cell_header cell_left">
					配送パターンコード
				</td>
				<td class="sub_cell_field cell_left">
					<%If aplngLinkCode =  P_CON_NO_SELECT Then%>
						<input type="text" id="txtHaisouPatternCd_Layer" name="txtHaisouPatternCd_Layer" value="" maxlength="4" class="txtNum5" />
						<img class="img_button" name="imgCmdHissu"  alt="必須"     src="<%= G_CON_IMG_ICON_REQUIRED%>">
					<%Else%>
						<input type="hidden" id="txtHaisouPatternCd_Layer" name="txtHaisouPatternCd_Layer" value="<% =aplngLinkCode %>">
						<% =aplngLinkCode %>
					<%End If%>
				</td>
			</tr>
			<tr>
				<td class="sub_cell_header cell_left">
					配送パターン名称
				</td>
				<td class="sub_cell_field cell_left">
					<input type="text" id="txtHaisouPatternName_Layer" name="txtHaisouPatternName_Layer" 
						   <%If aplngLinkCode =  P_CON_NO_SELECT Then%>value=""	<%Else%> value="<%=apstrLinkName%>" <%End If%>  maxlength="20" style="width:180px;" />
					<img name="imgCmdHissu"  alt="必須"     src="<%= G_CON_IMG_ICON_REQUIRED%>">
				</td>
			</tr>
		</table>
	</td></tr>
	<tr><td>
		<table align="right">
			<tr><td>		
				<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
				<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button" onclick="frmLayer.reset();" />
			</td></tr>
		</table>
	</td></tr>
	</table>

	<%If aplngLinkCode =  P_CON_NO_SELECT Then%>
		<img class="img_right img_button" name="imgCmdTouroku"  id="imgCmdTouroku" 	alt="登録"     src="<%= G_CON_IMG_BTN_SUB_INSERT%>">
	<%Else%>
		<img class="img_right img_button" name="imgCmdUudate"  						alt="更新"     src="<%= G_CON_IMG_BTN_SUB_UPDATE%>">
		<img class="img_right img_button" name="imgCmdDelete"  						alt="削除"     src="<%= G_CON_IMG_BTN_SUB_DELETE%>">
	<%End If%>
	<input type="hidden" id="hidHaisouSettingFlag"      value="<% = apHaisouSetteiFlag %>" />
</form>
</div>
<%
End Sub
%>
