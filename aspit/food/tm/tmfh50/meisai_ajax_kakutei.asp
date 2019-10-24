<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfh50/const.asp"-->
<!--#INCLUDE FILE="../tmfh50/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_kakutei.asp
'*  機能概要    : 確定処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************
	'■変数宣言
    Dim apstrSystemDate             'テーブル登録システム日付
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
'	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName		= cfRequestToCStr("strLogName")
    apstrSessionId      = cfRequestToCStr("strSessionId")
    apstrSakuseiDate    = cfRequestToCStr("strSakuseiDate")
	
'	Set objBASP = Nothing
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
	'　ワークテーブル取得
	'----------------------------------------------
    Call asSelectKakutei_WkTable
				        
	
	'----------------------------------------------
	'　データ登録
	'----------------------------------------------
	If apintReturn = SQL_SUCCESS Then

        objConn.BeginTrans

        'システム日付を取得
        apstrSystemDate = cfSetDatetime()

	    For xIdx = 0 To Ubound(apstrKakuteiList, 2)
	        If Not(afExecute_Table(xIdx)) Then 
    	        apintReturn = SQL_NG
                Exit For
            End If    	       
	    Next

	    If apintReturn = SQL_NG Then
            objConn.RollbackTrans
	    Else
	        objConn.CommitTrans
	    End If

	End If

	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase


	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintReturn
	Case SQL_SUCCESS
	    Call asCreateHtml_Msg(P_CON_KAKUTEI_END)
	    Response.End
	Case Else
	    Call asCreateHtml_Msg(MSG_ERR001)
	    Response.End
    End Select


Function afExecute_Table(vIdx)
'************************************************************************
'*  関数名      : Function afExecute_Table()
'*  機能概要    : データ登録
'*  引数        : vIdx : 対象インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************
Dim xListCnt
Dim xObjCommand		'ｺﾏﾝﾄﾞ
Dim xErrCd
Dim xErrMsg
Dim xHuyoCd0Pad
Dim xRcvDataPass
Dim xSndDataPass

    afExecute_Table = False

    Set xParameterList = New ParameterList

	If apstrKakuteiList(P_CON_IDX_KAKUTEI_KYAKKA, vIdx) = "1" Then
	    '--------------------------------------------------------
	    ' 申請データを却下更新する
	    '--------------------------------------------------------
	    xSql = " UPDATE M_登録申請管理 SET "
	    xSql = xSql & " ｽﾃｰﾀｽ = ?"
	    Call xParameterList.AddNumeric(2, 1, 0)
	    xSql = xSql & ",ﾕｰｻﾞID = ?"
	    Call xParameterList.AddVarchar(apstrLogonUserId, 8)
	    xSql = xSql & ",更新日付 = ?"
	    Call xParameterList.AddVarchar(apstrSystemDate, 19)
	    xSql = xSql & " WHERE "
	    xSql = xSql & "       申請ID = ?"
	    Call xParameterList.AddNumeric(apstrKakuteiList(P_CON_IDX_KAKUTEI_SINSEI_ID, vIdx), 32, 0)
	
	Else
	    '--------------------------------------------------------
	    ' 付与CDの登録
	    '--------------------------------------------------------
	    xSql = " UPDATE M_登録申請管理_仕入先ﾕｰｻﾞ_取引営業所 SET "
	    xSql = xSql & " ASPIT仕入先CD = ?"
	    Call xParameterList.AddNumeric(apstrKakuteiList(P_CON_IDX_KAKUTEI_OYA_CD, vIdx), 8, 0)
	    xSql = xSql & ",ASPIT営業所CD = ?"
	    Call xParameterList.AddNumeric(apstrKakuteiList(P_CON_IDX_KAKUTEI_HUYO_CD, vIdx), 4, 0)
	    xSql = xSql & " WHERE "
	    xSql = xSql & "       申請ID = ?"
	    Call xParameterList.AddNumeric(apstrKakuteiList(P_CON_IDX_KAKUTEI_SINSEI_ID, vIdx), 32, 0)
	
	End If

    If Not(cfExecSql_Param(xSql, _
                           xParameterList, _
                           xListCnt, _
                           "afExecute_Table(meisai_ajax_kakutei.asp)", _
                           apstrLogName, _
                           apblnConst_DebugMode)) Then
	    'DBエラー
        Set xParameterList = Nothing 
        Exit Function  
    End If
    
    '以降の処理は確定のみ
    If apstrKakuteiList(P_CON_IDX_KAKUTEI_KYAKKA, vIdx) = "1" Then
        afExecute_Table = True
        Exit Function
    End If
    
    '--------------------------------------------------------
    ' サーバパスの更新
    '--------------------------------------------------------
	xParameterList.Clear()

    xHuyoCd0Pad = Right("00000000" & apstrKakuteiList(P_CON_IDX_KAKUTEI_OYA_CD, vIdx), 8) & "\"
    xRcvDataPass = P_CON_DATA_RCV_PASS_NAME & xHuyoCd0Pad
    xSndDataPass = P_CON_DATA_SND_PASS_NAME & xHuyoCd0Pad
    xSql = " UPDATE M_登録申請_仕入先営業所マスタ SET "
    xSql = xSql & "  受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ = ?"
	Call xParameterList.AddVarchar(xSndDataPass, 50)
    xSql = xSql & " ,出庫ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ = ?"
	Call xParameterList.AddVarchar(xRcvDataPass, 50)
    xSql = xSql & " ,食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ = ?"
	Call xParameterList.AddVarchar(xRcvDataPass, 50)
    xSql = xSql & " WHERE "
    xSql = xSql & "       申請ID = ?"
    Call xParameterList.AddNumeric(apstrKakuteiList(P_CON_IDX_KAKUTEI_SINSEI_ID, vIdx), 32, 0)
    
    If Not(cfExecSql_Param(xSql, _
                           xParameterList, _
                           xListCnt, _
                           "afExecute_Table(meisai_ajax_kakutei.asp)", _
                           apstrLogName, _
                           apblnConst_DebugMode)) Then
	    'DBエラー
        Set xParameterList = Nothing 
        Exit Function  
    End If
   
    Set xParameterList = Nothing
   
    '--------------------------------------------------------
    ' ストアドプロシージャの実行
    '--------------------------------------------------------
	'ｵﾌﾞｼﾞｪｸﾄ生成
	On Error Resume Next
	Set xObjCommand = Server.CreateObject ("ADODB.Command")

	'ユーザ申請承認処理
	With xObjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = P_CON_PROCEDURE_NAME
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("R_value",3,4)												                    '戻り値
		.Parameters.Append .CreateParameter("numShinseiId",3,1,32,apstrKakuteiList(P_CON_IDX_KAKUTEI_SINSEI_ID, vIdx))		'申請ID
		.Parameters.Append .CreateParameter("varUserId",200,1,8,apstrLogonUserId)					                        'ユーザID

		'実行
		.Execute
	end with
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afExecute_Table(meisai_ajax_kakutei.asp):" & err.Description & "【" & P_CON_PROCEDURE_NAME & "】", "Error", apstrLogName)
		Exit Function
	End If

	'エラーｺｰﾄﾞｾｯﾄ
	xErrCd = xObjCommand.Parameters("R_value").value
	
	'ｵﾌﾞｼﾞｪｸﾄ解放
    Set xObjCommand = Nothing

	'エラーチェック
	If xErrCd <> 0 Then
	    Select Case xErrCd
	    '一時テーブル登録エラー
	    Case aparrErrMsg(0, 0)
	        xErrMsg = aparrErrMsg(1, 0)
	    'ASPITコード登録エラー
	    Case aparrErrMsg(0, 1)
	        xErrMsg = aparrErrMsg(1, 1)
	    'マスタテーブルコピーエラー
	    Case aparrErrMsg(0, 2)
	        xErrMsg = aparrErrMsg(1, 2)
	    '登録申請管理ステータス更新エラー
	    Case aparrErrMsg(0, 3)
	        xErrMsg = aparrErrMsg(1, 3)
	    End Select	    'DBエラー
		Call csOutputSqlLogError("afExecute_Table(meisai_ajax_kakutei.asp) ErrMsg:" & xErrMsg, P_CON_PROCEDURE_NAME)
        Exit Function
	End if

    afExecute_Table = True

End Function
%>

<%
Sub asCreateHtml_Msg(vMessage)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Msg()
'*  機能概要    : メッセージ画面のHTMLを出力する
'*  引数        : vMessage:メッセージ
'*  備考        : 
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************

'検索処理結果HTMLを作成
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"

'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<table style="width:1300px; height:600px;">
<tr>
	<td class="cell_center" align="center">
		<span class="forMessage">
			<%=	vMessage%>
		</span>
	</td>
</tr>
</table>
<%
end sub
%>
