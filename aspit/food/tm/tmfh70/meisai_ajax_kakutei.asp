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
<!--#INCLUDE FILE="../tmfh70/const.asp"-->
<!--#INCLUDE FILE="../tmfh70/meisai_vbs.asp"-->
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
	    xSql = " UPDATE M_登録申請管理_仕入先ﾕｰｻﾞ_店舗 SET "
	    xSql = xSql & " ASPIT企業CD = ?"
	    Call xParameterList.AddNumeric(apstrKakuteiList(P_CON_IDX_KAKUTEI_OYA_CD, vIdx), 8, 0)
	    xSql = xSql & ",ASPIT店舗CD = ?"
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

    Set xParameterList = Nothing


    '--------------------------------------------------------
    ' 企業名に企業略称を登録
    '--------------------------------------------------------
	If Not(afUpdate_KigyoName(vIdx)) Then Exit Function


    '--------------------------------------------------------
    ' 業態CD、地区CDの登録
    '--------------------------------------------------------
	If Not(afUpdate_GyotaiTiku(vIdx)) Then Exit Function


    '--------------------------------------------------------
    ' 発注元企業区分の登録
    '--------------------------------------------------------
	If Not(afUpdate_KigyoKbn(vIdx)) Then Exit Function

    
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
    On Error Goto 0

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
Function afUpdate_KigyoName(vIdx)
'************************************************************************
'*  関数名      : Function afUpdate_KigyoName()
'*  機能概要    : 企業名称を更新
'*  引数        : vIdx : 対象インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************
Dim xListCnt
Dim xReturn
Dim xUpdKigyoName

    afUpdate_KigyoName = False

    Set xParameterList = New ParameterList

    'M_企業から企業略称を取得
    xSql = " SELECT "
    xSql = xSql & "        企業略称"
    xSql = xSql & "  FROM M_企業 "
	xSql = xSql & " WHERE "
	xSql = xSql & "       企業CD = ?"
    Call xParameterList.AddNumeric(apstrKakuteiList(P_CON_IDX_KAKUTEI_OYA_CD, vIdx), 8, 0)

	'SQL_NG:異常終了,SQL_DATA_NONE:ﾃﾞｰﾀ無し, SQL_SUCCESS:成功
    xReturn = cfGetSearchData_Param(xSql, _
                                   xParameterList, _
                                   xUpdKigyoName, _
                                   "afUpdate_KigyoName(meisai_ajax_kakutei.asp)", _
                                   apstrLogName, _
                                   apblnConst_DebugMode)
	
	If CInt(xReturn) <> SQL_SUCCESS Then
        Set xParameterList = Nothing 
        Exit Function  
	End If
	
    'M_登録申請_緊急連絡先_企業に企業略称をセット
    xParameterList.Clear()
    xSql = " UPDATE M_登録申請_緊急連絡先_企業 SET "
    xSql = xSql & "  企業名 = ?"
    Call xParameterList.AddVarchar(xUpdKigyoName, 100)
    xSql = xSql & " WHERE "
    xSql = xSql & "       申請ID = ?"
    Call xParameterList.AddNumeric(apstrKakuteiList(P_CON_IDX_KAKUTEI_SINSEI_ID, vIdx), 32, 0)
    
    If Not(cfExecSql_Param(xSql, _
                           xParameterList, _
                           xListCnt, _
                           "afUpdate_KigyoName(meisai_ajax_kakutei.asp)", _
                           apstrLogName, _
                           apblnConst_DebugMode)) Then
        'DBエラー
        Set xParameterList = Nothing 
        Exit Function  
    End If

    afUpdate_KigyoName = True

End Function
%>

<%
Function afUpdate_GyotaiTiku(vIdx)
'************************************************************************
'*  関数名      : Function afUpdate_GyotaiTiku()
'*  機能概要    : M_登録申請_店舗マスタに業態CD、地区CDを更新
'*  引数        : vIdx : 対象インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xReturn
Dim xUpdGyotaiCd
Dim xUpdTikuCd

    afUpdate_GyotaiTiku = False

    Set xParameterList = New ParameterList

    'M_登録申請_店舗マスタから業態CD、地区CDを取得
    xSql = " SELECT "
    xSql = xSql & "        業態CD"
    xSql = xSql & "       ,地区CD"
    xSql = xSql & "  FROM M_登録申請_店舗マスタ "
	xSql = xSql & " WHERE "
	xSql = xSql & "       申請ID = ?"
	Call xParameterList.AddNumeric(apstrKakuteiList(P_CON_IDX_KAKUTEI_SINSEI_ID, vIdx), 32, 0)

	'SQL_NG:異常終了,SQL_DATA_NONE:ﾃﾞｰﾀ無し, SQL_SUCCESS:成功
	xReturn = cfMkArraySearchData_Param(xSql, _
	                                    xParameterList, _
	                                    xListCnt, _
	                                    xListTbl, _
	                                    "afUpdate_GyotaiTiku(meisai_ajax_kakutei.asp)", _
	                                    apstrLogName, _
	                                    apblnConst_DebugMode)
	
	If CInt(xReturn) <> SQL_SUCCESS Then
        Set xParameterList = Nothing 
        Exit Function  
	End If
	
	'業態CDが0の場合 
    If xListTbl(0, 0) = "0" Then
	    xParameterList.Clear()
        xSql = " SELECT "
        xSql = xSql & "       MIN(M_業態.業態CD) "
        xSql = xSql & "  FROM M_業態 "
        xSql = xSql & " WHERE 企業CD = ?"
	    Call xParameterList.AddNumeric(apstrKakuteiList(P_CON_IDX_KAKUTEI_OYA_CD, vIdx), 8, 0)
    
	    'SQL_NG:異常終了,SQL_DATA_NONE:ﾃﾞｰﾀ無し, SQL_SUCCESS:成功
        xReturn = cfGetSearchData_Param(xSql, _
                                       xParameterList, _
                                       xUpdGyotaiCd, _
	                                   "afUpdate_GyotaiTiku(meisai_ajax_kakutei.asp)", _
	                                   apstrLogName, _
	                                   apblnConst_DebugMode)

        Select Case xReturn
        Case SQL_DATA_NONE
        Case SQL_NG
            Set xParameterList = Nothing 
            Exit Function  
        End Select
    End If
   
    If cfNullToDefault(xUpdGyotaiCd, "") = "" Then
        'M_業態が登録されていない場合、登録処理を実行
        xUpdGyotaiCd = 1
        xParameterList.Clear()
        xSql = " INSERT INTO M_業態 "
        xSql = xSql & " ("
        xSql = xSql & "   企業CD"
        xSql = xSql & "  ,業態CD"
        xSql = xSql & "  ,業態名称"
        xSql = xSql & "  ,ﾕｰｻﾞID"
        xSql = xSql & "  ,更新日付"
        xSql = xSql & " )"
        xSql = xSql & " VALUES "
        xSql = xSql & " ("
        xSql = xSql & "   ?"
        Call xParameterList.AddNumeric(apstrKakuteiList(P_CON_IDX_KAKUTEI_OYA_CD, vIdx), 8, 0)
        xSql = xSql & "  ,?"
        Call xParameterList.AddNumeric(xUpdGyotaiCd, 4, 0)
        xSql = xSql & "  ,''"
        xSql = xSql & "  ,?"
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)
        xSql = xSql & "  ,?"
        Call xParameterList.AddVarchar(apstrSystemDate, 19)
        xSql = xSql & " )"
    
        If Not(cfExecSql_Param(xSql, _
                               xParameterList, _
                               xListCnt, _
                               "afUpdate_GyotaiTiku(meisai_ajax_kakutei.asp)", _
                               apstrLogName, _
                               apblnConst_DebugMode)) Then
            'DBエラー
            Set xParameterList = Nothing 
            Exit Function  
        End If
    End If

	'地区CDが0の場合 
    If xListTbl(1, 0) = "0" Then
	    xParameterList.Clear()
        xSql = " SELECT "
        xSql = xSql & "       MIN(M_地区.地区CD) "
        xSql = xSql & "  FROM M_地区 "
        xSql = xSql & " WHERE 企業CD = ?"
	    Call xParameterList.AddNumeric(apstrKakuteiList(P_CON_IDX_KAKUTEI_OYA_CD, vIdx), 8, 0)
    
	    'SQL_NG:異常終了,SQL_DATA_NONE:ﾃﾞｰﾀ無し, SQL_SUCCESS:成功
        xReturn = cfGetSearchData_Param(xSql, _
                                       xParameterList, _
                                       xUpdTikuCd, _
	                                   "afUpdate_GyotaiTiku(meisai_ajax_kakutei.asp)", _
	                                   apstrLogName, _
	                                   apblnConst_DebugMode)

        Select Case xReturn
        Case SQL_DATA_NONE
        Case SQL_NG
            Set xParameterList = Nothing 
            Exit Function  
        End Select
    End If
    
    If cfNullToDefault(xUpdTikuCd, "") = "" Then
        'M_地区が登録されていない場合、登録処理を実行
        xUpdTikuCd = 1
        xParameterList.Clear()
        xSql = " INSERT INTO M_地区 "
        xSql = xSql & " ("
        xSql = xSql & "   企業CD"
        xSql = xSql & "  ,地区CD"
        xSql = xSql & "  ,地区名称"
        xSql = xSql & "  ,ﾕｰｻﾞID"
        xSql = xSql & "  ,更新日付"
        xSql = xSql & " )"
        xSql = xSql & " VALUES "
        xSql = xSql & " ("
        xSql = xSql & "   ?"
        Call xParameterList.AddNumeric(apstrKakuteiList(P_CON_IDX_KAKUTEI_OYA_CD, vIdx), 8, 0)
        xSql = xSql & "  ,?"
        Call xParameterList.AddNumeric(xUpdTikuCd, 4, 0)
        xSql = xSql & "  ,''"
        xSql = xSql & "  ,?"
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)
        xSql = xSql & "  ,?"
        Call xParameterList.AddVarchar(apstrSystemDate, 19)
        xSql = xSql & " )"
    
        If Not(cfExecSql_Param(xSql, _
                               xParameterList, _
                               xListCnt, _
                               "afUpdate_GyotaiTiku(meisai_ajax_kakutei.asp)", _
                               apstrLogName, _
                               apblnConst_DebugMode)) Then
            'DBエラー
            Set xParameterList = Nothing 
            Exit Function  
        End If
    End If

    'M_登録申請_店舗マスタに業態CD、地区CDをセット
    xParameterList.Clear()
    xSql = " UPDATE M_登録申請_店舗マスタ SET "
    xSql = xSql & "  業態CD = ?"
    Call xParameterList.AddNumeric(xUpdGyotaiCd, 4, 0)
    xSql = xSql & " ,地区CD = ?"
    Call xParameterList.AddNumeric(xUpdTikuCd, 4, 0)
    xSql = xSql & " WHERE "
    xSql = xSql & "       申請ID = ?"
    Call xParameterList.AddNumeric(apstrKakuteiList(P_CON_IDX_KAKUTEI_SINSEI_ID, vIdx), 32, 0)
    
    If Not(cfExecSql_Param(xSql, _
                           xParameterList, _
                           xListCnt, _
                           "afUpdate_GyotaiTiku(meisai_ajax_kakutei.asp)", _
                           apstrLogName, _
                           apblnConst_DebugMode)) Then
        'DBエラー
        Set xParameterList = Nothing 
        Exit Function  
    End If

    afUpdate_GyotaiTiku = True

End Function
%>

<%
Function afUpdate_KigyoKbn(vIdx)
'************************************************************************
'*  関数名      : Function afUpdate_KigyoKbn()
'*  機能概要    : 発注元企業区分を更新
'*  引数        : vIdx : 対象インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************
Dim xListCnt
Dim xReturn
Dim xUpdKigyoName

    afUpdate_KigyoKbn = False

    Set xParameterList = New ParameterList
	
    'M_登録申請_仕入先発注_受注確定書送信方法に発注元企業区分をセット
    xSql = " UPDATE M_登録申請_仕入先発注_受注確定書送信方法 SET "
    xSql = xSql & "  発注元企業区分 = 3"
    xSql = xSql & " WHERE "
    xSql = xSql & "       申請ID = ?"
    Call xParameterList.AddNumeric(apstrKakuteiList(P_CON_IDX_KAKUTEI_SINSEI_ID, vIdx), 32, 0)
    
    If Not(cfExecSql_Param(xSql, _
                           xParameterList, _
                           xListCnt, _
                           "afUpdate_KigyoKbn(meisai_ajax_kakutei.asp)", _
                           apstrLogName, _
                           apblnConst_DebugMode)) Then
        'DBエラー
        Set xParameterList = Nothing 
        Exit Function  
    End If

    afUpdate_KigyoKbn = True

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
