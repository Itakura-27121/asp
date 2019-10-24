<%@ Language=VBScript %>
<% Option Explicit %>
<!-- sub_travel_cost -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->		<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="0common_vbscript.asp"-->
<%
'************************************************************************
'*	ファイル名		: sub_travel_cost.asp
'*	版数			: 001
'*	機能概要		: 交通費上限店舗個別設定画面処理
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　		: 2011/09/02 Rev 11.9.2   勤怠応援先人件費対応 by 橋本
'*					: Rev 11.12.14 閉店店舗対応処理変更 by 高木
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim apTravelCostTenpoCnt	'勤怠基本交通費・店舗個別件数
Dim apTravelCostTenpoTbl()	'勤怠基本交通費・店舗個別データ

	'セッションチェック
	If Not cfValidateSessionConnection() Then
	  Response.End
	End If
	
	'メイン処理
	Call asMain
		
Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain 
'*	版数			: 001
'*	機能概要		: メイン処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*					: Rev 11.12.14 閉店店舗対応処理変更 by 高木
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xKigyoCd
Dim xStartDay
Dim xResultCode

    Call csCollectOperationLog("初期表示")
	
	'POSTされた値を取得
	xKigyoCd = CLng(Trim(CStr(Request("KigyoCd"))))

	agstrUserId		= CStr(Session("LogonID"))
	agstrKigyoCd	= CStr(Session("wk_ComCD"))
	apintFcKbn		= CLng(Right(Session("PROCID"),1))
	apintTenpoKbn	= 9
	
	'DB接続
	If Not(cfConnectDatabase) Then
		agstrMessage = MSG_ERR001
		'エラーログ
		agstrDetail = "cfConnectDatabase(sub_travel_cost.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrDetail, "Error", P_CON_LOG_NAME)
		Call asMake_Html_Message_Block(agstrMessage, agstrDetail)
		Exit Sub
	End If

	'月度開始日を取得
	xStartDay = afGetGetsudoStartDate(xKigyoCd)
	If IsNull(xStartDay) Then
		Call cfCloseDatabase
		agstrMessage = MSG_ERR001
		agstrDetail = "afGetTravelCostData(sub_travel_cost.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrDetail, "Error", P_CON_LOG_NAME)
		Call asMake_Html_Message_Block(agstrMessage, agstrDetail)
		Exit Sub
	End If
	
	'店舗一覧をワークに登録
	If Not cfCheckSelectBoxMaster(apintFcKbn, xKigyoCd, agstrUserId, False) Then
		Call cfCloseDatabase
		agstrMessage = MSG_ERR001
		agstrDetail = "cfCheckSelectBoxMaster(sub_travel_cost.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrDetail, "Error", P_CON_LOG_NAME)
		Call asMake_Html_Message_Block(agstrMessage, agstrDetail)
		Exit sub
	End If
	
	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistTenpoList(apintFcKbn, xKigyoCd, agstrUserId, apintTenpoKbn, xStartDay, False) Then
		Call cfCloseDatabase
		'店舗リストが存在しません
		agstrMessage = Replace(MSG_INF006,"{0}","店舗マスタ")
		agstrDetail = "cfIsExsistTenpoList(sub_travel_cost.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrDetail, "Error", P_CON_LOG_NAME)
		Call asMake_Html_Message_Block(agstrMessage, agstrDetail)
		Exit Sub
	End If

	If agblnDummyMode Then
		'ダミーデータ
		Erase apTravelCostTenpoTbl
		apTravelCostTenpoCnt = 30
		For xIdx = 0 To apTravelCostTenpoCnt - 1
			Redim Preserve apTravelCostTenpoTbl(3,xIdx)
			apTravelCostTenpoTbl(0, xIdx) = xIdx
			apTravelCostTenpoTbl(1, xIdx) = "店舗" & xIdx
			apTravelCostTenpoTbl(2, xIdx) = (xIdx * 100)
		Next
		'交通費上限店舗個別設定画面表示
		Call asConfigTravelCost_makeHtml()
		Exit Sub
	End If
	
	'SQL文(勤怠基本マスタデータ取得)
	xStr = "SELECT"
	xStr = xStr & "  M_店舗.店舗CD"
	xStr = xStr & ", M_店舗.店舗名称"
	xStr = xStr & ", M_勤怠基本交通費.交通費"
	'FROM句
	xStr = xStr & " FROM M_店舗"
	xStr = xStr & " LEFT JOIN M_勤怠基本交通費"
	xStr = xStr & "  ON M_店舗.企業CD = M_勤怠基本交通費.企業CD"
	xStr = xStr & " AND M_店舗.店舗CD = M_勤怠基本交通費.店舗CD"
	'--- 閉店店舗対応
	xStr = xStr & " INNER JOIN"
	xStr = xStr & "       (" & cfGetSelectedTenpoSubQuery(apintFcKbn, agstrKigyoCd, agstrUserId, apintTenpoKbn, xStartDay, agstrKigyoCd, 0)
	xStr = xStr & "       ) WK_企業"
	xStr = xStr & "    ON M_店舗.企業CD = WK_企業.企業CD"
	xStr = xStr & "   AND M_店舗.店舗CD = WK_企業.店舗CD"
	'ORDER句
	xStr = xStr & " ORDER BY"
	xStr = xStr & "  M_店舗.店舗CD"
	Call asOutputDebugModeSqlLogTxt("afGetTravelCostData(sub_travel_cost.asp)")

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, apTravelCostTenpoCnt, apTravelCostTenpoTbl, "asMain(sub_travel_cost.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'交通費上限店舗個別設定画面表示
%>
<!--#INCLUDE FILE="sub_travel_cost_main.asp"-->
<%
    Case SQL_DATA_NONE
		'検索データはありませんでした
		Call asMake_Html_Message_Block(MSG_INF007, "")
		Call cfCloseDatabase
		Exit Sub
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
		Call asMake_Html_Message_Block(agstrMessage, agstrDetail)
		Call cfCloseDatabase
		Exit Sub
    End Select

	'DB切断
	Call cfCloseDatabase
		
End Sub

Function afGetGetsudoStartDate(vKigyoCd)
'************************************************************************
'*	関数名			: Function afGetGetsudoStartDate
'*	版数			: 001
'*	機能概要		: 月度開始日を取得
'*	引数			: vKigyoCd：企業CD
'*  戻り値			: 月度開始日（エラー発生時はNULL）
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xTempCnt
Dim xTempTbl()
Dim xMonth
Dim xStartDay
Dim xEndDay
Dim xResultCode
	
	afGetGetsudoStartDate = NULL
	
	'SQL文
	xStr = "SELECT 決算日,月度ﾌﾗｸﾞ"
	xStr = xStr & " FROM M_企業"
	xStr = xStr & " WHERE 企業CD = " & vKigyoCd
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xTempCnt, xTempTbl, "afGetGetsudoStartDate(sub_travel_cost.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		Call csGetGetudo(cfSetDatetime, xTempTbl(0,0), xTempTbl(1,0), xMonth)
		Call csGetGetudoDate(xMonth, xTempTbl(0,0), xTempTbl(1,0), xStartDay, xEndDay)
		
		afGetGetsudoStartDate = xStartDay
    Case SQL_DATA_NONE
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
End Function
%>
