<%@ Language=VBScript %>
<% Option Explicit %>
<!-- sub_count_tanka -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->		<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->		<% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../common/javascript.asp"-->				<% 'JavaScript標準関数ファイル %>
<!--#INCLUDE FILE="../../common/javacheck.asp"-->				<% 'javascript標準関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common/format.asp"-->					<% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->				<% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../common_t/vbs_sql.asp"-->				<% '共通SQL定義ファイル %>
<!--#INCLUDE FILE="0common_vbscript.asp"-->
<%
'************************************************************************
'*	ファイル名		: sub_count_tanka.asp
'*	版数			: 001
'*	機能概要		: カウント単価設定画面処理
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　		: 2011/09/02 Rev 11.9.2   勤怠応援先人件費対応 by 橋本
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim apCountTanka_KigyoCd		'企業CD
Dim apCountTanka_TenpoCd		'店舗CD
Dim apCountTanka_Name			'選択項目の名称
Dim apCountTanka_CountNm(3)		'カウント名称
Dim apCountTanka_CountTanka(3)	'単価
Dim apCountTanka_CountKbn(3)	'計上区分

	'セッションチェック
	If Not cfValidateSessionConnection() Then
	  Response.End
	End If

	'DB接続
	If Not(cfConnectDatabase) Then
		Response.End()
	End If
	
	'メイン処理
	Call asMain

	'DB切断
	Call cfCloseDatabase

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain 
'*	版数			: 001
'*	機能概要		: メイン処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim objBASP
Dim xListCnt
Dim xListTbl()
Dim xResultCode

    Call csCollectOperationLog("初期表示")
	
	Set objBASP = Server.CreateObject("BASP21")
	
	'POSTされた値を取得
	apCountTanka_KigyoCd		= CLng(Trim(CStr(Request("KigyoCd"))))
	apCountTanka_TenpoCd		= CLng(Trim(CStr(Request("TenpoCd"))))
	apCountTanka_Name			= objBASP.Base64(Trim(CStr(Request("Name"))), 5)
	apCountTanka_CountNm(0)		= objBASP.Base64(Trim(CStr(Request("CountNm1"))), 5)
	apCountTanka_CountNm(1)		= objBASP.Base64(Trim(CStr(Request("CountNm2"))), 5)
	apCountTanka_CountNm(2)		= objBASP.Base64(Trim(CStr(Request("CountNm3"))), 5)
	
	Set objBASP = Nothing
	
	'SQL文(カウント単価設定データ取得)
	xStr = "SELECT"
	xStr = xStr & "  ABS(ｶｳﾝﾄ1単価)"
	xStr = xStr & ", ABS(ｶｳﾝﾄ2単価)"
	xStr = xStr & ", ABS(ｶｳﾝﾄ3単価)"
	xStr = xStr & ", ｶｳﾝﾄ1計上区分"
	xStr = xStr & ", ｶｳﾝﾄ2計上区分"
	xStr = xStr & ", ｶｳﾝﾄ3計上区分"
	xStr = xStr & " FROM M_勤怠基本ｶｳﾝﾄ単価設定"
	xStr = xStr & " WHERE 企業CD = " & apCountTanka_KigyoCd
	xStr = xStr & "   AND 店舗CD = " & apCountTanka_TenpoCd
	Call asOutputDebugModeSqlLogTxt("afGetCountTankaData(sub_count_tanka.asp)")

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xListCnt, xListTbl, "afGetCountTankaData(sub_count_tanka.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		apCountTanka_CountTanka(0) = CLng(xListTbl(0,0))
		apCountTanka_CountTanka(1) = CLng(xListTbl(1,0))
		apCountTanka_CountTanka(2) = CLng(xListTbl(2,0))
		apCountTanka_CountKbn(0) = CLng(xListTbl(3,0))
		apCountTanka_CountKbn(1) = CLng(xListTbl(4,0))
		apCountTanka_CountKbn(2) = CLng(xListTbl(5,0))
    Case SQL_DATA_NONE
		apCountTanka_CountTanka(0) = 0
		apCountTanka_CountTanka(1) = 0
		apCountTanka_CountTanka(2) = 0
		apCountTanka_CountKbn(0) = 0
		apCountTanka_CountKbn(1) = 0
		apCountTanka_CountKbn(2) = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
	    	agstrDetail = "afGetCountTankaData(sub_count_tanka.asp):" & err.Description & "【SQL】" & xStr
		    Call asMake_Html_Message_Block(agstrMessage, agstrDetail)
        Else
    		agstrMessage = MSG_ERR057
	    	agstrDetail = "afGetCountTankaData(sub_count_tanka.asp):" & err.Description & "【SQL】" & xStr
		    Call asMake_Html_Message_Block(agstrMessage, agstrDetail)
        End If
		Exit Sub
    End Select
	
%>
<!--#INCLUDE FILE="sub_count_tanka_main.asp"-->
<%
End Sub
%>
