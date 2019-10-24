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
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tbf000/configWarningDetails.asp"-->
<%
'************************************************************************
'*  ファイル名  : configWarningDetails_layer.asp
'*  機能概要    : レイヤヘッダーのajax処理
'*  備考        : 
'*  更新履歴	: Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
	'■変数宣言
	Dim objBASP
	Dim apIdx
	Dim apintPortal_FcMode			'FC処理モード(0:通常 1:ｼﾞｰ 2:ｻﾞｰ 3:SVR)
	Dim apstrPortal_SessionID		'-- ｾｯｼｮﾝID
	Dim apstrSourceId
	Dim apstrMessage				'更新後メッセージ
   '-- 
	Dim apstrPresentYear   			'現在の年度
	Dim apintPatternCD     			'パターンCD
	Dim apidSetteiYear    			'設定条件(年度設定：年度)
	Dim apintNornalSetting 			'表示内容(一般設定)
	Dim apintRyugakuSetting			'表示内容(留学生)
	Dim apintStartMonth    			'開始月
   '-- 明細部
	Dim aparrSyainValue_Shift
	Dim aparrPAValue_Shift
	Dim aparrSyainValue_Kintai
	Dim aparrPAValue_Kintai
	Dim aparrSyainValue_Rouki
	Dim aparrPAValue_Rouki
	Dim aparrRyugakuValue_Shift
	Dim aparrRyugakuValue_Kintai
	Dim aparrRyugakuValue_Rouki
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
	apintHenkeiWork     	= cfRequestToCInt("intHenkeiWork",0)
	apstrYearStartDate   	= cfRequestToCStr("strYearStartDate")
	apstrCreateDate	   		= cfRequestToCStr("strCreateDate")
	apintPatternCD	   		= cfRequestToCLng("intPatternCD",-1)
	apidSetteiYear	 		= cfRequestToCInt("idSetteiYear",0)
	apintNornalSetting		= cfRequestToCInt("intNornalSetting",0)
	apintRyugakuSetting	 	= cfRequestToCInt("intRyugakuSetting",0)
	apintStartMonth			= cfRequestToCInt("intStartMonth",1)
	apstrPortal_SessionID   = cfRequestToCStr("strPortal_SessionID")
	apintPortal_FcMode   	= cfRequestToCInt("intPortal_FcMode",0)
	apstrSourceId			= cfRequestToCStr("strSourceId")
	aparrSyainValue_Shift  	= cfRequestToCStr("SyainValue_Shift")
	aparrPAValue_Shift     	= cfRequestToCStr("PAValue_Shift")
	aparrSyainValue_Kintai 	= cfRequestToCStr("SyainValue_Kintai")
	aparrPAValue_Kintai    	= cfRequestToCStr("PAValue_Kintai")
	aparrSyainValue_Rouki  	= cfRequestToCStr("SyainValue_Rouki")
	aparrPAValue_Rouki    	= cfRequestToCStr("PAValue_Rouki")
	aparrRyugakuValue_Shift = cfRequestToCStr("RyugakuValue_Shift")
	aparrRyugakuValue_Kintai= cfRequestToCStr("RyugakuValue_Kintai")
	aparrRyugakuValue_Rouki = cfRequestToCStr("RyugakuValue_Rouki")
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
	
	'--------------------------------------------------------
	'配列に変換
	'--------------------------------------------------------
	aparrSyainValue_Shift  	  = split(aparrSyainValue_Shift,",")
	aparrPAValue_Shift     	  = split(aparrPAValue_Shift,",")
	aparrSyainValue_Kintai 	  = split(aparrSyainValue_Kintai,",")
	aparrPAValue_Kintai    	  = split(aparrPAValue_Kintai,",")
	aparrSyainValue_Rouki  	  = split(aparrSyainValue_Rouki,",")
	aparrPAValue_Rouki    	  = split(aparrPAValue_Rouki,",")
	aparrRyugakuValue_Shift   = split(aparrRyugakuValue_Shift,",")
	aparrRyugakuValue_Kintai  = split(aparrRyugakuValue_Kintai,",")
	aparrRyugakuValue_Rouki   = split(aparrRyugakuValue_Rouki,",")
	
	'--------------------------------------------------------
	'メイン処理
	'--------------------------------------------------------
	If Not(afUpdate_Main) Then
		apstrMessage = MSG_ERR001
	End If
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Call asCreateJSON_MeisaiUpdate()


Function afUpdate_Main()
'************************************************************************
'*  関数名　　: Function afUpdate_Main() 
'*  機能概要　: メイン処理
'*  引数　　　: 
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴  : Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
	afUpdate_Main = False
	
	If apstrSourceId = "short_save" Then
	'--------------------------------------------------------
	'一時保存
	'--------------------------------------------------------
		'▼【ワーク削除】
		If apintNornalSetting = 1 Then
		'一般設定
			If Not(afDeleteWkTable(0)) Then
				Exit Function
			End If
		End If
		
		If apintRyugakuSetting = 1 Then
		'留学設定
			If Not(afDeleteWkTable(1)) Then
				Exit Function
			End If
		End If
		

		'▼【ワーク登録】
		If apintNornalSetting = 1 Then
		'一般設定
			If Not(afInserWkTable(0)) Then
				Exit Function
			End If
		End If
		
		If apintRyugakuSetting = 1 Then
		'留学設定
			If Not(afInserWkTable(1)) Then
				Exit Function
			End If
		End If
		
		apstrMessage = MSG_INF003 & "<BR><BR>" & P_CON_MSG_SHORT_FINISH
	Else
	'--------------------------------------------------------
	'一時削除
	'--------------------------------------------------------
		If apintNornalSetting = 1 Then
		'一般設定
			If Not(afShortDeleteWkTable(0)) Then
				Exit Function
			End If
		End If
		
		If apintRyugakuSetting = 1 Then
		'留学設定
			If Not(afShortDeleteWkTable(1)) Then
				Exit Function
			End If
		End If
		
		apstrMessage = MSG_INF002 & "<BR><BR>" & P_CON_MSG_SHORT_FINISH
	End If
	
	afUpdate_Main = True
	
End Function

Function afDeleteWkTable(ByVal vRyugakuFlg)
'************************************************************************
'*  関数名　　: Function afDeleteWkTable() 
'*  機能概要　: 一時保存(ワーク削除)
'*  引数　　　: vRyugakuFlg:0:一般設定、1:留学設定
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴  : Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
Dim xIdx
Dim xSql

	afDeleteWkTable = False

	xSql =  ""
	xSql = xSql & " DELETE FROM WM_企業年変形月労働時間 "
	xSql = xSql & " WHERE "
	xSql = xSql & " 	 SESSIONID = '" & Session.sessionid & "'"
	xSql = xSql & "  AND 作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "  AND サーバー名 = '" & cfGetServerName() &"'"
	xSql = xSql & "  AND 企業CD = " & Trim(CStr(Session("wk_ComCd")))
	xSql = xSql & "  AND 変形詳細ﾊﾟﾀｰﾝCD = " & apintPatternCD
	xSql = xSql & "  AND 年度 = " & apidSetteiYear
	xSql = xSql & "  AND 留学生ﾌﾗｸﾞ = " & vRyugakuFlg

	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "(meisai_Ajax_CommentRegist.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPortal_SessionID)
		Exit Function
	End If
	
	afDeleteWkTable = True
	
End Function

Function afInserWkTable(ByVal vRyugakuFlg)
'************************************************************************
'*  関数名　　: Function afInserWkTable() 
'*  機能概要　: 一時保存(ワーク登録)
'*  引数　　　: vRyugakuFlg:0:一般設定、1:留学設定
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴  : Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
Dim xIdx
Dim xSql
Dim xMonth

	afInserWkTable = False
	
	For xIdx = 0 To 11
		xMonth = apintStartMonth + CInt(xIdx)
		If xMonth > 12 Then
			xMonth = xMonth - 12
		End If
		
		xSql =  ""
		xSql = xSql & " INSERT INTO WM_企業年変形月労働時間 "
		xSql = xSql & "        ( "
		xSql = xSql & " 		SESSIONID"
		xSql = xSql & " 		,作成日時"
		xSql = xSql & " 		,サーバー名"
		xSql = xSql & " 		,企業CD"
		xSql = xSql & " 		,変形詳細ﾊﾟﾀｰﾝCD"
		xSql = xSql & " 		,年度"
		xSql = xSql & " 		,月"
		xSql = xSql & " 		,留学生ﾌﾗｸﾞ"
		xSql = xSql & " 		,シフト_社員労働時間"
		xSql = xSql & " 		,シフト_PA労働時間"
		xSql = xSql & " 		,勤怠_社員労働時間"
		xSql = xSql & " 		,勤怠_PA労働時間"
		xSql = xSql & " 		,労基限度_社員労働時間"
		xSql = xSql & " 		,労基限度_PA労働時間"
		xSql = xSql & " 		,削除ﾌﾗｸﾞ"
		xSql = xSql & "         ) "
		xSql = xSql & " VALUES( "
		xSql = xSql & " 	'" & Session.sessionid & "'"
		xSql = xSql & " 	    , '" & apstrCreateDate & "'"
		xSql = xSql & " 		, '" & cfGetServerName() &"'"
		xSql = xSql & " 		, " & Trim(CStr(Session("wk_ComCd")))
		xSql = xSql & " 		, " & apintPatternCD
		xSql = xSql & " 		, " & apidSetteiYear
		xSql = xSql & " 		, " & xMonth
		xSql = xSql & " 		, " & vRyugakuFlg
		If vRyugakuFlg = 0 Then
		'一般設定
			xSql = xSql & " 		, " & aparrSyainValue_Shift(xIdx)
			xSql = xSql & " 		, " & aparrPAValue_Shift(xIdx)
			xSql = xSql & " 		, " & aparrSyainValue_Kintai(xIdx)
			xSql = xSql & " 		, " & aparrPAValue_Kintai(xIdx)
			xSql = xSql & " 		, " & aparrSyainValue_Rouki(xIdx)
			xSql = xSql & " 		, " & aparrPAValue_Rouki(xIdx)
		Else
		'留学設定
			xSql = xSql & " 		, " & aparrRyugakuValue_Shift(xIdx)
			xSql = xSql & " 		, 0" 
			xSql = xSql & " 		, " & aparrRyugakuValue_Kintai(xIdx)
			xSql = xSql & " 		, 0"
			xSql = xSql & " 		, " & aparrRyugakuValue_Rouki(xIdx)
			xSql = xSql & " 		, 0"
		End If
		xSql = xSql & " 		, 0"
		xSql = xSql & "       ) "
	
		'SQL実行
		objconn.execute xSql
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "(meisai_Ajax_CommentRegist.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPortal_SessionID)
			Exit Function
		End If
	Next
	
	afInserWkTable = True
	
End Function

Function afShortDeleteWkTable(ByVal vRyugakuFlg)
'************************************************************************
'*  関数名　　: Function afShortDeleteWkTable() 
'*  機能概要　: 一時削除
'*  引数　　　: vRyugakuFlg:0:一般設定、1:留学設定
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴  : Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
Dim xIdx
Dim xSql

	afShortDeleteWkTable = False
	
	xSql =  ""
	xSql = xSql & " UPDATE WM_企業年変形月労働時間 "
	xSql = xSql & " SET "
	xSql = xSql & "     削除ﾌﾗｸﾞ = 1"
	xSql = xSql & " WHERE "
	xSql = xSql & " 	 SESSIONID = '" & Session.sessionid & "'"
	xSql = xSql & "  AND 作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "  AND サーバー名 = '" & cfGetServerName() &"'"
	xSql = xSql & "  AND 企業CD = " & Trim(CStr(Session("wk_ComCd")))
	xSql = xSql & "  AND 変形詳細ﾊﾟﾀｰﾝCD = " & apintPatternCD
	xSql = xSql & "  AND 年度 = " & apidSetteiYear
	xSql = xSql & "  AND 留学生ﾌﾗｸﾞ = " & vRyugakuFlg

	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "(meisai_Ajax_CommentRegist.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPortal_SessionID)
		Exit Function
	End If

	afShortDeleteWkTable = True
	
End Function

Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************

	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
"strResultMessage"  : "<% = apstrMessage %>"
}
<%
End Sub
%>