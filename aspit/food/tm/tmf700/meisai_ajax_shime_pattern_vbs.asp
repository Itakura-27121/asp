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
<!--#INCLUDE FILE="../tmf700/const.asp"-->
<!--#INCLUDE FILE="../tmf700/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf700/shime_pattern.asp"-->
<!--#INCLUDE FILE="../tmf700/meisai_ajax_shime_pattern_html.asp"-->
<!--#INCLUDE FILE="../tmf700/meisai_ajax_shime_pattern_js.asp"-->

<%
'************************************************************************
'*  ファイル名  : meisai_ajax_shime_pattern_vbs.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
	'■変数宣言
	Dim aparrShimePatternCd				'締設定パターンCD(配列)
	Dim aparrShimePatternMei			'締設定パターン名称(配列)
	Dim objBASP
	
	Dim aparrHachubi
	Dim aparrHachujikan
	Dim apintSyukujituHachuNohin
		
On Error Resume Next
	
On Error GoTo 0
	'--------------------------------------------------------
	' 引継情報の設定
	'--------------------------------------------------------
	call asSetShimeSetteiPatternRequestValue
	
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
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMeisai_ajaxMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Call asCreateHtml_ShimePatternControl()
	
Sub asMeisai_ajaxMain()
	'--------------------------------------------------------
	' データ取得処理を実行
	'--------------------------------------------------------
On Error Resume Next

    Select Case CInt(Request("intShoriMode"))
    Case P_CON_SHORI_MODE_SHIME_SETTEI_PATTERN_REGIST    
    '◆登録画面表示時
		'締設定補助パターンを取得
		if afGetShimeSetteiHojoPattern()=false then
			exit sub
		end if
		
    Case P_CON_SHORI_MODE_SHIME_SETTEI_PATTERN_REGIST_REGIST    
    '◆登録画面登録時
		'締設定補助パターンを登録
		if afDelInsShimePattern()=false then
			xintKensaku = P_CON_MEISAI_KENSAKU_ERROR2
			exit sub
		end if
	
    Case P_CON_SHORI_MODE_SHIME_SETTEI_PATTERN_MODIFY
    '◆修正画面表示時
		'締設定補助パターンを取得
		if afGetShimeSetteiHojoPattern()=false then
			exit sub
		end if
		
    End Select
    
On Error GoTo 0
	
End Sub

'************************************************************************
'*  関数名      : asSetShimeSetteiPatternRequestValue
'*  機能概要    : 引き継ぎ値を変数にセットする
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Sub asSetShimeSetteiPatternRequestValue()
	
	'■共通
	apstrLogName                = cfRequestToCStr("strLogName")
	
    Select Case CInt(Request("intShoriMode"))
    Case P_CON_SHORI_MODE_SHIME_SETTEI_PATTERN_REGIST    
    '◆登録画面表示時
		
    Case P_CON_SHORI_MODE_SHIME_SETTEI_PATTERN_REGIST_REGIST    
    '◆登録画面登録時    
    	aparrShimePatternCd 				= split(request("intShimePatternCDCsv"),",")	'締設定パターンCD
		Set objBASP = Server.CreateObject("BASP21")
		aparrShimePatternMei    			= split(objBASP.Base64(Request("strShimePatternMeiCsv"), 5),",")	'基本発注先設定営業所名
		Set objBASP = Nothing
    	aparrHachubi0 						= split(request("strHachubi0Csv"),",")			'発注締日0
    	aparrHachubi1 						= split(request("strHachubi1Csv"),",")			'発注締日1
    	aparrHachubi2 						= split(request("strHachubi2Csv"),",")			'発注締日2
    	aparrHachubi3 						= split(request("strHachubi3Csv"),",")			'発注締日3
    	aparrHachubi4 						= split(request("strHachubi4Csv"),",")			'発注締日4
    	aparrHachubi5 						= split(request("strHachubi5Csv"),",")			'発注締日5
    	aparrHachubi6 						= split(request("strHachubi6Csv"),",")			'発注締日6
    	aparrHachujikan0 					= split(request("strHachujikan0Csv"),",")		'発注締時間0
    	aparrHachujikan1 					= split(request("strHachujikan1Csv"),",")		'発注締時間1
    	aparrHachujikan2 					= split(request("strHachujikan2Csv"),",")		'発注締時間2
    	aparrHachujikan3 					= split(request("strHachujikan3Csv"),",")		'発注締時間3
    	aparrHachujikan4 					= split(request("strHachujikan4Csv"),",")		'発注締時間4
    	aparrHachujikan5 					= split(request("strHachujikan5Csv"),",")		'発注締時間5
    	aparrHachujikan6 					= split(request("strHachujikan6Csv"),",")		'発注締時間6
    	aparrSyukujituHachuNohin 			= split(request("intChkSyukujituHachuNohinCsv"),",")		'祝日発注納品
	
    Case P_CON_SHORI_MODE_SHIME_SETTEI_PATTERN_MODIFY
    '◆修正画面表示時
   		aparrHachubi    					= split(request("arrIntHachubi"),",")			'発注締日
    	aparrHachujikan 					= split(request("arrStrHachujikan"),",")		'発注締時間
    	apintSyukujituHachuNohin 			= request("intChkSyukujituHachuNohin")			'祝日発注納品
    End Select
    	
End Sub

Sub asCreateHtml_ShimePatternControl()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ShimePatternControl()
'*  機能概要    : 明細画面のHTML出力判断
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************

	Response.Clear()
	Select Case xintKensaku
		Case P_CON_MEISAI_KENSAKU_ERROR		'エラー発生
			call asCreateHtml_Error
		Case P_CON_MEISAI_KENSAKU_ERROR2	'エラー発生(コールバック処理にて表示)
			Response.Write("err")
		Case P_CON_MEISAI_KENSAKU_NONE		'検索結果無し
			Response.Write("data_none")
		Case P_CON_MEISAI_UPDATE_DATA_NONE	'更新データ無し
			Response.Write("update_data_none")
		Case else	'検索成功
		
		    Select Case CInt(Request("intShoriMode"))
			    Case P_CON_SHORI_MODE_SHIME_SETTEI_PATTERN_REGIST
    			'◆登録画面表示時
					call asCreateHtml_ShimePatternRegist
					
			    Case P_CON_SHORI_MODE_SHIME_SETTEI_PATTERN_REGIST_REGIST 
    			'◆登録画面登録時
				
				Case P_CON_SHORI_MODE_SHIME_SETTEI_PATTERN_MODIFY
    			'◆修正画面表示時
					call asCreateHtml_ShimePatternModify
		    
		    End Select
	End Select
end sub

function afDelInsShimePattern()
'************************************************************************
'*	ファイル名	: Sub afDelInsShimePattern
'*	版数		: 001
'*	機能概要	: M_仕入先発注_締設定補助パターン削除-登録
'*	備考		:
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xIdx
Dim xRenban
Dim xHachujikan0
Dim xHachujikan1
Dim xHachujikan2
Dim xHachujikan3
Dim xHachujikan4
Dim xHachujikan5
Dim xHachujikan6

	afDelInsShimePattern = False

	on error resume next
	
	'●●●トランザクション●●●
	objConn.BeginTrans
	
	Set xParameterList = New ParameterList
	
	'M_仕入先発注_締設定補助パターン削除
	xSql = ""
	xSql = xSql & " DELETE FROM M_仕入先発注_締設定補助パターン "
	xSql = xSql & " WHERE [仕入先CD] = ? "
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
	xSql = xSql & "   AND [営業所CD] = ? "
    Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)   '営業所CD
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afDelInsShimePattern(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
        	objConn.RollbackTrans
			Exit Function
		End If
	End If
	
	xRenban = 1
	
	'M_仕入先発注_締設定補助パターン登録
	for xIdx = 0 to 4
	
		if aparrShimePatternMei(xIdx) <> "" then
		
			xParameterList.Clear()

			xHachujikan0 = ""
			xHachujikan1 = ""
			xHachujikan2 = ""
			xHachujikan3 = ""
			xHachujikan4 = ""
			xHachujikan5 = ""
			xHachujikan6 = ""

			if (aparrHachujikan0(xIdx)) <> "" then
				if cint(left (aparrHachujikan0(xIdx),2)) >= 24 then
					xHachujikan0 = right("00" & cstr(cint(left (aparrHachujikan0(xIdx),2)) -24),2) & right(aparrHachujikan0(xIdx),3)
				else
					xHachujikan0 = aparrHachujikan0(xIdx)
				end if
			end if
			if (aparrHachujikan1(xIdx)) <> "" then
				if cint(left (aparrHachujikan1(xIdx),2)) >= 24 then
					xHachujikan1 = right("00" & cstr(cint(left (aparrHachujikan1(xIdx),2)) -24),2) & right(aparrHachujikan1(xIdx),3)
				else
					xHachujikan1 = aparrHachujikan1(xIdx)
				end if
			end if
			if (aparrHachujikan2(xIdx)) <> "" then
				if cint(left (aparrHachujikan2(xIdx),2)) >= 24 then
					xHachujikan2 = right("00" & cstr(cint(left (aparrHachujikan2(xIdx),2)) -24),2) & right(aparrHachujikan2(xIdx),3)
				else
					xHachujikan2 = aparrHachujikan2(xIdx)
				end if
			end if
			if (aparrHachujikan3(xIdx)) <> "" then
				if cint(left (aparrHachujikan3(xIdx),2)) >= 24 then
					xHachujikan3 = right("00" & cstr(cint(left (aparrHachujikan3(xIdx),2)) -24),2) & right(aparrHachujikan3(xIdx),3)
				else
					xHachujikan3= aparrHachujikan3(xIdx)
				end if
			end if
			if (aparrHachujikan4(xIdx)) <> "" then
				if cint(left (aparrHachujikan4(xIdx),2)) >= 24 then
					xHachujikan4 = right("00" & cstr(cint(left (aparrHachujikan4(xIdx),2)) -24),2) & right(aparrHachujikan4(xIdx),3)
				else
					xHachujikan4 = aparrHachujikan4(xIdx)
				end if
			end if
			if (aparrHachujikan5(xIdx)) <> "" then
				if cint(left (aparrHachujikan5(xIdx),2)) >= 24 then
					xHachujikan5 = right("00" & cstr(cint(left (aparrHachujikan5(xIdx),2)) -24),2) & right(aparrHachujikan5(xIdx),3)
				else
					xHachujikan5 = aparrHachujikan5(xIdx)
				end if
			end if
			if (aparrHachujikan6(xIdx)) <> "" then
				if cint(left (aparrHachujikan6(xIdx),2)) >= 24 then
					xHachujikan6 = right("00" & cstr(cint(left (aparrHachujikan6(xIdx),2)) -24),2) & right(aparrHachujikan6(xIdx),3)
				else
					xHachujikan6 = aparrHachujikan6(xIdx)
				end if
			end if
	
			xSql = ""
			xSql = xSql & "INSERT INTO M_仕入先発注_締設定補助パターン ("
			xSql = xSql & "     [仕入先CD] "
			xSql = xSql & "   , [営業所CD] "
			xSql = xSql & "   , [パターンCD] "
			xSql = xSql & "   , [パターン名称] "
			xSql = xSql & "   , [月曜納品リードタイム] "
			xSql = xSql & "   , [火曜納品リードタイム] "
			xSql = xSql & "   , [水曜納品リードタイム] "
			xSql = xSql & "   , [木曜納品リードタイム] "
			xSql = xSql & "   , [金曜納品リードタイム] "
			xSql = xSql & "   , [土曜納品リードタイム] "
			xSql = xSql & "   , [日曜納品リードタイム] "
			xSql = xSql & "   , [月曜発注締時間] "
			xSql = xSql & "   , [火曜発注締時間] "
			xSql = xSql & "   , [水曜発注締時間] "
			xSql = xSql & "   , [木曜発注締時間] "
			xSql = xSql & "   , [金曜発注締時間] "
			xSql = xSql & "   , [土曜発注締時間] "
			xSql = xSql & "   , [日曜発注締時間] "
			xSql = xSql & "   , [祝日受注配送フラグ] "
			xSql = xSql & "   , [ﾕｰｻﾞID] "
			xSql = xSql & "   , [更新日付] "
			xSql = xSql & ") VALUES (  "
			xSql = xSql & "  ?"
    		Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
			xSql = xSql & ",?"
    		Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)   '営業所CD
			xSql = xSql & ",?"
    		Call xParameterList.AddNumeric(xRenban, 1, 0)   			'パターンCD
			xSql = xSql & ",?"
			Call xParameterList.AddVarchar(aparrShimePatternMei(xIdx), 50)	'パターン名称
			xSql = xSql & ",?"
			Call xParameterList.AddNumeric(aparrHachubi0(xIdx), 1, 0)
			xSql = xSql & ",?"
			Call xParameterList.AddNumeric(aparrHachubi1(xIdx), 1, 0)
			xSql = xSql & ",?"
			Call xParameterList.AddNumeric(aparrHachubi2(xIdx), 1, 0)
			xSql = xSql & ",?"
			Call xParameterList.AddNumeric(aparrHachubi3(xIdx), 1, 0)
			xSql = xSql & ",?"
			Call xParameterList.AddNumeric(aparrHachubi4(xIdx), 1, 0)
			xSql = xSql & ",?"
			Call xParameterList.AddNumeric(aparrHachubi5(xIdx), 1, 0)
			xSql = xSql & ",?"
			Call xParameterList.AddNumeric(aparrHachubi6(xIdx), 1, 0)
			xSql = xSql & ",?"
			Call xParameterList.AddVarchar(xHachujikan0, 5)
			xSql = xSql & ",?"
			Call xParameterList.AddVarchar(xHachujikan1, 5)
			xSql = xSql & ",?"
			Call xParameterList.AddVarchar(xHachujikan2, 5)
			xSql = xSql & ",?"
			Call xParameterList.AddVarchar(xHachujikan3, 5)
			xSql = xSql & ",?"
			Call xParameterList.AddVarchar(xHachujikan4, 5)
			xSql = xSql & ",?"
			Call xParameterList.AddVarchar(xHachujikan5, 5)
			xSql = xSql & ",?"
			Call xParameterList.AddVarchar(xHachujikan6, 5)
			xSql = xSql & ",?"
			Call xParameterList.AddNumeric(aparrSyukujituHachuNohin(xIdx), 1, 0)
			xSql = xSql & ",?"
			Call xParameterList.AddVarchar(Session("LogonID"), 8)		'ﾕｰｻﾞID
			xSql = xSql & ",?"
		    Call xParameterList.AddVarchar(cfSetDatetime(), 19)			'更新日付
			xSql = xSql & ")"
			
			'SQL実行
			If xSql <> "" Then
				If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afDelInsShimePattern(meisai_ajax_update_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
					Set xParameterList = Nothing
		        	xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
					objConn.RollbackTrans
					Exit Function
				End If
			End If
			
			xRenban = xRenban + 1
	
		end if
	
	next
	
	Set xParameterList = Nothing
		
	'●●●コミット●●●
	objConn.CommitTrans
	
	afDelInsShimePattern = true
end function
%>