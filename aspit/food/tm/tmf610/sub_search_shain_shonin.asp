<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="0common_vbscript.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<%
'************************************************************************
'*	ファイル名		: sub_search_shain_shonin.asp
'*	機能概要		: 従業員検索画面の承認処理
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*	        		: Rev 11.9.6 セッションチェック追加 by 池松
'*                  : Rev 15.11.17  エラー検知対応 by 力久
'************************************************************************
	
	'セッションチェック
	If Not(cfValidateSessionConnection) Then
	Else
		Call asSearchShain_MessageHtml(afUpdate_Shain_Shonin())
	End If
	
Function afUpdate_Shain_Shonin()
'************************************************************************
'*	関数名			: Function afUpdate_Shain_Shonin
'*	機能概要		: M_社員の更新（承認処理）
'*	引数			: なし
'*	戻り値			: 結果メッセージ
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*                  : Rev 15.11.17  エラー検知対応 by 力久
'************************************************************************
Dim xCheckedList
Dim xTempSet
Dim xKigyoCd
Dim xShainCd
Dim xIdx
Dim xRecCnt
Dim xResultCode

	If agblnDummyMode Then
		'ダミー時は処理なし
		afUpdate_Shain_Shonin = "ダミー時は処理なし"
		Exit Function
	End If
	
	xCheckedList = Split(Trim(CStr(Request("CheckedList"))), ",")
	If UBound(xCheckedList) < 0 Then
		afUpdate_Shain_Shonin = "承認対象がありません"
		Exit Function
	End If
	
	'DB接続
	If Not(cfConnectDatabase) Then
		afUpdate_Shain_Shonin = MSG_ERR001
		'エラーログ
		Call csOutputLogTxt(err.number, "afUpdate_Shain_Shonin(sub_search_shain_shonin.asp):" & err.Description, "Error", SESSION("PROCID"))
		Exit Function
	End If
	
	objConn.BeginTrans
	
	For xIdx = LBound(xCheckedList) To UBound(xCheckedList)
		xTempSet = Split(xCheckedList(xIdx), ":")
		xKigyoCd = xTempSet(0)
		xShainCd = xTempSet(1)
		'SQL文
		xStr = "UPDATE [M_社員]"
		xStr = xStr & " SET"
		xStr = xStr & "  [本部承認区分] = 1"
		xStr = xStr & ", [ﾕｰｻﾞID] = '" & Session("LogonID") & "'"
		xStr = xStr & ", [更新日付] = '" & cfSetDatetime() & "'"
		xStr = xStr & " WHERE [企業CD] = " & xKigyoCd
		xStr = xStr & "   AND [社員CD] = " & xShainCd
		
		'UPDATE実行
        xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdate_Shain_Shonin(sub_search_shain_shonin.asp)", SESSION("PROCID"), agblnDegugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
			'DBエラー発生時
            If cfSystemRetryPossible(xResultCode) Then
			    afUpdate_Shain_Shonin = MSG_ERR001
            Else
			    afUpdate_Shain_Shonin = MSG_ERR057
            End If
			Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
			Exit Function
        End Select
		
		Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	Next
	
	objConn.CommitTrans
	
	'DB切断
	Call cfCloseDatabase
	
	afUpdate_Shain_Shonin = "承認が終了しました"
	
End Function

Sub asSearchShain_MessageHtml(xstrMessage)
'************************************************************************
'*	関数名			: Sub asSearchShain_MessageHtml
'*	機能概要		: 承認処理結果メッセージHTMLを出力
'*	引数			: xstrMessage：メッセージ
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'************************************************************************
%>
<div id="divShoninhResult">
	<table width="100%">
	<tr height="80px">
		<td width="100%" align="center" valign="middle">
			<span style="color: red; font-weight: bold;"><% = xstrMessage %></span>
		</td>
	</tr>
	</table>
</div>
<%
End Sub
%>
