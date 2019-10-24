<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common_t/include.asp"-->
<%
'コメント類を除去
Response.Clear()

'パスワードチェック
Dim xSql
Dim xTempCnt
Dim xTempTbl()
Dim xReturnCode

'SQL作成
xSql = ""
xSql = xSql & "SELECT ﾊﾟｽﾜｰﾄﾞ, 0 AS 順位"
xSql = xSql & "  FROM M_ﾒﾆｭｰ使用権限ﾊﾟｽﾜｰﾄﾞ"
xSql = xSql & " WHERE 利用者区分 = 4"
xSql = xSql & "   AND 企業CD = " & Request("hidKigyoCd")
xSql = xSql & "   AND 店舗CD IN (0, " & Request("hidTenpoCd") & ")"
xSql = xSql & " ORDER BY"
xSql = xSql & "       店舗CD DESC"
'SQL実行
Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
	Case SQL_SUCCESS
		If Trim(CStr(xTempTbl(0,0))) = Request("hidPass") Then
			xReturnCode = 1
		Else
			xReturnCode = 0
		End If
	Case SQL_DATA_NONE
		xReturnCode = 10
	Case Else
		Call csOutputLogTxt(err.number, "autorization.asp:" & err.Description & "【SQL】" & xSql, "Error", "sys_portal")	
		xReturnCode = 99
End Select	

'値の返却
'	0 :認証失敗(パスワード間違い)
'	1 :認証成功
'	10:パスワード情報無し
'	99:DBエラー
Response.Write(xReturnCode)

%>
