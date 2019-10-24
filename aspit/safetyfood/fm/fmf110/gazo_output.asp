<%@ LANGUAGE="VBSCRIPT" %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名		: gazo_output.asp
'*  版数            : 001
'*  機能概要        : 画像を表示
'*  備考            :
'*  更新履歴        : 2009/11/04 Ver 9.11.04 新規作成  by 池松
'*　　　　　　　　　: 2010/11/09 Rev 10.11.9 履歴画像・企業ﾛｸﾞｲﾝ時画像を表示するように修正　by 神田
'************************************************************************
%>

<%
	Dim xSql		'SQL 
	Dim xTemp
	Dim xData()
	Dim xTblName	'ﾃｰﾌﾞﾙ名
	Dim xClmName	'項目名
	
	
	Response.Expires = 0
	Response.Buffer = TRUE
	Response.Clear

	Response.ContentType = "image/gif"
	
	'DB接続
	If Not cfConnectDatabase Then
		Call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(gazo_output.asp):" & err.Description, "Error","fmf110")
		Response.Write("データベースエラー")
	End If


	'***** ﾃｰﾌﾞﾙ名と項目名をｾｯﾄ *****	
	If Request("KigyoFlag") Then
		xClmName = "企業CD"
		xTblName = "M_FDB画像情報_企業"
	Else
		xClmName = "業者CD"
		xTblName = "M_FDB画像情報"
	End If
	
	If Request("ChangeDate") <> "" Then
		xTblName =  Replace(xTblName, "M_", "M_履歴_")
	End If
	
	'***** SQL作成 *****
	xSql = ""
	xSql = xSql & "SELECT 画像ファイル"
	xSql = xSql & "  FROM " & xTblName
	xSql = xSql & " WHERE " & xClmName & " = " & Request("GyosyaCd")
	xSql = xSql & "   AND メーカーコード = '" & Request("MakerCd") & "'"
	xSql = xSql & "   AND メーカープライベートコード = '" & Request("MakerPrvCd") & "'"
	xSql = xSql & "   AND 共通商品コード = '" & Request("ComItemCd") & "'"
	xSql = xSql & "   AND 画像区分 = '" & Request("GazoKbn") & "'" 
	If Request("ChangeDate") <> "" Then	'履歴ﾃｰﾌﾞﾙ時
	xSql = xSql & "   AND 変更日付='" & Request("ChangeDate") & "'"
	End If		
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xData, True)
		Case SQL_NG
			call csOutputLogTxt(err.number, "SQLｴﾗｰ(gazo_output.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf110")
			Response.Write "異常終了"	
		Case SQL_DATA_NONE
			Response.Write xSql
			Response.Write("表示する画像はありません")
		Case SQL_SUCCESS
			Response.BinaryWrite xData(0, 0)
	End Select
	
	Response.End
%>