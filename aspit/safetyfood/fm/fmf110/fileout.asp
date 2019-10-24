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
'*  ファイル名      : fileout.asp
'*  版数            : 001
'*  機能概要        : 画像を表示
'*  備考            :
'*  更新履歴        : 2008/12/18 Rev 8.12.18 新規作成  by 土井
'*                  : 2009/04/09 Rev 9.4.9 メーカー対応  by 土井
'************************************************************************
%>

<%
	Dim xSql		'SQL 
	Dim xTemp
	Dim xData()
	Dim xstrTbl
	Dim xstrClm
	
	Response.Expires = 0
	Response.Buffer = TRUE
	Response.Clear
	
	Response.ContentType = "image/gif"
	
	'DB接続
	If Not cfConnectDatabase Then
		Call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(fileout.asp):" & err.Description, "Error","fmf110")
		Response.Write("データベースエラー")
	End If
	
	'テーブル名、項目名設定
	If Trim(CStr(Request("OwnFlg"))) = "1" Then
		'企業
		xstrClm = "企業CD"
		If Trim(CStr(Request("ChangeDate"))) = "" Then
			xstrTbl = "M_FDB画像情報_企業"
		Else
			xstrTbl = "M_履歴_FDB画像情報_企業"
		End If
	Else
		'業者
		xstrClm = "業者CD"
		If Trim(CStr(Request("ChangeDate"))) = "" Then
			xstrTbl = "M_FDB画像情報"
		Else
			xstrTbl = "M_履歴_FDB画像情報"
		End If
	End If
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT 画像ファイル"
	xSql = xSql & "  FROM " & xstrTbl
	xSql = xSql & " WHERE " & xstrClm & " = " & Request("GyosyaCd")
	xSql = xSql & "   AND メーカーコード = '" & Request("MakerCd") & "'"
	xSql = xSql & "   AND メーカープライベートコード = '" & Request("MakerPrvCd") & "'"
	xSql = xSql & "   AND 共通商品コード = '" & Request("ComItemCd") & "'"
	xSql = xSql & "   AND 画像区分 = '" & Request("GazouKbn") & "'"  
	If Trim(CStr(Request("ChangeDate"))) <> "" Then
		xSql = xSql & "   AND 変更日付 = '" & Request("ChangeDate") & "'"  
	End If
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xData, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "SQLｴﾗｰ(fileout.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf110")
			Response.Write "異常終了"	
		Case SQL_DATA_NONE
			Response.Write("表示する画像はありません")
		Case SQL_SUCCESS
			Response.BinaryWrite xData(0, 0)
	End Select
	
	Response.Flush
	Response.End
%>