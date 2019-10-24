   <%@ LANGUAGE="VBSCRIPT" %>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : listfileout.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 画像表示
'*  備考　　　　　:
'*  更新履歴　	  : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'*  更新履歴　	  : 2009/11/11 Rev 9.11.11 企業対応  by Seike
'************************************************************************
	Response.Expires = 0
	Response.Buffer = true
	Response.Clear

	Response.ContentType = "image/jpeg"

 Dim xobjRs
 Dim xSql

	Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL   
	if not(cfConnectDatabase) then	    'データベース接続
		call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(listfileout.asp)" & err.Description, "Error","fmf030")
	end if
 	if Request("hidKigyoflg") = 1 then
 		xSql = "SELECT 画像ファイル FROM M_FDB画像情報_企業 "
 		xSql = xSql & "WHERE 企業CD=" & request("hidGyosyaCd") & " AND "
 	else
		xSql = "SELECT 画像ファイル FROM M_FDB画像情報 "
		xSql = xSql & "WHERE 業者CD=" & request("hidGyosyaCd") & " AND "
	end if
	
	xSql = xSql & "メーカーコード='" & request("hidMakerCd") & "' AND "
	xSql = xSql & "メーカープライベートコード='" & request("hidMakerPriCd") & "' AND "
	xSql = xSql & "共通商品コード='" & request("hidComItemCd") & "' AND "
	xSql = xSql & "画像区分='G01'"
	
	Set xobjRs = objConn.Execute(xSql)
	
	Response.BinaryWrite xobjRs("画像ファイル")
	Response.End
	
	set xobjRs = nothing
   
%>