<%@ Language=VBScript %>
<%
'************************************************************************
'*  ファイル名      : download.asp
'*  版数            : 001
'*  機能概要        : ファイルダウンロード処理
'*  備考            :
'*  更新履歴        : 2008/12/18 Ver 8.12.18 新規作成  by 土井
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp" -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<%
Dim FileNm			'ダウンロード対象ファイル名
Dim Buffer
Dim FSO				'FileSystemObject
Dim xSql
Dim xTemp
Dim xData()
Dim xResult
Dim baspobj
Dim xFileName

'On error resume next

	'afFileDL=false
	
	'Rev 9.11.4 hashimoto---s
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	'Rev 9.11.4 hashimoto---e
	
	'DL対象のﾌｧｲﾙ情報取得
	if not(cfConnectDatabase) then  'データベース接続
		call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(download.asp):" & err.Description, "Error","fmf020")
		Response.end
	end if

	xSql = "SELECT 画像ファイル, 拡張子 FROM WM_FDB画像情報 WHERE SESSIONID='" & Session.SessionID & "' "
	xSql = xSql & "AND 業者CD=" & SESSION("Wk_ComCd") & " "
	'Rev 9.11.4 hashimoto---s
	'xSql = xSql & "AND メーカーコード='" & SESSION("Wk_MakerCd") & "' "
	'xSql = xSql & "AND メーカープライベートコード='" & SESSION("Wk_MakerPrvCd") & "' "
	'xSql = xSql & "AND 共通商品コード='" & SESSION("Wk_CmGoodsCd") & "' "
	xSql = xSql & "AND メーカーコード='" & Request("wkMakerCd") & "' "
	xSql = xSql & "AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "' "
	xSql = xSql & "AND 共通商品コード='" & Request("wkCmGoodsCd") & "' "
	'Rev 9.11.4 hashimoto---e
	xSql = xSql & "AND 画像区分='G09'" 
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG
		call csOutputLogTxt(err.number, "SQLｴﾗｰ(download.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")	
	case SQL_DATA_NONE
	
	case SQL_SUCCESS
		'Rev 9.11.4 hashimoto---s
		'xFileName = SESSION("Wk_MakerCd") & SESSION("Wk_MakerPrvCd") & SESSION("Wk_CmGoodsCd") & "G09." & xData(1,0)
		xFileName = Request("wkMakerCd") & Request("wkMakerPrvCd") & Request("wkCmGoodsCd") & "G09." & xData(1,0)
		'Rev 9.11.4 hashimoto---e
		set baspobj = Server.CreateObject("BASP21")
		'Response.HeaderEncoding = Text.Encoding.GetEncoding("shift-jis") 
		'Response.ContentType = "application/octet-stream" 
		Response.ContentType = "application/octet-stream;name=" & xFileName
		Response.AddHeader "Content-Disposition","attachment;filename=" & xFileName
		Response.AddHeader "Content-Length", ubound(xData(0,0))+1
		Response.BinaryWrite(xData(0,0))
		Response.Flush
		Response.End
		set baspobj=nothing

	end select
	 %>