<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="crwcommon.asp"-->
<%
'************************************************************************
'*  ファイル名　  : fileup_execute.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ファイルアップロード処理
'*  備考　　　　　: FDB商品情報登録画面
'*  更新履歴　　  : 2008/12/18 Rev 8.12.18 新規作成  by 土井
'*          　　  : 2009/04/09 Rev 9.4.9 メーカー対応  by 土井
'************************************************************************
%>
<html>
<head>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<base target="_top">
</head>
<script language="JavaScript">
<!--


//-->
</script>
<script language="JavaScript1.2" fptype="dynamicanimation" src="../../../food/common/animate.js">
</script>

<%
	call asMain()
	
	call cfCloseDatabase

sub asMain()

Dim b
Dim gazoData
Dim baspobj
Dim cntest
Dim aaa
Dim xSql
Dim xfilename
Dim apGyosyaCD
Dim xResult
Dim xCount
Dim xData()
Dim xFlg
Dim agKanrenUserID

on error resume next

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	if not(cfConnectDatabase) then  'データベース接続
		call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(fileup_execute.asp):" & err.Description, "Error","fmf020")
		Response.Write("ファイルのアップロード処理に失敗しました。")
		Response.End
	end if

	'仕入先ﾛｸﾞｲﾝ時、関連ﾕｰｻﾞIDの存在ﾁｪｯｸ
	if cstr(SESSION("wk_ComType")) = CON_SIIRE then
		agKanrenUserID = asGetKanrenUserId()
	end if
	
	'業者CD設定
	if cstr(SESSION("wk_ComType")) = CON_MAKERKBN or agKanrenUserID<>"" then
		apGyosyaCD = 0
	else
		apGyosyaCD = SESSION("wk_ComCD")
	end if
	
	b=Request.BinaryRead(Request.TotalBytes)
	
	set baspobj = Server.CreateObject("BASP21")
	gazoData=baspobj.FormBinary(b,"uploadfile")
	aaa=baspobj.FormFileName(b,"uploadfile",0)
	if aaa="" then
		Response.end
	end if
	
	xfilename = right(aaa,3)
	
	Set cntest=server.CreateObject ("ADODB.command")
	
	'InsertかUpdateか判定
	select case SESSION("Wk_Kubun")
	case "09","10"
		xSql = "SELECT * FROM WM_FDB商品情報_品質詳細"
		xSql = xSql & " WHERE SESSIONID = " & Session.SessionID
		xSql = xSql & " AND 作成日時 = '" & SESSION("Wk_WkTime") & "'"
		xResult = cfMkArraySearchData(xSql,xCount,xData,false)
		select case xResult
		case SQL_NG		  '異常終了
		call csOutputLogTxt(err.number, "(fileup_execute.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		case SQL_DATA_NONE 'データ無し
			xFlg=0
		case SQL_SUCCESS '成功
			xFlg=1
		end select
	case "99"
		xSql = "SELECT * FROM WM_FDBASPIT使用期間"
		xSql = xSql & " WHERE SESSIONID = " & Session.SessionID
		xSql = xSql & " AND 作成日時 = '" & SESSION("Wk_WkTime") & "'"
		xResult = cfMkArraySearchData(xSql,xCount,xData,false)
		select case xResult
		case SQL_NG		  '異常終了
		call csOutputLogTxt(err.number, "(fileup_execute.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		case SQL_DATA_NONE 'データ無し
			xFlg=0
		case SQL_SUCCESS '成功
			xFlg=1
		end select
	case else
		xSql = "SELECT * FROM WM_FDB画像情報"
		xSql = xSql & " WHERE SESSIONID = " & Session.SessionID
		xSql = xSql & " AND 作成日時 = '" & SESSION("Wk_WkTime") & "'"
		xSql = xSql & " AND 画像区分 = 'G" &  SESSION("Wk_Kubun") & "'"
		xResult = cfMkArraySearchData(xSql,xCount,xData,false)
		select case xResult
		case SQL_NG		  '異常終了
		call csOutputLogTxt(err.number, "(fileup_execute.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		case SQL_DATA_NONE 'データ無し
			xFlg=0
		case SQL_SUCCESS '成功
			xFlg=1
		end select
	end select
	
	if xFlg=0 then
	 
		'画像ﾃﾞｰﾀInsert
		select case SESSION("Wk_Kubun")
		case "09"
			xSql = "INSERT INTO WM_FDB商品情報_品質詳細(SESSIONID, 作成日時, 業者CD, メーカーコード, メーカープライベートコード, "
			xSql = xSql & "共通商品コード, 製造工程図, [製造工程図_拡張子], ﾕｰｻﾞID, 更新日付) "
			xSql = xSql & "VALUES('" & Session.SessionID & "','" & SESSION("Wk_WkTime") & "'," & apGyosyaCD & ","
			xSql = xSql & "'','','',"
			if agKanrenUserID<>"" then
				xSql = xSql & "?,'" & xfilename & "', '" & agKanrenUserID & "','" & Now() & "')"
			else
				xSql = xSql & "?,'" & xfilename & "', '" & Session("LogonID") & "','" & Now() & "')"
			end if
		case "10"
			xSql = "INSERT INTO WM_FDB商品情報_品質詳細(SESSIONID, 作成日時, 業者CD, メーカーコード, メーカープライベートコード, "
			xSql = xSql & "共通商品コード, 品質規格と管理基準, [品質規格と管理基準_拡張子], ﾕｰｻﾞID, 更新日付) "
			xSql = xSql & "VALUES('" & Session.SessionID & "','" & SESSION("Wk_WkTime") & "'," & apGyosyaCD & ","
			xSql = xSql & "'','','',"
			if agKanrenUserID<>"" then
				xSql = xSql & "?,'" & xfilename & "', '" & agKanrenUserID & "','" & Now() & "')"
			else
				xSql = xSql & "?,'" & xfilename & "', '" & Session("LogonID") & "','" & Now() & "')"
			end if
		case "99"
			xSql = "INSERT INTO WM_FDBASPIT使用期間(SESSIONID, 作成日時, 業者CD, メーカーコード, メーカープライベートコード, "
			xSql = xSql & "共通商品コード, ASPIT使用開始日,ASPIT使用終了日,添付ファイル, [添付ファイル_拡張子], ﾕｰｻﾞID, 更新日付) "
			xSql = xSql & "VALUES('" & Session.SessionID & "','" & SESSION("Wk_WkTime") & "'," & apGyosyaCD & ","
			xSql = xSql & "'','','',"
			xSql = xSql & "'0000/00/00', '9999/99/99',"
			if agKanrenUserID<>"" then
				xSql = xSql & "?,'" & xfilename & "', '" & agKanrenUserID & "','" & Now() & "')"		
			else
				xSql = xSql & "?,'" & xfilename & "', '" & Session("LogonID") & "','" & Now() & "')"
			end if		
		case else
			xSql = "INSERT INTO WM_FDB画像情報(SESSIONID, 作成日時, 業者CD, メーカーコード, メーカープライベートコード, "
			xSql = xSql & "共通商品コード, 画像区分, 画像ファイル, 拡張子, 画像登録更新日) "
			xSql = xSql & "VALUES('" & Session.SessionID & "','" & SESSION("Wk_WkTime") & "'," & apGyosyaCD & ","
			xSql = xSql & "'','','',"
			xSql = xSql & "'G" & SESSION("Wk_Kubun") & "',?,'" & xfilename & "', '" & format(Now(),"yyyy/mm/dd") & "')"
		end select
		
		call xDebugLog("fileup_execute.asp","asMain",3,"","","",xSql) '★★★デバッグログ
		
		cntest.Activeconnection = objConn
		cntest.CommandText = xSql
		cntest.parameters(0).value=gazoData
		cntest.execute 
		if err<>0 then
			call csOutputLogTxt(err.number, "(fileup_execute.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("fileup_execute.asp","asMain",2,"","","",xSql) '★★★デバッグログ
		end if
	else		
		'画像ﾃﾞｰﾀUpdate
		select case SESSION("Wk_Kubun")
		case "09"
			xSql = "UPDATE WM_FDB商品情報_品質詳細 SET 製造工程図 = ? "
			xSql = xSql & ",[製造工程図_拡張子] = '" & xfilename & "'"
			if agKanrenUserID<>"" then
				xSql = xSql & ",ﾕｰｻﾞID = '" & agKanrenUserID & "' "
			else
				xSql = xSql & ",ﾕｰｻﾞID = '" & Session("LogonID") & "' "
			end if
			xSql = xSql & ",更新日付 = '" & Now() & "' "
			xSql = xSql & "WHERE SESSIONID='" & Session.SessionID & "' "
			xSql = xSql & "AND 作成日時='" & SESSION("Wk_WkTime") & "' "
			xSql = xSql & "AND 業者CD=" & apGyosyaCD & " " 
		case "10"
			xSql = "UPDATE WM_FDB商品情報_品質詳細 SET 品質規格と管理基準 = ? "
			xSql = xSql & ",[品質規格と管理基準_拡張子] = '" & xfilename & "'"
			if agKanrenUserID<>"" then
				xSql = xSql & ",ﾕｰｻﾞID = '" & agKanrenUserID & "' "
			else
				xSql = xSql & ",ﾕｰｻﾞID = '" & Session("LogonID") & "' "
			end if
			xSql = xSql & ",更新日付 = '" & Now() & "' "
			xSql = xSql & "WHERE SESSIONID='" & Session.SessionID & "' "
			xSql = xSql & "AND 作成日時='" & SESSION("Wk_WkTime") & "' "
			xSql = xSql & "AND 業者CD=" & apGyosyaCD & " " 
		case "99"
			xSql = "UPDATE WM_FDBASPIT使用期間 SET 添付ファイル = ? "
			xSql = xSql & ",[添付ファイル_拡張子] = '" & xfilename & "'"
			if agKanrenUserID<>"" then
				xSql = xSql & ",ﾕｰｻﾞID = '" & agKanrenUserID & "' "
			else
				xSql = xSql & ",ﾕｰｻﾞID = '" & Session("LogonID") & "' "
			end if
			xSql = xSql & ",更新日付 = '" & Now() & "' "
			xSql = xSql & "WHERE SESSIONID='" & Session.SessionID & "' "
			xSql = xSql & "AND 作成日時='" & SESSION("Wk_WkTime") & "' "
			xSql = xSql & "AND 業者CD=" & apGyosyaCD & " " 	
		case else
			xSql = "UPDATE WM_FDB画像情報 SET 画像ファイル = ? "
			xSql = xSql & ",拡張子 = '" & xfilename & "'"
			xSql = xSql & ",画像登録更新日 = '" & format(Now(),"yyyy/mm/dd") & "' "
			xSql = xSql & "WHERE SESSIONID='" & Session.SessionID & "' "
			xSql = xSql & "AND 作成日時='" & SESSION("Wk_WkTime") & "' "
			xSql = xSql & "AND 業者CD=" & apGyosyaCD & " " 
			xSql = xSql & "AND 画像区分='G" & SESSION("Wk_Kubun") & "'"
		end select
		
		call xDebugLog("fileup_execute.asp","asMain",3,"","","",xSql) '★★★デバッグログ
		
		cntest.Activeconnection = objConn
		cntest.CommandText = xSql
		cntest.parameters(0).value=gazoData
		cntest.execute

	end if

    set baspobj=nothing
end sub

%>
<%
function asGetKanrenUserId()
'************************************************************************
'*  関数名　　: asGetKanrenUserId() 
'*  版数　　　: 001
'*  機能概要　: 関連ﾕｰｻﾞID情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/04  新規作成  by 橋本
'************************************************************************
Dim xSql
Dim xTemp
Dim xData()

	asGetKanrenUserId = false

	xSql = "SELECT M_ﾕｰｻﾞ関連付け.関連ﾕｰｻﾞID"
	xSql = xSql & " FROM M_ﾕｰｻﾞ関連付け"
	xSql = xSql & " INNER JOIN M_ﾒｰｶｰ ON M_ﾕｰｻﾞ関連付け.関連企業CD=M_ﾒｰｶｰ.ASPITﾒｰｶｰCD"
	xSql = xSql & " WHERE M_ﾕｰｻﾞ関連付け.ﾕｰｻﾞID = '" & SESSION("LogonID") & "'"
	xSql = xSql & " AND M_ﾕｰｻﾞ関連付け.企業CD = " & SESSION("wk_ComCd")

	select case cfMkArraySearchData(xSql,xTemp,xData,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "asGetMakerCode(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
		asGetKanrenUserId = ""
		exit function
	case SQL_SUCCESS
		asGetKanrenUserId = xData(0,0)
	end select

end function
%>