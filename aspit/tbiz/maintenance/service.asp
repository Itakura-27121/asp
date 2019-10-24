<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../../TBiz/common/const.asp"-->
<%
'************************************************************************
'*  ファイル名　  : maintenance/service.asp
'*  版数　　　　　: 001
'*  機能概要　　　: サービスのマスタメンテ画面を表示
'*  備考　　　　　:
'*  更新履歴	  : 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache"> 
<meta http-equiv="Cache-Control" content="no-cache"> 
<meta http-equiv="Expires" content="0"> 
<link rel="StyleSheet" type="text/css" href="../../TBiz/common/ss_tbiz.css">
<script Language="JavaScript">
<!--
history.forward();
-->
</script>
</head>
<%
	Dim apstrChuBunrui()
	Dim apintChuBunruiCnt
	Dim apstrSyoBunrui()
	Dim apintSyoBunruiCnt
	
	Dim apintDaiBunrui
	Dim apintChuBunrui
	Dim apstrChuBunruiFile
	Dim apstrDaiBunruiFile
	Dim apstrDaiBunruiFileFlg
	Dim apintUpdateFlg
		
	Dim apintErrorFlg 
	Dim apstrSysDate
	Dim apintHyojiFlg

	
	call Main

sub Main()

	'データベース接続
	Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
	call cfConnectDatabase
	
	if request("hidUpdateFlg") ="" then
		apintUpdateFlg = 0
	else	
		apintUpdateFlg = request("hidUpdateFlg")
	end if	
	
	apstrSysDate = cfSetDateTime()
	apintErrorFlg = 0
	
	select case cstr(request("hidPhase"))
	case "1"    '①登録・更新

		if apintUpdateFlg = 1 then
			'更新
			call afUpdate() 
		else
			'登録
			call afInsert() 
		end if

	case "2"    '②大分類指定URL更新
		call afUpdateDaiFile()
		
	case "3"    '③中分類ファイルアップロード
		call afUploadChuFile()
		
	case "4"    '④中分類ファイル削除
		call afDeleteChuFile()		

		
	case "9"    '⑨削除
		call afDelete()
					 
	end select

	'品質管理大分類・中分類・小分類取得
	if afGetBunrui() = false then
		exit sub
	end if

	'HTML作成
	call asEditHtml

	'データベース接続解除
	call cfCloseDatabase	

end sub
%>
<%
function afInsert()
'************************************************************************
'*  関数名　　: afInsert() 
'*  機能概要　: 登録処理
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xRyokin

	on error resume next
	
	afInsert = false

	'重複ﾁｪｯｸ
	xSql="select 小分類CD from M_品質管理小分類 "
	xSql = xSql & "where 小分類CD=" & request("txtSyoBunruiCd")

	Select Case cfMkArraySearchData(xSql,apintChuBunruiCnt,apstrChuBunrui,false)
	case SQL_NG
		apintErrorFlg = 9
		call csOutputLogTxt(err.number, "afInsert(service.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
	case SQL_SUCCESS
		apintErrorFlg = 7
	
	case SQL_DATA_NONE
		if trim(request("txtRyokin"))="" then
			xRyokin = 0
		else 
			xRyokin = trim(request("txtRyokin"))
		end if
		xSql="insert into M_品質管理小分類 ("
		xSql = xSql & "小分類CD,小分類名,大分類CD,中分類CD,検査日数,料金,料金補足,ﾌｧｲﾙ,ﾌｧｲﾙ名,"
		xSql = xSql & "備考,削除ﾌﾗｸﾞ,ﾕｰｻﾞID,更新日付"
		xSql = xSql & ") select "
		xSql = xSql & request("txtSyoBunruiCd") & ",'" & request("txtKomokuNm") & "'," & request("hidDaiBunruiCd") & ","
		xSql = xSql & request("selChuBunruiCd") & ",'" & request("txtNissu") & "',"
		xSql = xSql & xRyokin & ",'" & request("txtRyokinHosoku") & "',"
		if trim(request("hidFileInsertTimeSyo")) <> "" then
			xSql = xSql & "WM_品質管理ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ.ファイル,"
			xSql = xSql & "WM_品質管理ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ.ファイル名,"
		else
			xSql = xSql & "null,'',"
		end if		
		xSql = xSql & "'" & request("txtBiko") & "',0,'','" & apstrSysDate & "'"
		if trim(request("hidFileInsertTimeSyo")) <> "" then
			xSql = xSql & "from "
			xSql = xSql & "(select * from WM_品質管理ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ"
			xSql = xSql & "    where sessionID='" & session.SessionID  & "' "
			xSql = xSql & "      and 作成日時='" & request("hidFileInsertTimeSyo") & "') WM_品質管理ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ"
		end if
	
		objConn.EXECUTE xSql

		if err <> 0 then
			apintErrorFlg = 9
			call csOutputLogTxt(err.number, "afInsert(service.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
		else
			'成功時→新規登録モードで開く
			apintUpdateFlg = 0		
		end if

	end select

	if trim(request("hidFileInsertTimeSyo")) <> "" then
		xSql="delete from WM_品質管理ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ"
		xSql = xSql & " where sessionID='" & session.SessionID  & "' "
		xSql = xSql & "   and 作成日時='" & request("hidFileInsertTimeSyo") & "'"
				
		objConn.EXECUTE xSql

		if err <> 0 then
			'apintErrorFlg = 9		
			call csOutputLogTxt(err.number, "afInsert(service.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
		end if
	end if

end function
%>
<%
function afUpdate()
'************************************************************************
'*  関数名　　: afUpdate() 
'*  機能概要　: 更新処理
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xRyokin

	on error resume next
	
	afUpdate = false

	'存在ﾁｪｯｸ
	xSql="select 小分類CD from M_品質管理小分類 "
	xSql = xSql & "where 小分類CD=" & request("txtSyoBunruiCd")

	Select Case cfMkArraySearchData(xSql,apintChuBunruiCnt,apstrChuBunrui,false)
	case SQL_NG
		apintErrorFlg = 9
		call csOutputLogTxt(err.number, "afUpdate(service.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
	
	case SQL_DATA_NONE
		apintErrorFlg = 6

	case SQL_SUCCESS

		if trim(request("txtRyokin"))="" then
			xRyokin = 0
		else 
			xRyokin = trim(request("txtRyokin"))
		end if	
	
		xSql="update M_品質管理小分類 set "
		xSql = xSql & " 小分類CD=" & request("txtSyoBunruiCd") 
		xSql = xSql & ",小分類名='" & request("txtKomokuNm") & "'"
		xSql = xSql & ",大分類CD=" & request("hidDaiBunruiCd")
		xSql = xSql & ",中分類CD=" & request("selChuBunruiCd")
		xSql = xSql & ",検査日数='" & request("txtNissu") & "'"
		xSql = xSql & ",料金=" & xRyokin
		xSql = xSql & ",料金補足='" & request("txtRyokinHosoku") & "'"
		if trim(request("hidFileInsertTimeSyo")) <> "" then
			if trim(request("hidFileNmSyo")) = "" then
				xSql = xSql & ",ﾌｧｲﾙ=null"
				xSql = xSql & ",ﾌｧｲﾙ名=''"
			else
				xSql = xSql & ",ﾌｧｲﾙ=WM_品質管理ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ.ファイル"
				xSql = xSql & ",ﾌｧｲﾙ名=WM_品質管理ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ.ファイル名"
			end if
		end if
		xSql = xSql & ",備考='" & request("txtBiko") & "'"
		xSql = xSql & ",削除ﾌﾗｸﾞ=0"		
		xSql = xSql & ",ﾕｰｻﾞID=''"
		xSql = xSql & ",更新日付='" & apstrSysDate & "' "
		if trim(request("hidFileInsertTimeSyo")) <> "" then
			xSql = xSql & "from "
			xSql = xSql & "(select * from WM_品質管理ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ"
			xSql = xSql & "    where sessionID='" & session.SessionID  & "' "
			xSql = xSql & "      and 作成日時='" & request("hidFileInsertTimeSyo") & "') WM_品質管理ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ "
		end if
		xSql = xSql & "where 小分類CD=" & request("txtSyoBunruiCd") 
	
		objConn.EXECUTE xSql

		if err <> 0 then
			apintErrorFlg = 9
			call csOutputLogTxt(err.number, "afUpdate(service.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
		else
			'成功時→新規登録モードで開く
			apintUpdateFlg = 0					
		end if
	end select
	
	if trim(request("hidFileInsertTimeSyo")) <> "" then
		xSql="delete from WM_品質管理ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ"
		xSql = xSql & " where sessionID='" & session.SessionID  & "' "
		xSql = xSql & "   and 作成日時='" & request("hidFileInsertTimeSyo") & "'"
			
		objConn.EXECUTE xSql

		if err <> 0 then
			'apintErrorFlg = 9		
			call csOutputLogTxt(err.number, "afUpdate(service.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
		end if
	end if		
	
	afUpdate = true
end function
%>
<%
function afDelete()
'************************************************************************
'*  関数名　　: afDelete() 
'*  機能概要　: 削除処理
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql

	on error resume next
	
	afDelete = false

	'存在ﾁｪｯｸ
	xSql="select 小分類CD from M_品質管理小分類 "
	xSql = xSql & "where 小分類CD=" & request("txtSyoBunruiCd")

	Select Case cfMkArraySearchData(xSql,apintChuBunruiCnt,apstrChuBunrui,false)
	case SQL_NG
		apintErrorFlg = 9
		call csOutputLogTxt(err.number, "afDelete(service.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
		
	case SQL_DATA_NONE
		apintErrorFlg = 6

	case SQL_SUCCESS
		xSql="update M_品質管理小分類 set "
		xSql = xSql & " 削除ﾌﾗｸﾞ=1"
		xSql = xSql & ",ﾕｰｻﾞID=''"
		xSql = xSql & ",更新日付='" & apstrSysDate & "' "
		xSql = xSql & "where 小分類CD=" & request("txtSyoBunruiCd") 
	
		objConn.EXECUTE xSql

		if err <> 0 then
			apintErrorFlg = 9
		else
			'成功時→新規登録モードで開く
			apintUpdateFlg = 0			
		end if
	end select
	
	afDelete = true
end function
%>
<%
function afUpdateDaiFile()
'************************************************************************
'*  関数名　　: afUpdateDaiFile() 
'*  機能概要　: 大分類URL更新処理
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xRyokin

	on error resume next
	
	afUpdateDaiFile = false

	xSql="update M_品質管理大分類 set "
	xSql = xSql & " 指定URL='" & request("txtDaiBunruiURL") & "'"
	xSql = xSql & ",ﾕｰｻﾞID=''"
	xSql = xSql & ",更新日付='" & apstrSysDate & "' "
	xSql = xSql & "where 大分類CD=" & request("hidDaiBunruiCd") 
	
	objConn.EXECUTE xSql

	if err <> 0 then
		apintErrorFlg = 9
		call csOutputLogTxt(err.number, "afUpdateDaiFile(service.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")					
	end if
	
	afUpdateDaiFile = true
end function
%>
<%
function afUploadChuFile()
'************************************************************************
'*  関数名　　: afUploadChuFile() 
'*  機能概要　: 中分類ファイルアップロード処理
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql

	on error resume next
	
	afUploadChuFile = false

	xSql="update M_品質管理中分類 set "
	xSql = xSql & " ファイル= WM_品質管理ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ.ファイル "
	xSql = xSql & ",ファイル名=WM_品質管理ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ.ファイル名 "
	xSql = xSql & ",更新日付='" & apstrSysDate & "' "
	xSql = xSql & "from "
	xSql = xSql & "(select * from WM_品質管理ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ"
	xSql = xSql & "    where sessionID='" & session.SessionID  & "' "
	xSql = xSql & "      and 作成日時='" & request("hidFileInsertTimeChu") & "') WM_品質管理ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ"
	xSql = xSql & " where 大分類CD=" &  request("hidDaiBunruiCd")
	xSql = xSql & "   and 中分類CD=" & request("selHyojiChuBunruiCd")
		
	objConn.EXECUTE xSql

	if err <> 0 then
		apintErrorFlg = 9
		call csOutputLogTxt(err.number, "afUploadChuFile(service.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")
	else	
	end if
	
	xSql="delete from WM_品質管理ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ"
	xSql = xSql & " where sessionID='" & session.SessionID  & "' "
	xSql = xSql & "   and 作成日時='" & request("hidFileInsertTimeChu") & "'"
		
	objConn.EXECUTE xSql

	if err <> 0 then
		apintErrorFlg = 9		
	end if
	
	afUploadChuFile = true
	
end function
%>

<%
function afDeleteChuFile()
'************************************************************************
'*  関数名　　: afDeleteChuFile() 
'*  機能概要　: 中分類ファイル削除処理
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql

	on error resume next
	
	afDeleteChuFile = false

	xSql="update M_品質管理中分類 set "
	xSql = xSql & " ファイル= null "
	xSql = xSql & ",ファイル名= '' "
	xSql = xSql & ",更新日付='" & apstrSysDate & "' "	
	xSql = xSql & " where 大分類CD=" &  request("hidDaiBunruiCd")
	xSql = xSql & "   and 中分類CD=" & request("selHyojiChuBunruiCd")
		
	objConn.EXECUTE xSql

	if err <> 0 then
		apintErrorFlg = 9
		call csOutputLogTxt(err.number, "afDeleteChuFile(service.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")
	else
		'成功時→新規登録モードで開く
		'apintUpdateFlg = 0			
	end if
	
	afDeleteChuFile = true
	
end function
%>
<%
function afGetBunrui()
'************************************************************************
'*  関数名　　: afGetBunrui() 
'*  機能概要　: 表示分類取得
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xTemp()
Dim xCnt
	afGetBunrui = false
	
	apintDaiBunrui = request("hidDaiBunruiCd")
	
	'中分類取得
	xSql = "select 中分類CD,中分類名 from M_品質管理中分類 "
	xSql = xSql & "where 大分類CD=" & apintDaiBunrui
	xSql = xSql & "  and 削除ﾌﾗｸﾞ=0"
	
	Select Case cfMkArraySearchData(xSql,apintChuBunruiCnt,apstrChuBunrui,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetBunrui(service.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		apintHyojiFlg = 1
		'afGetBunrui = true
		'exit function
	case SQL_SUCCESS
	
		if trim(request("selHyojiChuBunruiCd")) = "" then
			apintChuBunrui = cint(apstrChuBunrui(0,0))
		else
			apintChuBunrui = cint(request("selHyojiChuBunruiCd"))
		end if
	
	end select

	'中分類ﾌｧｲﾙ名取得
	xSql = "select isnull(M_品質管理大分類.指定URL,''),isnull(M_品質管理中分類.ﾌｧｲﾙ名,''),M_品質管理大分類.指定URL表示ﾌﾗｸﾞ "
	xSql = xSql & "from M_品質管理大分類 "
	xSql = xSql & "left join M_品質管理中分類 "
	xSql = xSql & "  on M_品質管理大分類.大分類CD=M_品質管理中分類.大分類CD "
	xSql = xSql & "where M_品質管理大分類.大分類CD=" & apintDaiBunrui
	if apintHyojiFlg <> 1 then
		xSql = xSql & "  and M_品質管理中分類.中分類CD=" & apintChuBunrui
	end if
	
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetBunrui(service.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		apstrDaiBunruiFile=""
		apstrChuBunruiFile=""
	case SQL_SUCCESS
		apstrDaiBunruiFile=xTemp(0,0)
		apstrChuBunruiFile=xTemp(1,0)
		apstrDaiBunruiFileFlg=cint(xTemp(2,0))
	end select	
	
	'小分類取得
	if apintHyojiFlg <> 1 then
		xSql = "select 小分類CD,小分類名,検査日数,料金,ﾌｧｲﾙ名,'',備考,中分類CD,削除ﾌﾗｸﾞ,料金補足 "
		xSql = xSql & "from M_品質管理小分類 "
		xSql = xSql & "where 大分類CD=" & apintDaiBunrui
		xSql = xSql & "  and 中分類CD=" & apintChuBunrui
	
		Select Case cfMkArraySearchData(xSql,apintSyoBunruiCnt,apstrSyoBunrui,false)
		case SQL_NG
		'ｴﾗｰ
			call csOutputLogTxt(err.number, "afGetBunrui(service.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
			call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
			exit function
		case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
		case SQL_SUCCESS
		end select
	end if
	
	afGetBunrui = true

end function
%>
<%
sub asEditHtml()
'************************************************************************
'*  関数名　　: asEditHtml() 
'*  機能概要　: 画面表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xIdx
Dim xDisabled
Dim xChuBunruiCd
Dim xSyoBunruiCd
Dim xKomokuNm
Dim xNissu
Dim xRyokin
Dim xRyokinHosoku
Dim xBiko
Dim xFileNmSyo
Dim xCssClass
Dim xServiceNm

xChuBunruiCd= apintChuBunrui

'項目セット
if apintUpdateFlg = 1 or apintErrorFlg <>0 then
	
	xChuBunruiCd = request("selChuBunruiCd")
	xSyoBunruiCd = request("txtSyoBunruiCd")
	xKomokuNm = request("txtKomokuNm")
	xNissu = request("txtNissu")
	xRyokin = trim(request("txtRyokin"))
	if xRyokin = "0" then
		xRyokin = ""
	end if 
	xRyokinHosoku = request("txtRyokinHosoku")
	xBiko = request("txtBiko")
	xFileNmSyo = request("hidFileNmSyo")

end if

select case apintDaiBunrui
case 1
	xServiceNm = "検査"
case 2
	xServiceNm = "監査"
case 3
	xServiceNm = "改善提案"
case 4
	xServiceNm = "教育指導"
case 5
	xServiceNm = "その他"
end select	
%>
<%select case apintErrorFlg %>
<%case 9 %>
<body onload="alert('登録・更新処理が失敗しました');
<%case 7 %>
<body onload="alert('番号<%=request("txtSyoBunruiCd")%>は既に使用されています');
<%case 6 %>
<body onload="alert('番号<%=request("txtSyoBunruiCd")%>は既に削除されています');
<%case else%>
<body onload="
<%end select%>
//afjSyoFileHtml('<%=xFileNmSyo%>')" leftmargin="10px">
<form action="service.asp" method="POST" name="frmContent" target="fraContent" onsubmit="return false">
<table>
	<tr>
		<td><img src="../image/indexBlue.gif" width="10px" height="20px"></td>
		<td class="fontTitle"><%=xServiceNm%>サービスメンテナンス</td>
	</tr>
	<tr>
		<td></td>
		<td class="fontComment"><%=xServiceNm%>サービス情報のメンテナンスを行います。<br>
			<hr width="700px" color="darkgray" style="border-style : dotted;"></td>
	</tr>	
</table>
<table height="10px"><tr><td></td></tr></table><%'横ブランク%>
<%if apstrDaiBunruiFileFlg=1 then    '指定URL表示ﾌﾗｸﾞが0の場合表示しない↓ここから%>
<table height="70px" width="30px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<!--大分類-->
<table width="720px" 　>
	<tr valign="bottom" align="left">
		<td><strong>▼<%=xServiceNm%>サービスに関する説明が記載されたページのURLを入力してください。</strong>
		</td>
	</tr>	
</table>
<table width="720px" class="tblBase">
	<tr>
		<td class="tdHeadGreen" width="100px">リンク情報</td>
		<td class="tdFieldGreen">
			<input type="text" name="txtDaiBunruiURL" style="width:100%" value="<%=apstrDaiBunruiFile%>">
		</td>
	</tr>	
</table>
<table width="720px">
	<tr>
		<td align="right">
			<img id="imgUpdateD" src="../image/btnUpdateS.gif" WIDTH="100" HEIGHT="35"
			 onclick="asjUpdateDaiFile();" style="cursor: pointer"
			 onMouseOver="asjMouseEvent(imgUpdateD,'btnUpdateSOn')" onMouseOut="asjMouseEvent(imgUpdateD,'btnUpdateS')">
		</td>
	</tr>	
</table>
<%end if                            '指定URL表示ﾌﾗｸﾞが0の場合表示しない↑ここまで%>
<% if apintHyojiFlg <> 1 then '中分類の登録がない場合、表示しない↓ここから%>
<table height="5px" width="30px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table class="tblShinki">
	<tr><td>&nbsp;
		<a href="javascript:afjShikiMode()">
			新規登録
		</a>			
	&nbsp;</td></tr>
</table>
<table height="5px"><tr><td></td></tr></table><%'横ブランク%>

<%if apintChuBunrui<>GCON_DAMMYCHUBUNRUI or apintChuBunruiCnt <> 1 then 
                                             '中分類の登録が999（ﾀﾞﾐｰ）だけの場合表示しない↓ここから%>
<table height="5px" width="30px" align="left"><tr><td></td></tr></table><%'縦ブランク%>                                             
<table width="400px" class="tblBase">
	<tr>
		<td class="tdHeadBlue" width="100px">表示分類</td>
		<td class="tdFieldBlue">
			<select name="selHyojiChuBunruiCd" style="width:100%" 
			 onchange="frmContent.hidUpdateFlg.value=0;frmContent.submit()">
				<%call csMakeList(apstrChuBunrui,0,1,apintChuBunrui,false,apintChuBunruiCnt)%>
			</select>
		</td>
	</tr>	
</table>
<table height="10px"><tr><td></td></tr></table><%'横ブランク%>
<%else%>
	<input type="hidden" name="selHyojiChuBunruiCd" value="<%=apintChuBunrui%>">
<%end if                                      '中分類の登録が999（ﾀﾞﾐｰ）だけの場合表示しない↑ここまで%>

<%if apintChuBunrui<>GCON_DAMMYCHUBUNRUI then '現在選択中分類が999（ﾀﾞﾐｰ）の場合表示しない↓ここから%>
<table height="10px" width="30px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table cellpadding=0 cellspacing=0  width="718px"><tr><td>
	<table width="608px" class="tblBase">
		<tr height="25px">
			<td class="tdHeadBlue" width="180px">アップロードファイル</td>
			<%if apstrChuBunruiFile <> "" then%>
			<td class="tdFieldBlue">
				<a id="idChuBunruiFile"><%=apstrChuBunruiFile%></a>&nbsp;
			</td>
			<%else%>
			<td class="tdFieldBlue">
				<input type="hidden" name="txtFileNmChu">
				<iframe name="iframeChuFile" src="file.asp?hidChuFlg=0" scrolling="no" frameborder="0" 
				width=100% height=100% marginheight=0 marginwidth=0 framespacing=0>
				</iframe >
			</td>			
			<%end if%>
		</tr>
	</table>
</td>
<%if apstrChuBunruiFile <> "" then %>
<td align="right" width="100px">
	<a onclick="asjUploadChuFile(4)" style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgDeleteC,'btnDeleteOn')" onMouseOut="asjMouseEvent(imgDeleteC,'btnDelete')">
		<img id="imgDeleteC" src="../image/btnDelete.gif" WIDTH="100" HEIGHT="35">
	</a>
</td>
<%else%>
<td align="right" width="105px">	
	<a onclick="asDisabled(false);iframeChuFile.frmFileUpload.submit();" style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgUpdateC,'btnUpdateSOn')" onMouseOut="asjMouseEvent(imgUpdateC,'btnUpdateS')">
		<img id="imgUpdateC" src="../image/btnUpdateS.gif" WIDTH="100" HEIGHT="35">
	</a>
</td>
<%end if%>
</tr></table>	
<table height="15px"><tr><td></td></tr></table><%'横ブランク%>
<%end if                                     '現在選択中分類が999（ﾀﾞﾐｰ）の場合表示しない↑ここまで%>	

<table height="50px" width="30px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="720px" class="tblBase">
	<tr align="center">
		<td class="tdHeadGray" width="60px">番号</td>
		<td class="tdHeadGray" width="250px"><%=xServiceNm%>項目</td>
		<td class="tdHeadGray" width="120px">
		<%select case apintDaiBunrui%>
		<%case 1%>
			検査日数（営業日)
		<%case 2,3%>
			標準日数（営業日)
		<%case 4%>
			時間
		<%case else%>
			日数／時間
		<%end select%>
		</td>
		<td class="tdHeadGray" width="120px">標準料金（円）</td>
		<td class="tdHeadGray" width="170px">ファイル</td>
	</tr>
</table>
</div>		
<div id="Layer_List" style="position:relative; width:740px; height:103px; z-index:1; left: 0px; top: 0px;bottom:100px;overflow-y:scroll;">
	<table width="720px" class="tblBase">
		<%for xIdx = 0 to apintSyoBunruiCnt-1%>
		
		<%if apstrSyoBunrui(8,xIdx)="0" then
			xCssClass = "tdFieldWhite"
          else
          	xCssClass = "tdFieldDelete"		
		  end if
		%>
		
		<tr>
			<td class="<%=xCssClass%>" width="60px" align="center"><%=apstrSyoBunrui(0,xIdx)%></td>
			<td class="<%=xCssClass%>" width="250px">
				<a href="javascript:asjUpdateMode(
							'<%=apstrSyoBunrui(7,xIdx)%>',
							'<%=apstrSyoBunrui(0,xIdx)%>',
							'<%=replace(replace(apstrSyoBunrui(1,xIdx),"""","&quot;"),"\","\\")%>',
							'<%=replace(replace(apstrSyoBunrui(2,xIdx),"""","&quot;"),"\","\\")%>',
							'<%=replace(replace(apstrSyoBunrui(3,xIdx),"""","&quot;"),"\","\\")%>',
							'<%=replace(replace(apstrSyoBunrui(9,xIdx),"""","&quot;"),"\","\\")%>',
							'<%=replace(replace(apstrSyoBunrui(6,xIdx),"""","&quot;"),"\","\\")%>',
							'<%=apstrSyoBunrui(4,xIdx)%>');">
					<%=apstrSyoBunrui(1,xIdx)%>
				</a>
			</td>
			<td class="<%=xCssClass%>" width="120px" align="center"><%=apstrSyoBunrui(2,xIdx)%></td>
			<td class="<%=xCssClass%>" width="120px" align="center">
			<%if ccur(apstrSyoBunrui(3,xIdx)) <> 0 then%>
				<%=formatnumber(ccur(apstrSyoBunrui(3,xIdx)),0,-1,0,-1) & apstrSyoBunrui(9,xIdx)%></td>
			<%else%>
				<%=apstrSyoBunrui(9,xIdx)%></td>
			<%end if%>
			<td class="<%=xCssClass%>" width="170px"><%=apstrSyoBunrui(4,xIdx)%></td>		
		</tr>		
		<%next%>		
	</table>
</div>
<table height="15px"><tr><td></td></tr></table><%'横ブランク%>

<table height="50px" width="30px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="720px" class="tblBase">
	<%if apintUpdateFlg =1 then
		xDisabled="Disabled"
	  else	
		xDisabled=""
	  end if	
	%>
<%if apintChuBunrui<>GCON_DAMMYCHUBUNRUI or apintChuBunruiCnt <> 1 then 
                                             '中分類の登録が999（ﾀﾞﾐｰ）だけの場合表示しない↓ここから%>
	<tr>
		<td class="tdHeadBlue" width="180px">分類</td>
		<td class="tdFieldBlue">
			<select name="selChuBunruiCd" style="width:100%" <%=xDisabled%>>
				<%call csMakeList(apstrChuBunrui,0,1,apintChuBunrui,false,apintChuBunruiCnt)%>
			</select>		
		</td>
	</tr>
<%else%>
	<input type="hidden" name="selChuBunruiCd" value=<%=apintChuBunrui%>>
<%end if                                     '中分類の登録が999（ﾀﾞﾐｰ）だけの場合表示しない↑ここまで%>		
		
	<tr>
		<td class="tdHeadBlue" width="180px">番号</td>
		<td class="tdFieldBlue">
			<input type="text" name="txtSyoBunruiCd" style="width:100px" value="<%=xSyoBunruiCd%>" <%=xDisabled%> maxlength="4">		
		</td>		
	</tr>	
	<tr>
		<td class="tdHeadBlue" width="180px"><%=xServiceNm%>項目名称</td>
		<td class="tdFieldBlue">
			<input type="text" name="txtKomokuNm" style="width:300px" value="<%=xKomokuNm%>" maxlength="50">				
		</td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="180px">
		<%select case apintDaiBunrui%>
		<%case 1%>
			検査日数（営業日)
		<%case 2,3%>
			標準日数（営業日)
		<%case 4%>
			時間
		<%case else%>
			日数／時間
		<%end select%>
		</td>
		<td class="tdFieldBlue">
			<input type="text" name="txtNissu" style="width:300px" value="<%=xNissu%>" maxlength="50">				
		</td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="180px">標準料金</td>
		<td class="tdFieldBlue">
			<input type="text" name="txtRyokin" style="width:100px" value="<%=xRyokin%>" maxlength="9">円
			<input type="text" name="txtRyokinHosoku" style="width:120px" value="<%=xRyokinHosoku%>" maxlength="20">		
		</td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="180px">備考</td>
		<td class="tdFieldBlue">
			<input type="text" name="txtBiko" style="width:100%" value="<%=xBiko%>" maxlength="100">		
		</td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="180px">アップロードファイル</td>
		<td class="tdFieldBlue">
			<input type="hidden" name="hidFileNmSyo" value="<%=xFileNmSyo%>">
			<table cellpadding=0 cellspacing=0 width="100%">
				<tr height="23px">
					<td><a id="idSyoBunruiFile">
						<%if xFileNmSyo <> "" then%>					
							<%=xFileNmSyo%>						
						<%else%>
							<iframe name="iframeSyoFile" src="file.asp?hidChuFlg=1" scrolling="no" frameborder="0" 
							 width=100% height=100% marginheight=0 marginwidth=0 framespacing=0>
							</iframe>
						<%end if%>						
					</a></td>
					<td width="50px">
						<input type="button" name="btnSansyoSyo" style="width:50px;height:20px" value="クリア" onclick="hidSyoFileFlg.value='';afjSyoFileHtml('');">
					</td>					
				</tr>
			</table>			
		</td>
	</tr>
</table>	
<table height="20px"><tr><td></td></tr></table><%'横ブランク%>

<table height="10px" width="30px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="720px">
<%if apintUpdateFlg <> 1 then%>
	<tr valign="bottom">
		<td>
			<img id="imgReset" src="../image/btnReset.gif" width="100px" height="25px" 
			onclick="reset();afjSyoFileHtml('<%=xFileNmSyo%>');" style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgReset,'btnResetOn')" onMouseOut="asjMouseEvent(imgReset,'btnReset')">
		</td>
		<td align="right" width="100px">
			<img id="imgInsert" src="../image/btnInsert.gif" width="100px" height="35px" style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgInsert,'btnInsertOn')" onMouseOut="asjMouseEvent(imgInsert,'btnInsert')"
			onclick="afjJikko(1)">
		</td>
	</tr>
<%else%>
	<tr valign="bottom">
		<td>
			<img id="imgReset" src="../image/btnReset.gif" width="100px" height="25px" 
			onclick="reset();afjSyoFileHtml('<%=xFileNmSyo%>');" style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgReset,'btnResetOn')" onMouseOut="asjMouseEvent(imgReset,'btnReset')">
		</td>
		<td align="right" width="100px">
			<img id="imgDelete" src="../image/btnDelete.gif" width="100px" height="35px" onclick="afjJikko(9)" style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgDelete,'btnDeleteOn')" onMouseOut="asjMouseEvent(imgDelete,'btnDelete')">
		<td align="right" width="100px">
			<img id="imgUpdate" src="../image/btnUpdateS.gif" width="100px" height="35px" style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgUpdate,'btnUpdateSOn')" onMouseOut="asjMouseEvent(imgUpdate,'btnUpdateS')"
			onclick="afjJikko(1)">
		</td>
	</tr>
<%end if%>	
</table>
<%end if '中分類の登録がない場合、表示しない↑ここまで%>

<input type="hidden" name="hidDaiBunruiCd" value="<%=request("hidDaiBunruiCd")%>">
<input type="hidden" name="hidPhase" value="0">
<input type="hidden" name="hidUpdateFlg" value="<%=apintUpdateFlg%>">
<input type="hidden" name="hidFileInsertTimeChu" value="">
<input type="hidden" name="hidFileInsertTimeSyo" value="">
<input type="hidden" name="hidSyoFileFlg" value="<%=xFileNmSyo%>">
</form>
<script Language="JavaScript">
<!--

//登録・更新・削除 実行
function afjJikko(vPhase){
	if (vPhase!=9){
		//入力チェック
		
		if (csFuncIsBlank(frmContent.txtSyoBunruiCd,"番号")==false){return false};
		if (afChkNumber(frmContent.txtSyoBunruiCd,4) == false){return false}
		if (csFuncIsBlank(frmContent.txtKomokuNm,"項目名称")==false){return false};
		if (csFuncChkLength(frmContent.txtKomokuNm,50)==false){return false};
		if (csFuncChkLength(frmContent.txtNissu,50)==false){return false};
		if (frmContent.txtRyokin.value.replace(" ","").replace("　","")!=''){
			if (afChkNumber(frmContent.txtRyokin,9) == false){return false}
		}
		if (csFuncChkLength(frmContent.txtRyokinHosoku,20)==false){return false};
		if (csFuncChkLength(frmContent.txtBiko,100)==false){return false};
		if (csFuncChkLength(frmContent.hidFileNmSyo,50)==false){return false};
	}
	
	frmContent.selChuBunruiCd.disabled=false;
	frmContent.txtSyoBunruiCd.disabled=false;
	frmContent.hidPhase.value=vPhase;
	
	if (frmContent.hidSyoFileFlg.value==''){
		iframeSyoFile.frmFileUpload.submit()
	}else{
		frmContent.submit()
	}
}

//更新モードへ
function asjUpdateMode(vChuBunruiCd,vSyoBunruiCd,vKomokuNm,vNissu,vRyokin,vRyokinHosoku,vBiko,vFileNm){
	frmContent.hidUpdateFlg.value=1
	frmContent.selChuBunruiCd.value=vChuBunruiCd
	frmContent.txtSyoBunruiCd.value=vSyoBunruiCd
	frmContent.txtKomokuNm.value=vKomokuNm
	frmContent.txtNissu.value=vNissu
	frmContent.txtRyokin.value=vRyokin
	frmContent.txtRyokinHosoku.value=vRyokinHosoku
	frmContent.txtBiko.value=vBiko
	frmContent.hidFileNmSyo.value=vFileNm
	frmContent.selChuBunruiCd.disabled=false;
	frmContent.txtSyoBunruiCd.disabled=false;
	frmContent.submit()
}

//新規登録モードへ
function afjShikiMode(){
	frmContent.hidUpdateFlg.value=0
	frmContent.txtSyoBunruiCd.value=""
	frmContent.txtKomokuNm.value=""
	frmContent.txtNissu.value=""
	frmContent.txtRyokin.value=""
	frmContent.txtBiko.value=""
	frmContent.hidFileNmSyo.value=""
	frmContent.selChuBunruiCd.disabled=false;
	frmContent.txtSyoBunruiCd.disabled=false;
	frmContent.submit()
}

//数値チェック
function afChkNumber(vTextBox,vKeta){

	if (csFuncToHankaku(vTextBox)==false){return false;}
	var xTempNum = vTextBox.value; 
	vTextBox.value = cfChgStrToNum(vTextBox.value);
	if (vTextBox.value == 'null'){
		vTextBox.value = xTempNum;
		alert("正しい値を入力して下さい");
		vTextBox.focus();
		return false;
	}
	if (csFuncIsNumeric2(vTextBox,vKeta,0)==false){return false};	
	return true;
}

//中分類ファイルアップロード
function asjUploadChuFile(vPhase){
	if (vPhase == 3){
		if (frmContent.hidFileInsertTimeChu.value==''){
			alert("更新するファイルを指定してください");return false;
		}
	}else{
		if (confirm("ファイルを削除しますか？")==false){return false;}
	}
	asDisabled(false);
	frmContent.hidPhase.value=vPhase;
	frmContent.submit();
}
function asDisabled(vBln){

	frmContent.selChuBunruiCd.disabled=vBln;
	frmContent.txtSyoBunruiCd.disabled=vBln;
}
//大分類URL更新
function asjUpdateDaiFile(){

	asDisabled(false);
	if (csFuncIsBlank(frmContent.txtDaiBunruiURL,"URL")==false){return false};
	frmContent.hidPhase.value=2;
	frmContent.submit();
}

//小分類ファイル部表示切替
function afjSyoFileHtml(vFlg){

	if (vFlg==''){
		idSyoBunruiFile.innerHTML='<iframe name="iframeSyoFile" src="file.asp?hidChuFlg=1" scrolling="no" frameborder="0" width=100% height=100% marginheight=0 marginwidth=0 framespacing=0></iframe>'
	}else{		
		idSyoBunruiFile.innerHTML=vFlg
	}
}

//コマンドボタン動作処理
function asjMouseEvent(vImg,vNm){
	vImg.src="../image/" + vNm + ".gif"
}

<% 
call csFuncIsBlank 
call csFuncChkLength
call csFuncToHankaku
call csFuncIsNumeric2

%>

//-->
</script>
<%'JAVA SCRIPT
call cfChgStrToNum
call cfFormatNumber
%>
</body>
</html>
<%
end sub
%>
<%
sub asEditErrorHtml(ByVal vMsg)
'************************************************************************
'*  関数名　　: asEditErrorHtml() 
'*  機能概要　: エラー画面表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center"><td NOWRAP align="center">
<center>
<font color="red"><strong><%=vMsg%><br></strong></font>
</center>
</td></tr></table>
</body>
</html>
<%
end sub
%>