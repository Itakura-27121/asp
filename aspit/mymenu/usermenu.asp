<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : usermenu.asp
'*  機能概要　　　: ユーザ選択画面
'*  備考　　　　　:
'*  更新履歴　    : 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'*                : Rev 18.7.23  No.18_014 ポータル機能強化 ポータルURLを定数に置換 by 鈴木
'************************************************************************
%>
<%
	
	'■ 変数宣言
	Dim apTouseiKbn     '1：マイメニュー　2:本部統制メニュー(本部ユーザ用) 3:本部統制メニュー(店舗ユーザ用)
	Dim apDeleteFlg     '"1"：削除　""：登録
    Dim apWkTime
	Dim apMenuData()
	Dim apMenuCnt
	Dim apMyMenuData()
	Dim apMyMenuCnt
	Dim apstrSysDate
	
	Dim apUserData()
	Dim apUserCnt
	
	Const CON_TitleColor = "#ffcc00"					'一覧見出し行の背景色
	Const CON_FieldColor1 = "#fafad2"					'一覧行の背景色(偶数行)
	Const CON_FieldColor2 = "#ffe4b5"					'一覧行の背景色(奇数行)	
	
	
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<title>マイメニュー設定</title>
<style type="text/css">
<!-- 
-->
</style>


<script Language="JavaScript">
<!--
// ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
history.forward();

-->
</script>
</head>

<%	
	'メイン処理
	Call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'************************************************************************
	
	apstrSysDate = cfSetDatetime()
	
	'1：マイメニュー　2:本部統制メニュー(本部ユーザ用) 3:本部統制メニュー(店舗ユーザ用)
	apTouseiKbn = trim(request("rdoTaisyo"))
	
	'1：削除　""：登録
	apDeleteFlg = trim(request("hidDeleteFlg"))
	
	apWkTime = trim(request("hidWkTime"))
	
	If Not(cfConnectDatabase) Then
		Call asTopErrorHTML(99)
		Exit Sub
	End If
	
	select case apTouseiKbn
	case "1"  '1：マイメニュー
	
		'カテゴリ名称をワークに更新する
		if afUpdateCategoryName() = false then
			exit Sub
		end if

		'M_ﾏｲﾒﾆｭｰ設定に登録 or 削除
		if afMyMenuSettei() = false then
			exit Sub
		end if
			
		'完了画面表示
		if apDeleteFlg <> "1" then			
			call asMessageHTML(1)
		else
			call asMessageHTML(3)
		end if
	
	case "2","3"
	
		select case trim(request("hidPhase"))
		case ""    '初期表示------------------
			
			'カテゴリ名称をワークに更新する
			if afUpdateCategoryName() = false then
				exit Sub
			end if				
			
			'ユーザデータ取得
			if afGetUserData() = false then
				exit Sub
			end if	
				
			'ユーザ選択画面表示
			call asEditHTML()
				
		case "1"   '検索ボタン押下------------
			
			'ワーク登録
			if afWorkInsert() = false then
				exit Sub
			end if	
				
			'ユーザデータ取得
			if afGetUserData() = false then
				exit Sub
			end if	

			'ユーザ選択画面表示
			call asEditHTML()
			
		case "2"   '戻る押下------------------

			'ワーク登録
			if afWorkInsert() = false then
				exit Sub
			end if
				
			'一覧画面へ戻る
			Response.Redirect ("default.asp?hidWkTime=" & apWkTime & "&hidTouseiKbn=" & apTouseiKbn)
				
		case "9"   '登録押下------------------

			'ワーク登録
			if afWorkInsert() = false then
				exit Sub
			end if
				
			'M_ﾏｲﾒﾆｭｰ設定に登録 or 削除
			if afMyMenuSetteiHonbu() = false then
				exit Sub
			end if
			
			'完了画面表示
			if apDeleteFlg <> "1" then			
				call asMessageHTML(1)
			else
				call asMessageHTML(3)
			end if			
						
		end select
	end select

End Sub
%>

<%
function afMyMenuSettei
'************************************************************************
'*  関数名　　: function afMyMenuSettei()
'*  版数　　　: 001
'*  機能概要　: マイメニューデータ登録 or 削除
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx
Dim xCategoryId
Dim xCategoryName
	
	afMyMenuSettei = false 
	
	on error resume next
	
	objConn.BeginTrans
	
	'DELETE
	xSql = "delete from M_ﾏｲﾒﾆｭｰ設定"
	xSql = xSql & " where 企業CD=" & Session("ComCd")
	xSql = xSql & "   and 店舗CD=" & Session("BrcCd")
	xSql = xSql & "   and ユーザID='" & Session("LogonId") & "'"
	
	objConn.execute xSql,xCnt
	
	if err<>0 then
		call asMessageHTML(99)
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afMyMenuSettei(usermenu.asp):" & err.Description & "【SQL】" & xSql, "Error","mymenu")
		exit function	
	end if
	
	if apDeleteFlg = "1" then
		'削除時、処理を抜ける
		objConn.CommitTrans
		afMyMenuSettei = true
		exit function
	end if
	
	'ワークからINSERT
	xSql = "INSERT INTO M_ﾏｲﾒﾆｭｰ設定 ("
	xSql = xSql & " 企業CD,店舗CD,ﾕｰｻﾞID,ﾒﾆｭｰID,ｻﾌﾞﾒﾆｭｰID,LinkURL,表示順,"
	xSql = xSql & " ｶﾃｺﾞﾘID,ｶﾃｺﾞﾘ名称,ｶﾃｺﾞﾘ表示順,更新日付) "
	xSql = xSql & " select 企業CD,店舗CD,ﾕｰｻﾞID,ﾒﾆｭｰID,ｻﾌﾞﾒﾆｭｰID,LinkURL,表示順,"
	xSql = xSql & " ｶﾃｺﾞﾘID,ｶﾃｺﾞﾘ名称,ｶﾃｺﾞﾘ表示順,'" & apstrSysDate & "'"
	xSql = xSql & " from WM_ﾏｲﾒﾆｭｰ設定"
	xSql = xSql & " where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "'	"
	xSql = xSql & "   and 企業CD=" & Session("ComCd")
	xSql = xSql & "   and 店舗CD=" & Session("BrcCd")
	xSql = xSql & "   and ユーザID='" & Session("LogonId") & "'"
	xSql = xSql & "   and 表示順<>0"	
	
	objConn.execute xSql,xCnt
	
	if err<>0 then
		call asMessageHTML(99)
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afMyMenuSettei(usermenu.asp):" & err.Description & "【SQL】" & xSql, "Error","mymenu")
		exit function	
	end if
	
	objConn.CommitTrans
		
	afMyMenuSettei = true
		
end function
%>

<%
function afMyMenuSetteiHonbu
'************************************************************************
'*  関数名　　: function afMyMenuSetteiHonbu()
'*  版数　　　: 001
'*  機能概要　: マイメニューデータ登録 or 削除（本部統制）
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx
Dim xTemp()

	
	afMyMenuSetteiHonbu = false 
	
	on error resume next
	
	xSql = "select 企業CD,店舗CD,ﾕｰｻﾞID from WM_ﾏｲﾒﾆｭｰ設定ﾕｰｻﾞ"
	xSql = xSql & " where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "'	"

	select case cfMkArraySearchData(xSql,xCnt,xTemp,false) 
	case SQL_DATA_NONE
		Response.Redirect ("usermenu.asp?hidWkTime=" & apWkTime & "&rdoTaisyo=" & apTouseiKbn & "&hidMsg=1&hidDeleteFlg=" & apDeleteFlg)
	case SQL_NG
		call asMessageHTML(99)
		call csOutputLogTxt(err.number, "afMyMenuSetteiHonbu(usermenu.asp):" & err.Description & "【SQL】" & xSql, "Error","mymenu")
		exit function
	end select
	
	objConn.BeginTrans	

	for xIdx = 0 to ubound(xTemp,2)
		'DELETE
		xSql = "delete from M_ﾏｲﾒﾆｭｰ設定"
		xSql = xSql & " where 企業CD=" & xTemp(0,xIdx)
		xSql = xSql & "   and 店舗CD=" & xTemp(1,xIdx)
		xSql = xSql & "   and ユーザID='" & xTemp(2,xIdx) & "'"
	
		objConn.execute xSql,xCnt
	
		if err<>0 then
			call asMessageHTML(99)
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afMyMenuSetteiHonbu(mymenulist.asp):" & err.Description & "【SQL】" & xSql, "Error","mymenu")
			exit function	
		end if
	next
	
	if apDeleteFlg = "1" then
		'削除時、処理を抜ける
		objConn.CommitTrans
		afMyMenuSetteiHonbu = true
		exit function	
	end if	
	
	
	'ワークからINSERT
	xSql = "INSERT INTO M_ﾏｲﾒﾆｭｰ設定 ("
	xSql = xSql & " 企業CD,店舗CD,ﾕｰｻﾞID,ﾒﾆｭｰID,ｻﾌﾞﾒﾆｭｰID,LinkURL,表示順,"
	xSql = xSql & " ｶﾃｺﾞﾘID,ｶﾃｺﾞﾘ名称,ｶﾃｺﾞﾘ表示順,更新日付) "
	xSql = xSql & " select WM_ﾏｲﾒﾆｭｰ設定ﾕｰｻﾞ.企業CD,WM_ﾏｲﾒﾆｭｰ設定ﾕｰｻﾞ.店舗CD,WM_ﾏｲﾒﾆｭｰ設定ﾕｰｻﾞ.ﾕｰｻﾞID,ﾒﾆｭｰID,ｻﾌﾞﾒﾆｭｰID,LinkURL,表示順,"
	xSql = xSql & " ｶﾃｺﾞﾘID,ｶﾃｺﾞﾘ名称,ｶﾃｺﾞﾘ表示順,'" & apstrSysDate & "'"
	xSql = xSql & " from WM_ﾏｲﾒﾆｭｰ設定"
	xSql = xSql & " left join WM_ﾏｲﾒﾆｭｰ設定ﾕｰｻﾞ"
	xSql = xSql & "   on  WM_ﾏｲﾒﾆｭｰ設定.SESSIONID=WM_ﾏｲﾒﾆｭｰ設定ﾕｰｻﾞ.SESSIONID"
	xSql = xSql & "   and WM_ﾏｲﾒﾆｭｰ設定.作成日時=WM_ﾏｲﾒﾆｭｰ設定ﾕｰｻﾞ.作成日時"
	xSql = xSql & " where WM_ﾏｲﾒﾆｭｰ設定.SESSIONID='" & Session.SessionID & "' "
	xSql = xSql & "   and WM_ﾏｲﾒﾆｭｰ設定.作成日時='" & apWkTime & "'	"
	xSql = xSql & "   and 表示順<>0"	
	
	objConn.execute xSql,xCnt
	
	if err<>0 then
		call asMessageHTML(99)
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afMyMenuSetteiHonbu(usermenu.asp):" & err.Description & "【SQL】" & xSql, "Error","mymenu")
		exit function	
	end if
	
	objConn.CommitTrans
		
	afMyMenuSetteiHonbu = true
	
end function
%>


<%
function afGetUserData
'************************************************************************
'*  関数名　　: function afGetUserData()
'*  版数　　　: 001
'*  機能概要　: ユーザデータ取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'************************************************************************
Dim xSql
	
	afGetUserData = false 

	
	xSql = " select M_ﾕｰｻﾞ.店舗CD,M_店舗.店舗名称,M_ﾕｰｻﾞ.ﾕｰｻﾞID,M_ﾕｰｻﾞ.ﾕｰｻﾞ名,"
	xSql = xSql & " isnull(WM_ﾏｲﾒﾆｭｰ設定ﾕｰｻﾞ.企業CD,0),isnull(M_ﾏｲﾒﾆｭｰ設定.企業CD,0) "
	xSql = xSql & " from M_ﾕｰｻﾞ"
	xSql = xSql & " left join M_店舗"
	xSql = xSql & "   on  M_ﾕｰｻﾞ.企業CD=M_店舗.企業CD"
	xSql = xSql & "   and M_ﾕｰｻﾞ.店舗CD=M_店舗.店舗CD"
	xSql = xSql & " left join (select distinct 企業CD,店舗CD,ﾕｰｻﾞID from M_ﾏｲﾒﾆｭｰ設定"
	xSql = xSql & "            where 企業CD=" & session("ComCd") & ") M_ﾏｲﾒﾆｭｰ設定"
	xSql = xSql & "   on  M_ﾕｰｻﾞ.企業CD=M_ﾏｲﾒﾆｭｰ設定.企業CD"
	xSql = xSql & "   and M_ﾕｰｻﾞ.店舗CD=M_ﾏｲﾒﾆｭｰ設定.店舗CD"
	xSql = xSql & "   and M_ﾕｰｻﾞ.ﾕｰｻﾞID=M_ﾏｲﾒﾆｭｰ設定.ﾕｰｻﾞID"
	xSql = xSql & " left join (select distinct 企業CD,店舗CD,ﾕｰｻﾞID from WM_ﾏｲﾒﾆｭｰ設定ﾕｰｻﾞ"
	xSql = xSql & "            where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "') WM_ﾏｲﾒﾆｭｰ設定ﾕｰｻﾞ"
	xSql = xSql & "   on  M_ﾕｰｻﾞ.企業CD=WM_ﾏｲﾒﾆｭｰ設定ﾕｰｻﾞ.企業CD"
	xSql = xSql & "   and M_ﾕｰｻﾞ.店舗CD=WM_ﾏｲﾒﾆｭｰ設定ﾕｰｻﾞ.店舗CD"
	xSql = xSql & "   and M_ﾕｰｻﾞ.ﾕｰｻﾞID=WM_ﾏｲﾒﾆｭｰ設定ﾕｰｻﾞ.ﾕｰｻﾞID"
	xSql = xSql & " where M_ﾕｰｻﾞ.企業CD=" & session("ComCd") 
		
	if apTouseiKbn = "2" then
		xSql = xSql & "   and M_ﾕｰｻﾞ.利用者区分=3" 
	else
		xSql = xSql & "   and M_ﾕｰｻﾞ.利用者区分=4"
	end if
		
	if trim(request("txtTenpoCdFrom")) <> "" then
		xSql = xSql & "   and M_ﾕｰｻﾞ.店舗CD>=" & request("txtTenpoCdFrom")
	end if
	if trim(request("txtTenpoCdTo")) <> "" then
		xSql = xSql & "   and M_ﾕｰｻﾞ.店舗CD<=" & request("txtTenpoCdTo")
	end if
	select case trim(request("rdoSettei"))
	case "1"
		xSql = xSql & " and isnull(M_ﾏｲﾒﾆｭｰ設定.企業CD,0) =0"
	case "2"
		xSql = xSql & " and isnull(M_ﾏｲﾒﾆｭｰ設定.企業CD,0) <>0"
	end select
	xSql = xSql & "   and M_店舗.店舗名称 LIKE '%" & request("txtTenpoNm") & "%'"
	
	if apDeleteFlg = "1" then
		'削除時、設定があるものに絞込み
		xSql = xSql & "   and isnull(M_ﾏｲﾒﾆｭｰ設定.企業CD,0)<>0"
	end if
	xSql = xSql & " order by 1"
	
	select case cfMkArraySearchData(xSql,apUserCnt,apUserData,false) 
	case SQL_DATA_NONE
'		call asMessageHTML(98)
'		exit function
	case SQL_NG
		call asMessageHTML(99)
		call csOutputLogTxt(err.number, "afGetUserData(usermenu.asp):" & err.Description & "【SQL】" & xSql, "Error","mymenu")
		exit function
	end select

	afGetUserData = true
	
end function
%>


<%
function afWorkInsert
'************************************************************************
'*  関数名　　: function afWorkInsert()
'*  版数　　　: 001
'*  機能概要　: ワーク登録
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'************************************************************************
Dim xSql
Dim xIdx
Dim xCnt
Dim xTenpoCd
Dim xUserId
Dim xChecked
	
	afWorkInsert = false 

	xTenpoCd =split(request("hidTenpoCd"),", ")
	xUserId =split(request("hidUserId"),", ")
	xChecked =split(request("chkUser") & " ",", ")
	
	for xIdx = 0 to ubound(xTenpoCd)
	
		xSql="delete from WM_ﾏｲﾒﾆｭｰ設定ﾕｰｻﾞ "
		xSql = xSql & "where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "'"		
		xSql = xSql & "  and 企業CD=" & session("ComCd")
		xSql = xSql & "  and 店舗CD=" & xTenpoCd(xIdx)	
		xSql = xSql & "  and ﾕｰｻﾞID='" & xUserId(xIdx) & "'"

		objConn.execute xSql,xCnt

		if err<>0 then
			call asMessageHTML(99)
			call csOutputLogTxt(err.number, "afWorkInsert(usermenu.asp):" & err.Description & "【SQL】" & xSql, "Error","mymenu")
			exit function
		end if
		
	next
	
	for xIdx = 0 to ubound(xChecked)
	
		'チェックオン
		if trim(xChecked(xIdx)) <> "" then

			xSql="insert into WM_ﾏｲﾒﾆｭｰ設定ﾕｰｻﾞ ("
			xSql = xSql & "SESSIONID,作成日時,企業CD,店舗CD,ﾕｰｻﾞID) values ("
			xSql = xSql & "'" & Session.SessionID & "','" & apWkTime & "'," & session("ComCd") & ","
			xSql = xSql & trim(left(xChecked(xIdx),4)) & ",'" & trim(mid(xChecked(xIdx),5)) & "')"

			objConn.execute xSql,xCnt

			if err<>0 then
				call asMessageHTML(99)
				call csOutputLogTxt(err.number, "afWorkInsert(usermenu.asp):" & err.Description & "【SQL】" & xSql, "Error","mymenu")
				exit function
			end if	
		
		end if
		
	next	

	afWorkInsert = true
	
end function
%>

<%
function afUpdateCategoryName()
'************************************************************************
'*  関数名　　: function afUpdateCategoryName()
'*  版数　　　: 001
'*  機能概要　: カテゴリ名称をワークに更新する
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'************************************************************************
Dim xSql
Dim xCnt
Dim xTemp()
Dim xIdx
Dim xCategoryId
Dim xCategoryName

	
	afUpdateCategoryName = false 
	
	'削除時は処理対象外
	if apDeleteFlg = "1" then
		afUpdateCategoryName = true
		exit function
	end if
		
	if trim(request("hidCategoryId"))<>""then

		xCategoryId= split(request("hidCategoryId"),", ")
		xCategoryName= split(request("txtCategoryName") & " ",", ")
		
		for xIdx = 0 to ubound(xCategoryId)
	
			xSql = "update WM_ﾏｲﾒﾆｭｰ設定 set ｶﾃｺﾞﾘ名称 = '" & trim(xCategoryName(xIdx)) & "' "
			xSql = xSql & " where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "'	"
			xSql = xSql & "   and ｶﾃｺﾞﾘID=" & xCategoryId(xIdx)
			
			objConn.execute xSql,xCnt
	
			if err<>0 then
				call asMessageHTML(99)
				call csOutputLogTxt(err.number, "afUpdateCategoryName(mymenulist.asp):" & err.Description & "【SQL】" & xSql, "Error","mymenu")
				exit function	
			end if
		next
		
	end if

	afUpdateCategoryName = true

end function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML()
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'************************************************************************
	Dim xIdx
	Dim xColor
	Dim xFontColor

%>
<body style="margin:0px;">
<table cellspacing="0" cellpadding="0" border="0">
<tr>
	<td><img src="../Image/header/mymenu-t.gif" width="776" height="55"></td>
</tr>
</table>
<table cellspacing="0" cellpadding="0" border="0" leftmargin="10px" width="770px">
<tr>
	<td width="10px"></td>
	<td align="left" valign="top" width="150px"> 
		<form name="frmTop" action="../../<%= PORTAL_TOP_URL%>" method="post" target="_parent">
			<input type="image" src="../Image/button/top-go.gif" width="85" height="27" id=image1 name=image1>
		</form>
	</td>
</tr>
</table>
<table cellspacing="0" cellpadding="0" border="0" leftmargin="10px" width="770px">
<tr>
	<td align="right" valign="bottom" colspan="2">
		<%if apDeleteFlg <> "1" then%>
		<img width="85" height="27" name="btnToukou" src="../Image/button/touroku.gif" value="登録" 
		onclick="frmUserList.hidPhase.value=9;frmUserList.submit();"style="cursor: pointer">
		<%else%>
		<img width="85" height="27" name="btnToukou" src="../Image/button/delete.gif" value="削除" 
		onclick="frmUserList.hidPhase.value=9;frmUserList.submit();"style="cursor: pointer">
		<%end if%>
	</td>
	<td width="20px"></td>
	<td align="left" valign="bottom" colspan="2">
		<img width="85" height="27" name="btnToukou" src="../Image/button/modoru.gif" value="戻る" 
		onclick="frmUserList.hidPhase.value=2;frmUserList.submit();"style="cursor: pointer">
	</td>
</tr>
</table>
<form name="frmUserList" action="usermenu.asp" method="post" target="_self" onsubmit="return false;">
<table cellspacing="0" cellpadding="0" border="0" leftmargin="10px" width="770px" height="">
<%if trim(request("hidMsg"))<>"" then %>
<tr>
	<td width="100px" height="30px"></td>
	<%if apDeleteFlg <> "1" then%>
	<td colspan="2"><font color="red"><b>【エラー】登録対象のユーザを選択してください</b></font></td>
	<%else%>
	<td colspan="2"><font color="red"><b>【エラー】削除対象のユーザを選択してください</b></font></td>
	<%end if%>
</tr>	
<%end if%>
<tr>	
	<td width="100px"></td>
	<td width="150px">マイメニュー設定</td>
	<td width="">
		<%select case request("rdoSettei") %>
		<%case "1" %>
			<input type="radio" name="rdoSettei" value="1" checked>無
			<input type="radio" name="rdoSettei" value="2" >有
			<input type="radio" name="rdoSettei" value="3" >全て
		<%case "2" %>
			<input type="radio" name="rdoSettei" value="1" >無
			<input type="radio" name="rdoSettei" value="2" checked>有
			<input type="radio" name="rdoSettei" value="3" >全て
		<%case else %>
			<input type="radio" name="rdoSettei" value="1" >無
			<input type="radio" name="rdoSettei" value="2" >有
			<input type="radio" name="rdoSettei" value="3" checked>全て
		<%end select %>
	</td>
</tr>	
<tr>
	<td width="20px"></td>
	<td width="100px">店舗コード</td>
	<td width="">
		<input type="text" name="txtTenpoCdFrom" value="<%=request("txtTenpoCdFrom")%>" style="width:100px" maxlength="4">　～　
		<input type="text" name="txtTenpoCdTo"   value="<%=request("txtTenpoCdTo")%>" style="width:100px" maxlength="4">
	</td>
</tr>	
<tr>
	<td width="20px"></td>
	<td width="100px">店舗名称</td>
	<td width="">
		<input type="text" name="txtTenpoNm" value="<%=request("txtTenpoNm")%>" style="width:300px" maxlength="50">
	</td>
</tr>		
</table>
<table cellspacing="0" cellpadding="0" border="0" leftmargin="10px" width="770px" height="50px">
<tr>
	<td align="center" valign="bottom" colspan="2">
		<img width="85" height="27" name="btnToukou" src="../Image/button/kensaku.gif" value="検索" 
		onclick="afjClickKensaku();"style="cursor: pointer">
	</td>
</tr>
</table>
<table cellspacing="0" cellpadding="0" border="0" leftmargin="10px" width="770px" height="50px">
<tr>
	<td align="center" valign="bottom" colspan="2">
		<table width="500px">
		<tr >
			<td colspan="4">
				件数：<%=apUserCnt%>件<br>
			</td>
		</tr>
		<tr align="center" height="20px">
			<td width="30px" bgcolor="<%=CON_TitleColor%>">&nbsp;</td>
			<td width="100px" bgcolor="<%=CON_TitleColor%>">店舗CD</td>
			<td width="" bgcolor="<%=CON_TitleColor%>">店舗名称（ユーザID／ユーザ名称）</td>
			<td width="50px" bgcolor="<%=CON_TitleColor%>">設定</td>
		</tr>
		<%for xIdx = 0 to apUserCnt-1%>
			<% if xIdx mod 2 = 0 then
				  xColor = Con_FieldColor1
			   else
				  xColor = Con_FieldColor2
			   end if
			   
			   if trim(apUserData(5,xIdx))="0" then
			      xFontColor = "black"
			   else
			      xFontColor = "red"
			   end if
			%>
		<tr align="center" height="20px">
			<td width="30px" bgcolor="<%=xColor%>">
				<%if trim(apUserData(4,xIdx))="0" then%>
					<input type="checkbox" name="chkUser" value="<%=right("000" & apUserData(0,xIdx),4)%><%=apUserData(2,xIdx)%>">
				<%else%>
					<input type="checkbox" name="chkUser" value="<%=right("000" & apUserData(0,xIdx),4)%><%=apUserData(2,xIdx)%>" checked>
				<%end if%>
			</td>
			<td align="right" width="100px" bgcolor="<%=xColor%>">
				<font color="<%=xFontColor%>"><%=apUserData(0,xIdx)%>&nbsp;</font>
			</td>
			<td align="left" bgcolor="<%=xColor%>">
				<font color="<%=xFontColor%>">
					<%=apUserData(1,xIdx)%>（
					<%=apUserData(2,xIdx)%>
					<%if trim(apUserData(3,xIdx))<>"" then%>
						／<%=apUserData(3,xIdx)%>
					<%end if%>
					）
				</font>
			</td>
			<td width="50px" bgcolor="<%=xColor%>">
				<font color="<%=xFontColor%>">
					<%if trim(apUserData(5,xIdx))="0" then%>
						&nbsp;
					<%else%>
						有
					<%end if%>
				</font>				
			</td>
		</tr>
		<input type="hidden" name="hidTenpoCd" value="<%=apUserData(0,xIdx)%>">
		<input type="hidden" name="hidUserId" value="<%=apUserData(2,xIdx)%>">
		<%next%>		
	</td>
</tr>
</table>
<br>
<table cellspacing="0" cellpadding="0" border="0" leftmargin="10px" width="770px">
<tr>
	<td align="right" valign="bottom" colspan="2">
		<%if apDeleteFlg <> "1" then%>
		<img width="85" height="27" name="btnToukou" src="../Image/button/touroku.gif" value="登録" 
		onclick="frmUserList.hidPhase.value=9;frmUserList.submit();"style="cursor: pointer">
		<%else%>
		<img width="85" height="27" name="btnToukou" src="../Image/button/delete.gif" value="削除" 
		onclick="frmUserList.hidPhase.value=9;frmUserList.submit();"style="cursor: pointer">
		<%end if%>
	</td>
	<td width="20px"></td>
	<td align="left" valign="bottom" colspan="2">
		<img width="85" height="27" name="btnToukou" src="../Image/button/modoru.gif" value="戻る" 
		onclick="frmUserList.hidPhase.value=2;frmUserList.submit();"style="cursor: pointer">
	</td>
</tr>
</table>

<input type="hidden" name="rdoTaisyo" value="<%=apTouseiKbn%>">
<input type="hidden" name="hidWkTime" value="<%=apWkTime%>">
<input type="hidden" name="hidPhase"> 
<input type="hidden" name="hidDeleteFlg" value="<%=apDeleteFlg%>">
</form>
</body>
<script Language="JavaScript">
<!--
	//	検索クリック時
	function afjClickKensaku(){
	
		if(csFuncIsNumeric2(frmUserList.txtTenpoCdFrom,4,0)==false){
			return false;
		}
		if(csFuncNumcompare(frmUserList.txtTenpoCdFrom,frmUserList.txtTenpoCdTo)==false){
			return false;
		}
		if(csFuncChkSQL(frmUserList.txtTenpoNm)==false){
			return false;
		}			
		frmUserList.hidPhase.value = 1;		
		frmUserList.submit();
	}
	

<%call csFuncIsNumeric2%>
<%call csFuncNumcompare%>
<%call csFuncChkSQL%>
//-->
</script>
</html>
<%
End Sub
%>

<%
Sub asMessageHTML(pResuleCd)
'************************************************************************
'*  関数名　　: Sub asMessageHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoKekka()
{
	top.location.href = "kekka.asp?resultCd=<% = pResuleCd %>";
}
-->
</script>
<body OnLoad="GotoKekka();">
</body>
</html>
<%
End Sub
%>