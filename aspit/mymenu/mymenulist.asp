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
'*  ファイル名　  : mymenulist.asp
'*  機能概要　　　: マイメニュー設定（下フレーム）
'*  備考　　　　　:
'*  更新履歴　    : 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'*                : Rev 23.5.11  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 鈴木
'************************************************************************
%>
<%
	
	'■ 変数宣言
	Dim apTouseiKbn     '1：マイメニュー　2:本部統制メニュー(本部ユーザ用) 3:本部統制メニュー(店舗ユーザ用)
	Dim apWkTime
	Dim apMenuData()
	Dim apMenuCnt
	Dim apMyMenuData()
	Dim apMyMenuCnt
	
	
	CONST CON_FieldColor="#FFFFC8"
	CONST CON_TitleColor="#F97C00"
	CONST CON_SubTitleColor="orange"
	
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<style type="text/css">
<!-- 
	
	.clsTbl {
		border-collapse:collapse;
		border:1px;
		border-style:none solid none none ;
		border-color:gray;

	}
	.clsTd {
		border:1px;
		border-style:solid none solid none ;
		border-color:gray;
		height:20px;
	}	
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
	
	apTouseiKbn=trim(request("rdoTaisyo"))
	
	If Not(cfConnectDatabase) Then
		Call asTopErrorHTML(99)
		Exit Sub
	End If
	
	'ﾜｰｸに使用する作成時間を取得する
	if trim(request("hidWkTime")) = "" then
		apWkTime = cfSetDatetime()
	else
		apWkTime = trim(request("hidWkTime"))
	end if
	
	select case trim(request("hidPhase"))
	case ""   '初期表示
	
		if trim(request("hidWkTime"))="" then 'マイメニュー
			
			'★マイメニュー　→ログインユーザの登録済みのデータでワークを作成
			'★マイベース選択→選択したユーザのデータでワークを作成
			if apTouseiKbn = "1" or trim(request("hidBaseFlg")) = "1" then
				if afMakeInitialWk(trim(request("hidBaseFlg"))) = false then
					exit sub
				end if
			end if
		end if
	
	
	case "1","2"  '1:ﾒﾆｭｰ追加 2:ｶﾃｺﾞﾘ追加--------------
		'ﾜｰｸに追加
		if afAddMenu(trim(request("hidPhase"))) = false then
			exit Sub
		end if
		
		'ｶﾃｺﾞﾘ名のアップデート
		if afUpdateCategoryName() = false then
			exit Sub
		end if		
	
	case "3","4"  '3:ﾒﾆｭｰ移動 4:ｶﾃｺﾞﾘ移動--------------
		'表示順変更
		if afChangeOrder(trim(request("hidPhase"))) = false then
			exit Sub
		end if

		'ｶﾃｺﾞﾘ名のアップデート
		if afUpdateCategoryName() = false then
			exit Sub
		end if	
		
	case "5"     '5:ﾒﾆｭｰのｶﾃｺﾞﾘ変更 ------------------
		'ｶﾃｺﾞﾘ変更
		if afMoveCategory() = false then
			exit Sub
		end if
		
		'ｶﾃｺﾞﾘ名のアップデート
		if afUpdateCategoryName() = false then
			exit Sub
		end if	
		
	case "6","7"  '6:ﾒﾆｭｰ削除 7:ｶﾃｺﾞﾘ削除--------------
		'削除
		if afDeleteMenu(trim(request("hidPhase"))) = false then
			exit Sub
		end if

		'ｶﾃｺﾞﾘ名のアップデート
		if afUpdateCategoryName() = false then
			exit Sub
		end if			
			
	end select
	
	'使用可能メニューのリストを取得
	if afGetMenuList() = false then
		exit Sub
	end if
	
	'選択されているマイメニューのリストを取得
	if afGetMyMenuList() = false then
		exit Sub
	end if	
	
	'HTML作成
	Call asEditHTML
	
End Sub
%>
<%
function afMakeInitialWk(vBaseFlg)
'************************************************************************
'*  関数名　　: function afMakeInitialWk()
'*  版数　　　: 001
'*  機能概要　: 既に登録済みのデータでワークを作成
'*  引数　　　: vBaseFlg　0：マイメニュー　1：マイメニューベース選択
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'************************************************************************
Dim xSql
Dim xCnt
Dim xwhere
	
	afMakeInitialWk = false 
	
	on error resume next

	if vBaseFlg = "" then
		'マイメニュー
		xwhere = "        where M_ﾏｲﾒﾆｭｰ設定.企業CD=" & Session("ComCd")
		xwhere = xwhere & " and M_ﾏｲﾒﾆｭｰ設定.店舗CD=" & Session("BrcCd")
		xwhere = xwhere & " and M_ﾏｲﾒﾆｭｰ設定.ユーザID='" & Session("LogonId") & "'"	
	
	else
		'マイメニューベース選択
		xwhere = "        where M_ﾏｲﾒﾆｭｰ設定.企業CD=" & Session("ComCd")
		xwhere = xwhere & " and M_ﾏｲﾒﾆｭｰ設定.店舗CD=" & request("hidBaseTenpo")
		xwhere = xwhere & " and M_ﾏｲﾒﾆｭｰ設定.ユーザID='" & request("hidBaseUser") & "'"	
	end if

	xSql = "INSERT INTO WM_ﾏｲﾒﾆｭｰ設定 ("
	xSql = xSql & " SESSIONID,作成日時,企業CD,店舗CD,ﾕｰｻﾞID,ﾒﾆｭｰID,ｻﾌﾞﾒﾆｭｰID,LinkURL,LinkID,"
	xSql = xSql & " 表示順,ｶﾃｺﾞﾘID,ｶﾃｺﾞﾘ名称,ｶﾃｺﾞﾘ表示順) "
	xSql = xSql & " select '" & Session.SessionID & "' SESSIONID,'" & apWkTime & "' 作成日時,"
	xSql = xSql & " 企業CD,店舗CD,ﾕｰｻﾞID,ﾒﾆｭｰID,ｻﾌﾞﾒﾆｭｰID,LinkURL,row_number() over(order by ｶﾃｺﾞﾘ表示順,表示順) as LinkId,"
	xSql = xSql & " 表示順,ｶﾃｺﾞﾘID,ｶﾃｺﾞﾘ名称,ｶﾃｺﾞﾘ表示順 "
	xSql = xSql & " from ("
	xSql = xSql & "   select 企業CD,店舗CD,ﾕｰｻﾞID,ﾒﾆｭｰID,ｻﾌﾞﾒﾆｭｰID,LinkURL,"
	xSql = xSql & "   表示順,ｶﾃｺﾞﾘID,ｶﾃｺﾞﾘ名称,ｶﾃｺﾞﾘ表示順 "
	xSql = xSql & "   from M_ﾏｲﾒﾆｭｰ設定"
	xSql = xSql & "   " & xwhere
	xSql = xSql & "   union"
	xSql = xSql & "   select 企業CD,店舗CD,ﾕｰｻﾞID,0,0,'',"
	xSql = xSql & "   0,ｶﾃｺﾞﾘID,ｶﾃｺﾞﾘ名称,ｶﾃｺﾞﾘ表示順 "
	xSql = xSql & "   from M_ﾏｲﾒﾆｭｰ設定"
	xSql = xSql & "   " & xwhere
	xSql = xSql & " ) WK"

	objConn.execute xSql,xCnt

	if err<>0 then
		call asMessageHTML(99)
		call csOutputLogTxt(err.number, "afMakeInitialWk(mymenulist.asp):" & err.Description & "【SQL】" & xSql, "Error","mymenu")
		exit function
	end if


	afMakeInitialWk = true
	
end function
%>



<%
function afGetMenuList()
'************************************************************************
'*  関数名　　: function afGetMenuList()
'*  機能概要　: 使用可能メニューのリストを取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'*            : Rev 23.5.11  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 鈴木
'************************************************************************
Dim xSql
	
	afGetMenuList = false 

	xSql = "select M_ﾒﾆｭｰ定義.ﾒﾆｭｰID,M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名,"
	xSql = xSql & " M_ﾒﾆｭｰ定義.ｻﾌﾞｸﾞﾙｰﾌﾟ名称,M_ﾒﾆｭｰ定義.ﾀｲﾄﾙ,M_ﾒﾆｭｰ定義.LinkURL,M_ﾒﾆｭｰ定義.表示順位,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順 "
	xSql = xSql & " from M_ﾒﾆｭｰ定義"
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "  (select * from WM_ﾏｲﾒﾆｭｰ設定 "
	xSql = xSql & "     where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "') WM_ﾏｲﾒﾆｭｰ設定"
	xSql = xSql & "   ON M_ﾒﾆｭｰ定義.ﾒﾆｭｰID=WM_ﾏｲﾒﾆｭｰ設定.ﾒﾆｭｰID "
	xSql = xSql & "   AND M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID=WM_ﾏｲﾒﾆｭｰ設定.ｻﾌﾞﾒﾆｭｰID "
	xSql = xSql & "   AND M_ﾒﾆｭｰ定義.LinkURL=WM_ﾏｲﾒﾆｭｰ設定.LinkURL "
	if trim(Session("ComType")) = CON_ASPIT then
		xSql = xSql & " LEFT JOIN (select 1 as GPID,'管理者メニュー' as ﾒﾆｭｰ名)M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ "
		xSql = xSql & "   ON M_ﾒﾆｭｰ定義.GPID=M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.GPID "	
		xSql = xSql & "   where M_ﾒﾆｭｰ定義.GPID=" & Session("ComType")	
	else		
		xSql = xSql & " LEFT JOIN M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ "
		xSql = xSql & "   ON M_ﾒﾆｭｰ定義.ﾒﾆｭｰID=M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号 "
	
		xSql = xSql & " INNER JOIN M_ﾒﾆｭｰ管理 "
		xSql = xSql & "   ON M_ﾒﾆｭｰ定義.ﾒﾆｭｰID=M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号 "
		
		xSql = xSql & " LEFT JOIN (SELECT * FROM M_未使用PGﾒﾆｭｰ" 
		xSql = xSql & "            WHERE 企業CD=" & Session("ComCd") 
		xSql = xSql & "            AND ﾕｰｻﾞID='" & Session("LogonID") & "') M_未使用PGﾒﾆｭｰ"
		xSql = xSql & "   ON  M_ﾒﾆｭｰ定義.GPID=M_未使用PGﾒﾆｭｰ.GPID" 
		xSql = xSql & "   AND M_ﾒﾆｭｰ定義.ﾒﾆｭｰID=M_未使用PGﾒﾆｭｰ.ﾒﾆｭｰID" 
		xSql = xSql & "   AND M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID=M_未使用PGﾒﾆｭｰ.ｻﾌﾞﾒﾆｭｰID" 
		xSql = xSql & "   AND M_ﾒﾆｭｰ定義.LinkURL=M_未使用PGﾒﾆｭｰ.LinkURL"		

		xSql = xSql & " INNER JOIN M_ユーザ "
		xSql = xSql & "   ON  M_ﾒﾆｭｰ管理.企業CD=M_ユーザ.企業CD "
		xSql = xSql & "   AND M_ﾒﾆｭｰ管理.ﾕｰｻﾞID=M_ユーザ.ﾕｰｻﾞID "
		xSql = xSql & " where M_ユーザ.企業CD=" & Session("ComCd")
	
		select case apTouseiKbn 
		case "1"   'マイメニュー
			xSql = xSql & "   and M_ユーザ.ユーザID='" & Session("LogonId") & "'"
			xSql = xSql & "   and M_ﾒﾆｭｰ定義.GPID=" & Session("ComType")
		case "2"   '本部統制メニュー(本部ユーザ用)
			xSql = xSql & "   and M_ユーザ.利用者区分=3"
			xSql = xSql & "   and M_ﾒﾆｭｰ定義.GPID=" & Session("ComType")	
		case "3"   '本部統制メニュー(店舗ユーザ用)
			xSql = xSql & "   and M_ユーザ.利用者区分=4"
			xSql = xSql & "   and M_ﾒﾆｭｰ定義.GPID=4"	
		end select
	
		xSql = xSql & "   and M_未使用PGﾒﾆｭｰ.ﾒﾆｭｰID is null"
		xSql = xSql & "   and ISNULL(M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.FDBﾒﾆｭｰﾌﾗｸﾞ,0) <> 1"
		xSql = xSql & "   and ISNULL(M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.携帯ﾒﾆｭｰﾌﾗｸﾞ,0) <> 1"	
		xSql = xSql & "   and ISNULL(M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.PDAﾒﾆｭｰﾌﾗｸﾞ,0) <> 1"
	end if
	xSql = xSql & "   and WM_ﾏｲﾒﾆｭｰ設定.ﾕｰｻﾞID is null"
	xSql = xSql & "   and M_ﾒﾆｭｰ定義.LinkURL is not null"
	xSql = xSql & " group by M_ﾒﾆｭｰ定義.ﾒﾆｭｰID,M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名,"
	xSql = xSql & "          M_ﾒﾆｭｰ定義.ｻﾌﾞｸﾞﾙｰﾌﾟ名称,M_ﾒﾆｭｰ定義.ﾀｲﾄﾙ,M_ﾒﾆｭｰ定義.LinkURL,M_ﾒﾆｭｰ定義.表示順位,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順 "
	if trim(Session("ComType")) = CON_ASPIT then
		xSql = xSql & " order by M_ﾒﾆｭｰ定義.ﾒﾆｭｰID,M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID,M_ﾒﾆｭｰ定義.表示順位"
	else
		xSql = xSql & " order by M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順,M_ﾒﾆｭｰ定義.ﾒﾆｭｰID,M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID,M_ﾒﾆｭｰ定義.表示順位"	
	end if
		
	select case cfMkArraySearchData(xSql,apMenuCnt,apMenuData,false) 
	case SQL_DATA_NONE
		'call asMessageHTML(0)
		'exit function
	case SQL_NG
		call asMessageHTML(99)
		call csOutputLogTxt(err.number, "afGetMenuList(mymenulist.asp):" & err.Description & "【SQL】" & xSql, "Error","mymenu")
		exit function
	end select

	afGetMenuList = true
	
end function
%>


<%
function afGetMyMenuList
'************************************************************************
'*  関数名　　: function afGetMyMenuList()
'*  版数　　　: 001
'*  機能概要　: マイメニューに設定中のリストを取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'************************************************************************
Dim xSql
	
	afGetMyMenuList = false 

	
	xSql = " select WM_ﾏｲﾒﾆｭｰ設定.ｶﾃｺﾞﾘID,WM_ﾏｲﾒﾆｭｰ設定.ｶﾃｺﾞﾘ名称,WM_ﾏｲﾒﾆｭｰ設定.ｶﾃｺﾞﾘ表示順,"
	xSql = xSql & " WM_ﾏｲﾒﾆｭｰ設定.ﾒﾆｭｰID,WM_ﾏｲﾒﾆｭｰ設定.ｻﾌﾞﾒﾆｭｰID,WM_ﾏｲﾒﾆｭｰ設定.LinkUrl,WM_ﾏｲﾒﾆｭｰ設定.LinkID,"
	xSql = xSql & " M_ﾒﾆｭｰ定義.ﾀｲﾄﾙ,WM_ﾏｲﾒﾆｭｰ設定.表示順,"
	xSql = xSql & " isnull(最初ﾒﾆｭｰ表示順,0) 最初ﾒﾆｭｰﾌﾗｸﾞ,isnull(最終ﾒﾆｭｰ表示順,0) 最終ﾒﾆｭｰﾌﾗｸﾞ,"
	xSql = xSql & " isnull(最初ｶﾃｺﾞﾘ表示順,0) 最初ｶﾃｺﾞﾘﾌﾗｸﾞ,isnull(最終ｶﾃｺﾞﾘ表示順,0) 最終ｶﾃｺﾞﾘﾌﾗｸﾞ,ﾒﾆｭｰ件数"
	xSql = xSql & " from "
	xSql = xSql & " (select * from WM_ﾏｲﾒﾆｭｰ設定"
	xSql = xSql & "  where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "'"
	xSql = xSql & " ) WM_ﾏｲﾒﾆｭｰ設定"
	xSql = xSql & " left join M_ﾒﾆｭｰ定義"
	xSql = xSql & "   ON  WM_ﾏｲﾒﾆｭｰ設定.ﾒﾆｭｰID = M_ﾒﾆｭｰ定義.ﾒﾆｭｰID"
	xSql = xSql & "   AND WM_ﾏｲﾒﾆｭｰ設定.ｻﾌﾞﾒﾆｭｰID = M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID"
	xSql = xSql & "   AND WM_ﾏｲﾒﾆｭｰ設定.LinkURL = M_ﾒﾆｭｰ定義.LinkURL"	
	select case apTouseiKbn 
	case "1"   'マイメニュー
		xSql = xSql & "   AND M_ﾒﾆｭｰ定義.GPID=" & session("ComType")
	case "2"   '本部統制メニュー(本部ユーザ用)
		xSql = xSql & "   and M_ﾒﾆｭｰ定義.GPID=" & Session("ComType")		
	case "3"   '本部統制メニュー(店舗ユーザ用)
		xSql = xSql & "   and M_ﾒﾆｭｰ定義.GPID=4"	
	end select	
	xSql = xSql & " left join"
	xSql = xSql & " (select ｶﾃｺﾞﾘID,min(表示順) as 最初ﾒﾆｭｰ表示順 from WM_ﾏｲﾒﾆｭｰ設定 "
	xSql = xSql & "  where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "' and 表示順>0"
	xSql = xSql & "  group by ｶﾃｺﾞﾘID"
	xSql = xSql & " ) as 最初ﾒﾆｭｰ"
	xSql = xSql & "   on  WM_ﾏｲﾒﾆｭｰ設定.ｶﾃｺﾞﾘID=最初ﾒﾆｭｰ.ｶﾃｺﾞﾘID"
	xSql = xSql & "   and WM_ﾏｲﾒﾆｭｰ設定.表示順=最初ﾒﾆｭｰ表示順"
	xSql = xSql & " left join"
	xSql = xSql & " (select ｶﾃｺﾞﾘID,max(表示順) as 最終ﾒﾆｭｰ表示順 from WM_ﾏｲﾒﾆｭｰ設定"
	xSql = xSql & "  where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "' and 表示順>0"
	xSql = xSql & "  group by ｶﾃｺﾞﾘID"	
	xSql = xSql & " ) as 最終ﾒﾆｭｰ"
	xSql = xSql & "   on  WM_ﾏｲﾒﾆｭｰ設定.ｶﾃｺﾞﾘID=最終ﾒﾆｭｰ.ｶﾃｺﾞﾘID"
	xSql = xSql & "   and WM_ﾏｲﾒﾆｭｰ設定.表示順=最終ﾒﾆｭｰ表示順"
	xSql = xSql & " left join"
	xSql = xSql & " (select min(ｶﾃｺﾞﾘ表示順) as 最初ｶﾃｺﾞﾘ表示順 from WM_ﾏｲﾒﾆｭｰ設定"
	xSql = xSql & "  where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "' "
	xSql = xSql & " ) as 最初ｶﾃｺﾞﾘ"
	xSql = xSql & "   on WM_ﾏｲﾒﾆｭｰ設定.ｶﾃｺﾞﾘ表示順=最初ｶﾃｺﾞﾘ表示順"
	xSql = xSql & " left join"
	xSql = xSql & " (select max(ｶﾃｺﾞﾘ表示順) as 最終ｶﾃｺﾞﾘ表示順 from WM_ﾏｲﾒﾆｭｰ設定"
	xSql = xSql & "  where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "' "
	xSql = xSql & " ) as 最終ｶﾃｺﾞﾘ"
	xSql = xSql & "   on WM_ﾏｲﾒﾆｭｰ設定.ｶﾃｺﾞﾘ表示順=最終ｶﾃｺﾞﾘ表示順"
	xSql = xSql & " left join"
	xSql = xSql & " (select ｶﾃｺﾞﾘID,count(ｶﾃｺﾞﾘ表示順) as ﾒﾆｭｰ件数 from WM_ﾏｲﾒﾆｭｰ設定"
	xSql = xSql & "  where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "' "
	xSql = xSql & "  group by ｶﾃｺﾞﾘID"
	xSql = xSql & " ) as ﾒﾆｭｰ件数"
	xSql = xSql & "   on WM_ﾏｲﾒﾆｭｰ設定.ｶﾃｺﾞﾘID=ﾒﾆｭｰ件数.ｶﾃｺﾞﾘID"
	xSql = xSql & " order by WM_ﾏｲﾒﾆｭｰ設定.ｶﾃｺﾞﾘ表示順,WM_ﾏｲﾒﾆｭｰ設定.表示順"
		
	select case cfMkArraySearchData(xSql,apMyMenuCnt,apMyMenuData,false) 
	case SQL_DATA_NONE
		'call asMessageHTML(0)
		'exit function
	case SQL_NG
		call asMessageHTML(99)
		call csOutputLogTxt(err.number, "afGetMyMenuList(mymenulist.asp):" & err.Description & "【SQL】" & xSql, "Error","mymenu")
		exit function
	end select

	afGetMyMenuList = true
	
end function
%>

<%
function afAddMenu(byval vKbn)
'************************************************************************
'*  関数名　　: function afAddMenu()
'*  版数　　　: 001
'*  機能概要　: ﾒﾆｭｰ or ｶﾃｺﾞﾘをﾜｰｸに追加する
'*  引数　　　: vKbn :　1 ﾒﾆｭｰ　2 ｶﾃｺﾞﾘ
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'************************************************************************
Dim xSql
Dim xCnt
Dim xTemp()
Dim xCategoryId
Dim xCategoryName
DIm xCategoryOrder
Dim xLinkId
	
	afAddMenu = false 
	
	on error resume next
	
	xSql = "select distinct top 1 ｶﾃｺﾞﾘID,ｶﾃｺﾞﾘ表示順,ｶﾃｺﾞﾘ名称 "
	xSql = xSql & " from WM_ﾏｲﾒﾆｭｰ設定"
	xSql = xSql & " where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "'	"
	xSql = xSql & " order by ｶﾃｺﾞﾘ表示順 desc"

	select case cfMkArraySearchData(xSql,xCnt,xTemp,false) 
	case SQL_DATA_NONE
	
		xCategoryId = "1"
		xCategoryOrder = "1"
		xCategoryName = request("txtCatgoryName1")
	
		'ｶﾃｺﾞﾘﾃﾞｰﾀ作成
		xSql = "insert into WM_ﾏｲﾒﾆｭｰ設定 ("
		xSql = xSql & " SESSIONID,作成日時,企業CD,店舗CD,ﾕｰｻﾞID,ﾒﾆｭｰID,ｻﾌﾞﾒﾆｭｰID,"
		xSql = xSql & " LinkURL,LinkID,表示順,ｶﾃｺﾞﾘID,ｶﾃｺﾞﾘ名称,ｶﾃｺﾞﾘ表示順) values ( " 
		xSql = xSql & "'" & session.SessionID & "','" & apWkTime & "'," & session("ComCd") & ","
		xSql = xSql & session("BrcCd") & ",'" & session("LogonID") & "'," 
		xSql = xSql & "0,0,'',0,0," & xCategoryId & ",'" & xCategoryName & "'," & xCategoryOrder & ")" 

		objConn.execute xSql,xCnt
	
		if err<>0 then
			call asMessageHTML(99)
			call csOutputLogTxt(err.number, "afAddMenu(mymenulist.asp):" & err.Description & "【SQL】" & xSql, "Error","mymenu")
			exit function	
		end if		
			
	case SQL_SUCCESS
		xCategoryId = xTemp(0,0)
		xCategoryOrder = xTemp(1,0)
		xCategoryName = xTemp(2,0)		
	case SQL_NG
		call asMessageHTML(99)
		call csOutputLogTxt(err.number, "afAddMenu(mymenulist.asp):" & err.Description & "【SQL】" & xSql, "Error","mymenu")
		exit function
	end select
	
	
	xSql = "select isnull(max(LinkID),0) + 1 from WM_ﾏｲﾒﾆｭｰ設定"
	xSql = xSql & " where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "'	"

	select case  cfGetSearchData(xSql,xLinkId,false)	
	case SQL_NG
		call asMessageHTML(99)
		call csOutputLogTxt(err.number, "afAddMenu(mymenulist.asp):" & err.Description & "【SQL】" & xSql, "Error","mymenu")
		exit function
	end select	
	

	xSql = "insert into WM_ﾏｲﾒﾆｭｰ設定 ("
	xSql = xSql & " SESSIONID,作成日時,企業CD,店舗CD,ﾕｰｻﾞID,ﾒﾆｭｰID,ｻﾌﾞﾒﾆｭｰID,"
	xSql = xSql & " LinkURL,LinkID,表示順,ｶﾃｺﾞﾘID,ｶﾃｺﾞﾘ名称,ｶﾃｺﾞﾘ表示順) " 
	xSql = xSql & " select '" & session.SessionID & "','" & apWkTime & "'," & session("ComCd") & ","
	xSql = xSql & session("BrcCd") & ",'" & session("LogonID") & "'," 
	
	if vKbn = "1" then 'ﾒﾆｭｰ追加時
		xSql = xSql & request("hidMenuId") & "," & request("hidSubMenuId") & ",'" & replace(request("hidLinkUrl"),"'","''") & "',"
		xSql = xSql & xLinkId & ",isnull(max(表示順),0) + 1," & xCategoryId & ",'" & xCategoryName & "'," & xCategoryOrder
		xSql = xSql & " from WM_ﾏｲﾒﾆｭｰ設定"
		xSql = xSql & " where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "'	"
		xSql = xSql & "   and ｶﾃｺﾞﾘID=" & xCategoryId
	else             'ｶﾃｺﾞﾘ追加時
		xSql = xSql & "0,0,''," & xLinkId & ",0,isnull(max(ｶﾃｺﾞﾘID),0)+1,''," & cint(xCategoryOrder) + 1 
		xSql = xSql & " from WM_ﾏｲﾒﾆｭｰ設定"
		xSql = xSql & " where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "'	"			
	end if

	objConn.execute xSql,xCnt
	
	if err<>0 then
		call asMessageHTML(99)
		call csOutputLogTxt(err.number, "afAddMenu(mymenulist.asp):" & err.Description & "【SQL】" & xSql, "Error","mymenu")
		exit function	
	end if

	afAddMenu = true

end function
%>
<%
function afChangeOrder(byval vKbn)
'************************************************************************
'*  関数名　　: function afChangeOrder()
'*  版数　　　: 001
'*  機能概要　: ﾒﾆｭｰ or ｶﾃｺﾞﾘの並び順を変更する
'*  引数　　　: vKbn       :　3 ﾒﾆｭｰ　4 ｶﾃｺﾞﾘ
'*  引数　　　: vUpDownFlg :　1 上へ　2 下へ
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'************************************************************************
Dim xSql
Dim xCnt
Dim xTemp()
Dim xLinkId
Dim xNewId
Dim xNewOrder
Dim xOldId
Dim xOldOrder

Dim xIdName
Dim xOrderName

	
	afChangeOrder = false 
	
	on error resume next
	
	if vKbn = "3" then
		xIdName = "LinkID"
		xOrderName = "表示順"	
		xOldId = request("hidLinkId")
	else
		xIdName = "ｶﾃｺﾞﾘID"
		xOrderName = "ｶﾃｺﾞﾘ表示順"
		xOldId = request("hidId")
	end if
	
	xOldOrder = request("hidOrder")
	
	'ひとつ　上・下　のID、表示順を取得
	xSql = " select top 1 " & xIdName & "," & xOrderName & " from WM_ﾏｲﾒﾆｭｰ設定"
	xSql = xSql & " where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "'	"
	if vKbn = "3" then
		xSql = xSql & "   and ｶﾃｺﾞﾘID=" & request("hidId")
	end if
	if trim(request("hidUpDownFlg"))="1" then   '上へ
		xSql = xSql & "   and " & xOrderName & "< " & xOldOrder
		xSql = xSql & " order by " & xOrderName & " desc"	
	else                     '下へ
		xSql = xSql & "   and " & xOrderName & "> " & xOldOrder
		xSql = xSql & " order by " & xOrderName & " asc"
	end if

	select case cfMkArraySearchData(xSql,xCnt,xTemp,false) 
	case SQL_DATA_NONE
	case SQL_SUCCESS
		xNewId = xTemp(0,0)
		xNewOrder = xTemp(1,0)	
	case SQL_NG
		call asMessageHTML(99)
		call csOutputLogTxt(err.number, "afChangeOrder(mymenulist.asp):" & err.Description & "【SQL】" & xSql, "Error","mymenu")
		exit function
	end select
	
	'選択したものの表示順を、ひとつ　上・下　の表示順でUPDATE
	xSql = " UPDATE WM_ﾏｲﾒﾆｭｰ設定 set " & xOrderName & " =" & xNewOrder
	xSql = xSql & " where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "'	"
	xSql = xSql & "  and  " & xIdName & "= " &  xOldId

	objConn.execute xSql,xCnt
	
	if err<>0 then
		call asMessageHTML(99)
		call csOutputLogTxt(err.number, "afChangeOrder(mymenulist.asp):" & err.Description & "【SQL】" & xSql, "Error","mymenu")
		exit function	
	end if	

	'ひとつ　上・下　の表示順　を　選択したものの表示順でUPDATE
	xSql = " UPDATE WM_ﾏｲﾒﾆｭｰ設定 set " & xOrderName & " =" & xOldOrder
	xSql = xSql & " where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "'	"
	xSql = xSql & "  and  " & xIdName & "= " &  xNewId
 
	objConn.execute xSql,xCnt
	
	if err<>0 then
		call asMessageHTML(99)
		call csOutputLogTxt(err.number, "afChangeOrder(mymenulist.asp):" & err.Description & "【SQL】" & xSql, "Error","mymenu")
		exit function	
	end if

	afChangeOrder = true

end function
%>

<%
function afMoveCategory()
'************************************************************************
'*  関数名　　: function afMoveCategory()
'*  版数　　　: 001
'*  機能概要　: ﾒﾆｭｰのｶﾃｺﾞﾘを変更する
'*  引数　　　: なし
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'************************************************************************
Dim xSql
Dim xCnt
Dim xTemp()
Dim xLinkId
Dim xNewCategoryId
Dim xNewCategoryName
Dim xNewCategoryOrder
Dim xNewLinkOrder
Dim xOldCategoryId
Dim xOldCategoryOrder
Dim xOldLinkId
Dim xOldLinkOrder

	
	afMoveCategory = false 
	
	on error resume next
		
	xOldCategoryId = request("hidId")
	xOldCategoryOrder = request("hidOrder")
	xOldLinkId = request("hidLinkId")
	xOldLinkOrder = request("hidLinkOrder")
	
	'①ひとつ　上・下　のｶﾃｺﾞﾘIDを取得
	xSql = " select top 1 ｶﾃｺﾞﾘID,ｶﾃｺﾞﾘ表示順,ｶﾃｺﾞﾘ名称 from WM_ﾏｲﾒﾆｭｰ設定"
	xSql = xSql & " where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "'	"
	if trim(request("hidUpDownFlg"))="1" then   '上へ
		xSql = xSql & "   and ｶﾃｺﾞﾘ表示順< " & xOldCategoryOrder
		xSql = xSql & " order by ｶﾃｺﾞﾘ表示順 desc"	
	else                     '下へ
		xSql = xSql & "   and ｶﾃｺﾞﾘ表示順> " & xOldCategoryOrder
		xSql = xSql & " order by ｶﾃｺﾞﾘ表示順 asc"
	end if

	select case cfMkArraySearchData(xSql,xCnt,xTemp,false) 
	case SQL_DATA_NONE
	case SQL_SUCCESS
		xNewCategoryId = xTemp(0,0)
		xNewCategoryOrder = xTemp(1,0)
		xNewCategoryName = xTemp(2,0)
	case SQL_NG
		call asMessageHTML(99)
		call csOutputLogTxt(err.number, "afMoveCategory(mymenulist.asp):" & err.Description & "【SQL】" & xSql, "Error","mymenu")
		exit function
	end select
	
	'②ひとつ　上・下　のｶﾃｺﾞﾘIDの最終表示順＋1を取得	
	xSql = " select max(isnull(表示順,0))+1 from WM_ﾏｲﾒﾆｭｰ設定"
	xSql = xSql & " where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "'	"
	xSql = xSql & "   and ｶﾃｺﾞﾘID=" & xNewCategoryId
	select case cfMkArraySearchData(xSql,xCnt,xTemp,false) 
	case SQL_DATA_NONE
	case SQL_SUCCESS
		xNewLinkOrder = xTemp(0,0)
	case SQL_NG
		call asMessageHTML(99)
		call csOutputLogTxt(err.number, "afMoveCategory(mymenulist.asp):" & err.Description & "【SQL】" & xSql, "Error","mymenu")
		exit function
	end select
	
	
	'③選択したもののｶﾃｺﾞﾘID、ｶﾃｺﾞﾘ表示順を、①②で取得したｶﾃｺﾞﾘID、ｶﾃｺﾞﾘ表示順でUPDATE
	xSql = " UPDATE WM_ﾏｲﾒﾆｭｰ設定 set " 
	xSql = xSql & " ｶﾃｺﾞﾘID=" & xNewCategoryId
	xSql = xSql & ",ｶﾃｺﾞﾘ表示順=" & xNewCategoryOrder
	xSql = xSql & ",ｶﾃｺﾞﾘ名称='" & xNewCategoryName  & "'"
	xSql = xSql & ",表示順=" & xNewLinkOrder
	xSql = xSql & " where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "'	"
	xSql = xSql & "  and ｶﾃｺﾞﾘID= " & xOldCategoryId
	xSql = xSql & "  and LinkID= " & xOldLinkId

	objConn.execute xSql,xCnt
	
	if err<>0 then
		call asMessageHTML(99)
		call csOutputLogTxt(err.number, "afMoveCategory(mymenulist.asp):" & err.Description & "【SQL】" & xSql, "Error","mymenu")
		exit function	
	end if	

	'④選択したものより後ろのﾒﾆｭｰの表示順を-1する
	xSql = " UPDATE WM_ﾏｲﾒﾆｭｰ設定 set 表示順 = 表示順 -1"
	xSql = xSql & " where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "'	"
	xSql = xSql & "  and ｶﾃｺﾞﾘID= " & xOldCategoryId
	xSql = xSql & "  and 表示順>" & xOldLinkOrder
 
	objConn.execute xSql,xCnt
	
	if err<>0 then
		call asMessageHTML(99)
		call csOutputLogTxt(err.number, "afMoveCategory(mymenulist.asp):" & err.Description & "【SQL】" & xSql, "Error","mymenu")
		exit function	
	end if

	afMoveCategory = true

end function
%>
<%
function afDeleteMenu(byval vKbn)
'************************************************************************
'*  関数名　　: function afDeleteMenu()
'*  版数　　　: 001
'*  機能概要　: ﾒﾆｭｰ or ｶﾃｺﾞﾘの並び順を変更する
'*  引数　　　: vKbn       :　6 ﾒﾆｭｰ　7 ｶﾃｺﾞﾘ
'*  引数　　　: vUpDownFlg :　1 上へ　2 下へ
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'************************************************************************
Dim xSql
Dim xCnt
Dim xTemp()

	afDeleteMenu = false 
	
	on error resume next

	'①選択したﾒﾆｭｰ、ｶﾃｺﾞﾘを削除
	xSql = " Delete from WM_ﾏｲﾒﾆｭｰ設定"
	xSql = xSql & " where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "'	"
	xSql = xSql & "  and ｶﾃｺﾞﾘID= " & request("hidId")
	if vKbn = "6" then
		xSql = xSql & "  and LinkID= " & request("hidLinkId")
	end if
	
	objConn.execute xSql,xCnt
	
	if err<>0 then
		call asMessageHTML(99)
		call csOutputLogTxt(err.number, "afDeleteMenu(mymenulist.asp):" & err.Description & "【SQL】" & xSql, "Error","mymenu")
		exit function	
	end if	
	
	
	
	'②選択したものより後ろのものの表示順を-1する
	xSql = " UPDATE WM_ﾏｲﾒﾆｭｰ設定 "
	if vKbn = "6" then
		xSql = xSql & " set 表示順 = 表示順 -1"
		xSql = xSql & " where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "'	"
		xSql = xSql & "  and ｶﾃｺﾞﾘID= " & request("hidId")
		xSql = xSql & "  and 表示順>" & request("hidLinkOrder")
	else
		xSql = xSql & " set ｶﾃｺﾞﾘ表示順 = ｶﾃｺﾞﾘ表示順 -1"
		xSql = xSql & " where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "'	"
		xSql = xSql & "  and ｶﾃｺﾞﾘ表示順>" & request("hidOrder")
	
	end if
 
	objConn.execute xSql,xCnt
	
	if err<>0 then
		call asMessageHTML(99)
		call csOutputLogTxt(err.number, "afDeleteMenu(mymenulist.asp):" & err.Description & "【SQL】" & xSql, "Error","mymenu")
		exit function	
	end if

	afDeleteMenu = true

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
	
	on error resume next
		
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
	Dim xOldMenuGroup
	Dim xOldSubGroup
	
	xOldMenuGroup = ""
	xOldSubGroup  = ""
	Dim xCategoryCnt
	xCategoryCnt = 0
%>
<body style="margin:0px;" onload="afjOnload();">
<form name="frmMenuList" action="mymenulist.asp" method="post" target="_self" onsubmit="return false;">
<table cellspacing="0" cellpadding="0" border="0" leftmargin="10px" width="775px" height="100%">
<tr height="30px">
<td width="15px"></td>
<td align="right" valign="top" width="350px"> 
	<input type="button" name="btnAddSpase" value="空メニュー追加 >>" onclick="afjAddMenu(0,0,'')" style="cursor: pointer">&nbsp;&nbsp;&nbsp;
</td>
<td align="right" valign="top">
	<input type="button" name="btnAddCategory" value="カテゴリ追加" onclick="afjAddCategory()" style="cursor: pointer">	
</td>
</tr>
<tr>
<td width="15px"></td>
<td align="left" valign="top" width="350px"> 
	<div id="Layer_Left" style="position:relative; height:98%;width:95%; overflow-y:scroll;left: 0px;border:solid 1px gray;padding-left:0px">
	
		<table width="100%" border="0" bgcolor="<%=CON_FieldColor%>" class="clsTbl">
	<%for xIdx = 0 to apMenuCnt -1 %>	
		<%if trim(xOldMenuGroup) <> trim(apMenuData(0,xIdx)) then%>
			<tr bgcolor="<%=CON_TitleColor%>">
				<td colspan="2" class="clsTd"><font color="white"><%=apMenuData(2,xIdx)%></font></td>
			</tr>
			<%xOldMenuGroup=apMenuData(0,xIdx)%>
		<%end if%>
		<%if trim(xOldMenuGroup) <> trim(apMenuData(0,xIdx)) or trim(xOldSubGroup) <> trim(apMenuData(1,xIdx)) then%>
			<tr bgcolor="<%=CON_SubTitleColor%>">
				<td colspan="2" class="clsTd"><font color="white"><%=apMenuData(3,xIdx)%></font></td>
			</tr>
			<%xOldSubGroup=apMenuData(1,xIdx)%>
		<%end if%>		
			<tr>
				<td class="clsTd"><%=apMenuData(4,xIdx)%></td>
				<td width="40px" class="clsTd">
					<input type="button" name="btnAddMenu" value="追加" style="cursor: pointer"
					onclick="afjAddMenu(<%=apMenuData(0,xIdx)%>,<%=apMenuData(1,xIdx)%>,'<%=replace(apMenuData(5,xIdx),"'","\'")%>')">
				</td>
			</tr>
	<%next%>
		</table>
	</div>
</td>
<td align="left" valign="top">
	<div id="Layer_Right" style="position:relative; height:98%;width:100%; overflow-y:scroll;left: 0px;border:solid 1px gray;padding-left:0px">
		<table width="100%" border="0" bgcolor="<%=CON_FieldColor%>" class="clsTbl">
  <%if apMyMenuCnt = 0 then  'ﾃﾞｰﾀなし→空ｶﾃｺﾞﾘを表示%>
			<tr bgcolor="<%=CON_SubTitleColor%>">
				<td class="clsTd">
					<input type="text" style="width:280px" value name="txtCategoryName" maxlength="20">
				</td>				
			</tr>
			<input type="hidden" name="hidCategoryId" value="1">
			<input type="hidden" name="hidMenuCnt" value="1">
			<%xCategoryCnt=xCategoryCnt+1%>
  <%else%>
	<%for xIdx=0 to apMyMenuCnt-1  'ﾜｰｸのﾃﾞｰﾀ件数分表示%>
		<%if trim(apMyMenuData(8,xIdx)) ="0" then 'ｶﾃｺﾞﾘ行%>
			<tr bgcolor="<%=CON_SubTitleColor%>">
				<td class="clsTd" colspan>
					<input type="text" style="width:280px" value="<%=apMyMenuData(1,xIdx)%>" name="txtCategoryName" maxlength="20">
				</td>
				<td width="12px" class="clsTd"></td>
				<td width="12px" class="clsTd"></td>				
				<td width="12px" class="clsTd">
					<%if trim(apMyMenuData(11,xIdx))="0" then%>
					<img src="images/icoUpBlack2.gif" WIDTH="12" HEIGHT="15" style="cursor: pointer"
					onclick="afjChangeOrder(4,<%=apMyMenuData(0,xIdx)%>,<%=apMyMenuData(2,xIdx)%>,1)">
					<%else%>
					<img src="images/icoUpGray2.gif" WIDTH="12" HEIGHT="15">
					<%end if%>
				</td>
				<td width="12px" class="clsTd">
					<%if trim(apMyMenuData(12,xIdx))="0" then%>
					<img src="images/icoDownBlack2.gif" WIDTH="12" HEIGHT="15" style="cursor: pointer"
					onclick="afjChangeOrder(4,<%=apMyMenuData(0,xIdx)%>,<%=apMyMenuData(2,xIdx)%>.2)">
					<%else%>
					<img src="images/icoDownGray2.gif" WIDTH="12" HEIGHT="15">
					<%end if%>				
				</td>			
				<td width="15px" class="clsTd">
					<input type="button" name="btnDelete" value="削" style="background-color:dimgray;color:white;cursor: pointer"
					onclick="afjDeleteMenu(7,<%=apMyMenuData(0,xIdx)%>,<%=apMyMenuData(2,xIdx)%>)">					
				</td>
				<%xCategoryCnt=xCategoryCnt+1%>			
			</tr>
			<input type="hidden" name="hidCategoryId" value="<%=apMyMenuData(0,xIdx)%>">
			<input type="hidden" name="hidMenuCnt" value="<%=apMyMenuData(13,xIdx)%>">
		<%else%>
			<tr>
				<td class="clsTd"><%=apMyMenuData(7,xIdx)%></td>
				<td width="12px" class="clsTd">
					<%if trim(apMyMenuData(9,xIdx))="0" then%>
					<img src="images/icoUpRed1.gif" WIDTH="12" HEIGHT="8" style="cursor: pointer"
					onclick="afjChangeOrder(3,<%=apMyMenuData(0,xIdx)%>,<%=apMyMenuData(8,xIdx)%>,1,<%=apMyMenuData(6,xIdx)%>)">
					<%else%>
					<img src="images/icoUpGray1.gif" WIDTH="12" HEIGHT="8">
					<%end if%>	
				</td>
				<td width="12px" class="clsTd">
					<%if trim(apMyMenuData(10,xIdx))="0" then%>
					<img src="images/icoDownRed1.gif" WIDTH="12" HEIGHT="8" style="cursor: pointer"
					onclick="afjChangeOrder(3,<%=apMyMenuData(0,xIdx)%>,<%=apMyMenuData(8,xIdx)%>,2,<%=apMyMenuData(6,xIdx)%>)">
					<%else%>
					<img src="images/icoDownGray1.gif" WIDTH="12" HEIGHT="8">
					<%end if%>						
				</td>
				<td width="12px" class="clsTd">
					<%if trim(apMyMenuData(11,xIdx))="0" then%>
					<img src="images/icoUpRed2.gif" WIDTH="12" HEIGHT="15" style="cursor: pointer"
					onclick="afjChangeOrder(5,<%=apMyMenuData(0,xIdx)%>,<%=apMyMenuData(2,xIdx)%>,1,<%=apMyMenuData(6,xIdx)%>,<%=apMyMenuData(8,xIdx)%>)">
					<%else%>
					<img src="images/icoUpGray2.gif" WIDTH="12" HEIGHT="15">
					<%end if%>					
				</td>			
				<td width="12px" class="clsTd">
					<%if trim(apMyMenuData(12,xIdx))="0" then%>
					<img src="images/icoDownRed2.gif" WIDTH="12" HEIGHT="15" style="cursor: pointer"
					onclick="afjChangeOrder(5,<%=apMyMenuData(0,xIdx)%>,<%=apMyMenuData(2,xIdx)%>,2,<%=apMyMenuData(6,xIdx)%>,<%=apMyMenuData(8,xIdx)%>)">
					<%else%>
					<img src="images/icoDownGray2.gif" WIDTH="12" HEIGHT="15">
					<%end if%>	
				</td>			
				<td width="15px" class="clsTd">
					<input type="button" name="btnDelete" value="削"  style="color:black;cursor: pointer;"
					onclick="afjDeleteMenu(6,<%=apMyMenuData(0,xIdx)%>,<%=apMyMenuData(2,xIdx)%>,<%=apMyMenuData(6,xIdx)%>,<%=apMyMenuData(8,xIdx)%>)">
				</td>				
			</tr>
		<%end if%>
	<%next%>
  <%end if%>	
		</table>
	</div>
</td>
</tr>
</table>

	<input type="hidden" name="rdoTaisyo" value="<%=apTouseiKbn%>">
	<input type="hidden" name="hidWkTime" value="<%=apWkTime%>">
	<input type="hidden" name="hidPhase"> 
	<input type="hidden" name="hidMenuId">
	<input type="hidden" name="hidSubMenuId">
	<input type="hidden" name="hidLinkUrl">
	<input type="hidden" name="hidId">
	<input type="hidden" name="hidOrder">
	<input type="hidden" name="hidLinkId">
	<input type="hidden" name="hidLinkOrder">
	<input type="hidden" name="hidUpDownFlg">
	<input type="hidden" name="hidDeleteFlg">

</form>

</body>
<script Language="JavaScript">
<!--
	//	ﾒﾆｭ-追加時
	function afjAddMenu(vMenuId,vSubMenuId,vLinkUrl){

		if (afChkCategory()==false){return false;}
		
		for (xIdx=0;xIdx< frmMenuList.btnAddMenu.length; xIdx++) {
			frmMenuList.btnAddMenu[xIdx].disabled=true;
		}
		frmMenuList.hidPhase.value = 1;
		frmMenuList.hidMenuId.value = vMenuId;
		frmMenuList.hidSubMenuId.value = vSubMenuId;
		frmMenuList.hidLinkUrl.value = vLinkUrl;
		
		frmMenuList.submit();
	}
	
	//	ｶﾃｺﾞﾘ追加時
	function afjAddCategory(){

		if (afChkCategory()==false){return false;}

		frmMenuList.hidPhase.value=2;		
		frmMenuList.submit();
	}	
	
	//	表示順変更時
	function afjChangeOrder(vKbn,vId,vOrder,vUpDownFlg,vLinkId,vLinkOrder){
	
		if (afChkCategory()==false){return false;}
	
		frmMenuList.hidPhase.value = vKbn;
		frmMenuList.hidId.value = vId;
		frmMenuList.hidOrder.value = vOrder;
		frmMenuList.hidUpDownFlg.value = vUpDownFlg;
		frmMenuList.hidLinkId.value = vLinkId;
		frmMenuList.hidLinkOrder.value = vLinkOrder;
		
		frmMenuList.submit();
	}
	
	//	削除押下時
	function afjDeleteMenu(vKbn,vId,vOrder,vLinkId,vLinkOrder){
	
		if (afChkCategory()==false){return false;}
		for (xIdx=0;xIdx< frmMenuList.btnDelete.length; xIdx++) {
			frmMenuList.btnDelete[xIdx].disabled=true;
		}	
		frmMenuList.hidPhase.value = vKbn;
		frmMenuList.hidId.value = vId;
		frmMenuList.hidOrder.value = vOrder;
		frmMenuList.hidLinkId.value = vLinkId;
		frmMenuList.hidLinkOrder.value = vLinkOrder;
		
		frmMenuList.submit();
	}
	
	//  登録押下時
	function afClkTouroku(){
	
		if (afChkCategory()==false){return false;}
		
		for (xIdx=0;xIdx<document.getElementsByName("hidMenuCnt").length;xIdx++){		
			if (document.getElementsByName("txtCategoryName")[xIdx].value==''){
				alert("カテゴリ名を入力してください");
				document.getElementsByName("txtCategoryName")[xIdx].focus();
				return false;
			}
			if (eval(document.getElementsByName("hidMenuCnt")[xIdx].value)==1){
				alert("メニューが選択されていません");
				document.getElementsByName("txtCategoryName")[xIdx].focus();
				return false;
			}			
		}
		frmMenuList.action="usermenu.asp"
		frmMenuList.target="_top"	
		frmMenuList.submit();
	}
	
	//  マイメニューの削除押下時
	function afClkDelete(){
		<%select case apTouseiKbn%>
		<%case  "1"%>
			if (confirm("マイメニューを削除しますか？")==false){return false;}
		<%case  "2"%>
			if (confirm("本部統制メニュー（本部ユーザ用）を削除しますか？\n※次画面で削除対象ユーザを選択します")==false){return false;}
		<%case  "3"%>
			if (confirm("本部統制メニュー（店舗ユーザ用）を削除しますか？\n※次画面で削除対象ユーザを選択します")==false){return false;}
		<%end select%>
		
		frmMenuList.action="usermenu.asp"
		frmMenuList.target="_top"
		frmMenuList.hidDeleteFlg.value="1"
		frmMenuList.submit();
	}	
	
	// フォーカスセット
	function afjOnload(){
		//document.getElementsByName('txtCategoryName')[<%=xCategoryCnt-1%>].focus()
	}
	
	// ｶﾃｺﾞﾘ名称入力チェック
	function afChkCategory(){
		for (xIdx=0;xIdx<document.getElementsByName("hidMenuCnt").length;xIdx++){		
			if (csFuncChkSQL(document.getElementsByName("txtCategoryName")[xIdx])==false){
				return false;
			}
			if (csFuncChkLength(document.getElementsByName("txtCategoryName")[xIdx],20)==false){
				return false;
			}			
		}
		return true;
	}
	
	
<%call csFuncChkSQL%>
<%call csFuncChkLength%>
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
Dim xMessage

select case cint(pResuleCd)
case 1
	xMessage = ""
case else
	xMessage = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください。"
end select

%>
<body style="margin:0px;">

<table cellspacing="0" cellpadding="0" border="0" leftmargin="10px" width="770px" height="100%">
<tr>
<td align="center" valign="middle"> 
	<font color="red"><b><%=xMessage%></b></font>
</td>
</tr>
</table>
</body>
</html>
<%
End Sub
%>