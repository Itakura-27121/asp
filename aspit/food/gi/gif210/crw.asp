<%@ Language=VBScript %>
<% option explicit%>
<%
Response.Buffer = TRUE 

Dim fName
Dim bHeaderAdded

'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 002
'*  機能概要　　　:プレビュー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/01/21 Ver 001 版数を001とする  by みやぎ
'*  　　　　	  : 2010/06/16 Rev 10.6.16 SVF化,操作監視履歴処理追加 by 田坂
'************************************************************************
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_StyleSheet %>">

<script language="javascript">
<!--  
//ブラウザの戻るボタンを無効化
history.forward();

  
function asCloseWin()
    {
        top.window.close();
    }
-->
</script>
<%
Dim agintError
Dim agstrSQL
Dim agTemp
Dim agarrtemp()
Dim agstrSessionID		'セッションID
Dim agstrSysDate		'作成日時
Dim aglngKigyoCD		'企業CD
Dim agintSort
Dim agintKaishiichi
Dim aglngTenpo

call main

Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/21 Ver 001 版数を001とする  by みやぎ
'*  　　　　  : 2010/06/16 Rev 10.6.16 操作監視履歴処理追加 by 田坂
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
	'call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
	'call csSetRPTSTATUS()

	agstrSessionID	= Request("hidSessionID")						'セッションID
	agstrSysDate	= Request("hidSysDate")							'作成日付
	aglngKigyoCD = Request("hidKigyoCD")							'企業Cd
	agintSort = Request("rdoSort")
	agintKaishiichi = request("selPrint")
	aglngTenpo = Request("selTenpo")								'店舗CD
	
	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(true,agstrSysDate)
	end if
	
	if afSetSQL = false then 
		call asDataNoneHTML
		exit sub	
	end if
	
	call afOpenRpt
	
end sub

function afSetSQL()
'************************************************************************
'*  関数名　　: function afSetSQL() 
'*  版数　　　: 002
'*  機能概要　: SQL文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/21 Ver 001 版数を001とする  by みやぎ
'*  更新履歴　: 2008/05/15 Rev 8.5.15 ﾊﾞｸﾞ対応(Null回避、顧客を店舗CDで絞込）by大庭
'*  　　　　  : 2010/06/16 Rev 10.6.16 SVF化 by 田坂
'************************************************************************
Dim apSelect
Dim xIdx

	afSetSQL = false

	agstrSQL = ""
	'DMプリント開始位置に合うように空白行を挿入
	for xIdx = 0 to CInt(agintKaishiichi)-1
		agstrSQL = agstrSQL & "SELECT "
		agstrSQL = agstrSQL & "      '' 氏名 "
		agstrSQL = agstrSQL & "    , '' 会社名 "
		agstrSQL = agstrSQL & "    , '' 住所 "
		agstrSQL = agstrSQL & "    , '' 郵便番号 "
		agstrSQL = agstrSQL & "    , '' 役職 "
		agstrSQL = agstrSQL & "    , 0  顧客CD "
		agstrSQL = agstrSQL & "UNION ALL "
	next
	
	agstrsql = agstrsql & " SELECT isnull(WI_RFM分析.氏名,'') as 氏名,WI_RFM分析.会社名,WI_RFM分析.住所,I_顧客.郵便番号,I_顧客.役職,WI_RFM分析.顧客CD"
	agstrsql = agstrsql & " FROM WI_RFM分析 inner join "
	agstrsql = agstrsql & "(select * from I_顧客 where 企業CD=" & aglngKigyoCD
	if cstr(aglngTenpo) <> trim(request("hidHonbuCD")) then		 
		agstrsql = agstrsql & " and 店舗CD=" & aglngTenpo
	end if
	agstrsql = agstrsql & ") as I_顧客"
	agstrsql = agstrsql & " on WI_RFM分析.顧客CD = I_顧客.顧客CD "
	agstrsql = agstrsql & " WHERE WI_RFM分析.SESSIONID = '" & agstrSessionID & "' and WI_RFM分析.作成日時= '" & agstrSysDate &"' "
	agstrsql = agstrsql & " and WI_RFM分析.DM区分 = 1 "
	agstrsql = agstrsql & " order by 顧客CD,郵便番号"
	
	select case cfMkArraySearchData(agstrSQL,agTemp,agarrtemp,True)	
	case SQL_NG
		call csOutputLogTxt(err.number, "afSetSQL(crw.asp):" & err.Description & "【SQL】" & agstrsql, "Error","gif210")
		exit function
	case SQL_DATA_NONE	
		exit Function
	end select
	
	afSetSQL = true
	
end function


function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 002
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/21 Ver 001 版数を001とする  by みやぎ
'*  　　　　  : 2010/06/16 Rev 10.6.16 SVF化 by 田坂
'************************************************************************
    Dim xobjSvf '帳票エンジン
	
	'帳票出力
	'★★★★ここから★★★★★

	on error resume next
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor

	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gir260.xml"

	'データ抽出SQL
	xobjSvf.pSql = agstrsql
	
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(true, agstrSysDate)
	End If
				
	If fname <> "" Then ' 成功
		'ActiveX Controlのコードを作成します。
		Call SendActiveXHTML_PDF(True, "")
	Else '<!-- rptServer.RunReport() 失敗 -->
		Call SendRunReportError()
	End If

	Call CloseAndCleanup()
	
	'★★★★ここまで★★★★★

    'データベース接続解除
	call cfCloseDatabase
	
	
end function

Sub asDataNoneHTML()
'************************************************************************
'*  関数名　　: Sub asDataNone_HTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/21 Ver 001 版数を001とする  by みやぎ
'*  　　　　  : 2010/06/16 Rev 10.6.16 操作監視履歴処理追加 by 田坂
'************************************************************************

	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(true, agstrSysDate)
	End If

	'HTML作成
	%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	<body >
	<table width="100%" height="100%">
	<TR align="center" ><TD align=center>
	<strong><font color="red" size=3 >該当データはありませんでした</font></strong>
	<p>
	<form target="RptFrame" id=form1 name=form1>
	<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 80px" id="button1" name="button1" onclick="asCloseWin();">
	</form>
	</TD>
	</TR>
	</TABLE>
	</body>
	</html>
	<%
end sub
%>

