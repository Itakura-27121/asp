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
'*                : Rev 16.6.13  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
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
Dim aglngKigyoCD		'企業CD
Dim agarrChk()
Dim agintChoose
Dim agintTenpo
Dim agintKaishiichi
Dim Fromdate
Dim Todate
Dim apstrSystemDate		'システム日付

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
'*            : Rev 16.6.13  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
Dim apintindex
	'セッションチェック
	if not cfSessionChk then exit sub
	
    Call csWriteAccessLog("デシル分析照会（DM発行）") 'データ取得時アクセスログの出力

	'システム日付	
	apstrSystemDate = cfSetDatetime()

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(true,apstrSystemDate)
	end if

	redim preserve agarrChk(1,9)
	aglngKigyoCD = Request("hidKigyoCD")							'企業Cd
	agintKaishiichi = request("selPrint")
	Fromdate = request("hidFrom")
	Todate = request("hidTo")
	
	for apintindex = 0 to 9
		agarrChk(1,apintindex) = (10 - cint(apintindex))
		agarrChk(0,apintindex) = Request("chkPrint" & apintindex & "")
	next
	agintTenpo = request("selTenpo")
	agintChoose = request("rdoSort")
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
'*  　　　　  : 2010/06/16 Rev 10.6.16 SVF化 by 田坂
'************************************************************************
Dim apSelect
Dim apintindex
Dim apstrField
Dim apstrTenpo
Dim apFlg
Dim xIdx

	afSetSQL = false
	
	if agintTenpo = "NOSELECT" then
		apstrTenpo = ""
	else
		apstrTenpo = ""
	end if
	
	select case agintChoose
	case 0
		apstrTenpo = apstrTenpo & "金額"
	case 1
		apstrTenpo = apstrTenpo & "客数"
	case 2
		apstrTenpo = apstrTenpo & "回数"
	end select
	
	agstrSQL =""
	
	'DMプリント開始位置に合うように空白行を挿入
	for xIdx = 0 to CInt(agintKaishiichi)-1
		agstrSQL = agstrSQL & "SELECT "
		agstrSQL = agstrSQL & "      0 顧客CD "
		agstrSQL = agstrSQL & "    , '' 氏名 "
		agstrSQL = agstrSQL & "    , '' 住所 "
		agstrSQL = agstrSQL & "    , '' 郵便番号 "
		agstrSQL = agstrSQL & "    , '' 会社名 "
		agstrSQL = agstrSQL & "    , '' 役職 "
		agstrSQL = agstrSQL & "UNION ALL "
	next
	
	agstrSQL = agstrSQL & "select I_顧客.顧客CD,IsNull(I_顧客.氏名,'') 氏名,I_顧客.住所,I_顧客.郵便番号,I_顧客.会社名,I_顧客.役職"
	agstrSQl = agstrSQL & " from I_顧客 inner join I_顧客実績 "
	agstrSQl = agstrSQL & " left join M_店舗 on I_顧客実績.企業CD = M_店舗.企業CD and I_顧客実績.来店店舗 = M_店舗.店舗CD"
	agstrSQl = agstrSQL & " on I_顧客.企業CD = I_顧客実績.企業CD and I_顧客.顧客CD = I_顧客実績.顧客CD "
	agstrSQl = agstrSQL & " left join M_社員 on I_顧客.企業CD = M_社員.企業CD AND I_顧客.担当者CD = M_社員.社員CD "
	agstrSQl = agstrSQL & " where I_顧客.企業CD = " & aglngKigyoCD 
	
	if agintTenpo <> "NOSELECT" then
		agstrsql = agstrsql & " and I_顧客実績.店舗CD = " & agintTenpo	
	end if
	agstrsql = agstrsql & " and I_顧客実績.来店日 >= '" & Fromdate & "'"
	agstrsql = agstrsql & " and I_顧客実績.来店日 <= '" & Todate & "'"
	apFlg = 0
	for apintindex = 0 to 9
		if agarrChk(0,apintindex) = "on" then
			if apFlg = 0 then
				agstrsql = agstrsql & " and (ﾃﾞｼﾙ" & apstrTenpo & "ﾗﾝｸ = " & agarrChk(1,apintindex)
				apFlg = 1
			else
				agstrsql = agstrsql & " or ﾃﾞｼﾙ" & apstrTenpo & "ﾗﾝｸ = " & agarrChk(1,apintindex)
			end if
		end if
	next
	agstrsql = agstrsql & ")"
	agstrsql = agstrsql & "ORDER BY "
	agstrsql = agstrsql & "    顧客CD "
	agstrsql = agstrsql & "    , 郵便番号 "	

	select case cfMkArraySearchData(agstrSQL,agTemp,agarrtemp,True)	
	case SQL_NG		
		call csOutputLogTxt(err.number, "afSetSQL(crw.asp):" & err.Description & "【SQL】" & agstrsql, "Error","gif230")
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
'*  　　　　  : 2010/06/16 Rev 10.6.16 SVF化,操作監視履歴処理追加 by 田坂
'*            : Rev 16.6.13  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
    Dim xobjSvf '帳票エンジン
	
	'帳票出力
	'★★★★ここから★★★★★
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor

	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gir260.xml"

	'データ抽出SQL
	xobjSvf.pSql = agstrSQL
	
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(true, apstrSystemDate)
	End If
				
	If fname <> "" Then ' 成功
		'ActiveX Controlのコードを作成します。
		Call SendActiveXHTML_PDF(True, "")

        Call csWriteAccessLogSuccess("デシル分析照会（DM発行）") 'データ取得成功時アクセスログの出力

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
		Call cfSrchWriteEndLog(true, apstrSystemDate)
	End If

	'HTML作成
	%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	<body>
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

