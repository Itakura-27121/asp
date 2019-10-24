<%@ Language=VBScript %>
<% option explicit%>
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt

'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 002
'*  機能概要　　　: オーダブック作成のプレビュー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2003/08/19 Ver 3.8.19 GMR270をｺﾋﾟｰし新規作成  by 藤田
'*  　　　　		 : 2004/03/17 Ver 4.3.17 食材コード表示機能追加対応(エラー回避)  by toho大森
'************************************************************************
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<title>オーダブック印刷</title> 
<script language="javascript">
<!--  
//ブラウザの戻るボタンを無効化
history.forward();
parent.opener.document.imgKensaku.disabled=false;
parent.opener.document.imgKensaku.src="../images/kensakukaishi.gif";
parent.opener.document.imgShiiresakiPreview.disabled=false;
parent.opener.document.imgShiiresakiPreview.src="images/shiiresakipreview.gif";
<%if Request("hidFormat") = "1" then%>
	parent.opener.document.imgPreview.disabled=false;
	parent.opener.document.imgPreview.src="../images/preview.gif";
<%end if%>
  
function asCloseWin()
    {
        top.window.close();
    }
//-->
</script>
<%

'Response.Write Request.QueryString("hidPage")
'Response.Write Request.QueryString("hidDate")
'Response.Write Request.QueryString("hidTime")

Dim xSQL

call main

Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	call afOpenRpt
	
end sub


function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 003
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/09 Ver 001 版数を001とする  by 大谷
'*  　　　　　: 2001/11/21 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'*  　　　　　: 2002/01/21 Ver 003 仕入先の場合、企業名の表示を変更  by 高松
'*  　　　　　: 2004/03/17 Ver 004 食材コード表示機能追加対応(エラー回避)  by toho大森
'************************************************************************
Dim apstrSysDate		'ｼｽﾃﾑ日付
Dim apstrSessionID		'ｾｯｼｮﾝID

Dim apstrUserID			'ﾕｰｻﾞｰID
Dim apintKigyoCd		'企業CD
Dim apintTenpoCd		'店舗CD
Dim apintHakkoKbn		'発行区分
Dim agintTenpoKbn		'店舗区分（0：店舗 1:本部）
Dim agstrSelHacchu		'選択店舗CD
Dim agintSelHacchuCnt	'選択店舗件数

'*** 2001/11/21 add start takamatsu ***
Dim agintComType		'利用者区分
Dim agintJyokenKbn		'検索条件
Dim aghidKigyoCd 		'企業コード
'*** 2001/11/21 add end takamatsu ***	

'*** 20012/01/21 add start takamatsu ***	
Dim  aghidKigyoNm 		'企業名称
'*** 20012/01/21 add end takamatsu ***	

Dim apstrSql			'SQL文
Dim xBiko
Dim xKigyo

	apstrSysDate	= cfSetDatetime()			'ｼｽﾃﾑ日付

	apstrSessionID	= Request("hidSessionId")	'ｾｯｼｮﾝID
	apintKigyoCd	= Request("hidKigyoCd")		'企業CD
	apintTenpoCd	= Request("hidTenpoList")	'店舗CD
	apintHakkoKbn	= Request("hidHakkoKbn")	'発行区分
	agintTenpoKbn	= Request("hidTenpoKbn")	'店舗区分

	agstrSelHacchu	= Request("hidMeisai")		'発注分類CD
	agintSelHacchuCnt= Request("hidMeisaiCnt")
	
	'*** 20012/01/21 add start takamatsu ***	
	aghidKigyoNm	= Request("hidKigyoNm")		'企業名称
	'*** 20012/01/21 add end takamatsu ***	
	
	'*** 2001/11/21 add start takamatsu ***
	agintJyokenKbn = Request("hidJyoken")		'検索条件
	agintComType = Session("wk_ComType")		'利用者区分
	if agintComType = CON_SIIRE then '【仕入先】
		aghidKigyoCd = Request("hidKigyoList")	'企業コード
	end if
	
	'データベース接続
	call cfConnectDatabase

	'TimeOut時間の設定

	'ワークテーブルの作成：パラメータ(コード出力区分)追加
	if agintComType = CON_SIIRE then '【仕入先】	2002/04/01	miyagi
		xSQL = "execute PM_ｵｰﾀﾞﾌﾞｯｸ作成取得仕入 '" & apstrSessionID & "','" & apstrSysDate & "'," _
			 & "" & aghidKigyoCd & "," & apintTenpoCd & "," & apintHakkoKbn & "," & agintTenpoKbn & "," _
			 & "'" & agstrSelHacchu & "', " & agintSelHacchuCnt & "," _
			 & cInt(agintJyokenKbn) & ", " & cInt(agintComType) & "," & apintKigyoCd _ 
			 & ",1"
		xKigyo=aghidKigyoCd
	else
		if cint(agintJyokenKbn)=1 then
			xSQL = "execute PM_ｵｰﾀﾞﾌﾞｯｸ作成取得 '" & apstrSessionID & "','" & apstrSysDate & "'," _
				 & "" & apintKigyoCd & "," & apintTenpoCd & "," & apintHakkoKbn & "," & agintTenpoKbn & "," _
				 & "'" & agstrSelHacchu & "', " & agintSelHacchuCnt & "," _
				 & cInt(agintJyokenKbn) & ", " & cInt(agintComType) & ",0" _ 
				 & ",1"
		else			 
			xSQL = "INSERT INTO WM_ｵｰﾀﾞﾌﾞｯｸ作成 ("
			xSQL = xSQL & "SESSIONID"
			xSQL = xSQL & ",作成日時"
			xSQL = xSQL & ",改ページCD"
			xSQL = xSQL & ",店舗CD"
			xSQL = xSQL & ",店舗名称"
			xSQL = xSQL & ",店舗TEL"
			xSQL = xSQL & ",店舗FAX"
			xSQL = xSQL & ",発注分類CD"
			xSQL = xSQL & ",発注分類名称"
			xSQL = xSQL & ",仕入先CD"
			xSQL = xSQL & ",仕入先名称"
			xSQL = xSQL & ",優先順位"
			xSQL = xSQL & ",発注曜日1"
			xSQL = xSQL & ",発注曜日2"
			xSQL = xSQL & ",発注曜日3"
			xSQL = xSQL & ",発注曜日4"
			xSQL = xSQL & ",発注曜日5"
			xSQL = xSQL & ",発注曜日6"
			xSQL = xSQL & ",発注曜日7"
			xSQL = xSQL & ",食材CD"
			xSQL = xSQL & ",商品名称"
			xSQL = xSQL & ",規格"
			xSQL = xSQL & ",発注単位"
			xSQL = xSQL & ",大分類CD"
			xSQL = xSQL & ",大分類名称"
			xSQL = xSQL & ",中分類CD"
			xSQL = xSQL & ",食材優先順位"
			xSQL = xSQL & ",取扱開始日"
			xSQL = xSQL & ",取扱終了日 )"
			'SELECT
			xSQL = xSQL & " SELECT '" & apstrSessionID & "'"
			xSQL = xSQL & ",'" & apstrSysDate & "'"
			if cint(apintHakkoKbn)=0 then
				xSQL = xSQL & ",CASE WHEN WK_店舗食材.配送部門CD=0 THEN "
				xSQL = xSQL & "      CASE VM_店舗仕入先選択.OB表改ﾍﾟｰｼﾞ有無 WHEN 0"
				xSQL = xSQL & "      THEN right('0000' + CONVERT(varchar,WK_OB.店舗CD),4) + right('0000' + CONVERT(varchar,WK_OB.発注分類CD),4) + '000000000000'"
				xSQL = xSQL & "      ELSE right('0000' + CONVERT(varchar,WK_OB.店舗CD),4) + right('0000' + CONVERT(varchar,WK_OB.発注分類CD),4) + right('0000' + CONVERT(varchar,VM_店舗仕入先選択.優先順位),4) + right('00000000' + CONVERT(varchar,VM_店舗仕入先選択.仕入先CD),8) END"
				xSQL = xSQL & " ELSE"    
				xSQL = xSQL & "      CASE WK_配送店舗設定.OB表改ﾍﾟｰｼﾞ有無 WHEN 0"
				xSQL = xSQL & "      THEN right('0000' + CONVERT(varchar,WK_OB.店舗CD),4) + right('0000' + CONVERT(varchar,WK_OB.発注分類CD),4) + '000000000000'"
				xSQL = xSQL & "      ELSE right('0000' + CONVERT(varchar,WK_OB.店舗CD),4) + right('0000' + CONVERT(varchar,WK_OB.発注分類CD),4) + 'Z999' + right('00000000' + CONVERT(varchar,WK_配送店舗設定.配送部門CD),8) END"
				xSQL = xSQL & " END"    
			else
				xSQL = xSQL & ",right('0000' + CONVERT(varchar,WK_OB.店舗CD),4) + right('0000' + CONVERT(varchar,WK_OB.発注分類CD),4)"
			end if
			xSQL = xSQL & ",WK_OB.店舗CD"
			xSQL = xSQL & ",M_店舗.店舗名称"
			xSQL = xSQL & ",M_店舗.電話番号"
			xSQL = xSQL & ",M_店舗.FAX番号"
			xSQL = xSQL & ",WK_OB.発注分類CD"
			xSQL = xSQL & ",M_発注分類.発注分類名称"
			if cint(apintHakkoKbn)=0 then
				xSQL = xSQL & ",CASE WHEN WK_店舗食材.配送部門CD=0 THEN VM_店舗仕入先選択.仕入先CD ELSE WK_店舗食材.配送部門CD END"
				xSQL = xSQL & ",CASE WHEN WK_店舗食材.配送部門CD=0 THEN VM_企業仕入先.仕入先略称 ELSE WK_配送部門.店舗名称 END"
				xSQL = xSQL & ",CASE WHEN WK_店舗食材.配送部門CD=0 THEN VM_店舗仕入先選択.優先順位 ELSE 99999 END"
			else
				xSQL = xSQL & ",0,'',0"
			end if
			if cint(apintHakkoKbn)=0 then
				xSQL = xSQL & ",CASE CASE WHEN WK_店舗食材.配送部門CD=0 THEN VM_配送店舗.納品日1 ELSE WK_配送部門配送.納品日1 END WHEN 1 THEN '日' WHEN 2 THEN '月'  WHEN 3 THEN '火' WHEN 4 THEN '水' WHEN 5 THEN '木' WHEN 6 THEN '金' WHEN 7 THEN '土' ELSE CASE WHEN WK_店舗食材.配送部門CD=0 THEN '' ELSE ' ' END END"
				xSQL = xSQL & ",CASE CASE WHEN WK_店舗食材.配送部門CD=0 THEN VM_配送店舗.納品日2 ELSE WK_配送部門配送.納品日2 END WHEN 1 THEN '日' WHEN 2 THEN '月'  WHEN 3 THEN '火' WHEN 4 THEN '水' WHEN 5 THEN '木' WHEN 6 THEN '金' WHEN 7 THEN '土' ELSE '' END"
				xSQL = xSQL & ",CASE CASE WHEN WK_店舗食材.配送部門CD=0 THEN VM_配送店舗.納品日3 ELSE WK_配送部門配送.納品日3 END WHEN 1 THEN '日' WHEN 2 THEN '月'  WHEN 3 THEN '火' WHEN 4 THEN '水' WHEN 5 THEN '木' WHEN 6 THEN '金' WHEN 7 THEN '土' ELSE '' END"
				xSQL = xSQL & ",CASE CASE WHEN WK_店舗食材.配送部門CD=0 THEN VM_配送店舗.納品日4 ELSE WK_配送部門配送.納品日4 END WHEN 1 THEN '日' WHEN 2 THEN '月'  WHEN 3 THEN '火' WHEN 4 THEN '水' WHEN 5 THEN '木' WHEN 6 THEN '金' WHEN 7 THEN '土' ELSE '' END"
				xSQL = xSQL & ",CASE CASE WHEN WK_店舗食材.配送部門CD=0 THEN VM_配送店舗.納品日5 ELSE WK_配送部門配送.納品日5 END WHEN 1 THEN '日' WHEN 2 THEN '月'  WHEN 3 THEN '火' WHEN 4 THEN '水' WHEN 5 THEN '木' WHEN 6 THEN '金' WHEN 7 THEN '土' ELSE '' END"
				xSQL = xSQL & ",CASE CASE WHEN WK_店舗食材.配送部門CD=0 THEN VM_配送店舗.納品日6 ELSE WK_配送部門配送.納品日6 END WHEN 1 THEN '日' WHEN 2 THEN '月'  WHEN 3 THEN '火' WHEN 4 THEN '水' WHEN 5 THEN '木' WHEN 6 THEN '金' WHEN 7 THEN '土' ELSE '' END"
				xSQL = xSQL & ",CASE CASE WHEN WK_店舗食材.配送部門CD=0 THEN VM_配送店舗.納品日7 ELSE WK_配送部門配送.納品日7 END WHEN 1 THEN '日' WHEN 2 THEN '月'  WHEN 3 THEN '火' WHEN 4 THEN '水' WHEN 5 THEN '木' WHEN 6 THEN '金' WHEN 7 THEN '土' ELSE '' END"
			else
				xSQL = xSQL & ",0,0,0,0,0,0,0"
			end if
			xSQL = xSQL & ",WK_OB.食材CD"
			xSQL = xSQL & ",WK_店舗食材.企業食材名称"
			xSQL = xSQL & ",CASE WHEN WK_店舗食材.新仕入先開始日 > '" & left(apstrSysDate,10) & "'"
			xSQL = xSQL & "      THEN WK_店舗食材.規格"
			xSQL = xSQL & "      ELSE WK_店舗食材.新規格 END"
			xSQL = xSQL & ",M_単位.単位名称"
			xSQL = xSQL & ",WK_店舗食材.大分類CD"
			xSQL = xSQL & ",M_大分類.大分類名称"
			xSQL = xSQL & ",WK_店舗食材.中分類CD"
			xSQL = xSQL & ",WK_OB.優先順位"
			xSQL = xSQL & ",CASE WHEN WK_店舗食材.新仕入先開始日 > '" & left(apstrSysDate,10) & "' THEN WK_店舗食材.取扱開始日 ELSE WK_店舗食材.新取扱開始日 END"
			xSQL = xSQL & ",CASE WHEN WK_店舗食材.新仕入先開始日 > '" & left(apstrSysDate,10) & "' THEN WK_店舗食材.取扱終了日 ELSE WK_店舗食材.新取扱終了日 END"
			'FROM
			xSQL = xSQL & " FROM"
			xSQL = xSQL & " (SELECT * FROM VM_企業店舗食材 WHERE 企業CD=" & apintKigyoCd
			if clng(apintTenpoCd)<>0 then
				xSQL = xSQL & " AND 店舗CD=" & apintTenpoCd
			end if
			xSQL = xSQL & " ) WK_店舗食材"
			xSQL = xSQL & " LEFT JOIN (SELECT * FROM M_ｵｰﾀﾞﾌﾞｯｸ WHERE 企業CD=" & apintKigyoCd
			if clng(apintTenpoCd)<>0 then
				xSQL = xSQL & " AND 店舗CD=" & apintTenpoCd
			end if
			xSQL = xSQL & "  ) WK_OB"
			xSQL = xSQL & "   ON WK_OB.企業CD=WK_店舗食材.企業CD"
			xSQL = xSQL & "  AND WK_OB.店舗CD=WK_店舗食材.店舗CD"
			xSQL = xSQL & "  AND WK_OB.食材CD=WK_店舗食材.企業食材CD"
			xSQL = xSQL & " LEFT JOIN (SELECT 企業CD,店舗CD,仕入先CD,OB表改ﾍﾟｰｼﾞ有無,優先順位 FROM M_店舗仕入先選択 WHERE 企業CD=" & apintKigyoCd & " AND 店舗CD=" & apintTenpoCd & " AND OB表出力有無=1) VM_店舗仕入先選択"
			xSQL = xSQL & "    ON VM_店舗仕入先選択.仕入先CD=(CASE WHEN WK_店舗食材.新仕入先開始日>'" & left(apstrSysDate,10) & "'"
			xSQL = xSQL & "                                 THEN WK_店舗食材.仕入先CD ELSE WK_店舗食材.新仕入先CD END)"
			xSQL = xSQL & " LEFT JOIN (SELECT 企業CD,店舗CD,配送部門CD,OB表改ﾍﾟｰｼﾞ有無 FROM M_配送店舗設定 WHERE 企業CD=" & apintKigyoCd & " AND 店舗CD=" & apintTenpoCd & " AND OB表出力有無=1) WK_配送店舗設定"
			xSQL = xSQL & "   ON WK_店舗食材.企業CD=WK_配送店舗設定.企業CD"
			xSQL = xSQL & "  AND WK_店舗食材.店舗CD=WK_配送店舗設定.店舗CD"
			xSQL = xSQL & "  AND WK_店舗食材.配送部門CD=WK_配送店舗設定.配送部門CD"
			xSQL = xSQL & " LEFT JOIN M_大分類"
			xSQL = xSQL & "   ON WK_店舗食材.大分類CD=M_大分類.大分類CD"
			xSQL = xSQL & "  AND WK_店舗食材.企業CD=M_大分類.企業CD"
			xSQL = xSQL & " LEFT JOIN M_単位"
			xSQL = xSQL & "   ON CASE WHEN WK_店舗食材.新仕入先開始日>'" & left(apstrSysDate,10) & "'"
			xSQL = xSQL & "           THEN WK_店舗食材.発注単位 ELSE WK_店舗食材.新発注単位 END=M_単位.単位CD"
			if cint(apintHakkoKbn)=0 then
				xSQL = xSQL & " LEFT JOIN VM_配送店舗"
				xSQL = xSQL & "   ON VM_店舗仕入先選択.仕入先CD=VM_配送店舗.仕入先CD"
				xSQL = xSQL & "  AND WK_OB.企業CD=VM_配送店舗.企業CD"
				xSQL = xSQL & "  AND WK_OB.店舗CD=VM_配送店舗.店舗CD"
				xSQL = xSQL & " LEFT JOIN (SELECT * FROM M_店舗 WHERE 企業CD=" & apintKigyoCd & " AND 店舗区分=2) WK_配送部門"
				xSQL = xSQL & "   ON WK_店舗食材.企業CD=WK_配送部門.企業CD"
				xSQL = xSQL & "  AND WK_店舗食材.配送部門CD=WK_配送部門.店舗CD"
				xSQL = xSQL & " LEFT JOIN VM_企業仕入先"
				xSQL = xSQL & "   ON VM_配送店舗.仕入先CD=VM_企業仕入先.仕入先CD"
				xSQL = xSQL & "  AND VM_配送店舗.企業CD=VM_企業仕入先.企業CD"
				xSQL = xSQL & " LEFT JOIN (SELECT M_店舗.企業CD,M_店舗.店舗CD"
				xSQL = xSQL & "                  ,IsNull(WK_店舗配送.配送部門CD,IsNull(WK_地区配送.配送部門CD,WK_企業配送.配送部門CD)) 配送部門CD"
				xSQL = xSQL & "                  ,IsNull(WK_店舗配送.納品日1,IsNull(WK_地区配送.納品日1,IsNull(WK_企業配送.納品日1,9))) 納品日1"
				xSQL = xSQL & "                  ,IsNull(WK_店舗配送.納品日2,IsNull(WK_地区配送.納品日2,IsNull(WK_企業配送.納品日2,0))) 納品日2"
				xSQL = xSQL & "                  ,IsNull(WK_店舗配送.納品日3,IsNull(WK_地区配送.納品日3,IsNull(WK_企業配送.納品日3,0))) 納品日3"
				xSQL = xSQL & "                  ,IsNull(WK_店舗配送.納品日4,IsNull(WK_地区配送.納品日4,IsNull(WK_企業配送.納品日4,0))) 納品日4"
				xSQL = xSQL & "                  ,IsNull(WK_店舗配送.納品日5,IsNull(WK_地区配送.納品日5,IsNull(WK_企業配送.納品日5,0))) 納品日5"
				xSQL = xSQL & "                  ,IsNull(WK_店舗配送.納品日6,IsNull(WK_地区配送.納品日6,IsNull(WK_企業配送.納品日6,0))) 納品日6"
				xSQL = xSQL & "                  ,IsNull(WK_店舗配送.納品日7,IsNull(WK_地区配送.納品日7,IsNull(WK_企業配送.納品日7,0))) 納品日7"			
				xSQL = xSQL & "            FROM (SELECT * FROM ("
				xSQL = xSQL & "                           SELECT M_店舗.企業CD,M_店舗.店舗CD,M_店舗.地区CD,配送部門CD,配送ﾊﾟﾀｰﾝCD FROM M_店舗 "
				xSQL = xSQL & "                           INNER JOIN M_配送ﾊﾟﾀｰﾝ設定 on M_店舗.企業CD=M_配送ﾊﾟﾀｰﾝ設定.企業CD and M_店舗.店舗CD=M_配送ﾊﾟﾀｰﾝ設定.店舗CD"
				xSQL = xSQL & "                           UNION"
				xSQL = xSQL & "                           SELECT M_店舗.企業CD,M_店舗.店舗CD,M_店舗.地区CD,配送部門CD,配送ﾊﾟﾀｰﾝCD FROM M_店舗 "
				xSQL = xSQL & "                           INNER JOIN M_配送ﾊﾟﾀｰﾝ設定 on M_店舗.企業CD=M_配送ﾊﾟﾀｰﾝ設定.企業CD and M_店舗.地区CD=M_配送ﾊﾟﾀｰﾝ設定.地区CD"
				xSQL = xSQL & "                           UNION"
				xSQL = xSQL & "                           SELECT M_店舗.企業CD,M_店舗.店舗CD,M_店舗.地区CD,配送部門CD,配送ﾊﾟﾀｰﾝCD FROM M_店舗 "
				xSQL = xSQL & "                           INNER JOIN M_配送ﾊﾟﾀｰﾝ設定 on M_店舗.企業CD=M_配送ﾊﾟﾀｰﾝ設定.企業CD" 
				xSQL = xSQL & "                           WHERE M_配送ﾊﾟﾀｰﾝ設定.店舗CD=0 AND M_配送ﾊﾟﾀｰﾝ設定.地区CD=0) WK) M_店舗" 
				xSQL = xSQL & "            LEFT JOIN (SELECT 納品日1,納品日2,納品日3,納品日4,納品日5,納品日6,納品日7,企業CD,店舗CD,配送部門CD,配送ﾊﾟﾀｰﾝCD FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & apintKigyoCd & " AND 当日納品区分=0 AND 店舗CD<>0) WK_店舗配送"
				xSQL = xSQL & "              ON M_店舗.企業CD=WK_店舗配送.企業CD"
				xSQL = xSQL & "             AND M_店舗.店舗CD=WK_店舗配送.店舗CD"
				xSQL = xSQL & "             AND M_店舗.配送部門CD=WK_店舗配送.配送部門CD"
				xSQL = xSQL & "             AND M_店舗.配送ﾊﾟﾀｰﾝCD=WK_店舗配送.配送ﾊﾟﾀｰﾝCD"
				xSQL = xSQL & "            LEFT JOIN (SELECT 納品日1,納品日2,納品日3,納品日4,納品日5,納品日6,納品日7,企業CD,地区CD,配送部門CD,配送ﾊﾟﾀｰﾝCD FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & apintKigyoCd & " AND 当日納品区分=0 AND 地区CD<>0) WK_地区配送"
				xSQL = xSQL & "              ON M_店舗.企業CD=WK_地区配送.企業CD"
				xSQL = xSQL & "             AND M_店舗.地区CD=WK_地区配送.地区CD"
				xSQL = xSQL & "             AND M_店舗.配送部門CD=WK_地区配送.配送部門CD"
				xSQL = xSQL & "             AND M_店舗.配送ﾊﾟﾀｰﾝCD=WK_地区配送.配送ﾊﾟﾀｰﾝCD"
				xSQL = xSQL & "            LEFT JOIN (SELECT 納品日1,納品日2,納品日3,納品日4,納品日5,納品日6,納品日7,企業CD,配送部門CD,配送ﾊﾟﾀｰﾝCD FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & apintKigyoCd & " AND 当日納品区分=0 AND 地区CD=0 AND 店舗CD=0) WK_企業配送"
				xSQL = xSQL & "              ON M_店舗.企業CD=WK_企業配送.企業CD"
				xSQL = xSQL & "             AND M_店舗.配送部門CD=WK_企業配送.配送部門CD"
				xSQL = xSQL & "             AND M_店舗.配送ﾊﾟﾀｰﾝCD=WK_企業配送.配送ﾊﾟﾀｰﾝCD"
				xSQL = xSQL & "            WHERE IsNull(WK_店舗配送.配送部門CD,IsNull(WK_地区配送.配送部門CD,IsNull(WK_企業配送.配送部門CD,0)))<>0) WK_配送部門配送"
				xSQL = xSQL & "   ON WK_店舗食材.企業CD=WK_配送部門配送.企業CD"
				xSQL = xSQL & "  AND WK_店舗食材.店舗CD=WK_配送部門配送.店舗CD"
				xSQL = xSQL & "  AND WK_店舗食材.配送部門CD=WK_配送部門配送.配送部門CD"
			end if
			xSQL = xSQL & " LEFT JOIN M_発注分類"
			xSQL = xSQL & "   ON WK_OB.発注分類CD=M_発注分類.発注分類CD"
			xSQL = xSQL & "  AND WK_OB.店舗CD=M_発注分類.店舗CD"
			xSQL = xSQL & "  AND WK_OB.企業CD=M_発注分類.企業CD"
			xSQL = xSQL & " LEFT JOIN M_店舗"
			xSQL = xSQL & "   ON WK_OB.店舗CD=M_店舗.店舗CD"
			xSQL = xSQL & "  AND WK_OB.企業CD=M_店舗.企業CD"  
			'WHERE
			xSQL = xSQL & " WHERE WK_OB.企業CD=" & apintKigyoCd
			if clng(agstrSelHacchu)<>0 then
				xSQL = xSQL & "  AND  WK_OB.発注分類CD=" & agstrSelHacchu
			end if
			xSQL = xSQL & " AND CASE WHEN WK_店舗食材.新仕入先開始日>'" & left(apstrSysDate,10) & "'"
			xSQL = xSQL & "          THEN WK_店舗食材.取扱終了日"
			xSQL = xSQL & "          ELSE WK_店舗食材.新取扱終了日 END >='" & left(apstrSysDate,10) & "'"		 
			xSQL = xSQL & " AND (IsNull(WK_配送店舗設定.企業CD,0)<>0 OR IsNull(VM_店舗仕入先選択.企業CD,0)<>0)"
		end if
		xKigyo=apintKigyoCd
	end if
	'*** 2001/11/21 add end takamatsu ***

	objConn.CommandTimeout = 500
	
'Response.Write xSQL
'	Response.End
	objRS.Open xSQL,objConn


	if err.number <> 0 then
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
		'データベース接続解除
		call cfCloseDatabase
		exit function
			
	end if
	
	if agintComType = CON_SIIRE then '【仕入先】	2002/04/01	miyagi
		xSQL = "SELECT 備考 FROM M_企業修正 where 企業CD = " & aghidKigyoCd 
	else
		xSQL = "SELECT 備考 FROM M_企業修正 where 企業CD = " & apintKigyoCd 
	end if
	Select Case cfGetSearchData(xSQL,xBiko,false)
	case SQL_NG
	'エラー
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
		exit function
	case SQL_DATA_NONE
	'検索データ無しエラー
		xBiko = ""
	case else
		if isNull(xBiko) then
			xBiko=""
		end if
	end select

	'ワークテーブルのデータ存在チェック 
	xSQL="select * from WM_ｵｰﾀﾞﾌﾞｯｸ作成 Where SESSIONID='" & apstrSessionID & "' and 作成日時='" & apstrSysDate & "'"

	
	'☆ 仕入伝票該当データ存在チェック
	objRS.Open xSQL,objConn

	if objRS.EOF then
		objRS.close
	
		'データベース接続解除
		call cfCloseDatabase
	
		call asMsgHTML("検索データがありませんでした")
			
		exit function

	end if		
		
	
	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★

		Set rptServer = CreateObject(AR_GMR270 & ".ReportServer")
			
		iWhichRpt = CInt(Request.QueryString("cboReport"))

		if Request("hidFormat") = "1" then
			rptServer.Report = cint(RPT_GMR270)
		else
			rptServer.Report = cint(RPT_GMR273)
		end if
		rptServer.rptConnectString = DB_CONNECTSTRING_ARPT

		rptServer.EnhancedLogging=False
		rptServer.RptPath = RPT_OUTPUT_PATH

'		rptServer.SQL = " SELECT * FROM WM_ｵｰﾀﾞﾌﾞｯｸ作成" & _      
'						" WHERE SESSIONID = '" & apstrSessionID & "' AND 作成日時='" & apstrSysDate & "'" & _
'						" order by 改ページCD,優先順位,仕入先CD,食材優先順位,大分類CD,中分類CD,食材CD"
'		rptServer.SQL = " SELECT * FROM WM_ｵｰﾀﾞﾌﾞｯｸ作成" & _      
'						" WHERE SESSIONID = '" & apstrSessionID & "' AND 作成日時='" & apstrSysDate & "'" & _
'						" order by 改ページCD,優先順位,仕入先CD,食材優先順位,大分類CD,食材CD"
		xSQL = " SELECT WM_ｵｰﾀﾞﾌﾞｯｸ作成.* FROM WM_ｵｰﾀﾞﾌﾞｯｸ作成" & _      
			   " LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 企業CD=" & xKigyo & " AND 区分=0) WK_業態使用食材" & _   
			   " ON WM_ｵｰﾀﾞﾌﾞｯｸ作成.店舗CD=WK_業態使用食材.KeyCD" & _   
			   " AND WM_ｵｰﾀﾞﾌﾞｯｸ作成.食材CD=WK_業態使用食材.企業食材CD" 
		if agintTenpoKbn <> "1" then
			xSQL = xSQL & _ 
				   " LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 企業CD=" & xKigyo & " AND 区分=1 AND KeyCd=" & Session("WK_BrcCd") & ") WK_店舗使用食材" & _   
				   " ON WM_ｵｰﾀﾞﾌﾞｯｸ作成.食材CD=WK_店舗使用食材.企業食材CD" 
		end if 
		xSQL = xSQL & _ 
			   " WHERE SESSIONID = '" & apstrSessionID & "' AND 作成日時='" & apstrSysDate & "'" & _
			   " AND WK_業態使用食材.企業食材CD IS NULL" 
		if agintTenpoKbn <> "1" then
			xSQL = xSQL & _ 
				   " AND WK_店舗使用食材.企業食材CD IS NULL" 
		end if 
		xSQL = xSQL & _ 
			   " order by 改ページCD,優先順位,仕入先CD,食材優先順位,大分類CD,食材CD"

		rptServer.SQL = xSQL
		'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・企業名・店舗名)
		rptServer.PagePtn = Request("hidPage")
		rptServer.DatePtn = Request("hidDate")
		rptServer.timePtn = Request("hidTime")
		
		'*** 20012/01/21 update start takamatsu ***	
		if agintComType = CON_SIIRE then '【仕入先】
			rptServer.gmr270_KigyoNm = aghidKigyoNm
		else
			rptServer.gmr270_KigyoNm = aghidKigyoNm	'Session("Wk_ComName")
		end if
		'*** 20012/01/21 update end takamatsu ***	
		rptServer.gmr270_TenpoNm = Request("hidTenpoNm")
		rptServer.gmr270_JyokenKbn = Request("hidJyoken")
		rptServer.gmr270_Biko = cstr(xBiko)

		rptServer.gmr270_CodePrn = "1"		'検索時コード出力区分 → 追加
			
		'レポートを作成します。
		bRunSuccess = rptServer.RunReport()

		fName = rptServer.FileName
				
		If  bRunSuccess  Then ' 成功
			
			'ActiveX Controlのコードを作成します。
			Call SendActiveXHTML(true,"opener.parent.fraCommand.afFrmInfo(" & Request.QueryString("xFlg") & ");")
			
		Else '<!-- rptServer.RunReport() 失敗 -->
			
			Call SendRunReportError()
		End If
			
		Set rptServer = Nothing

		Call CloseAndCleanup()

	'★★★★ここまで★★★★★

    'データベース接続解除
	call cfCloseDatabase
	
	
end function

%>

<%
Sub asMsgHTML(xMsg)
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 大谷
'************************************************************************

	'HTML作成
	%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	<body>
	<table width="100%" height="100%">
	<TR align="center" ><TD align=center>
	<strong><font color="red"><%=xMsg%></font></strong>
	<p>
	<form target="RptFrame">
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

