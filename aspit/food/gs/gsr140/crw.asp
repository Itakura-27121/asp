<%@ Language=VBScript %>
<% option explicit%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="meisaicommon.asp" -->
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt

'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 仕入明細書のプレビュー画面を表示
'*  備考　　　　　:
'*  更新履歴	  : 2002/08/28 Ver 001 版数を001とする  by 山村
'*  　　　　　　　: 2010/03/21 Ver 10.3.21 SVF化 by M.Iiduka
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<title>納品/返品明細書プレビュー</title>

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();


function asCloseWin()
{
    top.window.close();
}

function ajPrevOn(){
<%	if Request("hidOpenFlg")<>"1" then %>
	parent.opener.parent.fraCommand.imgHakko.disabled=false;
	parent.opener.parent.fraCommand.imgHakko.src="images/Hakko.gif";
	parent.opener.parent.fraCommand.imgSaihakko.disabled=false;
	parent.opener.parent.fraCommand.imgSaihakko.src="images/saihakko.gif";
<%	end if	%>
}

//-->
</script>
<%
Dim agResWKTime
Dim apstrSessionID
Dim apstrSysDate
Dim apintHakkoKbn
Dim aplngShiiresakiCd	'業者CD
Dim aplngKigyoCd		'企業CD
Dim aplngTenpoCd		'店舗CD
Dim aplngDenpyoNo       '伝票番号
Dim apstrSearchDayFrom	'精算仕入日FROM
Dim apstrSearchDayTo	'精算仕入日TO

Const CON_DEBUG=""

	call main
'☆☆☆　Satus表示　☆☆☆☆
	call csClsPGSTATUS()	'異常終了時対応
'☆☆☆　Satus表示　☆☆☆☆

	'データベース接続解除
	call cfCloseDatabase

Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*  　　　　　: 2010/03/21 Ver 10.3.21 SVF化 by M.Iiduka
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
	'call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
	'call csSetRPTSTATUS()
		'データベース接続
	if Not(cfConnectDatabase) then 
		agintError=99
		call asDisplayMsg
		exit sub
	end if

'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆

	call afCreateWk
	
end sub


function afCreateWk()
'************************************************************************
'*  関数名　　: function afCreateWk() 
'*  版数　　　: 001
'*  機能概要　: WK作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/09 Ver 001 版数を001とする  by 大谷
'*  更新履歴　: 2006/12/08 Ver 002 条件変更に伴い大幅見直し  by 山村
'************************************************************************
Dim xCol
Dim xRow
Dim xDenpKbn
Dim xSql
Dim lngKensuu			'INSERT件数

	On Error Resume Next

	aplngShiiresakiCd = Request("selShiiresaki")	'業者コード
	xDenpKbn = Request("radDenpKbn")			    '伝票区分
	apintHakkoKbn = Request("hidHakkoKbn")			'発行区分
	aplngKigyoCd = Session("Wk_ComCd")				'企業CD
	aplngTenpoCd = Request("selTenpo")			    '店舗CD
			

	'操作監視履歴作成処理－検索実行時にログ作成
	agResWKTime = cfSetDatetime()
	call cfSrchWriteLog(false,agResWKTime)

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'明細セット
	if cstr(apintHakkoKbn)="0" or cstr(apintHakkoKbn)="3" then
	'【発行】
		apstrSearchDayFrom = cfFormatDate(Request("TaishoFrom_Year"),Request("TaishoFrom_Month"),Request("TaishoFrom_Day"))	'精算仕入日FROM
		apstrSearchDayTo= cfFormatDate(Request("TaishoTo_Year"),Request("TaishoTo_Month"),Request("TaishoTo_Day"))		'精算仕入日TO
		apstrSysDate = cfSetDatetime()      '作成日時
		apstrSessionID= Session.SessionID	'ｾｯｼｮﾝID
		if cstr(apintHakkoKbn)="0" then
			aplngDenpyoNo = Request("txtDenpNo")   '伝票番号
		else
			aplngDenpyoNo = Request("chkSentaku")  '伝票番号
		end if
		
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		if Not(afWorkInsertSql(Request("radDenpKbn"),1,xSql)) then 
			Call csOutputLogTxt(Err.Number, "afInsertData(meisai.asp)内afWorkInsertSql:SQL分作成失敗 " & Err.Description, "Error", "gsr140")
			call asDisplayMsg(99)
			exit function
		end if
		
		objConn.execute xSql,lngKensuu
		if err<>0 then
			call csOutputLogTxt(err.number, "afCreateWk:" & err.Description & " 【SQL】" & xSql, "Error","gsr140")
			call asDisplayMsg(99)
			exit function
		end if

		if clng(lngKensuu)=0 then
			call cfSrchWriteEndLog(false,agResWKTime)
			call asDisplayMsg(1)
			exit function
		end if	
		
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		'仕入伝票（伝票発行区分）更新
		xSQL = " UPDATE S_仕入伝票HF"
		xSQL = xSQL & " SET 伝票発行区分=1"
		xSQL = xSQL & " WHERE 企業CD=" & aplngKigyoCd 
		xSQL = xSQL &   " AND 企業伝票番号 IN (" 
		xSQL = xSQL &                         " SELECT 伝票番号 FROM SVJ_売上伝票"
		xSQL = xSQL &						  " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSQL = xSQL &						    " AND 作成日時 = '" & apstrSysDate & "'"
		xSQL = xSQL &							" AND 企業CD=" & aplngKigyoCd & ")"
                        
		objConn.execute xSQL
		if err<>0 then
			call csOutputLogTxt(err.number, "afCreateWk:" & err.Description & " 【SQL】" & xSql, "Error","gsr140")
			call asDisplayMsg(99)
			exit function
		end if

	else
	'【再発行】
		apstrSearchDayFrom = Request("hidShukkabiF")	'出荷日FROM
		apstrSearchDayTo = Request("hidShukkabiT")		'出荷日TO
		apstrSessionID= Request("hidSessionId")		    'ｾｯｼｮﾝID
		apstrSysDate= Request("hidSysTime")	
		aplngDenpyoNo = Request("txtDenpNo")            '伝票番号
	end if

	call afOpenRpt
	
end function

function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/11/18 Ver 001 版数を001とする  by 山村
'*  　　　　　: 2010/03/20 Ver 10.3.20 SVF化 by M.Iiduka
'************************************************************************
Dim xSql
Dim xobjSvf		'帳票エンジン

On error Resume next
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	xSql = "SELECT "
	xSql = xSql & " RIGHT('00000000' + CONVERT(VARCHAR,企業CD),8) + RIGHT('00000000' + CONVERT(VARCHAR,伝票番号),8) AS 改ページキー  "
	xSql = xSql & ",CASE WHEN FCｵｰﾅｰ企業優先ﾌﾗｸﾞ = '1' THEN (CASE WHEN FCｵｰﾅｰ企業CD = '0' THEN 企業CD ELSE ISNULL(FCｵｰﾅｰ企業CD,企業CD) END) ELSE 企業CD END AS 企業CD"
	xSql = xSql & ",CASE WHEN FCｵｰﾅｰ企業優先ﾌﾗｸﾞ = '1' THEN (CASE WHEN FCｵｰﾅｰ企業CD = '0' THEN 企業名 ELSE ISNULL(FCｵｰﾅｰ企業名,企業名) END) ELSE 企業名 END AS 企業名"
	xSql = xSql & ",店舗CD,店舗名"
	xSql = xSql & ",部門CD,部門名称"
	xSql = xSql & ",仕入先CD,仕入先名"
	xSql = xSql & ",営業所CD,営業所名"
	xSql = xSql & ",伝票番号,伝票区分,税出力区分"
	xSql = xSql & ",売上日,発注日,納品日"
	xSql = xSql & ",企業食材CD,企業食材名,業者食材CD,業者食材名,規格"
	xSql = xSql & ",入数,発注数量,発注単位,単位,出荷数,店舗単価,店舗金額,伝票判定区分"
	xSql = xSql & ",外税対象金額,伝票消費税,伝票合計金額,伝票金額"
	xSql = xSql & " FROM SVJ_売上伝票" 
	xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時='" & apstrSysDate & "'"
	xSql = xSql & "   AND 選択ﾌﾗｸﾞ=1"
	xSql = xSql & " ORDER BY 企業CD,伝票番号,納品日,行番号"

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gsr140.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

if cstr(apintHakkoKbn)="3" then '新規伝票作成からの遷移時
%>
<script language="javascript">
<!--
	opener.parent.frmReport.action = "../gsr140/crw.asp?hidPageSetFlg=1"
//-->
</script>
<%
else
%>
<script language="javascript">
<!--
	ajPrevOn();
	opener.parent.fraKensaku.frmKensaku.hidSysTime.value="<%=apstrSysDate%>";
	opener.parent.fraKensaku.frmKensaku.hidSessionId.value="<%=apstrSessionID%>";
//-->
</script>
<%
end if
	'帳票表示HTMLの生成
	If bRunSuccess Then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(False, agResWKTime)
		end if
		
		select case cint(apintHakkoKbn)
		case 0,2
			Call SendActiveXHTML_PDF(true,"opener.parent.fraCommand.afFrmInfo(2);")
		case 1
			Call SendActiveXHTML_PDF(true,"opener.parent.fraMeisai.afPreview();")
		case else
			Call SendActiveXHTML_PDF_gsr140(true,"opener.frmReport.submit();")
		end select
	Else
		Call SendRunReportError()
	End If
	
	Call CloseAndCleanup()
%>
<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

-->
</script>
</body> 
<%
end function

'***********************************************
' ActiveX Viewer コントロール用のコードをHTMLに送ります。(共通ASP使用版)SVF対応
'***********************************************
Sub SendActiveXHTML_PDF_gsr140(apSubwin,apProc)
	Dim s

	call csSetCookie	'クッキー作成関数の呼び出し
	call csGetCookie	'クッキー取得関数の呼び出し
	call csMakeConfigActiveX(apProc)	'帳票設定画面の作成
	
	s = s + "<body>"

	if apSubwin then
		s = s + "<input type=button value='閉じる' style='WIDTH: 90px' onclick='parent.close()' id=button1 name=button1>"
	end if
	if apProc <> "" then
		s = s + "<div id=ss align=right>"
		s = s + "<span id=divconf align=right>"
		s = s + "<a href='javascript:makeConfig();initSyori();'>設　定</a></span></div>"
	end if
	s = s + "<OBJECT ID='arv' WIDTH=100% HEIGHT=95%"
	s = s + " CLASSID='CLSID:CA8A9780-280D-11CF-A24D-444553540000'"
	s = s + "data=""" + "/temprdf/" + fname + Chr(34) + Chr(13) & Chr(10)
	s = s + "</OBJECT>"
	s = s + "</DIV>"
	s = s + "<P>" + Chr(13) & Chr(10)

	s = s + "<SCRIPT LANGUAGE='VBScript'>" + Chr(13) & Chr(10)
	s = s + "<!--" + Chr(13) & Chr(10)
	s = s + "Sub window_onLoad()" + Chr(13) & Chr(10)
	s = s + "arv.Printer.RenderMode = 1" + Chr(13) & Chr(10)
	s = s + "End Sub" + Chr(13) & Chr(10)
	s = s + "-->" + Chr(13) & Chr(10)
	s = s + "</SCRIPT>" + Chr(13) & Chr(10) + Chr(13) & Chr(10)

	Call Response.Write(s)

End Sub
%>

<%
Sub asDisplayMsg(pErr)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg

	select case pErr
	case 1
		xMsg = "該当データはありませんでした"
	case 99
		xMsg = "処理がタイムアウトになりました</br>時間をおいて再度実行してください"
	end select	
		
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
	
<body onload="ajPrevOn()">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=xMsg%></strong></font><p>
			<form target="RptFrame" id=form1 name=form1>
			<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 80px" id="button1" name="button1" onclick="asCloseWin();">
			</form>
			</center></td></tr>
	</table>
</body>
	
</html>
<% 

End sub
%>
