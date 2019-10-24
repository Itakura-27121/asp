<%@ Language=VBScript %>
<% option explicit%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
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
'*  更新履歴　　　: 2007/01/18 Rev6.12.27 新規作成 by 安倍
'*                : 2007/06/18 Rev7.6.18 オーダーブックA4版レイアウト変更 by 安倍
'*          　　　: 2010/05/10 Rev10.5.10 SVF化対応 by 宮本
'************************************************************************
%>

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

function ajButtonOn(apMode){
	//検索時のコード出力区分が2(業者食材コード)の場合は仕入先プレビューのみ使用可
	if (<%=Request("hidCodePrn2")%>==2){
		parent.opener.document.frmPopPrint.btnPreview.disabled = true;
	}else{
		parent.opener.document.frmPopPrint.btnPreview.disabled = apMode;
	}
	parent.opener.document.frmPopPrint.btnSPreview.disabled = apMode;
}
function asCloseWin() {
	top.window.close();
}
//-->
</script>
<%

Dim apstrSysDate		'ｼｽﾃﾑ日付
Dim apstrSessionID		'ｾｯｼｮﾝID

Dim apstrUserID			'ﾕｰｻﾞｰID
Dim apintKigyoCd		'企業CD
Dim apintTenpoCd		'店舗CD
Dim apintHakkoKbn		'発行区分
Dim agstrSelHacchu		'選択店舗CD

Dim agintComType		'利用者区分
Dim agintJyokenKbn		'検索条件
Dim aghidKigyoCd 		'企業コード
Dim agintCodePrn		'コード出力区分
Dim apAllCnt

call main

Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/01/18 Rev6.12.27 新規作成 by 安倍
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub
	
	call csSetPGSTATUS_H()
	apcntStatus = 20

	call afOpenRpt
	
end sub


function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/01/18 Rev6.12.27 新規作成 by 安倍
'*      　　　: 2010/05/10 Rev10.5.10 SVF化対応 by 宮本
'************************************************************************
Dim xSql
Dim xKigyo
Dim xOrderBy

	Dim xobjSvf		'帳票エンジン

	on error resume next
	
	apstrSysDate	= cfSetDatetime()			'ｼｽﾃﾑ日付
	
	'データベース接続
	call cfConnectDatabase

	'操作監視履歴作成処理－検索実行時にログ作成
	call cfSrchWriteLog(false,apstrSysDate)

	apstrSessionID	= Request("hidSessionId")	'ｾｯｼｮﾝID
	apintKigyoCd	= Request("hidKigyoCd")		'企業CD
	apintTenpoCd	= Request("hidTenpoList")	'店舗CD
	apintHakkoKbn	= Request("hidHakkoKbn")	'発行区分
	agstrSelHacchu	= Request("hidMeisai")		'発注分類CD
	agintJyokenKbn = Request("hidJyoken")		'検索条件
	agintComType = cstr(Session("wk_ComType"))	'利用者区分
	agintCodePrn = Request("hidCodePrn2")		'検索時コード出力区分

''Response.Write "SESSIONID     [" & apstrSessionID & "]<br>"
''Response.Write "企業CD        [" & apintKigyoCd & "]<br>"
''Response.Write "業態/店舗CD   [" & apintTenpoCd & "]<br>"
''Response.Write "発行区分      [" & apintHakkoKbn & "]<br>"
''Response.Write "店舗区分      [" & agintTenpoKbn & "]<br>"
''Response.Write "発注分類CD    [" & agstrSelHacchu & "]<br>"
''Response.Write "              [" & agintSelHacchuCnt & "]<br>"
''Response.Write "企業名称      [" & aghidKigyoNm & "]<br>"
''Response.Write "検索条件      [" & agintJyokenKbn & "]<br>"
''Response.Write "利用者区分    [" & agintComType & "]<br>"
''Response.Write "コード出力区分[" & agintCodePrn & "]<br>"
''Response.End

%>
<script language="javascript">
<!--//
	ajButtonOn(true);
//-->
</script>
<%
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)

	xKigyo=apintKigyoCd

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
	apAllCnt=0
	'仕入先分WK出力
	if Not(afCreateWk(0,xKigyo)) then exit function

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
	
	if cint(agintJyokenKbn)=2 then
		'配送部門分WK出力
		if Not(afCreateWk(1,xKigyo)) then exit function
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(5)

'	Set rptServer = server.CreateObject(AR2_COMMON & ".RptServer")

'	iWhichRpt = CInt(Request.QueryString("cboReport"))

'	xSql = " SELECT WM_ｵｰﾀﾞﾌﾞｯｸ作成.* FROM WM_ｵｰﾀﾞﾌﾞｯｸ作成" 
'	if cint(agintJyokenKbn)=1 then
		'業態
'		xSql = xSql & " LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 企業CD=" & xKigyo & " AND 区分=0) WK_業態使用食材"
'		xSql = xSql & " ON WM_ｵｰﾀﾞﾌﾞｯｸ作成.店舗CD=WK_業態使用食材.KeyCD"
'		xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ作成.食材CD=WK_業態使用食材.企業食材CD" 
'	end if
'	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "' AND 作成日時='" & apstrSysDate & "'"

'	if cint(agintJyokenKbn)=1 then
		'業態
'		xSql = xSql & " AND WK_業態使用食材.企業食材CD IS NULL"
'	end if 

	' 発注入力画面との並び順をあわせるため、B4版(サザビー対応)のみを並べ替え順を考慮
'	if Request("hidPhase")="0" And Request("rdoSize") = "B4" then
'		xSql = xSql & " order by 改ページCD,優先順位,食材優先順位,大分類CD,中分類CD,食材CD"
'	else
'		xSql = xSql & " order by 改ページCD,優先順位,食材優先順位,大分類CD,食材CD"
'	end if

	xSql = " SELECT SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成.*,SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成.商品名称 AS 商品名称2"
	xSql = xSql & "     , RIGHT('00000000' + CONVERT(Varchar,改ページCD), 8) AS 改ページキー0"
	If Request.QueryString("xFlg") = 1 AND Request("rdoSize")="A4" Then
		xSql = xSql & "     , RIGHT('00000000' + CONVERT(Varchar,仕入先CD), 8) AS 改ページキー1"
		xSql = xSql & "     , RIGHT('00000000' + CONVERT(Varchar,仕入先CD), 8) AS 改ページキー2"
	End If
	xSql = xSql & "     ," & Request("selTitleList") & " AS タイトル区分"
	xSql = xSql & " FROM SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成" 
	if cint(agintJyokenKbn)=1 then
		'業態
		xSql = xSql & " LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 企業CD=" & xKigyo & " AND 区分=0) WK_業態使用食材"
		xSql = xSql & " ON SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成.店舗CD=WK_業態使用食材.KeyCD"
		xSql = xSql & " AND SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成.食材CD=WK_業態使用食材.企業食材CD" 
	end if
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "' AND 作成日時='" & apstrSysDate & "'"

	if cint(agintJyokenKbn)=1 then
		'業態
		xSql = xSql & " AND WK_業態使用食材.企業食材CD IS NULL"
	end if 

	if cint(apintHakkoKbn)=1 then
		xOrderBy=""		
	else
		xOrderBy=",仕入先CD"	
	end if

	xSql = xSql & " order by 改ページCD,優先順位" & xOrderBy &",食材優先順位,大分類CD,中分類CD,食材CD"

'	rptServer.SQL = xSql

	'デバッグ用のログを出力します。
'	rptServer.Debugging = false

'	if Request("rdoSize")="A4" then
'' chg-sta 2007/06/18 
'		If Request("hidPhase") = "0" Then
'			rptServer.RPXName = ("gmr270_A4.rpx")
'		Else
'			rptServer.RPXName = ("gmr270_A4_2.rpx")
'		End If
''		rptServer.RPXName = ("gmr270_A4.rpx")
'' chg-end 2007/06/18 
'	else
'		if Request("hidPhase")="0" then
'			rptServer.RPXName = ("gmr270_B4.rpx")
'		else
'			rptServer.RPXName = ("gmr270_B4_2.rpx")
'		end if
'	end if

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor

	'レイアウトファイル名
	if Request("rdoSize")="A4" then
		if Request("hidPhase")="0" then
			xobjSvf.pLayoutFileName = "gmr270_A4_1.xml"
		else
			if cstr(agintCodePrn) = 1 then
				'ｺｰﾄﾞ出力なし
				xobjSvf.pLayoutFileName = "gmr270_A4_2.xml"
			else
				'業者食材、企業食材
				xobjSvf.pLayoutFileName = "gmr270_A4_3.xml"
			end if
		end if
	else
'		if Request("hidPhase")="0" then
			xobjSvf.pLayoutFileName = "gmr270_B4_1.xml"
'		else
'			xobjSvf.pLayoutFileName = "gmr270_B4_2.xml"
'		end if
	end if
	
	'データ抽出SQL
'	rptServer.SQL=xSql
'	rptServer.CommandTime = RPT_TIMEOUT
'	rptServer.ConnectString = DB_CONNECTSTRING_ARPT
'	rptServer.RptPath = RPT_OUTPUT_PATH
'	rptServer.RpxPath = RPX_PATH
	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・指定日・日付指定・出力区分)
'	rptServer.PagePtn = Request("hidPage")
'	rptServer.DatePtn = Request("hidDate")
'	rptServer.TimePtn = Request("hidTime")
	'WebサーバーにRDFファイルを保存し、ファイル名を取得します。
'	fname = rptServer.SaveToRDFFile()

	'データ抽出SQL
	xobjSvf.pSql = xSql

	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	xobjSvf.AddItemAssign "ｺｰﾄﾞ出力", cstr(agintCodePrn)				'検索時コード出力区分 → 追加
	xobjSvf.AddItemAssign "処理区分", (cint(apintHakkoKbn) + 1) mod 2	'仕入先プレビュー → 1、プレビュー → 0
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_F()
		call csClsPGSTATUS()

%>
<script language="javascript">
<!--
ajButtonOn(false);
//-->
</script>
<%
'		if fname<>"" then
			'ActiveX Controlのコードを作成します。
'			call cfSrchWriteEndLog(false,apstrSysDate)	
'			Call SendActiveXHTML(true,"top.window.opener.afPreview(" & Request.QueryString("xFlg") & ");")
''			Call SendActiveXHTML(true,"opener.parent.fraCommand.afFrmInfo(" & Request.QueryString("xFlg") & ");")
'		Else '<!-- rptServer.RunReport() 失敗 -->
'			Call csOutputLogTxt(Err.Number, Err.Description, "Error", "gmfe00")
'			Call SendRunReportError()
'		End If

'		Set rptServer = Nothing

	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF_Local("top.window.opener.afPreview(" & cint(apintHakkoKbn) & ");")
	Else
		Call SendRunReportError()
	End If

	Call CloseAndCleanup()

    'データベース接続解除
	call cfCloseDatabase

end function
%>

<%
'***********************************************
' ActiveX Viewer コントロール用のコードをHTMLに送ります。(ｵｰﾀﾞｰﾌﾞｯｸ作成支援専用版)SVF対応
'***********************************************
Sub SendActiveXHTML_PDF_Local(apProc)
	Dim s

	call csMakeConfigActiveXNew_Local(apProc)	'帳票設定画面の作成
	
	s = s + "<body>"
	s = s + "<input type=button value='閉じる' style='WIDTH: 90px' onclick='parent.close()' id=button1 name=button1>"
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

<% sub csMakeConfigActiveXNew_Local(apProc)
'************************************************************************
'*  関数名　　: sub csMakeConfigActiveXNew_Local()
'*  版数　　　: 001
'*  機能概要　: 帳票設定画面を表示するスクリプトを作成する(ActiveX用)
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　: csMakeConfigActiveXの共通crw.asp用を基にｵｰﾀﾞｰﾌﾞｯｸ作成支援専用を作成
'*  更新履歴　: 2010/05/10 Rev10.5.10 新規作成by 宮本
'************************************************************************
Dim xstrFraCommand
	xstrFraCommand = "top.window.opener."
%>
<script language="JavaScript">
<!--
function makeConfig(){
	var makeHtml

	makeHtml = "<form name=frmRpt>"
	makeHtml = makeHtml +"<table width=70% border=0 >"
	makeHtml = makeHtml +" <tr>"
	makeHtml = makeHtml +"  <td width=100%  rowspan=3>" 
	makeHtml = makeHtml +"	 <table width=100% border=1 bgcolor='#000000' bordercolor='#3333FF'>"
	makeHtml = makeHtml +"    <tr>" 
	makeHtml = makeHtml +"     <td nowrap bgcolor='#999999' bordercolor='#9999FF'><font color='#FFFFFF'>ページ番号</font></td>"
	makeHtml = makeHtml +"     <td bgcolor='#CCCCCC' bordercolor='#9999FF'>" 
	makeHtml = makeHtml +"      <table width=100% border=0 bgcolor='#CCCCCC'>"
	makeHtml = makeHtml +"       <tr>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoPage onclick='frmRpt.hidPage.value=0'><font color='#330099'>無し</font></td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoPage onclick='frmRpt.hidPage.value=1'><font color='#330099'>n</font></td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoPage onclick='frmRpt.hidPage.value=2'><font color='#330099'>n/m</font></td>"
	makeHtml = makeHtml +"        <td width=20% nowrap>　</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap>　</td>"
	makeHtml = makeHtml +"       </tr>"
	makeHtml = makeHtml +"      </table>"
	makeHtml = makeHtml +"     </td>"
	makeHtml = makeHtml +"    </tr>"
	makeHtml = makeHtml +"    <tr>"
	makeHtml = makeHtml +"     <td nowrap bgcolor='#999999' bordercolor='#9999FF'><font color='#FFFFFF'>出力日付</font></td>"
	makeHtml = makeHtml +"     <td bgcolor='#CCCCCC' bordercolor='#9999FF'>"
	makeHtml = makeHtml +"      <table width=100% border=0 bgcolor='#CCCCCC'>"
	makeHtml = makeHtml +"       <tr>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoDate onclick='frmRpt.hidDate.value=0'><font color='#330099'>無し</font></td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoDate onclick='frmRpt.hidDate.value=1'><font color='#330099'>yyyy/mm/dd</font></td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoDate onclick='frmRpt.hidDate.value=2'><font color='#330099'>yy/mm/dd</font></td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoDate onclick='frmRpt.hidDate.value=3'><font color='#330099'>yyyy年mm月dd日</font></td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoDate onclick='frmRpt.hidDate.value=4'><font color='#330099'>yy年mm月dd日</font></td>"
	makeHtml = makeHtml +"       </tr>"
	makeHtml = makeHtml +"      </table>"
	makeHtml = makeHtml +"     </td>"
	makeHtml = makeHtml +"    </tr>"
	makeHtml = makeHtml +"    <tr>" 
	makeHtml = makeHtml +"     <td nowrap bgcolor='#999999' bordercolor='#9999FF'><font color='#FFFFFF'>出力時間</font></td>"
	makeHtml = makeHtml +"     <td nowrap bgcolor='#CCCCCC' bordercolor='#9999FF'>"
	makeHtml = makeHtml +"      <table width=100% border=0 bgcolor='#CCCCCC'>"
	makeHtml = makeHtml +"       <tr>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoTime onclick='frmRpt.hidTime.value=0'><font color='#330099'>無し</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoTime onclick='frmRpt.hidTime.value=1'><font color='#330099'>hh24:mm</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap><input type=radio name=rdoTime onclick='frmRpt.hidTime.value=2'><font color='#330099'>AM/PM hh:mm</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap>　</td>"
	makeHtml = makeHtml +"        <td width=20% nowrap>　</td>"
	makeHtml = makeHtml +"       </tr>"
	makeHtml = makeHtml +"      </table>"
	makeHtml = makeHtml +"     </td>"
	makeHtml = makeHtml +"    </tr>"
	makeHtml = makeHtml +"   </table>"
	makeHtml = makeHtml +"  </td>"
	makeHtml = makeHtml +"    <td width=1% nowrap><a href='javascript:setConfig();clrConfig();<%= apProc %>'>確　認</td>"
	makeHtml = makeHtml +" </tr>"
	makeHtml = makeHtml +"  <tr>" 
	makeHtml = makeHtml +"    <td width=1% nowrap><a href='javascript:initSyori()'>クリア</td>"
	makeHtml = makeHtml +"  </tr>"
	makeHtml = makeHtml +"  <tr> "
	makeHtml = makeHtml +"    <td width=1% nowrap><a href='javascript:clrConfig()'>閉じる</td>"
	makeHtml = makeHtml +"  </tr>"
	makeHtml = makeHtml +"</table>"
	makeHtml = makeHtml +"<INPUT type=hidden name=hidPage  value=''>"	
	makeHtml = makeHtml +"<INPUT type=hidden name=hidDate  value=''>"	
	makeHtml = makeHtml +"<INPUT type=hidden name=hidTime  value=''>"
	makeHtml = makeHtml +"<INPUT type=hidden name=hidRev   value=''>"
	makeHtml = makeHtml +"</FORM>"

	divconf.innerHTML = makeHtml

}

function clrConfig(){
	divconf.innerHTML = "<a href='javascript:makeConfig();initSyori();'>設　定</a>"
}

function initSyori()
{
	var hidPage = <% =xstrFraCommand %>csGetCookie("hidPage");
	var hidDate = <% =xstrFraCommand %>csGetCookie("hidDate");
	var hidTime = <% =xstrFraCommand %>csGetCookie("hidTime");
	frmRpt.hidPage.value = hidPage;
	frmRpt.hidDate.value = hidDate;
	frmRpt.hidTime.value = hidTime;

	/* ページ表示パターン */
	switch (hidPage){
	case '0':
		frmRpt.rdoPage[0].checked=true;
		break;	
	case '1':
		frmRpt.rdoPage[1].checked=true;
		break;	
	default :
		frmRpt.rdoPage[2].checked=true;		
	}
	
	/* 日付表示パターン */
	switch (hidDate){
	case '0':
		frmRpt.rdoDate[0].checked=true;
		break;	
	case '1':
		frmRpt.rdoDate[1].checked=true;
		break;	
	case '2':
		frmRpt.rdoDate[2].checked=true;		
		break;	
	case '4':
		frmRpt.rdoDate[4].checked=true;		
		break;	
	default :
		frmRpt.rdoDate[3].checked=true;		
	}

	/* 時間表示パターン */
	switch (hidTime){
	case '0':
		frmRpt.rdoTime[0].checked=true;
		break;	
	case '2':
		frmRpt.rdoTime[2].checked=true;		
		break;	
	default :
		frmRpt.rdoTime[1].checked=true;		
	}

}

function setConfig(){
	
	<% =xstrFraCommand %>csSetCookie('hidPage',frmRpt.hidPage.value);
	<% =xstrFraCommand %>csSetCookie('hidDate',frmRpt.hidDate.value);
	<% =xstrFraCommand %>csSetCookie('hidTime',frmRpt.hidTime.value);
}
//-->
</script>
<%
end sub 
%>

<% 
function afCreateWk(pKbn,xKigyo)
'************************************************************************
'*  関数名　　: afCreateWk() 
'*  版数　　　: 001
'*  機能概要　: WK作成部分をafOpenRptより分離
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/01/18 Rev6.12.27 新規作成 by 安倍
'*      　　　: 2010/05/10 Rev10.5.10 SVF化対応 by 宮本
'************************************************************************
Dim xSql			'SQL文
Dim xCnt
Dim xstrDateG_F     '決算月

on error resume next

	afCreateWk=false

	'決算月取得
	xstrDateG_F = afGetHiduke()

	'SQL作成
'	xSql = "INSERT INTO WM_ｵｰﾀﾞﾌﾞｯｸ作成 ( "
	xSql = "INSERT INTO SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成 ( "
	xSql = xSql & " SESSIONID"
	xSql = xSql & ",作成日時"
	xSql = xSql & ",業店区分"
	xSql = xSql & ",出力ﾊﾟﾀｰﾝ"
	xSql = xSql & ",ｺｰﾄﾞ出力ﾌﾗｸﾞ"
	xSql = xSql & ",備考"
	xSql = xSql & ",改ページCD"
'	xSql = xSql & ",企業名称"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",企業名称L"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",店舗名称"
	xSql = xSql & ",店舗TEL"
	xSql = xSql & ",店舗FAX"
	xSql = xSql & ",発注分類CD"
	xSql = xSql & ",発注分類名称"
	xSql = xSql & ",仕入先CD"
	xSql = xSql & ",仕入先名称"
	xSql = xSql & ",優先順位"

	xSql = xSql & ",食材CD"
	xSql = xSql & ",商品名称"
	xSql = xSql & ",規格"
	xSql = xSql & ",発注単位"
	xSql = xSql & ",大分類CD"
	xSql = xSql & ",大分類名称"
	xSql = xSql & ",中分類CD"
	xSql = xSql & ",ﾌｪｰｽﾞ"
	xSql = xSql & ",ﾀｲﾄﾙCD"
	xSql = xSql & ",ﾀｲﾄﾙ1"
	xSql = xSql & ",ﾀｲﾄﾙ2"
	xSql = xSql & ",食材優先順位"
	xSql = xSql & ",取扱開始日"
	xSql = xSql & ",取扱終了日)"
	
	'取得項目
	xSql = xSql & " SELECT"
	xSql = xSql & " '" & apstrSessionID & "'"
	xSql = xSql & ",'" & apstrSysDate & "'"
	xSql = xSql & "," & agintJyokenKbn 
	xSql = xSql & "," & apintHakkoKbn
	xSql = xSql & "," & agintCodePrn 
	xSql = xSql & ",M_企業修正.備考"
	xSql = xSql & ",CASE OB表改ﾍﾟｰｼﾞ有無"
	xSql = xSql & " WHEN 0 THEN RIGHT('0000'+CONVERT(VARCHAR,TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD),4)+RIGHT('0000'+CONVERT(VARCHAR,TBL_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD),4)+'000000000000'"
	xSql = xSql & " ELSE RIGHT('0000'+CONVERT(VARCHAR,TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD),4)+RIGHT('0000'+CONVERT(VARCHAR,TBL_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD),4)+RIGHT('0000'+CONVERT(VARCHAR,仕入先優先順位),4)"
	if cint(pKbn)=0 then
		xSql = xSql & "+RIGHT('00000000'+CONVERT(VARCHAR,TBL_食材.仕入先CD),8) END"
	else
		xSql = xSql & "+RIGHT('00000000'+CONVERT(VARCHAR,TBL_食材.配送部門CD),8) END"
	end if
	xSql = xSql & ",M_企業.企業CD"
	xSql = xSql & ",M_企業.企業略称"
	xSql = xSql & ",TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD"
	xSql = xSql & ",TBL_KEY.KEY名称"
	xSql = xSql & ",TBL_KEY.電話番号"
	xSql = xSql & ",TBL_KEY.FAX番号"
	xSql = xSql & ",TBL_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD"
	xSql = xSql & ",発注分類名称"
	if cint(pKbn)=0 then
		xSql = xSql & ",M_企業仕入先.仕入先CD"
		xSql = xSql & ",M_企業仕入先.仕入先略称"
	else
		xSql = xSql & ",TBL_食材.配送部門CD"
		xSql = xSql & ",WK_配送.配送部門名"
	end if
	if cint(apintHakkoKbn)=1 then
		xSql = xSql & ",TBL_ｵｰﾀﾞﾌﾞｯｸ.優先順位"
	else
		xSql = xSql & ",仕入先優先順位"
	end if	
	xSql = xSql & ",TBL_ｵｰﾀﾞﾌﾞｯｸ.食材CD"
	xSql = xSql & ",TBL_食材.企業食材名称"

	select case cint(agintCodePrn)
		case 1	'規格
			xSql = xSql & ",TBL_食材.規格"
		case 2	'業者食材ｺｰﾄﾞ
			if Request("hidPhase")="0" then
				xSql = xSql & "+CASE WHEN TBL_食材.規格 IS NULL OR TBL_食材.規格=''"
				xSql = xSql & " THEN '' ELSE ' 【' + TBL_食材.規格 + '】' END"
			end if
			xSql = xSql & ",TBL_食材.業者食材CD"
		case 3	'企業食材ｺｰﾄﾞ
			if Request("hidPhase")="0" then
				xSql = xSql & "+CASE WHEN TBL_食材.規格 IS NULL OR TBL_食材.規格=''"
				xSql = xSql & " THEN '' ELSE ' 【' + TBL_食材.規格 + '】' END"
			end if
			xSql = xSql & ",TBL_食材.企業食材CD"
	end select

	xSql = xSql & ",M_単位.単位名称"
	xSql = xSql & ",TBL_食材.大分類CD"
	xSql = xSql & ",M_大分類.大分類名称"
	xSql = xSql & ",TBL_食材.中分類CD"
	if Request("hidPhase")="0" then
		xSql = xSql & ",0" 
	else
		xSql = xSql & "," & Request("hidPhase")
	end if
	xSql = xSql & "," & Request("selTitleList")
	xSql = xSql & ",WK_ﾀｲﾄﾙ.ﾀｲﾄﾙ1"
	xSql = xSql & ",WK_ﾀｲﾄﾙ.ﾀｲﾄﾙ2"
	xSql = xSql & ",TBL_ｵｰﾀﾞﾌﾞｯｸ.優先順位"
	xSql = xSql & ",TBL_食材.取扱開始日"
	xSql = xSql & ",TBL_食材.取扱終了日"

	'FROM句
	if cint(agintJyokenKbn)=1 then
		'業態選択(発注分類)
		xSql = xSql & " FROM (SELECT 業態CD KEYCD,* FROM M_業態ｵｰﾀﾞﾌﾞｯｸ"
		xSql = xSql & "       WHERE 企業CD=" & xKigyo
		if cint(apintTenpoCd)<>0 then
			xSql = xSql & " AND 業態CD=" & apintTenpoCd
		end if
		if cint(agstrSelHacchu)<>0 then
		'発注分類絞込み
			xSql = xSql & " AND 発注分類CD=" & agstrSelHacchu
		end if
		xSql = xSql & ") TBL_ｵｰﾀﾞﾌﾞｯｸ"
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,業態CD KEYCD,企業食材CD,企業食材名称,大分類CD,中分類CD,配送部門CD"
		xSql = xSql & "           ,CASE WHEN 新仕入先開始日>'" & Left(apstrSysDate,10) & "' THEN 仕入先CD ELSE 新仕入先CD END 仕入先CD"
		xSql = xSql & "           ,CASE WHEN 新仕入先開始日>'" & Left(apstrSysDate,10) & "' THEN 業者食材CD ELSE 新業者食材CD END 業者食材CD"
		xSql = xSql & "           ,CASE WHEN 新仕入先開始日>'" & Left(apstrSysDate,10) & "' THEN 規格 ELSE 新規格 END 規格"
		xSql = xSql & "           ,CASE WHEN 新仕入先開始日>'" & Left(apstrSysDate,10) & "' THEN 発注単位 ELSE 新発注単位 END 発注単位"
		xSql = xSql & "           ,CASE WHEN 新仕入先開始日>'" & Left(apstrSysDate,10) & "' THEN 取扱開始日 ELSE 新取扱開始日 END 取扱開始日"
		xSql = xSql & "           ,CASE WHEN 新仕入先開始日>'" & Left(apstrSysDate,10) & "' THEN 取扱終了日 ELSE 新取扱終了日 END 取扱終了日"
		xSql = xSql & "           ,半製品区分"
		xSql = xSql & "            FROM VM_企業業態食材 WHERE 企業CD=" & xKigyo & ") TBL_食材"
		xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD=TBL_食材.企業CD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD=TBL_食材.KEYCD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.食材CD=TBL_食材.企業食材CD"
		xSql = xSql & " LEFT JOIN (SELECT *,0 仕入先優先順位 FROM M_業態ｵｰﾀﾞﾌﾞｯｸ出力 WHERE 企業CD=" & xKigyo & " AND 業態CD=" & apintTenpoCd & ") M_業態ｵｰﾀﾞﾌﾞｯｸ出力"
		xSql = xSql & "   ON TBL_食材.企業CD=M_業態ｵｰﾀﾞﾌﾞｯｸ出力.企業CD"
		xSql = xSql & "  AND TBL_食材.仕入先CD=M_業態ｵｰﾀﾞﾌﾞｯｸ出力.仕入先CD"
		xSql = xSql & " LEFT JOIN (SELECT *,'' 電話番号,'' FAX番号,業態名称 KEY名称 FROM M_業態) TBL_KEY"
		xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD=TBL_KEY.企業CD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD=TBL_KEY.業態CD"
		xSql = xSql & " LEFT JOIN M_業態発注分類"
		xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_業態発注分類.企業CD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.業態CD = M_業態発注分類.業態CD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_業態発注分類.発注分類CD"
	else
		'店舗選択(発注分類)
		'ﾒｲﾝﾃｰﾌﾞﾙ
		xSql = xSql & " FROM (SELECT 店舗CD KEYCD,* FROM M_ｵｰﾀﾞﾌﾞｯｸ"
		xSql = xSql & "       WHERE 企業CD=" & xKigyo
		if cint(apintTenpoCd)<>0 then
		xSql = xSql & " AND 店舗CD=" & apintTenpoCd
		end if
		if cint(agstrSelHacchu)<>0 then
		'発注分類絞込み
			xSql = xSql & " AND 発注分類CD=" & agstrSelHacchu
		end if
		xSql = xSql & ") TBL_ｵｰﾀﾞﾌﾞｯｸ"
		'食材情報
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD KEYCD,企業食材CD,企業食材名称,大分類CD,中分類CD,配送部門CD"
		xSql = xSql & "           ,CASE WHEN 新仕入先開始日>'" & Left(apstrSysDate,10) & "' THEN 仕入先CD ELSE 新仕入先CD END 仕入先CD"
		xSql = xSql & "           ,CASE WHEN 新仕入先開始日>'" & Left(apstrSysDate,10) & "' THEN 業者食材CD ELSE 新業者食材CD END 業者食材CD"
		xSql = xSql & "           ,CASE WHEN 新仕入先開始日>'" & Left(apstrSysDate,10) & "' THEN 規格 ELSE 新規格 END 規格"
		'xSql = xSql & "           ,CASE WHEN 新仕入先開始日>'" & Left(apstrSysDate,10) & "' THEN 発注単位 ELSE 新発注単位 END 発注単位"
		xSql = xSql & "           ,CASE WHEN 配送部門CD = 0 THEN "
		xSql = xSql & "              CASE WHEN 新仕入先開始日>'" & Left(apstrSysDate,10) & "' THEN 発注単位 ELSE 新発注単位 END"
		xSql = xSql & "            ELSE 本部発注単位 END 発注単位"
		xSql = xSql & "           ,CASE WHEN 新仕入先開始日>'" & Left(apstrSysDate,10) & "' THEN 取扱開始日 ELSE 新取扱開始日 END 取扱開始日"
		xSql = xSql & "           ,CASE WHEN 新仕入先開始日>'" & Left(apstrSysDate,10) & "' THEN 取扱終了日 ELSE 新取扱終了日 END 取扱終了日"
		xSql = xSql & "           ,半製品区分"
		xSql = xSql & "            FROM VM_企業店舗食材 WHERE 企業CD=" & xKigyo
		if cint(apintTenpoCd)<>0 then
		xSql = xSql & "            AND 店舗CD=" & apintTenpoCd
		end if
		xSql = xSql & ") TBL_食材"
		xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD=TBL_食材.企業CD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD=TBL_食材.KEYCD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.食材CD=TBL_食材.企業食材CD"
		if cint(pKbn)=0 then
			if cint(apintTenpoCd)=0 then
				xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,仕入先CD,優先順位 仕入先優先順位 FROM M_店舗仕入先選択"
				xSql = xSql & " WHERE 企業CD=" & xKigyo
				xSql = xSql & ") WK_仕入先順位"
				xSql = xSql & "   ON TBL_食材.企業CD=WK_仕入先順位.企業CD"
				xSql = xSql & "  AND TBL_食材.KEYCD=WK_仕入先順位.店舗CD"
				xSql = xSql & "  AND TBL_食材.仕入先CD=WK_仕入先順位.仕入先CD"
				xSql = xSql & " LEFT JOIN (SELECT * FROM M_店舗仕入先選択"
			else
				xSql = xSql & " LEFT JOIN (SELECT *,優先順位 仕入先優先順位 FROM M_店舗仕入先選択"
			end if
			xSql = xSql & " WHERE 企業CD=" & xKigyo
			xSql = xSql & " AND 店舗CD=" & apintTenpoCd
			xSql = xSql & ") M_店舗仕入先選択"
			xSql = xSql & "   ON TBL_食材.企業CD=M_店舗仕入先選択.企業CD"
			xSql = xSql & "  AND TBL_食材.仕入先CD=M_店舗仕入先選択.仕入先CD"
		else
			xSql = xSql & " LEFT JOIN (SELECT *,99999 仕入先優先順位 FROM M_配送ｵｰﾀﾞﾌﾞｯｸ指定 WHERE 企業CD=" & xKigyo
'			if cint(apintTenpoCd)<>0 then
			xSql = xSql & " AND 店舗CD=" & apintTenpoCd
'			end if
			xSql = xSql & ") M_店舗仕入先選択"
			xSql = xSql & "   ON TBL_食材.企業CD=M_店舗仕入先選択.企業CD"
'			xSql = xSql & "  AND TBL_食材.KEYCD=M_店舗仕入先選択.店舗CD"
			xSql = xSql & "  AND TBL_食材.配送部門CD=M_店舗仕入先選択.配送部門CD"
		end if
		xSql = xSql & " LEFT JOIN (SELECT *,店舗名称 KEY名称 FROM M_店舗) TBL_KEY"
		xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD=TBL_KEY.企業CD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD=TBL_KEY.店舗CD"
		xSql = xSql & " LEFT JOIN M_発注分類"
		xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_発注分類.企業CD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = M_発注分類.店舗CD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_発注分類.発注分類CD"
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD 配送部門CD,店舗名称 配送部門名 FROM M_店舗 WHERE 店舗区分=2 AND 企業CD=" & xKigyo & ") WK_配送"
		xSql = xSql & "   ON TBL_食材.企業CD=WK_配送.企業CD"
		xSql = xSql & "  AND TBL_食材.配送部門CD=WK_配送.配送部門CD"

	end if
	
	xSql = xSql & " LEFT JOIN M_企業仕入先"
	xSql = xSql & "   ON TBL_食材.企業CD=M_企業仕入先.企業CD"
	xSql = xSql & "  AND TBL_食材.仕入先CD=M_企業仕入先.仕入先CD"
	xSql = xSql & " LEFT JOIN M_大分類"
	xSql = xSql & "   ON TBL_食材.企業CD=M_大分類.企業CD"
	xSql = xSql & "  AND TBL_食材.大分類CD=M_大分類.大分類CD"
	xSql = xSql & " LEFT JOIN M_単位"
	xSql = xSql & "   ON TBL_食材.発注単位=M_単位.単位CD"
	xSql = xSql & " LEFT JOIN M_企業"
	xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_企業.企業CD"
	xSql = xSql & " LEFT JOIN M_企業修正"
	xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_企業修正.企業CD"
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ WHERE 企業CD=" & xKigyo & " AND ﾀｲﾄﾙCD=" & request("selTitleList") & ") WK_ﾀｲﾄﾙ"
	xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD=WK_ﾀｲﾄﾙ.企業CD"
	xSql = xSql & " LEFT JOIN M_店舗詳細 ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_店舗詳細.企業CD AND TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD = M_店舗詳細.店舗CD"	

	'WHERE句
	xSql = xSql & " WHERE"
	xSql = xSql & " TBL_食材.企業CD=" & xKigyo
	if cint(agintJyokenKbn)=2 then
		if cint(pKbn)=0 then
			xSql = xSql & " AND TBL_食材.配送部門CD=0"
		else
			xSql = xSql & " AND TBL_食材.配送部門CD<>0"
		end if
	end if

	xSql = xSql & " AND OB表出力有無=1"

	if cint(agstrSelHacchu)<>0 then
	'発注分類絞込み
		xSql = xSql & " AND TBL_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD=" & agstrSelHacchu
	end if
	xSql = xSql & " AND 取扱終了日>='" & Left(apstrSysDate,10) & "'"

	if cint(agintJyokenKbn)=1 then
	else
		xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & " ELSE '9999/99/99' END)>='" & xstrDateG_F & "' "
	end if
	
	'半製品を表示しない
	xSql = xSql & " AND TBL_食材.半製品区分 <> 1 "

	xCnt=0
	objConn.commandTimeOut=120
	objConn.execute xSql,xCnt

	if err.number<>0 then
		Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
		call asDispHTML(99)
		exit function
	end if	

	'ワークにデータがなかったら「該当データなし」のメッセージ
	if clng(xCnt)=0 then
		apAllCnt=apAllCnt+1
		if clng(apAllCnt)=2 or cint(agintJyokenKbn)=1 then
			call asDispHTML(1)
			exit function
		end if
	end if	
		
	afCreateWk=true

end function
%>

<%
Function cfGetRptDispConfKigyo(vKigyoCd, vTenpoCd, vUserKbn, vFlgConnectDB)
'*******************************************************************************************************************
'*  関数名　　: Sub cfGetRptDispConfKigyo()
'*  版数　　　: 001
'*  機能概要　: 帳票表示設定を取得し、企業Lを更新する
'*  引数　　　: vKigyoCd            : 企業CD
'*			  : vTenpoCd            : 店舗CD
'*			  : vUserKbn            : 利用者区分
'*			  : vFlgConnectDB       : DB接続ﾌﾗｸﾞ(True:接続する、接続しない)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2010/05/10 Rev10.5.10 新規作成 by 宮本
'*******************************************************************************************************************
	Dim xSql
	Dim xSql2
	Dim xCnt
	Dim xDataCnt
	Dim xDataTbl()
	Dim xblnZeeTenpo
	Dim xblnZarTenpo
	Dim xNull
	Dim xKigyoL_NM
	Dim xKigyoR_NM
	Dim xTableName1
	Dim xTableName2
	Dim xItemKigyoL_CD	
	Dim xItemKigyoL_NM	
	Dim xItemKigyoR_Disp	

	cfGetRptDispConfKigyo = False
	
On Error Resume Next
	xTableName1 = "WK_TBL"
	xTableName2 = "WK_TBL2"
	xNull = "NULL"
	'ﾃﾞﾌｫﾙﾄ値をｾｯﾄ
	xblnZeeTenpo = False
	xblnZarTenpo = False
	xItemKigyoL_CD  = "WK_企業_L.企業CD"
	xItemKigyoL_NM  = "WK_企業_L.企業略称"
	xKigyoL_NM = "WK_企業_L.企業略称"
	xItemKigyoR_Disp = xNull

	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT 表示ﾌﾗｸﾞL"
	xSql = xSql & "     , 表示名称区分L"
	xSql = xSql & "     , 表示ﾌﾗｸﾞR"
	xSql = xSql & "     , 表示名称区分R"
	xSql = xSql & "  FROM (SELECT M_帳票表示設定.*"
	xSql = xSql & "          FROM M_帳票表示設定 WITH(NOLOCK)"
	xSql = xSql & "         WHERE EXISTS"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM M_帳票表示設定 WK_TBL WITH(NOLOCK) "
	xSql = xSql & "                 WHERE M_帳票表示設定.企業CD     = WK_TBL.企業CD"
	xSql = xSql & "                   AND (   WK_TBL.店舗CD = " & vTenpoCd
	xSql = xSql & "                        OR WK_TBL.店舗CD = 0"
	xSql = xSql & "                       )"
	xSql = xSql & "                HAVING M_帳票表示設定.店舗CD = MAX(WK_TBL.店舗CD)"
	xSql = xSql & "               )"
	xSql = xSql & "       ) M_帳票表示設定"
	xSql = xSql & " WHERE 企業CD = " & vKigyoCd
	xSql = xSql & "   AND (   店舗CD = 0"
	xSql = xSql & "        OR 店舗CD = " & vTenpoCd
	xSql = xSql & "       )"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xDataCnt, xDataTbl, vFlgConnectDB)
		Case SQL_NG
			call csOutputLogTxt(err.number, "cfGetRptDispConfKigyo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfe00")
			call asDispHTML(2)
			Exit Function
		Case SQL_DATA_NONE
			If (xItemKigyoR_Disp <> xNull) Then
				xKigyoR_NM = "WK_企業_R.企業略称"
				xItemKigyoR_Disp = xItemKigyoR_Disp + " + WK_企業_R.企業略称"
			End If
		Case SQL_SUCCESS
			If (xItemKigyoL_CD <> xNull) Then
				If (CInt(Trim(xDataTbl(0, 0))) = 0) Then
					xItemKigyoL_CD = xNull
					xItemKigyoL_NM = xNull
				Else
					If Trim(xDataTbl(1, 0)) = "0" Then
						xItemKigyoL_NM = "WK_企業_L.企業名称"
						xKigyoL_NM = "WK_企業_L.企業名称"
					End If
				End If
			End If
			If (xItemKigyoR_Disp <> xNull) Then
				If (CInt(Trim(xDataTbl(2, 0))) = 0) Then
					xItemKigyoR_Disp = xNull
				Else
					If Trim(xDataTbl(3, 0)) = "0" Then
						xItemKigyoR_Disp = "WK_企業_R.企業名称"
					Else
						xItemKigyoR_Disp ="WK_企業_R.企業略称"
					End If
				End If
			End If
	End Select
		
	'結合SQLの作成
	xSql = ""
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗 WK_店舗"
	xSql = xSql & "    ON " & xTableName1 & ".企業CD = WK_店舗.企業CD"
	'              左側表示企業情報の取得JOIN
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業 WK_企業_L"
	If vUserKbn <> "4" Then
		xSql = xSql & "    ON " & xTableName1 & ".企業CD = WK_企業_L.企業CD"
	Else
		'店舗ﾕｰｻﾞの場合
		If xblnZeeTenpo Then
			xSql = xSql & "    ON CASE WHEN WK_店舗.真FC区分 = 0"
			xSql = xSql & "            THEN WK_店舗.企業CD"
			xSql = xSql & "            ELSE WK_店舗.FCｵｰﾅｰ企業CD"
			xSql = xSql & "        END = WK_企業_L.企業CD"
		Else
			xSql = xSql & "    ON WK_店舗.企業CD = WK_企業_L.企業CD"
		End If
	End If
			
	'              右側表示企業情報の取得JOIN
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業 WK_企業_R"
	If vUserKbn <> "4" Then
		'店舗ﾕｰｻﾞ以外の場合
		xSql = xSql & "    ON WK_店舗.企業CD = WK_企業_R.企業CD"
	Else
		'店舗ﾕｰｻﾞの場合
		If xblnZarTenpo Then
			'ｻﾞｰ店舗の場合
			xSql = xSql & "    ON CASE WHEN WK_店舗.真FC区分 = 0"
			xSql = xSql & "            THEN WK_店舗.企業CD"
			xSql = xSql & "            ELSE WK_店舗.FCｻﾞｰ企業CD"
			xSql = xSql & "        END = WK_企業_R.企業CD"
		Else
			xSql = xSql & "    ON WK_店舗.企業CD = WK_企業_R.企業CD"
		End If
	End If

	xSql2 = ""	
	xSql2 = xSql2 & "UPDATE SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成 set "
	xSql2 = xSql2 & " 企業CDL=" & xItemKigyoL_CD
	xSql2 = xSql2 & ",企業名称L=" & xItemKigyoL_NM
	xSql2 = xSql2 & " FROM SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成 WK_TBL"
	xSql2 = xSql2 & xSql		
	xSql2 = xSql2 & " WHERE WK_TBL.SESSIONID = '" & apstrSessionID & "'"
	xSql2 = xSql2 & "   and WK_TBL.作成日時  = '" & apstrSysDate & "'"
		
	objConn.execute xSql2,xCnt
					
	if err<>0 then
		call csOutputLogTxt(err.number, "cfGetRptDispConfKigyo(crw.asp):" & err.Description & "【SQL】" & xSql2, "Error","gmfe00")
		call asDispHTML(2)
		exit function
	end if
	
	'正常終了
	cfGetRptDispConfKigyo = True
End Function
%>

<%
Sub asDispHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asDispHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/01/18 Rev6.12.27 新規作成 by 安倍
'************************************************************************
'HTML作成
Dim xMsg

	select case cint(pErr)
	case 1
		xMsg="該当データがありませんでした"
	case else
		xMsg="オーダブックの作成に失敗しました"
	end select

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆


%>
<body onload="ajButtonOn(false);">
	
	<table width="100%" height="100%">
	<TR align="center" ><TD align=center>
		<strong><font color="red"><%=xMsg%></font></strong>
		<p>
	<form target="RptFrame">
		<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 80px" id="button1" name="button1" onclick="asCloseWin();">
	</form>
	</TD></TR>
	</TABLE>
</body>
</html>
<%
end sub
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 決算月度
'*  備考　　　:
'*  更新履歴　: 2010/05/10 Rev10.5.10 新規作成 by 宮本
'************************************************************************
	Dim xSql				    'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim xintGetudoFlg
	Dim xstrKessanM
	Dim xstrKessanD
	Dim xstrGetudo
	Dim xstrSysDate
	Dim xstrDateG_T
	Dim xstrDateG_F
	
	Dim xResult
	Dim xKigyoCd
	
	'起動状態により、企業CDを設定
	if agintComType = CON_SIIRE then 
		'仕入先起動
		xKigyoCd = Request("selKigyoList")
	else
		'企業起動
		xKigyoCd = apintKigyoCd
	end if
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	xstrSysDate=left(cfSetDatetime(),10)
	'決算月・決算日を抽出
	xSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
		   " WHERE 企業CD=" & xKigyoCd
	xResult = cfMkArraySearchData(xSql,apintKensu,apstrData,False)
	
	Select Case xResult
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetHiduke(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gmr270")
		call asDispHTML(2)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asDispHTML(1)
		exit function
	case SQL_SUCCESS
	end select

	'月度ﾌﾗｸﾞ
	xintGetudoFlg = apstrData(3,0)
	
	'月・日の累計期間を算出するときに比較する
	xstrKessanM = right("00" & clng(apstrData(0,0)),2)
	xstrKessanD = right("00" & clng(apstrData(1,0)),2)
	
	'月度を検索
	call csGetGetudo(format(xstrSysDate,"yyyy/mm/dd"),xstrKessanD,xintGetudoFlg,xstrGetudo)
	call csGetGetudoDate(xstrGetudo,xstrKessanD,xintGetudoFlg,xstrDateG_F,xstrDateG_T)

	afGetHiduke = xstrDateG_F

End function
%>


