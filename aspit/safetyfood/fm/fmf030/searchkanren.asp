<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : searchkanren.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面呼出
'*  備考　　　　　:
'*  更新履歴　	  : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'*  　　　　　　　: 2009/04/21 Rev 9.4.21  ﾒｰｶｰ機能追加 by tamura
'*  　　　　　	  : 2009/11/11 Rev 9.11.11 項目【企業登録フラグ】追加対応 by Seike
'*　　　　　　　　: 2010/10/14 Rev 10.10.14 引継項目(企業食材CD,企業食材名称)の追加　by 神田
'*			    　: 2012/02/10 Rev 12.2.10  検索条件にASPIT使用期間を追加 by 酒匂
'*                : 2014/06/24 Rev 14.6.24 検索ボタンdisabled by 樋野
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../fmf050/vbscript.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>
    
<%
Dim agstrSessionID          'SESSIONID
Dim agstrDateTime           '現在日時
Dim aplngGyosyaCd           '引継業者CD
Dim apstrGyosyaNm           '引継業者名称
Dim aplngShokuzaiCd         '引継業者食材ｺｰﾄﾞ
Dim apstrShokuzaiNm         '引継業者食材名称
Dim aplngKigyoCd            '引継企業ｺｰﾄﾞ
Dim aplngKigyoShokuCd		'引継企業食材ｺｰﾄﾞ
Dim aplngKigyoShokuNm		'引継企業食材名称
Dim apintSelect             '引継選択ﾁｪｯｸ
Dim apintTransFlg           '遷移ﾌﾗｸﾞ(食材関連付ﾏｽﾀから遷移時:0 業者企業食材ﾏｽﾀより遷移時:1)
Dim apstrMakerCd            'ﾒｰｶｰｺｰﾄﾞ
Dim apstrMakerPriCd         'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
Dim apstrComItemCd          '共通商品ｺｰﾄﾞ
Dim apstrItemNm             '商品名称
Dim apstrMakerNm            'ﾒｰｶｰ名
Dim apstrLastUpdDate		'最終変更日付

	'ﾒｲﾝ
	call Main
	
Sub Main()

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub

	'DB接続
	if Not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(searchkanren.asp)" & err.Description, "Error","fmf030")
		exit sub
	end if

	'ｾｯｼｮﾝID/現在日時
	agstrSessionID = session.SessionID 		
	agstrDateTime = cfSetDatetime	
		
	'引継業者CD
	aplngGyosyaCd = Request("hidGyosyaCd")
	'引継業者名称
	apstrGyosyaNm=Request("hidGyosyaNm")
	'引継業者食材ｺｰド
	aplngShokuzaiCd = Request("hidShokuzaiCd")
	'引継業者食材名称
	apstrShokuzaiNm = Request("hidShokuzaiNm")
	'引継企業ｺｰﾄﾞ
	aplngKigyoCd = Request("hidKigyoCd")
	'引継企業食材ｺｰﾄﾞ
	aplngKigyoShokuCd = Request("hidKigyoShokuCd")
	'引継企業食材名称
	aplngKigyoShokuNm = Request("hidKigyoShokuNm")
	'引継選択ﾁｪｯｸ
    apintSelect=Request("hidSelect")
	'引継遷移ﾌﾗｸﾞ
    apintTransFlg=Request("hidTransFlg")
    
    '▼Rev 9.12.10	upd▼
    '■検索の共通化に対する修正■
	'ﾒｰｶｰｺｰﾄﾞ
	'apstrMakerCd=Request("txtMakerCd")
	'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
	'apstrMakerPriCd=Request("txtMakerPriCd")
	'共通商品ｺｰﾄﾞ
	'apstrComItemCd=Request("txtComItemCd")
	'商品名称
	'apstrItemNm=Request("txtItemNm")
	'ﾒｰｶｰ名
	'apstrMakerNm=Request("txtMakerNm")
	'最終変更日付
	'if (Request("selDateH") <> "") then
	'	apstrLastUpdDate=Request("selDateH") & "/" & right("00" & Request("selDateM"),2) & "/" & right("00" & Request("selDateD"),2)
	'end if
	'■共通化に対応■
	'ﾒｰｶｰｺｰﾄﾞ
	apstrMakerCd=Request("txtMakerCDFr")
	'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
	apstrMakerPriCd=Request("txtMakerPrivateCDFr")
	'共通商品ｺｰﾄﾞ
	apstrComItemCd=Request("txtCommonGoodsCDFr")
	'商品名称
	apstrItemNm=Request("txtShohinName")
	'ﾒｰｶｰ名
	apstrMakerNm=Request("hidMakerName")
	'最終変更日付
	if (Request("txtLastUpdateYear") <> "") then
		apstrLastUpdDate=Request("txtLastUpdateYear") & "/" & right("00" & Request("selLastUpdateMonth"),2) & "/" & right("00" & Request("selLastUpdateDay"),2)
	end if
	
	'▲by Seike		end▲
	'ﾜｰｸﾃｰﾌﾞﾙ作成
	
	
    if afInsdate =true then
		'明細画面呼出
		call asEditHTML
		'javascript書出
		call asJavascript()	
	end if
	
	'DB接続解除
	call cfCloseDatabase

end sub
%>

<%
function afInsdate()
'************************************************************************
'*  関数名　　: Sub afInsdate() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブル(WM_FDB商品情報)の作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'*  　　　　　: 2009/04/21 Rev 9.4.21  ﾒｰｶｰ機能追加 by tamura
'*  　　　　　: 2009/11/11 Rev 9.11.11 項目【企業登録フラグ】追加対応 by Seike
'*			　: 2012/02/10 Rev 12.2.10  検索条件にASPIT使用期間を追加 by 酒匂
'************************************************************************
Dim xCnt

	on error resume next
	
	afInsdate =false
	
'▽▼ Rev9.11.11 ▼▽
    '☆★☆★☆fmf050のvbscriptよりWM_FDB商品情報作成☆★☆★☆
    
    if afFDBdataSearch2(Session("wk_ComCD"), Session("BrcCD"), agstrDateTime, apintTransFlg) = false then
		call csOutputLogTxt(err.number, "afInsdate(searchkanren.asp):WM_FDB商品情報作成に失敗しました。", "Error","fmf030")
		call asErrorHTML(SQL_NG)
		exit function
    end if
    
    '☆★☆★☆fmf050のvbscriptよりWM_FDB商品情報作成☆★☆★☆
'▲△by Seike end△▲
			
	afInsdate = true
		
end function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細画面呼出HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'************************************************************************
'HTML作成
%>

<body onload="parent.fraCommand_k.afDisable();fraSearch_k.submit();" onunload="">
    <center>
	<form action="meisaikanren.asp" method="post" name="fraSearch_k" target="fraMeisai_k" onsubmit="return false">    
		
		<input type="hidden" name="hidSessionID_K" value="<%=agstrSessionID%>">
		<input type="hidden" name="hidDateTime_K" value="<%=agstrDateTime%>">
	    <input type="hidden" name="hidGyosyaCd" value="<%=aplngGyosyaCd%>">
        <input type="hidden" name="hidGyosyaNm" value="<%=apstrGyosyaNm%>">
		<input type="hidden" name="hidShokuzaiCd" value="<%=aplngShokuzaiCd%>">
		<input type="hidden" name="hidShokuzaiNm" value="<%=apstrShokuzaiNm%>">
		<input type="hidden" name="hidKigyoCd" value="<%=aplngKigyoCd%>">
		<input type="hidden" name="hidSelect" value="<%=apintSelect%>">
        <input type="hidden" name="hidTransFlg" value="<%=apintTransFlg%>">
        <input type="hidden" name="hidKanrenFlg" value="1">
        <%'■Rev9.11.11		add-sta■%>
        <input type="hidden" name="selDateH" value="<%=Request("txtLastUpdateYear")%>">
        <input type="hidden" name="selDateM" value="<%=Request("selLastUpdateMonth")%>">
        <input type="hidden" name="selDateD" value="<%=Request("selLastUpdateDay")%>">
        <%'■by Seike		add-end■%>
        <input type="hidden" name="hidKigyoShokuCd" value="<%=aplngKigyoShokuCd%>">	<%'引継企業食材ｺｰﾄﾞ%>
        <input type="hidden" name="hidKigyoShokuNm" value="<%=aplngKigyoShokuNm%>">	<%'引継企業食材名称%>
	</form>
	</center>
	</body>
	</html>

<%
end sub
%>

<%
Sub asErrorHTML(pNum)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: pNum エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'************************************************************************
Dim xMsg		'エラーメッセージ

	'HTML作成
	select case pNum
	case 1
		xMsg = "正常に更新しました"
	case SQL_DATA_NONE 
		xMsg = "検索データはありませんでした"
	case else
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
%>
<body> 
	<table class="tblCommand" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center"><font color="red"><strong><%=xMsg%></strong></font></td></tr>
	</table>

</body>
<script language="JavaScript">
<!--
        parent.window.opener.parent.fraCommand.afDisOffKensaku();
        parent.fraCommand_k.afDisOffKensaku();
//-->

</script>
</html>
<%
end sub
%>

<%
Sub asJavascript()
'************************************************************************
'*  関数名　　: Sub asJavascript() 
'*  版数　　　: 001
'*  機能概要　: JavaScript関数呼び出し
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'************************************************************************
%>

<script language="JavaScript">
<!--

    history.forward();

//-->
</script>

<%
end sub
%>

<