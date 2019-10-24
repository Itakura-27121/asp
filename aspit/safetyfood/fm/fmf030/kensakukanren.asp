<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensakukanren.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/12/15 Rev 8.12.15 新規作成  by 北原
'*　　　　　　　　: 2010/10/14 Rev 10.10.14 引継項目(企業食材ｺｰﾄﾞ,企業食材名称)の追加　by 神田
'*                : 2014/06/24 Rev 14.6.24 IME入力制御 by 樋野
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>

<%	
Dim aplngGyosyaCd           '引継業者ｺｰド
Dim apstrGyosyaNm           '引継業者名称
Dim aglngShokuzaiCd         '引継業者食材ｺｰド
Dim agstrShokuzaiNm         '引継業者食材名称
Dim aplngKigyoCd            '引継企業ｺｰド
Dim aplngSelectKigyoCd      '引継企業ｺｰﾄﾞ(選択されたもののみ)
Dim aplngKigyoShokuCd		'引継企業食材ｺｰﾄﾞ
Dim aplngKigyoShokuNm		'引継企業食材名称
Dim apintTransFlg           '引継遷移ﾌﾗｸﾞ(食材関連付ﾏｽﾀから遷移時:0 
										 '業者企業食材ﾏｽﾀより遷移時:1
										 '企業ﾛｸﾞｲﾝ食材関連付ﾏｽﾀ遷移時:2)
        
    call Main
 
Sub Main()
				
	'引継業者CD
	aplngGyosyaCd=Request("hidGyosyaCd")
	'引継業者名称
	apstrGyosyaNm=Request("hidGyosyaNm")
	'引継業者食材CD
	aglngShokuzaiCd=Request("hidShokuzaiCd")
	'引継業者食材名称
	agstrShokuzaiNm=Request("hidShokuzaiNm")
	'引継企業CD
	aplngKigyoCd=Request("hidSelectKigyoCd")
	'引継企業食材ｺｰﾄﾞ
	aplngKigyoShokuCd = Request("hidKigyoShokuCd")
	'引継企業食材名称
	aplngKigyoShokuNm = Request("hidKigyoShokuNm")
    '引継遷移ﾌﾗｸﾞ
    apintTransFlg=Request("hidTransFlg")

	'選択結果表示
	call asEditHtml
	
	'javascript書出
	call asJavascript()
		
end sub

%>

<%
Sub asEditHtml()
'************************************************************************
'*  関数名　　: Sub asEditHtml() 
'*  版数　　　: 001
'*  機能概要　: HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/15 Ver 001 新規作成  by 北原
'*  　　　　　: 2009/04/21 Ver 002 ﾒｰｶｰ機能追加による引数の追加 by tamura
'*  　　　　　: 2009/07/17 Ver 003 最終更新日の初期表示を空欄にする by 鈴木
'*  　　　　　: 2009/11/11 Ver 004 共通化用に変数名を変更 by Seike
'************************************************************************
Dim xIdx			'ｲﾝﾃﾞｯｸｽ
Dim apStrLastUpdDate
Dim apIntLastUpdDateYear
Dim apIntLastUpdDateMonth
Dim apIntLastUpdDateDate

%>

<body onload="ajMakerSubWinChk()" onunload="ajMakerSubWinChk();">
<form action="searchkanren.asp" method="POST" name="frmKensaku" target="fraMeisai_k" onsubmit="return false">
	<table width="335px" class="tblTitle" align="center" valign="center">
<!--タイトル-->
		<tr height="25px">
			<td nowrap align="center" class="tdCategory" colspan="3">絞り込み条件</td>
		</tr>
<!--メーカーコード-->		
		<tr height="25px">
			<td nowrap width="100px" align="left" class="tdCategory">メーカーコード</td>
			<td nowrap class="tdData" colspan="2">
			<%'▼Rev 9.11.11	upd▼%>
			<%'<input type="text" name="txtMakerCd" style="width:120px; text-align:right" maxlength="9">%>
			<input type="text" name="txtMakerCDFr" style="width:120px; text-align:right; ime-mode:disabled;" maxlength="9">
			<input type="hidden" name="txtMakerCDTo">
			<%'▲by Seike		end▲%>
			<input type="button" value="入力リセット" style="width: 90px" id="reset" name="resClear" onclick="ajMakerSubWinChk();afRecet();">
			</td>
		</tr>
<!--メーカープライベートコード-->		
		<tr height="25px">
			<td nowrap width="100px" align="left" class="tdCategory" style="font-size: 6pt;">メーカープライベートコード</td>
			<td nowrap class="tdData" colspan="2">
			<%'▼Rev 9.11.11	upd▼%>
			<%'<input type="text" name="txtMakerPriCd" style="width:120px; text-align:right" maxlength="13">%>
			<input type="text" name="txtMakerPrivateCDFr" style="width:120px; text-align:right; ime-mode:disabled;" maxlength="13">
			<input type="hidden" name="txtMakerPrivateCDTo">
			<%'▲by Seike		end▲%>
			</td>
		</tr>	        
<!--共通商品コード-->
		<tr height="25px">
			<td nowrap width="100px" align="left" class="tdCategory">共通商品コード</td>
			<td nowrap class="tdData" colspan="2">
			<%'▼Rev 9.11.11	upd▼%>
			<%'<input type="text" name="txtComItemCd" style="width:120px; text-align:right" maxlength="13">%>
			<input type="text" name="txtCommonGoodsCDFr" style="width:120px; text-align:right; ime-mode:disabled;" maxlength="13">
			<input type="hidden" name="txtCommonGoodsCDTo">
			<%'▲by Seike		end▲%>
			</td>
		</tr>
<!--商品名称-->		
		<tr height="25px">
			<td nowrap width="100px" align="left" class="tdCategory">商品名称</td>
			<td nowrap class="tdData" colspan="2">
			<%'▼Rev 9.11.11	upd▼%>
			<%'＊<input type="text" name="txtItemNm" style="width:200px; text-align:left" maxlength="100">＊%>
			＊<input type="text" name="txtShohinName" style="width:200px; text-align:left" maxlength="100">＊
			<%'▲by Seike		end▲%>
			</td>
		</tr>
<!--メーカー名-->		
		<tr height="25px">
			<td nowrap width="100px" align="left" class="tdCategory" rowspan="2">メーカー名</td>
			<td nowrap class="tdData" colspan="2">
			<%'▼Rev 9.11.11	upd▼%>
			<%'＊<input type="text" name="txtMakerNm" style="width:200px; text-align:left" maxlength="100">＊%>
			＊<input type="text" name="hidMakerName" style="width:200px; text-align:left" maxlength="100">＊
			<%'▲by Seike		end▲%>
			</td>
		</tr>
		<tr height="25px">
			<td nowrap class="tdData" colspan="2">
			<input type="button" value="メーカー名検索" style="width: 90px" id="search" name="resSearch" onclick="ajMakerSubWinChk();asjMakerSubWinOpen();">
			<%'csOpenMakerSubWin(aplngGyosyaCd,'frmKensaku.txtMakerNm')%>
			</td>
		</tr>
		<tr height="25px">
			<td nowrap align="left" class="tdCategory" >最終更新日付
			</td>
			<td nowrap class="tdData" colspan="2">
			<%'▼Rev 9.11.11	upd▼%>
			<%'<input type="text" name="selDateH" style="width:40px;" maxlength = "4" value="<%='apIntLastUpdDateYear%><%'">年%>
			<input type="text" name="txtLastUpdateYear" style="width:40px; ime-mode:disabled;" maxlength = "4" value="<%=apIntLastUpdDateYear%>">年
			<%'<select size="1" name="selDateM" style="WIDTH:40px">%>
			<select size="1" name="selLastUpdateMonth" style="WIDTH:40px">
			<%'▲by Seike		end▲%>
			
				<option value="NOSELECT" selected>  </option>
		<% for xIdx = 1 to 12	%>
			<% if (xIdx = apIntLastUpdDateMonth ) then %>
				<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<%else%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
			<% end if %>		
		<% next %>
			</select>月
			<%'▼Rev 9.11.11	upd▼%>
			<%'<select size="1" name="selDateD" style="WIDTH:40px">%>
			<select size="1" name="selLastUpdateDay" style="WIDTH:40px">
			<%'▲by Seike		end▲%>
				<option value="NOSELECT" selected>  </option>
		<% for xIdx = 1 to 31 %>
			<% if (xIdx = apIntLastUpdDateDate ) then %>
				<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<%else%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
			<% end if %>		
		<% next %>
				<input type="button" value="指定なし" style="width: 70px" onclick="ajMakerSubWinChk();ajDateClear();">
			</td>
		</tr>
<!--引継項目-->	
        <input type="hidden" name="hidGyosyaCd"			value="<%=aplngGyosyaCd%>">
        <input type="hidden" name="hidGyosyaNm"			value="<%=apstrGyosyaNm%>">
		<input type="hidden" name="hidShokuzaiCd"		value="<%=aglngShokuzaiCd%>">
		<input type="hidden" name="hidShokuzaiNm"		value="<%=agstrShokuzaiNm%>">
        <input type="hidden" name="hidKigyoCd"			value="<%=aplngKigyoCd%>">
        <input type="hidden" name="hidKigyoShokuCd"		value="<%=aplngKigyoShokuCd%>">	<%'引継企業食材ｺｰﾄﾞ%>
        <input type="hidden" name="hidKigyoShokuNm"		value="<%=aplngKigyoShokuNm%>">	<%'引継企業食材名称%>
        <input type="hidden" name="hidTransFlg"			value="<%=apintTransFlg%>">
        <input type="hidden" name="hidLastYear"			value="<%=apIntLastUpdDateYear%>">
        <input type="hidden" name="hidLastMonth"		value="<%=apIntLastUpdDateMonth%>">
        <input type="hidden" name="hidLastDate"			value="<%=apIntLastUpdDateDate%>">
        <input type="hidden" name="rdoShohinName"		value="0">		<%'【共通関数】商品名検索のためのﾗｼﾞｵﾎﾞﾀﾝ%>
        <%'企業ﾛｸﾞｲﾝ関連付ﾏｽﾀ遷移時 and 該当業者CDが1つの場合%>
        <%If Ubound(Split(aplngGyosyaCd,",")) = 0 And apintTransFlg = "2" Then%>
			<input type="hidden" name="hidKanrenGyoshaCD"	value="<%=aplngGyosyaCd%>">	<%'【共通関数】検索用業者CD%>
        <%End If%>
		<input type="hidden" name="rdoMakerPrivateCD"    value="1">
		<input type="hidden" name="rdoCommonGoodsCD"     value="1">
</form>
</td></tr></table>
</body>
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

	'call csOpenMakerSubWin
	
%>

<script language="javascript">
<!--

	history.forward(); 

// 検索ポップアップ表示
function asjMakerSubWinOpen()
{	
	var url
	var option
	
	url = 'maker/popMaker.asp?hidKbn=0;'
	option = 'width=360,height=550,'

    
	var xLeft=window.screenLeft + 450
	var xTop=window.screenTop 
	option = option + 'toolbar=no,menubar=no,scrollbars=no,'
	option = option + 'status=no,location=no,resizable=yes,left='+ xLeft + ',top=' + xTop

    //if(window.subWin)subWin.close();
	subWin = window.open(url,'subWindow',option)
}

//検索実行前、入力チェック
function afjNyuryokuChk(){
	//▼Rev 9.11.11	upd▼
    //空欄ﾁｪｯｸ
    //if (frmKensaku.txtMakerCd.value==''&&frmKensaku.txtMakerPriCd.value==''&&frmKensaku.txtComItemCd.value==''&&frmKensaku.txtItemNm.value==''&&frmKensaku.txtMakerNm.value==''&&frmKensaku.selDateH.value==''&&frmKensaku.selDateM.value=='NOSELECT'&&frmKensaku.selDateD.value=='NOSELECT'){
　　//	alert("検索条件を入力してください");
　　//	frmKensaku.txtMakerCd.focus();
　　//	return false;
　　//}
　　if (frmKensaku.txtMakerCDFr.value==''&&frmKensaku.txtMakerPrivateCDFr.value==''&&frmKensaku.txtCommonGoodsCDFr.value==''&&frmKensaku.txtShohinName.value==''&&frmKensaku.hidMakerName.value==''&&frmKensaku.txtLastUpdateYear.value==''&&frmKensaku.selLastUpdateMonth.value=='NOSELECT'&&frmKensaku.selLastUpdateDay.value=='NOSELECT'){
　　	alert("検索条件を入力してください");
　　	frmKensaku.txtMakerCDFr.focus();
　　	return false;
　　}
　　
	//ﾒｰｶｰｺｰﾄﾞ
	//if (frmKensaku.txtMakerCd.value != ''){
	//    csFuncChkSQL(frmKensaku.txtMakerCd);
	//    if (csFuncChkSyokuzaiCd(frmKensaku.txtMakerCd,'メーカーコード',true)==false){return false;}
	//	if (csFuncChkLength(frmKensaku.txtMakerCd,9)==false){return false;}
    //}
	if (frmKensaku.txtMakerCDFr.value != ''){
	    csFuncChkSQL(frmKensaku.txtMakerCDFr);
	    if (csFuncChkSyokuzaiCd(frmKensaku.txtMakerCDFr,'メーカーコード',true)==false){return false;}
		if (csFuncChkLength(frmKensaku.txtMakerCDFr,9)==false){return false;}
    }
    
    //ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
    //if (frmKensaku.txtMakerPriCd.value != ''){
	//	csFuncChkSQL(frmKensaku.txtMakerPriCd);
    //    if (csFuncChkSyokuzaiCd(frmKensaku.txtMakerPriCd,'メーカープライベートコード',true)==false){return false;}
	//	if (csFuncChkLength(frmKensaku.txtMakerPriCd,13)==false){return false;}
	//}
    if (frmKensaku.txtMakerPrivateCDFr.value != ''){
		csFuncChkSQL(frmKensaku.txtMakerPrivateCDFr);
        if (csFuncChkSyokuzaiCd(frmKensaku.txtMakerPrivateCDFr,'メーカープライベートコード',true)==false){return false;}
		if (csFuncChkLength(frmKensaku.txtMakerPrivateCDFr,13)==false){return false;}
	}
	
	//共通商品ｺｰﾄﾞ
	//if (frmKensaku.txtComItemCd.value != ''){
	//	csFuncChkSQL(frmKensaku.txtComItemCd);
	//	if (csFuncChkSyokuzaiCd(frmKensaku.txtComItemCd,'共通商品コード',true)==false){return false;}
	//	if (csFuncChkLength(frmKensaku.txtComItemCd,13)==false){return false;}
	//}
	if (frmKensaku.txtCommonGoodsCDFr.value != ''){
	    csFuncChkSQL(frmKensaku.txtCommonGoodsCDFr);
		if (csFuncChkSyokuzaiCd(frmKensaku.txtCommonGoodsCDFr,'共通商品コード',true)==false){return false;}
		if (csFuncChkLength(frmKensaku.txtCommonGoodsCDFr,13)==false){return false;}
	}

	//商品名称
	//if (frmKensaku.txtItemNm.value != ''){
	//	csFuncChkSQL(frmKensaku.txtItemNm);
	//	if (csFuncChkLength(frmKensaku.txtItemNm,100)==false){return false};
	//}
	if (frmKensaku.txtShohinName.value != ''){
		csFuncChkSQL(frmKensaku.txtShohinName);
		if (csFuncChkLength(frmKensaku.txtShohinName,100)==false){return false};
	}
	
    //ﾒｰｶｰ名
	//if (frmKensaku.txtMakerNm.value != ''){
	//	csFuncChkSQL(frmKensaku.txtMakerNm);
	//	if (csFuncChkLength(frmKensaku.txtMakerNm,50)==false){return false};
	//}
	if (frmKensaku.hidMakerName.value != ''){
		csFuncChkSQL(frmKensaku.hidMakerName);
		if (csFuncChkLength(frmKensaku.hidMakerName,50)==false){return false};
	}
	
	//最終更新日付
	//if ((frmKensaku.selDateH.value != '')||(frmKensaku.selDateM.value != 'NOSELECT')||(frmKensaku.selDateD.value != 'NOSELECT')){
	//	if ((frmKensaku.selDateH.value == '')||(frmKensaku.selDateM.value == 'NOSELECT')||(frmKensaku.selDateD.value == 'NOSELECT')){
	//		alert("日付の設定が誤っています");
	//		return false;
	//	}else{
	//		//年ブランクチェック
	//		<%' csIsBlank "document.frmKensaku.selDateH","単位CD" %>
	//		//年を全角から半角へ変換
	//		<%' csToHankaku "document.frmKensaku.selDateH" %>
	//		//年数値チェック
	//		<%' csIsCode "document.frmKensaku.selDateH" %>
	//		//年文字数チェック
	//		<%' csChkLength "document.frmKensaku.selDateH","4" %>
	//	}
	//}
	if ((frmKensaku.txtLastUpdateYear.value != '')||(frmKensaku.selLastUpdateMonth.value != 'NOSELECT')||(frmKensaku.selLastUpdateDay.value != 'NOSELECT')){
		if ((frmKensaku.txtLastUpdateYear.value == '')||(frmKensaku.selLastUpdateMonth.value == 'NOSELECT')||(frmKensaku.selLastUpdateDay.value == 'NOSELECT')){
			alert("日付の設定が誤っています");
			return false;
		}else{
			//年ブランクチェック
			<% csIsBlank "document.frmKensaku.txtLastUpdateYear","年" %>
			//年を全角から半角へ変換
			<% csToHankaku "document.frmKensaku.txtLastUpdateYear" %>
			//年数値チェック
			<% csIsCode "document.frmKensaku.txtLastUpdateYear" %>
			//年文字数チェック
			<% csChkLength "document.frmKensaku.txtLastUpdateYear","4" %>
		}
	}
	//■共通関数の変数に合わせてFrom To対応■
	//■メーカコード■
	document.frmKensaku.txtMakerCDTo.value			=	document.frmKensaku.txtMakerCDFr.value
	//■メーカプライベートコード■
	document.frmKensaku.txtMakerPrivateCDTo.value	=	document.frmKensaku.txtMakerPrivateCDFr.value
	//■共通商品コードコード■
	document.frmKensaku.txtCommonGoodsCDTo.value	=	document.frmKensaku.txtCommonGoodsCDFr.value
	//▲by Seike	end▲

	return true;
	
}

<% 
   call csFuncChkLength()
   call csFuncChkSQL 
   call csFuncChkSyokuzaiCd

%>

//ﾒｰｶｰ検索ｻﾌﾞｳｨﾝﾄﾞｳを閉じる
var subWin
function ajMakerSubWinChk()
{
	if (subWin==null){
		return true;	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();}
}

//最終更新日付をクリア
function ajDateClear()
{
	frmKensaku.txtLastUpdateYear.value = "";
	frmKensaku.selLastUpdateMonth.value = "NOSELECT";
	frmKensaku.selLastUpdateDay.value = "NOSELECT";
}

//入力リセット押下処理
function afRecet()
{
	frmKensaku.txtMakerCDFr.value = "";
	frmKensaku.txtMakerCDTo.value = "";
	frmKensaku.txtMakerPrivateCDFr.value = "";
	frmKensaku.txtMakerPrivateCDTo.value = "";
	frmKensaku.txtCommonGoodsCDFr.value = "";
	frmKensaku.txtCommonGoodsCDTo.value = "";
	frmKensaku.txtShohinName.value = "";
	frmKensaku.hidMakerName.value = "";
	//frmKensaku.selDateH.value = frmKensaku.hidLastYear.value;
	//frmKensaku.selDateM.value = frmKensaku.hidLastMonth.value;
	//frmKensaku.selDateD.value = frmKensaku.hidLastDate.value;	
	frmKensaku.txtLastUpdateYear.value = "";
	frmKensaku.selLastUpdateMonth.value = "NOSELECT";
	frmKensaku.selLastUpdateDay.value = "NOSELECT";
	
}

-->
</script>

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
'*  更新履歴  : 2009/05/22 Rev 9.5.22 新規作成  by tamura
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
		<td NOWRAP align="center"><font color="red"><strong><%=xMsg%><strong></font></td></tr>
	</table>

</body>
<script language="JavaScript">
<!--
        parent.window.opener.parent.fraCommand.afDisOffKensaku();
        parent.fraCommand_k.afDisOffKensaku();
-->

</script>
</html>
<%
end sub
%>
