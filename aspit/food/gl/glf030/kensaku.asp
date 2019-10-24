<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  版数			: 001
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴　　	: 2002/02/14 Ver 001 版数を001とする  by 宮城
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
'変数宣言
Dim aglngKigyoCd				'所属企業ｺｰﾄﾞ
Dim Kbn
Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ
Dim agstrSysDate				'ｼｽﾃﾑ日付
Dim agintIndex					'ｶｳﾝﾀ
Dim agintKBN					'店舗区分
Dim agstrTenpoDataTbl()			'店舗保存配列
Dim agstrTenpoDataCnt			'店舗保存配列・件数
Dim agstrMenuCnt				'ﾒﾆｭｰ部門カウント
Dim agstrMenuTbl()				'ﾒﾆｭｰ部門保存配列
DIm strFlg
Dim agblnResultFlg
Dim agstrSessionID

Call csChgSecondListValue
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GL_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();
function afChkKensaku(){

	if (document.frmKensaku.rdoJyoken[1].checked==true){
		if ((document.frmKensaku.txtMenuCD.value=="")==true){
		alert("メニューコードは必須項目です");
		return false;
		}
	}
	return true
}
var subWin;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}
-->
</script>

</head>

<%

	call asMain()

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
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 宮城
'************************************************************************
	
	aglngKigyoCd   = Session("wk_ComCD")
	

	'検索条件の店舗ﾃﾞｰﾀ取得
	if (afGetTenpo=false) then
		call asErrorHTML
		exit sub
	end if
	
	'店舗メニュー検索SUBWINDOW
	call csOpenTenpoMenuSubWin()
	
	'HTML作成
	call asMakeHTML
	
End Sub
%>
<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ・店舗メニューデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/20 Ver 001 版数を001とする  by みやぎ
'*  更新履歴　: 2001/12/20 Ver 002 メニュー部門をM_店舗ﾒﾆｭｰ部門から取得  by みやぎ
'************************************************************************
Dim apstrSql		'SQL文
Dim aplngTenpoCd	'店舗ｺｰﾄﾞ
Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ
Dim apTempTbl()
Dim apTemp

	afGetTenpo = false
	aplngTenpoCd = Session("wk_BrcCD")
	
	
	'★★★★★★★★★★★★★★★★★★★★★店舗ｺｰﾄﾞが本部か店舗か判断	
	apstrSql = "SELECT 店舗区分 FROM M_店舗" & _
			   " WHERE 店舗CD=" & aplngTenpoCd & " and 企業CD = " & aglngKigyoCd 
 
	Select Case cfGetSearchData(apstrSql,agintKBN,true)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 2
		exit function
	case SQL_SUCCESS
	end select
	
	'★★★★★★★★★★★★★★★★★★★★★★★★店舗メニューマスタチェック
	apstrSql = "select * from M_店舗ﾒﾆｭｰ " _
			 & "where 企業CD = " & aglngKigyocd & "" 
	'自店舗の店舗区分が「本部」の場合のみ全店舗表示
	if agintKBN = "0" then
		apstrSql = apstrSql & _
				   " AND 店舗CD=" & aplngTenpoCd
	end if
	select case cfMkArraySearchData(apstrSql,apTemp,apTempTbl,True)	'検索データの取得
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 4
		exit function
	end select
	
	
	'★★★★★★★★★★★★★★★★★★★★★★店舗ﾏｽﾀからﾃﾞｰﾀ取得(第一コンボボックス用配列)
	'店舗区分が「店舗」のみ
	apstrSql = " SELECT 店舗CD,店舗名称,業態CD" & _
			   " FROM M_店舗" & _
			   " WHERE 企業CD=" & aglngKigyoCd & _
			   " AND 店舗区分=0"
			   
	'自店舗の店舗区分が「本部」の場合のみ全店舗表示
	if agintKBN = "0" then
		apstrSql = apstrSql & _
				   " AND 店舗CD=" & aplngTenpoCd
	end if
	apstrSql = apstrSql & _
		   " ORDER BY 店舗CD" 
	
	select case cfMkArraySearchData(apstrSql,agstrTenpoDataCnt,agstrTenpoDataTbl,True)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 2
		exit function
	case SQL_SUCCESS
	end select
		
	'★★★★★★★★★★★★★★★★★★★★★★★★第二コンボボックスの値を配列に格納
	apstrSql = "select M_店舗.店舗CD,M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD, M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称 " & _
			   " FROM M_店舗ﾒﾆｭｰ部門 " & _
			   " INNER JOIN M_店舗 " & _
			   " ON (M_店舗.店舗CD = M_店舗ﾒﾆｭｰ部門.店舗CD) " & _
               " AND (M_店舗ﾒﾆｭｰ部門.企業CD = M_店舗.企業CD) " & _
               " WHERE M_店舗ﾒﾆｭｰ部門.企業CD=" & aglngKigyoCd & ""
    if agintKBN = "0" then
		apstrSql = apstrSql & _
				   " AND M_店舗.店舗CD=" & aplngTenpoCd
	end if
	agblnResultFlg = cfMkArraySearchData(apstrSql,agstrMenuCnt,agstrMenuTbl,True)	'検索データの取得
	select case agblnResultFlg
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		redim preserve agstrMenuTbl(2,0)
		agstrMenuCnt = 0
	case else
		'★★★★★★★★★★★★★★★★★★★親子コンボセット
		cgstrSecondValueNm	= "apintMenuCD"		'メニュー部門リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "apstrMenuNm"		'メニュー部門リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "apintMenuCnt"	'メニュー部門リスト親毎カウント JAVA格納配列名
		
		'GLOBAL変数にセットする
		Call csMoveArray(agstrTenpoDataTbl,cgintFirst)
		Call csMoveArray(agstrMenuTbl,cgintSecond)
		Call csMakeSecondArray(agblnResultFlg,agstrTenpoDataCnt,0,0,1,2)
	end select
	
	afGetTenpo = true

End function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/17 Ver 001 版数を001とする  by 宮城
'************************************************************************
if agintkbn = "1" then%>
	<!--HTML本文開始-->
	<body onUnload="asWindowChk();" onload="afInnerHTML(0);csChgSecondListValue(frmKensaku.selMenuBumon
				,frmKensaku.selTenpoList.selectedIndex,null,false,true,apintMenuCD
				,apstrMenuNm,apintMenuCnt);">
<%else%>
	<body onUnload="asWindowChk();" onload="afInnerHTML(0);">
<%end if%>
	<form action="meisai.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	<!--リセットボタン-->
	<table  ALIGN="center" width="370px" border="0">
		<tr><td width="270px"></td><tr>
	</table>
	<div id="divTable"></div>
	<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">					<!--企業コード-->
	<input type="hidden" name="hidkbn" value="<% = agintkbn %>">							<!--店舗区分-->
	<INPUT type="hidden" name="hidPhase" value=0>
	<INPUT type="hidden" name="hidKensakuHoukou" value=0>
	<INPUT type="hidden" name="hidRcdNumber" value=0>
	<INPUT type="hidden" name="hidUpFlg" value=0>
	<input type="hidden" name="hidCheck" value="0">
	<%call asJavaHTML%>
	</form>
	</body>
	</html>
<%
End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 宮城
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<%
Sub asJavaHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 日付HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 宮城
'*          　: Rev 12.5.25 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim apintIdx
%>
<script Language="JavaScript">
<!--
function afInnerHTML(xFlg)
{
	var apstrHTML;

	apstrHTML = "<table ALIGN='center' WIDTH='370px' BORDER='1' CELLSPACING='1' CELLPADDING='2' bordercolor='<% = GL_TABLE_BORDERCOLOR %>' bordercolordark='<% = GL_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = GL_TABLE_BORDERCOLORLIGHT %>'>"
	apstrHTML = apstrHTML + "<tr><td NOWRAP WIDTH='60px' bgcolor='<% = GL_TABLE_TITLE %>' >"
	apstrHTML = apstrHTML + "<font color='white'>表示件数</font></td>"
	apstrHTML = apstrHTML + "<td NOWRAP WIDTH='220px' bgcolor='<% = GL_TABLE_FIELD %>' >"
	apstrHTML = apstrHTML + "<select name='selKensu' style='WIDTH:45px'>"
	apstrHTML = apstrHTML + "<option value=5>5</option>"
	apstrHTML = apstrHTML + "<option value=10 selected>10</option>"
	apstrHTML = apstrHTML + "<option value=15>15</option>"
	apstrHTML = apstrHTML + "<option value=20>20</option>"
	apstrHTML = apstrHTML + "<option value=25>25</option>"
	apstrHTML = apstrHTML + "</select>件</td>"
	apstrHTML = apstrHTML + "<td bgcolor='<% = GL_TABLE_FIELD %>'>"
	apstrHTML = apstrHTML + "<input type='button' value='入力リセット' bgcolor='<% = GL_TABLE_FIELD %>' style='WIDTH: 100px' id='reset1' name='btnReset' onclick='reset();afInnerHTML(0);csChgSecondListValue(frmKensaku.selMenuBumon,frmKensaku.selTenpoList.selectedIndex,null,false,true,apintMenuCD,apstrMenuNm,apintMenuCnt);'></td></tr>"
		
	if ((xFlg==0)==true){
		<% if agintkbn = "1" then %>
			apstrHTML = apstrHTML + "<tr><td width='70px' nowrap bgcolor='<% = GL_TABLE_TITLE %>'><font color='white'>店舗名</font></td>"
			apstrHTML = apstrHTML + "<td width='317px' bgcolor='<% = GL_TABLE_FIELD %>' nowrap colspan='2'>"
			apstrHTML = apstrHTML + "<select id='selTenpoList' name='selTenpo' onchange='document.frmKensaku.hidCheck.value=this.selectedIndex;csChgSecondListValue(frmKensaku.selMenuBumon,this.selectedIndex,null,false,true,apintMenuCD,apstrMenuNm,apintMenuCnt)' style='WIDTH: 200px' >"
			<%for apintIdx=0 to agstrTenpoDataCnt-1%>
				apstrHTML = apstrHTML + "<option value='<% = agstrTenpoDataTbl(0,apintIdx)%>'><% = agstrTenpoDataTbl(1,apintIdx) %></option>"
			<%next%>
			apstrHTML = apstrHTML + "</select></td></tr>"
		<%else%>
			apstrHTML = apstrHTML + "<input type='hidden' name='selTenpo' value='<%=Session("wk_BrcCD")%>'>"
		<%end if%>
		apstrHTML = apstrHTML + "<tr><td width='70px' nowrap bgcolor='<% = GL_TABLE_TITLE %>'><font color='white'>検索条件</font></td>"
		apstrHTML = apstrHTML + "<td width='317px' bgcolor='<% = GL_TABLE_FIELD %>' nowrap colspan='2'>"
		apstrHTML = apstrHTML + "<input type='radio' name='rdoJyoken' value='0' checked onclick=''>曜日別"
		apstrHTML = apstrHTML + "<input type='radio' name='rdoJyoken' value='1' onclick='afInnerHTML(1);'>メニュー別</td></tr>"
		apstrHTML = apstrHTML + "<tr><td width='70px' nowrap bgcolor='<% = GL_TABLE_TITLE %>'><font color='white'>曜日</font></td>"
		apstrHTML = apstrHTML + "<td width='317px' bgcolor='<% = GL_TABLE_FIELD %>' nowrap colspan='2'>"
		apstrHTML = apstrHTML + "<select name='selYoubi' style='WIDTH: 40px' >"
		apstrHTML = apstrHTML + "<option value=1>日</option>"
		apstrHTML = apstrHTML + "<option value=2>月</option>"
		apstrHTML = apstrHTML + "<option value=3>火</option>"
		apstrHTML = apstrHTML + "<option value=4>水</option>"
		apstrHTML = apstrHTML + "<option value=5>木</option>"
		apstrHTML = apstrHTML + "<option value=6>金</option>"
		apstrHTML = apstrHTML + "<option value=7>土</option>"
		apstrHTML = apstrHTML + "</select></td></tr>"
		<% if agintkbn = "1" then %>
			apstrHTML = apstrHTML + "<tr><td width='70px' nowrap bgcolor='<% = GL_TABLE_TITLE %>'><font color='white'>ﾒﾆｭｰ部門</font></td>"
			apstrHTML = apstrHTML + "<td width='317px' bgcolor='<% = GL_TABLE_FIELD %>' nowrap colspan='2'>"
			apstrHTML = apstrHTML + "<select id='selMenuBumon' name='selMenuBumon' style='WIDTH: 200px' >"
			apstrHTML = apstrHTML + "</select></td></tr>"
		<% else %>
			apstrHTML = apstrHTML + "<tr><td width='70px' nowrap bgcolor='<% = GL_TABLE_TITLE %>'><font color='white'>ﾒﾆｭｰ部門</font></td>"
			apstrHTML = apstrHTML + "<td width='317px' bgcolor='<% = GL_TABLE_FIELD %>' nowrap  colspan='2'>"
			apstrHTML = apstrHTML + "<select id='selMenuBumon' name='selMenuBumon' style='WIDTH: 200px' >"
			apstrHTML = apstrHTML + "<option value='NOSELECT' selected>選択無し</option>"
			<%for apintidx = 0 to agstrMenuCnt-1%>
				apstrHTML = apstrHTML + "<option value='<% = agstrMenuTbl(1,apintIdx)%>'><% = agstrMenuTbl(2,apintIdx)%></option>"
			<%next%>	
			apstrHTML = apstrHTML + "</select></td></tr>"
		<% end if %>	
		apstrHTML = apstrHTML + "</table>"
	}
	else{
		<% if agintkbn = "1" then %>
			apstrHTML = apstrHTML + "<tr><td width='70px' nowrap bgcolor='<% = GL_TABLE_TITLE %>'><font color='white'>店舗名</font></td>"
			apstrHTML = apstrHTML + "<td width='317px' bgcolor='<% = GL_TABLE_FIELD %>' nowrap colspan='2'>"
			apstrHTML = apstrHTML + "<select id='selTenpoList' name='selTenpo' style='WIDTH: 200px' onchange='document.frmKensaku.hidCheck.value=this.selectedIndex;' >"
			<%for apintIdx=0 to agstrTenpoDataCnt-1%>
				apstrHTML = apstrHTML + "<option value='<% = agstrTenpoDataTbl(0,apintIdx)%>'><% = agstrTenpoDataTbl(1,apintIdx) %></option>"
			<%next%>
			apstrHTML = apstrHTML + "</select></td></tr>"
		<%else%>
			apstrHTML = apstrHTML + "<input type='hidden' name='selTenpo' value='<%=Session("wk_BrcCD")%>'>"
		<%end if%>
		apstrHTML = apstrHTML + "<tr><td width='70px' nowrap bgcolor='<% = GL_TABLE_TITLE %>'><font color='white'>検索条件</font></td>"
		apstrHTML = apstrHTML + "<td width='317px' bgcolor='<% = GL_TABLE_FIELD %>' nowrap colspan='2'>"
		<% if agintkbn = "1" then %>
		apstrHTML = apstrHTML + "<input type='radio' name='rdoJyoken' value='0' onclick='afInnerHTML(0);csChgSecondListValue(frmKensaku.selMenuBumon,frmKensaku.selTenpoList.selectedIndex,null,false,true,apintMenuCD,apstrMenuNm,apintMenuCnt);'>曜日別"
		<%else%>
		apstrHTML = apstrHTML + "<input type='radio' name='rdoJyoken' value='0' onclick='afInnerHTML(0);'>曜日別"
		<%end if%>
		apstrHTML = apstrHTML + "<input type='radio' name='rdoJyoken' value='1' checked onclick=''>メニュー別</td></tr>"
		apstrHTML = apstrHTML + "<tr><td width='70px' nowrap bgcolor='<% = GL_TABLE_TITLE %>'><font color='white'>ﾒﾆｭｰｺｰﾄﾞ</font></td>"
		apstrHTML = apstrHTML + "<td width='220px' bgcolor='<% = GL_TABLE_FIELD %>' nowrap colspan='1'>"
		apstrHTML = apstrHTML + "<input type='text' name='txtMenuCD' maxlength=14><img src=../../common/images/necessary.gif WIDTH=41 HEIGHT=17></td>"
		apstrHTML = apstrHTML + "<td bgcolor='<% = GL_TABLE_FIELD %>' nowrap>"
		apstrHTML = apstrHTML + "<input type='button' value='店舗ﾒﾆｭｰ検索' style='HEIGHT: 23px; WIDTH: 100px' name='btnMenu' onclick='afTenpoMenuSerch();'>"
		apstrHTML = apstrHTML + "</td></tr>"
	}
	divTable.innerHTML = apstrHTML;
	<% if agintkbn = "1" then %>
	document.frmKensaku.selTenpo.selectedIndex=document.frmKensaku.hidCheck.value;
	<%end if%>
}

function afTenpoMenuSerch(){
	csOpenTenpoMenuSubWin('frmKensaku.txtMenuCD',<%=aglngKigyoCd%>,frmKensaku.selTenpo.value)}
//-->
</script>

<%
end sub
%>
