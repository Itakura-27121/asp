<%@ Language=VBScript%>
<% Option Explicit%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: レシピマスタの第三検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2000/02/20 Ver 001 版数を001とする  by 林田
'*                : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*                : 2001/05/18 Ver 003 分類の選択無し追加 by 山村
'*                : 2005/01/21 Ver 004 最初の中分類ﾁｪｯｸを外す By:Motono
'*                : 2006/07/14 Ver 005 検索条件追加における全般見直し By 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=MASTER_STYLESHEET%>">

<script Language="JavaScript">
<!--

history.forward(); //ブラウザの戻るボタンを無効化

//デフォルト表示件数の取得
function asSetKensu(){
	var jKensu;
	jKensu = csGetCookie("DefaultKensu");
	if (jKensu==""){jKensu=15;}
	frmSearch.selHyoujiKensuList.value=jKensu;
<%	if Request("hidOpenPhase")="" then	%>
	jKensu = csGetCookie("Defaultselect");
	if (jKensu!="1"){jKensu=0;}
	frmSearch.radSyokuzai[jKensu].checked=true;
<%	end if	%>
}
//表示件数セット
function asSetCookie(){
var jSetIdx;
	csSetCookie("DefaultKensu",frmSearch.selHyoujiKensuList.value);
<%	if Request("hidOpenPhase")="" then	%>
	if (frmSearch.radSyokuzai[0].checked==true){
		jSetIdx=0;}
	else{
		jSetIdx=1;}
	csSetCookie("Defaultselect",jSetIdx);
<%	end if	%>
}

//-->
</script>
</head>
<%
	Call csGetCookie
	Call csSetCookie

Dim apstrDaiMstData()	'大分類Mデータ
Dim apintDaiMstCnt		'大分類件数
Dim aplngKigyoCd		'企業コード
Dim aplngGyotaiCd		'業態コード
Dim aplngTenpoCd		'店舗コード
Dim apintOpenPhase
		

	'セッションチェック
	if cfSessionChk then 
		'DB接続
		if (cfConnectDatabase) then
			'メイン
			call Main
			'DB接続解除
			call cfCloseDatabase
		else 
			call asErrorHTML(98)
		end if
	end if

Sub Main()

	aplngKigyoCd = Session("wk_ComCD")
	'業態コード
	aplngGyotaiCd = Request("selGyotaiList")				
	'店舗コード
	aplngTenpoCd = Request("selTenpoList")	
	'表示フェーズ
	apintOpenPhase = Request("hidOpenPhase")			

	'大分類マスタ・中分類マスタを検索し、データを配列に格納
	if Not(afGetMstData) then exit sub
	
	call asEditHTML

end sub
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
'*  更新履歴　: 2000/02/21 Ver 001 版数を001とする  by 林田
'*  更新履歴　: 2006/07/14 Ver 002 版数を002とする  by 山村
'************************************************************************
%>

<body onload="frmSearch.selDaibunruiList.focus();asSetKensu();csChgSecondListValue(frmSearch.selTyubunruiList,frmSearch.selDaibunruiList.selectedIndex,null,true,true,valMidCd,txtMidNm,cntMid);frmCommand.submit();">
	<form action="syokuzaiset.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<table WIDTH="100%" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
						bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>" 
						bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" 
						bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">
	<!--表示件数-->
	<tr height="23px">
		<td NOWRAP WIDTH="30%" bgcolor="<%=MASTER_TABLE_TITLE%>" ><font color="white">表示件数</font></td>
		<td NOWRAP WIDTH="50%" bgcolor="<%=MASTER_TABLE_FIELD%>" >
			<select id="selHyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
				<option value=5>5</option>
				<option value=10 selected>10</option>
				<option value=15>15</option>
				<option value=20>20</option>
				<option value=25>25</option>
			</select>
			<font　color="black">件</font></td>
		<td nowrap bgcolor="<%=MASTER_TABLE_FIELD%>" align="center">
			<input type="button" value="条件クリア" style="HEIGHT: 22px; WIDTH: 80px" id="reset1" name="resClear"
			onclick="reset();asSetKensu();csChgSecondListValue(frmSearch.selTyubunruiList,frmSearch.selDaibunruiList.selectedIndex,null,true,true,valMidCd,txtMidNm,cntMid);frmSearch.txtBName.value=''"></td></tr>
<%	if apintOpenPhase="" then	%>
	<tr height="23px">
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>" ><font color="white">食材選択</font></td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" colspan="2">
			<input type="radio" name="radSyokuzai" value="0" checked>基本食材
			<input type="radio" name="radSyokuzai" value="1">企業食材</td></tr>
<%	end if	%>
	<tr height="23px">
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>" ><font color="white">大分類名</font></td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" colspan="2">
			<select size="1" id="selDaibunruiList" name="selDaibunruiList" style="WIDTH:100%"
					 onchange="csChgSecondListValue(frmSearch.selTyubunruiList,this.selectedIndex,null,true,true,valMidCd,txtMidNm,cntMid)">
<%				call csMakeList(apstrDaiMstData,0,1,null,true,apintDaiMstCnt)%>
			</select></td></tr>
	<tr height="23px">
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>" ><font color="white">中分類名</font></td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" colspan="2">
			<select size="1" id="selTyubunruiList" name="selTyubunruiList" style="WIDTH:100%">
			</select></td></tr>
	<tr height="23px">
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>"><font color="white">基本食材コード</font></td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" colspan="2">
			<INPUT TYPE="TEXT" NAME="txtBFrom" style="width:100px; text-align:right" maxlength="13">　～　
			<INPUT TYPE="TEXT" NAME="txtBTo" style="width:100px; text-align:right" maxlength="13"></td></tr>
	<tr height="23px">
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>"><font color="white">基本食材名称</font></td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" colspan="2">
			＊<INPUT TYPE="TEXT" NAME="txtBName" style="width:193px; text-align:left" maxlength="25" value="<%=Request("hidLikeNm")%>">＊</td></tr>
	<tr height="23px">
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>"><font color="white">企業食材コード</font></td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" colspan="2">
			<INPUT TYPE="TEXT" NAME="txtFrom" style="width:100px; text-align:right" maxlength="13">　～　
			<INPUT TYPE="TEXT" NAME="txtTo" style="width:100px; text-align:right" maxlength="13"></td></tr>
	<tr height="23px">
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>"><font color="white">企業食材名称</font></td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" colspan="2">
			＊<INPUT TYPE="TEXT" NAME="txtName" style="width:193px; text-align:left" maxlength="25">＊</td></tr>
	</table>
	
		<input type="hidden" name="selGyotaiList" value="<%=aplngGyotaiCd%>">
		<input type="hidden" name="selTenpoList" value="<%=aplngTenpoCd%>">
		<input type="hidden" name="hidWkTime" value="<%=Request("hidWkTime")%>">
		<input type="hidden" name="radMenuKbn" value="<%=Request("radMenuKbn")%>">
		<input type="hidden" name="hidmenuCd" value="<%=Request("hidmenuCd")%>">
		<input type="hidden" name="hidOpenPhase" value="<%=Request("hidOpenPhase")%>">
		<input type="hidden" name="hidYoyaku" value="<%=Request("hidYoyaku")%>">
<%	if apintOpenPhase<>"" then	%>
		<input type="hidden" name="radSyokuzai" value="1">
<%	end if	%>

	</form>
	
	<form action="commandsyokuzai.asp" method="post" name="frmCommand" target="fraCommand" onsubmit="return false">
		<input type="hidden" name="hidOpenPhase" value="<%=Request("hidOpenPhase")%>">
	</form>

</body>
</html>	
<%
end sub
%>


<%
Function afGetMstData()
'************************************************************************
'*  関数名　　: Function afGetMstData() 
'*  版数　　　: 002
'*  機能概要　: 検索条件部の業態名データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/20 Ver 001 版数を001とする  by 林田
'*          　: 2000/03/13 Ver 002 csSelScript ⇒csMakeSecondArray に伴う変更 by 山口
'*            : 2005/01/21 Ver 003 最初の中分類ﾁｪｯｸを外す By:Motono
'************************************************************************
Dim xTempChuBunrui()	'中分類マスタ取得
Dim xTempCnt			'検索結果件数
Dim xSql				'SQL
Dim xResult				'検索結果

	afGetMstData = False

	'HTML作成		
	xSql = " SELECT 大分類CD,大分類名称 FROM M_大分類 WHERE 企業CD= " & aplngKigyoCd & " ORDER BY 大分類CD"

	'検索データの取得
	xResult = cfMkArraySearchData(xSql,apintDaiMstCnt,apstrDaiMstData,false)
	select case xResult
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		exit Function
	case else
	'中分類マスタデータゲット処理
		'HTML文作成
		xSql = " SELECT 大分類CD,中分類CD,中分類名称 FROM M_中分類 WHERE 企業CD = " & aplngKigyoCd & "ORDER BY 大分類CD,中分類CD"
		'中分類マスタデータの取得
		xResult = cfMkArraySearchData(xSql,xTempCnt,xTempChuBunrui,false)
		select case xResult 
		case SQL_NG
		'Dbエラー時処理
			call asErrorHTML(SQL_NG)
			exit Function
		case else
			cgstrSecondValueNm	= "valMidCd"		'中分類リストボックスVALUE JAVA格納配列名
			cgstrSecondTextNm = "txtMidNm"		'中分類リストボックスTEXT JAVA格納配列名
			cgstrSecondCountNm	= "cntMid"		'中分類リスト親毎カウント JAVA格納配列名
			'GLOBAL変数にセットする
			Call csMoveArray(apstrDaiMstData,cgintFirst)
			Call csMoveArray(xTempChuBunrui,cgintSecond)
			Call csMakeSecondArray(xResult,apintDaiMstCnt,0,0,1,2)
			call csChgSecondListValue
		end select
		
	end select

	afGetMstData = True

end Function
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/20 Ver 001 版数を001とする  by 林田
'*  更新履歴　: 2006/07/10 Ver 002 全面見直し  by 山村
'************************************************************************
	'HTML作成%>
	
<script language="JavaScript">
<!--
function ajsubmit()
{
	parent.location.href="data_none.asp?pErr=<%=pErr%>" 
}
//-->
</script>
<body onload="ajsubmit();">
</body>
</html>
<%	
end sub
%>


