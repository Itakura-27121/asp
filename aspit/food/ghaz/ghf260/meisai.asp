<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索条件を表示
'*  備考　　　　　:
'*  更新履歴	  : 2006/08/03 Rev 6.8.3 新規作成　By 山村
'*                : Rev 12.5.26 ﾒﾆｭｰCD型・桁数変更対応 & バグ修正 by tamura
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_StyleSheet %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
function ajSubmit()
{

	var jIdx;
	var jIdx2;
	var jValue;
	for (jIdx=0;jIdx<frmDL.chkKoumoku.length;jIdx++){
		if (frmDL.chkKoumoku[jIdx].checked==true){
			frmDL.btnDL[0].disabled=true;
			frmDL.btnDL[1].disabled=true;
			frmDL.hidFromTaisyo.value=parent.fraKensaku.frmKensaku.hidFromTaisyo.value ;
			frmDL.hidToTaisyo.value=parent.fraKensaku.frmKensaku.hidToTaisyo.value;
<%	if cint(Session("Wk_ComType"))=3 then	%>
			jValue="";
			for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selChiku.length;jIdx2++){
				if (parent.fraKensaku.frmKensaku.selChiku[jIdx2].selected==true){
					if (jValue!=""){jValue=jValue+","}
					jValue=jValue+parent.fraKensaku.frmKensaku.selChiku[jIdx2].value;
				}
			}
			frmDL.selChiku.value=jValue;
			jValue="";
			for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selGyotai.length;jIdx2++){
				if (parent.fraKensaku.frmKensaku.selGyotai[jIdx2].selected==true){
					if (jValue!=""){jValue=jValue+","}
					jValue=jValue+parent.fraKensaku.frmKensaku.selGyotai[jIdx2].value;
				}
			}
			frmDL.selGyotai.value=jValue;
			jValue="";
			for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selTenpo.length;jIdx2++){
				if (parent.fraKensaku.frmKensaku.selTenpo[jIdx2].selected==true){
					if (jValue!=""){jValue=jValue+","}
					jValue=jValue+parent.fraKensaku.frmKensaku.selTenpo[jIdx2].value;
				}
			}
			frmDL.selTenpo.value=jValue;
			jValue="";
			for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selBumon.length;jIdx2++){
				if (parent.fraKensaku.frmKensaku.selBumon[jIdx2].selected==true){
					if (jValue!=""){jValue=jValue+","}
					jValue=jValue+parent.fraKensaku.frmKensaku.selBumon[jIdx2].value;
				}
			}
			frmDL.selBumon.value=jValue;
<%	end if	%>
			jValue="";
			for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selShiire.length;jIdx2++){
				if (parent.fraKensaku.frmKensaku.selShiire[jIdx2].selected==true){
					if (jValue!=""){jValue=jValue+","}
					jValue=jValue+parent.fraKensaku.frmKensaku.selShiire[jIdx2].value;
				}
			}
			frmDL.selShiire.value=jValue;
			jValue="";
			for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selMBunrui1.length;jIdx2++){
				if (parent.fraKensaku.frmKensaku.selMBunrui1[jIdx2].selected==true){
					if (jValue!=""){jValue=jValue+","}
					jValue=jValue+parent.fraKensaku.frmKensaku.selMBunrui1[jIdx2].value;
				}
			}
			frmDL.selMBunrui1.value=jValue;
			jValue="";
			for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selMBunrui2.length;jIdx2++){
				if (parent.fraKensaku.frmKensaku.selMBunrui2[jIdx2].selected==true){
					if (jValue!=""){jValue=jValue+","}
					jValue=jValue+parent.fraKensaku.frmKensaku.selMBunrui2[jIdx2].value;
				}
			}
			frmDL.selMBunrui2.value=jValue;
			jValue="";
			for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selDBunrui.length;jIdx2++){
				if (parent.fraKensaku.frmKensaku.selDBunrui[jIdx2].selected==true){
					if (jValue!=""){jValue=jValue+","}
					jValue=jValue+parent.fraKensaku.frmKensaku.selDBunrui[jIdx2].value;
				}
			}
			frmDL.selDBunrui.value=jValue;
			if (parent.fraKensaku.afTaishobiChk()==false){
				frmDL.btnDL[0].disabled=false;
				frmDL.btnDL[1].disabled=false;
				return;}
			frmDL.txtMenuFrom.value=parent.fraKensaku.frmKensaku.txtMenuFrom.value;
			frmDL.txtMenuTo.value=parent.fraKensaku.frmKensaku.txtMenuTo.value;
			frmDL.txtMenuNm.value=parent.fraKensaku.frmKensaku.txtMenuNm.value;
			frmDL.txtSyokuFrom.value=parent.fraKensaku.frmKensaku.txtSyokuFrom.value;
			frmDL.txtSyokuTo.value=parent.fraKensaku.frmKensaku.txtSyokuTo.value;
			frmDL.txtSyokuNm.value=parent.fraKensaku.frmKensaku.txtSyokuNm.value;
			frmDL.txtBSyokuFrom.value=parent.fraKensaku.frmKensaku.txtBSyokuFrom.value;
			frmDL.txtBSyokuTo.value=parent.fraKensaku.frmKensaku.txtBSyokuTo.value;
			frmDL.txtBSyokuNm.value=parent.fraKensaku.frmKensaku.txtBSyokuNm.value;
			frmDL.hidFromMenuF.value=parent.fraKensaku.frmKensaku.hidFromMenuF.value;
			frmDL.hidToMenuF.value=parent.fraKensaku.frmKensaku.hidToMenuF.value;
			frmDL.hidFromMenuT.value=parent.fraKensaku.frmKensaku.hidFromMenuT.value;
			frmDL.hidFromMenuT.value=parent.fraKensaku.frmKensaku.hidFromMenuT.value;
			for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.txtOrder.length;jIdx2++){
//				if (parent.fraKensaku.frmKensaku.txtOrder[jIdx2].value)!=''){
					if (csFuncIsNumeric(parent.fraKensaku.frmKensaku.txtOrder[jIdx2])==false){
						frmDL.btnDL[0].disabled=false;
						frmDL.btnDL[1].disabled=false;
						return}
//				}
				if (jValue!=""){jValue=jValue+","}
				jValue=jValue+parent.fraKensaku.frmKensaku.txtOrder[jIdx2].value;
			}

			ajOpenWin();
			frmDL.submit();
			return;
		}
	}
	alert("ダウンロードする項目を選択してください");
}
function ajAllChk(pFlg)
{
	var jIdx;
	for (jIdx=0;jIdx<frmDL.chkKoumoku.length;jIdx++){
		frmDL.chkKoumoku[jIdx].checked=pFlg;
	}
}
var subWin;
//出力用aspをオープンする
function ajOpenWin(){
	ajWindowClose();
	var screenh=(parent.window.screen.height-100)/2;
	var screenw=(parent.window.screen.width-400)/2;
	
	subWin = window.open('','StatusWin','Width=400,Height=100,left=' + screenw + ',top=' + screenh + ',toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=no');
}

//ｻﾌﾞｳｨﾝﾄﾞｳのｸﾛｰｽﾞ
function ajWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}

<%	call csFuncIsNumeric	%>

//-->
</script>
</head>

<%
	
'変数宣言
Dim aplngKigyoCd				'所属企業コード
Dim aplngTenpoCd				'所属店舗コード
Dim apintComType				'ComType(ログイン情報 3:本部,4:店舗)
Dim apintPhase					'ﾌｪｰｽﾞ
Dim apstrKoumoku()				'DL項目
Dim apstrSession				'SESSIONID
Dim apstrWkTime					'作成日時


	if cfSessionChk then 
		'データベース接続
		if cfConnectDatabase then
			call asMain()
			call cfCloseDatabase
		else
			call asErrorHTML(99)
		end if
	end if
	

Sub asMain()

	aplngKigyoCd=Session("WK_ComCD")
	apstrSession=Session.SessionID
	apintComType=Session("Wk_ComType")
	apintPhase=Request("hidPhase")
	
	'項目表示
	if Not(afGetData()) then
		exit sub
	end if
	call asMakeHTML
	
end sub

function afGetData()
'************************************************************************
'*  関数名　　: afGetData
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/03 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql
Dim xWhere
Dim xTemp

	afGetData=false
	
	xSql = "SELECT DL項目名,項目列番,集計区分"
	xSql = xSql & " FROM (SELECT * FROM M_食材出数予測DL管理 WHERE 利用区分=0 AND 企業CD=0 AND DL区分=" & Request("rdoOutput")
	xSql = xSql & " UNION SELECT * FROM M_食材出数予測DL管理 WHERE 利用区分=" & apintComType & " AND DL区分=" & Request("rdoOutput")
	xSql = xSql & " UNION SELECT * FROM M_食材出数予測DL管理 WHERE 利用区分=0 AND 企業CD=" & aplngKigyoCd & " AND DL区分=" & Request("rdoOutput")
	xSql = xSql & " UNION SELECT * FROM M_食材出数予測DL管理 WHERE 利用区分=" & apintComType & " AND 企業CD=" & aplngKigyoCd & " AND DL区分=" & Request("rdoOutput") & ") TBL_DL"
	if Request("chkSoshikiK")<>"" then
		xWhere = xWhere & " OR SUM(条件_企業)>=1"
	end if	
	if Request("chkSoshikiC")<>"" then
		xWhere = xWhere & " OR SUM(条件_地区)>=1"
	end if	
	if Request("chkSoshikiG")<>"" then
		xWhere = xWhere & " OR SUM(条件_業態)>=1"
	end if	
	if Request("chkSoshikiT")<>"" then
		xWhere = xWhere & " OR SUM(条件_店舗)>=1"
	end if	
	if Request("chkSoshikiB")<>"" then
		xWhere = xWhere & " OR SUM(条件_部門)>=1"
	end if	
	if Request("chkDate")<>"" then
		xWhere = xWhere & " OR SUM(条件_日付)>=1"
	end if	
	if Request("chkMenuG")<>"" then
		xWhere = xWhere & " OR SUM(条件_ﾒﾆｭｰG)>=1"
	end if	
	if Request("chkMenuB")<>"" then
		xWhere = xWhere & " OR SUM(条件_ﾒﾆｭｰB)>=1"
	end if	
	if Request("chkMenu")<>"" then
		xWhere = xWhere & " OR SUM(条件_ﾒﾆｭｰ)>=1"
	end if	
	if Request("chkMenuBunrui")<>"" then
		xWhere = xWhere & " OR SUM(条件_ﾒﾆｭｰBunrui)>=1"
	end if
	if Request("chkShiire")<>"" then
		xWhere = xWhere & " OR SUM(条件_仕入先)>=1"
	end if	
	if Request("chkSyokuzaiD")<>"" then
		xWhere = xWhere & " OR SUM(条件_大分類)>=1"
	end if	
	if Request("chkSyokuzaiC")<>"" then
		xWhere = xWhere & " OR SUM(条件_中分類)>=1"
	end if	
	if Request("chkSyokuzaiS")<>"" then
		xWhere = xWhere & " OR SUM(条件_企業食材)>=1"
	end if
	if Request("chkSyokuzaiB")<>"" then
		xWhere = xWhere & " OR SUM(条件_基本食材)>=1"
	end if
	
	if xWhere="" then
		xWhere = " OR SUM(条件_基本)>=1"
	end if			
	
	xSql = xSql & " GROUP BY DL項目名,項目列番,集計区分,表示順位 HAVING " & MID(xWhere,5) & " ORDER BY 表示順位"

	select case cfMkArraySearchData(xSql,xTemp,apstrKoumoku,false)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(1)
		exit function
	end select

	afGetData=true

end function

sub asMakeHTML
'************************************************************************
'*  関数名　　: asMakeHTML
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/03 Ver 001 版数を001とする  by 山村
'*            : Rev 12.5.26 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim xIdx
Dim xBgColor
Dim xCtlNm
Dim xFlg
Dim xName

	if Request("rdoOutput")="0" then
		xName="食材出数予測F"
	else
		xName="食材出数予測F"
	end if
	
	xFlg=false
%>
<body onunload="ajWindowClose();">
	<center>
	<form action="download.asp" method="POST" name="frmDL" onsubmit="return false" target="StatusWin">
	<input type="button" value="全選択" name="btnChecked_All" style="WIDTH: 75px" onclick="ajAllChk(true);">&nbsp;
	<input type="button" value="選択解除" name="btnChecked_None" style="WIDTH: 75px" onclick="ajAllChk(false);">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
	<input type="button" name="btnDL" value="ダウンロード" style="width:100px" onclick="ajSubmit();">
	<br>
	<br>
	<!--検索条件-->
	<table ALIGN="center" WIDTH="350px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="22px">
		<td align="center" WIDTH="33%" bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">ダウンロード項目</font></td>
		<td align="center" width="17%" bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>要/不要</td>
		<td align="center" WIDTH="33%" bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">ダウンロード項目</font></td>
		<td align="center" width="17%" bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>要/不要</td></tr>
<%	for xIdx=0 to ubound(apstrKoumoku,2) step 2	%>
	<tr height="22px">
<%		select case cint(apstrKoumoku(2,xIdx))
		case 1	
			xBgColor="MediumBlue"
			xCtlNm="hidSum"
		case 2
			xBgColor="MidnightBlue"
			xCtlNm="hidAvg"
			xFlg=true
		case else
			xBgColor=ORDER_TABLE_TITLE
			xCtlNm="hidNormal"
		end select
%>
		<td align="left" bgcolor="<% = xBgColor %>" nowrap>
			<font color="white"><%=apstrKoumoku(0,xIdx)%></font></td>
		<td align="center" bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
			<input type="checkbox" value="<%=apstrKoumoku(1,xIdx)%>" name="chkKoumoku" checked>
			<input type="hidden" name="<%=xCtlNm%>" value="<%=apstrKoumoku(1,xIdx)%>"></td>
<%		if xIdx+1<=ubound(apstrKoumoku,2) then	
			select case cint(apstrKoumoku(2,xIdx+1))
			case 1	
				xBgColor="MediumBlue"
				xCtlNm="hidSum"
			case 2
				xBgColor="MidnightBlue"
				xCtlNm="hidAvg"
				xFlg=true
			case else
				xBgColor=ORDER_TABLE_TITLE
				xCtlNm="hidNormal"
			end select
%>
		<td align="left" bgcolor="<% = xBgColor %>" nowrap>
			<font color="white"><%=apstrKoumoku(0,xIdx+1)%></font></td>
		<td align="center" bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
			<input type="checkbox" value="<%=apstrKoumoku(1,xIdx+1)%>" name="chkKoumoku" checked>
				<input type="hidden" name="<%=xCtlNm%>" value="<%=apstrKoumoku(1,xIdx+1)%>">
			</td></tr>
<%		else	%>
		<td align="left" bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap colspan="2">&nbsp;</td></tr>
<%		end if	%>
<%	next	%>
	</table>
	<table ALIGN="center" WIDTH="350px">
	<tr height="20px">
		<td align="center" WIDTH="10%" bgcolor="MediumBlue" nowrap>&nbsp;</td>
		<td align="left" WIDTH="*" nowrap>集計項目</td>
<%	if xFlg=true then%>
		<td align="center" WIDTH="10%" bgcolor="MidnightBlue" nowrap>&nbsp;</td>
		<td align="left" WIDTH="60%" nowrap>
			<input type="radio" name="rdoAvg" value="0" checked>集計無
<!--			<input type="radio" name="rdoAvg" value="1">平均-->
			<input type="radio" name="rdoAvg" value="2">最高値
			<input type="radio" name="rdoAvg" value="3">最安値</td>
<%	end if	%>
	</tr>		
	</table>
		ダウンロードファイル名：<input type="text" name="txtDLName" value="<%=xName%>" maxlength="30">

	<br>
	<input type="hidden" name="hidPhase" value="1">

	<input type="hidden" name="hidFromTaisyo" value="<%=request("hidFromTaisyo")%>">
	<input type="hidden" name="hidToTaisyo" value="<%=request("hidToTaisyo")%>">
	<input type="hidden" name="selMBunrui1" value="<%=request("selMBunrui1")%>">
	<input type="hidden" name="selMBunrui2" value="<%=request("selMBunrui2")%>">
	<input type="hidden" name="selChiku" value="<%=request("selChiku")%>">
	<input type="hidden" name="selGyotai" value="<%=request("selGyotai")%>">
	<input type="hidden" name="selTenpo" value="<%=request("selTenpo")%>">
	<input type="hidden" name="selBumon" value="<%=request("selBumon")%>">
	<input type="hidden" name="selShiire" value="<%=request("selShiire")%>">
	<input type="hidden" name="selKamoku" value="<%=request("selKamoku")%>">
	<input type="hidden" name="selDBunrui" value="<%=request("selDBunrui")%>">
	<input type="hidden" name="txtMenuFrom" value="<%=request("txtMenuFrom")%>">
	<input type="hidden" name="txtMenuTo" value="<%=request("txtMenuTo")%>">
	<input type="hidden" name="txtMenuNm" value="<%=request("txtMenuNm")%>">
	<input type="hidden" name="txtSyokuFrom" value="<%=request("txtSyokuFrom")%>">
	<input type="hidden" name="txtSyokuTo" value="<%=request("txtSyokuTo")%>">
	<input type="hidden" name="txtSyokuNm" value="<%=request("txtSyokuNm")%>">
	<input type="hidden" name="txtBSyokuFrom" value="<%=request("txtBSyokuFrom")%>">
	<input type="hidden" name="txtBSyokuTo" value="<%=request("txtBSyokuTo")%>">
	<input type="hidden" name="txtBSyokuNm" value="<%=request("txtBSyokuNm")%>">
	<input type="hidden" name="hidFromMenuF" value="<%=request("hidFromMenuF")%>">
	<input type="hidden" name="hidToMenuF" value="<%=request("hidToMenuF")%>">
	<input type="hidden" name="hidFromMenuT" value="<%=request("hidFromMenuT")%>">
	<input type="hidden" name="hidToMenuT" value="<%=request("hidFromMenuT")%>">
	<input type="hidden" name="txtOrder" value="<%=request("txtOrder")%>">
	<input type="button" value="全選択" name="btnChecked_All" style="WIDTH: 75px" onclick="ajAllChk(true);">&nbsp;
	<input type="button" value="選択解除" name="btnChecked_None" style="WIDTH: 75px" onclick="ajAllChk(false);">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
	<input type="button" name="btnDL" value="ダウンロード" style="width:100px" onclick="ajSubmit();">
	</center>
	</form>
	
</body>
</html>
<%
end sub
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML(pErr) 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: pErr :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/01 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg  'エラーメッセージ
	
	'エラー分別
	select case cint(pErr)
	case 1
		xMsg = "DLできる項目がありませんでした"
	case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
%>
<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = xMsg %><strong></font>
	</td></tr>
	</table>
	</center>

</body>
</html>
	
<%
end sub
%>
