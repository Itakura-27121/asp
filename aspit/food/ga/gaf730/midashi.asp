<%@ Language=VBScript %>
<% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
</HEAD>
<%

%>
<body onload="afSetSum();">
<form action="midashi.asp" method="post" name="frmMidashi" target="fraMidashi" onsubmit="return false">
<br>
<table ALIGN="center" VALIGN="bottom" WIDTH="*" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td width="80px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">売上分類ｺｰﾄﾞ</font></td>
		<td width="280px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">売上分類名</font></td>
		<td width="60px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">客数</font></td>
		<td width="80px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">売上金額</font></td>
		<td width="80px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">客単価</font></td>
	</tr>
	<tr>
		<td width="360px" align="right" bgcolor="<% = SELL_TABLE_TITLE %>" colspan = "2" nowrap><font color="white">売上日報</font></td>
		<td width="60px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap><%=cfKanmaformat(Request("hidKyakusu"))%></td>
		<td width="80px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap><%=cfKanmaformat(Request("hidUKingaku"))%></td>
		<td width="80px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap><%=cfKanmaformat(Request("hidTanka"))%></td>
	</tr>
	<tr>
		<td width="360px" align="right" bgcolor="<% = SELL_TABLE_TITLE %>" colspan = "2" nowrap><font color="white">合計</font></td>
		<td width="60px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap><label id="lblKyakusuSum"></label></td>
		<td width="80px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap><label id="lblUKingakuSum"></label></td>
		<td width="80px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap><label id="lblMTanka"></label></td>
	</tr>
</table>
</form>
</body>
<%
'************************************************************************
'**                            JavaScript							   **
'************************************************************************	
%>

<script Language="JavaScript">
<!--

//売上分類合計(客数/売上金額)・客単価計算
function afSetSum(){
	var xIdx;
	var xKyakusuSum;
	var xUKingakuSum;
	var xKyakusu;
	var xUKingaku;
	var x0Flg = 0;
	
	if (parent.fraMeisai.frmMeisai.hidRowCnt.value==1){
		x0Flg = 1;
	}else{
		x0Flg = 0;
	}

	//売上分類合計計算
	xKyakusuSum = 0;
	xUKingakuSum = 0;
	for (xIdx=0; xIdx< <%= Request("hidRowCnt") %>; xIdx++){
		if (x0Flg==0){
			xKyakusu = parent.fraMeisai.frmMeisai.elements['txtKyakusu'][xIdx].value;
			xUKingaku = parent.fraMeisai.frmMeisai.elements['txtUKingaku'][xIdx].value;
		}else{
			xKyakusu = parent.fraMeisai.frmMeisai.elements['txtKyakusu'].value;
			xUKingaku = parent.fraMeisai.frmMeisai.elements['txtUKingaku'].value;
		}

		if (xKyakusu != 0){
			xKyakusuSum = xKyakusuSum + cfChgStrToNum(xKyakusu);
		}
		if (xUKingaku != 0){
			xUKingakuSum = xUKingakuSum + cfChgStrToNum(xUKingaku);
		}
	}
	//客単価計算
	lblKyakusuSum.innerText = cfChgNumToStr(xKyakusuSum);
	lblUKingakuSum.innerText = cfChgNumToStr(xUKingakuSum);
	if (xKyakusuSum != 0 && xKyakusuSum != 0){ 
		lblMTanka.innerText = cfChgNumToStr(Math.round(xUKingakuSum/xKyakusuSum));
	}else{
		lblMTanka.innerText = 0;
	}
		
}
//-->
</script>
<%
	'JavaScript関数呼び出し
	call cfFormatNumber
%>
</HTML>
<%
function cfKanmaformat(xNum)
'************************************************************************
'*  関数名　　: function cfKanmaformat()
'*  版数　　　: 001
'*  機能概要　: カンマ編集(12桁まで)
'*  引数　　　: xNum（編集対象変数)
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16 新規作成  by M.Iiduka
'************************************************************************
Dim apintNum
Dim apintKekka
Dim apintLen
	
	apintNum = xNum
	select case len(apintNum)
	case 1,2,3
		apintKekka = apintNum
	case 6,5,4
		if clng(apintNum) < 0 and len(apintNum) = 4 then     '-対応
			apintKekka = xNum   
		else
		apintLen = len(apintNum) - 3
		apintKekka = left(apintNum,apintLen) & "," & right(apintNum,3)		
		end if		
	case 7,8,9
		if clng(apintNum) < 0 and len(apintNum) = 7 then		'-対応
			apintKekka = left(apintNum,4) & "," & right(apintNum,3)
		else
		apintLen = len(apintNum) - 6
		apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & right(apintNum,3)
		end if
	case 10,11,12
		if ccur(apintNum) < 0 and len(apintNum) = 10 then		'-対応
			apintLen = len(apintNum) - 6
			apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & right(apintNum,3)
		else
		apintLen = len(apintNum) - 9
		apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & mid(apintNum,apintLen + 4,3) & "," & right(apintNum,3)
		end if
	case 13
		if ccur(apintNum) < 0 and len(apintNum) = 13 then		'-対応
			apintLen = len(apintNum) - 12
			apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & mid(apintNum,apintLen + 4,3) & "," & right(apintNum,3)
		else
			apintLen = len(apintNum) - 12
			apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & mid(apintNum,apintLen + 4,3) & "," & mid(apintNum,apintLen + 7,3) & "," & right(apintNum,3)
		end if
	end select 
	cfKanmaformat = apintKekka
end function%>