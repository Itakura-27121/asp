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
dim aglngKigyoCd
dim Yosankin
dim Jissekikin
dim Yosankyaku
dim Jissekikyaku
dim agintJyoken
dim hiritu

%>
<BODY>
<form name="frmMid">
<table ALIGN="center" VALIGN="top" WIDTH="*" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">

<% '---ins-sta 2001/11/29 by にしむら%>
	<tr>
		<td align="center" rowspan="2" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">売上日報</font></td>
		<td align="center" colspan="2" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">総売上</font></td>
		<td align="center" colspan="2" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">純売上</font></td>
		<td align="center" colspan="2" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">合計</font></td>
		<td align="center" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">組数</font></td>
		<td align="center" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">客数</font></td>
	</tr>
	<tr align="right" height="20px">
		<td colspan="2" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap><% = FormatNumber(request("hidHiSouriage"),0,,-1) %></td>
		<td colspan="2" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap><%=FormatNumber(request("hidHiJnuriage"),0,,-1)%></td>
		<td colspan="2" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap><% = FormatNumber(request("hidHiKei"),0,,-1) %></td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" nowrap><% = FormatNumber(request("hidHiKumisu"),0,,-1) %></td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" nowrap><% = FormatNumber(request("hidHiKyakusu"),0,,-1) %></td>
	</tr>
<% '---ins-end 2001/11/29 %>

	<tr>
		<td width="53px"align="center" rowspan="2"bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">時間</font></td>
		<td width="320px"align="center" colspan="4"bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">精算時間</font></td>
		<td width="320px" align="center" colspan="4"bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">オーダー時間</font></td>
	</tr>
	<tr>
		<td width="75px"align="center" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">組数</font></td>
		<td width="75px"align="center" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">客数</font></td>
		<td width="85px"align="center" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">金額</font></td>
		<td width="85px"align="center" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">客単価</font></td>
		<td width="75px"align="center" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">組数</font></td>
		<td width="75px"align="center" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">客数</font></td>
		<td width="85px"align="center" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">金額</font></td>
		<td width="85px"align="center" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">客単価</font></td>
	</tr>
	<tr>
		<td width="53px"align="center" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">合計</font></td>
		<td width="75px"bgcolor="<% = SELL_TABLE_FIELD %>" align="right" nowrap>
			<label id="midSkumi"><%=request("hidSkumi")%></label></td>
			<!--<input type=text name="midSkumi" value="<%=request("hidSkumi")%>"style="width:80px;height:20px;text-align:right"></input></td>
	-->	<td width="75px"bgcolor="<% = SELL_TABLE_FIELD %>" align="right" nowrap>
			<label id="midSkyaku"><%=request("hidSkyaku")%></label></td>
			<!--<input type=text name="midSkyaku" value="<%=request("hidSkyaku")%>" style="width:80px;height:20px;text-align:right"id=text1 name=text1></input></td>
	-->	<td width="85px"bgcolor="<% = SELL_TABLE_FIELD %>" align="right" nowrap>
			<label id="midSkin" ><%=request("hidSkin")%></label></td>
			<!--<input type=text name="midSkin" value="<%=request("hidSkin")%>" style="width:90px;height:20px;text-align:right"id=text2 name=text2></input></td>
	-->	<td width="85px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap>
			<label id="midStan">0</label></td>
		<td width="75px"bgcolor="<% = SELL_TABLE_FIELD %>" align="right" nowrap>
			<label id="midOkumi" ><%=request("hidOkumi")%></label></td>
			<!--<input type=text name="midOkumi" value="<%=request("hidOkumi")%>"style="width:80px;height:20px;text-align:right" id=text3 name=text3></input></td>
	-->	<td width="75px"bgcolor="<% = SELL_TABLE_FIELD %>" align="right" nowrap>
			<label id="midOkyaku"><%=request("hidOkyaku")%></label></td>
			<!--<input type=text name="midOkyaku" value="<%=request("hidOkyaku")%>" style="width:80px;height:20px;text-align:right"id=text4 name=text4></input></td>
	-->	<td width="85px"bgcolor="<% = SELL_TABLE_FIELD %>" align="right" nowrap>
			<label id="midOkin"><%=request("hidOkin")%></label></td>
			<!--<input type=text name="midOkin" value="<%=request("hidOkin")%>"style="width:90px;height:20px;text-align:right" id=text5 name=text5></input></td>
	-->	<td width="85px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap>
			<label id="midOtan">0</label></td>
	</tr>
</table>
</form>
</BODY>
	<script language="javascript">
	<!--
		//合計の計算
		parent.fraMeisai.afSkumi();
		parent.fraMeisai.afOkumi();
	
		parent.fraMeisai.afSkyakuTan();
		parent.fraMeisai.afOkyakuTan();
		
		
	<% call csFuncIsBlank %>
	<% call csFuncToHankaku %>
	<% call csFuncIsNumeric2 %>
	function afPluschk(xObject)
	{
		//マイナス入力チェック
		//メッセージ表示・セットフォーカス
		var xVal = xObject.value;
		if(xVal<0)
		{
			alert("0以上を入力して下さい");
			//ロックされていない場合のみセットフォーカス
			if(xObject.disabled == false){
				xObject.focus();
			}
			return false;
		}
	}
	function afCanma(xNum)
	{	
		/* カンマ編集を行う */
		var xNumeric;
		var v_point;
		var v_result = "";
		var v_offset = 0;
		
		if (xNum < 0){v_offset = 1;}		
		xNumeric = String(xNum);
		v_point = xNumeric.indexOf(".", 0);

		
		if (v_point >=0){
			v_result = xNumeric.substring(v_point, xNumeric.length);
			v_point = v_point - 1;
		} else {
			v_point = xNumeric.length - 1;
		}
			
		for (var i=v_point; i>=v_offset;){
			for (var j=0; j<3; j++){
				v_result = xNumeric.charAt(i--) + v_result;
				if (i < v_offset){break;}
			}
			if (j == 3){v_result = "," + v_result;}
		}
		xNum = v_result
	}
	-->
	</script>
</HTML>
<%
function cfKanmaformat(xNum)
'************************************************************************
'*  関数名　　: function cfKanmaformat()
'*  版数　　　: 001
'*  機能概要　: カンマ編集(9桁まで)
'*  引数　　　: xNum（編集対象変数)
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: 2001/09/19 Ver 001 版数を001とする  by 宮城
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
	end select 
	cfKanmaformat = apintKekka
end function%>