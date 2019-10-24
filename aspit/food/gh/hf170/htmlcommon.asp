<%
Sub asDispCommHTML()
Dim apstrColor		'行色
Dim xRow			'行ｲﾝﾃﾞｯｸｽ
Dim xNextTab		'ｴﾝﾀｰ押下時の移動先

Const CON_SYOKUNM = 0		'食材名称
Const CON_KIKAKUNM = 1		'規格
Const CON_SU = 4			'発注数量
Const CON_SUMISU = 3		'発注済量
Const CON_HACHUTANI = 5		'発注単位
Const CON_IRISU = 2			'入数
Const CON_NOUHIN = 6		'納品日
Const CON_TANKA = 7			'単価
Const CON_KINGAKU = 8		'金額
Const CON_SHIIRENM = 14		'仕入先名
Const CON_DAINM = 15		'大分類名
Const CON_SYOKUCD = 16		'食材ｺｰﾄﾞ


	if cint(agDispSize)=0 then
%>	<tr height="20px" valign="top"><td colspan="4">
<%	else
%>	<div id="Layer_Bottom" style="position:absolute; width:100%; height:100%; overflow: auto;z-index:1; top: 0px; left:3px;">
	<table BORDER="0"><TR height="24px"><td></td></tr></table>
<%	end if
%>
	<table BORDER="1" width="690px" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" 
	 bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = ORDER_TABLE_TITLE %>" height="18px" >
		<td width="43%" nowrap align=center>
			<font color="white">食材名&nbsp;【規格】</font></td>
		<td width="10%" nowrap align=center>
			<font color="white">発注量</font></td>
		<td width="8%" nowrap align=center>
			<font color="white">発注済量</font></td>
		<td width="8%" nowrap align=center>
			<font color="white">発注単位</font></td>
		<td width="7%" nowrap align=center>
			<font color="white">入数</font></td>
		<td width="7%" nowrap align=center>
			<font color="white">納品日</font></td>
		<td width="8%" nowrap align=center>
			<font color="white">単価</font></td>
		<td width="9%" nowrap align=center>
			<font color="white">金額</font></td></tr></table>
<%	if cint(agDispSize)=0 then
%>
	</td></tr></table></div>
	<div id="Layer_Bottom" style="position:absolute; width:100%; height:100%; overflow: auto;z-index:1; top: 0px; left:3px;">
	<table BORDER="0"><TR height="46px"><td></td></tr></table>
<%	end if	%>
	<table BORDER="1" width="690px" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" 
	 bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">

<%	'明細データ表示
	for xRow=0 to ubound(agstrHyojiTbl,2)
		if xRow mod 2 = 0 then
			apstrColor = ORDER_TABLE_FIELD		'偶数行
		else
			apstrColor = PURCHASE_TABLE_SYUKKA	'奇数行
		end if
		if xRow=ubound(agstrHyojiTbl,2) then
			select case agstrHyojiResult
			case BUTTON_NONE
			'ボタン無し
				xNextTab="frmKoushin.txtHacchuryo0.focus();"
			case BUTTON_NEXT
			'次へボタン
				xNextTab="frmKoushin.btnNext.focus();"
			case BUTTON_BACK
			'前へボタン
				xNextTab="frmKoushin.btnBack.focus();"
			case BUTTON_BOTH
			'両ボタン
				xNextTab="frmKoushin.btnNext.focus();"
			end select
		else
			xNextTab="frmKoushin.txtHacchuryo" & xRow+1 & ".focus();"
		end if
%>
	<tr bgcolor="<%=apstrColor%>" height="12px" onclick="window.status='ｺｰﾄﾞ：<%=agstrHyojiTbl(CON_SYOKUCD,xRow)%>, 分類名：<%=agstrHyojiTbl(CON_DAINM,xRow)%>, 仕入先名：<%=agstrHyojiTbl(CON_SHIIRENM,xRow)%>';">
		<td width="43%">
<%		if agstrHyojiTbl(CON_KIKAKUNM,xRow) = "" or Isnull(agstrHyojiTbl(CON_KIKAKUNM,xRow)) then%>
		<%=cfSetSpace(agstrHyojiTbl(CON_SYOKUNM,xRow))%></td>
<%		else	%>
		<%=agstrHyojiTbl(CON_SYOKUNM,xRow) & "【" & agstrHyojiTbl(CON_KIKAKUNM,xRow) & "】"%></td>
<%		end if
		if Request("hidMenuHyoji") = "1" then%>
		<td align=right NOWRAP><%=cfSetSpace(agstrHyojiTbl(CON_MENUSU,xRow))%></td>
<%		end if
		if cstr(agstrHyojiTbl(CON_SU,xRow)) = "0" then
		'発注量が０の時は表示しない
			agstrHyojiTbl(CON_SU,xRow) = ""
		end if	%>
		<td NOWRAP width="10%">
			<INPUT type="text" name="txtHacchuryo<% = xRow %>" style="ime-mode:disabled;HEIGHT: 18px; WIDTH: 100%;text-align:right"
			 value="<% = agstrHyojiTbl(CON_SU,xRow) %>" maxlength=9  
			 onkeyup="if(window.event.keyCode==13){<%=xNextTab%>}" onchange="parent.fraTitle.frmKensaku.hidUpdFlg.value=1;"
			 onFocus="this.select();
		              window.status='ｺｰﾄﾞ：<%=agstrHyojiTbl(CON_SYOKUCD,xRow)%>, 分類名：<%=agstrHyojiTbl(CON_DAINM,xRow)%>, 仕入先名：<%=agstrHyojiTbl(CON_SHIIRENM,xRow)%>';"
			 onblur="document.frmKoushin.hidKingaku<% = xRow %>.value=KingakuKeisan(<%=agstrHyojiTbl(3,xRow)%>,<%=agstrHyojiTbl(2,xRow)%>,<%=agstrHyojiTbl(7,xRow)%>,txtHacchuryo<%=xRow%>,divKingaku<%=xRow%>);"></INPUT></td>
<%		if cstr(agstrHyojiTbl(CON_SUMISU,xRow)) = "0" then
		'発注済量が０の時は表示しない
			agstrHyojiTbl(CON_SUMISU,xRow) = ""
		end if		%>
		<td align=right NOWRAP width="8%"><% = cfSetSpace(agstrHyojiTbl(CON_SUMISU,xRow)) %></td>
		<td align=center NOWRAP width="8%"><% = cfSetSpace(agstrHyojiTbl(CON_HACHUTANI,xRow)) %></td>
		<td align=right NOWRAP width="7%"><% = cfSetSpace(agstrHyojiTbl(CON_IRISU,xRow)) %></td>
		<td NOWRAP width="7%"><% = cfSetSpace(right(agstrHyojiTbl(CON_NOUHIN,xRow),5)) %>
			<input type="hidden" name="hidSyokuzaiCd<%=xRow%>" value="<%=agstrHyojiTbl(CON_SYOKUCD,xRow) %>">
			<input type="hidden" name="hidNouhinbi<%=xRow%>" value="<%=agstrHyojiTbl(CON_NOUHIN,xRow) %>">
			<input type="hidden" name="hidKingaku<%=xRow%>" value="<%=agstrHyojiTbl(CON_KINGAKU,xRow) %>"></td>
		<td align=right NOWRAP width="8%"><% = cfSetSpace(agstrHyojiTbl(CON_TANKA,xRow)) %></td>
		<td align=right NOWRAP width="9%" id=divKingaku<%=xRow%>><% = cfSetSpace(agstrHyojiTbl(CON_KINGAKU,xRow)) %></td></tr>
<%	next
	%></table></TD></TR></TABLE></div>
	<!--基本検索条件-->
	<input type="hidden" name="selTenpo" value="<% = aglngTenpoCd %>">
	<input type="hidden" name="selBumon" value="<% = aglngBumonCd %>">
	<input type="hidden" name="hidBaseDay" value="<% = agstrBaseDay %>">
	<input type="hidden" name="rdoDate" value="<% = Request("rdoDate") %>">
	<!--絞込条件-->
	<input type="hidden" name="selHBunrui" value="<% = agstrHBunruiCd %>">
	<input type="hidden" name="selShiiresaki" value="<% = aglngShiireCd %>">
	<input type="hidden" name="selDaibunrui" value="<% = aglngDaibunruiCd %>">
	<input type="hidden" name="selKensu" value="<%=request("selKensu")%>">
	<input type="hidden" name="rdoSort" value="<%=Request("rdoSort")%>">
	<input type="hidden" name="txtSyokuzaiNm" value="<%=agstrSyokzaiNm%>">
	<input type="hidden" name="txtFromCd" value="<%=agFromCd%>">
	<input type="hidden" name="txtToCd" value="<%=agToCd%>">

	<input type="hidden" name="hidKensu" value="<% = xRow %>">
	<input type="hidden" name="hidRecNum" value="<% = aglngRecNum %>">
	<input type="hidden" name="hidChkTime" value="<% = agstrChkTime %>">
	<input type="hidden" name="hidWkTime" value="<% = agstrWkTime %>">
	<input type="hidden" name="hidZumiKensaku" value="<% = Request("hidZumiKensaku") %>">
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="chkSize" value="<% = agDispSize %>">
	</form>
</body>

<script Language="JavaScript">
<!--
//更新前チェック
function ChkKoushin()
{	
	var idx;
	for (idx=0; idx<<% = xRow %>; idx++){
		<% csIsNumeric2 "parent.fraList.document.frmKoushin.elements['txtHacchuryo'+idx]","7","1" %>
		//金額桁チェック
		if (parent.fraList.document.frmKoushin.elements['hidKingaku'+idx].value > 9999999){
			alert("金額桁数が制限を超えています");
			parent.fraList.document.frmKoushin.elements['txtHacchuryo'+idx].focus();
			return false;
		}
	}
	frmKoushin.action="meisai.asp";
	return true;
	parent.fraTitle.HacchuHyoji.innerHTML ='';
}
//金額計算
function KingakuKeisan(xZumiRyo,xIrisu,xTanka,xHacchuRyo,xDiv)
{
	var xValue=xHacchuRyo.value;
	var xFugou;
	var xDotChk=0;
	
	if(xValue == ""){xValue="0";}
	<%'半角全角スペースを削除%>
	while(xValue.search("[ 　]")!=-1){
		xValue=xValue.replace(" ", "").replace("　", "");
	}
	<%'先頭に符号があるなら一時退避させる%>
	if (xValue.charAt(0)=="+"||xValue.charAt(0)=="-"){
		xFugou = xValue.charAt(0);
		xValue = xValue.slice(1,99);
	}
	<%'先頭が"."なら0を先頭に加える%>
	if (xValue.charAt(0)=="."){
		xValue = "0" + xValue;
	}
	
	for (i=0; i<xValue.length; i++){
		if ("0123456789.".indexOf(xValue.charAt(i),0) < 0){
			xDiv.innerText = "0";
			return ("0");
		}
		if (xValue.charAt(i)=="."){
			xDotChk = xDotChk + 1;
		}
		if (xDotChk==2){
			xDiv.innerText = "0";
			return ("0");
		}
	}
	if (xFugou=="-"){
		xValue = xFugou + xValue;
	}else{
		xValue = xValue;
	}
	
	if (xIrisu==""){
		xDiv.innerText = "0";
		return ("0");}
	if (xTanka==""){
		xDiv.innerText = "0";
		return ("0");}
	
	xFugou = csRoundNumber(xIrisu * xTanka * xValue + xIrisu * xTanka * xZumiRyo,1,1)
	xDiv.innerText = xFugou;
	return (xFugou);
}
function setWkTime(){
	if (document.frmKoushin.hidWkTime.value!="")
	{parent.fraKensaku.document.frmKensaku.hidWkTime.value=document.frmKoushin.hidWkTime.value;}
}
//-->
</script>
<% call csRoundNumber %>
</html>
<%	
End sub
%>