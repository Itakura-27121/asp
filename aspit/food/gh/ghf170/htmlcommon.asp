<%
'************************************************************************
'*  ファイル名  : htmlcommon.asp
'*  備考        : 新規作成時点でリビジョン記載が無かったため途中から記載している
'*  更新履歴    : Rev 22.5.11 【保守対応】V2A9-374_卸在庫の画面遷移について(help-7811)  by 川上
'************************************************************************
Sub asDispCommHTML()
Dim apstrColor		'行色
Dim xRow			'行ｲﾝﾃﾞｯｸｽ
Dim xNextTab		'ｴﾝﾀｰ押下時の移動先
'' add-sta 2005/11/29 by Abe
Dim agstrDispOrder(25)
Dim xIdx
'' add-end 2005/11/29 by Abe
'' add-sta 2007/06/26
Dim aplngSyokunmPx
Dim aplngSuPx
Dim aplngSumisuPx
Dim aplngHachutaniPx
Dim aplngIrisuPx
Dim aplngNouhinPx
Dim aplngTankaPx
Dim aplngKingakuPx
Dim aplngTotalPx
'' add-end 2007/06/26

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

'' add-sta 2005/11/29 by Abe
	' 表示順番を取得
	For xIdx = 0 To 25
		agstrDispOrder(xIdx) = -1
	Next

	' 食材名称
	agstrDispOrder(Request("hidDispOrder0")) = CON_SYOKUNM
	' 発注量
	agstrDispOrder(Request("hidDispOrder4")) = CON_SU
	' 発注数量
	agstrDispOrder(Request("hidDispOrder5")) = CON_SUMISU
	' 発注単位
	agstrDispOrder(Request("hidDispOrder6")) = CON_HACHUTANI
	' 入数
	agstrDispOrder(Request("hidDispOrder7")) = CON_IRISU
	' 納品日
	agstrDispOrder(Request("hidDispOrder8")) = CON_NOUHIN
	' 単位
	agstrDispOrder(Request("hidDispOrder16")) = CON_TANKA
	' 金額
	agstrDispOrder(Request("hidDispOrder17")) = CON_KINGAKU
'' add-end 2005/11/29 by Abe

'' add-sta 2007/06/26
	' 表示対象に選ばれている項目から横幅のピクセル数を求める
	aplngTotalPx = 0
	aplngSuPx = 0
	aplngSyokunmPx = 0
	aplngSuPx = 0
	aplngSumisuPx = 0
	aplngHachutaniPx = 0
	aplngIrisuPx = 0
	aplngNouhinPx = 0
	aplngTankaPx = 0
	aplngKingakuPx = 0

	For xIdx = 0 To 23
		Select Case agstrDispOrder(xIdx)
			Case CON_SYOKUNM
				aplngSyokunmPx = 292
				aplngTotalPx = aplngTotalPx + aplngSyokunmPx
			Case CON_SU
				aplngSuPx=67
				aplngTotalPx = aplngTotalPx + aplngSuPx
			Case CON_SUMISU
				aplngSumisuPx = 55
				aplngTotalPx = aplngTotalPx + aplngSumisuPx
			Case CON_HACHUTANI
				aplngHachutaniPx = 55
				aplngTotalPx = aplngTotalPx + aplngHachutaniPx
			Case CON_TANKA
				aplngTankaPx = 55
				aplngTotalPx = aplngTotalPx + aplngTankaPx
			Case CON_IRISU
				aplngIrisuPx = 46
				aplngTotalPx = aplngTotalPx + aplngIrisuPx
			Case CON_NOUHIN
				aplngNouhinPx = 46
				aplngTotalPx = aplngTotalPx + aplngNouhinPx
			Case CON_KINGAKU
				aplngKingakuPx = 60
				aplngTotalPx = aplngTotalPx + aplngKingakuPx
		End Select
	Next
	' 求められた横幅から各項目毎の表示幅(％指定)を計算
	' 食材名
''	aplngSyokunmPx = CInt(292 / aplngTotalPx * 100)
	' 発注数量
	aplngSuPx = CInt(aplngSuPx / aplngTotalPx * 100)
	' 発注済量、発注単位、単価
	aplngSumisuPx = CInt(aplngSumisuPx / aplngTotalPx * 100)
	aplngHachutaniPx = CInt(aplngHachutaniPx / aplngTotalPx * 100)
	aplngTankaPx = CInt(aplngTankaPx / aplngTotalPx * 100)
	' 入数、納品日
	aplngIrisuPx = CInt(aplngIrisuPx / aplngTotalPx * 100)
	aplngNouhinPx = CInt(aplngNouhinPx / aplngTotalPx * 100)
	' 金額
	aplngKingakuPx = CInt(aplngKingakuPx / aplngTotalPx * 100)
	' トータル100％になるように足りない分を食材名に足す
	aplngSyokunmPx = 100 - (aplngSuPx + aplngSumisuPx + aplngHachutaniPx + aplngTankaPx + aplngIrisuPx + aplngNouhinPx + aplngKingakuPx)

'' Response.Write "[" & aplngSyokunmPx & "]<br>"
'' Response.Write "[" & aplngSuPx & "]<br>"
'' Response.Write "[" & aplngSumisuPx & "]<br>"
'' Response.Write "[" & aplngHachutaniPx & "]<br>"
'' Response.Write "[" & aplngTankaPx & "]<br>"
'' Response.Write "[" & aplngIrisuPx & "]<br>"
'' Response.Write "[" & aplngNouhinPx & "]<br>"
'' Response.Write "[" & aplngKingakuPx & "]<br>"
'' add-end 2007/06/26

	if cint(agDispSize)=0 then
%>	<tr height="20px" valign="top"><td colspan="4">
<%	else
%>	<div id="Layer_Bottom" style="position:absolute; width:100%; height:100%; overflow: auto;z-index:1; top: 0px; left:3px;">
	<table BORDER="0"><TR height="24px"><td></td></tr></table>
<%	end if
%>
	<table style="margin: auto;" BORDER="1" width="<%=aplngTotalPx%>px" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" 
	 bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = ORDER_TABLE_TITLE %>" height="18px" >
<%	For xIdx = 0 To 23 %>
<%		Select Case agstrDispOrder(xIdx) %>
<%			Case CON_SYOKUNM %>
		<td width="<%=aplngSyokunmPx%>%" nowrap align=center>
			<font color="white">食材名&nbsp;【規格】</font></td>
<%			Case CON_SU %>
		<td width="<%=aplngSuPx%>%" nowrap align=center>
			<font color="white">発注量</font></td>
<%			Case CON_SUMISU %>
		<td width="<%=aplngSumisuPx%>%" nowrap align=center>
			<font color="white">発注済量</font></td>
<%			Case CON_HACHUTANI %>
		<td width="<%=aplngHachutaniPx%>%" nowrap align=center>
			<font color="white">発注単位</font></td>
<%			Case CON_IRISU %>
		<td width="<%=aplngIrisuPx%>%" nowrap align=center>
			<font color="white">入数</font></td>
<%			Case CON_NOUHIN %>
		<td width="<%=aplngNouhinPx%>%" nowrap align=center>
			<font color="white">納品日</font></td>
<%			Case CON_TANKA %>
		<td width="<%=aplngTankaPx%>%" nowrap align=center>
			<font color="white">単価</font></td>
<%			Case CON_KINGAKU %>
		<td width="<%=aplngKingakuPx%>%" nowrap align=center>
			<font color="white">金額</font></td>
<%		End Select %>
<%	Next %>
	</tr></table>
<%	if cint(agDispSize)=0 then
%>
	</td></tr></table></div>
	<div id="Layer_Bottom" style="position:absolute; width:100%; height:100%; overflow: auto;z-index:1; top: 0px; left:3px;">
	<table BORDER="0"><TR height="46px"><td></td></tr></table>
<%	end if	%>
	<table style="margin: auto;" BORDER="1" width="<%=aplngTotalPx%>px" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" 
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
<%	For xIdx = 0 To 23 %>
<%		Select Case agstrDispOrder(xIdx) %>
<%			Case CON_SYOKUNM %>
		<!-- 食材名 -->
		<td width="<%=aplngSyokunmPx%>%">
<%		if agstrHyojiTbl(CON_KIKAKUNM,xRow) = "" or Isnull(agstrHyojiTbl(CON_KIKAKUNM,xRow)) then%>
		<%=cfSetSpace(agstrHyojiTbl(CON_SYOKUNM,xRow))%></td>
<%		else	%>
		<%=agstrHyojiTbl(CON_SYOKUNM,xRow) & "【" & agstrHyojiTbl(CON_KIKAKUNM,xRow) & "】"%></td>
<%		end if
		if Request("hidMenuHyoji") = "1" then%>
		<td align=right NOWRAP><%=cfSetSpace(agstrHyojiTbl(CON_MENUSU,xRow))%></td>
<%		end if %>
<%			Case CON_SU %>
<%		if cstr(agstrHyojiTbl(CON_SU,xRow)) = "0" then
		'発注量が０の時は表示しない
			agstrHyojiTbl(CON_SU,xRow) = ""
		end if	%>
		<!-- 発注量 -->
		<td NOWRAP width="<%=aplngSuPx%>%">
			<INPUT type="text" name="txtHacchuryo<% = xRow %>" style="ime-mode:disabled;HEIGHT: 18px; WIDTH: 100%;text-align:right"
			 value="<% = agstrHyojiTbl(CON_SU,xRow) %>" maxlength=9  
			 onkeyup="if(window.event.keyCode==13){<%=xNextTab%>}" onchange="parent.fraTitle.frmKensaku.hidUpdFlg.value=1;"
			 onFocus="this.select();
			window.status='ｺｰﾄﾞ：<%=agstrHyojiTbl(CON_SYOKUCD,xRow)%>, 分類名：<%=agstrHyojiTbl(CON_DAINM,xRow)%>, 仕入先名：<%=agstrHyojiTbl(CON_SHIIRENM,xRow)%>';"
<%			If CInt(Request("hidDispOrder17")) <> 25 Then %>
			 onblur="document.frmKoushin.hidKingaku<% = xRow %>.value=ajDispMoney(<%=agstrHyojiTbl(3,xRow)%>,<%=agstrHyojiTbl(2,xRow)%>,<%=agstrHyojiTbl(7,xRow)%>,txtHacchuryo<%=xRow%>,divKingaku<%=xRow%>);"
<%			Else %>
			 onblur="document.frmKoushin.hidKingaku<% = xRow %>.value=KingakuKeisan(<%=agstrHyojiTbl(3,xRow)%>,<%=agstrHyojiTbl(2,xRow)%>,<%=agstrHyojiTbl(7,xRow)%>,txtHacchuryo<%=xRow%>);"
<%			End If %>
			></INPUT>
			<input type="hidden" name="hidSyokuzaiCd<%=xRow%>" value="<%=agstrHyojiTbl(CON_SYOKUCD,xRow) %>">
			<input type="hidden" name="hidNouhinbi<%=xRow%>" value="<%=agstrHyojiTbl(CON_NOUHIN,xRow) %>">
			<input type="hidden" name="hidKingaku<%=xRow%>" value="<%=agstrHyojiTbl(CON_KINGAKU,xRow) %>"></td>
<%		if cstr(agstrHyojiTbl(CON_SUMISU,xRow)) = "0" then
		'発注済量が０の時は表示しない
			agstrHyojiTbl(CON_SUMISU,xRow) = ""
		end if		%>
<%			Case CON_SUMISU %>
		<!-- 発注済量 -->
		<td align=right NOWRAP width="<%=aplngSumisuPx%>%"><% = cfSetSpace(agstrHyojiTbl(CON_SUMISU,xRow)) %></td>
<%			Case CON_HACHUTANI %>
		<!-- 発注単位 -->
		<td align=center NOWRAP width="<%=aplngHachutaniPx%>%"><% = cfSetSpace(agstrHyojiTbl(CON_HACHUTANI,xRow)) %></td>
<%			Case CON_IRISU %>
		<!-- 入数 -->
		<td align=right NOWRAP width="<%=aplngIrisuPx%>%"><% = cfSetSpace(agstrHyojiTbl(CON_IRISU,xRow)) %></td>
<%			Case CON_NOUHIN %>
		<!-- 納品日 -->
		<td NOWRAP width="<%=aplngNouhinPx%>%"><% = cfSetSpace(right(agstrHyojiTbl(CON_NOUHIN,xRow),5)) %></td>
<%			Case CON_TANKA %>
		<!-- 単価 -->
		<td align=right NOWRAP width="<%=aplngTankaPx%>%"><% = cfSetSpace(agstrHyojiTbl(CON_TANKA,xRow)) %></td>
<%			Case CON_KINGAKU %>
		<!-- 金額 -->
		<td align=right NOWRAP width="<%=aplngKingakuPx%>%" id=divKingaku<%=xRow%>><% = cfSetSpace(agstrHyojiTbl(CON_KINGAKU,xRow)) %></td>
<%		End Select %>
<%	Next %>
		</tr>
<%	next %>
	</table></TD></TR></TABLE></div>
	<!--基本検索条件-->
	<input type="hidden" name="selTenpo" value="<% = aglngTenpoCd %>">
	<input type="hidden" name="selBumon" value="<% = aglngBumonCd %>">
	<input type="hidden" name="hidBaseDay" value="<% = agstrBaseDay %>">
	<input type="hidden" name="rdoDate" value="<% = Request("rdoDate") %>">
	<input type="hidden" name="selKamoku" value="<%=aglngKamokuCd%>">
	<input type="hidden" name="hidrdoDate" value="<%=agDispPhase%>">
	<!--絞込条件-->
	<input type="hidden" name="selHBunrui" value="<% = agstrHBunruiCd %>">
	<input type="hidden" name="selShiiresaki" value="<% = Request("selShiiresaki") %>">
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
<!-- add-sta 2005/11/30 by Abe -->
<%	For xIdx = 0 To 23	%>
	<input type="hidden" name="hidDispOrder<%=xIdx%>" value="<%= Request("hidDispOrder" & xIdx) %>">
<%	Next %>
<!-- add-end 2005/11/30 by Abe -->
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
		if (parent.fraList.document.frmKoushin.elements['txtHacchuryo'+idx].value<0){
			alert("発注量はマイナス入力できません");
			parent.fraList.document.frmKoushin.elements['txtHacchuryo'+idx].focus();
			return false;
		}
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
function ajDispMoney(xZumiRyo,xIrisu,xTanka,xHacchuRyo,xDiv)
{
	var jMoney;
	jMoney=KingakuKeisan(xZumiRyo,xIrisu,xTanka,xHacchuRyo,xDiv);
	return jMoney;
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
//			xDiv.innerText = "0";
			return ("0");
		}
		if (xValue.charAt(i)=="."){
			xDotChk = xDotChk + 1;
		}
		if (xDotChk==2){
//			xDiv.innerText = "0";
			return ("0");
		}
	}
	if (xFugou=="-"){
		xValue = xFugou + xValue;
	}else{
		xValue = xValue;
	}
	
	if (xIrisu==""){
//		xDiv.innerText = "0";
		return ("0");}
	if (xTanka==""){
//		xDiv.innerText = "0";
		return ("0");}
	
	xFugou = csRoundNumber(xIrisu * xTanka * xValue + xIrisu * xTanka * xZumiRyo,1,1)
<%	If CInt(Request("hidDispOrder17")) <> 25 Then %>
	xDiv.innerText = xFugou;
<%	End If %>
//	xFugou = csRoundNumber(xIrisu * xTanka * xValue ,1,1)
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
