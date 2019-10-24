<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　    : 2008/04/22 Rev 8.4.22 新規作成  by 大庭
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=SELL_STYLESHEET%>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//-->
</script>

</head>

<%
Dim aplngKigyoCd				'企業CD
Dim apintTenpoCd				'店舗CD

Dim apstrTounenFr				'期間開始月
Dim apstrTounenTo				'期間終了月

Dim apstrDataTbl()				'データ格納配列
Dim apintDataCnt				'データ件数

Const COL_TUKI      = 0
Const COL_NENGETSU  = 1
Const COL_BUSYOCD   = 2
Const COL_TOU_SYAIN = 3
Const COL_TOU_PA    = 4
Const COL_ZEN_SYAIN = 5
Const COL_ZEN_PA    = 6

Dim apstrBusyoTbl()				'部署格納配列
Dim apintBusyoCnt				'部署件数

Const COLB_BUSYOCD = 0
Const COLB_BUSYONM = 1

Dim apintRowCnt					'画面上表示件数
 
	'メイン
	call asMain
	

sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/04/22 Rev 8.4.22 新規作成  by 大庭
'************************************************************************
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	aplngKigyoCd = Session("wk_ComCD")
	apintTenpoCd = Request("selTenpo")
	
	'データベース接続
	if not cfConnectDatabase() then exit sub
	
	select case Request("hidPhase")
	case "0"
	
	'①画面表示
	
		'対象期間取得
		
		'・当年期間To
		if Request("hidKessanM") = 12 or cint(Request("hidNendoFlg")) = 1 then 
			apstrTounenTo = format(cint(request("selYear")) & "/" & Request("hidKessanM"),"yyyy/mm")
		else
			apstrTounenTo = format(cint(request("selYear")) + 1  & "/" & Request("hidKessanM"),"yyyy/mm")
		end if
	
		'・当年期間From
		apstrTounenFr = format(dateadd("m",-11,apstrTounenTo),"yyyy/mm")
	
		
		'対象データ取得
		if not afGetData() then exit sub	
	
		'部署データ取得
		if not afGetBusyo() then exit sub
		
		'HTML作成
		call asEditHtml()
		
	case else
	
	'②登録・更新処理
		if afDBKoushin = true then
			call asDisplayMsg(SQL_SUCCESS)
		end if
	end select
	
	'データベース切断
	call cfCloseDatabase

End sub
%>


<%
function afGetData()
'************************************************************************
'*  関数名　　: afGetData() 
'*  版数　　　: 001
'*  機能概要　: 対象データ取得
'*  引数　　　: 
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/04/22 Rev 8.4.22 新規作成  by 大庭
'************************************************************************
Dim xSql

afGetData = false

	xSql = "select 月,年月,部署CD,sum(当年社員予算),sum(当年PA予算),"
	xSql = xSql & "sum(前年社員予算),sum(前年PA予算) "
	xSql = xSql & "from("

    '当年
	xSql = xSql & "select right(年月,2) as 月,年月,部署CD,"
	xSql = xSql & "社員予算 as 当年社員予算,PA予算 as 当年PA予算,"
	xSql = xSql & "0 as 前年社員予算,0 as 前年PA予算 "
	xSql = xSql & "from A_月別予算人件費F "
	xSql = xSql & "where 企業CD=" & aplngKigyoCd
	xSql = xSql & "  and 店舗CD=" & apintTenpoCd
	xSql = xSql & "  and 年月 between '" & apstrTounenFr & "' and '" & apstrTounenTo & "'"
	
	if cint(Request("hidBusyoCnt")) > 0 then  '部署CD登録有
		if InStr(Request("selBusyo"),"NOSELECT") = 0 then	'選択無し以外
			xSql = xSql & "  and 部署CD in (" & Request("selBusyo") & ") "
		else
			xSql = xSql & "  and 部署CD <> 0 "
		end if 
	else								      '部署CD登録無し
		xSql = xSql & "  and 部署CD = 0 "
	end if
	
	xSql = xSql & "union "
	
	'前年
	xSql = xSql & "select right(年月,2) as 月,"
	xSql = xSql & "convert(varchar,convert(numeric,left(年月,4))+1) +'/'+right(年月,2) as 年月,"
	xSql = xSql & "部署CD,0 as 当年社員予算,0 as 当年PA予算,"
	xSql = xSql & "社員予算 as 前年社員予算,PA予算 as 前年PA予算 "
	xSql = xSql & "from A_月別予算人件費F "
	xSql = xSql & "where 企業CD=" & aplngKigyoCd
	xSql = xSql & "  and 店舗CD=" & apintTenpoCd
	xSql = xSql & "  and 年月 between '" & format(dateadd("yyyy",-1,apstrTounenFr),"yyyy/mm") & "' "
	xSql = xSql & "				  and '" & format(dateadd("yyyy",-1,apstrTounenTo),"yyyy/mm") & "'"
	
	if cint(Request("hidBusyoCnt")) > 0 then  '部署CD登録有
		if InStr(Request("selBusyo"),"NOSELECT") = 0 then	'選択無し以外
			xSql = xSql & "  and 部署CD in (" & Request("selBusyo") & ") "
		else
			xSql = xSql & "  and 部署CD <> 0 "
		end if 
	else								      '部署CD登録無し
		xSql = xSql & "  and 部署CD = 0 "
	end if
	
	xSql = xSql & ") WK "
	xSql = xSql & "group by 月,年月,部署CD "
	xSql = xSql & "order by 年月,部署CD"

	Select Case cfMkArraySearchData(xSql,apintDataCnt,apstrDataTbl,false)

	case SQL_NG
		call csOutputLogTxt(err.number, "afGetData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","taf720")	
		call asDisplayMsg(SQL_NG)
		exit function
		
	end select


afGetData = true

end function
%>


<%
function afGetBusyo()
'************************************************************************
'*  関数名　　: afGetBusyo() 
'*  版数　　　: 001
'*  機能概要　: 部署データ取得
'*  引数　　　: 
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/04/22 Rev 8.4.22 新規作成  by 大庭
'************************************************************************
Dim xSql

afGetBusyo = false

	'部署CD登録有り
	if cint(Request("hidBusyoCnt")) > 0 then

		xSql = "select 部署CD,部署名称 from M_部署 "
		xSql = xSql & "where 企業CD=" & aplngKigyoCd	
		if InStr(Request("selBusyo"),"NOSELECT") = 0 then
			xSql = xSql & " and 部署CD in (" & Request("selBusyo") & ") "
		end if	
	
		select case cfMkArraySearchData(xSql,apintBusyoCnt,apstrBusyoTbl,false)
		case SQL_NG
			call csOutputLogTxt(err.number, "afGetBusyo(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","taf720")	
			call asDisplayMsg(SQL_NG)
			exit function
	
		case SQL_DATA_NONE
			call asDisplayMsg(2)
			exit function
			
		end select
	
	else
	
	'部署CD登録無し
		Redim apstrBusyoTbl(1,0)
		apstrBusyoTbl(0,0) = 0
		apstrBusyoTbl(1,0) = "&nbsp;"
		apintBusyoCnt = 1
		
	end if
	

afGetBusyo = true

end function
%>


<%
sub asEditHtml()
'************************************************************************
'*  関数名　　: asEditHtml() 
'*  版数　　　: 001
'*  機能概要　: HTML作成
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2008/04/22 Rev 8.4.22 新規作成  by 大庭
'************************************************************************
Dim xIdxT
Dim xIdxN
Dim xIdxB
Dim xNengetsu

Dim xTouSyain
Dim xZenSyain
Dim xZenSyainKei

Dim xTouPA
Dim xZenPA
Dim xZenPAKei

%>

<body onload="asjOnload();frmCommand.submit();">
<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		
<!--ヘッダー部-->
<div id="Layer_Header" style="position:absolute; width:98%; height:63px; overflow:auto; z-index:2; left:30px; top:5px;">	

	<table VALIGN="top" BORDER="1" CELLSPACING="1" CELLPADDING="1" bgcolor="<%=SELL_TABLE_FIELD%>" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<%=SELL_TABLE_TITLE%>" align="center">
		<td width="50px" ><font color="white">月</font></td>
		<td width="180px"><font color="white">部署名</font></td>
		
		<td width="90px" ><font color="white">前年社員<br>予算人件費</font></td>
		<td width="90px" ><font color="white">当年社員<br>予算人件費</font></td>	
		<td width="70px" ><font color="white">前年社員<br>予算比</font></td>
		<td width="70px" ><font color="white">社員<br>構成比</font></td>	
			
		<td width="90px" ><font color="white">前年PA<br>予算人件費</font></td>
		<td width="90px" ><font color="white">当年PA<br>予算人件費</font></td>	
		<td width="70px" ><font color="white">前年PA<br>予算比</font></td>
		<td width="70px" ><font color="white">PA<br>構成比</font></td>	
	</tr>
	<!--合計-->
	<tr align="right" height="26px" >
		<td colspan="2" bgcolor="<%=SELL_TABLE_TITLE%>"><font color="white">合計</font></td>
		
		<td width="90px" ><font id="idZenSyainKei">&nbsp;</font></td>
		<td width="90px" ><font id="idTouSyainKei">&nbsp;</font></td>	
		<td width="70px" ><font id="idZennenhiSyainKei">&nbsp;</font>%</td>
		<td width="70px" >&nbsp;</td>		
		
		<td width="90px" ><font id="idZenPAKei">&nbsp;</font></td>
		<td width="90px" ><font id="idTouPAKei">&nbsp;</font></td>	
		<td width="70px" ><font id="idZennenhiPAKei">&nbsp;</font>%</td>
		<td width="70px" >&nbsp;</td>	
	</tr>
	</table>
</div>

<!--明細部-->
<div id="Layer_Details" style="position:absolute; width:98%; height:98%; overflow:auto; z-index:1; left:30px; top:5px;">
	<table height="63px"><tr><td></td></tr></table> 
	<table height="26px" VALIGN="top" BORDER="1" CELLSPACING="1" CELLPADDING="1" bgcolor="<%=SELL_TABLE_FIELD%>" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">

<% 

xIdxT = 0
xZenSyainKei = 0
xZenPAKei = 0
apintRowCnt = 0
	
for xIdxN = 0 to 11
	
	xNengetsu = format(dateadd("m",xIdxN,apstrTounenFr),"yyyy/mm")

	for xIdxB = 0 to ubound(apstrBusyoTbl,2)%>
	
		<%if xIdxB = 0 then%>
		<tr align="right" >
			<td width="50px" bgcolor="<%=SELL_TABLE_TITLE%>" rowspan="<%=apintBusyoCnt%>" align="center">
				<font color="white"><%=right(xNengetsu,2)%>月</font>
			</td>
		<%else%>		
		<tr align="right" >
		<%end if%>
			
			<td width="180px" align="left"><%=apstrBusyoTbl(COLB_BUSYONM,xIdxB)%></td>	
		<%	

		xZenSyain = "0"
		xTouSyain = "0"
		xZenPA = "0"
		xTouPA = "0"	
		
		if xIdxT < apintDataCnt then		'既存ﾃﾞｰﾀがあるかﾏｯﾁﾝｸﾞ
			if xNengetsu = apstrDataTbl(COL_NENGETSU,xIdxT) and _
			   cint(apstrBusyoTbl(COLB_BUSYOCD,xIdxB)) = cint(apstrDataTbl(COL_BUSYOCD,xIdxT)) then		
			
			'該当データ有
				xZenSyain = FormatNumber(apstrDataTbl(COL_ZEN_SYAIN,xIdxT),0,-1,0,-1)
				xTouSyain = apstrDataTbl(COL_TOU_SYAIN,xIdxT)

				xZenPA = FormatNumber(apstrDataTbl(COL_ZEN_PA,xIdxT),0,-1,0,-1)
				xTouPA = apstrDataTbl(COL_TOU_PA,xIdxT)
					
				'前年合計集計
				xZenSyainKei = xZenSyainKei + ccur(apstrDataTbl(COL_ZEN_SYAIN,xIdxT))
				xZenPAKei    = xZenPAKei    + ccur(apstrDataTbl(COL_ZEN_PA,xIdxT))
					
				xIdxT = xIdxT + 1   '配列用Index +1
			
			end if
		end if
		
		%>	
			<td width="90px"><font id="idZenSyain"><%=xZenSyain%></font></td>
			<td width="90px">
				<input type="text" name="txtSyainYosan" style="width:100%; text-align:right;" value="<%=xTouSyain%>" 
				 onblur="asjOnBlur(<%=apintRowCnt%>,'Syain');" maxlength="10">
			</td>	
			<td width="70px"><font id="idZennenhiSyain"></font>%</td>
			<td width="70px"><font id="idKouseihiSyain"></font>%</td>	
				
			<td width="90px"><font id="idZenPA"><%=xZenPA%></font></td>
			<td width="90px">
				<input type="text" name="txtPAYosan" style="width:100%; text-align:right;" value="<%=xTouPA%>" 
				 onblur="asjOnBlur(<%=apintRowCnt%>,'PA');" maxlength="10">
			</td>
			<td width="70px"><font id="idZennenhiPA"></font>%</td>
			<td width="70px"><font id="idKouseihiPA"></font>%</td>	
		
			<input type="hidden" name="hidNengetsu" value="<%=xNengetsu%>">
			<input type="hidden" name="hidBusyoCd"  value="<%=apstrBusyoTbl(COLB_BUSYOCD,xIdxB)%>">		
		</tr>
	<%	
		apintRowCnt = apintRowCnt + 1  '行数+1
		
	next

next%>	
	</table>
</div>
	<input type="hidden" name="selTenpo"    value="<%=apintTenpoCd%>">
	<input type="hidden" name="selBusyo"    value="<%=Request("selBusyo")%>">	
	<input type="hidden" name="hidNendo"    value="<%=request("selYear")%>">
	<input type="hidden" name="hidBusyoCnt" value="<%=Request("hidBusyoCnt")%>">	
	<input type="hidden" name="hidTounenFr" value="<%=apstrTounenFr%>">
	<input type="hidden" name="hidTounenTo" value="<%=apstrTounenTo%>">
	<input type="hidden" name="hidRowCnt"   value="<%=apintRowCnt%>">
	<input type="hidden" name="hidPhase"    value="1">
</form>

<form action="command.asp" method="post" name="frmCommand" target="fraCommand" onsubmit="return false">
	<input type="hidden" name="hidPhase" value="1">
</form>

<%
'************************************************************************
'**                            JavaScript							   **
'************************************************************************	
%>

<script Language="JavaScript">
<!--
	
//onload時の値セット
	function asjOnload(){
		
		//前年の合計値セット
		idZenSyainKei.innerText = cfChgNumToStr(<%=xZenSyainKei%>);
		idZenPAKei.innerText = cfChgNumToStr(<%=xZenPAKei%>);

		//当年社員合計,前年比計算
		asjSetSum('Syain');
		asjSetSum('PA');

		//構成比計算
		asjSetKouseihi('Syain');
		asjSetKouseihi('PA');	
		
		for (xIdx=0; xIdx< <%= apintRowCnt %>; xIdx++){
			
			//前年比計算
			asjSetZennenhi(xIdx,'Syain');
			asjSetZennenhi(xIdx,'PA');
			
			//フォーマット
			frmMeisai.txtSyainYosan[xIdx].value = cfChgNumToStr(frmMeisai.txtSyainYosan[xIdx].value);
			frmMeisai.txtPAYosan[xIdx].value = cfChgNumToStr(frmMeisai.txtPAYosan[xIdx].value);
		}			
	}
	
//onblur時処理
	function asjOnBlur(vRowCnt,vStr){	
	
		//入力ﾁｪｯｸ
		if (asjChkText(vRowCnt,vStr)== false){return false};
		
		//前年比セット
		asjSetZennenhi(vRowCnt,vStr);
		
		//当年合計,前年比計算
		asjSetSum(vStr);
		
		//構成比セット
		asjSetKouseihi(vStr);
		
		//フォーマット
		frmMeisai.elements['txt' + vStr + 'Yosan'][vRowCnt].value = cfChgNumToStr(frmMeisai.elements['txt' + vStr + 'Yosan'][vRowCnt].value);
	}
	
//入力ﾁｪｯｸ
	function asjChkText(vRowCnt,vStr){
	
		if (csFuncIsBlank(document.frmMeisai.elements['txt' + vStr + 'Yosan'][vRowCnt],"予算人件費")==false){return false;}
		if (csFuncToHankaku(document.frmMeisai.elements['txt' + vStr + 'Yosan'][vRowCnt])==false){return false;}
		xWkData=frmMeisai.elements['txt' + vStr + 'Yosan'][vRowCnt].value
		frmMeisai.elements['txt' + vStr + 'Yosan'][vRowCnt].value=cfChgStrToNum(frmMeisai.elements['txt' + vStr + 'Yosan'][vRowCnt].value)
		if (csFuncIsNumeric2(document.frmMeisai.elements['txt' + vStr + 'Yosan'][vRowCnt],8,0)==false){
			frmMeisai.elements['txt' + vStr + 'Yosan'][vRowCnt].value=xWkData;
			return false;}
		if (frmMeisai.elements['txt' + vStr + 'Yosan'][vRowCnt].value<0){
			alert("０以上を入力して下さい");
			frmMeisai.elements['txt' + vStr + 'Yosan'][vRowCnt].focus();
			return false;}
		
		return true;
	}

//当年合計,前年比合計計算
	function asjSetSum(vStr){

		var xTounenKei = 0
		var xZennenHiKei ='0.00';
	
		//当年合計
		for (xIdx=0; xIdx< <%= apintRowCnt %>; xIdx++){
			if (frmMeisai.elements['txt' + vStr + 'Yosan'][xIdx].value != ''){
				xTounenKei = xTounenKei + cfChgStrToNum(frmMeisai.elements['txt' + vStr + 'Yosan'][xIdx].value);
			}
		}
		
		//前年比
		if (vStr == 'Syain'){
		
			var xZennenKei = cfChgStrToNum(idZenSyainKei.innerText)
			if (xZennenKei != '0.00'){
				xZennenHiKei = Math.round(xTounenKei / xZennenKei * 10000) / 100;
			}		
			idTouSyainKei.innerText = cfChgNumToStr(xTounenKei);
			idZennenhiSyainKei.innerText = cfFmtPoint(String(xZennenHiKei),2)	
		}else{
			var xZennenKei = cfChgStrToNum(idZenPAKei.innerText)
			if (xZennenKei != '0.00'){
				xZennenHiKei = Math.round(xTounenKei / xZennenKei * 10000) / 100;
			}	
			idTouPAKei.innerText = cfChgNumToStr(xTounenKei);
			idZennenhiPAKei.innerText = cfFmtPoint(String(xZennenHiKei),2)
		}
	}	
	
//前年比計算
	function asjSetZennenhi(vRowCnt,vStr){

		if (vStr == 'Syain'){
		//社員	
			if (idZenSyain[vRowCnt].innerText == '0' || idZenSyain[vRowCnt].innerText == ''){
				idZennenhiSyain[vRowCnt].innerText = '0.00';
			}else{
				var xTounen = frmMeisai.elements['txtSyainYosan'][vRowCnt].value;
				var xZennen = cfChgStrToNum(idZenSyain[vRowCnt].innerText);
				idZennenhiSyain[vRowCnt].innerText = Math.round(xTounen / xZennen * 10000) / 100;
				idZennenhiSyain[vRowCnt].innerText = cfFmtPoint(String(idZennenhiSyain[vRowCnt].innerText),2)
			}
		}else{
		//PA
			if (idZenPA[vRowCnt].innerText == '0' || idZenPA[vRowCnt].innerText == ''){
				idZennenhiPA[vRowCnt].innerText = '0.00';
			}else{
				var xTounen = frmMeisai.elements['txtPAYosan'][vRowCnt].value;
				var xZennen = cfChgStrToNum(idZenPA[vRowCnt].innerText);
				idZennenhiPA[vRowCnt].innerText = Math.round(xTounen / xZennen * 10000) / 100;
				idZennenhiPA[vRowCnt].innerText = cfFmtPoint(String(idZennenhiPA[vRowCnt].innerText),2)
			}		
		}
	}

//構成比計算
	function asjSetKouseihi(vStr){

		for (xIdx=0; xIdx< <%= apintRowCnt %>; xIdx++){
			if (vStr == 'Syain'){
			//社員			
				if (idTouSyainKei.innerText == 0 || frmMeisai.elements['txt' + vStr + 'Yosan'][xIdx].value == '') {
					idKouseihiSyain[xIdx].innerText = '0.00';
				}else{
					var Temp = cfChgStrToNum(frmMeisai.elements['txt' + vStr + 'Yosan'][xIdx].value) / cfChgStrToNum(idTouSyainKei.innerText);
					var xTounen = cfChgStrToNum(frmMeisai.elements['txt' + vStr + 'Yosan'][xIdx].value);
					var xKei = cfChgStrToNum(idTouSyainKei.innerText);
					idKouseihiSyain[xIdx].innerText = Math.round(xTounen / xKei * 10000) / 100;
					idKouseihiSyain[xIdx].innerText = cfFmtPoint(String(idKouseihiSyain[xIdx].innerText),2)
				}
			}else{
			//PA
				if (idTouPAKei.innerText == 0 || frmMeisai.elements['txt' + vStr + 'Yosan'][xIdx].value == '') {
					idKouseihiPA[xIdx].innerText = '0.00';
				}else{
					var xTounen = cfChgStrToNum(frmMeisai.elements['txt' + vStr + 'Yosan'][xIdx].value);
					var xKei = cfChgStrToNum(idTouPAKei.innerText);
					idKouseihiPA[xIdx].innerText = Math.round(xTounen / xKei * 10000) / 100;
					idKouseihiPA[xIdx].innerText = cfFmtPoint(String(idKouseihiPA[xIdx].innerText),2)
				}
			}
		}
	}
	
//更新ボタン押下時処理
	function asjChkKoushin(){	
	
		//入力ﾁｪｯｸ
		for (xIdx=0; xIdx< <%= apintRowCnt %>; xIdx++){
			if (asjChkText(xIdx,'Syain')== false){return false};
			if (asjChkText(xIdx,'PA')== false){return false};
		}
	}
	
<% 
	'JavaScript関数呼び出し
	call csFuncIsBlank 
	call csFuncToHankaku
	call csFuncIsNumeric2

%>

//-->
</script>

<%
	'JavaScript関数呼び出し
	call cfFormatNumber

end sub
%>


<%
function afDBKoushin()
'************************************************************************
'*  関数名　　: afDBKoushin() 
'*  版数　　　: 001
'*  機能概要　: DB更新処理
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/04/22 Rev 8.4.22 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xIdx
Dim xBusyoCd
Dim xNengetsu
Dim xSyainYosan
Dim xPAYosan
Dim xSysDate

	afDBKoushin = false
	
	on error resume next
	
	xSysDate = cfSetDateTime()
	
	'一旦Delete
	xSql = "Delete from A_月別予算人件費F "
	xSql = xSql & "where 企業CD=" & aplngKigyoCd
	xSql = xSql & "  and 店舗CD=" & apintTenpoCd
	xSql = xSql & "  and 年月 between '" & Request("hidTounenFr") & "' and '" & Request("hidTounenTo") & "'"
	
	if cint(Request("hidBusyoCnt")) > 0 then  '部署CD登録有
		if InStr(Request("selBusyo"),"NOSELECT") = 0 then	'選択無し以外
			xSql = xSql & "  and 部署CD in (" & Request("selBusyo") & ") "
		else
			xSql = xSql & "  and 部署CD <> 0 "
		end if 
	else								      '部署CD登録無し
		xSql = xSql & "  and 部署CD = 0 "
	end if

	objConn.execute xSql
				
	if err<>0 then
		call csOutputLogTxt(err.number, "afDBKoushin(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","taf720")
		asDisplayMsg(SQL_NG)
		exit function
	end if
	
	xBusyoCd    = Split(Request("hidBusyoCd"), ", ")
	xNengetsu   = Split(Request("hidNengetsu"), ", ")
	xSyainYosan = Split(Request("txtSyainYosan"), ", ")
	xPAYosan    = Split(Request("txtPAYosan"), ", ")
	
	'表示行数分Insert
	for xIdx = 0 to ccur(Request("hidRowCnt"))-1
	
		xSql = "insert into A_月別予算人件費F ("
		xSql = xSql & "企業CD,店舗CD,部署CD,年月,年度,社員予算,PA予算,ﾕｰｻﾞID,更新日付"
		xSql = xSql & ") values ("
		xSql = xSql & aplngKigyoCd & "," & apintTenpoCd & "," & xBusyoCd(xIdx) & ","
		xSql = xSql & "'" & xNengetsu(xIdx) & "'," & Request("hidNendo") & ","
		xSql = xSql & xSyainYosan(xIdx) & "," & xPAYosan(xIdx) & ","
		xSql = xSql & "'" & Session("LogonID") & "','" & xSysDate  & "')"
		
		objConn.execute xSql
				
		if err<>0 then
			call csOutputLogTxt(err.number, "afDBKoushin(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","taf720")
			asDisplayMsg(SQL_NG)
			exit function
		end if	
		
	next
	
	afDBKoushin = true

end function
%>


<%
Sub asDisplayMsg(vMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: vMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/04/22 Rev 8.4.22 新規作成  by 大庭
'************************************************************************
Dim xstrMsg

	select case cint(vMsgCd)
	case 1 
		xstrMsg = "企業マスタに必要なデータが存在しませんでした"
	
	case 2
		xstrMsg = "部署マスタが削除されています"
		
	case SQL_SUCCESS
		xstrMsg = "更新が終了しました"
		
	case SQL_DATA_NONE
		xstrMsg = "検索データはありませんでした"		
		
	case SQL_NG
		xstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
	</head>
	<body onload="frmCommand.submit();">
		<form name="frmCommand" method="post" action="command.asp" target="fraCommand">
			<input type="hidden" name="hidPhase" value="0">
		</form>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=xstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>
