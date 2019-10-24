<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : update.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 登録画面
'*  備考　　　　　:
'*  更新履歴　　　: 2001/07/13 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
<%
Dim agintPhase				'フェイズ
Dim agblnUpdFlg				'更新フラグ
Dim agstrOnloadjava			'ｵﾝﾛｰﾄﾞ時のjava
	
Dim aglngKigyoCd			'企業CD
Dim aglngMenuCd				'引継ぎﾒﾆｭｰCD
Dim aglngGyotaiCd			'引継ぎ業態CD
Dim agintTenpoCnt			'検索結果件数
Dim agstrTepoM()			'店舗ﾏｽﾀ
Dim agblnResultFlg			'SQL実行結果
Dim aglngTenpoCd			'店舗CD
Dim agstrTenpoNm			'店舗名称
Dim agcurGenka				'原価
Dim agcurGenkaRate			'原価率
Dim agcurBaika				'売価
Dim agintLineNo				'行数
Dim agstrHTML				'HTML

	'メイン
	call asMain
%>

<%	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCd = Session("WK_ComCD")			'企業CD
	'引継ぎデータ
	aglngGyotaiCd = Request("hidGyotaiCd")		'業態CD
	aglngMenuCd = Request("hidMenuCd")			'ﾒﾆｭｰCD
	agintPhase = Request("hidPhase")			'ﾌｪｰｽﾞ
	aglngTenpoCd = Request("hidTenpoCd")		'店舗CD
	agstrTenpoNm = Request("hidTenpoNm")		'店舗名称
	agcurGenka = Request("hidGenka")			'原価
	agcurGenkaRate = Request("hidGenkaRate")	'原価率
	agcurBaika = Request("hidBaika")			'売価
	
	agintLineNo = Request("hidLineNo")			'行数
	agstrHTML = Request("hidHTML")				'HTML
	
	agblnUpdFlg = 0								'更新フラグ初期化
	
	call asCreateJava
		
	select case agintPhase
	case "1"
		'表示データ取得
		if afGetData = false then exit sub
		agstrOnloadjava = "frmUpdate.hidTenpocd.focus();"
	case "2"
	'修正
	case "3"
	'登録
		agstrOnloadjava = "frmUpdate.hidBaika.focus();afUpdLine();"
		if afChkData = false then exit sub
		if afGetData = false then exit sub
		call afClearData
		agintPhase="1"
	case "4","5"
		agstrOnloadjava = "frmUpdate.hidBaika.focus();afUpdLine();"
		if afGetData = false then exit sub
		call afClearData
		agintPhase="1"
'	case "5"
	case "9"
%>		<body></body></html>	<%
		exit sub
	end select
	'HTML出力
	call asMakeHTML	
End sub
%>

<%
Sub afClearData()
'************************************************************************
'*  関数名　　: function afGetData() 
'*  版数　　　: 001
'*  機能概要　: 表示データをクリア
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/07/16 Ver 001 版数を001とする  by 山村
'************************************************************************
	aglngTenpoCd=0
	agcurGenka=""
	agcurGenkaRate=""
	agcurBaika=""
End sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: function afGetData() 
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/07/13 Ver 001 版数を001とする  by 山村
'************************************************************************

	afGetData = false

	'M_店舗存在チェック
	xStr ="SELECT 店舗CD,店舗名称 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & aglngGyotaiCd
	agblnResultFlg = cfMkArraySearchData(xStr,agintTenpoCnt,agstrTepoM,True)
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
		call asDisplayMsg(1)
		exit function
	case SQL_NG
		call asDisplayMsg(99)
		exit function
	end select
	
	afGetData = true
End function
%>

<%
function afChkData()
'************************************************************************
'*  関数名　　: function afChkData() 
'*  版数　　　: 001
'*  機能概要　: 重複データチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/07/14 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrTemp

	afChkData = false

	'M_店舗ﾒﾆｭｰをチェック
	xStr = "SELECT 店舗CD FROM M_店舗ﾒﾆｭｰ "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND ﾒﾆｭｰCD = " & aglngMenuCd & " "
	xStr = xStr & "AND 店舗CD = " & aglngTenpoCd & " AND 業態CD = " & aglngGyotaiCd
	select case cfGetSearchData(xStr,apstrTemp,true)
	case SQL_DATA_NONE,SQL_DATA_DEL
		agblnUpdFlg = 1
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case else
		agblnUpdFlg = 9
		agstrOnloadjava = "alert('店舗コード「' + " & aglngTenpoCd & " + '」はすでに登録済みです');frmUpdate.hidTenpocd.focus();"
	end select
	
	afChkData = true
End function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/16 Ver 001 版数を001とする  by 山村
'************************************************************************
%>

<body onload="<%=agstrOnloadjava%>">
	<center>
	<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
	bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" width="550px">
	<form action="update.asp" method="post" name="frmUpdate" target="fraUpdate" onsubmit="return false">
	<tr height="20px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="38%" nowrap align=left><font color="white">店舗名称</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="13%" nowrap align=right><font color="white">売価</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="13%" nowrap align=right><font color="white">原価</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="13%" nowrap align=right><font color="white">原価率</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="24%" nowrap align=right>&nbsp;</td>
	<tr height="20px">
<%  if agintPhase="1" then
%>		<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap align=left>
			<select size="1" name="hidTenpocd" style="width:100%;">	<%
		call csMakeList(agstrTepoM,0,1,aglngTenpoCd,false,agintTenpoCnt)
%>			</select></td>		<%
	else
%>		<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap align=left>&nbsp;<%=agstrTenpoNm%>
			<input name="hidTenpocd" value="<%=aglngTenpoCd%>" type="hidden"></td>			<%
	end if
%>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap align=left>
			<input name="hidBaika" value="<%=agcurBaika%>" type="text" maxlength="8" style="width:100%;text-align:right;" onblur="csFuncToHankaku(this);"></td>			
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap align=left>
			<input name="hidGenka" value="<%=agcurGenka%>" type="text" maxlength="8" style="width:100%;text-align:right;" onblur="csFuncToHankaku(this);afKeisan(1);"></td>			
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap align=left><%
	if agcurGenkaRate="" then
%>			<input name="hidGenkaRate" value="<%=agcurGenkaRate%>" type="text" maxlength="6" style="width:100%;text-align:right;" onblur="csFuncToHankaku(this);afKeisan(2);"></td>	<%
	else
%>			<input name="hidGenkaRate" value="<%=formatnumber(agcurGenkaRate,2,-1,0,0)%>" type="text" maxlength="6" style="width:100%;text-align:right;"  onblur="csFuncToHankaku(this);afKeisan(2);"></td>	<%
	end if
%>		<td bgcolor="<% = MASTER_TABLE_FIELD %>"align="center">	
			<input type="hidden" name="hidGyotaiCd" value="<%=aglngGyotaiCd%>">
			<input type="hidden" name="hidMenuCd" value="<%=aglngMenuCd%>">
			<input type="hidden" name="hidTenpoNm" value="<%=agstrTenpoNm%>">
			<input type="hidden" name="hidLineNo" value="<%=agintLineNo%>">
			<input type="hidden" name="hidHTML" value="<%=agstrHTML%>">
			<input type="hidden" name="hidPhase"><%
	if agintPhase="1" then	
%>			<input type="button" name="btnAdd" value="登録" onclick="if (afChkInput()){CommandRedraw();frmUpdate.hidPhase.value=3;frmUpdate.hidTenpoNm.value = frmUpdate.hidTenpocd[frmUpdate.hidTenpocd.selectedIndex].text;frmUpdate.submit();}" style="width:50px">
			</td></form>	<%
	else	
%>			<input type="button" name="btnUpd" value="更新" onclick="if (afChkInput()){CommandRedraw();frmUpdate.hidPhase.value=4;frmUpdate.submit();}" style="width:50px">
			<input type="button" name="btnDel" value="削除" onclick="CommandRedraw();frmUpdate.hidPhase.value=5;frmUpdate.submit();" style="width:50px">
			</td></form>	<%
	end if
%>
	<form action="command.asp" method="post" name="frmCommand" target="fraCommand" onsubmit="return false">
		<input type="hidden" name="hidCommandPhase"></form>
	</table>
</body>
</html>
<%	
End sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "他のユーザにより店舗マスタが削除されています"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
%>
	
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font>
			</center></td></tr>
	</table>
</body>
	
</html>
<% 

End sub
%>

<%
Sub asCreateJava()
'************************************************************************
'*  関数名　　: asCreateJava() 
'*  版数　　　: 001
'*  機能概要　: JavaScript文作成
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/16 Ver 001 版数を001とする  by 山村
'************************************************************************
	call csRoundNumber
%>

	<script Language="JavaScript">
	<!--
	//ブラウザの戻るﾎﾞﾀﾝの無効化
	history.forward(); 

	<%
		call csFuncIsBlank
		call csFuncIsNumeric
		call csFuncToHankaku
	%>
	//データ更新
	function afUpdLine()
	{
<%
select case agintPhase
case "3"
%>
	var apHTML
		apHTML = parent.fraTable.divHTML.innerHTML
		apHTML = apHTML + "<table BORDER='1' CELLSPACING='1' CELLPADDING='1' bordercolor='<% = MASTER_TABLE_BORDERCOLOR %>'	bordercolordark='<% = MASTER_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = MASTER_TABLE_BORDERCOLORLIGHT %>' width='500px'>";
		apHTML = apHTML + "<tr bgcolor='<% = MASTER_TABLE_FIELD %>' id='idColorLine'>";
		apHTML = apHTML + "<td align='left' width='46%'>";
		apHTML = apHTML + "<a href='javascript:afSendData(" + parent.fraTable.frmSend.hidCount.value + ")'><% = agstrTenpoNM %></a>";
		apHTML = apHTML + "<input type='hidden' name='hidTenpoCd' value='<%=aglngTenpoCd%>'>";
		apHTML = apHTML + "<input type='hidden' name='hidTenpoNm' value='<%=agstrTenpoNM%>'>";
		apHTML = apHTML + "<input type='hidden' name='hidUpdFlg' value='2'>";
		apHTML = apHTML + "<input type='hidden' name='hidBaika' value='<%=agcurBaika%>'>";
		apHTML = apHTML + "<input type='hidden' name='hidGenka' value='<%=agcurGenka%>'>";
		apHTML = apHTML + "<input type='hidden' name='hidGenkaRate' value='<%=agcurGenkaRate%>'></td>";
		apHTML = apHTML + "<td align='right' width='18%' id='idBaika'><% = formatnumber(agcurBaika,0,-1,0,-1) %></td>";
		apHTML = apHTML + "<td align='right' width='18%' id='idGenka'><% = formatnumber(agcurGenka,0,-1,0,-1) %></td>";
		apHTML = apHTML + "<td align='right' width='18%' id='idGenkaRate'><% = formatnumber(agcurGenkaRate,2,-1,0,-1) %></td></tr></table>";
		
		parent.fraTable.divHTML.innerHTML=apHTML;
		parent.fraTable.frmSend.hidCount.value = Number(parent.fraTable.frmSend.hidCount.value) + 1;
<%	
'更新時データセット
case "4"
if cint(agintLineNo)<0 then
%>
		//売価
		parent.fraTable.idBaika.innerText='<%=formatnumber(agcurBaika,0,-1,0,-1)%>';
		parent.fraTable.frmUpdate.hidBaika.value=<%=agcurBaika%>;
		//原価
		parent.fraTable.idGenka.innerText='<%=formatnumber(agcurGenka,0,-1,0,-1)%>';
		parent.fraTable.frmUpdate.hidGenka.value=<%=agcurGenka%>;
		//原価率
		parent.fraTable.idGenkaRate.innerText='<%=formatnumber(agcurGenkaRate,2,-1,0,-1)%>';
		parent.fraTable.frmUpdate.hidGenkaRate.value=<%=agcurGenkaRate%>;
		
		if (parent.fraTable.frmUpdate.hidUpdFlg.value>=2){
			parent.fraTable.frmUpdate.hidUpdFlg.value=2;}
		else{
			parent.fraTable.frmUpdate.hidUpdFlg.value=1;}
		parent.fraTable.idColorLine.bgcolor="<% = MASTER_TABLE_FIELD %>";
<%
else
%>
		//売価
		parent.fraTable.idBaika[<%=agintLineNo%>].innerText='<%=formatnumber(agcurBaika,0,-1,0,-1)%>';
		parent.fraTable.frmUpdate.hidBaika[<%=agintLineNo%>].value=<%=agcurBaika%>;
		//原価
		parent.fraTable.idGenka[<%=agintLineNo%>].innerText='<%=formatnumber(agcurGenka,0,-1,0,-1)%>';
		parent.fraTable.frmUpdate.hidGenka[<%=agintLineNo%>].value=<%=agcurGenka%>;
		//原価率
		parent.fraTable.idGenkaRate[<%=agintLineNo%>].innerText='<%=formatnumber(agcurGenkaRate,2,-1,0,-1)%>';
		parent.fraTable.frmUpdate.hidGenkaRate[<%=agintLineNo%>].value=<%=agcurGenkaRate%>;
		
		if (parent.fraTable.frmUpdate.hidUpdFlg[<%=agintLineNo%>].value>=2){
			parent.fraTable.frmUpdate.hidUpdFlg[<%=agintLineNo%>].value=2;}
		else{
			parent.fraTable.frmUpdate.hidUpdFlg[<%=agintLineNo%>].value=1;}
		parent.fraTable.idColorLine[<%=agintLineNo%>].style.backgroundColor="<% = MASTER_TABLE_FIELD %>";
<%
end if

case "5"
if cint(agintLineNo)<0 then
%>
		if (parent.fraTable.frmUpdate.hidUpdFlg.value>=2){
			parent.fraTable.frmUpdate.hidUpdFlg.value=9;}
		else{
			parent.fraTable.frmUpdate.hidUpdFlg.value=-1;}
		parent.fraTable.idColorLine.style.backgroundColor="Gray";
<%
else
%>
		if (parent.fraTable.frmUpdate.hidUpdFlg[<%=agintLineNo%>].value>=2){
			parent.fraTable.frmUpdate.hidUpdFlg[<%=agintLineNo%>].value=9;}
		else{
			parent.fraTable.frmUpdate.hidUpdFlg[<%=agintLineNo%>].value=-1;}
		parent.fraTable.idColorLine[<%=agintLineNo%>].style.backgroundColor="Gray";
<%
end if	
end select
%>
	}

	//数値チェック
	function afChkNum(apCtlNm,agstrMsg)
	{
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};			//ブランクチェック
		if (csFuncToHankaku(apCtlNm)==false){return false};					//全角⇒半角
		if (csFuncIsNumeric(apCtlNm)==false){return false};					//数値チェック
		if (afChkKeta(apCtlNm,agstrMsg)==false){return false};
	}
	function afChkKeta(apCtlNm,agstrMsg)
	{
		if (Number(apCtlNm.value)>99999999 || Number(apCtlNm.value)<0){
			alert(agstrMsg + "は、0～99,999,999の数値を入力してください");
			apCtlNm.focus();
			return false};
	}
	
	function afChkInput()
	{
<%	if agintPhase = "1" or agintPhase = "3" then	%>
	var i
		//データ重複チェック
		if (Number(parent.fraTable.frmSend.hidCount.value)>0){
			if (Number(parent.fraTable.frmSend.hidCount.value)<2){
				if(parent.fraTable.frmUpdate.hidTenpoCd.value==frmUpdate.hidTenpocd.value){
					alert('店舗コード「' + frmUpdate.hidTenpocd.value + '」はすでに登録済みです');
					frmUpdate.hidTenpocd.focus();
					return false;}}
			else{
				for (i=0;i<=Number(parent.fraTable.frmSend.hidCount.value)-1;i++){
					if(parent.fraTable.frmUpdate.hidTenpoCd[i].value==frmUpdate.hidTenpocd.value){
						alert('店舗コード「' + frmUpdate.hidTenpocd.value + '」はすでに登録済みです');
						frmUpdate.hidTenpocd.focus();
						return false;}
				}				
			}	
		}
<%	end if	%>
		if (afChkNum(frmUpdate.hidBaika,"売価")==false){return false};
		if (afChkNum(frmUpdate.hidGenka,"原価")==false){return false};
		if (afChkNum(frmUpdate.hidGenkaRate,"原価率")==false){return false};
		if (Number(frmUpdate.hidGenkaRate.value)>999.99 || Number(frmUpdate.hidGenkaRate.value)<0){
			alert("原価率は、0～999.99の数値を入力してください");
			frmUpdate.hidGenkaRate.focus();
			return false};
		return true;
	}
	//検索実行後のコマンド画面の変更処理
	function CommandRedraw()
	{
		if (parent.fraTitle.KakuninFlg==false){
			frmCommand.hidCommandPhase.value=1;
			frmCommand.submit();
			parent.fraTitle.KakuninFlg=true;}
	}
	
	function afKeisan(apIdx)
	{
	var apNumber
		if (apIdx==1){
			//原価率計算
			if (frmUpdate.hidGenka.value!="" && frmUpdate.hidBaika.value!="" && Number(frmUpdate.hidBaika.value)!=0 && (Number(frmUpdate.hidGenkaRate.value)==0 || frmUpdate.hidGenkaRate.value=="")){
				apNumber=frmUpdate.hidGenka.value/frmUpdate.hidBaika.value*100*100;
				frmUpdate.hidGenkaRate.value=csRoundNumber(apNumber,1,1)/100;
				if (frmUpdate.hidGenkaRate.value=="NaN"){
					frmUpdate.hidGenkaRate.value=0;}}}
		else{
			//原価計算
			if (frmUpdate.hidGenkaRate.value!="" && (Number(frmUpdate.hidGenka.value)==0 || frmUpdate.hidGenka.value=="")){
				apNumber=frmUpdate.hidBaika.value*frmUpdate.hidGenkaRate.value/100;
				frmUpdate.hidGenka.value=csRoundNumber(apNumber,1,1);
				if (frmUpdate.hidGenka.value=="NaN"){
					frmUpdate.hidGenka.value=0;}}}
	}
	//-->
	</script>

<%
end sub
%>