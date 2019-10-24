<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../../TBiz/common/const.asp"-->
<!--#INCLUDE FILE="../../TBiz/common/quaritycommon.asp"-->
<%
'************************************************************************
'*  ファイル名　  : service/delivery.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 納品情報入力画面
'*  備考　　　　　:
'*  更新履歴	  : 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache"> 
<meta http-equiv="Cache-Control" content="no-cache"> 
<meta http-equiv="Expires" content="0"> 
<link rel="StyleSheet" type="text/css" href="../common/ss_tbiz.css">
<script Language="JavaScript">
<!--
history.forward();

//コマンドボタン動作処理
function asjMouseEvent(vImg,vNm){
	vImg.src="../image/" + vNm + ".gif"
}

-->
</script>
</head>
<%

	Dim apstrSysDate
	Dim apstrDelivery()
	Dim apintDeliveryCnt
	dim apstrSessionId
	
	call Main

sub Main()

	'データベース接続
	Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
	call cfConnectDatabase
	
	apstrSysDate = request("hidSysDate")
	apstrSessionId = session.SessionID 
	
	select case cstr(request("hidWorkFlg"))
	case GCON_CUSTOMER
		'顧客情報ワーク登録
		if cfInsCustomerData() = false then
			call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
			exit sub
		end if
	end select
	
	'ワークからデータ取得
	if trim(request("hidModFlg"))="1" or request("hidZenkai")="1" then
		if afGetWorkData() = false then
			exit sub
		end if
	else 
		apintDeliveryCnt = 0		
	end if
	
	'HTML作成
	call asEditHtml
	
	'データベース接続解除
	call cfCloseDatabase	

end sub
%>
<%
function afGetWorkData()
'************************************************************************
'*  関数名　　: afGetWorkData() 
'*  機能概要　: ワークからデータ取得
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xIdx
Dim xSql

	afGetWorkData=false
	
	'納品情報
	xSql = "select 依頼目的,依頼目的備考,希望納期日,"
	xSql = xSql & "希望納期時間,結果速報,検査証発送,"
	xSql = xSql & "検査証発送備考,検査証発送着日,"
	xSql = xSql & "検査証発行単位,検査証発行単位備考,発行部数,備考 "
	xSql = xSql & "from WBZ_品質管理依頼 "
	xSql = xSql & "where SESSIONID='" & apstrSessionId & "'"
	xSql = xSql & "  and 作成日時='" & apstrSysDate & "'"
	
	Select Case cfMkArraySearchData(xSql,apintDeliveryCnt,apstrDelivery,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetData(delivery.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		redim apstrDelivery(11,0)
	case SQL_SUCCESS
	end select	
	
	afGetWorkData=true
	
end function
%>
<%
sub asEditHtml()
'************************************************************************
'*  関数名　　: asEditHtml() 
'*  機能概要　: 画面表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xIdx
Dim xDefRdoAim(9)
Dim xDefTxtAim
Dim xDefSelNouki
Dim xDefSelNoukiTime
Dim xDefRdoSokuhou(2)
Dim xDefRdoHassou(2)
Dim xDefTxtHassou
Dim xDefSelChakubi
Dim xDefRdoHakkouTani(2)
Dim xDefTxtHakkouTani
Dim xDefTxtBusuu
Dim xDefTxtBiko

'デフォルト値の設定
if apintDeliveryCnt <> 0 then
	'既存データ表示時
	select case trim(apstrDelivery(0,0))
	case "品質管理"
		xDefRdoAim(0)="checked"
		xDefTxtAim = "disabled"
	case "クレーム"
		xDefRdoAim(1)="checked"
		xDefTxtAim = "disabled"
	case "研究開発"
		xDefRdoAim(2)="checked"
		xDefTxtAim = "disabled"
	case "調査"
		xDefRdoAim(3)="checked"
		xDefTxtAim = "disabled"
	case "流通"
		xDefRdoAim(4)="checked"
		xDefTxtAim = "disabled"
	case "健康増進"
		xDefRdoAim(5)="checked"
		xDefTxtAim = "disabled"
	case "衛生教育"
		xDefRdoAim(6)="checked"
		xDefTxtAim = "disabled"
	case "栄養表示"
		xDefRdoAim(7)="checked"
		xDefTxtAim = "disabled"
	case "公用"
		xDefRdoAim(8)="checked"
		xDefTxtAim = "disabled"
	case "その他"
		xDefRdoAim(9)="checked"
		xDefTxtAim = "value='" & trim(apstrDelivery(1,0)) & "'"
	end select
	xDefSelNouki= trim(apstrDelivery(2,0))
	xDefSelNoukiTime = apstrDelivery(3,0)
	select case trim(apstrDelivery(4,0))
	case "不要"
		xDefRdoSokuhou(0) = "checked"
	case "E-Mail"
		xDefRdoSokuhou(1) = "checked"
	case "FAX"
		xDefRdoSokuhou(2) = "checked"
	end select
	select case trim(apstrDelivery(5,0))
	case "郵送(普通)"
		xDefRdoHassou(0) = "checked"
		xDefTxtHassou = "disabled"
	case "郵送(速達)"
		xDefRdoHassou(1) = "checked"
		xDefTxtHassou = "disabled"
	case "その他"
		xDefRdoHassou(2) = "checked"
		xDefTxtHassou = "value='" & trim(apstrDelivery(6,0)) & "'"
	end select
	xDefSelChakubi = trim(apstrDelivery(7,0))
	select case trim(apstrDelivery(8,0))
	case "品目別"
		xDefRdoHakkouTani(0) = "checked"
		xDefTxtHakkouTani = "disabled"
	case "一括"
		xDefRdoHakkouTani(1) = "checked"
		xDefTxtHakkouTani = "disabled"
	case "その他"
		xDefRdoHakkouTani(2) = "checked"
		xDefTxtHakkouTani = "value='" & trim(apstrDelivery(9,0)) & "'"
	end select
	xDefTxtBusuu = trim(apstrDelivery(10,0))
	if xDefTxtBusuu = "" then
		xDefTxtBusuu = 1
	end if
	xDefTxtBiko = trim(apstrDelivery(11,0))
else
	'新規表示時
	xDefRdoAim(0)="checked"
	xDefTxtAim = "disabled"
	xDefSelNouki = apstrSysDate
	xDefSelNoukiTime = 12
	xDefRdoSokuhou(0) = "checked"
	xDefRdoHassou(0) = "checked"
	xDefTxtHassou = "disabled"	
	xDefSelChakubi = apstrSysDate
	xDefRdoHakkouTani(0) = "checked"
	xDefTxtHakkouTani = "disabled"		
	xDefTxtBusuu = 1
end if

%>
<body>
<form action="Check.asp" method="POST" name="frmDelivery" target="fraContent" onsubmit="return false">
<div id="Layer_Content" style="position:relative; width:100%; height:90%; z-index:1; left: 0px; top: 0px;bottom:100px;overflow:auto;">
<table height="10px">
	<tr>
		<td><img src="../image/indexRed.gif" width="10px" height="20px"></td>
		<td class="fontTitle">ご依頼情報入力</td>
	</tr>	
</table>
<table height="50px" width="20px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="95%">
	<tr height="30px" valign="bottom">
		<td class="fontSubTitle">◆ご依頼情報を入力してください</td>
	</tr>	
</table>
<table width="95%" class="tblBase">
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>ご依頼目的</td>
		<td class="tdFieldBlue">
			<input type="radio" name="rdoAim" value="品質管理" <%=xDefRdoAim(0)%> onClick="asjClkRdoAim()">A：品質管理&nbsp;
			<input type="radio" name="rdoAim" value="クレーム" <%=xDefRdoAim(1)%> onClick="asjClkRdoAim()">B：クレーム&nbsp;
			<input type="radio" name="rdoAim" value="研究開発" <%=xDefRdoAim(2)%> onClick="asjClkRdoAim()">C：研究開発&nbsp;
			<input type="radio" name="rdoAim" value="調査"     <%=xDefRdoAim(3)%> onClick="asjClkRdoAim()">D：調査&nbsp;
			<br>
			<input type="radio" name="rdoAim" value="流通"     <%=xDefRdoAim(4)%> onClick="asjClkRdoAim()">E：流通&nbsp;
			<input type="radio" name="rdoAim" value="健康増進" <%=xDefRdoAim(5)%> onClick="asjClkRdoAim()">F：健康増進&nbsp;
			<input type="radio" name="rdoAim" value="衛生教育" <%=xDefRdoAim(6)%> onClick="asjClkRdoAim()">G：衛生教育&nbsp;
			<input type="radio" name="rdoAim" value="栄養表示" <%=xDefRdoAim(7)%> onClick="asjClkRdoAim()">H：栄養表示&nbsp;
			<br>
			<input type="radio" name="rdoAim" value="公用"     <%=xDefRdoAim(8)%> onClick="asjClkRdoAim()">I：公用&nbsp;
			<input type="radio" name="rdoAim" value="その他"   <%=xDefRdoAim(9)%> onClick="asjClkRdoAim()">J：その他
			<input type="text"  name="txtAim" style="width:150px" <%=xDefTxtAim%> >&nbsp;
		</td>
	</tr>	
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>希望納期</td>
		<td class="tdFieldBlue">
			<select name="selNoukiYear">
			<%for xIdx = ccur(left(xDefSelNouki,4))-1 to ccur(left(xDefSelNouki,4))+1%>
				<%if ccur(left(xDefSelNouki,4))=xIdx then%>
				<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<%else%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
				<%end if%>
			<%next%>
			</select> 年&nbsp;		
			<select name="selNoukiMonth">
			<%for xIdx = 1 to 12%>
				<%if ccur(mid(xDefSelNouki,6,2))=xIdx then%>
				<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<%else%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
				<%end if%>
			<%next%>
			</select> 月&nbsp;		
			<select name="selNoukiDay">
			<%for xIdx = 1 to 31%>
				<%if ccur(mid(xDefSelNouki,9,2))=xIdx then%>
				<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<%else%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
				<%end if%>
			<%next%>
			</select> 日&nbsp;&nbsp;
			<select name="selNoukiTime">
			<%for xIdx = 0 to 23%>
				<%if xIdx=ccur(xDefSelNoukiTime) then%>
				<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<%else%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
				<%end if%>
			<%next%>
			</select> 時<br>
			　<font color="navy">※検体到着後からの検査日数（営業日）をご確認ください。<br>　　（お急ぎの場合はご相談下さい ）</font>	
		</td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>結果速報</td>
		<td class="tdFieldBlue">
			<input type="radio"  name="rdoSokuhou" value="不要"   <%=xDefRdoSokuhou(0)%>>不要&nbsp;
			<input type="radio"  name="rdoSokuhou" value="E-Mail" <%=xDefRdoSokuhou(1)%>>E-Mail&nbsp;
			<input type="radio"  name="rdoSokuhou" value="FAX"    <%=xDefRdoSokuhou(2)%>>FAX&nbsp;
		</td>
	</tr>	
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>検査証発送</td>
		<td class="tdFieldBlue">
			<input type="radio"  name="rdoHassou" value="郵送(普通)" <%=xDefRdoHassou(0)%> onclick="asjClkHassou();">郵送（普通）&nbsp;
			<input type="radio"  name="rdoHassou" value="郵送(速達)" <%=xDefRdoHassou(1)%> onclick="asjClkHassou();">郵送（速達）&nbsp;
			<input type="radio"  name="rdoHassou" value="その他"     <%=xDefRdoHassou(2)%> onclick="asjClkHassou();">その他&nbsp;
			<input type="text"   name="txtHassou" style="width:150px"<%=xDefTxtHassou%>>
		</td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>検査証発送着日</td>
		<td class="tdFieldBlue">
			<select name="selChakubiYear">
			<%for xIdx = ccur(left(xDefSelChakubi,4))-1 to ccur(left(xDefSelChakubi,4))+1%>
				<%if ccur(left(xDefSelChakubi,4))=xIdx then%>
				<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<%else%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
				<%end if%>
			<%next%>
			</select> 年&nbsp;		
			<select name="selChakubiMonth">
			<%for xIdx = 1 to 12%>
				<%if ccur(mid(xDefSelChakubi,6,2))=xIdx then%>
				<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<%else%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
				<%end if%>
			<%next%>
			</select> 月&nbsp;		
			<select name="selChakubiDay">
			<%for xIdx = 1 to 31%>
				<%if ccur(mid(xDefSelChakubi,9,2))=xIdx then%>
				<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<%else%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
				<%end if%>
			<%next%>
			</select> 日着
		</td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>検査証発行単位</td>
		<td class="tdFieldBlue">
			<input type="radio" name="rdoHakkouTani" value="品目別" <%=xDefRdoHakkouTani(0)%> onclick="asjClkHassouTani();">品目別&nbsp;
			<input type="radio" name="rdoHakkouTani" value="一括"   <%=xDefRdoHakkouTani(1)%> onclick="asjClkHassouTani();">一括&nbsp;
			<input type="radio" name="rdoHakkouTani" value="その他" <%=xDefRdoHakkouTani(2)%> onclick="asjClkHassouTani();">その他&nbsp;
			<input type="text"  name="txtHakkouTani" style="width:150px" <%=xDefTxtHakkouTani%>>
		</td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>検査証発行部数</td>
		<td class="tdFieldBlue">
			<input type="text" name="txtBusuu" style="width:100px;text-align:right" maxlength="2" value="<%=xDefTxtBusuu%>" >部
		</td>
	</tr>	
</table>
<table height="50px" width="20px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="95%">
	<tr height="40px" valign="bottom">
		<td class="fontSubTitle">◆その他</td>
	</tr>	
</table>
<table width="95%" class="tblBase">
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>備考</td>
		<td class="tdFieldBlue"><textarea name="txtBiko" style="width=95%;height=50px"><%=xDefTxtBiko%></textarea></td>
	</tr>	
</table>
</div>
<div id="Layer_Button" style="position:absolute; width:100%; z-index:2; left: 10px;bottom:0px">
<table width="95%">
	<tr>
		<td width="30px"></td>
		<td>
			<img id="imgReset" src="../image/btnReset.gif" width="100px" height="25px" style="cursor: pointer"
			onclick="reset();asjClkRdoAim();asjClkHassou();asjClkHassouTani();"
			onMouseOver="asjMouseEvent(imgReset,'btnResetOn')" onMouseOut="asjMouseEvent(imgReset,'btnReset')">
		</td>
		<td align="right" width="100px">
<%if trim(request("hidModFlg"))<>"1" then%>		
			<a onclick="afjClkNext()"style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgToCheck,'btnToCheckOn')" onMouseOut="asjMouseEvent(imgToCheck,'btnToCheck')">
				<img id="imgToCheck" src="../image/btnToCheck.gif" width="120px" height="35px">
			</a>
<%else%>				
			<a onclick="afjClkNext()" style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgUpdate,'btnUpdateOn')" onMouseOut="asjMouseEvent(imgUpdate,'btnUpdate')">
				<img id="imgUpdate" src="../image/btnUpdate.gif" width="120px" height="35px">
			</a>
<%end if%>			
		</td>
	</tr>
</table>
</div>
<input type="hidden" name="hidSysDate" value="<%=apstrSysDate%>">
<input type="hidden" name="hidWorkFlg" value="<%=GCON_DELIVERY%>">
</form>
<script Language="JavaScript">
<!--
//依頼目的 その他制御
function asjClkRdoAim(){
	if (frmDelivery.rdoAim[9].checked==true){
		frmDelivery.txtAim.disabled=false
	}else{
		frmDelivery.txtAim.disabled=true
	}
}
//検査証発送 その他制御
function asjClkHassou(){
	if (frmDelivery.rdoHassou[2].checked==true){
		frmDelivery.txtHassou.disabled=false
	}else{
		frmDelivery.txtHassou.disabled=true
	}
}
//検査証発送単位 その他制御
function asjClkHassouTani(){
	if (frmDelivery.rdoHakkouTani[2].checked==true){
		frmDelivery.txtHakkouTani.disabled=false
	}else{
		frmDelivery.txtHakkouTani.disabled=true
	}
}

//お申し込み確認ボタンクリック時
function afjClkNext(){
	if (frmDelivery.txtAim.disabled==false){
		if (csFuncIsBlank(frmDelivery.txtAim,"ご依頼目的")==false){return false};
		if (csFuncChkLength(frmDelivery.txtAim,50)==false){return false};
	}
	if (frmDelivery.txtHassou.disabled==false){
		if (csFuncIsBlank(frmDelivery.txtHassou,"検査証発行方法")==false){return false};
		if (csFuncChkLength(frmDelivery.txtHassou,50)==false){return false};
	}
	if (frmDelivery.txtHakkouTani.disabled==false){
		if (csFuncIsBlank(frmDelivery.txtHakkouTani,"検査証発行単位")==false){return false};
		if (csFuncChkLength(frmDelivery.txtHakkouTani,50)==false){return false};
	}
	if (csFuncIsBlank(frmDelivery.txtBusuu,"部数")==false){return false};
	if (afChkNumber(frmDelivery.txtBusuu,2)==false){return false}
	
	if (csFuncChkLength(frmDelivery.txtBiko,200)==false){return false};
	
	<% csChkDate "frmDelivery.selNoukiYear","frmDelivery.selNoukiMonth","frmDelivery.selNoukiDay" %>
	if (afSysDateCompare(frmDelivery.selNoukiYear.value,frmDelivery.selNoukiMonth.value,frmDelivery.selNoukiDay.value)==false){return false}
	<% csChkDate "frmDelivery.selChakubiYear","frmDelivery.selChakubiMonth","frmDelivery.selChakubiDay" %>
	if (afSysDateCompare(frmDelivery.selChakubiYear.value,frmDelivery.selChakubiMonth.value,frmDelivery.selChakubiDay.value)==false){return false}
	
	frmDelivery.submit()
}
//数値チェック
function afChkNumber(vTextBox,vKeta){

	if (csFuncToHankaku(vTextBox)==false){return false;}
	var xTempNum = vTextBox.value; 
	vTextBox.value = cfChgStrToNum(vTextBox.value);
	if (vTextBox.value == 'null'){
		vTextBox.value = xTempNum;
		alert("正しい値を入力して下さい");
		vTextBox.focus();
		return false;
	}
	if (csFuncIsNumeric2(vTextBox,vKeta,0)==false){return false};	
	return true;
}

//コマンドボタン動作処理
function asjImageKensa(vFlg){
	document.imgKensa.src="image/menuKensa" + vFlg + ".gif"
}

//システム日付大小比較チェック
function afSysDateCompare(xYear,xMonth,xDay)
{
	var xSysDate = '<%=left(apstrSysDate,10)%>'

	//システム月のフォーマット
	if (xMonth.length == 1){
		xMonth = xMonth + "0" + xMonth;
	}
	
	//システム日のフォーマット
	if (xDay.length == 1){
		xDay = xDay + "0" + xDay;
	}

	//大小比較
	if (xSysDate > xYear + '/' + xMonth + '/' + xDay){
		alert("今日以降の日付を入力してください");
		return false;
	}
	return true;
}

<% 
call csFuncIsBlank 
call csFuncChkLength
call csFuncToHankaku
call csFuncIsNumeric2
%>
//-->
</script>
<%'JAVA SCRIPT
call cfChgStrToNum
call cfFormatNumber
%>

</body>
</html>
<%
end sub
%>
<%
sub asEditErrorHtml(byval vMsg)
'************************************************************************
'*  関数名　　: asEditErrorHtml() 
'*  機能概要　: エラー画面表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center"><td NOWRAP align="center">
<center>
<font color="red"><strong><%=vMsg%><br></strong></font>
</center>
</td></tr></table>
</body>
</html>
<%
end sub
%>