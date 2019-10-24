<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  関数名　　: list.asp() 
'*  版数　　　: 001
'*  機能概要　: ｱｯﾌﾟﾛｰﾄﾞ用HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/09/12 Ver 001 版数を001とする  by 宮城
'*            : 2005/11/01 Rev 5.11.2 店舗メニュー部門送信機能追加対応 by 安倍
'*            : 2006/07/10 Rev 6.7.13 ファイル名チェックを厳密化 by 安倍
'*            : 2007/04/12 Rev 7.4.12 DL画面を追加 by 山村
'*　　　　　　: 2010/12/09 Rev 10.12.9 固定長ﾀﾞｳﾝﾛｰﾄﾞ機能追加　by 神田
'************************************************************************
Dim xChecked(1)
Dim apintOutputType	'ﾌｧｲﾙ出力形式(0:CSVのみ 1:CSV＆固定長)


	if request("hidFileType")="1" then
		xChecked(0)=""
		xChecked(1)="checked"
		Session("UploadFileName") = "tenpomenubumon"
	else
		xChecked(0)="checked"
		xChecked(1)=""
		Session("UploadFileName") = "tenpomenu"
	end if		
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
</head>
<%
	if request("hidULDLFlg")="1" then
		If afGetOutputType() = True Then
			Call asDownloadHtml
		End If
	else
		call asUploadHtml
	end if
%>

<%
Function afGetOutputType()
'************************************************************************
'*  関数名　　: afGetOutputType() 
'*  版数　　　: 001
'*  機能概要　: ﾌｧｲﾙ出力形式(固定長で取得か)を取得
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2010/12/09 Rev 10.12.9 新規作成　by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afGetOutputType = False
	
	'ﾃﾞｰﾀﾍﾞｰｽ接続
	If Not(cfConnectDatabase) Then
		Call asErrorHtml(9)
		Exit Function
	End If

	xSql = " SELECT * FROM M_ﾒﾆｭｰﾀﾞｳﾝﾛｰﾄﾞ設定 WHERE 企業CD = " & Session("wk_ComCD")
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetOutputType(list.asp):" & err.Description & "【SQL】" & xSql, "Error","tmf990")
			Call asErrorHtml(SQL_NG)
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			'CSVのみ
			apintOutputType = 0
			afGetOutputType = True			
		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有り
			'固定長も表示
			apintOutputType = 1
			afGetOutputType = True
	End Select

	'ﾃﾞｰﾀﾍﾞｰｽ接続解除
	Call cfCloseDatabase

End Function
%>

<%
sub asUploadHtml
'************************************************************************
'*  関数名　　: asUploadHtml() 
'*  版数　　　: 001
'*  機能概要　: ｱｯﾌﾟﾛｰﾄﾞ用HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/09/12 Ver 001 版数を001とする  by 宮城
'************************************************************************
%>

<body >
<form enctype="multipart/form-data" method="post" id="idUpLoad" name="frmUpLoad" action="../../common/upload.asp">
	<table border="0" width="100%" height="100%">
	<tr>
		<td align="center" valign="center">
			<table border="1" cellspacing="1" cellpadding="2"
				bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
				bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
				bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr align="left">
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="120px" nowrap>
						<font color="white">送信ファイル</font>
					</td>
					<td  nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="file" name="uploadFile1" style="width:300px" >
					</td>
				</tr>
				<tr align="left">
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="120px" nowrap>
						<font color="white">送信ファイル種別</font>
					</td>
					<td  nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="radio" name="rdoFileType" value="0" onclick="asChangeFileType(this.value);" <%=xChecked(0)%>>店舗メニュー
						<input type="radio" name="rdoFileType" value="1" onclick="asChangeFileType(this.value);" <%=xChecked(1)%>>店舗メニュー部門
					</td>
				</tr>
			</table>
			</br>
			<input type="button" value="送　信" style="HEIGHT: 25px; WIDTH: 80px" id="submit1" name="submit1" onclick="aschkFileNM();">
		</td>
	</tr>
	</table>
</form>
<form method="post" name="frmUpTenpo" target="fraTenpo" action="hed.asp?hidPhase=1">
	<input type="hidden" name="hidTenpoCD" value="<%=request("hidTenpoCD")%>">
	<input type="hidden" name="selGyotai" value="<%=request("selGyotai")%>">
	<input type="hidden" name="selTenpo" value="<%=request("selTenpo")%>">
</form>
<form method="post" name="frmRefresh" target="_self" action="list.asp">
	<input type="hidden" name="hidFileType" value="<%=request("hidFileType")%>">
	<input type="hidden" name="hidTenpoCD" value="<%=request("hidTenpoCD")%>">
	<input type="hidden" name="selGyotai" value="<%=request("selGyotai")%>">
	<input type="hidden" name="selTenpo" value="<%=request("selTenpo")%>">
</form>
</body>
<script language="javascript">
<!--

// ファイル種別選択ラジオボタンクリック時ハンドラ
function asChangeFileType(apVal)
{
	// ファイル種別識別値を設定
	document.frmUpLoad.rdoFileType.value = apVal;

	frmRefresh.hidFileType.value =  apVal;
	frmRefresh.submit();
	// ファイル種別判定用(upload.asp)のセッション変数を設定
		// 店舗メニューが選ばれている
	<%'	Session("UploadFileName") = "tenpomenu" %>
		// 店舗メニュー部門が選ばれている
	<%'	Session("UploadFileName") = "tenpomenubumon" %>
}

//送信ﾌｧｲﾙﾁｪｯｸ
function aschkFileNM(){
	var apFile;
	var apFileLen;
	var apPathLen;
	var apFileNm;
	var apTemp;
	var apCount;

	apFile = document.frmUpLoad.uploadFile1.value;
	apFileLen = apFile.length;

	if (apFile == ""){
		alert("ファイル名を入力してください！");
		return;
	}

	// ファイル名パス名を'\'で分割して取得
	apTemp = apFile.split('\\');
	// 取得できた配列の要素数を取得
	apCount = apTemp.length - 1;
	if (apCount==0) {
		alert("パスを指定してください");
		return;}
	// 送信ファイル名を取得
	apFileNm = apTemp[apCount];

	// 送信ファイルに店舗メニューが選択されている場合
	if(document.frmUpLoad.rdoFileType[0].checked==true) {

		if (apFileNm != 'tenpomenu.csv'){
			alert("ファイル名が<tenpomenu.csv>ではありません！");
			return;
		}
	}
	// 送信ファイルに店舗メニュー部門が選択されている場合
	else {

		if (apFileNm != 'tenpomenubumon.csv'){
			alert("ファイル名が<tenpomenubumon.csv>ではありません！");
			return;
		}
	}

	document.frmUpTenpo.submit();

	return;
}
//-->
</script>
</html>

<%
end sub
%>

<%
sub asDownloadHtml
'************************************************************************
'*  関数名　　: asDownloadHtml() 
'*  版数　　　: 001
'*  機能概要　: ﾀﾞｳﾝﾛｰﾄﾞ用HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/04/11 Ver 001 版数を001とする  by 山村
'*　　　　　　: 2010/12/09 Rev 10.12.9 固定長ﾀﾞｳﾝﾛｰﾄﾞ機能を追加　by 神田
'************************************************************************
Dim xLoop
Dim xReset		'ﾘｾｯﾄ押下時処理
Dim xDlBtn		'ﾀﾞｳﾝﾛｰﾄﾞﾎﾞﾀﾝ押下時処理
Dim xTenpoCnt	'select店舗数

	'select店舗数
	xTenpoCnt = Ubound(Split(Request("selctedTenpo"),","),1) + 1

	If apintOutputType = 1 Then
	'CSV＆固定長
		xReset = "reset();ajControlTenpoInfo();ajControlFileInfo();ajControlOutputType();"
		xDlBtn = "if(ajChkTenpoCnt(" & xTenpoCnt & ")==true){ajDownload();}"
	Else
	'CSVのみ
		xReset = "reset();ajControlTenpoInfo();ajControlFileInfo();"
		xDlBtn = "ajDownload();"
	End If

%>
<body onunload="ajWindowClose();">
	<form method="post" name="frmDLInfo" target="StatusWin" action="download.asp">
	<table border="0" width="500px" height="100%" align="center">
	<tr height="150px"><td align="left" valign="center">
		<input type="hidden" name="selctedTenpo" value="<%=Request("selctedTenpo")%>">
		<br>出力条件<br>
		<table border="1" cellspacing="1" cellpadding="1" width="500px"
			bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
			bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
			bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr align="left" height="22px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="120px" nowrap>
					<font color="white">ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ種別</font></td>
				<td  nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input type="radio" name="rdoFileType" value="0" onclick="ajControlFileInfo();" <%=xChecked(0)%>>店舗メニュー
					<input type="radio" name="rdoFileType" value="1" onclick="ajControlFileInfo();" <%=xChecked(1)%>>店舗メニュー部門
				</td>
			</tr>
		</table>
		</br>
		<table border="1" cellspacing="1" cellpadding="1" width="500px"
			bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
			bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
			bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<!-- add sta Rev 10.12.9 -->
		<%If apintOutputType = 1 Then%>
			<tr align="left" height="22px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="120px" nowrap>
					<font color="white">ﾌｧｲﾙ出力形式</font></td>
				<td  nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input type="radio" name="rdoOutputType" value="0" onclick="ajControlOutputType();" checked>CSV
					<input type="radio" name="rdoOutputType" value="1" onclick="ajControlOutputType();">固定長
				</td></tr>
			<tr align="left" height="22px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="120px" nowrap>
					<font color="white">固定長ﾍｯﾀﾞｰ出力</font></td>
				<td  nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input type="radio" name="rdoHeaderType" value="0" checked disabled>出力あり
					<input type="radio" name="rdoHeaderType" value="1" disabled>出力なし
				</td></tr>
		<%End If%>
<!-- add end Rev 10.12.9 -->
			<tr align="left" height="22px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="120px" nowrap>
					<font color="white">店舗情報</font></td>
				<td  nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input type="radio" name="rdoOutput" value="0" onclick="ajControlTenpoInfo();" >出力あり
					<input type="radio" name="rdoOutput" value="1" onclick="ajControlTenpoInfo();" checked>出力なし
				</td></tr>
			<tr align="left" height="22px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="120px" nowrap>
					<font color="white">店舗情報出力項目</font></td>
				<td  nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" >
					<input type="radio" name="rdoOutputPtn" value="0" disabled>店舗ｺｰﾄﾞ
					<input type="radio" name="rdoOutputPtn" value="1" disabled>店舗名
					<input type="radio" name="rdoOutputPtn" value="2" checked disabled>店舗ｺｰﾄﾞ/店舗名
				</td></tr>
			<tr align="left" height="22px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="120px" nowrap>
					<font color="white">店舗情報出力方式</font></td>
				<td  nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input type="radio" name="rdoTuika" value="0" checked disabled onclick="ajControlTenpoInfo();">ﾍｯﾀﾞｰ出力
					<input type="radio" name="rdoTuika" value="1" disabled onclick="ajControlTenpoInfo();">項目追加出力
				</td></tr>
			<tr align="left" height="22px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="120px" nowrap>
					<font color="white">重複ﾒﾆｭｰ情報出力</font></td>
				<td  nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input type="radio" name="rdoMarge" value="0" checked >全て
					<input type="radio" name="rdoMarge" value="1" >ﾏｰｼﾞ　※重複情報は併合して出力
				</td></tr>
			<tr align="left" height="22px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="120px" nowrap>
					<font color="white">ｿｰﾄ順</font></td>
				<td  nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					店舗ｺｰﾄﾞ：<input type="text" name="txtSort1" value="1" style="width:20px;ime-mode:disabled" maxlength="1">&nbsp;
					ﾒﾆｭｰ部門ｺｰﾄﾞ：<input type="text" name="txtSort2" value="2" style="width:20px;ime-mode:disabled" maxlength="1">&nbsp;
					ﾒﾆｭｰｺｰﾄﾞ：<input type="text" name="txtSort3" value="3" style="width:20px;ime-mode:disabled" maxlength="1">
				</td></tr>
		</table>
		</br>
		絞込条件<br>
		<table border="1" cellspacing="1" cellpadding="1" width="500px"
			bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
			bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
			bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr align="left" height="22px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="120px" nowrap>
					<font color="white">対象日</font></td>
				<td  nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input type="text" name="selYear" value="" style="width:50px;ime-mode:disabled" maxlength="4">年
					<select name="selMonth" style="width:40px;">
						<option value=""></option>
<%
	for xLoop=1 to 12
		Response.Write "<option value=" & cfZeroFmt(xLoop,2) & ">" & xLoop & "</option>"
	next
%>
					</select>月
					<select name="selDay" style="width:40px;">
						<option value=""></option>
<%
	for xLoop=1 to 31
		Response.Write "<option value=" & cfZeroFmt(xLoop,2) & ">" & xLoop & "</option>"
	next
%>
					</select>日
				</td>
			</tr>
		</table>
	</td></tr>
	<tr height="25px"><td align="right" valign="top"><br>
		<input type="button" name="btnreset" style="width:80px;height:25px" value="リセット" onclick="<%=xReset%>">
	</tr></td>
	<tr height=""><td align="center" valign="top"><br>
		<input type="button" name="btnDownload" style="width:80px;height:25px" value="ダウンロード" onclick="<%=xDlBtn%>">
	</tr></td>
	</td></tr></table>
	</form>
	
</body>
</html>
<script language="javascript">
<!--
function ajControlTenpoInfo(){
	
	if (frmDLInfo.rdoOutput[0].checked){
		frmDLInfo.rdoOutputPtn[0].disabled=false;
		frmDLInfo.rdoOutputPtn[1].disabled=false;
		frmDLInfo.rdoOutputPtn[2].disabled=false;
		frmDLInfo.rdoTuika[0].disabled=false;
		frmDLInfo.rdoTuika[1].disabled=false;
		frmDLInfo.rdoMarge[0].disabled=true;
		frmDLInfo.rdoMarge[1].disabled=true;
	}else{
		frmDLInfo.rdoOutputPtn[0].disabled=true;
		frmDLInfo.rdoOutputPtn[1].disabled=true;
		frmDLInfo.rdoOutputPtn[2].disabled=true;
		frmDLInfo.rdoTuika[0].disabled=true;
		frmDLInfo.rdoTuika[1].disabled=true;
		frmDLInfo.rdoMarge[0].disabled=false;
		frmDLInfo.rdoMarge[1].disabled=false;
	}
	if (frmDLInfo.rdoTuika[0].checked && frmDLInfo.rdoTuika[0].disabled==false){
		frmDLInfo.txtSort1.disabled=true;
	}else{
		frmDLInfo.txtSort1.disabled=false;
	}	
	
}
function ajControlFileInfo(){
	if (frmDLInfo.rdoFileType[0].checked){
		frmDLInfo.txtSort3.disabled=false;
		frmDLInfo.selYear.disabled=false;
		frmDLInfo.selMonth.disabled=false;
		frmDLInfo.selDay.disabled=false;
//add sta Rev 10.12.9
		<%If apintOutputType = 1 Then%>
			frmDLInfo.rdoOutputType[0].disabled=false;
			frmDLInfo.rdoOutputType[1].disabled=false;
		<%End If%>
//add end Rev 10.12.9
	}else{
		frmDLInfo.txtSort3.disabled=true;
		frmDLInfo.selYear.disabled=true;
		frmDLInfo.selMonth.disabled=true;
		frmDLInfo.selDay.disabled=true;
//add sta Rev 10.12.9
		<%If apintOutputType = 1 Then%>
			frmDLInfo.rdoOutputType[0].checked=true;
			frmDLInfo.rdoOutputType[0].disabled=true;
			frmDLInfo.rdoOutputType[1].disabled=true;
			ajControlOutputType();
		<%End If%>
//add end Rev 10.12.9
	}
}

//add sta Rev 10.12.9
function ajControlOutputType(){
	if (frmDLInfo.rdoOutputType[0].checked){
	//CSV時
		frmDLInfo.rdoHeaderType[0].disabled=true;
		frmDLInfo.rdoHeaderType[1].disabled=true;
		frmDLInfo.rdoOutput[0].disabled=false;
		frmDLInfo.rdoOutput[1].disabled=false;
		frmDLInfo.rdoOutputPtn[0].disabled=false;
		frmDLInfo.rdoOutputPtn[1].disabled=false;
		frmDLInfo.rdoOutputPtn[2].disabled=false;
		frmDLInfo.rdoTuika[0].disabled=false;
		frmDLInfo.rdoTuika[1].disabled=false;
		frmDLInfo.rdoMarge[0].disabled=false;
		frmDLInfo.rdoMarge[1].disabled=false;
		frmDLInfo.txtSort1.disabled=false;
		frmDLInfo.txtSort2.disabled=false;
		frmDLInfo.txtSort3.disabled=false;
		ajControlTenpoInfo();
	}else{
	//固定長時
		frmDLInfo.rdoHeaderType[0].disabled=false;
		frmDLInfo.rdoHeaderType[1].disabled=false;
		frmDLInfo.rdoOutput[0].disabled=true;
		frmDLInfo.rdoOutput[1].disabled=true;
		frmDLInfo.rdoOutputPtn[0].disabled=true;
		frmDLInfo.rdoOutputPtn[1].disabled=true;
		frmDLInfo.rdoOutputPtn[2].disabled=true;
		frmDLInfo.rdoTuika[0].disabled=true;
		frmDLInfo.rdoTuika[1].disabled=true;
		frmDLInfo.rdoMarge[0].disabled=true;
		frmDLInfo.rdoMarge[1].disabled=true;
		frmDLInfo.txtSort1.disabled=true;
		frmDLInfo.txtSort2.disabled=true;
		frmDLInfo.txtSort3.disabled=true;
		frmDLInfo.rdoMarge[0].checked=true;
	}
}

//固定長時、店舗数ﾁｪｯｸ
function ajChkTenpoCnt(jCnt){
	if (frmDLInfo.rdoOutputType[1].checked){
		if (jCnt > 1){
			alert('複数店舗選択の場合は、ﾌｧｲﾙ出力形式が固定長での出力ができません。\n1店舗のみ選択しなおしてください。');
			return false;
		}
	}
	return true;
}
//add end Rev 10.12.9

function ajDownload(){
	
	if (frmDLInfo.selYear.value!="" || frmDLInfo.selMonth.value!="" || frmDLInfo.selDay.value!=""){
	<%csChkDate "frmDLInfo.selYear","frmDLInfo.selMonth","frmDLInfo.selDay"%>
	}
	
	if (frmDLInfo.txtSort1.value!="" && frmDLInfo.txtSort1.disabled==false){
		if (csFuncIsCode(frmDLInfo.txtSort1)==false) {return}
	}
	if (frmDLInfo.txtSort2.value!="" && frmDLInfo.txtSort2.disabled==false){
		if (csFuncIsCode(frmDLInfo.txtSort2)==false) {return}
	}
	if (frmDLInfo.txtSort3.value!="" && frmDLInfo.txtSort3.disabled==false){
		if (csFuncIsCode(frmDLInfo.txtSort3)==false) {return}
	}
	<%If apintOutputType = 1 Then%>
	if ((frmDLInfo.rdoOutput[0].checked == true) && (frmDLInfo.rdoOutputType[0].checked == true)) {
	<%Else%>
	if (frmDLInfo.rdoOutput[0].checked == true) {
	<%End If%>
		alert("アップロードのフォーマットと異なります\nアップロードの際は不要な項目は削除してください");
	}
	frmDLInfo.btnDownload.disabled=true;
	ajOpenWin();
	frmDLInfo.submit();
}

<% call csFuncIsCode  %>
// サブウィンドウ
var subWin;
// サブウィンドウをポップアップで開く
function ajOpenWin()
{
	ajWindowClose();
	var url;
	var name;
	var style;
	
	url = '';
	
	name = 'StatusWin';
	
	var screenh=(parent.window.screen.height-100)/2;
	var screenw=(parent.window.screen.width-400)/2;
	
	style = 'width=400,height=100'
	style = style + ',left=' + screenw + ',top=' + screenh;
	style = style + ',toolbar=no,menubar=no,';
	style = style + ',scrollbar=no,status=no,location=no,resizable=no';
	
	subWin = window.open(url, name, style);
}
// サブウィンドウを閉じる
function ajWindowClose()
{
	if (subWin!=null) {
		if (!subWin.closed) {
			subWin.close();
		}
		subWin = null;
	}
}

//-->
</script>
<%
end sub
%>

<%
Sub asErrorHtml(xMsgCd)
'************************************************************************
'*  関数名　　: asErrorHtml() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰﾒｯｾｰｼﾞを表示
'*  引数　　　: xMsgCd:ｴﾗｰﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/12/09 Rev 10.12.9 新規作成　by 神田
'************************************************************************
Dim xErrMsg

	Select Case xMsgCd
		Case 9
			xErrMsg = "データベース接続に失敗しました"
		Case SQL_NG
			xErrMsg = "処理がタイムアウトになりました</br>時間をおいて再度実行してください"
	End Select
%>
<body>
<!--	<table width="100%" height="100%">
	<tr align="center">
	<td>-->
	<center>
		<table width="100%" height="100%">
		<tr>
			<td align="center" valign="center">
				<font color="red"><strong><%=xErrMsg%></strong></font>
			</td>
		</tr>
		</table>
	<center>
<!--	</td>
	</tr>
	</table>-->
</body>
</html>
<%
end sub
%>