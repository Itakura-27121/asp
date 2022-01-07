<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名　: kensaku.asp
'*  機能概要　　: 検索画面を表示
'*  備考　　　　:
'*  更新履歴　　: 2011/05/27 Ver 001 版数を001とする by 神田
'*  更新履歴　　: Rev 12.9.3 入力区分=棚卸のとき対象日の未来日付を不可とする by 酒匂
'*  更新履歴　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/calender.js"></script>
<link rel="StyleSheet" type="text/css" href="<%= P_CON_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//入力詳細のﾃﾞｰﾀ
var jNyuryokuValue
var jNyuryokuText

//入力詳細ﾃﾞｰﾀ設定関数
function asSetNyuryokuValue(vRdoValue){

	switch (vRdoValue){

	case '0':
	case '1':
	case '2':
	case '3':
		jNyuryokuValue = new Array(1);
		jNyuryokuText  = new Array(1);
		jNyuryokuValue[0] = 0
		jNyuryokuText[0]  = '入庫'
		jNyuryokuValue[1] = 9
		jNyuryokuText[1]  = 'その他の入庫'
		break;

	case '4':
		jNyuryokuValue = new Array(2);
		jNyuryokuText  = new Array(2);
		jNyuryokuValue[0] = 2
		jNyuryokuText[0]  = 'メーカー返品'
		jNyuryokuValue[1] = 3
		jNyuryokuText[1]  = '廃棄'
		jNyuryokuValue[2] = 9
		jNyuryokuText[2]  = 'その他の出庫'
		break;

	default:
		jNyuryokuValue = new Array(0);
		jNyuryokuText  = new Array(0);
		jNyuryokuValue[0] = 0
		jNyuryokuText[0]  = '選択無し'
	}
}

//入力詳細ｾﾚｸﾄﾎﾞｯｸｽ設定関数
function asSetNyuryokuSelect(vRdoValue){
var jIdx
var jSelObjct = document.frmKensaku.selNyuryoku;

	asSetNyuryokuValue(vRdoValue);

	//selectboxの初期化
	jSelObjct.length = 0;

	for (jIdx = 0; jIdx < jNyuryokuValue.length; jIdx++){
		jSelObjct.length = jSelObjct.length + 1;
		jSelObjct[jSelObjct.length - 1].value = jNyuryokuValue[jIdx];
		jSelObjct[jSelObjct.length - 1].text  = jNyuryokuText[jIdx];
	}
	
	if (jNyuryokuValue.length == 0){
		document.frmKensaku.selNyuryoku.length = 1;
		document.frmKensaku.selNyuryoku[0].value = jNyuryokuValue[0];
		document.frmKensaku.selNyuryoku[0].text  = jNyuryokuText[0];
	}
}

//表示条件disable制御
function asSetHyoujiDisable(vFlg){

var jIdx;
	for (jIdx=0; jIdx<document.frmKensaku.rdoHyoujiJouken.length; jIdx++){

		if (vFlg==true){
		    document.frmKensaku.rdoHyoujiJouken[jIdx].setAttribute("disabled", true);
		}else{
		    document.frmKensaku.rdoHyoujiJouken[jIdx].removeAttribute("disabled");
		}
	}
}

//伝票番号disabled制御
function asSetDenpyoDisable(vFlg){

	if (vFlg==true){
	    document.frmKensaku.txtDenpyouNoFrom.setAttribute("disabled", true);
	    document.frmKensaku.txtDenpyouNoTo.setAttribute("disabled", true);
	}else{
	    document.frmKensaku.txtDenpyouNoFrom.removeAttribute("disabled");
	    document.frmKensaku.txtDenpyouNoTo.removeAttribute("disabled");
	}
}

//理論在庫数ｾﾞﾛﾁｪｯｸﾎﾞｯｸｽdisabled制御
function asSetRironZaikoZeroDisable(vFlg){

	if (vFlg==true){
		//ﾘｾｯﾄしてdisabled
		document.frmKensaku.chkRironZaikoZero.checked = false;
		document.frmKensaku.chkRironZaikoZero.setAttribute("disabled", true);
	}else{
	    document.frmKensaku.chkRironZaikoZero.removeAttribute("disabled");
	}
}

//入力区分ﾗｼﾞｵﾎﾞﾀﾝ制御設定
function asSetNyuryokuKbn(vRdoValue){

	//表示条件制御処理
	if (vRdoValue=='1' || vRdoValue=='3' || vRdoValue=='6'){
		asSetHyoujiDisable(true);
	}else{
		asSetHyoujiDisable(false);
	}

	//ｾﾚｸﾄﾎﾞｯｸｽ変更処理
	asSetNyuryokuSelect(vRdoValue);
	
	//伝票番号制御処理
	if (vRdoValue=='6'){
		//引当変更
		asSetDenpyoDisable(false);
	}else{
		//それ以外
		asSetDenpyoDisable(true);
	}
	
	//理論在庫数ｾﾞﾛﾁｪｯｸﾎﾞｯｸｽ制御処理
	if (vRdoValue=='4' || vRdoValue=='5'){
		//出庫・棚卸
		asSetRironZaikoZeroDisable(false);
	}else{
		//それ以外
		asSetRironZaikoZeroDisable(true);
	}

	//hidden値設定
	document.frmKensaku.hidNyuryokuKbn.value = vRdoValue;
}

//曜日名表示
function asGetTaishouDayName()
{
	<% csGetDayname "document.frmKensaku.selTaishouYear", _
					"document.frmKensaku.selTaishouMonth", _
					"document.frmKensaku.selTaishouDate","idTaishouDay" %>
}

//表示件数Cookie設定
function asSetCookie()
{
	csSetCookie("DefaultKensu",document.frmKensaku.selHyojiKensuList.value);
}
//デフォルト表示順設定
function asGetCookie()
{
	var jValue = csGetCookie("DefaultKensu");
	if (jValue==""){jValue=10}
	document.frmKensaku.selHyojiKensuList.value=jValue;
}


//入力ﾁｪｯｸ処理
//vPhase 0:通常検索 / 1:未確定検索
function afInputCheck(vPhase){

	if (vPhase==1){
	//未確定検索時ﾁｪｯｸ
		if (afChkMikakutei()==false){return false};
	}

	/*対象日*/
	//日付妥当性
	<% csChkDate "document.frmKensaku.selTaishouYear", _
				 "document.frmKensaku.selTaishouMonth", _
				 "document.frmKensaku.selTaishouDate" %>

	//棚卸時、未来日付不可 Rev 12.9.3
	if (frmKensaku.hidNyuryokuKbn.value == 5 ){
		if (frmKensaku.selTaishouYear.value + "/" + frmKensaku.selTaishouMonth.value + "/" + frmKensaku.selTaishouDate.value > "<%=Format(now,"yyyy/mm/dd")%>"){
			alert("入力区分が「棚卸」の場合は、未来の日付は指定できません");
			document.frmKensaku.selTaishouYear.focus();
			return false;
		}
	}

	/*食材CD*/
	//全角→半角
	csFuncToHankaku(document.frmKensaku.txtShokuCdFrom);
	csFuncToHankaku(document.frmKensaku.txtShokuCdTo);
	//英数値ﾁｪｯｸ
	if (csFuncChkSyokuzaiCd(document.frmKensaku.txtShokuCdFrom,'食材コード',true)==false){return false};
	if (csFuncChkSyokuzaiCd(document.frmKensaku.txtShokuCdTo,'食材コード',true)==false){return false};
	//桁数ﾁｪｯｸ
	if (csFuncChkLength(document.frmKensaku.txtShokuCdFrom,13)==false){return false};
	if (csFuncChkLength(document.frmKensaku.txtShokuCdTo,13)==false){return false};
	//大小ﾁｪｯｸ
	//if (csFuncNumcompare(document.frmKensaku.txtShokuCdFrom,document.frmKensaku.txtShokuCdTo)==false){return false;};
	if (document.frmKensaku.txtShokuCdFrom.value!='' && document.frmKensaku.txtShokuCdTo.value!=''){
		if (document.frmKensaku.txtShokuCdFrom.value>document.frmKensaku.txtShokuCdTo.value){
			alert("範囲指定が誤っています");
			document.frmKensaku.txtShokuCdFrom.focus();
			return false;}
	}

	/*食材名称*/
	//Byteﾁｪｯｸ
	if (csFuncChkLength(document.frmKensaku.txtShokuName,50)==false){return false};
	//SQLﾁｪｯｸ(不正文字が入力されてないか)
	if (csFuncChkSQL(document.frmKensaku.txtShokuName)==false){return false};

	/*賞味期限*/
	//年を全角→半角
	csFuncToHankaku(document.frmKensaku.txtShoumiYear);
	//年の数値ﾁｪｯｸ
	if (csFuncIsCode(document.frmKensaku.txtShoumiYear)==false){return false};
	//年の桁数ﾁｪｯｸ
	if (csFuncChkLength(document.frmKensaku.txtShoumiYear,4)==false){return false};
	//日付が入力されている場合
	if (document.frmKensaku.txtShoumiYear.value != '' || document.frmKensaku.selShoumiMonth.value != '99' || document.frmKensaku.selShoumiDate.value != '99'){
		//日付妥当性
		<% csChkDate "document.frmKensaku.txtShoumiYear", _
					 "document.frmKensaku.selShoumiMonth", _
					 "document.frmKensaku.selShoumiDate" %>
	}

	/*ﾛｯﾄ番号*/
	//全角→半角
	csFuncToHankaku(document.frmKensaku.txtLotNoFrom);
	csFuncToHankaku(document.frmKensaku.txtLotNoTo);
	//SQL不正文字ﾁｪｯｸ
	csFuncChkSQL(document.frmKensaku.txtLotNoFrom);
	csFuncChkSQL(document.frmKensaku.txtLotNoTo);
	//英数値ﾁｪｯｸ
	if (csFuncChkSyokuzaiCd(document.frmKensaku.txtLotNoFrom,'ロット番号',true)==false){return false};
	if (csFuncChkSyokuzaiCd(document.frmKensaku.txtLotNoTo,'ロット番号',true)==false){return false};
	//桁数ﾁｪｯｸ
	if (csFuncChkLength(document.frmKensaku.txtLotNoFrom,20)==false){return false};
	if (csFuncChkLength(document.frmKensaku.txtLotNoTo,20)==false){return false};
	//大小ﾁｪｯｸ
	//if (csFuncNumcompare(document.frmKensaku.txtLotNoFrom,document.frmKensaku.txtLotNoTo)==false){return false;};
	if (document.frmKensaku.txtLotNoFrom.value!='' && document.frmKensaku.txtLotNoTo.value!=''){
		if (document.frmKensaku.txtLotNoFrom.value>document.frmKensaku.txtLotNoTo.value){
			alert("範囲指定が誤っています");
			document.frmKensaku.txtLotNoFrom.focus();
			return false;}
	}
	/*伝票番号*/
	//引当変更以外は伝票番号をﾘｾｯﾄ
	if (document.frmKensaku.hidNyuryokuKbn.value!='6'){
		document.frmKensaku.txtDenpyouNoFrom.value = '';
		document.frmKensaku.txtDenpyouNoTo.value = '';
	}
	//全角→半角
	csFuncToHankaku(document.frmKensaku.txtDenpyouNoFrom);
	csFuncToHankaku(document.frmKensaku.txtDenpyouNoTo);
	//数値ﾁｪｯｸ
	if (csFuncIsCode(document.frmKensaku.txtDenpyouNoFrom)==false){return false};
	if (csFuncIsCode(document.frmKensaku.txtDenpyouNoTo)==false){return false};
	//桁数ﾁｪｯｸ
	if (csFuncChkLength(document.frmKensaku.txtDenpyouNoFrom,8)==false){return false};
	if (csFuncChkLength(document.frmKensaku.txtDenpyouNoTo,8)==false){return false};
	//大小ﾁｪｯｸ
	if (csFuncNumcompare(document.frmKensaku.txtDenpyouNoFrom,document.frmKensaku.txtDenpyouNoTo)==false){return false;};

	/*Phaseの設定*/
	document.frmKensaku.hidPhase.value = vPhase;
	document.frmKensaku.hidMikakuteiFlg.value = vPhase;

	return true;
}

//未確定検索時ﾁｪｯｸ処理
function afChkMikakutei(){

	if (document.frmKensaku.hidNyuryokuKbn.value!='0'){
		alert('入力区分は、入庫追加を選択してください');
		return false;
	}
	return true;
}

var subWin
//ｳｨﾝﾄﾞｳｸﾛｰｽﾞ処理
function asCloseSubWindow(){

	if (subWin==null){return;}
	if (subWin.closed){
		return;
	}else{
		subWin.close();
	}
}

<%
	Call csFuncChkSyokuzaiCd
	Call csFuncNumcompare
	Call csFuncChkLength
	Call csFuncIsCode
	Call csFuncToHankaku
	Call csFuncChkSQL
%>

-->
</script>
</head>

<%
'変数宣言
Dim aplngLoginCd	'ﾛｸﾞｲﾝ企業(仕入先)CD
Dim apstrKigyo()	'企業ﾃﾞｰﾀ
Dim aplngKigyoCnt	'企業検索結果数
Dim apstrShiire()	'仕入先ﾃﾞｰﾀ
Dim aplngShiireCnt	'仕入先検索結果数


Call csGetCookie
Call csSetCookie
Call csOpenSiireZaikoSubWin()
Call csOpenKigyoZaikoSubWin()

	Call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************

	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	aplngLoginCd = Session("wk_ComCD")		'ﾛｸﾞｲﾝ企業(仕入先)CD

	If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
		'仕入先ﾛｸﾞｲﾝ時
		If Not afGetKigyoData() Then Exit Sub
	Else
		'企業ﾛｸﾞｲﾝ時
		If Not afGetShiireData() Then Exit Sub
	End If

	'HTML作成
	Call asMakeHTML
	
End Sub
%>

<%
Function afGetKigyoData()
'************************************************************************
'*  関数名　　: Function afGetKigyoData()
'*  版数　　　: 001
'*  機能概要　: 企業ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql

	afGetKigyoData = False

	xSql = ""
	xSql = xSql & " SELECT M_企業仕入先.企業CD,M_企業.企業略称"
	xSql = xSql & "   FROM M_企業仕入先"
	xSql = xSql & "  INNER JOIN M_企業"
	xSql = xSql & "     ON M_企業仕入先.企業CD = M_企業.企業CD"
	xSql = xSql & "  INNER JOIN M_食材在庫情報_卸"
	xSql = xSql & "     ON M_企業仕入先.企業CD = M_食材在庫情報_卸.企業CD"
	xSql = xSql & "    AND M_企業仕入先.仕入先CD = M_食材在庫情報_卸.業者CD"
	xSql = xSql & "  INNER JOIN M_取引設定"
	xSql = xSql & "     ON M_企業仕入先.企業CD = M_取引設定.企業CD"
	xSql = xSql & "    AND M_企業仕入先.仕入先CD = M_取引設定.仕入先CD"
	xSql = xSql & "  WHERE M_企業仕入先.仕入先CD = " & aplngLoginCd
	xSql = xSql & "    AND M_食材在庫情報_卸.在庫管理区分1 <> 0"
	xSql = xSql & "    AND M_取引設定.卸在庫管理使用区分 = 1"
	xSql = xSql & "  GROUP BY M_企業仕入先.企業CD,M_企業.企業略称"
	Select Case cfMkArraySearchData(xSql, aplngKigyoCnt, apstrKigyo, True)
		Case SQL_NG
			Call csOutputLogTxt(Err.number, "afGetKigyoData(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asErrorHTML(99)
			Exit Function
		Case SQL_DATA_NONE
			Call asErrorHTML(1)
			Exit Function
		Case SQL_SUCCESS
	End Select

	afGetKigyoData = True

End Function
%>

<%
Function afGetShiireData()
'************************************************************************
'*  関数名　　: Function afGetShiireData()
'*  版数　　　: 001
'*  機能概要　: 仕入先ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql

	afGetShiireData = False

	xSql = ""
	xSql = xSql & " SELECT M_企業仕入先.仕入先CD,M_企業仕入先.仕入先略称"
	xSql = xSql & "   FROM M_企業仕入先"
	xSql = xSql & "  INNER JOIN M_食材在庫情報_卸"
	xSql = xSql & "     ON M_企業仕入先.企業CD = M_食材在庫情報_卸.企業CD"
	xSql = xSql & "    AND M_企業仕入先.仕入先CD = M_食材在庫情報_卸.業者CD"
	xSql = xSql & "  INNER JOIN M_取引設定"
	xSql = xSql & "     ON M_企業仕入先.企業CD = M_取引設定.企業CD"
	xSql = xSql & "    AND M_企業仕入先.仕入先CD = M_取引設定.仕入先CD"
	xSql = xSql & "  WHERE M_企業仕入先.企業CD = " & aplngLoginCd
	xSql = xSql & "    AND M_食材在庫情報_卸.在庫管理区分1 <> 0"
	xSql = xSql & "    AND M_取引設定.卸在庫管理使用区分 = 1"
	xSql = xSql & "  GROUP BY M_企業仕入先.仕入先CD,M_企業仕入先.仕入先略称"
	Select Case cfMkArraySearchData(xSql, aplngShiireCnt, apstrShiire, True)
		Case SQL_NG
			Call csOutputLogTxt(Err.number, "afGetShiireData(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asErrorHTML(99)
			Exit Function
		Case SQL_DATA_NONE
			Call asErrorHTML(1)
			Exit Function
		Case SQL_SUCCESS
	End Select	
	
	afGetShiireData = True

End Function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML()
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xIdx
Dim xSystemDate

	'ｼｽﾃﾑ日付
	xSystemDate = Format(now(),"yyyy/mm/dd")

%>
<!--HTML本文開始-->
<body onload="asSetNyuryokuKbn('0');asGetTaishouDayName();asGetCookie();" onunload="asCloseSubWindow();" style="margin:0px; padding:0px;">

<%'*****カレンダーページ*******************************************%>
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
</div>
<div id="divCalender" height="100%" align="center" style="display:none; width:350px; z-index:3;position:absolute; top:0px; background-color:white;">
</div>

    <form action="meisai.asp" method="post" name="frmKensaku" target="fraMeisai" onsubmit="return false">
    <input type="hidden" name="hidPhase" value="0">
    <input type="hidden" name="hidMikakuteiFlg" value="0">
	<div id="divMain" style="margin:5px;">
	<!--検索条件-->
	<table width="680px" border="1" cellspacing="1" cellpadding="2" align="center"
		bordercolor="<%= P_CON_TABLE_BORDERCOLOR %>" 
		bordercolordark="<%= P_CON_TABLE_BORDERCOLORDARK %>"
		bordercolorlight="<%= P_CON_TABLE_BORDERCOLORLIGHT %>">
		
		<!--検索結果表示件数-->
		<tr>
			<td nowrap width="100px" bgcolor="<%= P_CON_TABLE_TITLE %>">
				<font color="white">表示件数</font>
			</td>
			<td nowrap width="340px" bgcolor="<%= P_CON_TABLE_FIELD %>" colspan="2">
				<select id="idHyojiKensuList" name="selHyojiKensuList" style="width:45px">
					<option value=5>5</option>
					<option value=10 selected>10</option>
					<option value=15>15</option>
					<option value=20>20</option>
					<option value=25>25</option>
				</select>
				<font color="black">件</font>
			</td>
			<td nowrap width="*" bgcolor="<%= P_CON_TABLE_FIELD %>">
				<input type="button" value="入力リセット" style="height:20x; width:80px" id="idReset" name="btnReset"
				 onclick="reset();asCloseSubWindow();asSetNyuryokuKbn('0');asGetTaishouDayName();asGetCookie();">
			</td>
		</tr>
		<!--入力区分-->
		<tr>
			<td nowrap width="100px" bgcolor="<%= P_CON_TABLE_TITLE %>">
				<font color="white">入力区分</font>
			</td>
			<td nowrap width="*" bgcolor="<%= P_CON_TABLE_FIELD %>" colspan="3">
				<input type="radio" name="rdoNyuryokuKbn" value="0" id="idNyuryoku_0" onclick="asSetNyuryokuKbn(this.value);" checked>
				<label for="idNyuryoku_0">入庫追加</label>
				<input type="radio" name="rdoNyuryokuKbn" value="1" id="idNyuryoku_1" onclick="asSetNyuryokuKbn(this.value);">
				<label for="idNyuryoku_1">入庫更新</label>
				<input type="radio" name="rdoNyuryokuKbn" value="2" id="idNyuryoku_2" onclick="asSetNyuryokuKbn(this.value);">
				<label for="idNyuryoku_2">入庫予定追加</label>
				<input type="radio" name="rdoNyuryokuKbn" value="3" id="idNyuryoku_3" onclick="asSetNyuryokuKbn(this.value);">
				<label for="idNyuryoku_3">入庫予定更新</label>
				<input type="radio" name="rdoNyuryokuKbn" value="4" id="idNyuryoku_4" onclick="asSetNyuryokuKbn(this.value);">
				<label for="idNyuryoku_4">出庫</label>
				<input type="radio" name="rdoNyuryokuKbn" value="5" id="idNyuryoku_5" onclick="asSetNyuryokuKbn(this.value);">
				<label for="idNyuryoku_5">棚卸</label>
				<input type="radio" name="rdoNyuryokuKbn" value="6" id="idNyuryoku_6" onclick="asSetNyuryokuKbn(this.value);">
				<label for="idNyuryoku_6">引当変更</label>
				<input type="hidden" name="hidNyuryokuKbn" value="0">
			</td>
		</tr>
		<!--入力詳細-->
		<tr>
			<td nowrap width="100px" bgcolor="<%= P_CON_TABLE_TITLE %>">
				<font color="white">入力詳細</font>
			</td>
			<td nowrap width="240px" bgcolor="<%= P_CON_TABLE_FIELD %>">
				<select size="1" name="selNyuryoku" style="height:20px; width:110px;">
				</select>
				<input type="checkbox" name="chkRironZaikoZero" id="idChkRironZaikoZero" value="1"><label for="idChkRironZaikoZero">理論数０を含む</label>
			</td>
		<!--表示条件-->
			<td nowrap width="100px" bgcolor="<%= P_CON_TABLE_TITLE %>">
				<font color="white">表示条件</font>
			</td>
			<td nowrap width="240px" bgcolor="<%= P_CON_TABLE_FIELD %>">
				<input type="radio" id="idHyouji_0" name="rdoHyoujiJouken" value="0" onclick="document.frmKensaku.hidHyoujiJouken.value = this.value;" checked>
				<label for="idHyouji_0">全て</label>
				<input type="radio" id="idHyouji_1" name="rdoHyoujiJouken" value="1" onclick="document.frmKensaku.hidHyoujiJouken.value = this.value;">
				<label for="idHyouji_1">入力済み</label>
				<input type="radio" id="idHyouji_2" name="rdoHyoujiJouken" value="2" onclick="document.frmKensaku.hidHyoujiJouken.value = this.value;">
				<label for="idHyouji_2">未入力</label>
				<input type="hidden" name="hidHyoujiJouken" value="0">
			</td>
		</tr>
		<!--対象日-->
		<tr>
			<td nowrap width="100px" bgcolor="<%= P_CON_TABLE_TITLE %>">
				<font color="white">対象日</font>
			</td>
			<td nowrap width="*" bgcolor="<%= P_CON_TABLE_FIELD %>" colspan="3">
				<select size="1" name="selTaishouYear" id="idTaihouYear" style="height:20px; width:55px;" onchange="asGetTaishouDayName();">
<%			For xIdx = Cint(Left(xSystemDate,4))-1 To Cint(Left(xSystemDate,4))+1
				If xIdx = Cint(Left(xSystemDate,4)) Then%>
					<option value="<%= xIdx%>" selected><%= xIdx%></option>
<%				Else%>
					<option value="<%= xIdx%>"><%= xIdx%></option>
<%				End If
			Next%>
				</select>年
				<select size="1" name="selTaishouMonth" id="idTaishouMonth" style="height:20px; width:40px;" onchange="asGetTaishouDayName();">
<%			For xIdx = 1 To 12
				If xIdx = Cint(Mid(xSystemDate,6,2)) Then%>
					<option value="<%= Right("0" & xIdx,2)%>" selected><%= xIdx%></option>
<%				Else%>
					<option value="<%= Right("0" & xIdx,2)%>"><%= xIdx%></option>
<%				End If
			Next%>
				</select>月
				<select size="1" name="selTaishouDate" id="idTaishouDate" style="height:20px; width:40px;" onchange="asGetTaishouDayName();">
<%			For xIdx = 1 To 31
				If xIdx = Cint(Right(xSystemDate,2)) Then%>
					<option value="<%= Right("0" & xIdx,2)%>" selected><%= xIdx%></option>
<%				Else%>
					<option value="<%= Right("0" & xIdx,2)%>"><%= xIdx%></option>
<%				End If
			Next%>
				</select>日&nbsp;
				<font id="idTaishouDay"></font>&nbsp;&nbsp;
				<img src="../images/calender.gif" valign="middle" class="point imgCalender" alt="カレンダーを表示します" width="15" height="14"
				 onclick="csSetCalender('idTaihouYear','idTaishouMonth','idTaishouDate','対象日',null,asGetTaishouDayName,'<%=Cint(Left(xSystemDate,4))-1%>','<%=Cint(Left(xSystemDate,4))+1%>');">
			</td>
		</tr>
<%	If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
	'仕入先ﾛｸﾞｲﾝ時 %>
		<!--企業名-->
		<tr>
			<td nowrap width="100px" bgcolor="<%= P_CON_TABLE_TITLE_SEARCH%>" style="cursor:pointer;"
			 onclick="csOpenKigyoZaikoSubWin('frmKensaku.selKigyo',<%= aplngLoginCd %>)">
				<table width="100%" border="0" cellpadding="0" cellspacing="0" style="padding:0; margin:0;">
				<tr>
					<td align="left">
						<font color="white">企業名</font>
					</td align="right">
					<td align="right">
						<img src="../images/megane.gif" width="17px" height="17px">
					</td>
					<td width="10px"></td>
				</tr>
				</table>
			</td>
			<td nowrap width="*" bgcolor="<%= P_CON_TABLE_FIELD %>" colspan="3">
				<select size="1" name="selKigyo" style="width:100%;">
					<%Call csMakeList(apstrKigyo,0,1,"NOSELECT",True,aplngKigyoCnt)%>
				</select>
			</td>
		</tr>
<%	Else
	'企業ﾛｸﾞｲﾝ時%>
		<!--仕入先名-->
		<tr>
			<td nowrap width="100px" bgcolor="<%= P_CON_TABLE_TITLE_SEARCH%>" style="cursor:pointer;"
			 onclick="csOpenSiireZaikoSubWin('frmKensaku.selShiire',<%= aplngLoginCd %>,'NOSELECT');">
				<table width="100%" border="0" cellpadding="0" cellspacing="0" style="padding:0; margin:0;">
				<tr>
					<td align="left">
						<font color="white">仕入先名</font>
					</td align="right">
					<td align="right">
						<img src="../images/megane.gif" width="17px" height="17px">
					</td>
					<td width="10px"></td>
				</tr>
				</table>
			</td>
			<td nowrap width="*" bgcolor="<%= P_CON_TABLE_FIELD %>" colspan="3">
				<select size="1" name="selShiire" style="width:100%;">
					<%Call csMakeList(apstrShiire,0,1,"NOSELECT",True,aplngShiireCnt)%>
				</select>
			</td>
		</tr>
<%	End If%>
		<!--食材コード-->
		<tr>
			<td nowrap width="100px" bgcolor="<%= P_CON_TABLE_TITLE %>">
				<font color="white">食材コード</font>
			</td>
			<td nowrap width="*" bgcolor="<%= P_CON_TABLE_FIELD %>" colspan="3">
				<input type="text" name="txtShokuCdFrom" style="width:100px; ime-mode:disabled;" maxlength="13">
				<font>～</font>
				<input type="text" name="txtShokuCdTo" style="width:100px; ime-mode:disabled;" maxlength="13">
			</td>
		</tr>
		<!--食材名-->
		<tr>
			<td nowrap width="100px" bgcolor="<%= P_CON_TABLE_TITLE %>">
				<font color="white">食材名</font>
			</td>
			<td nowrap width="*" bgcolor="<%= P_CON_TABLE_FIELD %>" colspan="3">
				＊<input type="text" name="txtShokuName" style="width:320px;" maxlength="50">＊
			</td>
		</tr>
		<!--賞味期限-->
		<tr>
			<td nowrap width="100px" bgcolor="<%= P_CON_TABLE_TITLE %>">
				<font color="white">賞味期限</font>
			</td>
			<td nowrap width="*" bgcolor="<%= P_CON_TABLE_FIELD %>" colspan="3">
				<input type="text" name="txtShoumiYear" id="idShoumiYear" style="height:20px; width:40px; ime-mode:disabled;" maxlength="4">
				年
				<select size="1" name="selShoumiMonth" id="idShoumiMonth" style="height:20px; width:40px;">
					<option value="99" selected></option>
<%				For xIdx = 1 To 12%>
					<option value="<%= Right("0" & xIdx,2)%>"><%= xIdx%></option>
<%				Next%>
				</select>月
				<select size="1" name="selShoumiDate" id="idShoumiDate" style="height:20px; width:40px;">
					<option value="99" selected></option>
<%				For xIdx = 1 To 31%>
					<option value="<%= Right("0" & xIdx,2)%>"><%= xIdx%></option>
<%				Next%>
				</select>日&nbsp;
				<img src="../images/calender.gif" valign="middle" class="point imgCalender" alt="カレンダーを表示します" width="15" height="14"
				 onclick="csSetCalender('idShoumiYear','idShoumiMonth','idShoumiDate','賞味期限',null,null,null,null);">
			</td>
		</tr>
		<!--ロット番号-->
		<tr>
			<td nowrap width="100px" bgcolor="<%= P_CON_TABLE_TITLE %>">
				<font color="white">ロット番号</font>
			</td>
			<td nowrap width="*" bgcolor="<%= P_CON_TABLE_FIELD %>" colspan="3">
				<input type="text" name="txtLotNoFrom" style="width:150px; ime-mode:disabled;" maxlength="20">
				<font>～</font>
				<input type="text" name="txtLotNoTo" style="width:150px; ime-mode:disabled;" maxlength="20">
			</td>
		</tr>
		<!--伝票番号-->
		<tr>
			<td nowrap width="100px" bgcolor="<%= P_CON_TABLE_TITLE %>">
				<font color="white">伝票番号</font>
			</td>
			<td nowrap width="*" bgcolor="<%= P_CON_TABLE_FIELD %>" colspan="3">
				<input type="text" name="txtDenpyouNoFrom" style="width:100px; ime-mode:disabled;" maxlength="8">
				<font>～</font>
				<input type="text" name="txtDenpyouNoTo" style="width:100px; ime-mode:disabled;" maxlength="8">
			</td>
		</tr>
	</table>
	</div>
	</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asErrorHTML(vErrorCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML()
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: vErrorCd : ｴﾗｰCD
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "error.asp?errorCd=<% = vErrorCd %>";
}
-->
</script>
<body OnLoad="GotoError();"></body>
<%
End Sub
%>
