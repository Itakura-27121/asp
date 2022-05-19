<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="ghf320common.asp"-->
<%
'************************************************************************
'*  ファイル名　	: kensaku.asp
'*  版数　　　　	: 001
'*  機能概要　　	: 検索部表示
'*  備考　　　　	:
'*  更新履歴		: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'*  更新履歴		: 2011/06/15 Rev 11.6.15 CK在庫対応  by 神田
'*                  : Rev 22.5.11 【保守対応】V2A9-374_卸在庫の画面遷移について(help-7811)  by 川上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ZAIKO_STYLESHEET %>">
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/calender.js"></script>
<script Language="JavaScript">
<!--

	//ブラウザの戻るボタンを無効化
	history.forward();

var subWin
//ｻﾌﾞｳｨﾝﾄﾞｳのｸﾛｰｽﾞ
function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}

//選択･入力値チェック
function afInputChk()
{	
	// 開いているサブウィンドウを閉じる
	asWindowClose();
	
	//対象日チェック
	if (afTaishobiChk()==false) {
		return false;
	}

	/*食材CD*/
	//全角→半角
	csFuncToHankaku(document.frmKensaku.txtSyokuzaiCd);
	//英数値ﾁｪｯｸ
	if (csFuncChkSyokuzaiCd(document.frmKensaku.txtSyokuzaiCd,'食材コード',true)==false){return false};
	//桁数ﾁｪｯｸ
	if (csFuncChkLength(document.frmKensaku.txtSyokuzaiCd,13)==false){return false};

	/*食材名称*/
	//Byteﾁｪｯｸ
	if (csFuncChkLength(document.frmKensaku.txtSyokuzai,50)==false){return false};
	//SQLﾁｪｯｸ(不正文字が入力されてないか)
	if (csFuncChkSQL(document.frmKensaku.txtSyokuzai)==false){return false};

	return true;
}

//対象日チェック
function afTaishobiChk()
{
	//日付の妥当性チェック
	<% csChkDate "document.frmKensaku.selYear_From","document.frmKensaku.selMonth_From","document.frmKensaku.selDay_From" %>
	if (document.frmKensaku.selYear_To.value!='' || document.frmKensaku.selMonth_To.value!='' || document.frmKensaku.selDay_To.value!='') {
		<% csChkDate "document.frmKensaku.selYear_To","document.frmKensaku.selMonth_To","document.frmKensaku.selDay_To" %>
		//大小比較チェック
		<% csDatecompare "document.frmKensaku.selYear_From","document.frmKensaku.selMonth_From","document.frmKensaku.selDay_From","document.frmKensaku.selYear_To","document.frmKensaku.selMonth_To","document.frmKensaku.selDay_To" %>	
	}
	return true;
}

//クッキー取得
function asjGetCookie(intCookieFlg)
{
	//※表示件数のみ初期表示時もCookieｾｯﾄする※
	//表示件数
	if (frmKensaku.selKensu[0] != undefined) {
		var xDisp = "";
		xDisp = csGetCookie('ghf320_kensu');
		if (xDisp == ''){xDisp = 10};
		frmKensaku.selKensu.value = xDisp;
	}

	//画面初期表示時は、クッキー値を無視
	if (intCookieFlg == undefined) {
		return true;
	}
	//仕入先
	if (frmKensaku.selSiiresaki[0] != undefined) {
		var xDisp = "";
		xDisp = csGetCookie('ghf320_siiresaki');
		frmKensaku.selSiiresaki.value = xDisp;
	}
	//営業所
	if (frmKensaku.selEigyosyo[0] != undefined) {
		var xDisp = "";
		xDisp = csGetCookie('ghf320_eigyosyo');
		frmKensaku.selEigyosyo.value = xDisp;
	}
	//企業名
	if (frmKensaku.selKigyo[0] != undefined) {
		var xDisp = "";
		xDisp = csGetCookie('ghf320_kigyo');
		frmKensaku.selKigyo.value = xDisp;
	}
	//食材大分類
	if (frmKensaku.selDaibunrui[0] != undefined) {
		var xDisp = "";
		xDisp = csGetCookie('ghf320_daibunrui');
		frmKensaku.selDaibunrui.value = xDisp;
	}
	//食材コード
	var xDisp = "";
	xDisp = csGetCookie('ghf320_syokuzaicd');
	if (xDisp != 'false') {
		frmKensaku.txtSyokuzaiCd.value = xDisp;
	}
	//食材コード条件
	if (frmKensaku.selSyokuzaiCd[0] != undefined) {
		var xDisp = "";
		xDisp = csGetCookie('ghf320_syokuzaijoken');
		frmKensaku.selSyokuzaiCd.value = xDisp;
	}
	//食材名
	var xDisp = "";
	xDisp = csGetCookie('ghf320_syokuzainame');
	if (xDisp != 'false') {
		frmKensaku.txtSyokuzai.value = xDisp;
	}
	//集計開始年
	if (frmKensaku.selYear_From[0] != undefined) {
		var xDisp = "";
		xDisp = csGetCookie('ghf320_yearfrom0');
		frmKensaku.selYear_From.value = xDisp;
	}
	//集計開始月
	if (frmKensaku.selMonth_From[0] != undefined) {
		var xDisp = "";
		xDisp = csGetCookie('ghf320_monthfrom0');
		frmKensaku.selMonth_From.value = xDisp;
	}
	//集計開始日
	if (frmKensaku.selDay_From[0] != undefined) {
		var xDisp = "";
		xDisp = csGetCookie('ghf320_dayfrom0');
		frmKensaku.selDay_From.value = xDisp;
	}
	//集計終了年
	var xDisp = "";
	xDisp = csGetCookie('ghf320_yearto0');
	if (xDisp != 'false') {
		frmKensaku.selYear_To.value = xDisp;
	}
	//集計終了月
	var xDisp = "";
	xDisp = csGetCookie('ghf320_monthto0');
	if (xDisp != 'false') {
		frmKensaku.selMonth_To.value = xDisp;
	}
	//集計終了日
	var xDisp = "";
	xDisp = csGetCookie('ghf320_dayto0');
	if (xDisp != 'false') {
		frmKensaku.selDay_To.value = xDisp;
	}
	//出力条件1
	if (frmKensaku.rdoHyojiZaiko[0] != undefined) {
		var xDisp = "";
		xDisp = csGetCookie('ghf320_outjoken1');
		if (xDisp == "0") {
			frmKensaku.rdoHyojiZaiko[0].checked = true
			frmKensaku.rdoHyojiZaiko[1].checked = false
			frmKensaku.rdoHyojiZaiko[2].checked = false
			frmKensaku.rdoHyojiZaiko[3].checked = false
		} else {
			if (xDisp == "1") {
				frmKensaku.rdoHyojiZaiko[0].checked = false
				frmKensaku.rdoHyojiZaiko[1].checked = true
				frmKensaku.rdoHyojiZaiko[2].checked = false
				frmKensaku.rdoHyojiZaiko[3].checked = false
			} else {
				if (xDisp == "2") {
					frmKensaku.rdoHyojiZaiko[0].checked = false
					frmKensaku.rdoHyojiZaiko[1].checked = false
					frmKensaku.rdoHyojiZaiko[2].checked = true
					frmKensaku.rdoHyojiZaiko[3].checked = false
				} else {
					frmKensaku.rdoHyojiZaiko[0].checked = false
					frmKensaku.rdoHyojiZaiko[1].checked = false
					frmKensaku.rdoHyojiZaiko[2].checked = false
					frmKensaku.rdoHyojiZaiko[3].checked = true
				}
			}
		}		
	}
	//出力条件2
	var xDisp = "";
	xDisp = csGetCookie('ghf320_outjoken2');
	if (xDisp == 'true') {
		frmKensaku.chkKanriKikangai.checked = true
	} else {
		frmKensaku.chkKanriKikangai.checked = false
	}		
	//出力条件3
	var xDisp = "";
	xDisp = csGetCookie('ghf320_outjoken3');
	if (xDisp == 'true') {
		frmKensaku.chkTokubaihin.checked = true
	} else {
		frmKensaku.chkTokubaihin.checked = false
	}		

	return true;

}

//クッキー保存
function asjSetCookie()
{
	//表示件数
	if (frmKensaku.selKensu[0] != undefined) {
		csSetCookie('ghf320_kensu', frmKensaku.selKensu.value);		
	}
	//仕入先
	if (frmKensaku.selSiiresaki[0] != undefined) {
		csSetCookie('ghf320_siiresaki', frmKensaku.selSiiresaki.value);		
	}
	//営業所
	if (frmKensaku.selEigyosyo[0] != undefined) {
		csSetCookie('ghf320_eigyosyo', frmKensaku.selEigyosyo.value);		
	}
	//企業名
	if (frmKensaku.selKigyo[0] != undefined) {
		csSetCookie('ghf320_kigyo', frmKensaku.selKigyo.value);		
	}
	//食材大分類
	if (frmKensaku.selDaibunrui[0] != undefined) {
		csSetCookie('ghf320_daibunrui', frmKensaku.selDaibunrui.value);		
	}
	//食材コード
	if (frmKensaku.txtSyokuzaiCd.value == '') {
		csSetCookie('ghf320_syokuzaicd', 'false');				
	} else {
		csSetCookie('ghf320_syokuzaicd', frmKensaku.txtSyokuzaiCd.value);			
	} 	
	//食材コード条件
	if (frmKensaku.selSyokuzaiCd[0] != undefined) {
		csSetCookie('ghf320_syokuzaijoken', frmKensaku.selSyokuzaiCd.value);		
	}
	//食材名
	if (frmKensaku.txtSyokuzai.value == '') {
		csSetCookie('ghf320_syokuzainame', 'false');				
	} else {
		csSetCookie('ghf320_syokuzainame', frmKensaku.txtSyokuzai.value);			
	} 	
	//集計開始年
	if (frmKensaku.selYear_From[0] != undefined) {
		csSetCookie('ghf320_yearfrom0', frmKensaku.selYear_From.value);		
	}
	//集計開始月
	if (frmKensaku.selMonth_From[0] != undefined) {
		csSetCookie('ghf320_monthfrom0', frmKensaku.selMonth_From.value);		
	}
	//集計開始日
	if (frmKensaku.selDay_From[0] != undefined) {
		csSetCookie('ghf320_dayfrom0', frmKensaku.selDay_From.value);		
	}
	//集計終了年
	if (frmKensaku.selYear_To.value == '') {
		csSetCookie('ghf320_yearto0', 'false');		
	} else {
		csSetCookie('ghf320_yearto0', frmKensaku.selYear_To.value);		
	}
	//集計終了月
	if (frmKensaku.selMonth_To.value == '') {
		csSetCookie('ghf320_monthto0', 'false');		
	} else {
		csSetCookie('ghf320_monthto0', frmKensaku.selMonth_To.value);		
	}
	//集計終了日
	if (frmKensaku.selDay_To.value == '') {
		csSetCookie('ghf320_dayto0', 'false');		
	} else {
		csSetCookie('ghf320_dayto0', frmKensaku.selDay_To.value);		
	}
	//出力条件1
	if (frmKensaku.rdoHyojiZaiko[0] != undefined) {
		if (frmKensaku.rdoHyojiZaiko[0].checked == true) {
			csSetCookie('ghf320_outjoken1',"0");
		} else {
			if (frmKensaku.rdoHyojiZaiko[1].checked == true) {
				csSetCookie('ghf320_outjoken1',"1");
			} else {
				if (frmKensaku.rdoHyojiZaiko[2].checked == true) {
					csSetCookie('ghf320_outjoken1',"2");
				} else {
					csSetCookie('ghf320_outjoken1',"3");
				}
			}
		}
	}
	//出力条件2
	csSetCookie('ghf320_outjoken2',frmKensaku.chkKanriKikangai.checked);
	//出力条件3
	csSetCookie('ghf320_outjoken3',frmKensaku.chkTokubaihin.checked);

}

//仕入先SelectBox変更時関数
function asSetEigyoSelect(){

	csChgSecondListValue(frmKensaku.selEigyosyo, frmKensaku.selSiiresaki.selectedIndex, null, false, false, valEigyosyo, txtEigyosyo, cntEigyosyo);
}

<%
Call csFuncToHankaku()
Call csFuncChkSyokuzaiCd()
Call csFuncChkLength()
Call csFuncChkSQL()
%>

//-->
</script>
</head>

<%
'変数宣言
Dim agstrSessionID					'セッションID
Dim agstrDateTime					'作成日時
Dim aglngLoginKigyoCd				'ログイン企業コード
Dim aglngLoginTenpoEigyosyoCd		'ログイン店舗営業所コード
Dim agstrSiiresakiDataTbl()			'仕入先保存配列
Dim agintSiiresakiDataCnt			'仕入先保存配列・件数
Dim agstrEigyosyoDataTbl()			'営業所保存配列
Dim agintEigyosyoDataCnt			'営業所保存配列・件数
Dim agblnEigyosyoResultFlg			'営業所検索結果フラグ
Dim agstrKigyoDataTbl()				'企業保存配列
Dim agintKigyoDataCnt				'企業保存配列・件数
Dim agstrDaibunruiDataTbl()			'食材大分類保存配列
Dim agintDaibunruiDataCnt			'食材大分類保存配列・件数
Dim agintError						'エラー処理コード
Dim agstrSysDate					'システム日付
	
	Call csSetCookie
	Call csGetCookie
	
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
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする by 土井
'************************************************************************
	
	agstrSessionID = Session.SessionID
	aglngLoginKigyoCd   = Session("wk_ComCD")
	aglngLoginTenpoEigyosyoCd   = Session("Wk_BrcCd")

	'システム日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)

	'データベース接続
	if Not(cfConnectDatabase) then 
		call csOutputLogTxt(err.number, "asMain(kensaku.asp):ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ " &  err.Description, "Error", Session("PROCID"))
		agintError=99
		call asErrorHTML
		exit sub
	end if

	Select Case Cstr(SESSION("wk_ComType"))
	Case CON_SIIRE				'仕入先ログイン時
		'検索条件の企業データ取得
		If (afGetKigyo = False) Then
			Call asErrorHTML
			Exit Sub
		End If
		'検索条件の営業所データ取得
		If (afGetEigyosyo = False) Then
			Call asErrorHTML
			Exit Sub
		End If

	Case CON_HONBU, CON_TENPO	'外食企業本部、店舗ログイン時
		'検索条件の仕入先データ取得
		If (afGetSiiresaki = False) Then
			Call asErrorHTML
			Exit Sub
		End If	
		'検索条件の営業所データ取得
		If (afGetEigyosyo = False) Then
			Call asErrorHTML
			Exit Sub
		End If		
		'検索条件の大分類データ取得
		If (afGetDaibunruiM = False) Then
			Call asErrorHTML
			Exit Sub
		End If
		'仕入先変更時の変数セット
		call csMoveArray(agstrSiiresakiDataTbl,cgintFirst)					'配列セット(仕入先)
		cgstrSecondValueNm	= "valEigyosyo"									'営業所リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm	= "txtEigyosyo"									'営業所リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntEigyosyo"									'営業所リスト組織上位毎カウント JAVA格納配列名
		call csMoveArray(agstrEigyosyoDataTbl,cgintSecond)					'配列セット(営業所)
		call csMakeSecondArray(SQL_SUCCESS,agintSiiresakiDataCnt,0,0,1,2)	'Java配列セット

	Case Else
		agintError = 90
		Call asErrorHTML
		Exit Sub	
	End Select

	'HTML作成
	Call asMakeHTML

    'データベース接続解除
	Call cfCloseDatabase
	
End Sub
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
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする by 土井
'************************************************************************
Dim xIndex	
Dim xChgSelEigyosyo
Dim xCommand
Dim xTenpoCd

	if cstr(SESSION("wk_ComType")) <> CON_SIIRE then
		'親子セレクトボックス
		Call csChgSecondListValue
		'営業所リストボックス作成
		xChgSelEigyosyo = "csChgSecondListValue(frmKensaku.selEigyosyo, frmKensaku.selSiiresaki.selectedIndex, null, false, false, valEigyosyo, txtEigyosyo, cntEigyosyo);"

		'仕入先検索ﾎﾟｯﾌﾟｱｯﾌﾟ引数
		If Cstr(SESSION("wk_ComType")) = CON_HONBU Then		
			'外食企業本部ログイン時
			xTenpoCd = "'NOSELECT'"
		Else
			'外食企業店舗ログイン時
			xTenpoCd = aglngLoginTenpoEigyosyoCd
		End If

	end if
	if Request("hidKensakuFlg") = "1" then
		xCommand = "frmCommand.submit();"
	else
		xCommand = ""
	end if
%>
	
<!--HTML本文開始-->
<% 	if cstr(SESSION("wk_ComType")) <> CON_SIIRE then	%>
<body onload="asjGetCookie(<%=Request("hidCookieFlg")%>);<%=xChgSelEigyosyo%>;asjGetCookie(<%=Request("hidCookieFlg")%>);<%=xCommand%>;" onunload="asWindowClose();" style="margin:5px; padding:0px;">
<%	else	%>
<body onload="asjGetCookie(<%=Request("hidCookieFlg")%>);<%=xCommand%>;" onunload="asWindowClose();" style="margin:5px; padding:0px;">
<%	end if	%>
<%'*****カレンダーページ*******************************************%>
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
</div>
<div id="divCalender" height="100%" align="center" style="display:none; width:350px; z-index:3;position:absolute; top:0px; background-color:white;">
</div>

<div id="divMain">
<form action="meisai.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">

	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="620px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = ZAIKO_TABLE_BORDERCOLOR %>" bordercolordark="<% = ZAIKO_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ZAIKO_TABLE_BORDERCOLORLIGHT %>">
		<!--表示件数-->
		<tr height="22px">
			<td width="100px" align="left" bgcolor="<% = ZAIKO_TABLE_TITLE %>">
				<font color="white">表示件数</font></td>
			<td width="420px" align="left" bgcolor="<% = ZAIKO_TABLE_FIELD %>">
				<select size="1" id="selKensu" name="selKensu" style="height:22px; width:50x;" onchange="">
				<option value="5">5</option>
				<option value="10" selected>10</option>
				<option value="15">15</option>
				<option value="20">20</option>
				<option value="25">25</option>
				<option value="50">50</option>
				<option value="100">100</option>
				</select><font color="black">&nbsp;件</font>
			</td>
			<td bgcolor="<% = ZAIKO_TABLE_FIELD %>" align=center>
				<input type="button" style="WIDTH: 100px" name="btnReset" value="入力リセット" onclick="reset();asjGetCookie(<%=Request("hidCookieFlg")%>);<%=xChgSelEigyosyo%>asjGetCookie(<%=Request("hidCookieFlg")%>);asWindowClose();">
			</td>
		</tr>

		<!--仕入先選択-->
		<% 	if cstr(SESSION("wk_ComType")) <> CON_SIIRE then '外食企業の場合、仕入先項目を表示	%>
		<tr>
			<td bgcolor="<% = ZAIKO_TABLE_TITLE_SEARCH %>" nowrap style="cursor:pointer;"
			 onclick="csOpenSiireZaikoSubWin('frmKensaku.selSiiresaki',<%= aglngLoginKigyoCd %>,<%= xTenpoCd %>,'asSetEigyoSelect()')">
				<table width="100%" border="0" cellpadding="0" cellspacing="0" style="padding:0; margin:0;">
				<tr>
					<td align="left">
						<font color="white">仕入先名</font>
					</td align="right">
					<td align="right">
						<img src="../images/megane.gif" width="17px" height="17px">
					</td>
				</tr>
				</table>
			</td>
			<td width="520px" bgcolor="<% = ZAIKO_TABLE_FIELD %>" colspan="2">
			<select size="1" id="selSiiresaki" name="selSiiresaki" style="width:395px" onchange="<%=xChgSelEigyosyo%>">
			<%	call csMakeList(agstrSiiresakiDataTbl,0,1,null,false, agintSiiresakiDataCnt)	%>
			</select>
			</td>
		</tr>		
		<%	else	%>
			<input type="hidden" name="selSiiresaki" value="<%=aglngLoginKigyoCd%>">	
		<%	end if	%>

		<!--営業所選択-->
		<tr>
			<td bgcolor="<% = ZAIKO_TABLE_TITLE %>" nowrap>
				<font color="white">営業所名</font>
			</td>
			<td width="520px" bgcolor="<% = ZAIKO_TABLE_FIELD %>" colspan="2">
		<% 	if cstr(SESSION("wk_ComType")) = CON_SIIRE then '仕入先の場合	%>
			<select size="1" id="selEigyosyo" name="selEigyosyo" style="width:395px">		
			<%	if agintEigyosyoDataCnt > 0 then	%>
				<option value="-9999" selected>全営業所</option>
				</option>
			<%	end if	%>
				<option value="0">設定なし</option>
				</option>
			<%
			for xIndex = 0 to agintEigyosyoDataCnt-1
			%>
			<%	if cstr(aglngLoginTenpoEigyosyoCd) = cstr(agstrEigyosyoDataTbl(0,xIndex)) then	%>
				<option value="<% = agstrEigyosyoDataTbl(0,xIndex) %>" selected><% = agstrEigyosyoDataTbl(1,xIndex) %>
				</option>
			<%	else	%>
				<option value="<% = agstrEigyosyoDataTbl(0,xIndex) %>"><% = agstrEigyosyoDataTbl(1,xIndex) %>
				</option>
			<%	end if	%>
			<%		
			next
			%>
		<%	else	'外食企業の場合	%>
			<select size="1" id="selEigyosyo" name="selEigyosyo" style="width:395px">		
			</select>		
		<%	end if	%>
			</td>
		</tr>		

		<!--企業選択-->
		<% 	if cstr(SESSION("wk_ComType")) = CON_SIIRE then '仕入先の場合、企業項目を表示	%>
		<tr>
			<td bgcolor="<% = ZAIKO_TABLE_TITLE_SEARCH %>" nowrap style="cursor:pointer;"
			 onclick="csOpenKigyoZaikoSubWin('frmKensaku.selKigyo',<%= aglngLoginKigyoCd %>)">
				<table width="100%" border="0" cellpadding="0" cellspacing="0" style="padding:0; margin:0;">
				<tr>
					<td align="left">
						<font color="white">企業名</font>
					</td align="right">
					<td align="right">
						<img src="../images/megane.gif" width="17px" height="17px">
					</td>
				</tr>
				</table>
			</td>
			<td width="520px" bgcolor="<% = ZAIKO_TABLE_FIELD %>" colspan="2">
			<select size="1" id="selKigyo" name="selKigyo" style="width:395px">
			<%	call csMakeList(agstrKigyoDataTbl,0,1,"NOSELECT",True, agintKigyoDataCnt)	%>
			</select>
			</td>
		</tr>		
		<%	else	%>
			<input type="hidden" name="selKigyo" value="<%=aglngLoginKigyoCd%>">	
		<%	end if	%>

		<!--食材大分類選択-->
		<% 	if cstr(SESSION("wk_ComType")) <> CON_SIIRE then '外食企業の場合、食材大分類項目を表示	%>
		<tr>
			<td bgcolor="<% = ZAIKO_TABLE_TITLE %>" nowrap>
				<font color="white">食材大分類</font>
			</td>
			<td width="520px" bgcolor="<% = ZAIKO_TABLE_FIELD %>" colspan="2">
			<select size="1" id="selDaibunrui" name="selDaibunrui" style="width:395px">
			<%	call csMakeList(agstrDaibunruiDataTbl,0,1,"NOSELECT",True, agintDaibunruiDataCnt)	%>
			</select>
			</td>
		</tr>	
		<%	else	%>
			<input type="hidden" name="selDaibunrui" value="NOSELECT">	
		<%	end if	%>

		<!--食材コード-->
		<tr>
			<td bgcolor="<% = ZAIKO_TABLE_TITLE %>" nowrap>
				<font color="white">食材コード</font>
			</td>
			<td width="520px" bgcolor="<% = ZAIKO_TABLE_FIELD %>" colspan="2">
				<input type="text" name="txtSyokuzaiCd" style="width:120px; text-align:right; ime-mode:disabled;" maxlength="13">
				<select size="1" id="selSyokuzaiCd" name="selSyokuzaiCd" style="width:130px;">
					<option value="0" selected>完全一致</option>
					<option value="1">前方一致</option>
					<option value="2">後方一致</option>
					</option>
				</select>
			</td>
		</tr>		

		<!--食材名-->
		<tr>
			<td bgcolor="<% = ZAIKO_TABLE_TITLE %>" nowrap>
				<font color="white">食材名</font>
			</td>
			<td width="520px" bgcolor="<% = ZAIKO_TABLE_FIELD %>" colspan="2">
				＊&nbsp;<input type="text" name="txtSyokuzai" style="width:370px;" maxlength="50">&nbsp;＊		
			</td>
		</tr>		

		<!--集計期間-->
		<tr>
			<td bgcolor="<% = ZAIKO_TABLE_TITLE %>" nowrap>
				<font color="white">集計期間</font>
			</td>
			<td width="520px" bgcolor="<% = ZAIKO_TABLE_FIELD %>" colspan="2" nowrap>
			<%	Call asSetSyukeiDay	%>
			</td>
		</tr>

		<!--出力条件-->
		<tr>
			<td bgcolor="<% = ZAIKO_TABLE_TITLE %>" rowspan="2">
				<font color="white">出力条件</font>
			</td>
			<td width="520px" bgcolor="<% = ZAIKO_TABLE_FIELD %>" colspan="2">
				<input name="rdoHyojiZaiko" type="radio" value="0" id="rdoHyojiZaiko_0">
					<label for="rdoHyojiZaiko_0">全て</label>&nbsp;&nbsp;&nbsp;&nbsp;
				<input name="rdoHyojiZaiko" type="radio" value="1" id="rdoHyojiZaiko_1" checked>
					<label for="rdoHyojiZaiko_1">在庫数 ｢0以下｣ を含まない</label>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
				<input name="rdoHyojiZaiko" type="radio" value="2" id="rdoHyojiZaiko_2">
					<label for="rdoHyojiZaiko_2">在庫数 ｢0｣ 以下</label>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
				<input name="rdoHyojiZaiko" type="radio" value="3" id="rdoHyojiZaiko_3">
					<label for="rdoHyojiZaiko_3">警告数以下</label>
			</td>
		</tr>
		<tr>
			<td width="520px" bgcolor="<% = ZAIKO_TABLE_FIELD %>" colspan="2">
				<input name="chkKanriKikangai" type="checkbox" id="chkKanriKikangai_1">
					<label for="chkKanriKikangai_1">在庫管理期間外食材を含む</label>
				&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
				<input name="chkTokubaihin" type="checkbox" id="chkTokubaihin_1">
					<label for="chkTokubaihin_1">特売品のみ表示</label>
			</td>
		</tr>
			<%	if Request("hidSessionDateTime") = "" then	%>
			<input type="hidden" name="hidSessionDateTime" value="<%=cfSetDatetime()%>">	
			<%	else	%>
			<input type="hidden" name="hidSessionDateTime" value="<%=Request("hidSessionDateTime")%>">	
			<%	end if	%>
			<input type="hidden" name="hidUpFlg" value="<%=Request("hidUpFlg")%>">
	</table>
	<%If Request("hidKensakuHoukou") <> "" Then%>
		<input type="hidden" name="hidKensakuHoukou" value="<%=Request("hidKensakuHoukou")%>">
	<%End If%>
	<%If Request("hidRcdNumber") <> "" Then%>
		<input type="hidden" name="hidRcdNumber" value="<%=Request("hidRcdNumber")%>">
	<%End If%>
</form>

<!-- コマンド部呼び出し -->
<form name="frmCommand" action="command.asp" target="fraCommand" method="post">
	<input type="hidden" name="hidSessionID" value="<%=Request("hidSessionID")%>">
	<input type="hidden" name="hidSessionDateTime" value="<%=Request("hidSessionDateTime")%>">
	<input type="hidden" name="selKensu" value="<%=Request("selKensu")%>">
	<input type="hidden" name="hidKensakuHoukou" value="<%=Request("hidKensakuHoukou")%>">
	<input type="hidden" name="hidRcdNumber" value="<%=Request("hidRcdNumber")%>">
	<input type="hidden" name="selYear_From" value="<%=Request("selYear_From")%>">
	<input type="hidden" name="selMonth_From" value="<%=Request("selMonth_From")%>">
	<input type="hidden" name="selDay_From" value="<%=Request("selDay_From")%>">
	<input type="hidden" name="rdoHyojiZaiko" value="<%=Request("rdoHyojiZaiko")%>">
	<input type="hidden" name="hidUpFlg" value="<%=Request("hidUpFlg")%>">
	<input type="hidden" name="hidKensakuFlg" value="<%=Request("hidKensakuFlg")%>">
</form>
</div>

</body>

</html>
<%

End Sub
%>

<%
Sub asSetSyukeiDay()
'************************************************************************
'*  関数名　　: asSetSyukeiDay() 
'*  版数　　　: 001
'*  機能概要　: 集計期間のｾｯﾄ
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'************************************************************************
Dim xYear		'年
Dim xMonth		'月
Dim xDay		'日
Dim xIdx		'ｶｳﾝﾀ
	
	'年月日ｾｯﾄ
	xYear = Year(agstrSysDate)
	xMonth = Month(agstrSysDate)
    xDay = Day(agstrSysDate)

%>	
	<!--開始年セット-->
	<select size="1" id="selYear_From" name="selYear_From" style="HEIGHT: 22px; WIDTH: 55px">
	<%	for xIdx = Year(Now)-1 to  Year(Now)+1
			if cint(xIdx) = cint(xYear) then %>
			    <option selected value="<%=xIdx%>"><%=xIdx%></option>
		<%  else %>        
		        <option value="<%=xIdx%>"><%=xIdx%></option>
		<%  end if
		next %>
	</select>&nbsp;年
	<!--開始月セット-->
	<select size="1" id="selMonth_From" name="selMonth_From" style="HEIGHT: 22px; WIDTH: 40px">		
	<%	for xIdx = 1 to  12
			if cint(xIdx) = cint(xMonth) then %>
			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%	else %>        
		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%  end if
		next %>
	</select>&nbsp;月		
	<!--開始日セット-->
	<select size="1" id="selDay_From" name="selDay_From" style="HEIGHT: 22px; WIDTH: 40px">		
	<%	for xIdx = 1 to  31
			if cint(xIdx) = cint(xDay) then %>
			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%  else  %>        
		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%  end if
		next %>
	</select>&nbsp;日
	<img src="../images/calender.gif" valign="middle" class="point imgCalender" alt="カレンダーを表示します" width="15" height="14"
	 onclick="csSetCalender('selYear_From','selMonth_From','selDay_From','基点日(From)',null,null,'<%= Year(Now)-1 %>','<%= Year(Now)+1 %>');">
	&nbsp;[基点日]&nbsp;&nbsp;～&nbsp;

	<!--終了年セット-->
	<select size="1" id="selYear_To" name="selYear_To" style="HEIGHT: 22px; WIDTH: 55px">
		    <option selected value=""></option>
	<%	for xIdx = Year(Now)-1 to  Year(Now)+1	%>
			<option value="<%=xIdx%>"><%=xIdx%></option>
	<%	next	%>
	</select>&nbsp;年
	<!--終了月セット-->
	<select size="1" id="selMonth_To" name="selMonth_To" style="HEIGHT: 22px; WIDTH: 40px">	
		    <option selected value=""></option>
	<%	for xIdx = 1 to  12	%>
		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
	<%	next	%>
	</select>&nbsp;月		
	<!--終了日セット-->
	<select size="1" id="selDay_To" name="selDay_To" style="HEIGHT: 22px; WIDTH: 40px">		
		    <option selected value=""></option>
	<%	for xIdx = 1 to  31	%>
			<option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
	<%	next	%>
	</select>&nbsp;日
	<img src="../images/calender.gif" valign="middle" class="point imgCalender" alt="カレンダーを表示します" width="15" height="14"
	 onclick="csSetCalender('selYear_To','selMonth_To','selDay_To','基点日(To)',null,null,'<%= Year(Now)-1 %>','<%= Year(Now)+1 %>');">
<%
End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 新規作成  by 土井
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

