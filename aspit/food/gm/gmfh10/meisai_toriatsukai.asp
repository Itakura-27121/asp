<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名	: meisai_toriatsukai.asp
'*  版数		: 001
'*  機能概要	: 取扱商品ﾏｽﾀの明細画面を作成
'*  備考		:
'*  更新履歴	: 2010/08/09 Ver 001 版数を001とする  by 神田
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="vbscript_const.asp" -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=MASTER_STYLESHEET%>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
<%
	call csFuncIsBlank
	call csFuncIsNumeric2
	call csFuncToHankaku
	call csFuncChkLength
	call csFuncChkSQL
	call csFuncChkZenkaku
	call csFuncIsNumeric
	call csFuncChkSyokuzaiCd
%>

//FormのActionを変更する
function asjSetAction(jAct){
	document.frmKakunin.action=jAct;
}

//更新データチェック
function csjChkKakunin()
{
	var jYear;
	var jMonth;
	var jDay;
	var jDate1;
	var jDate2;
	
//業者食材ｺｰﾄﾞ
	if (csFuncChkSyokuzaiCd(frmKakunin.txtGSyokuzaiCd,'業者食材コード')==false){return false};
//JANｺｰﾄﾞ
	if (csFuncChkSyokuzaiCd(frmKakunin.txtJanCd,'JANｺｰﾄﾞ',true)==false){return false};
//業者食材名称
	if (csjChkStrBlk(frmKakunin.txtGSyokuzaiNm,'業者食材名称',50)==false){return false};
//業者食材ｶﾅ名称
	if (csjChkStrBlk(frmKakunin.txtGSyokuzaiNmk,'業者食材カナ名称',50,null,true,true)==false){return false};
//規格
	if (csjChkStrBlk(frmKakunin.txtKikaku,'規格',20,false)==false){return false};
//規格ｶﾅ名称
	if (csjChkStrBlk(frmKakunin.txtKikakuKana,'規格カナ名称',50,false,true,true)==false){return false};
//取扱開始日
	csFuncToHankaku(frmKakunin.selToriFromYear);								//全角⇒半角
	if (csFuncIsNumeric2(frmKakunin.selToriFromYear,4,0)==false){return false}	//数値チェック
	
	jYear  = document.frmKakunin.selToriFromYear.value;
	jMonth = document.frmKakunin.selToriFromMonth.value;
	jDay   = document.frmKakunin.selToriFromDay.value;	
	
	if ((jYear<=0)==true){						//ﾏｲﾅｽﾁｪｯｸ
		alert("正しい数値を入力してください");
		frmKakunin.selToriFromYear.focus();
	return false}
	if ((jYear != "") || (jMonth != "99") || (jDay != "99")){
	<% csChkDate "document.frmKakunin.selToriFromYear", _
			     "document.frmKakunin.selToriFromMonth", _
			     "document.frmKakunin.selToriFromDay" %>
	}
	if ((jYear=="")==true){
	document.frmKakunin.hidToriFrom.value = 
				'9999/' + jMonth + '/' + jDay;
	jDate1 = '9999' + jMonth + jDay;
	}else{
	document.frmKakunin.hidToriFrom.value = 
				jYear + '/' + jMonth + '/' + jDay;
	jDate1 = jYear + jMonth + jDay;}
//取扱終了日
	csFuncToHankaku(frmKakunin.selToriToYear);									//全角⇒半角
	if (csFuncIsNumeric2(frmKakunin.selToriToYear,4,0)==false){return false}	//数値チェック

	jYear  = document.frmKakunin.selToriToYear.value;
	jMonth = document.frmKakunin.selToriToMonth.value;
	jDay   = document.frmKakunin.selToriToDay.value;

	if ((jYear<0)==true){						//ﾏｲﾅｽﾁｪｯｸ
		alert("正しい数値を入力してください");
		frmKakunin.selToriToYear.focus();
	return false}	

	if ((jYear != "") || (jMonth != "99") || (jDay != "99")){
		<% csChkDate "document.frmKakunin.selToriToYear", _
			     "document.frmKakunin.selToriToMonth", _
			     "document.frmKakunin.selToriToDay" %>
	}
	if ((jYear=="")==true){
	document.frmKakunin.hidToriTo.value = 
				'9999/' + jMonth + '/' + jDay;
	jDate2 = '9999' + jMonth + jDay;
	}else{
	document.frmKakunin.hidToriTo.value = 
				jYear + '/' + jMonth + '/' + jDay;
	jDate2 = jYear + jMonth + jDay;}
//取扱日の大小チェック
	if (jDate1 > jDate2){
			alert("日付の設定に誤りがあります");
			document.frmKakunin.selToriToYear.focus();
			return false;
	}
//発注入数
	if (csjChkNumber(frmKakunin.txtHacyuIri,'発注入数',6,3,10,true)==false){return false};
	if (document.frmKakunin.txtHacyuIri.value <= 0){
		alert("発注入数の設定に誤りがあります");
		document.frmKakunin.txtHacyuIri.focus();
		return false;
	}
//仕入価格
	if (csjChkNumber(frmKakunin.txtShiire,'仕入価格',6,3,10,false)==false){return false};
//売価
	if (csjChkNumber(frmKakunin.txtBaika,'売価',6,3,10,false)==false){return false};
	return true;
}

//文字チェック
function csjChkStrBlk(jCtlNm,jMsg,jKeta,jBlnkChk,jToHankaku,jZenChk)
{
	if (jToHankaku==true){csFuncToHankaku(jCtlNm);};			//全角⇒半角
	csFuncChkSQL(jCtlNm);										//シングルクォーテーション削除
	if (jBlnkChk==null || jBlnkChk==true){
		if (csFuncIsBlank(jCtlNm,jMsg)==false){return false};}	//ブランクチェック
	if (csFuncChkLength(jCtlNm,jKeta)==false){return false};	//桁数チェック
	if (jZenChk==true){
		if (csFuncChkZenkaku(jCtlNm)==false){return false};		//全角チェック
	}
}

//数値チェック
function csjChkNumber(jCtlNm,jMsg,jSeisuKeta,jShosuKeta,jKeta,jBlnkChk)
{		
	if (jBlnkChk==null || jBlnkChk==true){
		if (csFuncIsBlank(jCtlNm,jMsg)==false){return false};		//ブランクチェック
	}else{
		if ((jCtlNm.value=="")==true){jCtlNm.value=0};}				//nullの場合はゼロ
	csFuncToHankaku(jCtlNm);										//全角⇒半角
	if (jShosuKeta == 0){
		if (csFuncIsNumeric(jCtlNm)==false){return false};			//数値チェック
	}
	else{
		if (csFuncIsNumeric2(jCtlNm,jSeisuKeta,jShosuKeta)==false)	//数値チェック
		{return false};
	}
	if (csFuncChkLength(jCtlNm,jKeta)==false){return false};		//桁数チェック
	if (jCtlNm.value.charAt(0)=="-") {
		alert("正の数値を入力してください");

		//ロックされていない場合のみセットフォーカス
		if(jCtlNm.disabled == false){
			jCtlNm.focus();
		}
		return false;
	}
}


//各項目をhidden項目にｾｯﾄ
function asjSetHidden(){
	document.frmKakunin.hidGSyokuzaiCd.value	= document.frmKakunin.txtGSyokuzaiCd.value		//業者食材ｺｰﾄﾞ
	document.frmKakunin.hidJanCd.value			= document.frmKakunin.txtJanCd.value			//JANｺｰﾄﾞ
	document.frmKakunin.hidGSyokuzaiNm.value	= document.frmKakunin.txtGSyokuzaiNm.value		//業者食材名称
	document.frmKakunin.hidGSyokuzaiKana.value	= document.frmKakunin.txtGSyokuzaiNmk.value		//業者食材ｶﾅ名称
	document.frmKakunin.hidKikaku.value			= document.frmKakunin.txtKikaku.value			//規格
	document.frmKakunin.hidKikakuKana.value		= document.frmKakunin.txtKikakuKana.value		//規格ｶﾅ名称
	document.frmKakunin.hidToriFromYe.value		= document.frmKakunin.selToriFromYear.value		//取扱開始日(年)
	document.frmKakunin.hidToriFromMo.value		= document.frmKakunin.selToriFromMonth.value	//取扱開始日(月)
	document.frmKakunin.hidToriFromDa.value		= document.frmKakunin.selToriFromDay.value		//取扱開始日(日)
	document.frmKakunin.hidToriToYe.value		= document.frmKakunin.selToriToYear.value		//取扱終了日(年)
	document.frmKakunin.hidToriToMo.value		= document.frmKakunin.selToriToMonth.value		//取扱終了日(月)
	document.frmKakunin.hidToriToDa.value		= document.frmKakunin.selToriToDay.value		//取扱終了日(日)
	document.frmKakunin.hidTanTani.value		= document.frmKakunin.selTanTani.value			//単価単位
	document.frmKakunin.hidHacyuTani.value		= document.frmKakunin.selHacyuTani.value		//発注単位
	document.frmKakunin.hidHacyuIri.value		= document.frmKakunin.txtHacyuIri.value			//発注入数
	document.frmKakunin.hidSZeiKbn.value		= document.frmKakunin.selSZeiKbn.value			//消費税区分
	document.frmKakunin.hidHacchuKbn.value		= document.frmKakunin.selHacchuKbn.value		//発注区分
	document.frmKakunin.hidButuKbn.value		= document.frmKakunin.selButuKbn.value			//物流区分
	document.frmKakunin.hidSyokutiKbn.value		= document.frmKakunin.selSyokutiKbn.value		//諸口区分
	document.frmKakunin.hidShiire.value			= document.frmKakunin.txtShiire.value			//仕入価格
	document.frmKakunin.hidBaika.value			= document.frmKakunin.txtBaika.value			//売価
	if (document.frmKakunin.rdoShohinkbn){
	document.frmKakunin.hidShohinkbn.value		= document.frmKakunin.hidShohinkbn.value}		//商品情報管理区分
	if (document.frmKakunin.txtShohinName){
	document.frmKakunin.hidShohinName.value		= document.frmKakunin.txtShohinName.value}		//関連商品情報
}

//商品ﾗｼﾞｵﾎﾞﾀﾝ変更時処理
function asjSetShohinkbn(xNum){
	document.frmKakunin.hidShohinkbn.value = xNum
}

//FDB商品関連マスタ画面起動処理
var jSubWin
function apOpenFDBKanren(xGyosyaCd,xKSyokuzaiCd,xGSyokuzaiNm) {
	var url
	var option

	asjSubWindowChk()

	url = '../../../Safetyfood/fm/fmf030/defaultkanren.asp?hidGyosyaCd='+ xGyosyaCd;
	url = url + '&hidSelectKigyoCd=0&hidShokuzaiCd=' + xKSyokuzaiCd + '&hidTransFlg=1';
    url = url + '&hidShokuzaiNm=' + xGSyokuzaiNm
	option = 'width=1010,height=685,'
	option = option + 'toolbar=no,menubar=no,scrollbar=yes,'
	option = option + 'status=no,location=no,resizable=yes'
	jSubWin = window.open(url,'subWindowKanren',option)

}
//画面ｳｲﾝﾄﾞｳを閉じる
function asjSubWindowChk()
{
	if (jSubWin==null){
		return true;	}
	if (jSubWin.closed){
		return true;
	}else{
		jSubWin.close();}
}

//食材削除処理
function apClearKanrenShokzai() {
    frmKakunin.txtShohinName.value = "";
}

//商品情報管理区分選択後処理
function asjDisableKanrenShokzai(xint) {
	if (xint == 0) {
		frmKakunin.btnSiireSearch.disabled= false;
		frmKakunin.btnSiireDelete.disabled= false;
	}else if(frmKakunin.txtShohinName.value!=""){
		if(frmKakunin.btnSiireSearch.disabled == false ){
			if(confirm('関連食材の設定を破棄します。よろしいですか？')){
				frmKakunin.btnSiireSearch.disabled= true;
				frmKakunin.btnSiireDelete.disabled= true;
				frmKakunin.txtShohinName.value = "";
			}
			else{
			frmKakunin.rdoShohinkbn[1].checked = true;
			}
		}
	}else{
		frmKakunin.btnSiireSearch.disabled= true;
		frmKakunin.btnSiireDelete.disabled= true;
	}
}

//ﾀﾞﾐｰ関数(関連商品情報取得の際に必要だが、中身は使わない)
function asDataMove1(){
}

function asDataMove2(){
}


var SubWin_Gyosha;
//新規画面・更新画面を表示
function asjOpenSubWindowG(xCode)
{
	SubWin_Gyosha = window.open("../gmf210/default_input.asp?hidGSyokuzaiCd=" + xCode
				,"SubWin_Gyosha"
				,"width=789,height=545,toolbar=no,menubar=no,scrollbars=yes,status=no,location=no,resizable=yes");
}

//SUB画面を閉じる
function csjCloseSubwin_Gyosha()
{
	if (SubWin_Gyosha==null){
		return true;
	}
	if (SubWin_Gyosha.closed){
		return true;
	}else{
		SubWin_Gyosha.close();
	}
}



//-->
</script>
</head>

<%

'▼▼ﾌｨｰﾙﾄﾞ用変数▼▼

'○○基本情報○○
Dim apstrGyosyaCd		'業者CD
Dim apstrKigyoCd		'企業CD
Dim apintPhase			'ﾌｪｰｽﾞ
Dim apintFDBKbn			'FDB区分

'○○項目情報○○
Dim apstrGSyokuzaiCd	'業者食材ｺｰﾄﾞ
Dim apstrJanCd			'JANｺｰﾄﾞ
Dim apstrGSyokuzaiNm	'業者食材名称
Dim apstrGSyokuzaiKana	'業者食材カナ名称
Dim apstrKikaku			'規格
Dim apstrKikakuKana		'規格カナ名称
Dim apstrToriFrom		'取扱開始日
Dim apstrToriTo			'取扱終了日
Dim apstrTanTani		'単価単位
Dim apstrHacyuTani		'発注単位
Dim apintHacyuIri		'発注入数
Dim apintSZeiKbn		'消費税区分
Dim apintHacchuKbn		'発注区分
Dim apintButuKbn		'物流区分
Dim apintSyokutiKbn		'諸口区分
Dim apstrShiire			'仕入価格
Dim apstrBaika			'売価
Dim apstrShohinkbn		'商品情報管理区分
Dim apstrFDBName		'関連商品情報(FDB商品名)

'○○FDB商品情報○○
Dim apstrMakerCd		'ﾒｰｶｰｺｰﾄﾞ
Dim apstrMakerPriCd		'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
Dim apstrComItemCd		'共通商品ｺｰﾄﾞ
Dim apstrFDBFLG			'FDBFLG
Dim apstrITFCd			'ITFｺｰﾄﾞ

'○○検索ﾃﾞｰﾀ変数○○
Dim apstrTaniData()		'単位検索結果ﾃﾞｰﾀ
Dim apintTaniCnt		'単位検索ﾃﾞｰﾀ総数

Dim apstrUpData()		'更新検索結果ﾃﾞｰﾀ
Dim apintUpCnt			'更新検索ﾃﾞｰﾀ総数

Dim apintResultFlg		'検索結果フラグ
Dim apstrSql			'SQL文

Dim apintDate			'当年
Dim apintYear			'当月
Dim apintMonth			'当日
Dim apstrSysDate		'システム日付
Dim apstrTblDate		'更新日付

'▲▲ﾌｨｰﾙﾄﾞ用変数▲▲


	'システム日付取得(yyyy/mm/dd)
	apstrSysDate=left(cfSetDatetime(),10)

	'メイン
	Call asMain
%>
</html>

<%	
Sub asMain()
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/09 Ver 001 版数を001とする  by 神田
'************************************************************************

	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	Call cfChgStrToNum
	Call csRoundNumber


	'■■各項目値をｾｯﾄ■■
	
	'現在の年月をｾｯﾄ
	apintYear	= DatePart("yyyy",now)			'当年
	apintMonth	= DatePart("m",now)				'当月
	apintDate	= Cint(right(apstrSysDate,2))	'当日	
	
	'ﾌｨｰﾙﾄﾞ設定
	apintPhase		= Cint(Request("hidPhase"))			'フェイズ
	apstrGyosyaCd	= Clng(Request("hidGyoshaCd"))		'業者コード	
	
	apstrGSyokuzaiCd	= Request("hidGSyokuzaiCd")		'業者食材コード
	apstrJanCd			= Request("hidJanCd")			'JANｺｰﾄﾞ
	
	'取扱商品ﾏｽﾀ上で登録時
	If Cstr(Request("hidMakerNm")) = "" AND Cstr(Request("hidShohinNmCho")) = "" AND Cstr(Request("hidShohinNmKana")) = "" Then
		apstrGSyokuzaiNm	= Request("hidGSyokuzaiNm")		'業者食材名称
		apstrGSyokuzaiKana	= Request("hidGSyokuzaiKana")	'業者食材カナ名称
		
	'商品情報登録からの遷移時
	Else
		'業者食材名 = "ﾒｰｶｰ名" + "商品名・長" にｾｯﾄ
		apstrGSyokuzaiNm	= Cstr(Request("hidMakerNm")) & Cstr(Request("hidShohinNmCho"))
		'業者食材カナ名称 = "ﾒｰｶｰ正式商品名(ｶﾅ)" にｾｯﾄ
		apstrGSyokuzaiKana	= Cstr(Request("hidShohinNmKana"))
	End If
	
	apstrKikaku			= Request("hidKikaku")			'規格
	apstrKikakuKana		= Request("hidKikakuKana")		'規格カナ名称
	
	'取扱開始日存在ﾁｪｯｸ
	If (Request("hidToriFrom")="") Then
		apstrToriFrom = cfFormatDate(apintYear,apintMonth,apintDate)	'ｼｽﾃﾑ日付を取得	
	Else
		apstrToriFrom = Right("0000" & Request("hidToriFrom"),10)		'取扱開始日
	End If
	
	'取扱終了日存在ﾁｪｯｸ
	If (Request("hidToriTo")="") Then
		apstrToriTo = "9999/99/99"
	Else
		apstrToriTo	= Request("hidToriTo")				'取扱開始日
	End If
	
	apstrTanTani	= Request("hidTanTani")				'単価単位
	apstrHacyuTani	= Request("hidHacyuTani")			'発注単位
	
	'発注入数存在ﾁｪｯｸ
	If Request("hidHacyuIri")="" Then
		apintHacyuIri = "1.000"					'ﾃﾞﾌｫﾙﾄ値を設定
	Else
		apintHacyuIri = Request("hidHacyuIri")	'Request値を設定
	End If
	
	apintHacyuIri	= Formatnumber(apintHacyuIri,3,-1,0,0)		'発注入数
	apintSZeiKbn	= cfSetZero(Request("hidSZeiKbn"))			'消費税区分
	apintHacchuKbn	= cfSetZero(Request("hidHacchuKbn"))		'発注区分
	apintButuKbn	= cfSetZero(Request("hidButuKbn"))			'物流区分
	apintSyokutiKbn	= cfSetZero(Request("hidSyokutiKbn"))		'諸口区分
	
	'仕入価格存在ﾁｪｯｸ
	If Request("hidShiire")="" Then
		apstrShiire = "0.000"					'ﾃﾞﾌｫﾙﾄ値を設定
	Else
		apstrShiire = Request("hidShiire")		'Request値を設定
	End If	
	apstrShiire		= Formatnumber(apstrShiire,3,-1,0,0)		'仕入価格

	'売価存在ﾁｪｯｸ
	If Request("hidBaika")="" Then
		apstrBaika = "0.000"					'ﾃﾞﾌｫﾙﾄ値を設定
	Else
		apstrBaika = Request("hidBaika")		'Request値を設定
	End If		
	apstrBaika		= Formatnumber(apstrBaika,3,-1,0,0)			'売価
	apstrShohinkbn	= cfSetZero(Request("hidShohinkbn"))		'商品情報管理区分
	
	'取扱商品ﾏｽﾀ上で登録時
	If Cstr(Request("hidShohinNmCho")) = "" Then
		apstrFDBName	= Request("hidShohinName")				'関連商品情報(FDB商品名)
	'商品情報登録からの遷移時
	Else
		apstrFDBName	= Request("hidShohinNmCho")				'関連商品情報(FDB商品名)
	End If
	
	'商品情報をｾｯﾄ
	apstrMakerCd	= Cstr(Request("hidMakerCd"))	'ﾒｰｶｰｺｰﾄﾞ
	apstrMakerPriCd	= Cstr(Request("hidMakerPCd"))	'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
	apstrComItemCd	= Cstr(Request("hidCoShohin"))	'共通商品ｺｰﾄﾞ
	apstrFDBFLG		= Cstr(Request("hidFDBFLG"))	'FDBFLG
	apstrITFCd		= Request("hidITFCode")			'ITFｺｰﾄﾞ
	
	

	'■■処理選択■■
	
	Select Case apintPhase
	
	'新規画面・複写画面・戻るﾎﾞﾀﾝ押下画面作成
	Case G_CON_SHINKI,G_CON_FUKUSHA,G_CON_TCANCEL,G_CON_UPCANCEL
		If afSetFDB = False Then Exit Sub
		Call asMakeHTML
	
	'更新画面作成
	Case G_CON_KOSHIN
		If afGetData_Koshin = False Then Exit Sub
		If afSetFDB = False Then Exit Sub
		Call asMakeHTML
	
	'登録処理
	Case G_CON_TOROKU
		
		If afChkToroku = False Then Exit Sub
	
	'更新処理
	Case G_CON_UPDATE
	
		If afChkKoshin = False Then Exit Sub
	
	'削除処理
	Case G_CON_DELETE
	
		If afDelData = False Then Exit Sub
	
	End Select
End Sub
%>


<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規・複写登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/09 Ver 001 版数を001とする  by 神田
'************************************************************************

	Dim xTemp
	Dim xIdx
	Dim xBtnNm	'ﾎﾞﾀﾝ名
	Dim xEnable	'削除ﾎﾞﾀﾝ表示・非表示
	Dim xMode	'ﾓｰﾄﾞ

	Const CON_NEW = "1"	'新規・複写
	Const CON_UPD = "2"	'更新


	'■■単価単位ﾃﾞｰﾀ取得■■
	If cfGetTani(apintTaniCnt,apstrTaniData) = False Then
		Exit Sub
	End If

	'■■ﾎﾞﾀﾝ名・ﾓｰﾄﾞｾｯﾄ■■
	Select Case apintPhase
	
	'新規・複写
	Case G_CON_SHINKI,G_CON_FUKUSHA,G_CON_TCANCEL
		xBtnNm = "登録"
		xMode = CON_NEW
	'更新
	Case G_CON_KOSHIN,G_CON_UPCANCEL
		xBtnNm = "更新"
		xMode = CON_UPD
	End Select

	'■■管理者の場合のみ削除ﾎﾞﾀﾝ使用可能■■
	If CStr(SESSION("ComType")) = CStr(CON_ASPIT) Then
		xEnable=""
	Else
		xEnable="disabled"
	End If

%>
	<%'■■HTML■■%>
	<%If xMode = CON_NEW Then	'新規・複写ﾓｰﾄﾞ%>
	<body OnLoad="frmKakunin.txtGSyokuzaiCd.focus();">
	<%End If%>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="_self" onsubmit="return false">
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
					<tr align="center">
						<td>
							<input type="button" value="<%=xBtnNm%>" style="HEIGHT: 25px; WIDTH: 110px" id="btnToroku_1" name="btnToroku_1"
								onclick="frmKakunin.hidPhase.value=<%=Request("hidPhase")%>;if (csjChkKakunin()){frmKakunin.submit();}">
						</td>
						<td>
							<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="btnReset_1" name="btnReset_1" onclick="reset();">
					    </td>
					    <%If xMode = CON_UPD Then	'更新ﾓｰﾄﾞ%>
						<td>
							<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" id="btnDelete_1" name="btnDelete_1" 
								onclick="frmKakunin.hidPhase.value=<%=G_CON_DELETE%>;frmKakunin.submit();" <%=xEnable%>>
						</td>
						<td>
							<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" id="btnFukusha_1" name="btnFukusha_1"
								onclick="asjSetAction('meisai_toriatsukai.asp');asjSetHidden();frmKakunin.hidPhase.value=<%=G_CON_FUKUSHA%>;frmKakunin.submit();">
						</td>
						<td>
							<input type="button" value="業者企業食材" style="HEIGHT: 25px; WIDTH: 110px" id="btnShokuzai_1" name="btnShokuzai_1"
								onclick="csjCloseSubwin_Gyosha();asjOpenSubWindowG(<%=apstrGSyokuzaiCd%>);">
						</td>
					    <%End If%>
					</tr>
				</table>
				<p>
				<table WIDTH="500px"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				
					<!--業者食材ｺｰﾄﾞ-->
 					<tr>
						<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
							<font color="white">業者食材コード</font>
						</td>
						<td noWrap bgcolor="<%=MASTER_TABLE_FIELD%>" COLSPAN="2">
						<%If xMode = CON_NEW Then	'新規・複写ﾓｰﾄﾞ%>
							<input name="txtGSyokuzaiCd" maxlength="13" value="<%=apstrGSyokuzaiCd%>" style="HEIGHT: 22px; WIDTH: 110px">
							<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"> 
						<%Else						'更新ﾓｰﾄﾞ%>
							<%=apstrGSyokuzaiCd%>
							<input type="hidden" name="txtGSyokuzaiCd" value="<%=apstrGSyokuzaiCd%>">
						<%End If%>
						</td>
					</tr>
					<!--JANｺｰﾄﾞ-->
					<tr>
						<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
							<font color="white">JANコード</font>
						</td>
						<td noWrap bgcolor="<%=MASTER_TABLE_FIELD%>" COLSPAN="2">
							<input name="txtJanCd" maxlength="13" value="<%=apstrJanCd%>" style="HEIGHT: 22px; WIDTH: 110px">
						</td>
					</tr>
					<!--業者食材名称-->
					<tr>
						<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
							<font color="white">業者食材名称</font>
						</td>
						<td noWrap bgcolor="<%=MASTER_TABLE_FIELD%>" COLSPAN="2">
							<input name="txtGSyokuzaiNm" maxlength="50" value="<%=apstrGSyokuzaiNm%>" 
							style="text-align:left; HEIGHT: 22px; WIDTH: 320px">
							<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
						</td>
					</tr>
					<!--業者食材ｶﾅ名称-->
					<tr>
						<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
							<font color="white">業者食材カナ名称</font>
						</td>
						<td noWrap bgcolor="<%=MASTER_TABLE_FIELD%>" COLSPAN="2">
							<input name="txtGSyokuzaiNmk" maxlength="50" value="<%=apstrGSyokuzaiKana%>" 
							style="text-align:left; HEIGHT: 22px; WIDTH: 320px">
							<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
						</td>
					</tr>
					<!--規格-->
					<tr>
						<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
							<font color="white">規格</font>
						</td>
						<td height="24px" COLSPAN="2" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">
							<input name="txtKikaku" maxlength="20" value="<%=apstrKikaku%>" style="text-align:left; HEIGHT: 20px; WIDTH: 320px">
						</td>
					</tr>
					<!--規格カナ名称-->
					<tr>
						<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
							<font color="white">規格カナ名称</font>
						</td>
						<td height="24px" COLSPAN="2" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">
							<input name="txtKikakuKana" maxlength="50" value="<%=apstrKikakuKana%>" style="text-align:left; HEIGHT: 20px; WIDTH: 320px">
						</td>				
					</tr>
					<!--取扱開始日-->
					<tr>
						<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
							<font color="white">取扱開始日</font>
						</td>
						<td height="24px" COLSPAN="2" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">
							<%If (apstrToriFrom = "") Or (isNull(apstrToriFrom) = True) Then 
									apstrToriFrom = agintNowDate
							End If%>
							<%'年Fromセット
							If left(apstrToriFrom,4) = "9999" Then
								xTemp = ""
							Else
								xTemp = left(apstrToriFrom,4)
							End If%>
							<input type="4" maxlength="4" name="selToriFromYear" style="text-align:right;HEIGHT: 20px; WIDTH: 55px"
								value="<%=xTemp%>">年
			
							<%'月Fromセット%>
							<select size="1" name="selToriFromMonth" style="HEIGHT: 20px; WIDTH: 40px">
							<%For xIdx = 1 To 12%>
								<%If Cint(xIdx) = Cint(mid(apstrToriFrom,6,2)) Then%>
									<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx%></option>
								<%Else%>
									<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option>
								<%End If%>
							<%Next%>
							</select>月
			
							<%'日Fromセット%>
							<select size="1" name="selToriFromDay" style="HEIGHT: 20px; WIDTH: 40px">
							<%For xIdx = 1 To 31%>
								<%If Cint(xIdx) = Cint(right(apstrToriFrom,2)) Then%>
									<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx%></option>
								<%Else%>
									<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option>
								<%End If%>
							<%Next%>
							</select>日
							<input type="hidden" name="hidToriFrom" value=<%=apstrToriFrom%>>
						</td>
					</tr>
					<!--取扱終了日-->
					<tr>
						<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
							<font color="white">取扱終了日</font>
						</td>
						<td height="24px" COLSPAN="2" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">
							<%If (apstrToriTo = "") Or (isNull(apstrToriTo) = True) Then 
									apstrToriTo = "9999/99/99"
							End If

							'年Toセット
							If left(apstrToriTo,4) = "9999" Then
								xTemp = ""
							Else
								xTemp = left(apstrToriTo,4)
							End If%>
							<input type="4" maxlength="4" name="selToriToYear" style="text-align:right; HEIGHT: 20px; WIDTH: 55px"
								value="<%=xTemp%>">年
			
							<%'月Toセット%>
							<select size="1" name="selToriToMonth" style="HEIGHT: 20px; WIDTH: 40px">
							<%If ( mid(apstrToriTo,6,2) = "99") Then%> 
								<option value="99" selected>　</option>
							<%Else%>
								<option value="99">　</option>
							<%End If%>
							<%For xIdx = 1 To 12%>
								<%If Int(xIdx) = Cint(mid(apstrToriTo,6,2)) Then%>
									<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx%></option>
								<%Else%>
									<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option>
								<%End If%>			
							<%Next%>
							</select>月
			
							<%'日Toセット%>
							<select size="1" name="selToriToDay" style="HEIGHT: 20px; WIDTH: 40px">
							<%If ( right(apstrToriTo,2) = "99") Then%> 
								<option value="99" selected>　</option>
							<%Else%>
								<option value="99">　</option>
							<%End If%>
							<%For xIdx = 1 To 31%>
								<%If Cint(xIdx) = Cint(right(apstrToriTo,2)) Then%>
									<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx%></option>
								<%Else%>
									<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option>
								<%End If%>
							<%Next%>
							</select>日
							<input type="hidden" name="hidToriTo" value=<%=apstrToriTo%>>
						</td>
					</tr>
					<!--単価単位-->
					<tr>
						<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
							<font color="white">単価単位</font>
						</td>
						<td height="24px" COLSPAN="2" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">
							<select size="1" name="selTanTani" style="HEIGHT: 20px; WIDTH: 160px">
							<%xIdx = 0%>
							<%Do until xIdx > ubound(apstrTaniData,2)%>
								<%If Clng(apstrTaniData(0,xIdx)) = Clng(apstrTanTani) Then%>
									<option value="<%=apstrTaniData(0,xIdx)%>" selected><%=apstrTaniData(1,xIdx)%></option>
								<%Else%>
									<option value="<%=apstrTaniData(0,xIdx)%>"><%=apstrTaniData(1,xIdx)%></option>
								<%End if
								xIdx = xIdx + 1%>
							<%Loop%>
							</select>
						</td>
					</tr>
					<!--発注単位-->
					<tr>
						<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
							<font color="white">発注単位</font>
						</td>
						<td height="24px" COLSPAN="2" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">
							<select size="1" name="selHacyuTani" style="HEIGHT: 20px; WIDTH: 160px">
							<%xIdx = 0%>
							<%Do until xIdx > ubound(apstrTaniData,2)%>
								<%If Clng(apstrTaniData(0,xIdx)) = Clng(apstrHacyuTani) Then%>
									<option value="<%=apstrTaniData(0,xIdx)%>" selected><%=apstrTaniData(1,xIdx)%></option>
								<%Else%>
									<option value="<%=apstrTaniData(0,xIdx)%>"><%=apstrTaniData(1,xIdx)%></option>
								<%End If 
								xIdx = xIdx + 1%>
							<%Loop%>
							</select>
						</td>
					</tr>
					<!--発注入数-->
					<tr>
						<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
							<font color="white">発注入数</font>
						</td>
						<td height="24px" COLSPAN="2" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">
							<nobr>
							<input name="txtHacyuIri" maxlength="10" value="<%=apintHacyuIri%>" style="width: 100;height: 20px;text-align:right">
							<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">   
							</nobr>
						</td>
					</tr>
					<!--消費税区分-->
					<tr>
						<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
							<font color="white">消費税区分</font>
						</td>
						<td height="24px" COLSPAN="2" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
							<select size="1" name="selSZeiKbn" style="HEIGHT: 20px; WIDTH: 160px">
							<%If Clng(apintSZeiKbn) = 0 Then%>
								<option value="0" selected>外税</option>
							<%Else%>
								<option value="0">外税</option>
							<%End If%>
	  						<%If Clng(apintSZeiKbn) = 1 Then%>
								<option value="1" selected>内税</option>
							<%Else%>
								<option value="1">内税</option>
							<%End If%>
							<%If Clng(apintSZeiKbn) = 2 Then%>
								<option value="2" selected>非課税</option>
							<%Else%>
								<option value="2">非課税</option>
							<%End If%>
							</select>
						</td>
					</tr>
					<!--発注区分-->
					<tr>
						<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
							<font color="white">発注区分</font>
						</td>
						<td height="24px" COLSPAN="2" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
							<select size="1" name="selHacchuKbn" style="HEIGHT: 20px; WIDTH: 160px">
							<%If Clng(apintHacchuKbn) = 0 Then%>
								<option value="0" selected>通常</option>
							<%Else%>
								<option value="0">通常</option>
							<%End If%>
	  						<%If Clng(apintHacchuKbn) = 1 Then%>
								<option value="1" selected>二次店発注</option>
							<%Else%>
								<option value="1">二次店発注</option>
							<%End If%>
							</select>
						</td>
					</tr>
					<!--物流区分-->
					<tr>
						<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
							<font color="white">物流区分</font>
						</td>
						<td height="24px" COLSPAN="2" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
							<select size="1" name="selButuKbn" style="HEIGHT: 20px; WIDTH: 160px">
							<%If Clng(apintButuKbn) = 0 Then%>
								<option value="0" selected>直送</option>
							<%Else%>
								<option value="0">直送</option>
							<%End If%>
	  						<%If Clng(apintButuKbn) = 1 Then%>
								<option value="1" selected>一括物流</option>
							<%Else%>
								<option value="1">一括物流</option>
							<%End If%>
	  						<%If Clng(apintButuKbn) = 2 Then%>
								<option value="2" selected>共同配送</option>
							<%Else%>
								<option value="2">共同配送</option>
							<%End If%>
							</select>
						</td>
					</tr>
					<!--諸口区分--> 
					<tr>
						<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
							<font color="white">諸口区分</font>
						</td>
						<td height="24px" COLSPAN="2" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">
						<%If xMode = CON_NEW Then  '新規・複写ﾓｰﾄﾞ%>
							<select size="1" name="selSyokutiKbn" style="HEIGHT: 20px; WIDTH: 120px">
								<%If Cint(apintSyokutiKbn) = 0 Then%>
									<option value="0" selected></option>
								<%Else%>
									<option value="0"></option>
								<%End If%>
		  						<%If Cint(apintSyokutiKbn) = 1 Then%>
									<option value="1" selected>諸口</option>
								<%Else%>
									<option value="1">諸口</option>
								<%End If%>
							</select>
						<%Else				'更新ﾓｰﾄﾞ%>
							<%If Cint(apintSyokutiKbn) = 0 Then%>
								<font></font>
								<input type=hidden name="selSyokutiKbn" value="0">
							<%Else%>
								<LABEL>諸口</LABEL>
								<input type=hidden name="selSyokutiKbn" value="1">
							<%End If%>
						<%End If%>
						</td>
					</tr>	   
					<!--仕入価格-->
					<tr>
						<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
							<font color="white">仕入価格</font>
						</td>
						<td height="24px" COLSPAN="2" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">
							<nobr>
							<input name="txtShiire" maxlength="10" value="<%=apstrShiire%>" style="width: 100;height: 20px;text-align:right">
							</nobr>
						</td>
					</tr>
					<!--売価-->
					<tr>
						<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
							<font color="white">売価</font>
						</td>
						<td height="24px" COLSPAN="2" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">
							<nobr>
							<input name="txtBaika" maxlength="10" value="<%=apstrBaika%>" style="width: 100;height: 20px;text-align:right">
							</nobr>
						</td>
					</tr>
				
				<%If apintFDBKbn = "1" Then		'FDB企業のみ"商品情報管理区分","関連商品情報"を表示%>
					<!--商品情報管理区分-->
					<tr>
						<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
				            <font color="white">商品情報管理区分</font>
				        </td>
				        <td nowrap bgcolor="<%=MASTER_TABLE_FIELD%>"  COLSPAN="2">
				        <%If apstrShohinkbn = "1" Then%>						
							<input type="radio" value="1" name="rdoShohinkbn" onclick="asjSetShohinkbn(1);asjDisableKanrenShokzai(1);" checked>対象外
							<input type="radio" value="0" name="rdoShohinkbn" onclick="asjSetShohinkbn(0);asjDisableKanrenShokzai(0);" >対象
						<%Else%>
							<input type="radio" value="1" name="rdoShohinkbn" onclick="asjSetShohinkbn(1);asjDisableKanrenShokzai(1);" >対象外
							<input type="radio" value="0" name="rdoShohinkbn" onclick="asjSetShohinkbn(0);asjDisableKanrenShokzai(0);" checked>対象
						<%End If%>
				        </td>
				    </tr>
					<!--関連商品情報-->
				    <tr>
				        <td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>" rowspan="2">
				            <font color="white">関連商品情報</font>
						</td>
					    <td nowrap bgcolor="<%=MASTER_TABLE_FIELD%>" COLSPAN="2">
						    <input type='text' name='txtShohinName' style='width:150px;height:22px;text-align:left;border:none;background-color:transparent;' 
						    value='<%=apstrFDBName%>' maxlength="30" READONLY>
					        <%If apstrShohinkbn = "1" Then%>
					        <input type="button" value="食材選択" style="Width:95px;" name="btnSiireSearch" disabled onclick="apOpenFDBKanren('<%=apstrGyosyaCd%>','<%=apstrGSyokuzaiCd%>','<%=apstrGSyokuzaiNm%>');">
					        <%Else%>
					        <input type="button" value="食材選択" style="Width:95px;" name="btnSiireSearch" onclick="apOpenFDBKanren('<%=apstrGyosyaCd%>','<%=apstrGSyokuzaiCd%>','<%=apstrGSyokuzaiNm%>');">
					        <%End If%>

					        <%If apstrShohinkbn = "1" Then%>
					        <input type="button" value="関連削除" style="Width:95px;" name="btnSiireDelete" disabled 
					        <%Else%>
					        <input type="button" value="関連削除" style="Width:95px;" name="btnSiireDelete"
					        <%End If%>
						     onclick="apClearKanrenShokzai();">
				　　　　</td>
				    </tr>
				<%End If%>		
				</table>
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
					<tr align="center">
						<td>
							<input type="button" value="<%=xBtnNm%>" name="txt" style="HEIGHT: 25px; WIDTH: 110px" id="btnToroku_2" name="btnToroku_2" 
								onclick="frmKakunin.hidPhase.value=<%=Request("hidPhase")%>;if (csjChkKakunin()){frmKakunin.submit();}">
						</td>
						<td>
							<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="btnReset_2" name="btnReset_2" onclick="reset();">
					    </td>
					    <%If xMode = CON_UPD Then	'更新ﾓｰﾄﾞ%>
						<td>
							<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" id="btnDelete_2" name="btnDelete_2" 
								onclick="frmKakunin.hidPhase.value=<%=G_CON_DELETE%>;frmKakunin.submit();" <%=xEnable%>>
						</td>
						<td>
							<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" id="btnFukusha_2" name="btnFukusha_2"
								onclick="asjSetAction('meisai_toriatsukai.asp');asjSetHidden();frmKakunin.hidPhase.value=<%=G_CON_FUKUSHA%>;frmKakunin.submit();">
						</td>
						<td>
							<input type="button" value="業者企業食材" style="HEIGHT: 25px; WIDTH: 110px" id="btnShokuzai_2" name="btnShokuzai_2"
								onclick="csjCloseSubwin_Gyosha();asjOpenSubWindowG(<%=apstrGSyokuzaiCd%>);">
						</td>
					    <%End If%>
					</tr>
				</table>
				
				<%'hidden項目%>
				<input type="hidden" name="hidPhase"><%'ﾌｪｲｽﾞ%>
				<input type="hidden" name="hidGyoshaCd" value="<%=Request("hidGyoshaCd")%>"><%'業者ｺｰﾄﾞ%>
				<input type="hidden" name="hidFDBKbn" value="<%=apintFDBKbn%>"><%'FDB区分%>

				<!--項目情報の受け渡し-->
				<input type="hidden" name="hidGSyokuzaiCd">		<%'業者食材ｺｰﾄﾞ%>
				<input type="hidden" name="hidJanCd">			<%'JANｺｰﾄﾞ%>
				<input type="hidden" name="hidGSyokuzaiNm">		<%'業者食材名称%>
				<input type="hidden" name="hidGSyokuzaiKana">	<%'業者食材カナ名称%>
				<input type="hidden" name="hidKikaku">			<%'規格%>
				<input type="hidden" name="hidKikakuKana">		<%'規格カナ名称%>
				<input type="hidden" name="hidToriFromYe">		<%'取扱開始日(年)%>
				<input type="hidden" name="hidToriFromMo">		<%'取扱開始日(月)%>
				<input type="hidden" name="hidToriFromDa">		<%'取扱開始日(日)%>
				<input type="hidden" name="hidToriToYe">		<%'取扱終了日(年)%>
				<input type="hidden" name="hidToriToMo">		<%'取扱終了日(月)%>
				<input type="hidden" name="hidToriToDa">		<%'取扱終了日(日)%>				
				<input type="hidden" name="hidTanTani">			<%'単価単位%>
				<input type="hidden" name="hidHacyuTani">		<%'発注単位%>
				<input type="hidden" name="hidHacyuIri">		<%'発注入数%>
				<input type="hidden" name="hidSZeiKbn">			<%'消費税区分%>
				<input type="hidden" name="hidHacchuKbn">		<%'発注区分%>
				<input type="hidden" name="hidButuKbn">			<%'物流区分%>
				<input type="hidden" name="hidSyokutiKbn">		<%'諸口区分%>
				<input type="hidden" name="hidShiire">			<%'仕入価格%>
				<input type="hidden" name="hidBaika">			<%'売価%>
				<input type="hidden" name="hidShohinkbn">		<%'商品情報管理区分%>
				<input type="hidden" name="hidShohinName">		<%'関連商品情報(FDB商品名)%>
				
				<!--商品情報の受け渡し-->
				<input type="hidden" name="hidMakerCd"	value="<%=apstrMakerCd%>">			<%'ﾒｰｶｰｺｰﾄﾞ%>
				<input type="hidden" name="hidMakerPCd"	value="<%=apstrMakerPriCd%>">		<%'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ%>
				<input type="hidden" name="hidCoShohin"	value="<%=apstrComItemCd%>">		<%'共通商品ｺｰﾄﾞ%>
				<input type="hidden" name="hidFDBFLG"	value="<%=apstrFDBFLG%>">			<%'ITFｺｰﾄﾞ%>
				<input type="hidden" name="hidITFCode"	value="<%=apstrITFCd%>">			<%'FDBFLG%>				
			</form>
			</td>
		</tr>
		</table>
	</body>

<%
End sub
%>

<%
Function afGetData_Koshin()
'************************************************************************
'*  関数名　　: Function afGetData_Koshin()
'*  版数　　　: 001
'*  機能概要　: 更新ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True :ﾃﾞｰﾀ取得成功
'*			  : False:ﾃﾞｰﾀ取得失敗
'*  備考　　　:
'*  更新履歴　: 2010/08/09 Ver 001 版数を001とする  by 神田
'************************************************************************
	Dim xSql	'SQL文
	
	afGetData_Koshin = False
	
	'■■SQL文■■
	xSql = ""
	xSql = xSql & " SELECT 業者食材CD,"
	xSql = xSql & "        JANｺｰﾄﾞ,"
	xSql = xSql & "        業者食材名称,"
	xSql = xSql & "        業者食材ｶﾅ名称,"
	xSql = xSql & "        規格,"
	xSql = xSql & "        規格ｶﾅ名称,"
	xSql = xSql & "        取扱開始日,"
	xSql = xSql & "        取扱終了日,"
	xSql = xSql & "        単価単位,"
	xSql = xSql & "        発注単位,"
	xSql = xSql & "        発注入数,"
	xSql = xSql & "        消費税区分,"
	xSql = xSql & "        発注区分,"
	xSql = xSql & "        物流区分,"
	xSql = xSql & "        諸口区分,"
	xSql = xSql & "        仕入価格,"
	xSql = xSql & "        売価,"
	xSql = xSql & "        商品情報管理区分"
	xSql = xSql & " FROM M_業者食材"
	xSql = xSql & " WHERE 業者CD = " & Clng(Request("hidGyoshaCd"))
	xSql = xSql & " AND	業者食材CD = '" & Cstr(Request("hidGSyokuzaiCd")) & "'"
	
	'■■検索データの取得■■
	apintResultFlg = cfMkArraySearchData(xSql,apintUpCnt,apstrUpData,True)
	
	Select Case apintResultFlg
	Case SQL_DATA_NONE	'データ無し処理	
		Call csDisplayMsg(SQL_DATA_NONE,"","")
		Exit Function
		
	Case SQL_NG 		'エラー時
		Call csDisplayMsg(SQL_NG,"","")
		Exit Function
		
	Case SQL_SUCCESS	'ﾃﾞｰﾀ取得成功
	
		'ﾃﾞｰﾀｾｯﾄ
		apstrGSyokuzaiCd	= apstrUpData(0,0)	'業者食材ｺｰﾄﾞ
		apstrJanCd			= apstrUpData(1,0)	'JANｺｰﾄﾞ
		apstrGSyokuzaiNm	= apstrUpData(2,0)	'業者食材名称
		apstrGSyokuzaiKana	= apstrUpData(3,0)	'業者食材ｶﾅ名称
		apstrKikaku			= apstrUpData(4,0)	'規格
		apstrKikakuKana		= apstrUpData(5,0)	'規格ｶﾅ名称
		apstrToriFrom		= apstrUpData(6,0)	'取扱開始日
		apstrToriTo			= apstrUpData(7,0)	'取扱終了日
		apstrTanTani		= apstrUpData(8,0)	'単価単位
		apstrHacyuTani		= apstrUpData(9,0)	'発注単位
		apintHacyuIri		= Formatnumber(apstrUpData(10,0),3,-1,0,0)'発注入数
		apintSZeiKbn		= apstrUpData(11,0)	'消費税区分
		apintHacchuKbn		= apstrUpData(12,0)	'発注区分
		apintButuKbn		= apstrUpData(13,0)	'物流区分
		apintSyokutiKbn		= apstrUpData(14,0)	'諸口区分
		apstrShiire			= Formatnumber(apstrUpData(15,0),3,-1,0,0)'仕入価格
		apstrBaika			= Formatnumber(apstrUpData(16,0),3,-1,0,0)'売価
		apstrShohinkbn		= apstrUpData(17,0)	'商品情報管理区分
			
	End Select
	
	afGetData_Koshin = True

End Function
%>

<%
Function afSetFDB()
'************************************************************************
'*  関数名　　: Function afSetFDB()
'*  版数　　　: 001
'*  機能概要　: FDB商品ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True :ﾃﾞｰﾀ取得成功
'*			  : False:ﾃﾞｰﾀ取得失敗
'*  備考　　　:
'*  更新履歴　: 2010/08/09 Ver 001 版数を001とする  by 神田
'************************************************************************
	Dim xSql	'SQL文
	Dim xCnt	'検索ﾃﾞｰﾀ総数
	Dim xData()	'検索ﾃﾞｰﾀ
	Dim xResult	'検索結果
	
	afSetFDB = False
	
	'■■SQL文■■
	xSql = ""
	xSql = xSql & " SELECT	FDB使用区分"
	xSql = xSql & " FROM M_仕入先"
	xSql = xSql & " WHERE 仕入先CD = " & Clng(Request("hidGyoshaCd"))
	
	'■■検索データの取得■■
	xResult = cfMkArraySearchData(xSql,xCnt,xData,True)
	
	Select Case xResult
	Case SQL_DATA_NONE	'ﾃﾞｰﾀ無し処理	
		Call csDisplayMsg(SQL_DATA_NONE,"","")
		Exit Function
		
	Case SQL_NG 		'ｴﾗｰ時
		Call csDisplayMsg(SQL_NG,"","")
		Exit Function
		
	Case SQL_SUCCESS	'ﾃﾞｰﾀ取得成功
		apintFDBKbn = xData(0,0)
	End Select
	
	'更新画面作成の場合は関連商品存在ﾁｪｯｸ
	If apintPhase = G_CON_KOSHIN Then
		'□□SQL文□□
		xSql = ""
		xSql = xSql & " SELECT M_FDB商品情報_商品基本他.商品名・長,"
		xSql = xSql & "        M_FDB商品関連.ﾒｰｶｰｺｰﾄﾞ,"
		xSql = xSql & "        M_FDB商品関連.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ,"
		xSql = xSql & "        M_FDB商品関連.共通商品ｺｰﾄﾞ,"
		xSql = xSql & "        M_FDB商品関連.FDBFLG,"
		xSql = xSql & "        M_FDB商品関連.ITFｺｰﾄﾞ"
		xSql = xSql & " FROM M_FDB商品関連"
		xSql = xSql & " INNER JOIN M_FDB商品情報_商品基本他"
		xSql = xSql & " ON M_FDB商品情報_商品基本他.業者CD = (CASE WHEN M_FDB商品関連.FDBFLG = 1 THEN 0"
		xSql = xSql & "											ELSE M_FDB商品関連.業者CD END)"
		xSql = xSql & " AND M_FDB商品情報_商品基本他.ﾒｰｶｰｺｰﾄﾞ = M_FDB商品関連.ﾒｰｶｰｺｰﾄﾞ"
		xSql = xSql & " AND M_FDB商品情報_商品基本他.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = M_FDB商品関連.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ"
		xSql = xSql & " AND M_FDB商品情報_商品基本他.共通商品ｺｰﾄﾞ = M_FDB商品関連.共通商品ｺｰﾄﾞ"
		xSql = xSql & " WHERE M_FDB商品関連.業者CD = " & Clng(Request("hidGyoshaCd"))
		xSql = xSql & " AND M_FDB商品関連.企業CD = 0"
		xSql = xSql & " AND M_FDB商品関連.業者食材CD = '" & Cstr(Request("hidGSyokuzaiCd")) & "'"
		
		'■■検索データの取得■■
		xResult = cfMkArraySearchData(xSql,xCnt,xData,True)

		Select Case xResult

		Case SQL_NG 		'ｴﾗｰ時
			Call csDisplayMsg(SQL_NG,"","")
			Exit Function
			
		Case SQL_SUCCESS	'ﾃﾞｰﾀ取得成功
			apstrFDBName	= xData(0,0)
			apstrMakerCd	= xData(1,0)	'ﾒｰｶｰｺｰﾄﾞ
			apstrMakerPriCd	= xData(2,0)	'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
			apstrComItemCd	= xData(3,0)	'共通商品ｺｰﾄﾞ
			apstrFDBFLG		= xData(4,0)	'FDBFLG
			apstrITFCd		= xData(5,0)	'ITFｺｰﾄﾞ
		End Select

	End If
	
	afSetFDB = True

End Function
%>

<%
Function afChkToroku()
'************************************************************************
'*  関数名　　: Function afChkToroku()
'*  版数　　　: 001
'*  機能概要　: 新規ﾃﾞｰﾀ登録処理
'*  引数　　　: 無し
'*  戻り値　　: True: ﾃﾞｰﾀ登録成功
'*			  : False:ﾃﾞｰﾀ登録失敗
'*  備考　　　:
'*  更新履歴　: 2010/08/09 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql
Dim xResult
Dim xCnt
Dim xData()

	afChkToroku = False

	'更新日付を取得
	apstrTblDate = cfSetDatetime

	'■■M_業者食材に登録■■

	'○○ﾚｺｰﾄﾞの存在ﾁｪｯｸ○○
	xSql = ""
	xSql = xSql &" SELECT 業者CD,業者食材CD"
	xSql = xSql &" FROM   M_業者食材"
	xSql = xSql &" WHERE  業者CD =" & apstrGyosyaCd
	xSql = xSql &" AND    業者食材CD = '" & apstrGSyokuzaiCd & "'"

	'検索データの取得
	xResult = cfMkArraySearchData(xSql,xCnt,xData,True)
	Select Case xResult
	Case SQL_SUCCESS	'ﾃﾞｰﾀ有(重複処理)
'		Call asDisplayMsg(SQL_SUCCESS)
		Exit Function
	Case SQL_NG 		'ｴﾗｰ時
		Call csDisplayMsg(SQL_NG,"","")
		Exit Function
	End Select
	
	Call cfConnectDatabase	'データベース接続
	objConn.BeginTrans

	'○○登録○○
	xSql = ""
	xSql = xSql & " INSERT INTO M_業者食材 ("
	xSql = xSql & "             業者CD,"
	xSql = xSql & "             業者食材CD,"
	xSql = xSql & "             JANｺｰﾄﾞ,"
	xSql = xSql & "             業者食材名称,"
	xSql = xSql & "             業者食材ｶﾅ名称,"
	xSql = xSql & "             規格,"
	xSql = xSql & "             規格ｶﾅ名称,"
	xSql = xSql & "             取扱開始日,"
	xSql = xSql & "             取扱終了日,"
	xSql = xSql & "             単価単位,"
	xSql = xSql & "             発注単位,"
	xSql = xSql & "             発注入数,"
	xSql = xSql & "             消費税区分,"
	xSql = xSql & "             発注区分,"
	xSql = xSql & "             物流区分,"
	xSql = xSql & "             諸口区分,"
	xSql = xSql & "             仕入価格,"
	xSql = xSql & "             売価,"
	xSql = xSql & "             商品情報管理区分,"
	xSql = xSql & "             ﾕｰｻﾞID,"
	xSql = xSql & "             更新日付"
	xSql = xSql & ")VALUES("
	xSql = xSql &               apstrGyosyaCd & ","			'業者CD
	xSql = xSql & "'" &         apstrGSyokuzaiCd & "',"		'業者食材CD
	xSql = xSql & "'" &         apstrJanCd & "',"			'JANｺｰﾄﾞ
	xSql = xSql & "'" &         apstrGSyokuzaiNm & "',"		'業者食材名称
	xSql = xSql & "'" &         apstrGSyokuzaiKana & "',"	'業者食材ｶﾅ名称
	xSql = xSql & "'" &         apstrKikaku & "',"			'規格
	xSql = xSql & "'" &         apstrKikakuKana & "',"		'規格ｶﾅ名称
	xSql = xSql & "'" &         apstrToriFrom & "',"		'取扱開始日
	xSql = xSql & "'" &         apstrToriTo & "',"			'取扱終了日
	xSql = xSql &               apstrTanTani & ","			'単価単位
	xSql = xSql &               apstrHacyuTani & ","		'発注単位
	xSql = xSql &               apintHacyuIri & ","			'発注入数
	xSql = xSql &               apintSZeiKbn & ","			'消費税区分
	xSql = xSql &               apintHacchuKbn & ","		'発注区分
	xSql = xSql &               apintButuKbn & ","			'物流区分
	xSql = xSql &               apintSyokutiKbn & ","		'諸口区分
	xSql = xSql &               apstrShiire & ","			'仕入価格
	xSql = xSql &               apstrBaika & ","			'売価
	xSql = xSql &               apstrShohinkbn & ","		'商品情報管理区分
	xSql = xSql & "'" &         Session("LogonID") & "',"	'ﾕｰｻﾞID
	xSql = xSql & "'" &         apstrTblDate & "'"			'更新日付
	xSql = xSql & ")"

	'SQL実行
	objConn.EXECUTE xSql,xCnt
	If err = 0 Then
	'ﾛｸﾞを書く
		Call csInsLog(1,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	Else
	'ｴﾗｰ時
		objConn.RollbackTrans
		Call csDisplayMsg(SQL_NG,"","")
		Call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Exit Function
	End If
	
	'■■M_FDB商品関連・登録処理■■
	
	'○○登録ﾁｪｯｸ○○
	If apstrFDBName <> "" Then
		'商品情報ｷｰ項目の存在ﾁｪｯｸ
		If (apstrMakerCd <> "") And (apstrMakerPriCd <> "") And (apstrComItemCd <> "") Then
			
			'=====商品がﾏｽﾀに登録されているかﾁｪｯｸ==================
			xSql = ""
			xSql = xSql & " SELECT 業者CD"
			xSql = xSql & " FROM M_FDB商品情報_商品基本他"
			xSql = xSql & " WHERE 業者CD = " & apstrGyosyaCd
			xSql = xSql & " AND   ﾒｰｶｰｺｰﾄﾞ = '" & apstrMakerCd & "'"
			xSql = xSql & " AND   ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = '" & apstrMakerPriCd & "'"
			xSql = xSql & " AND   共通商品ｺｰﾄﾞ = '" & apstrComItemCd & "'"
			'SQL実行
			objRS.Open xSql,objConn
			If err<>0 Then
			'ﾒｯｾｰｼﾞ表示
				objConn.RollbackTrans
			    Call csDisplayMsg(SQL_NG,"","")
				Call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,TRUE)
				Exit Function
			End If

			'ﾃﾞｰﾀが存在しない場合はﾛｸﾞを書いて、M_FDB商品関連には登録しない
			If objRS.EOF=True Then
				Call csInsLog(1,xSql,0,ERR.NUMBER,"商品情報が存在しないのでM_FDB商品関連には登録しません。ｷｰ項目:[業者CD]="& apstrGyosyaCd & "[ﾒｰｶｰｺｰﾄﾞ]="& apstrMakerCd & "[ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ]="& apstrMakerPriCd & "[共通商品ｺｰﾄﾞ]="& apstrComItemCd,FALSE)
				objRS.Close
			'======================================================
			
			'商品はﾏｽﾀに存在
			Else
				objRS.Close
				'***重複ﾃﾞｰﾀ存在ﾁｪｯｸ***********************************************
				xSql = ""
				xSql = xSql & " SELECT 業者CD"
				xSql = xSql & " FROM   M_FDB商品関連"
				xSql = xSql & " WHERE  業者CD = " & apstrGyosyaCd
				xSql = xSql & " AND    企業CD = 0"
				xSql = xSql & " AND    業者食材CD = '" & apstrGSyokuzaiCd & "'"
				'SQL実行
				objRS.Open xSql,objConn
				If err<>0 Then
				'ｴﾗｰ時
					objConn.RollbackTrans
				    Call csDisplayMsg(SQL_NG,"","")
					Call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,TRUE)
					Exit Function
				End If

				If objRS.EOF=False Then
				'***'重複ﾃﾞｰﾀ有→ﾃﾞｰﾀ削除******************************************
					xSql = ""
					xSql = xSql & " DELETE FROM M_FDB商品関連"
					xSql = xSql & " WHERE 業者CD = " & apstrGyosyaCd
					xSql = xSql & " AND   企業CD = 0"
					xSql = xSql & " AND   業者食材CD = '" & apstrGSyokuzaiCd & "'"
		
					'SQL実行
					objConn.EXECUTE xSql,xCnt
					If err<>0 Then
					'ｴﾗｰ時
						objConn.RollbackTrans
						Call csDisplayMsg(SQL_NG,"","")
						Call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,TRUE)
						Exit Function
					End If
				End If
				objRS.Close
				
				'○○登録○○
				xSql = ""
				xSql = xSql & " INSERT INTO M_FDB商品関連 ("
				xSql = xSql & "             業者CD,"
				xSql = xSql & "             企業CD,"
				xSql = xSql & "             業者食材CD,"
				xSql = xSql & "             ﾒｰｶｰｺｰﾄﾞ,"
				xSql = xSql & "             ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ,"
				xSql = xSql & "             共通商品ｺｰﾄﾞ,"
				xSql = xSql & "             ITFｺｰﾄﾞ,"
				xSql = xSql & "             FDBFLG,"
				xSql = xSql & "             ﾕｰｻﾞID,"
				xSql = xSql & "             更新日付 "
				xSql = xSql & " ) VALUES ("
				xSql = xSql &               apstrGyosyaCd & ","
				xSql = xSql &               0 & ","
				xSql = xSql & "'" &         apstrGSyokuzaiCd & "',"
				xSql = xSql & "'" &         apstrMakerCd & "',"
				xSql = xSql & "'" &         apstrMakerPriCd & "',"
				xSql = xSql & "'" &         apstrComItemCd & "',"
				xSql = xSql & "'" &         apstrITFCd & "',"
				xSql = xSql &               apstrFDBFLG & ","
				xSql = xSql & "'" &         Session("LogonID") & "',"
				xSql = xSql & "'" &         apstrTblDate & "'"
				xSql = xSql & ")"

				'SQL実行 
				objConn.EXECUTE xSql,xCnt
				If err = 0 Then
				'ﾒｯｾｰｼﾞ表示
					Call csInsLog(1,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				Else
				'ｴﾗｰ時
					objConn.RollbackTrans
					Call csDisplayMsg(SQL_NG,"","")
					Call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,TRUE)
					Exit Function
				End If
			End If
		'ｷｰ項目が存在しない場合
		Else
			'ｴﾗｰ
			
		End If
	End If
	
	objConn.CommitTrans
	Call csDisplayMsg(1,"","")	
	
	'データベース接続解除
	Call cfCloseDatabase

	afChkToroku = True

End Function
%>


<%
Function afChkKoshin()
'************************************************************************
'*  関数名　　: Function afChkKoshin()
'*  版数　　　: 001
'*  機能概要　: 更新ﾃﾞｰﾀ登録処理
'*  引数　　　: 無し
'*  戻り値　　: True: ﾃﾞｰﾀ更新成功
'*			  : False:ﾃﾞｰﾀ更新失敗
'*  備考　　　:
'*  更新履歴　: 2010/08/09 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql
Dim xResult
Dim xCnt
Dim xData()

	afChkKoshin = False
	
	'更新日付を取得
	apstrTblDate = cfSetDatetime
	
	
	'■■M_業者食材を更新■■
	
	'○○存在ﾁｪｯｸ○○
	xSql = ""
	xSql = xSql & " SELECT 業者CD,業者食材CD"
	xSql = xSql & " FROM M_業者食材"
	xSql = xSql & " WHERE  業者CD = " & apstrGyosyaCd
	xSql = xSql & " AND    業者食材CD = '" & apstrGSyokuzaiCd & "'"
	
	'検索データの取得
	xResult = cfMkArraySearchData(xSql,xCnt,xData,True)
	Select Case xResult
	Case SQL_DATA_NONE,SQL_DATA_DEL	'ﾃﾞｰﾀ無処理(他ﾕｰｻﾞに削除されている)	
		Call csDisplayMsg(12,apstrGyosyaCd,apstrGSyokuzaiCd)
		Exit Function
		
	Case SQL_NG 		'ｴﾗｰ時
		Call csDisplayMsg(SQL_NG,"","")
		Exit Function
	End Select	


	'○○更新○○
	Call cfConnectDatabase	'データベース接続
	objConn.BeginTrans

	xSql = ""
	xSql = xSql & " UPDATE M_業者食材 SET"
	xSql = xSql & " 業者CD           = "  & apstrGyosyaCd & ","
	xSql = xSql & " 業者食材CD       = '" & apstrGSyokuzaiCd & "',"
	xSql = xSql & " JANｺｰﾄﾞ          = '" & apstrJanCd & "',"
	xSql = xSql & " 業者食材名称     = '" & apstrGSyokuzaiNm & "',"
	xSql = xSql & " 業者食材ｶﾅ名称   = '" & apstrGSyokuzaiKana & "',"
	xSql = xSql & " 規格             = '" & apstrKikaku & "',"
	xSql = xSql & " 規格ｶﾅ名称       = '" & apstrKikakuKana & "',"
	xSql = xSql & " 取扱開始日       = '" & apstrToriFrom & "',"
	xSql = xSql & " 取扱終了日       = '" & apstrToriTo & "',"
	xSql = xSql & " 単価単位         = "  & apstrTanTani & ","	
	xSql = xSql & " 発注単位         = "  & apstrHacyuTani & ","
	xSql = xSql & " 発注入数         = "  & apintHacyuIri & ","
	xSql = xSql & " 消費税区分       = "  & apintSZeiKbn & ","
	xSql = xSql & " 発注区分         = "  & apintHacchuKbn & ","
	xSql = xSql & " 物流区分         = "  & apintButuKbn & ","
	xSql = xSql & " 諸口区分         = "  & apintSyokutiKbn & ","
	xSql = xSql & " 仕入価格         = "  & apstrShiire & ","
	xSql = xSql & " 売価             = "  & apstrBaika & ","
	xSql = xSql & " 商品情報管理区分 = "  & apstrShohinkbn & ","
	xSql = xSql & " ﾕｰｻﾞID           = '" & Session("LogonID") & "',"
	xSql = xSql & " 更新日付         = '" & apstrTblDate & "'"
	xSql = xSql & " WHERE 業者CD = "& apstrGyosyaCd
	xSql = xSql & " AND   業者食材CD = '" & apstrGSyokuzaiCd & "'"
	
	'SQL実行
	objConn.EXECUTE xSql,xCnt
	If err = 0 Then
	'ﾛｸﾞを書く
		Call csInsLog(1,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	Else
	'ｴﾗｰ時
		objConn.RollbackTrans
		Call csDisplayMsg(SQL_NG,"","")
		Call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,TRUE)
		Exit Function
	End If
	
	
	'■■M_FDB商品関連・登録処理■■
	
	'***M_FDB商品関連のﾃﾞｰﾀ存在ﾁｪｯｸ*******************************
	xSql = ""
	xSql = xSql & " SELECT 業者CD"
	xSql = xSql & " FROM   M_FDB商品関連"
	xSql = xSql & " WHERE  業者CD = " & apstrGyosyaCd
	xSql = xSql & " AND    企業CD = 0"
	xSql = xSql & " AND    業者食材CD = '" & apstrGSyokuzaiCd & "'"
	'SQL実行
'	objRS.Close
	objRS.Open xSql,objConn
	If err<>0 Then
	'ｴﾗｰ時
		objConn.RollbackTrans
	    Call csDisplayMsg(SQL_NG,"","")
		Call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,TRUE)
		Exit Function
	End If

	If objRS.EOF=False Then
		'***'ﾃﾞｰﾀ有***********************************************
		xSql = ""
		xSql = xSql & " DELETE FROM M_FDB商品関連"
		xSql = xSql & " WHERE 業者CD = " & apstrGyosyaCd
		xSql = xSql & " AND   企業CD = 0"
		xSql = xSql & " AND   業者食材CD = '" & apstrGSyokuzaiCd & "'"
		
		'SQL実行
		objConn.EXECUTE xSql,xCnt
		If err<>0 Then
		'ｴﾗｰ時
			objConn.RollbackTrans
			Call csDisplayMsg(SQL_NG,"","")
			Call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,TRUE)
			Exit Function
		End If	
	End If
	objRS.Close

	'○○登録ﾁｪｯｸ○○
	'商品情報が入力されているかﾁｪｯｸ
	If apstrFDBName <> "" Then	
		'商品情報ｷｰ項目の存在ﾁｪｯｸ
		If (apstrMakerCd <> "") And (apstrMakerPriCd <> "") And (apstrComItemCd <> "") Then
			
			'=====商品がﾏｽﾀに登録されているかﾁｪｯｸ==================
			xSql = ""
			xSql = xSql & " SELECT 業者CD"
			xSql = xSql & " FROM M_FDB商品情報_商品基本他"
			xSql = xSql & " WHERE 業者CD = " & apstrGyosyaCd
			xSql = xSql & " AND   ﾒｰｶｰｺｰﾄﾞ = '" & apstrMakerCd & "'"
			xSql = xSql & " AND   ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = '" & apstrMakerPriCd & "'"
			xSql = xSql & " AND   共通商品ｺｰﾄﾞ = '" & apstrComItemCd & "'"
			'SQL実行
			objRS.Open xSql,objConn
			If err<>0 Then
			'ﾒｯｾｰｼﾞ表示
				objConn.RollbackTrans
			    Call csDisplayMsg(SQL_NG,"","")
				Call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,TRUE)
				Exit Function
			End If

			'ﾃﾞｰﾀが存在しない場合はﾛｸﾞを書いて、M_FDB商品関連には登録しない
			If objRS.EOF=True Then
				Call csInsLog(1,xSql,0,ERR.NUMBER,"商品情報が存在しないのでM_FDB商品関連には登録しません。ｷｰ項目:[業者CD]="& apstrGyosyaCd & "[ﾒｰｶｰｺｰﾄﾞ]="& apstrMakerCd & "[ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ]="& apstrMakerPriCd & "[共通商品ｺｰﾄﾞ]="& apstrComItemCd,FALSE)
			'======================================================
			
			'商品はﾏｽﾀに存在
			Else
				'○○登録○○
				xSql = ""
				xSql = xSql & " INSERT INTO M_FDB商品関連 ("
				xSql = xSql & "             業者CD,"
				xSql = xSql & "             企業CD,"
				xSql = xSql & "             業者食材CD,"
				xSql = xSql & "             ﾒｰｶｰｺｰﾄﾞ,"
				xSql = xSql & "             ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ,"
				xSql = xSql & "             共通商品ｺｰﾄﾞ,"
				xSql = xSql & "             ITFｺｰﾄﾞ,"
				xSql = xSql & "             FDBFLG,"
				xSql = xSql & "             ﾕｰｻﾞID,"
				xSql = xSql & "             更新日付 "
				xSql = xSql & " ) VALUES ("
				xSql = xSql &               apstrGyosyaCd & ","
				xSql = xSql &               0 & ","
				xSql = xSql & "'" &         apstrGSyokuzaiCd & "',"
				xSql = xSql & "'" &         apstrMakerCd & "',"
				xSql = xSql & "'" &         apstrMakerPriCd & "',"
				xSql = xSql & "'" &         apstrComItemCd & "',"
				xSql = xSql & "'" &         apstrITFCd & "',"
				xSql = xSql &               apstrFDBFLG & ","
				xSql = xSql & "'" &         Session("LogonID") & "',"
				xSql = xSql & "'" &         apstrTblDate & "'"
				xSql = xSql & ")"

			    'SQL実行 
				objConn.EXECUTE xSql,xCnt
				If err = 0 Then
				'ﾒｯｾｰｼﾞ表示
					Call csInsLog(1,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				Else
				'ｴﾗｰ時
					objConn.RollbackTrans
					Call csDisplayMsg(SQL_NG,"","")
					Call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,TRUE)
					Exit Function
				End If
			End If
			objRS.Close
		'ｷｰ項目が存在しない場合
		Else
			'ｴﾗｰ
			
		End If
	End If
	
	objConn.CommitTrans
	Call csDisplayMsg(2,"","")
	
	'データベース接続解除
	Call cfCloseDatabase

	afChkKoshin = True

End Function
%>

<%Function afDelData()
'************************************************************************
'*  関数名　　: Function afDelData()
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ削除処理
'*  引数　　　: 無し
'*  戻り値　　: True: ﾃﾞｰﾀ削除成功
'*			  : False:ﾃﾞｰﾀ削除失敗
'*  備考　　　:
'*  更新履歴　: 2010/08/09 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql
Dim xResult
Dim xCnt
Dim xData()

	afDelData = False

	'○○削除可能かﾁｪｯｸ○○
	If cfChkDltEnable(apstrGyosyaCd,apstrGSyokuzaiCd) = False Then Exit Function

	Call cfConnectDatabase	'データベース接続
	objConn.BeginTrans
	
	'■■M_業者食材の削除■■
	'○○存在ﾁｪｯｸ○○
	xSql = ""
	xSql = xSql & " SELECT 業者CD,業者食材CD"
	xSql = xSql & " FROM M_業者食材"
	xSql = xSql & " WHERE  業者CD = " & apstrGyosyaCd
	xSql = xSql & " AND    業者食材CD = '" & apstrGSyokuzaiCd & "'"
	
	'SQL実行
	objRS.Open xSql,objConn
	If err<>0 Then
	'ｴﾗｰ時
		objConn.RollbackTrans
	    Call csDisplayMsg(SQL_NG,"","")
		Call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,TRUE)
		Exit Function
	End If
	
	'ﾚｺｰﾄﾞが存在しない場合はｴﾗｰﾒｯｾｰｼﾞ表示
	If objRS.EOF=True Then
		objConn.RollbackTrans
		Call csDisplayMsg(12,apstrGyosyaCd,apstrGSyokuzaiCd)
		Call cfCloseDatabase	'データベース接続解除
		Exit Function
	Else
		'○○DELETE○○
		xSql = ""
		xSql = xSql & " DELETE FROM M_業者食材"
		xSql = xSql & " WHERE 業者CD = " & apstrGyosyaCd
		xSql = xSql & " AND   業者食材CD = '" & apstrGSyokuzaiCd & "'"
		
		'SQL実行
		objConn.EXECUTE xSql,xCnt
		If err = 0 Then
		'ﾛｸﾞを書く
			Call csInsLog(1,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Else
		'ｴﾗｰ時
			objConn.RollbackTrans
			Call csDisplayMsg(SQL_NG,"","")
			Call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,TRUE)
			Exit Function
		End If
	End If	
	objRS.Close
	
	'■■M_業者企業食材■■
	'○○存在ﾁｪｯｸ○○
	xSql = ""
	xSql = xSql & " SELECT 業者CD,業者食材CD"
	xSql = xSql & " FROM M_業者企業食材"
	xSql = xSql & " WHERE  業者CD = " & apstrGyosyaCd
	xSql = xSql & " AND    業者食材CD = '" & apstrGSyokuzaiCd & "'"
	
	'SQL実行
	objRS.Open xSql,objConn
	If err<>0 Then
	'ｴﾗｰ時
		objConn.RollbackTrans
	    Call csDisplayMsg(SQL_NG,"","")
		Call cfCloseDatabase	'データベース接続解除
		Exit Function
	End If
	
	If objRS.EOF=False Then
		'○○DELETE○○
		xSql = ""
		xSql = xSql & " DELETE FROM M_業者企業食材"
		xSql = xSql & " WHERE 業者CD = " & apstrGyosyaCd
		xSql = xSql & " AND   業者食材CD = '" & apstrGSyokuzaiCd & "'"
		
		'SQL実行
		objConn.EXECUTE xSql,xCnt
		If err = 0 Then
		'ﾛｸﾞを書く
			Call csInsLog(1,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Else
		'ｴﾗｰ時
			objConn.RollbackTrans
			Call csDisplayMsg(SQL_NG,"","")
			Call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,TRUE)
			Exit Function
		End If
	End If
	objRS.Close
	
	'■■M_業者企業食材■■
	'○○存在ﾁｪｯｸ○○
	xSql = ""
	xSql = xSql & " SELECT 業者CD,業者食材CD"
	xSql = xSql & " FROM M_FDB商品関連"
	xSql = xSql & " WHERE  業者CD = " & apstrGyosyaCd
	xSql = xSql & " AND    企業CD = 0"
	xSql = xSql & " AND    業者食材CD = '" & apstrGSyokuzaiCd & "'"
	
	'SQL実行
	objRS.Open xSql,objConn
	If err<>0 Then
	'ｴﾗｰ時
		objConn.RollbackTrans
	    Call csDisplayMsg(SQL_NG,"","")
		Call cfCloseDatabase	'データベース接続解除
		Exit Function
	End If
	
	If objRS.EOF=False Then	
		'○○DELETE○○
		xSql = ""
		xSql = xSql & " DELETE FROM M_FDB商品関連"
		xSql = xSql & " WHERE 業者CD = " & apstrGyosyaCd
		xSql = xSql & " AND   企業CD = 0"
		xSql = xSql & " AND   業者食材CD = '" & apstrGSyokuzaiCd & "'"
		
		'SQL実行
		objConn.EXECUTE xSql,xCnt
		If err = 0 Then
		'ﾛｸﾞを書く
			Call csInsLog(1,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Else
		'ｴﾗｰ時
			objConn.RollbackTrans
			Call csDisplayMsg(SQL_NG,"","")
			Call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,TRUE)
			Exit Function
		End If
	End If
	objRS.Close
	
	objConn.CommitTrans
	Call csDisplayMsg(3,"","")
	
	'データベース接続解除
	Call cfCloseDatabase

	afDelData = True

End Function
%>
