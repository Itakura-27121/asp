<%@ Language=VBScript %><% option explicit%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ﾌｧｲﾙ名		    : meisai.asp
'*  版数			: 002
'*  機能概要		: 検索結果画面表示・更新処理
'*  備考			:
'*  更新履歴　　	: 2004/12/08 Ver 001 版数を001とする  by 元野
'*  　　　　　　	: 2005/02/03 Ver 002 全面改訂         by 元野
'*  　　　　　　	: 2005/02/23 Ver 003 割引明細追加     by 元野
'*  　　　　　	: 2005/02/24 Ver 004 ｼﾝｴｰﾌｰﾂﾞ対応     by 元野
'*  　　　　　	: 2005/04/19 Ver 005 端数値引対応    by 山村
'************************************************************************
Response.Buffer = TRUE 
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=SELL_STYLESHEET%>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function CommandOK()
{
	parent.fraCommand.koushinimg.src="../images/koushin.gif";
	parent.fraCommand.koushinimg.disabled=false;
}
function CommandNo()
{
	parent.fraCommand.koushinimg.src="../images/koushin_disable.gif";
	parent.fraCommand.koushinimg.disabled=true;
}

function afCanmaFormat(xTexNm,xFieNm,xKbn,xWKbn,xIIdx)
{	
	var v_Keta;
	var v_Cnt;

	v_Cnt==0;
	
	
	if(xKbn == "0"){
		/* 件数 */
		v_Keta = 6;
	} else {
		/* 金額 */
		v_Keta = 9;
	}

	if(xWKbn=="0"){
		if(frmMeisai.hidUriCnt.value==1){v_Cnt=1;}
	}else{
		if(frmMeisai.hidNbkCnt.value==1){v_Cnt=1;}
	}

<%'∞∞∞ 追加 05/02/23 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	if(v_Cnt==1){
		if(frmMeisai.elements[xTexNm].value == ''){frmMeisai.elements[xTexNm].value = 0;}
			if(cfFormatNumber(frmMeisai.elements[xTexNm],v_Keta,0,1,false)==true){
				if(frmMeisai.elements[xTexNm].value=="NaN"){frmMeisai.elements[xTexNm].value = 0;}
			}	
	}else{
		if(frmMeisai.elements[xTexNm][xIIdx].value == ''){frmMeisai.elements[xTexNm][xIIdx].value = 0;}
			if(cfFormatNumber(frmMeisai.elements[xTexNm][xIIdx],v_Keta,0,1,false)==true){
				if(frmMeisai.elements[xTexNm][xIIdx].value=="NaN"){frmMeisai.elements[xTexNm][xIIdx].value = 0;}
			}
				
	}
<%'∞∞∞ 追加 05/02/23 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>

	afSaiKeisan(xTexNm,xKbn,xWKbn,xIIdx,v_Cnt);
	agSagakuDisp();
	if(v_Cnt==1){
		frmMeisai.elements[xFieNm].value=cfChgStrToNum(frmMeisai.elements[xTexNm].value);
	}else{
		frmMeisai.elements[xFieNm][xIIdx].value=cfChgStrToNum(frmMeisai.elements[xTexNm][xIIdx].value);
	}

}

function afSaiKeisan(xTexNm,xKbn,xWKbn,xIIdx2,xCnt)
{
	var v_Kensu;
	var v_Kingaku;
	var v_Sagaku;
	var v_Moto;
	var v_New;
	var v_Koumoku;
	var v_UriKbn;

	if(xCnt==1){
		v_Koumoku=Number(cfChgStrToNum(frmMeisai.elements[xTexNm].value))
		if(xWKbn=="0"){
			v_UriKbn=frmMeisai.hidUriKbn.value
		}	
	}else{
		v_Koumoku=Number(cfChgStrToNum(frmMeisai.elements[xTexNm][xIIdx2].value))
		if(xWKbn=="0"){
			v_UriKbn=frmMeisai.hidUriKbn[xIIdx2].value
		}	
	}
	
	/*明細合計件数と明細合計金額再計算*/
	if(xKbn == "0"){
		/* 件数 */
		if(xWKbn=="0"){
			/* 売上件数 */
			if(v_UriKbn==6){
				frmMeisai.hidUrietcKen.value=Number(cfChgStrToNum(frmMeisai.hidUrietcKen.value))-Number(cfChgStrToNum(frmMeisai.hidYobi.value))+v_Koumoku;
				frmMeisai.hidUrietcKin.value=Number(cfChgStrToNum(frmMeisai.hidUrietcKin.value))	
			}else{
				v_Kensu=Number(frmMeisai.hidGokeiKen.value)-Number(cfChgStrToNum(frmMeisai.hidYobi.value))+v_Koumoku;
				frmMeisai.hidGokeiKen.value=v_Kensu;
				frmMeisai.hidGokeiKenCa.value=v_Kensu;
			}
			cfFormatNumber(frmMeisai.hidGokeiKenCa,10);
			idGokeiKen.innerText=frmMeisai.hidGokeiKenCa.value;
		}else{
			/* 値引件数 */
			v_Kensu=Number(frmMeisai.hidWGokeiKen.value)-Number(cfChgStrToNum(frmMeisai.hidYobi.value))+v_Koumoku;
			frmMeisai.hidWGokeiKen.value=v_Kensu;
//add 2005/02/23 Start
			frmMeisai.hidWGokeiKenCa.value=v_Kensu;
			cfFormatNumber(frmMeisai.hidWGokeiKenCa,16);
			idWGokeiKen.innerText=frmMeisai.hidWGokeiKenCa.value;
//add 2005/02/23 End
		}
	}else{
		if(xWKbn=="0"){
			/* 売上金額 */
			if(v_UriKbn==6){
				frmMeisai.hidUrietcKin.value=Number(cfChgStrToNum(frmMeisai.hidUrietcKin.value))-Number(cfChgStrToNum(frmMeisai.hidYobi.value))+v_Koumoku;
			}else{
				v_Kingaku=Number(frmMeisai.hidGokeiKin.value)-Number(cfChgStrToNum(frmMeisai.hidYobi.value))+v_Koumoku;
				frmMeisai.hidGokeiKin.value=v_Kingaku;
				frmMeisai.hidGokeiKinCa.value=v_Kingaku;
			}
			cfFormatNumber(frmMeisai.hidGokeiKinCa,16);
			idGokeiKin.innerText=frmMeisai.hidGokeiKinCa.value;
			/* 売上入力差分 */
			v_Sagaku=Number(frmMeisai.hidSouUri.value)+Number(frmMeisai.hidservice.value)-Number(frmMeisai.hidWGokeiKin.value)-Number(frmMeisai.hidGokeiKin.value)-Number(frmMeisai.hidHasuNebiki.value);
			frmMeisai.hidSagaku.value=v_Sagaku;
			cfFormatNumber(frmMeisai.hidSagaku,16);
			idSagaku.innerText=frmMeisai.hidSagaku.value;
		}else{
			/* 値引金額 */
			v_Kingaku=Number(frmMeisai.hidWGokeiKin.value)-Number(cfChgStrToNum(frmMeisai.hidYobi.value))+v_Koumoku;
			frmMeisai.hidWGokeiKin.value=v_Kingaku;
//add 2005/02/23 Start
			frmMeisai.hidWGokeiKinCa.value=v_Kingaku;
			cfFormatNumber(frmMeisai.hidWGokeiKinCa,16);
			idWGokeiKin.innerText=frmMeisai.hidWGokeiKinCa.value;
//add 2005/02/23 End
		}
	}
	
}

function agSagakuDisp()
{

	/* 売上その他件数*/
	frmMeisai.hidUrietcKen.value=Number(cfChgStrToNum(frmMeisai.hidUrietcKen.value))
	cfFormatNumber(frmMeisai.hidUrietcKen,10);
	idUrietcKen.innerText=frmMeisai.hidUrietcKen.value
	/* 売上その他金額*/
	frmMeisai.hidUrietcKin.value=Number(cfChgStrToNum(frmMeisai.hidUrietcKin.value))
	cfFormatNumber(frmMeisai.hidUrietcKin,16);
	idUrietcKin.innerText=frmMeisai.hidUrietcKin.value

	/* 売上差額件数(日別合計-明細合計) */
	frmMeisai.hidHGokeiKenCa.value=frmMeisai.hidHGokeiKen.value-frmMeisai.hidGokeiKen.value;
	cfFormatNumber(frmMeisai.hidHGokeiKenCa,10);
	idHUriSagakuKen.innerText=frmMeisai.hidHGokeiKenCa.value
	/* 売上差額金額(日別合計-明細合計) */
	frmMeisai.hidHGokeiKinCa.value=frmMeisai.hidHGokeiKin.value-frmMeisai.hidGokeiKin.value;
	cfFormatNumber(frmMeisai.hidHGokeiKinCa,16);
	idHUriSagakuKin.innerText=frmMeisai.hidHGokeiKinCa.value
	
	/* 値引差額件数(日別合計-明細合計) */
	frmMeisai.hidHWGokeiKenCa.value=frmMeisai.hidHWGokeiKen.value-frmMeisai.hidWGokeiKen.value;
	cfFormatNumber(frmMeisai.hidHWGokeiKenCa,10);
	idHNbkSagakuKen.innerText=frmMeisai.hidHWGokeiKenCa.value
	/* 値引差額金額(日別合計-明細合計) */
	frmMeisai.hidHWGokeiKinCa.value=frmMeisai.hidHWGokeiKin.value-frmMeisai.hidWGokeiKin.value;
	cfFormatNumber(frmMeisai.hidHWGokeiKinCa,16);
	idHNbkSagakuKin.innerText=frmMeisai.hidHWGokeiKinCa.value

	/* 売上明細合計件数 */
	frmMeisai.hidGokeiKenCa.value=Number(frmMeisai.hidGokeiKen.value)+Number(cfChgStrToNum(frmMeisai.hidUrietcKen.value))
	cfFormatNumber(frmMeisai.hidGokeiKenCa,10);
	idGokeiKen.innerText=frmMeisai.hidGokeiKenCa.value;
	/* 売上明細合計金額 */
	frmMeisai.hidGokeiKinCa.value=Number(frmMeisai.hidGokeiKin.value)+Number(cfChgStrToNum(frmMeisai.hidUrietcKin.value))
	cfFormatNumber(frmMeisai.hidGokeiKinCa,16);
	idGokeiKin.innerText=frmMeisai.hidGokeiKinCa.value;
	/* 売上明細差分金額 = 総売上+ｻｰﾋﾞｽ料-値引明細合計金額-支払明細合計金額*/
	frmMeisai.hidSagaku.value=Number(frmMeisai.hidSouUri.value)+Number(frmMeisai.hidservice.value)+Number(frmMeisai.hidTax.value)-Number(frmMeisai.hidWGokeiKin.value)-Number(frmMeisai.hidGokeiKin.value)-Number(cfChgStrToNum(frmMeisai.hidUrietcKin.value))-Number(frmMeisai.hidHasuNebiki.value);
	cfFormatNumber(frmMeisai.hidSagaku,16);
	idSagaku.innerText=frmMeisai.hidSagaku.value;

//add 2005/02/23 Start
	/* 値引明細合計件数 */
	frmMeisai.hidWGokeiKenCa.value=frmMeisai.hidWGokeiKen.value;
	cfFormatNumber(frmMeisai.hidWGokeiKenCa,16);
	idWGokeiKen.innerText=frmMeisai.hidWGokeiKenCa.value;
	/* 値引明細合計件数 */
	frmMeisai.hidWGokeiKinCa.value=frmMeisai.hidWGokeiKin.value;
	cfFormatNumber(frmMeisai.hidWGokeiKinCa,16);
	idWGokeiKin.innerText=frmMeisai.hidWGokeiKinCa.value;
//add 2005/02/23 End
}

function afHidCanma()
{
	var xIntIdx;
	
	/*支払明細*/
	if(frmMeisai.hidUriCnt.value==1){
		frmMeisai.elements.hidMeiCnt.value=cfChgStrToNum(frmMeisai.elements.hidMeiCnt.value);
		frmMeisai.elements.hidMei.value=cfChgStrToNum(frmMeisai.elements.hidMei.value);
	}else{
		for(xIntIdx=0;xIntIdx<frmMeisai.hidUriCnt.value;xIntIdx++){
			frmMeisai.elements.hidMeiCnt[xIntIdx].value=cfChgStrToNum(frmMeisai.elements.hidMeiCnt[xIntIdx].value);
			frmMeisai.elements.hidMei[xIntIdx].value=cfChgStrToNum(frmMeisai.elements.hidMei[xIntIdx].value);
		}	
	}
	
	/*値引明細*/
	if(frmMeisai.hidNbkCnt.value==1){
		frmMeisai.elements.hidWMeiCnt.value=cfChgStrToNum(frmMeisai.elements.hidWMeiCnt.value);
		frmMeisai.elements.hidWMei.value=cfChgStrToNum(frmMeisai.elements.hidWMei.value);
	}else{
		for(xIntIdx=0;xIntIdx<frmMeisai.hidNbkCnt.value;xIntIdx++){
			frmMeisai.elements.hidWMeiCnt[xIntIdx].value=cfChgStrToNum(frmMeisai.elements.hidWMeiCnt[xIntIdx].value);
			frmMeisai.elements.hidWMei[xIntIdx].value=cfChgStrToNum(frmMeisai.elements.hidWMei[xIntIdx].value);
		}
	}
			
}

function afInputCheck()
{
	var jIdx;

	if(frmMeisai.hidUriCnt.value==1){
		for(jIdx=0;jIdx<frmMeisai.hidUriCnt.value;jIdx++){
		/* 支払明細４～２０件数 */
			if (cfChgStrToNum(frmMeisai.elements.txtMeiCnt.value)==null){alert("正しい数値を入力してください");frmMeisai.elements.txtMeiCnt.focus();return false;}
			if (frmMeisai.elements.txtMeiCnt.value>999999){alert("6桁以上の入力はできません");frmMeisai.elements.txtMeiCnt.focus();return false;}
			if (csFuncIsBlank(frmMeisai.elements.txtMeiCnt,frmMeisai.elements.hidShiharaiNm.value+"件数")==false){return false;}
			if (csFuncToHankaku(frmMeisai.elements.txtMeiCnt)==false){return false;}
			if (afPluschk(frmMeisai.elements.txtMeiCnt)==false){return false;}
		/* 支払明細４～２０金額 */
			if (cfChgStrToNum(frmMeisai.elements.txtMei.value)==null){alert("正しい数値を入力してください");frmMeisai.elements.txtMei.focus();return false;}
			if (frmMeisai.elements.txtMei.value>999999999){alert("9桁以上の入力はできません");frmMeisai.elements.txtMei.focus();return false;}
			if (csFuncIsBlank(frmMeisai.elements.txtMei,frmMeisai.elements.hidShiharaiNm.value+"金額")==false){return false;}
			if (csFuncToHankaku(frmMeisai.elements.txtMei)==false){return false;}
			if (afPluschk(frmMeisai.elements.txtMei)==false){return false;}
		}
	}else{
		for(jIdx=0;jIdx<frmMeisai.hidUriCnt.value;jIdx++){
		/* 支払明細４～２０件数 */
			if (cfChgStrToNum(frmMeisai.elements.txtMeiCnt[jIdx].value)==null){alert("正しい数値を入力してください");frmMeisai.elements.txtMeiCnt[jIdx].focus();return false;}
			if (frmMeisai.elements.txtMeiCnt[jIdx].value>999999){alert("6桁以上の入力はできません");frmMeisai.elements.txtMeiCnt[jIdx].focus();return false;}
			if (csFuncIsBlank(frmMeisai.elements.txtMeiCnt[jIdx],frmMeisai.elements.hidShiharaiNm[jIdx].value+"件数")==false){return false;}
			if (csFuncToHankaku(frmMeisai.elements.txtMeiCnt[jIdx])==false){return false;}
			if (afPluschk(frmMeisai.elements.txtMeiCnt[jIdx])==false){return false;}
		/* 支払明細４～２０金額 */
			if (cfChgStrToNum(frmMeisai.elements.txtMei[jIdx].value)==null){alert("正しい数値を入力してください");frmMeisai.elements.txtMei[jIdx].focus();return false;}
			if (frmMeisai.elements.txtMei[jIdx].value>999999999){alert("9桁以上の入力はできません");frmMeisai.elements.txtMei[jIdx].focus();return false;}
			if (csFuncIsBlank(frmMeisai.elements.txtMei[jIdx],frmMeisai.elements.hidShiharaiNm[jIdx].value+"金額")==false){return false;}
			if (csFuncToHankaku(frmMeisai.elements.txtMei[jIdx])==false){return false;}
			if (afPluschk(frmMeisai.elements.txtMei[jIdx])==false){return false;}
		}
	}
	

	if(frmMeisai.hidNbkCnt.value==1){
		for(jIdx=0;jIdx<frmMeisai.hidNbkCnt.value;jIdx++){
		/* 値引明細０～１５件数 */
			if (cfChgStrToNum(frmMeisai.elements.txtWMeiCnt.value)==null){alert("正しい数値を入力してください");frmMeisai.elements.txtWMeiCnt.focus();return false;}
			if (frmMeisai.elements.txtWMeiCnt.value>999999){alert("6桁以上の入力はできません");frmMeisai.elements.txtWMeiCnt.focus();return false;}
			if (csFuncIsBlank(frmMeisai.elements.txtWMeiCnt,frmMeisai.elements.hidNebikiNm.value+"件数")==false){return false;}
			if (csFuncToHankaku(frmMeisai.elements.txtWMeiCnt)==false){return false;}
			if (afPluschk(frmMeisai.elements.txtWMeiCnt)==false){return false;}
		/* 値引明細０～１５金額 */
			if (cfChgStrToNum(frmMeisai.elements.txtWMei.value)==null){alert("正しい数値を入力してください");frmMeisai.elements.txtWMei.focus();return false;}
			if (frmMeisai.elements.txtWMei.value>999999999){alert("9桁以上の入力はできません");frmMeisai.elements.txtWMei.focus();return false;}
			if (csFuncIsBlank(frmMeisai.elements.txtWMei,frmMeisai.elements.hidNebikiNm.value+"金額")==false){return false;}
			if (csFuncToHankaku(frmMeisai.elements.txtWMei)==false){return false;}
			if (afPluschk(frmMeisai.elements.txtWMei)==false){return false;}
		}
	}else{
		for(jIdx=0;jIdx<frmMeisai.hidNbkCnt.value;jIdx++){
		/* 値引明細０～１５件数 */
			if (cfChgStrToNum(frmMeisai.elements.txtWMeiCnt[jIdx].value)==null){alert("正しい数値を入力してください");frmMeisai.elements.txtWMeiCnt[jIdx].focus();return false;}
			if (frmMeisai.elements.txtWMeiCnt[jIdx].value>999999){alert("6桁以上の入力はできません");frmMeisai.elements.txtWMeiCnt[jIdx].focus();return false;}
			if (csFuncIsBlank(frmMeisai.elements.txtWMeiCnt[jIdx],frmMeisai.elements.hidNebikiNm[jIdx].value+"件数")==false){return false;}
			if (csFuncToHankaku(frmMeisai.elements.txtWMeiCnt[jIdx])==false){return false;}
			if (afPluschk(frmMeisai.elements.txtWMeiCnt[jIdx])==false){return false;}
		/* 値引明細０～１５金額 */
			if (cfChgStrToNum(frmMeisai.elements.txtWMei[jIdx].value)==null){alert("正しい数値を入力してください");frmMeisai.elements.txtWMei[jIdx].focus();return false;}
			if (frmMeisai.elements.txtWMei[jIdx].value>999999999){alert("9桁以上の入力はできません");frmMeisai.elements.txtWMei[jIdx].focus();return false;}
			if (csFuncIsBlank(frmMeisai.elements.txtWMei[jIdx],frmMeisai.elements.hidNebikiNm[jIdx].value+"金額")==false){return false;}
			if (csFuncToHankaku(frmMeisai.elements.txtWMei[jIdx])==false){return false;}
			if (afPluschk(frmMeisai.elements.txtWMei[jIdx])==false){return false;}
		}
	}

	return true;
}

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

<% call csFuncIsBlank %>
<% call csFuncToHankaku %>
<% call csFuncIsNumeric2 %>

var popHelp;
function ajPop(pPhase)
{
	asWindowChk();
	
	var url
	var option
	url = 'pop.asp?hidPopPhase=' + pPhase

	option = 'width=750,height=100,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

	popHelp = window.open(url,'Help',option)

}

//ﾎﾟｯﾌﾟｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (popHelp==null){
		return true;	}
	if (popHelp.closed){
		return true;
	}else{
		popHelp.close();}
}

//-->
</script>

<%
Dim apintError
Dim aglngKigyoCd				'所属企業コード
Dim agintkbn 					'本部or店舗
Dim agstrDate					'対象日
Dim agstrSessionID
Dim agintTenpo				    '店舗ﾃﾞｰﾀ
Dim agstrSql
Dim	agstrPosKbn					'POS区分

Dim agvalTblData()				'検索結果データ配列
Dim apvalTblCnt					'検索結果データ件数
Dim agUriMeisaiData()			'支払明細(名称)配列
Dim agUriMeisaiCnt				'支払明細(名称)件数
Dim agNbkMeisaiData()			'割引明細(名称)配列
Dim agNbkMeisaiCnt				'割引明細(名称)件数
Dim agDataSetTbl()				'データ保存配列
Dim agDataSetCnt				'データ保存配列
Dim agvalGouData()				'検索結果データ配列
Dim apvalGouCnt					'検索結果データ
Dim xGokeiken					'売上明細表示合計件数
Dim xGokeiKin					'売上明細表示合計金額
Dim xWGokeiken					'割引明細表示合計件数
Dim xWGokeiKin					'割引明細表示合計金額
Dim xHGokeiken					'日別売上表示合計件数
Dim xHGokeiKin					'日別売上表示合計金額
Dim xHWGokeiken					'日別割引表示合計件数
Dim xHWGokeiKin					'日別割引表示合計金額
Dim xSagaku						'売上表示差額
Dim xHUriSagakuKen
Dim xHUriSagakuKin
Dim xHNbkSagakuKen
Dim xHNbkSagakuKin
Dim xUrietcKen
Dim xUrietcKin

Dim agintMsg
Dim aglngUrikoushin()
Dim aglngNbkkoushin()

'∞∞∞ ｼﾝｴｰﾌｰﾂﾞ対応 05/02/24 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
Const DisabledKigyoCD = "12510481"
'∞∞∞ ｼﾝｴｰﾌｰﾂﾞ対応 05/02/24 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞

call cfFormatNumber

call asMain
call cfCloseDatabase	'接続解除


Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/12/08 Ver 001 版数を001とする  by 元野
'*  　　　　　: 2005/02/03 Ver 002 全面改訂         by 元野
'*  　　　　　: 2005/02/23 Ver 003 割引明細追加     by 元野
'*  　　　　　: 2005/02/24 Ver 004 ｼﾝｴｰﾌｰﾂﾞ対応     by 元野
'************************************************************************
	Dim apintIdx
	Dim apintFhase
	
	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
	apintFhase = request("hidPhase")

	aglngKigyoCd = session("wk_comcd")	'企業CD
	agintTenpo = request("selTenpo")	'店舗CD
	if request("Taisyo_Year")="" then
		agstrDate = request("hidDate")	'売上日
	else
		agstrDate = request("Taisyo_Year") & "/" & Request("Taisyo_Month") & "/" & request("Taisyo_Day")'売上日
	end if

	if not(cfConnectDatabase) then  'データベース接続
		call asDisplayMsg(99)		'接続エラー
		exit sub
	end if
	
	
	if apintFhase = 0 then				
	'----検索ボタン押下時----	
		
		if Not(Meisai_Set) then exit sub	'支払明細/割引明細(名称)セット
		if Not(Kensaku) then exit sub
		call SetHTML
	else								
	'----更新ボタン押下時----
						
		objConn.BeginTrans				'ﾄﾗﾝｻﾞｸｼｮﾝ

		if not(FncUriKoushin) then exit sub	'A_日別売上支払明細Fの更新/追加
		if not(FncNbkKoushin) then exit sub	'A_日別値引明細Fの更新/追加
		
		objConn.CommitTrans				'ｺﾐｯﾄ
		
		call asMessageHTML(agintMsg)
	end if
	
end sub

function POSKbn_Set
'************************************************************************************
'*  関数名　　: function POSKbn_Set() 
'*  版数　　　: 001
'*  機能概要　: POS区分セット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: M_売上区分とM_値引区分よりPOS区分取得 店舗CD優先,店舗CD=0は企業全体
'*  更新履歴　: 2004/12/08 Ver 001 版数を001とする  by 元野
'*  　　　　　: 2005/02/08 Ver 002 全面改訂         by 元野
'************************************************************************************
	Dim xIntIdx
	Dim xWhere(1)
	Dim agData()			
	Dim agCnt				
	
	xWhere(0) = " 店舗CD=" & agintTenpo	
	xWhere(1) = " 店舗CD=0"	
	
	POSKbn_Set=false
	
	for xIntIdx=0 to 1
		'SQL文作成
		agstrSql = " SELECT POS区分 FROM M_売上区分 WHERE 企業CD=" & aglngKigyoCd & " AND" & xWhere(xIntIdx)
		agstrSql = agstrSql & " UNION"
		agstrSql = agstrSql & " SELECT POS区分 FROM M_値引区分 WHERE 企業CD=" & aglngKigyoCd & " AND" & xWhere(xIntIdx)
				    
		'検索データの取得
		select case cfMkArraySearchData(agstrSql,agCnt,agData,false)
		case SQL_SUCCESS			'正常
			agstrPosKbn=agData(0,0)
			exit for
		case SQL_NG					'エラー
			asMessageHTML(SQL_NG)
			exit function
		case SQL_DATA_NONE			'検索データ無し
			If xIntIdx = 1 then
				asMessageHTML(6)
				exit function
			End If	
		end select	
	next   
	
	POSKbn_Set=true
	
end function

function Meisai_Set
'************************************************************************
'*  関数名　　: function Meisai_Set() 
'*  版数　　　: 001
'*  機能概要　: 支払明細セット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: M_売上区分より取得 店舗CD優先,店舗CD=0は企業全体
'*  更新履歴　: 2004/12/08 Ver 001 版数を001とする  by 元野
'*  　　　　　: 2005/02/03 Ver 002 全面改訂         by 元野
'************************************************************************
	Dim xIntIdx
	Dim xIdx
	Dim xMeisaiCnt
	Dim xWhere(1)
	
	xWhere(0) = " 店舗CD=" & agintTenpo	
	xWhere(1) = " 店舗CD=0"	
	
	Meisai_Set=false

	'POS区分セット
	if not(POSKbn_Set) then exit function
	
	for xIntIdx=0 to 1
		'SQL文作成(M_売上区分)
		agstrSql = " SELECT 売上区分CD," & _
				   " CASE WHEN 支払項目名='' THEN '支払明細'+convert(varchar,売上区分CD) ELSE 支払項目名 END," & _
				   " POS区分,売上区分 FROM M_売上区分" & _
				   " WHERE 企業CD=" & aglngKigyoCd & " AND" & xWhere(xIntIdx) & _
				   " AND POS区分=" & agstrPosKbn & _
				   " ORDER BY 優先順位,売上区分CD "
				    
		'検索データの取得
		if agstrPosKbn="0" then
			select case cfMkArraySearchData(agstrSql,agDataSetCnt,agDataSetTbl,false)
			case SQL_SUCCESS	'正常
				agUriMeisaiCnt=agDataSetCnt+3
				ReDim agUriMeisaiData(3,agUriMeisaiCnt)
				agUriMeisaiData(0,0)=1
				agUriMeisaiData(1,0)="現金"
				agUriMeisaiData(2,0)=agstrPosKbn
				agUriMeisaiData(3,0)=0
				agUriMeisaiData(0,1)=2
				agUriMeisaiData(1,1)="売掛金"
				agUriMeisaiData(2,1)=agstrPosKbn
				agUriMeisaiData(3,1)=5
				agUriMeisaiData(0,2)=3
				agUriMeisaiData(1,2)="クレジット"
				agUriMeisaiData(2,2)=agstrPosKbn
				agUriMeisaiData(3,2)=1
				for xIdx = 0 to agDataSetCnt-1
					agUriMeisaiData(0,xIdx+3)=agDataSetTbl(0,xIdx)
					agUriMeisaiData(1,xIdx+3)=agDataSetTbl(1,xIdx)
					agUriMeisaiData(2,xIdx+3)=agDataSetTbl(2,xIdx)
					agUriMeisaiData(3,xIdx+3)=agDataSetTbl(3,xIdx)
				next
				exit for
			case SQL_NG			'エラー
				asMessageHTML(SQL_NG)
				exit function
			case SQL_DATA_NONE	'検索データ無し
			end select	
		else	
			select case cfMkArraySearchData(agstrSql,agUriMeisaiCnt,agUriMeisaiData,false)
			case SQL_SUCCESS	'正常
				exit for
			case SQL_NG			'エラー
				asMessageHTML(SQL_NG)
				exit function
			case SQL_DATA_NONE	'検索データ無し
			end select	
		end if	
	next   

	'割引明細(名称)セット
	if not(Wari_Meisai_Set) then exit function
	
	Meisai_Set=true
	
end function

function Wari_Meisai_Set
'************************************************************************
'*  関数名　　: function Wari_Meisai_Set() 
'*  版数　　　: 001
'*  機能概要　: 割引明細セット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: M_値引区分より取得 店舗CD優先,店舗CD=0は企業全体
'*  更新履歴　: 2004/12/08 Ver 001 版数を001とする  by 元野
'*  　　　　　: 2005/02/03 Ver 002 全面改訂         by 元野
'************************************************************************
	Dim xIntIdx
	Dim xWhere(1)
	
	xWhere(0) = " 店舗CD=" & agintTenpo	
	xWhere(1) = " 店舗CD=0"	
	
	Wari_Meisai_Set=false
	
	for xIntIdx=0 to 1
		'SQL文作成(M_値引区分)
		agstrSql = " SELECT 値引区分CD," & _
				   " case when 項目名='' then '値引明細'+convert(varchar,値引区分CD) else 項目名 end," & _
				   " POS区分,値引区分 FROM M_値引区分" & _
				   " WHERE 企業CD=" & aglngKigyoCd & " AND" & xWhere(xIntIdx) & _
				   " AND POS区分=" & agstrPosKbn & _
				   " ORDER BY 優先順位,値引区分CD "
				    
		'検索データの取得
		select case cfMkArraySearchData(agstrSql,agNbkMeisaiCnt,agNbkMeisaiData,false)
		case SQL_SUCCESS			'正常
			exit for
		case SQL_NG					'エラー
			asMessageHTML(SQL_NG)
			exit function
		case SQL_DATA_NONE			'検索データ無し
		end select	
	next   
	
	Wari_Meisai_Set=true
	
end function

function FncUriKoushin()
'************************************************************************
'*  関数名　　: FncUriKoushin() 
'*  版数　　　: 001
'*  機能概要　: データ更新/追加
'*  引数　　　: 無し
'*  戻り値　　: False:エラー True:正常
'*  備考　　　:
'*  更新履歴　: 2004/12/09 Ver 001 版数を001とする  by 元野
'*  　　　　　: 2005/02/03 Ver 002 全面改訂         by 元野
'************************************************************************
Dim xSql
Dim xInt
Dim xSysDate
Dim agGetMeiTblData()
Dim apGetMeiTblCnt
Dim xIdxPlus

Dim xUriKbnCD
Dim xUriKbn
Dim xUriCnt
Dim xUriKin

	FncUriKoushin = false
	
	xSysDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	xIdxPlus=2

	'SQL文作成(A_日別売上F)
	xSql = " SELECT Count(企業CD) AS 企業Cnt FROM A_日別売上支払明細F"
	xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
	xSql = xSql & " AND 店舗CD=" & agintTenpo
	xSql = xSql & " AND 売上日='" & agstrDate & "'"
   
	'検索データの取得
	select case cfMkArraySearchData(xSql,apGetMeiTblCnt,agGetMeiTblData,False)
	case SQL_NG
	'エラー
		asMessageHTML(SQL_NG)
		exit function
	end select	
	
	xUriKbnCD = Split(Request("hidUriKbnCD"),",")
	xUriKbn = Split(Request("hidUriKbn"),",")
	xUriCnt = Split(Request("hidMeiCnt"),",")
	xUriKin = Split(Request("hidMei"),",")
	
	If agGetMeiTblData(0,0) ="0" Then
	'新規追加
		xSql = " INSERT INTO A_日別売上支払明細F"
		xSql = xSql & " (企業CD,店舗CD,売上日,"
		For xInt = 0 To ubound(xUriKbnCD)
			xSql = xSql & "計" & trim(xUriKbnCD(xInt)) & "回数,計" & trim(xUriKbnCD(xInt)) & "金額,"
		Next			
		xSql = xSql & " ﾕｰｻﾞID,更新日付)" 
		xSql = xSql & " VALUES ("
		xSql = xSql & aglngKigyoCd & ","
		xSql = xSql & agintTenpo & ","
		xSql = xSql & "'" & agstrDate & "',"
		For xInt = 0 To ubound(xUriKbnCD)
			xSql = xSql & cfSetZero(trim(xUriCnt(xInt))) & ","
			xSql = xSql & cfSetZero(trim(xUriKin(xInt))) & ","
		Next
		xSql = xSql & "'" & Session("LogonID") & "'"
		xSql = xSql & ",'" & xSysDate & "')"
					
		objConn.execute xSql
	
		if err<>0 then
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			call asMessageHTML(99)
			exit function
		end if
		
		agintMsg=0
	else
	'更新		
		xSql = " UPDATE A_日別売上支払明細F SET"
		For xInt = 0 To ubound(xUriKbnCD)
			xSql = xSql & " 計" & trim(xUriKbnCD(xInt)) & "回数=" & cfSetZero(trim(xUriCnt(xInt))) & ","
			xSql = xSql & " 計" & trim(xUriKbnCD(xInt)) & "金額=" & cfSetZero(trim(xUriKin(xInt))) & ","
		Next			
		xSql = xSql & " ﾕｰｻﾞID='" & Session("LogonID") & "',"
		xSql = xSql & " 更新日付='" & xSysDate & "'"
		xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
		xSql = xSql & " AND 店舗CD=" & agintTenpo
		xSql = xSql & " AND 売上日='" & agstrDate & "'"

		objConn.execute xSql

		if err<>0 then
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			call asMessageHTML(99)
			exit function
		end if
		
		agintMsg=1

	End if
	
	FncUriKoushin = true

end function

function FncNbkKoushin()
'************************************************************************
'*  関数名　　: FncNbkKoushin() 
'*  版数　　　: 001
'*  機能概要　: データ更新/追加
'*  引数　　　: 無し
'*  戻り値　　: False:エラー True:正常
'*  備考　　　:
'*  更新履歴　: 2004/12/09 Ver 001 版数を001とする  by 元野
'*  　　　　　: 2005/02/03 Ver 002 全面改訂         by 元野
'************************************************************************
Dim xSql
Dim xInt
Dim xSysDate
Dim agGetMeiTblData()
Dim apGetMeiTblCnt
Dim xIdxPlus

Dim xNbkKbnCD
Dim xNbkKbn
Dim xNbkCnt
Dim xNbkKin

	FncNbkKoushin = false
	
	xSysDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	xIdxPlus=2

	'SQL文作成(A_日別売上F)
	xSql = " SELECT Count(企業CD) AS 企業Cnt FROM A_日別値引明細F"
	xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
	xSql = xSql & " AND 店舗CD=" & agintTenpo
	xSql = xSql & " AND 売上日='" & agstrDate & "'"
   
	'検索データの取得
	select case cfMkArraySearchData(xSql,apGetMeiTblCnt,agGetMeiTblData,FALSE)
	case SQL_NG
	'エラー
		asMessageHTML(SQL_NG)
		exit function
	end select	
	
	xNbkKbnCD = Split(Request("hidNbkKbnCD"),",")
	xNbkKbn = Split(Request("hidNbkKbn"),",")
	xNbkCnt = Split(Request("hidWMeiCnt"),",")
	xNbkKin = Split(Request("hidWMei"),",")

	If agGetMeiTblData(0,0) ="0" Then
	'新規追加
		xSql = " INSERT INTO A_日別値引明細F"
		xSql = xSql & " (企業CD,店舗CD,売上日,"
		For xInt = 0 To ubound(xNbkKbnCD)
			IF trim(xNbkKbnCD(xInt)) =0 then
				xSql = xSql & "単品値引回数,単品値引金額,"
			else	
				xSql = xSql & "値引" & trim(xNbkKbnCD(xInt)) & "回数,値引" & trim(xNbkKbnCD(xInt)) & "金額,"
			end if
		Next			
		xSql = xSql & " ﾕｰｻﾞID,更新日付)" 
		xSql = xSql & " VALUES ("
		xSql = xSql & aglngKigyoCd & ","
		xSql = xSql & agintTenpo & ","
		xSql = xSql & "'" & agstrDate & "',"
		For xInt = 0 To ubound(xNbkKbnCD)
			IF trim(xNbkKbnCD(xInt)) =0 then
				xSql = xSql & cfSetZero(trim(xNbkCnt(xInt))) & ","
				xSql = xSql & cfSetZero(trim(xNbkKin(xInt))) & ","
			else	
				xSql = xSql & cfSetZero(trim(xNbkCnt(xInt))) & ","
				xSql = xSql & cfSetZero(trim(xNbkKin(xInt))) & ","
			end if	
		Next
		xSql = xSql & "'" & Session("LogonID") & "'"
		xSql = xSql & ",'" & xSysDate & "')"
					
		objConn.execute xSql
	
		if err<>0 then
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			call asMessageHTML(99)
			exit function
		end if
		
		agintMsg=0
	else
	'更新		
		xSql = " UPDATE A_日別値引明細F SET"
		For xInt = 0 To ubound(xNbkKbnCD)
			IF trim(xNbkKbnCD(xInt)) =0 then
				xSql = xSql & " 単品値引回数=" & cfSetZero(trim(xNbkCnt(xInt))) & ","
				xSql = xSql & " 単品値引金額=" & cfSetZero(trim(xNbkKin(xInt))) & ","
			else	
				xSql = xSql & " 値引" & trim(xNbkKbnCD(xInt)) & "回数=" & cfSetZero(trim(xNbkCnt(xInt))) & ","
				xSql = xSql & " 値引" & trim(xNbkKbnCD(xInt)) & "金額=" & cfSetZero(trim(xNbkKin(xInt))) & ","
			end if
		Next			
		xSql = xSql & " ﾕｰｻﾞID='" & Session("LogonID") & "',"
		xSql = xSql & " 更新日付='" & xSysDate & "'"
		xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
		xSql = xSql & " AND 店舗CD=" & agintTenpo
		xSql = xSql & " AND 売上日='" & agstrDate & "'"

		objConn.execute xSql

		if err<>0 then
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			call asMessageHTML(99)
			exit function
		end if
		
		agintMsg=1

	End if
	
	FncNbkKoushin = true

end function

function Kensaku
'************************************************************************
'*  関数名　　: function Kensaku() 
'*  版数　　　: 001
'*  機能概要　: 検索＆格納処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/12/08 Ver 001 版数を001とする  by 元野
'*  　　　　　: 2005/02/03 Ver 002 全面改訂         by 元野
'************************************************************************
	Dim xIntIdx
	
	Kensaku=false
	
'∞∞∞ 表示項目が増えたためコメント Start ∞∞∞
	'SQL文作成(A_日別売上F)
'	agstrSql = " SELECT A_日別売上F.総売上,A_日別売上F.銀行入金額,A_日別売上F.過不足,"
'	agstrSql = agstrSql & " A_日別売上F.純売上,A_日別売上F.繰越準備金,"
'	agstrSql = agstrSql & " A_日別売上F.現金売上件数,A_日別売上F.現金売上金額,"
'    agstrSql = agstrSql & " A_日別売上F.掛売売上件数,A_日別売上F.掛売売上金額,"
'    agstrSql = agstrSql & " A_日別売上F.ｸﾚｼﾞｯﾄ売上件数,A_日別売上F.ｸﾚｼﾞｯﾄ売上金額,"
'	for xIntIdx=4 to 20
'		agstrSql = agstrSql & " A_日別売上支払明細F.計" & xIntIdx & "回数,A_日別売上支払明細F.計" & xIntIdx & "金額,"
'	Next
'	agstrSql = agstrSql & " A_日別売上F.消費税"
'	agstrSql = agstrSql & " FROM A_日別売上F LEFT JOIN A_日別売上支払明細F"
'	agstrSql = agstrSql & " ON (A_日別売上F.売上日 = A_日別売上支払明細F.売上日)"
'	agstrSql = agstrSql & " AND (A_日別売上F.店舗CD = A_日別売上支払明細F.店舗CD)"
'	agstrSql = agstrSql & " AND (A_日別売上F.企業CD = A_日別売上支払明細F.企業CD)"
'	agstrSql = agstrSql & " WHERE A_日別売上F.企業CD=" & aglngKigyoCd
'	agstrSql = agstrSql & " AND A_日別売上F.店舗CD=" & agintTenpo
'	agstrSql = agstrSql & " AND A_日別売上F.売上日='" & agstrDate & "'"
'∞∞∞ 表示項目が増えたためコメント End ∞∞∞∞

	'SQL文作成(A_日別売上F/A_日別売上支払明細F/A_日別値引明細F)
	agstrSql = " SELECT A_日別売上.総売上,A_日別売上.銀行入金額,A_日別売上.過不足,"
	agstrSql = agstrSql & " A_日別売上.純売上,A_日別売上.繰越準備金,A_日別売上.消費税,"
	agstrSql = agstrSql & " A_日別売上.現金売上件数,A_日別売上.現金売上金額,"
	agstrSql = agstrSql & " A_日別売上.ｸﾚｼﾞｯﾄ売上件数,A_日別売上.ｸﾚｼﾞｯﾄ売上金額,"
	agstrSql = agstrSql & " A_日別売上.金券売上件数,A_日別売上.金券売上金額,"
	agstrSql = agstrSql & " A_日別売上.ｸｰﾎﾟﾝ売上釣銭あり件数,A_日別売上.ｸｰﾎﾟﾝ売上釣銭あり金額,"
	agstrSql = agstrSql & " A_日別売上.ｸｰﾎﾟﾝ売上釣銭なし件数,A_日別売上.ｸｰﾎﾟﾝ売上釣銭なし金額,"
	agstrSql = agstrSql & " A_日別売上.掛売売上件数,A_日別売上.掛売売上金額,"
	agstrSql = agstrSql & " A_日別売上.割引件数,A_日別売上.割引金額,"
	agstrSql = agstrSql & " A_日別売上.値引件数,A_日別売上.値引金額,"
	agstrSql = agstrSql & " A_日別売上.販促券件数,A_日別売上.販促券金額,"
	agstrSql = agstrSql & " A_日別売上.端数値引件数,A_日別売上.端数値引金額,"
	for xIntIdx=1 to 21
		agstrSql = agstrSql & " A_日別支払.計" & xIntIdx & "回数,A_日別支払.計" & xIntIdx & "金額,"
	Next
	agstrSql = agstrSql & " A_日別値引.単品値引回数,A_日別値引.単品値引金額,"
	for xIntIdx=1 to 15
		agstrSql = agstrSql & " A_日別値引.値引" & xIntIdx & "回数,A_日別値引.値引" & xIntIdx & "金額,"
	Next
	agstrSql = agstrSql & " A_日別売上.ｻｰﾋﾞｽ料"
	agstrSql = agstrSql & " FROM"
	agstrSql = agstrSql & "     (SELECT * FROM A_日別売上F"
	agstrSql = agstrSql & "       WHERE A_日別売上F.企業CD=" & aglngKigyoCd
	agstrSql = agstrSql & "         AND A_日別売上F.店舗CD=" & agintTenpo
	agstrSql = agstrSql & "         AND A_日別売上F.売上日='" & agstrDate & "') A_日別売上"
	agstrSql = agstrSql & " LEFT JOIN"
	agstrSql = agstrSql & "     (SELECT * FROM A_日別売上支払明細F" 
	agstrSql = agstrSql & "       WHERE A_日別売上支払明細F.企業CD=" & aglngKigyoCd
	agstrSql = agstrSql & "         AND A_日別売上支払明細F.店舗CD=" & agintTenpo
	agstrSql = agstrSql & "         AND A_日別売上支払明細F.売上日='" & agstrDate & "') A_日別支払" 
	agstrSql = agstrSql & "  ON A_日別売上.売上日 = A_日別支払.売上日" 
	agstrSql = agstrSql & "     AND A_日別売上.店舗CD = A_日別支払.店舗CD" 
	agstrSql = agstrSql & "     AND A_日別売上.企業CD = A_日別支払.企業CD" 
	agstrSql = agstrSql & " LEFT JOIN" 
	agstrSql = agstrSql & "     (SELECT * FROM A_日別値引明細F"
	agstrSql = agstrSql & "       WHERE A_日別値引明細F.企業CD=" & aglngKigyoCd
	agstrSql = agstrSql & "         AND A_日別値引明細F.店舗CD=" & agintTenpo
	agstrSql = agstrSql & "         AND A_日別値引明細F.売上日='" & agstrDate & "') A_日別値引" 
	agstrSql = agstrSql & "  ON A_日別売上.売上日 = A_日別値引.売上日" 
	agstrSql = agstrSql & "     AND A_日別売上.店舗CD = A_日別値引.店舗CD" 
	agstrSql = agstrSql & "     AND A_日別売上.企業CD = A_日別値引.企業CD"

	'検索データの取得
	select case cfMkArraySearchData(agstrSql,apvalTblCnt,agvalTblData,false)
	case SQL_NG
	'エラー
		asMessageHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		asMessageHTML(5)
		exit function
	end select	
	
	Kensaku = true
	
end function

function SetHTML
'************************************************************************
'*  関数名　　: function SetHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成(検索結果)
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/12/08 Ver 001 版数を001とする  by 元野
'*  　　　　　: 2005/02/03 Ver 002 全面改訂         by 元野
'*  　　　　　: 2005/02/23 Ver 003 割引明細追加     by 元野
'************************************************************************
	Dim xIdx
	Dim xIdxPlus
	
	xIdxPlus=2
	xGokeiken=0
	xGokeiKin=0
	xWGokeiken=0
	xWGokeiKin=0
	xSagaku=0
	xUrietcken=0
	xUrietckin=0

%>
<body onload="CommandOK();agSagakuDisp();afHidCanma();" onunload="asWindowChk();">
	<form name="frmMeisai" method="post" target="fraMeisai" onsubmit="return false" action="meisai.asp?hidPhase=1&amp;hidstart=<%=request("hidstart")%>&amp;nextjyoken=<%=request("nextjyoken")%>">
		<%call asFieldHTML%>	<br>
	<table ALIGN="center" VALIGN="top" WIDTH="750px" BORDER="0" CELLSPACING="1" CELLPADDING="0" bordercolor="<%=BUYING_TABLE_BORDERCOLOR%>" bordercolordark="<%=SELL_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=SELL_TABLE_BORDERCOLORLIGHT%>">
	<tr><td  valign="top" WIDTH="50%" >
		<table ALIGN="center" VALIGN="top" WIDTH="100%" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<%=BUYING_TABLE_BORDERCOLOR%>" bordercolordark="<%=SELL_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=SELL_TABLE_BORDERCOLORLIGHT%>">
		<tr height="20px">
			<td align="center" bgcolor="<%=SELL_TABLE_TITLE%>" width="40%" nowrap>
<%'∞∞∞ 名称変更 05/02/23 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
  '				<font color="white">支払内訳</font></td>%>
				<font color="white">支払明細</font></td>
<%'∞∞∞ 名称変更 05/02/23 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
			<td align="center" bgcolor="<%=SELL_TABLE_TITLE%>" width="25%" nowrap>
				<font color="white">件数</font></td>
			<td align="center" bgcolor="<%=SELL_TABLE_TITLE%>" width="35%" nowrap>
				<font color="white">金額</font></td>

<%'∞∞∞ 合計欄追加 05/02/23 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
		<tr height="24px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" nowrap align="left" width="40%">
				<font color="white">支払明細合計</font></td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="25%" nowrap><label id="idGokeiKen"></label>&nbsp;件&nbsp;</td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="35%" nowrap><label id="idGokeiKin"></label>&nbsp;円&nbsp;</td></tr>
<%'∞∞∞ 合計欄追加 05/02/23 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
		<%if agstrPosKbn = "1" then
				xGokeiKen=FormatNumber(agvalTblData(6,0),0)
				xGokeiKin=replace(FormatNumber(agvalTblData(7,0),0),",","")			
		%>
			<tr height="24px">
				<td bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">現金</font></td>
				<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><%=FormatNumber(agvalTblData(6,0),0)%>&nbsp;件&nbsp;</td>
				<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><%=FormatNumber(agvalTblData(7,0),0)%>&nbsp;円&nbsp;</td>
		<%end if
		'支払明細０～２０
		For xIdx = 0 To agUriMeisaiCnt-1%>
			<tr height="20px">
				<td bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white"><%=agUriMeisaiData(1,xIdx)%></font>
					<input type="hidden" name="hidUriKbn" value="<%=agUriMeisaiData(3,xIdx)%>">
					<input type="hidden" name="hidShiharaiNm" value="<%=agUriMeisaiData(1,xIdx)%>">
					<input type="hidden" name="hidUriKbnCD" value="<%=agUriMeisaiData(0,xIdx)%>"></td>
				<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>
					<input type="text" name="txtMeiCnt" style="text-align:right;width:65%" maxlength="7" 
					    onfocus="frmMeisai.hidYobi.value=this.value;this.select();" 
					    onchange="afCanmaFormat('txtMeiCnt','hidMeiCnt','0','0',<%=xIdx%>);"
					    value="<%=FormatNumber(cfSetZero(agvalTblData(26+((Cint(agUriMeisaiData(0,xIdx))-1)*xIdxPlus),0)),0)%>">&nbsp;件&nbsp;</td>
				<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>
					<input type="text" name="txtMei" style="text-align:right;width:70%" maxlength="11"
					    onfocus="frmMeisai.hidYobi.value=this.value;this.select();" 
					    onchange="afCanmaFormat('txtMei','hidMei','1','0',<%=xIdx%>);" 
					    value="<%=FormatNumber(cfSetZero(agvalTblData(27+((Cint(agUriMeisaiData(0,xIdx))-1)*xIdxPlus),0)),0)%>">&nbsp;円&nbsp;</td></tr>
					<input type="hidden" name="hidMeiCnt" value="<%=FormatNumber(cfSetZero(agvalTblData(26+((Cint(agUriMeisaiData(0,xIdx))-1)*xIdxPlus),0)),0)%>">
					<input type="hidden" name="hidMei" value="<%=FormatNumber(cfSetZero(agvalTblData(27+((Cint(agUriMeisaiData(0,xIdx))-1)*xIdxPlus),0)),0)%>">
			<%if agUriMeisaiData(3,xIdx) = "6" then
				xUrietcken=xUrietcKen + Clng(cfSetZero(agvalTblData(26+(Cint(agUriMeisaiData(0,xIdx))-1)*xIdxPlus,0)))
				xUrietckin=xUrietcKin + Clng(cfSetZero(agvalTblData(27+(Cint(agUriMeisaiData(0,xIdx))-1)*xIdxPlus,0)))
			else	
				xGokeiKen=xGokeiKen+Clng(cfSetZero(agvalTblData(26+(Cint(agUriMeisaiData(0,xIdx))-1)*xIdxPlus,0)))
				xGokeiKin=xGokeiKin+Clng(cfSetZero(agvalTblData(27+(Cint(agUriMeisaiData(0,xIdx))-1)*xIdxPlus,0)))
			end if	
		Next%>
		</table>
	<td valign="top">
		<table  ALIGN="center" VALIGN="top" WIDTH="100%" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<%=BUYING_TABLE_BORDERCOLOR%>" bordercolordark="<%=SELL_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=SELL_TABLE_BORDERCOLORLIGHT%>">
		<tr height="20px">
			<td align="center" bgcolor="<%=SELL_TABLE_TITLE%>" width="40%" nowrap>
<%'∞∞∞ 名称変更 05/02/23 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
  '				<font color="white">割引内訳</font></td>%>
				<font color="white">割引明細</font></td>
<%'∞∞∞ 名称変更 05/02/23 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
			<td align="center" bgcolor="<%=SELL_TABLE_TITLE%>" width="25%" nowrap>
				<font color="white">件数</font></td>
			<td align="center" bgcolor="<%=SELL_TABLE_TITLE%>" width="35%" nowrap>
				<font color="white">金額</font></td>
<%'∞∞∞ 合計欄追加 05/02/23 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
		<tr height="24px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" nowrap align="left" width="40%">
				<font color="white">割引明細合計</font></td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="25%" nowrap><label id="idWGokeiKen"></label>&nbsp;件&nbsp;</td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="35%" nowrap><label id="idWGokeiKin"></label>&nbsp;円&nbsp;</td></tr>
<%'∞∞∞ 合計欄追加 05/02/23 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
		'割引明細０～１５
		For xIdx = 0 To agNbkMeisaiCnt-1%>
			<tr height="20px">
				<td bgcolor="<%=SELL_TABLE_TITLE%>" nowrap>
				<%select case xIdx
				case 0
					if agNbkMeisaiData(2,0)="1" AND agNbkMeisaiData(1,xIdx)="値引明細0" then %>
						<font color="white">単品値引</font>
						<input type="hidden" name="hidNebikiNm" value="単品値引">
						<input type="hidden" name="hidNbkKbnCD" value="<%=agNbkMeisaiData(0,xIdx)%>"></td>
				<%	else%>
						<font color="white"><%=agNbkMeisaiData(1,xIdx)%></font>
						<input type="hidden" name="hidNebikiNm" value="<%=agNbkMeisaiData(1,xIdx)%>">
						<input type="hidden" name="hidNbkKbnCD" value="<%=agNbkMeisaiData(0,xIdx)%>"></td>
				<%	end if
				case 15
					if agNbkMeisaiData(2,0)="1" AND agNbkMeisaiData(1,xIdx)="値引明細15" then %>
						<font color="white">その他値引</font>
						<input type="hidden" name="hidNebikiNm" value="その他値引">
						<input type="hidden" name="hidNbkKbnCD" value="<%=agNbkMeisaiData(0,xIdx)%>"></td>
				<%	else%>
						<font color="white"><%=agNbkMeisaiData(1,xIdx)%></font>
						<input type="hidden" name="hidNebikiNm" value="<%=agNbkMeisaiData(1,xIdx)%>">
						<input type="hidden" name="hidNbkKbnCD" value="<%=agNbkMeisaiData(0,xIdx)%>"></td>
				<%	end if
				case else%>
						<font color="white"><%=agNbkMeisaiData(1,xIdx)%></font>
						<input type="hidden" name="hidNebikiNm" value="<%=agNbkMeisaiData(1,xIdx)%>">
						<input type="hidden" name="hidNbkKbnCD" value="<%=agNbkMeisaiData(0,xIdx)%>"></td>
				<%end select%>
				<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>
					<input type="text" name="txtWMeiCnt" style="text-align:right;width:65%" 
					    onfocus="frmMeisai.hidYobi.value=this.value;this.select();" maxlength="7" 
					    onchange="afCanmaFormat('txtWMeiCnt','hidWMeiCnt','0','1',<%=xIdx%>);" 
					    value="<%=FormatNumber(cfSetZero(agvalTblData(68+Cint(agNbkMeisaiData(0,xIdx))*xIdxPlus,0)),0)%>">&nbsp;件&nbsp;</td>
				<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>
					<input type="text" name="txtWMei" style="text-align:right;width:70%" maxlength="11"
					    onfocus="frmMeisai.hidYobi.value=this.value;this.select();" 
					    onchange="afCanmaFormat('txtWMei','hidWMei','1','1',<%=xIdx%>);" 
					    value="<%=FormatNumber(cfSetZero(agvalTblData(69+Cint(agNbkMeisaiData(0,xIdx))*xIdxPlus,0)),0)%>">&nbsp;円&nbsp;</td></tr>
					<input type="hidden" name="hidNbkKbn" value="<%=agNbkMeisaiData(3,xIdx)%>">
					<input type="hidden" name="hidWMeiCnt" value="<%=FormatNumber(cfSetZero(agvalTblData(68+Cint(agNbkMeisaiData(0,xIdx))*xIdxPlus,0)),0)%>">
					<input type="hidden" name="hidWMei" value="<%=FormatNumber(cfSetZero(agvalTblData(69+Cint(agNbkMeisaiData(0,xIdx))*xIdxPlus,0)),0)%>">
			<%xWGokeiKen=xWGokeiKen+Clng(cfSetZero(agvalTblData(68+Cint(agNbkMeisaiData(0,xIdx))*xIdxPlus,0)))
			  xWGokeiKin=xWGokeiKin+Clng(cfSetZero(agvalTblData(69+Cint(agNbkMeisaiData(0,xIdx))*xIdxPlus,0))) 
		  Next%>
		</table>
		</td></tr>
	</table>

		<br>
		<input type="hidden" name="hidDate" value="<%=agstrDate%>">
		<input type="hidden" name="selTenpo" value="<%=agintTenpo%>">
		<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
		<input type="hidden" name="hidPOSKbn" value="<%=agstrPosKbn%>">
		<input type="hidden" name="hidGinnyu" value="0">
		<input type="hidden" name="hidNyugo" value="0">
		<input type="hidden" name="hidKingou" value="0">
		<input type="hidden" name="hidYobi" value>
		<input type="hidden" name="hidGokeiKen" value="<%=xGokeiKen%>">
		<input type="hidden" name="hidGokeiKin" value="<%=xGokeiKin%>">
		<input type="hidden" name="hidWGokeiKen" value="<%=xWGokeiKen%>">
		<input type="hidden" name="hidWGokeiKin" value="<%=xWGokeiKin%>">
		<input type="hidden" name="hidHGokeiKen" value="<%=xHGokeiKen%>">
		<input type="hidden" name="hidHGokeiKin" value="<%=xHGokeiKin%>">
		<input type="hidden" name="hidHWGokeiKen" value="<%=xHWGokeiKen%>">
		<input type="hidden" name="hidHWGokeiKin" value="<%=xHWGokeiKin%>">
		<input type="hidden" name="hidUrietcKen" value="<%=xUrietcKen%>">	
		<input type="hidden" name="hidUrietcKin" value="<%=xUrietcKin%>">
		<input type="hidden" name="hidGokeiKenCa" value="<%=xGokeiKen%>">
		<input type="hidden" name="hidGokeiKinCa" value="<%=xGokeiKin%>">
		<input type="hidden" name="hidWGokeiKenCa" value="<%=xWGokeiKen%>">
		<input type="hidden" name="hidWGokeiKinCa" value="<%=xWGokeiKin%>">
		<input type="hidden" name="hidHGokeiKenCa" value="<%=xHGokeiKen%>">
		<input type="hidden" name="hidHGokeiKinCa" value="<%=xHGokeiKin%>">
		<input type="hidden" name="hidHWGokeiKenCa" value="<%=xHWGokeiKen%>">
		<input type="hidden" name="hidHWGokeiKinCa" value="<%=xHWGokeiKin%>">
		<input type="hidden" name="hidTax" value="<%=agvalTblData(5,0)%>">
		<input type="hidden" name="hidservice" value="<%=agvalTblData(100,0)%>">
		<input type="hidden" name="hidSouUri" value="<%=agvalTblData(0,0)%>">
		<input type="hidden" name="hidSagaku" value="<%=xSagaku%>">
		<input type="hidden" name="hidUriCnt" value="<%=agUriMeisaiCnt%>">
		<input type="hidden" name="hidNbkCnt" value="<%=agNbkMeisaiCnt%>">
		<input type="hidden" name="hidHasuNebiki" value="<%=agvalTblData(25,0)%>">
		
	</form>
</body>
</html>
<%	
	SetHTML = SQL_SUCCESS
end function

sub asMessageHTML(MsgCd)
'************************************************************************
'*  関数名　　: Sub asMessageHTML() 
'*  版数　　　: 001
'*  機能概要　: 処理終了HTML文作成
'*  引数　　　: MsgCd
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/12/14 Ver 001 版数を001とする  by moto
'*  　　　　　: 2005/02/03 Ver 002 全面改訂         by 元野
'************************************************************************
	Dim apstrMsg

	select case MsgCd
		case 0
			apstrMsg = "新規登録が正常に完了しました"
		case 1
			apstrMsg = "更新登録が正常に完了しました"
		case SQL_NG
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
		case 4
			apstrMsg = "この店舗では使用できません"
		case 5
			apstrMsg = "日報入力を先に行って下さい"
		case 6
			apstrMsg = "入力データはありません"
	end select
	'HTML作成
	
	%>	
	<body onload="CommandNo();">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red"><strong><%= apstrMsg%><strong></font>
	</td></tr></table></center>
	</body>
	</html>
<%
end sub
%>

<%
Sub asFieldHTML()
'************************************************************************
'*  関数名　　: asFieldHTML() 
'*  版数　　　: 001
'*  機能概要　: 日別データHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/12/14 Ver 001 版数を001とする  by 元野
'*  　　　　　: 2005/02/03 Ver 002 全面改訂         by 元野
'*  　　　　　: 2005/02/23 Ver 003 割引明細追加     by 元野
'*  　　　　　: 2005/02/24 Ver 004 ｼﾝｴｰﾌｰﾂﾞ対応     by 元野
'************************************************************************
	
%>
	<table ALIGN="center" VALIGN="top" WIDTH="750px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<%=BUYING_TABLE_BORDERCOLOR%>" bordercolordark="<%=SELL_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=SELL_TABLE_BORDERCOLORLIGHT%>">
	<tr height="20px">
		<td align="left"  bgcolor="<%=SELL_TABLE_TITLE%>" width="11%" nowrap><font color="white">総売上</font></td>
		<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="14%" nowrap><%=FormatNumber(agvalTblData(0,0),0)%>&nbsp;円&nbsp;</td>
		<td align="left"  bgcolor="<%=SELL_TABLE_TITLE%>" width="11%" nowrap><font color="white">ｻｰﾋﾞｽ料</font></td>
		<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="14%" nowrap><%=FormatNumber(agvalTblData(100,0),0)%>&nbsp;円&nbsp;</td>
		<td align="left"  bgcolor="<%=SELL_TABLE_TITLE%>" width="11%" nowrap><font color="white">消費税</font></td>
		<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="14%" nowrap><%=FormatNumber(agvalTblData(5,0),0)%>&nbsp;円&nbsp;</td>
		<td align="left"  bgcolor="<%=SELL_TABLE_TITLE%>" width="11%" nowrap><font color="white">純売上</font></td>
		<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="14%" nowrap><%=FormatNumber(agvalTblData(3,0),0)%>&nbsp;円&nbsp;</td>
	<tr height="20px">
		<td align="left"  bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">繰越準備金</font></td>
		<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><%=FormatNumber(agvalTblData(4,0),0)%>&nbsp;円&nbsp;</td>
		<td align="left"  bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">銀行入金額</font></td>
		<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><%=FormatNumber(agvalTblData(1,0),0)%>&nbsp;円&nbsp;</td>
		<td align="left"  bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">過不足金</font></td>
		<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><%=FormatNumber(agvalTblData(2,0),0)%>&nbsp;円&nbsp;</td>
		<td align="left"  bgcolor="<%=SELL_TABLE_FIELD%>" nowrap colspan="2">&nbsp;</tr>
	</table>

	<br>

	<table ALIGN="center" VALIGN="top" WIDTH="750px" BORDER="0" CELLSPACING="1" CELLPADDING="0" bordercolor="<%=BUYING_TABLE_BORDERCOLOR%>" bordercolordark="<%=SELL_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=SELL_TABLE_BORDERCOLORLIGHT%>">
	<tr><td WIDTH="50%" >
		<table ALIGN="center" VALIGN="top" WIDTH="100%" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<%=BUYING_TABLE_BORDERCOLOR%>" bordercolordark="<%=SELL_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=SELL_TABLE_BORDERCOLORLIGHT%>">
		<tr height="20px">
			<td align="center" bgcolor="<%=SELL_TABLE_TITLE%>" width="40%" nowrap><font color="white">支払内訳</font></td>
			<td align="center" bgcolor="<%=SELL_TABLE_TITLE%>" width="25%" nowrap><font color="white">件数</font></td>
			<td align="center" bgcolor="<%=SELL_TABLE_TITLE%>" width="35%" nowrap><font color="white">金額</font></td>
		<tr height="20px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">現金</font></td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><%=FormatNumber(agvalTblData(6,0),0)%>&nbsp;件&nbsp;</td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><%=FormatNumber(agvalTblData(7,0),0)%>&nbsp;円&nbsp;</td>
			<%xHGokeiKen=xHGokeiKen+Clng(cfSetZero(agvalTblData(6,0)))
			  xHGokeiKin=xHGokeiKin+Clng(cfSetZero(agvalTblData(7,0)))%>
		<tr height="20px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">クレジット</font></td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><%=FormatNumber(agvalTblData(8,0),0)%>&nbsp;件&nbsp;</td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><%=FormatNumber(agvalTblData(9,0),0)%>&nbsp;円&nbsp;</td>
			<%xHGokeiKen=xHGokeiKen+Clng(cfSetZero(agvalTblData(8,0)))
			  xHGokeiKin=xHGokeiKin+Clng(cfSetZero(agvalTblData(9,0)))%>
		<tr height="20px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">金券</font></td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><%=FormatNumber(agvalTblData(10,0),0)%>&nbsp;件&nbsp;</td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><%=FormatNumber(agvalTblData(11,0),0)%>&nbsp;円&nbsp;</td>
			<%xHGokeiKen=xHGokeiKen+Clng(cfSetZero(agvalTblData(10,0)))
			  xHGokeiKin=xHGokeiKin+Clng(cfSetZero(agvalTblData(11,0)))%>
		<tr height="20px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">クーポン(釣銭有)</font></td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><%=FormatNumber(agvalTblData(12,0),0)%>&nbsp;件&nbsp;</td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><%=FormatNumber(agvalTblData(13,0),0)%>&nbsp;円&nbsp;</td>
			<%xHGokeiKen=xHGokeiKen+Clng(cfSetZero(agvalTblData(12,0)))
			  xHGokeiKin=xHGokeiKin+Clng(cfSetZero(agvalTblData(13,0)))%>
		<tr height="20px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">クーポン(釣銭無)</font></td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><%=FormatNumber(agvalTblData(14,0),0)%>&nbsp;件&nbsp;</td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><%=FormatNumber(agvalTblData(15,0),0)%>&nbsp;円&nbsp;</td>
			<%xHGokeiKen=xHGokeiKen+Clng(cfSetZero(agvalTblData(14,0)))
			  xHGokeiKin=xHGokeiKin+Clng(cfSetZero(agvalTblData(15,0)))%>
		<tr height="20px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">売掛金</font></td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><%=FormatNumber(agvalTblData(16,0),0)%>&nbsp;件&nbsp;</td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><%=FormatNumber(agvalTblData(17,0),0)%>&nbsp;円&nbsp;</td>
			<%xHGokeiKen=xHGokeiKen+Clng(cfSetZero(agvalTblData(16,0)))
			  xHGokeiKin=xHGokeiKin+Clng(cfSetZero(agvalTblData(17,0)))%>
		<tr height="20px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">その他</font></td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><label id="idUrietcKen"></label>&nbsp;件&nbsp;</td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><label id="idUrietcKin"></label>&nbsp;円&nbsp;</td>
		<tr height="20px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white"><a href='javascript:ajPop(1);'>入力差額</a></font></td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><label id="idHUriSagakuKen"></label>&nbsp;件&nbsp;</td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><label id="idHUriSagakuKin"></label>&nbsp;円&nbsp;</td>
		</table>
	<td valign="top">
		<table  ALIGN="center" VALIGN="top" WIDTH="100%" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<%=BUYING_TABLE_BORDERCOLOR%>" bordercolordark="<%=SELL_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=SELL_TABLE_BORDERCOLORLIGHT%>">
		<tr height="20px">
			<td align="center" bgcolor="<%=SELL_TABLE_TITLE%>" width="40%" nowrap><font color="white">割引内訳</font></td>
			<td align="center" bgcolor="<%=SELL_TABLE_TITLE%>" width="25%" nowrap><font color="white">件数</font></td>
			<td align="center" bgcolor="<%=SELL_TABLE_TITLE%>" width="35%" nowrap><font color="white">金額</font></td>
		<tr height="20px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">割引</font></td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><%=FormatNumber(agvalTblData(18,0),0)%>&nbsp;件&nbsp;</td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><%=FormatNumber(agvalTblData(19,0),0)%>&nbsp;円&nbsp;</td>
			<%xHWGokeiKen=xHWGokeiKen+Clng(cfSetZero(agvalTblData(18,0)))
			  xHWGokeiKin=xHWGokeiKin+Clng(cfSetZero(agvalTblData(19,0)))%>
		<tr height="20px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">値引</font></td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><%=FormatNumber(agvalTblData(20,0),0)%>&nbsp;件&nbsp;</td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><%=FormatNumber(agvalTblData(21,0),0)%>&nbsp;円&nbsp;</td>
			<%xHWGokeiKen=xHWGokeiKen+Clng(cfSetZero(agvalTblData(20,0)))
			  xHWGokeiKin=xHWGokeiKin+Clng(cfSetZero(agvalTblData(21,0)))%>
<%'∞∞∞ ｼﾝｴｰﾌｰﾂﾞ対応 05/02/24 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
		<tr height="20px">
			<%if ccur(aglngKigyoCd) = ccur(DisabledKigyoCD) then%>
				<td bgcolor="<%=SELL_TABLE_TITLE%>" nowrap>&nbsp;</td>
				<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="19%" nowrap>&nbsp;</td>
				<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="19%" nowrap>&nbsp;</td>
			<%else%>
				<td bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">販促券</font></td>
				<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><%=FormatNumber(agvalTblData(22,0),0)%>&nbsp;件&nbsp;</td>
				<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><%=FormatNumber(agvalTblData(23,0),0)%>&nbsp;円&nbsp;</td>
			<%end if%>
			<%xHWGokeiKen=xHWGokeiKen+Clng(cfSetZero(agvalTblData(22,0)))
			  xHWGokeiKin=xHWGokeiKin+Clng(cfSetZero(agvalTblData(23,0)))%>
<%'∞∞∞ ｼﾝｴｰﾌｰﾂﾞ対応 05/02/24 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
		<tr height="20px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white">端数値引</font></td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><%=FormatNumber(agvalTblData(24,0),0)%>&nbsp;件&nbsp;</td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><%=FormatNumber(agvalTblData(25,0),0)%>&nbsp;円&nbsp;</td>
			<%'xHWGokeiKen=xHWGokeiKen+Clng(cfSetZero(agvalTblData(24,0)))
			  'xHWGokeiKin=xHWGokeiKin+Clng(cfSetZero(agvalTblData(25,0)))%>
		<tr height="20px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" nowrap><font color="white"><a href='javascript:ajPop(2);'>入力差額</a></font></td>
			
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><label id="idHNbkSagakuKen"></label>&nbsp;件&nbsp;</td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><label id="idHNbkSagakuKin"></label>&nbsp;円&nbsp;</td>
		<tr height="20px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" nowrap>&nbsp;</td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="19%" nowrap>&nbsp;</td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="19%" nowrap>&nbsp;</td>
<%'∞∞∞ 合計欄場所移動＆空白行追加 05/02/23 S ∞∞ ☆=<%∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
		<tr height="20px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" nowrap>&nbsp;</td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="19%" nowrap>&nbsp;</td>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" width="19%" nowrap>&nbsp;</td>
<%'		<tr height="20px">
  '			<td bgcolor="☆=SELL_TABLE_TITLE☆" nowrap align="left" width="40%">
  '				<font color="white">支払明細合計</font></td>☆
  '			<td align="right" bgcolor="☆=SELL_TABLE_FIELD☆" width="25%" nowrap><label id="idGokeiKen"></label>&nbsp;件&nbsp;</td>
  '			<td align="right" bgcolor="☆=SELL_TABLE_FIELD☆" width="35%" nowrap><label id="idGokeiKin"></label>&nbsp;円&nbsp;</td></tr>
  '∞∞∞ 合計欄場所移動＆空白行追加 05/02/23 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
		<tr height="20px">
			<td bgcolor="<%=SELL_TABLE_TITLE%>" nowrap align="left" >
				<font color="white"><a href='javascript:ajPop(3);'>売上入力差額</a></font></td>
			<td  nowrap  bgcolor="<%=SELL_TABLE_FIELD%>">&nbsp;</td>
<%'∞∞∞ コメント 05/02/23 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
			'売上入力差額=総売上+ｻｰﾋﾞｽ料+消費税-割引明細合計-端数値引-支払明細合計額
			'xSagaku=Clng(agvalTblData(0,0))+Clng(agvalTblData(100,0))+Clng(agvalTblData(5,0))-xGokeiKin
  '∞∞∞ コメント 05/02/23 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
			<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap><label id="idSagaku"><%=FormatNumber(xSagaku,0)%></label>&nbsp;円&nbsp;</td></tr>
		</table>
		</td></tr>
	</table>

<%
end sub
%>

