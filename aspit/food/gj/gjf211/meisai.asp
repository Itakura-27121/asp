<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/dispstatus.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_const.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 食材別出荷入力の明細画面を作成
'*  備考        :
'*  更新履歴    : 2009/02/24 Ver 001 版数を001とする  by 片平
'*              : 2010/10/18 Rev 10.10.18 買掛締の確認テーブルを『S_買掛締F』から『VJ_買掛締』に変更 by 鈴木
'*              : 2011/04/12 Rev 11.4.12 CK在庫管理対応 by 神田
'*              : Rev 14.6.24 マスタ単価取得のSQLバグ修正 by 高木
'*              : Rev 18.5.14 No.18_023  No.18_026に統合_食材別出荷入力の新受発注対応(s-848) by 矢俣
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4のみ by 吉村
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'************************************************************************
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">

<SCRIPT Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

var subWin;

function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}

//ｽﾃｰﾀｽｳｨﾝﾄﾞｳ表示
function csOpenStatusWin(xSession, xCreDate, xCount, xExeData, xStyle,xMsg) {
	var url		//ｽﾃｰﾀｽｳｨﾝﾄﾞｳ表示URL
	var option	//ｳｨﾝﾄﾞｳｵﾌﾟｼｮﾝ
	var intLeft	//ｳｨﾝﾄﾞｳ左位置
	var intTop	//ｳｨﾝﾄﾞｳ上位置

	intLeft = (screen.width - 400) / 2;
	intTop = (screen.height - 100) / 2;
	if(intLeft<0) intLeft = 0;
	if(intTop<0) intTop = 0;
	
	url = '../../common/status.asp';
	url = url + '?int_SessionID=' + xSession + '&str_creDate=' + xCreDate + '&int_count=' + xCount + '&str_exe=' + xExeData + '&str_style=' + xStyle + '&str_msg=' + xMsg;

	option = 'width=400,height=100,left=' + intLeft + ',top=' + intTop + ','
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'
	
	subWin = window.open(url, 'subWindow', option)
}

//ｽﾃｰﾀｽｳｨﾝﾄﾞｳが呼び出す画面更新用関数
function csExecute(xFlg){
	switch (xFlg)
	{
		case 100:	//データ検索正常終了
			frmMeisai.hidPhase.value="1000";
			frmMeisai.submit();	
			break;
		case 999:	//データベースエラー
			frmMeisai.hidPhase.value = "999";
			frmMeisai.submit();
	}
}

function afTenpoTankaSet(pjIdx){
//店舗単価設定
	if (frmMeisai.txtHacchuryo.length>1){
		frmMeisai.hidTanka_tenpo[pjIdx].value=cfChgStrToNum(frmMeisai.txtTanka_tenpo[pjIdx].value);
		if (isNaN(frmMeisai.hidTanka_tenpo[pjIdx].value)==true){return false;}
		frmMeisai.txtTanka_tenpo[pjIdx].value=cfChgNumToStr(cfFmtPoint(frmMeisai.hidTanka_tenpo[pjIdx].value,2),1);
	}else{
		frmMeisai.hidTanka_tenpo.value=cfChgStrToNum(frmMeisai.txtTanka_tenpo.value);
		if (isNaN(frmMeisai.hidTanka_tenpo.value)==true){return false;}
		frmMeisai.txtTanka_tenpo.value=cfChgNumToStr(cfFmtPoint(frmMeisai.hidTanka_tenpo.value,2),1);
	}
	afSetKeisan(pjIdx);
}

function afTankaSet(pjIdx){
//店舗単価設定
    var xTekiyoKubun;
    var xTekiyoChi;  
	if (frmMeisai.txtHacchuryo.length>1){
	
        if(document.getElementById("hidVMTankaUseFlg_" + Number(frmMeisai.hidtenpocd[pjIdx].value)).value == "1"){
		    xTekiyoKubun = document.getElementById("hidTekiyoKbn_" + Number(frmMeisai.hidtenpocd[pjIdx].value)).value;
		    xTekiyoChi   = document.getElementById("hidTekiyoChi_" + Number(frmMeisai.hidtenpocd[pjIdx].value)).value;
		}else{
		    xTekiyoKubun = document.getElementsByName("hidTekiyoKbn")[0].value;
		    xTekiyoChi   = document.getElementsByName("hidTekiyoChi")[0].value;
		}
		frmMeisai.hidTanka[pjIdx].value=cfChgStrToNum(frmMeisai.txtTanka[pjIdx].value);
		if (isNaN(frmMeisai.hidTanka[pjIdx].value)==true){return false;}
		if (frmMeisai.hidFckbn[pjIdx].value==1){
			if (xTekiyoKubun==1){
				frmMeisai.hidTanka_tenpo[pjIdx].value=Number(frmMeisai.hidTanka[pjIdx].value)+Number(xTekiyoChi);}
			if (xTekiyoKubun==0){
				frmMeisai.hidTanka_tenpo[pjIdx].value = afSetRound(Number(frmMeisai.hidTanka[pjIdx].value)*(1+Number(xTekiyoChi)/100)*100,1,1)/100;}
			if (isNaN(frmMeisai.hidTanka_tenpo[pjIdx].value)==true){return false;}
			frmMeisai.txtTanka_tenpo[pjIdx].value=cfChgNumToStr(cfFmtPoint(frmMeisai.hidTanka_tenpo[pjIdx].value,2),1);
		}
		else{
			frmMeisai.txtTanka_tenpo[pjIdx].value=cfChgStrToNum(frmMeisai.txtTanka[pjIdx].value);			
			frmMeisai.hidTanka_tenpo[pjIdx].value=cfChgStrToNum(frmMeisai.txtTanka[pjIdx].value);
			fntTenpoTanka[pjIdx].innerText=cfChgNumToStr(cfFmtPoint(frmMeisai.hidTanka_tenpo[pjIdx].value,2),1);
		}
		frmMeisai.txtTanka[pjIdx].value=cfChgNumToStr(cfFmtPoint(frmMeisai.hidTanka[pjIdx].value,2),1);
	}else{        
        if(document.getElementById("hidVMTankaUseFlg_" + Number(frmMeisai.hidtenpocd.value)).value == "1"){
		    xTekiyoKubun = document.getElementById("hidTekiyoKbn_" + Number(frmMeisai.hidtenpocd.value)).value;
		    xTekiyoChi   = document.getElementById("hidTekiyoChi_" + Number(frmMeisai.hidtenpocd.value)).value;
		}else{
		    xTekiyoKubun = document.getElementsByName("hidTekiyoKbn")[0].value;
		    xTekiyoChi   = document.getElementsByName("hidTekiyoChi")[0].value;
		}
		frmMeisai.hidTanka.value=cfChgStrToNum(frmMeisai.txtTanka.value);
		if (isNaN(frmMeisai.hidTanka.value)==true){return false;}
		if (frmMeisai.hidFckbn.value==1){
			if (xTekiyoKubun==1){
				frmMeisai.hidTanka_tenpo.value=Number(frmMeisai.hidTanka.value)+Number(xTekiyoChi);}
			if (xTekiyoKubun==0){
				frmMeisai.hidTanka_tenpo.value = afSetRound(Number(frmMeisai.hidTanka.value)*(1+Number(xTekiyoChi)/100)*100,1,1)/100;}
			if (isNaN(frmMeisai.hidTanka_tenpo.value)==true){return false;}
			frmMeisai.txtTanka_tenpo.value=cfChgNumToStr(cfFmtPoint(frmMeisai.hidTanka_tenpo.value,2),1);
		}
		else{
			frmMeisai.txtTanka_tenpo.value=cfChgStrToNum(frmMeisai.txtTanka.value);
			frmMeisai.hidTanka_tenpo.value=cfChgStrToNum(frmMeisai.txtTanka.value);
			fntTenpoTanka.innerText=cfChgNumToStr(cfFmtPoint(frmMeisai.hidTanka_tenpo.value,2),1);
		}
		frmMeisai.txtTanka.value=cfChgNumToStr(cfFmtPoint(frmMeisai.hidTanka.value,2),1);
	}
}

//金額計算
function afSetKeisan(pjIdx){

var jKingaku;
var jKingaku_Tenpo;

	if (frmMeisai.txtHacchuryo.length > 1){
		frmMeisai.hidSyukkaSu[pjIdx].value = cfChgStrToNum(frmMeisai.txtHacchuryo[pjIdx].value)
		if (isNaN(frmMeisai.hidSyukkaSu[pjIdx].value)==true){return false;}
		frmMeisai.hidSyukkaSu[pjIdx].value  = cfFmtPoint(frmMeisai.hidSyukkaSu[pjIdx].value,3)	//出荷数量を小数桁3桁にｾｯﾄ
		frmMeisai.txtHacchuryo[pjIdx].value = cfChgNumToStr(frmMeisai.hidSyukkaSu[pjIdx].value,1);
		
		if(isNaN(frmMeisai.hidSyukkaSu[pjIdx].value)){return;}
		jKingaku = Number(frmMeisai.hidSyukkaSu[pjIdx].value) * Number(frmMeisai.hidTanka[pjIdx].value);
		jKingaku = afSetRound(jKingaku,frmMeisai.hidHasuKbn.value,frmMeisai.hidHasuKeta.value);
		fntKingaku[pjIdx].innerText = cfChgNumToStr(jKingaku);
		frmMeisai.hidKingaku[pjIdx].value = jKingaku;
		
		jKingaku_Tenpo = Number(frmMeisai.hidSyukkaSu[pjIdx].value)*Number(frmMeisai.hidTanka_tenpo[pjIdx].value);
		jKingaku_Tenpo = afSetRound(jKingaku_Tenpo,frmMeisai.hidHasuKbn.value,frmMeisai.hidHasuKeta.value);
		fntKingaku_tenpo[pjIdx].innerText = cfChgNumToStr(jKingaku_Tenpo);
		frmMeisai.hidKingaku_tenpo[pjIdx].value = jKingaku_Tenpo;
	}else{
	
		frmMeisai.hidSyukkaSu.value = cfChgStrToNum(frmMeisai.txtHacchuryo.value)
		if (isNaN(frmMeisai.hidSyukkaSu.value)==true){return false;}
		frmMeisai.hidSyukkaSu.value  = cfFmtPoint(frmMeisai.hidSyukkaSu.value,3)	//出荷数量を小数桁3桁にｾｯﾄ
		frmMeisai.txtHacchuryo.value = cfChgNumToStr(frmMeisai.hidSyukkaSu.value,1);
		
		if(isNaN(frmMeisai.hidSyukkaSu.value)){return;}
		jKingaku = Number(frmMeisai.hidSyukkaSu.value) * Number(frmMeisai.hidTanka.value);
		jKingaku = afSetRound(jKingaku,frmMeisai.hidHasuKbn.value,frmMeisai.hidHasuKeta.value);
		fntKingaku.innerText = cfChgNumToStr(jKingaku);
		frmMeisai.hidKingaku.value = jKingaku;

		jKingaku_Tenpo = Number(frmMeisai.hidSyukkaSu.value)*Number(frmMeisai.hidTanka_tenpo.value);
		jKingaku_Tenpo = afSetRound(jKingaku_Tenpo,frmMeisai.hidHasuKbn.value,frmMeisai.hidHasuKeta.value);
		fntKingaku_tenpo.innerText = cfChgNumToStr(jKingaku_Tenpo);
		frmMeisai.hidKingaku_tenpo.value = jKingaku_Tenpo;
	}
}

//金額ｾﾞﾛｾｯﾄ処理(単価・店舗単価に何も入力されてないとき、金額・店舗金額を0にする)
function asSetKingakuToZero(pjIdx){

var jTanka

	if (frmMeisai.txtHacchuryo.length>1){

		if (frmMeisai.txtTanka[pjIdx].value=='' || cfChgStrToNum(frmMeisai.txtTanka[pjIdx].value)==null){
			//単価に数値が入っていない場合
			fntKingaku[pjIdx].innerText=cfChgNumToStr(0);
			frmMeisai.hidKingaku[pjIdx].value=0;
		}
		
		if (frmMeisai.txtTanka_tenpo[pjIdx].value=='' || cfChgStrToNum(frmMeisai.txtTanka_tenpo[pjIdx].value)==null){
			//店舗単価に数値が入っていない場合
			fntKingaku_tenpo[pjIdx].innerText=cfChgNumToStr(0);
			frmMeisai.hidKingaku_tenpo[pjIdx].value=0;
		}
	}else{

		if (frmMeisai.txtTanka.value=='' || cfChgStrToNum(frmMeisai.txtTanka.value)==null){
			//単価に数値が入っていない場合
			fntKingaku.innerText = cfChgNumToStr(0);
			frmMeisai.hidKingaku.value = 0;
		}

		if (frmMeisai.txtTanka_tenpo.value=='' || cfChgStrToNum(frmMeisai.txtTanka_tenpo.value)==null){
			//店舗単価に数値が入っていない場合
			fntKingaku_tenpo.innerText = cfChgNumToStr(0);
			frmMeisai.hidKingaku_tenpo.value = 0;
		}
	}
}

//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgKoushin.src="../images/koushin.gif";
	parent.fraCommand.imgKensaku.disabled=false;
	parent.fraCommand.imgKoushin.disabled=false;
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";
	parent.fraCommand.imgKensaku.disabled=false;
	parent.fraCommand.imgKoushin.disabled=true;
}

//指定ページへ移動
function MovePage(xNum)
{
	if (ChkKoushin()){
		document.frmMeisai.hidPageNo.value = document.frmMeisai.selPage.value;
		frmMeisai.hidPageHoukou.value=1;
		frmMeisai.hidPhase.value=2;
		frmMeisai.hidRecNum.value=<% = request("selKensu")%> * (xNum - 2);
		frmMeisai.submit();
	}else{
		//選択前のﾍﾟｰｼﾞに戻る
		document.frmMeisai.selPage.value = document.frmMeisai.hidPageNo.value;
	}
}
//次(前)ページへ移動
function NextPage(xNum)
{
	if (ChkKoushin()){
		document.frmMeisai.hidPageNo.value = document.frmMeisai.selPage.value;
		frmMeisai.hidPageHoukou.value=xNum;
		frmMeisai.hidPhase.value=2;
		frmMeisai.submit();
	}
}

//店舗追加サブウィンドウ表示
function csOpenTenpoBumonSubWin(){
	var url	
	var option;

	url = 'tenpo_bumon/kensaku.asp?selKigyo=' + frmMeisai.hidselKigyo.value;
	url = url + '&selEigyo=' + frmMeisai.hidEigyosyoCd.value;
	url = url + '&selHaisoG=' + frmMeisai.hidHaisoG.value;
	url = url + '&selHaisoR=' + frmMeisai.hidHaisoR.value;
	url = url + '&selNohinbi=' + frmMeisai.hidDate.value;
	url = url + '&selKSyokuzai=' + frmMeisai.hidKShokuzaiCd.value;
	url = url + '&selTenpoBumon=' + frmMeisai.selTenpoBumon.value;
	option = 'width=520,height=550px,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)	
}

//出荷数量合計の再計算
function afTotalShukkaKeisan(pjIdx){
    var xtxtHacchuryo
    var xShukkaTotalNum = 0

    for (var idx=0; idx<document.getElementsByName("txtHacchuryo").length; idx++){
        xtxtHacchuryo = cfChgStrToNum(document.getElementsByName("txtHacchuryo")[idx].value);
        //NaN/Null/空白はすべて「0」として加算する
        xtxtHacchuryo = (isNaN(xtxtHacchuryo) || !xtxtHacchuryo) ? "0" : xtxtHacchuryo;
        xShukkaTotalNum += Number(xtxtHacchuryo);
    }
    fntTotalShukka.innerText = cfFmtPoint(cfChgNumToStr(xShukkaTotalNum + Number(frmMeisai.hidTotalShukkaNotHyoji.value)),3);
}

//データ更新開始
function KoushinKaishi()
{
		frmMeisai.hidPhase.value=9;
		frmMeisai.submit();
}

//更新前チェック
function ChkKoushin()
{	
	var jIdx;
	var idx;
	var xTankaErrFlg;
	var xtable = window.document.getElementById("Meisaitbl");
	//行
	var xRow_count = xtable.rows.length;
	
	if (xRow_count==1){
		alert("更新対象がありません");
		return false;}

	if(frmMeisai.txtHacchuryo.length > 0){
		
		for (idx=0; idx<frmMeisai.txtHacchuryo.length; idx++){

		    //出荷数量チェック
			if (frmMeisai.txtHacchuryo[idx].value == ''){
				alert("出荷数量を入力してください");
				frmMeisai.txtHacchuryo[idx].focus();
				return false;
			}
			<% 'csIsNumeric2 "frmMeisai.txtHacchuryo[idx]","8","3" %>
			if (cfFormatNumber(frmMeisai.txtHacchuryo[idx],7,3,1)==false){
				alert("正しい数値を入力してください");
				frmMeisai.txtHacchuryo[idx].focus();
				return false;
			}
			//小数桁を制御(&ｶﾝﾏ編集されている)
			cfFormatNumber(frmMeisai.hidSyukkaSu[idx],7,3,1);
			//ｶﾝﾏ編集を削除
			frmMeisai.hidSyukkaSu[idx].value = cfChgStrToNum(frmMeisai.hidSyukkaSu[idx].value);
			
			//金額桁チェック
			if (frmMeisai.hidKingaku[idx].value > 99999999 || frmMeisai.hidKingaku_tenpo[idx].value > 99999999){
				alert("金額桁数が制限を超えています");
				frmMeisai.txtHacchuryo[idx].focus();
				return false;
			}
			//単価チェック	
			if (frmMeisai.txtTanka[idx].value == ''){
				alert("単価を入力してください");
				frmMeisai.txtTanka[idx].focus();
				return false;
			}
			if (cfFormatNumber(frmMeisai.txtTanka[idx],7,2,1)==false){
				alert("正しい数値を入力してください");
				frmMeisai.txtTanka[idx].focus();
				return false;
			}
			if (frmMeisai.txtTanka[idx].value<0){
				alert("単価はマイナス入力できません");
				frmMeisai.txtTanka[idx].focus();
				return false;
			}
			//店舗単価チェック
			if (frmMeisai.txtTanka_tenpo[idx].value == ''){
				alert("店舗単価を入力してください");
				frmMeisai.txtTanka_tenpo[idx].focus();
				return false;
			}		
			if (cfFormatNumber(frmMeisai.txtTanka_tenpo[idx],7,2,1)==false){
				alert("正しい数値を入力してください");
				frmMeisai.txtTanka_tenpo[idx].focus();
				return false;
			}
			if (frmMeisai.txtTanka_tenpo[idx].value<0){
				alert("店舗単価はマイナス入力できません");
				frmMeisai.txtTanka_tenpo[idx].focus();
				return false;
			}
			
			//相場品区分<>2(相場品)のみ単価値マスタ整合チェック
			if (frmMeisai.hidSoubaKbn.value!=2){
				//単価
				if (frmMeisai.txtTanka[idx].type == 'text'){
				//textbox入力可のみチェックする
					xTankaErrFlg=false;
					if (Number(frmMeisai.hidTanka[idx].value)==Number(frmMeisai.hidMotoTanka[idx].value)){
						xTankaErrFlg=true;
					}
					for (jIdx=0; jIdx<frmMeisai.hidChktanka.length; jIdx++){
						if (Number(frmMeisai.hidTanka[idx].value)==Number(frmMeisai.hidChktanka[jIdx].value)){
							xTankaErrFlg=true;
						}
					}
					if (xTankaErrFlg==false) {
						alert("マスタに登録されていない単価は入力できません");
						frmMeisai.txtTanka[idx].focus();
						return false;
					}
				}
				//店舗単価
				if (frmMeisai.txtTanka_tenpo[idx].type == 'text'){
				//textbox入力可のみチェックする
					xTankaErrFlg=false;
					if (Number(frmMeisai.hidTanka_tenpo[idx].value)==Number(frmMeisai.hidTenMotoTanka[idx].value)){
						xTankaErrFlg=true;
					}
					for (jIdx=0; jIdx<frmMeisai.hidChkTentanka.length; jIdx++){
						if (Number(frmMeisai.hidTanka_tenpo[idx].value)==Number(frmMeisai.hidChkTentanka[jIdx].value)){
							xTankaErrFlg=true;
						}
					}
				    // 店舗価格マスタも加味した店舗マスタ単価でのチェック
					if (Number(frmMeisai.hidTanka_tenpo[idx].value)==Number(document.getElementById("hidTxtMstTenpoTanka_" + Number(frmMeisai.hidtenpocd[idx].value)).value)){
					    xTankaErrFlg=true;
					}
					if (xTankaErrFlg==false) {
						alert("マスタに登録されていない単価は入力できません");
						frmMeisai.txtTanka_tenpo[idx].focus();
						return false;
					}
				}
			}
		}
	}else{
		    //出荷数量チェック
			if (frmMeisai.txtHacchuryo.value == ''){
				alert("出荷数量を入力してください");
				frmMeisai.txtHacchuryo.focus();
				return false;
			}
			if (cfFormatNumber(frmMeisai.txtHacchuryo,7,3,1)==false){
				alert("正しい数値を入力してください");
				frmMeisai.txtHacchuryo.focus();
				return false;
			}
			//小数桁を制御(&ｶﾝﾏ編集されている)
			cfFormatNumber(frmMeisai.hidSyukkaSu,7,3,1);
			//ｶﾝﾏ編集を削除
			frmMeisai.hidSyukkaSu.value = cfChgStrToNum(frmMeisai.hidSyukkaSu.value);
			
			//金額桁チェック
			if (frmMeisai.hidKingaku.value > 99999999 || frmMeisai.hidKingaku_tenpo.value > 99999999){
				alert("金額桁数が制限を超えています");
				frmMeisai.txtHacchuryo.focus();
				return false;
			}
			//単価チェック
			if (frmMeisai.txtTanka.value == ''){
				alert("単価を入力してください");
				frmMeisai.txtTanka.focus();
				return false;}
			if (cfFormatNumber(frmMeisai.txtTanka,7,2,1)==false){
				alert("正しい数値を入力してください");
				frmMeisai.txtTanka.focus();
				return false;
			}
			if (frmMeisai.txtTanka.value<0){
				alert("単価はマイナス入力できません");
				frmMeisai.txtTanka.focus();
				return false;
			}
			//店舗単価チェック
			if (frmMeisai.txtTanka_tenpo.value == ''){
				alert("店舗単価を入力してください");
				frmMeisai.txtTanka_tenpo.focus();
				return false;
			}
			if (cfFormatNumber(frmMeisai.txtTanka_tenpo,7,2,1)==false){
				alert("正しい数値を入力してください");
				frmMeisai.txtTanka_tenpo.focus();
				return false;
			}
			if (frmMeisai.txtTanka_tenpo.value<0){
				alert("店舗単価はマイナス入力できません");
				frmMeisai.txtTanka_tenpo.focus();
				return false;
			}

			//相場品区分<>2(相場品)のみ単価値マスタ整合チェック
			if (frmMeisai.hidSoubaKbn.value!=2){
				//単価
				if (frmMeisai.txtTanka.type == 'text'){
				//textbox入力可のみチェックする
					xTankaErrFlg=false;
					if (Number(frmMeisai.hidTanka.value)==Number(frmMeisai.hidMotoTanka.value)){
						xTankaErrFlg=true;
					}
					for (jIdx=0; jIdx<frmMeisai.hidChktanka.length; jIdx++){
						if (Number(frmMeisai.hidTanka.value)==Number(frmMeisai.hidChktanka[jIdx].value)){
							xTankaErrFlg=true;
						}
					}
					if (xTankaErrFlg==false) {
						alert("マスタに登録されていない単価は入力できません");
						frmMeisai.txtTanka.focus();
						return false;
					}
				}
				//店舗単価
				if (frmMeisai.txtTanka_tenpo.type == 'text'){
				//textbox入力可のみチェックする
					xTankaErrFlg=false;
					if (Number(frmMeisai.hidTanka_tenpo.value)==Number(frmMeisai.hidTenMotoTanka.value)){
						xTankaErrFlg=true;
					}
					for (jIdx=0; jIdx<frmMeisai.hidChkTentanka.length; jIdx++){
						if (Number(frmMeisai.hidTanka_tenpo.value)==Number(frmMeisai.hidChkTentanka[jIdx].value)){
							xTankaErrFlg=true;
						}
					}
				    // 店舗価格マスタも加味した店舗マスタ単価でのチェック
					if (Number(frmMeisai.hidTanka_tenpo.value)==Number(document.getElementById("hidTxtMstTenpoTanka_" + Number(frmMeisai.hidtenpocd.value)).value)){
					    xTankaErrFlg=true;
					}
					if (xTankaErrFlg==false) {
						alert("マスタに登録されていない単価は入力できません");
						frmMeisai.txtTanka_tenpo.focus();
						return false;
					}
				}
			}
	}
	return true;
}

//店舗追加サブウィンドウより呼び出される行追加処理
function afNewLineSet(){

var jMstTenpoTanka;
var xTekiyoKubun;
var xTekiyoChi;

	//ﾏｽﾀ単価反映ﾎﾞﾀﾝをdisable解除
	if (document.frmMeisai.btnHannei){
		document.frmMeisai.btnHannei.disabled = false;
	}

	if (frmMeisai.txtHacchuryo.length>1){
	    //単価
        if(document.getElementById("hidVMTankaUseFlg_" + Number(frmMeisai.hidtenpocd[frmMeisai.txtHacchuryo.length-1].value)).value == "1"){
		    xTekiyoKubun = document.getElementById("hidTekiyoKbn_" + Number(frmMeisai.hidtenpocd[frmMeisai.txtHacchuryo.length-1].value)).value;
		    xTekiyoChi   = document.getElementById("hidTekiyoChi_" + Number(frmMeisai.hidtenpocd[frmMeisai.txtHacchuryo.length-1].value)).value;
		}else{
            xTekiyoKubun = document.getElementsByName("hidTekiyoKbn")[0].value;
            xTekiyoChi   = document.getElementsByName("hidTekiyoChi")[0].value;
		}
		frmMeisai.hidTanka[frmMeisai.txtHacchuryo.length-1].value     = frmMeisai.hidMstTanka.value;
		frmMeisai.hidMotoTanka[frmMeisai.txtHacchuryo.length-1].value = frmMeisai.hidMstTanka.value;
		frmMeisai.txtTanka[frmMeisai.txtHacchuryo.length-1].value     = frmMeisai.hidTanka[frmMeisai.txtHacchuryo.length-1].value;
		//ﾏｽﾀ単価
		fntMstTanka[frmMeisai.txtHacchuryo.length-1].innerHTML          = cfChgNumToStr(cfFmtPoint(frmMeisai.hidMstTanka.value,2),1);
		frmMeisai.hidTxtMstTanka[frmMeisai.txtHacchuryo.length-1].value = frmMeisai.hidMstTanka.value;
		if (frmMeisai.hidFckbn[frmMeisai.txtHacchuryo.length-1].value==1){
			//店舗単価
			frmMeisai.hidTanka_tenpo[frmMeisai.txtHacchuryo.length-1].value      = xTekiyoChi;
			//ﾏｽﾀ店舗単価
			jMstTenpoTanka = xTekiyoChi;
			if (xTekiyoKubun==1){
				jMstTenpoTanka = Number(frmMeisai.hidTanka[frmMeisai.txtHacchuryo.length-1].value)+Number(xTekiyoChi);
			}
			if (xTekiyoKubun==0){
				jMstTenpoTanka = afSetRound(Number(frmMeisai.hidTanka[frmMeisai.txtHacchuryo.length-1].value)*(1+Number(xTekiyoChi)/100)*100,1,1)/100;
			}
			jMstTenpoTanka = String(jMstTenpoTanka);
			fntMstTenpoTanka[frmMeisai.txtHacchuryo.length-1].innerHTML          = cfChgNumToStr(cfFmtPoint(jMstTenpoTanka,2),1);
			frmMeisai.hidTxtMstTenpoTanka[frmMeisai.txtHacchuryo.length-1].value = jMstTenpoTanka;
		}else{
			//店舗単価
			frmMeisai.hidTanka_tenpo[frmMeisai.txtHacchuryo.length-1].value      = frmMeisai.hidMstTanka.value;
			//ﾏｽﾀ店舗単価
			fntMstTenpoTanka[frmMeisai.txtHacchuryo.length-1].innerHTML          = cfChgNumToStr(cfFmtPoint(frmMeisai.hidMstTanka.value,2),1);
			frmMeisai.hidTxtMstTenpoTanka[frmMeisai.txtHacchuryo.length-1].value = frmMeisai.hidMstTanka.value;
		}
		frmMeisai.hidTenMotoTanka[frmMeisai.txtHacchuryo.length-1].value = frmMeisai.hidTanka_tenpo[frmMeisai.txtHacchuryo.length-1].value;
		afTankaSet(frmMeisai.txtHacchuryo.length-1);
	}else{
        if(document.getElementById("hidVMTankaUseFlg_" + Number(frmMeisai.hidtenpocd.value)).value == "1"){
		    xTekiyoKubun = document.getElementById("hidTekiyoKbn_" + Number(frmMeisai.hidtenpocd.value)).value;
		    xTekiyoChi   = document.getElementById("hidTekiyoChi_" + Number(frmMeisai.hidtenpocd.value)).value;
		}else{
            xTekiyoKubun = document.getElementsByName("hidTekiyoKbn")[0].value;
            xTekiyoChi   = document.getElementsByName("hidTekiyoChi")[0].value;
		}
		//単価
		frmMeisai.hidTanka.value     = frmMeisai.hidMstTanka.value;
		frmMeisai.hidMotoTanka.value = frmMeisai.hidMstTanka.value;
		frmMeisai.txtTanka.value     = frmMeisai.hidTanka.value;
		//ﾏｽﾀ単価
		fntMstTanka.innerHTML          = cfChgNumToStr(cfFmtPoint(frmMeisai.hidMstTanka.value,2),1);
		frmMeisai.hidTxtMstTanka.value = frmMeisai.hidMstTanka.value;
		if (frmMeisai.hidFckbn.value==1){
			//店舗単価
			frmMeisai.hidTanka_tenpo.value      = xTekiyoChi;
			//ﾏｽﾀ店舗単価
			jMstTenpoTanka = xTekiyoChi;
			if (xTekiyoKubun==1){
				jMstTenpoTanka = Number(frmMeisai.hidTanka.value)+Number(xTekiyoChi);
			}
			if (xTekiyoKubun==0){
				jMstTenpoTanka = afSetRound(Number(frmMeisai.hidTanka.value)*(1+Number(xTekiyoChi)/100)*100,1,1)/100;
			}
			jMstTenpoTanka = String(jMstTenpoTanka);
			fntMstTenpoTanka.innerHTML          = cfChgNumToStr(cfFmtPoint(jMstTenpoTanka,2),1);
			frmMeisai.hidTxtMstTenpoTanka.value = jMstTenpoTanka;
		}else{
			//店舗単価
			frmMeisai.hidTanka_tenpo.value      = frmMeisai.hidMstTanka.value;
			//ﾏｽﾀ店舗単価
			fntMstTenpoTanka.innerHTML          = cfChgNumToStr(cfFmtPoint(frmMeisai.hidMstTanka.value,2),1);
			frmMeisai.hidTxtMstTenpoTanka.value = frmMeisai.hidMstTanka.value;
		}
		frmMeisai.hidTenMotoTanka.value = frmMeisai.hidTanka_tenpo.value;
		afTankaSet(0);
	}
}

//ENTERキー入力時制御
function afEnterMove(pjIdx)
{
var jIdx;
	if (event && event.key === "Enter"){

		if (frmMeisai.txtHacchuryo.length>1){	
			for (jIdx=pjIdx; jIdx<frmMeisai.txtHacchuryo.length; jIdx++){
				
				//最終行の場合(「次…」→「前…」→「更新」のあるものにfocus移動)
				if(jIdx == frmMeisai.txtHacchuryo.length-1){
					
					//ページ判断
					if(frmMeisai.hidHyojiResult.value == '200' || frmMeisai.hidHyojiResult.value == '300' || frmMeisai.hidHyojiResult.value == '400'){
						
						//最初ページ(次ボタンへfocus移動)
						if(frmMeisai.hidHyojiResult.value == '200'){
							frmMeisai.btnNext.focus();
							event.returnValue = false;
							return;
						}

						//途中ページ(次ボタンへfocus移動)
						if(frmMeisai.hidHyojiResult.value == '400'){
							frmMeisai.btnNext.focus();
							event.returnValue = false;
							return;
						}

						//最終ページ(前ボタンへfocus移動)
						if(frmMeisai.hidHyojiResult.value == '300'){
							frmMeisai.btnBack.focus();
							event.returnValue = false;
							return;
						}
	
					
					//その他(更新ボタンへfocus移動)
					}else{
						event.returnValue = false;
						return;
					}
				}
				
				//最終行以外の場合、次行の出荷数量テキストへfocus移動
				if (frmMeisai.txtHacchuryo[jIdx+1].type=='text'){
					frmMeisai.txtHacchuryo[jIdx+1].focus();
					return;
				}
			}

		}else{
			//データが一件の場合(更新ボタンへfocus移動)
			event.returnValue = false;
			return;
		}
	}

}

//マスタ単価反映ボタンClick時処理
function asClickHannei(){
var jIdx

	//メッセージ
	alert('現在表示伝票に対してマスタ単価を反映します');

	//単価
	if (document.frmMeisai.txtTanka.length > 0){
		for (jIdx = 0; jIdx < document.frmMeisai.txtTanka.length; jIdx++){
			if (document.frmMeisai.txtTanka[jIdx].type == 'text'){
				//入力可能の場合、マスタ反映
				document.frmMeisai.txtTanka[jIdx].value = document.frmMeisai.hidTxtMstTanka[jIdx].value;
				//再ｾｯﾄ & 再計算
				afTankaSet(jIdx);
				afSetKeisan(jIdx);
			}
		}
	}else{
		if (document.frmMeisai.txtTanka.type == 'text'){
		//入力可能の場合、マスタ反映
			document.frmMeisai.txtTanka.value = document.frmMeisai.hidTxtMstTanka.value;
			//再ｾｯﾄ & 再計算
			afTankaSet(0);
			afSetKeisan(0);
		}
	}

	//店舗単価
	if (document.frmMeisai.txtTanka_tenpo.length > 0){
		for (jIdx = 0; jIdx < document.frmMeisai.txtTanka_tenpo.length; jIdx++){
			if (document.frmMeisai.txtTanka_tenpo[jIdx].type == 'text'){
				//入力可能の場合、マスタ反映
				document.frmMeisai.txtTanka_tenpo[jIdx].value = document.frmMeisai.hidTxtMstTenpoTanka[jIdx].value;
				//再ｾｯﾄ & 再計算
				afTenpoTankaSet(jIdx);
			}
		}
	}else{
		if (document.frmMeisai.txtTanka_tenpo.type == 'text'){
		//入力可能の場合、マスタ反映
			document.frmMeisai.txtTanka_tenpo.value = document.frmMeisai.hidTxtMstTenpoTanka.value;
			//再ｾｯﾄ & 再計算
			afTenpoTankaSet(0);
		}
	}
}


//まるめ処理
function afSetRound(vCurNumber , vintPtn , vintKeta){

var jMinusFlg = false;
var jResult;

	jResult = vCurNumber;

	if (jResult < 0){
		jMinusFlg = true;
		jResult   = jResult * (-1);
	}

	//数値丸め処理
	jResult = csRoundNumber(jResult , vintPtn , vintKeta);

	if (jMinusFlg==true){
		//ﾏｲﾅｽを戻す
		jResult = jResult * (-1);
	}

	return jResult;
}

//-->
</script>

<% 
	Call csRoundNumber 
	Call cfFormatNumber
%>

</HEAD>

<%
Dim apobjCommand			'コマンド

Dim agvalTblData_before()	'検索結果データ
Dim agvalTblData()			'検索結果データ
Dim agvalTblCnt				'検索結果データ
Dim agstrSQL				'SQL文
Dim agintI					'ﾙｰﾌﾟｶｳﾝﾀ
Dim agintCnt				'ﾙｰﾌﾟｶｳﾝﾀ
Dim agstrUserId				'ﾕｰｻﾞｰID
Dim aglngSelectKigyo		'選択企業コード
Dim aglngSelectEigyosyo		'選択営業所
Dim aglngHaisoG				'配送ﾙｰﾄｸﾞﾙｰﾌﾟCD
Dim aglngHaisoR 			'配送ﾙｰﾄCD
Dim aglngKigyoCd			'引継企業コード
Dim aglngShiireCd			'仕入先コード
Dim aglngShokuzaiCd			'食材コード
Dim agstrNohinbi			'納品日
Dim agintID					'ID

Dim aglngKingaku			'金額
Dim agdblRuikeiHacchu		'累計発注量
Dim agdblRuikeiKingaku		'累計金額
Dim agstrMsg				'エラーメッセージ
Dim agintHacchuryo_o		'発注量（旧）
Dim agintHacchuryo_n		'発注量（新）
	
Dim aglngGyoshokuCd
Dim agstrKirikaeTime

Dim apWkTime
Dim apKamoku
Dim apKamokuNm
Dim agErrCnt
Dim agstrHyojiTbl()

Dim agintHyojiKensu			'1ページの最大表示件数
Dim agstrHyojiResult		'改ページ判断フラグ
Dim aglngRecNum				'ページのレコードナンバー
Dim aglngRecCnt				'検索結果データ総数

Dim agstrHasuKbn			'合計端数処理
Dim agstrHasuKeta			'合計端数処理桁数

Dim agArraytenpocd			'店舗コード(更新用)
Dim agArraytenponm			'店舗名称(更新用)
Dim agArraybumoncd			'部門コード(更新用)
Dim agArraybumonnm			'部門名称(更新用)

Dim agArraydenpyono			'伝票番号(更新用)
Dim agArraySyukkaSu			'出荷数量(更新用)
Dim agArrayKingaku			'出荷金額(更新用)
Dim agArrayRowNo			'行番号(更新用)
Dim agArrayKingaku_tenpo	'出荷数量(更新用)

Dim agArrayTanka			'単価
Dim agArrayTanka_tenpo		'店舗単価
Dim aplngArrayMTanka		'ﾏｽﾀ単価
Dim aplngArrayMTanka_tenpo	'ﾏｽﾀ店舗単価

Dim agstrSoubaKbn			'相場品区分
Dim agstrZeiKbn				'消費税区分
Dim agstrTekiyoKbn			'店舗単価適用区分
Dim agstrTekiyoChi			'店舗単価適用値
Dim agstrMstTanka			'マスタ単価

Dim agstrDateTime
Dim agstrCreateDateTime

Dim agintDenpyoSeigyoKubun	'伝票制御区分

Dim agRcdNumber				'検索開始レコード位置(IN/OUT)

Dim agstrCHKtanka1
Dim agstrCHKtanka2
Dim agstrCHKtanka3
Dim agstrCHKtanka4
Dim agstrCHKtanka5
Dim agstrCHKtanka6
Dim agstrCHKtanka7
Dim agstrCHKtanka8

Dim apChkTanka(7)
Dim apChkTenTanka(7)

Dim apstrTotalJyuchu	        '受注数合計
Dim apstrTotalShukka            '出荷数合計
Dim apstrTotalShukkaHyoji       '(画面表示内)出荷数合計
Dim apstrTotalShukkaNotHyoji    '(画面表示外)出荷数合計

'■定数
'ｽﾃｰﾀｽｳｨﾝﾄﾞｳ更新時間間隔
Const STATUS_UPD_PERSEC = 5

	'メイン
	Call Main

	Call cfCloseDatabase

Sub Main()
'************************************************************************
'*  関数名　　: sub Main()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2009/02/24 Ver 001 版数を001とする  by 片平
'************************************************************************
Dim xTempTanka
Dim xIdx
	
	'セッションチェック
	If not cfSessionChk Then Exit Sub

	'DB接続
	If Not(cfConnectdatabase) Then 
		Call asErrorHTML(99,"")
		Exit Sub
	End If

	agstrUserId		= Session("LogonID")			'ﾕｰｻﾞｰID
	aglngShiireCd	= Session("Wk_ComCd")			'仕入先コード
	aglngShokuzaiCd = Request("hidKShokuzaiCd")		'食材コード
	agstrNohinbi	= Request("hidDate")			'納品日
	agintID			= Request("hidID")				'ID
	agstrMsg		= Request("hidMsg")				'エラーメッセージ
	aglngGyoshokuCd	= Request("hidShokuzaiCd")		'業者食材コード
	aglngSelectKigyo= Request("hidselKigyo")		'出荷先企業CDセット
	aglngSelectEigyosyo = Request("hidEigyosyoCd")
	aglngHaisoG		= Request("hidHaisoG")			'配送ﾙｰﾄｸﾞﾙｰﾌﾟCD
	aglngHaisoR		= Request("hidHaisoR")			'配送ﾙｰﾄCD
	agstrSoubaKbn	= Request("hidSoubaKbn")		'相場品区分
	agstrTekiyoKbn	= Request("hidTekiyoKbn")		'店舗単価適用区分
	agstrTekiyoChi	= Request("hidTekiyoChi")		'店舗単価適用値
	agstrZeiKbn		= Request("hidZeiKbn")			'消費税区分
	agstrMstTanka	= Request("hidMstTanka")		'マスタ単価
	agstrHasuKbn	= Request("hidHasuKbn")			'合計端数処理区分
	agstrHasuKeta	= Request("hidHasuKeta")		'合計端数桁数
	xTempTanka		= split(Request("hidChktanka"),",")
	If Request("hidChktanka")<>"" Then
		For xIdx = 0 To Ubound(apChkTanka)
			apChkTanka(xIdx)=Ccur(xTempTanka(xIdx))
		Next
	End If
	
	xTempTanka = split(Request("hidChkTentanka"),",")
	If Request("hidChkTentanka")<>"" Then
		For xIdx = 0 To Ubound(apChkTenTanka)
			apChkTenTanka(xIdx)=Ccur(xTempTanka(xIdx))
		Next
	End If

	agstrDateTime = Request("hidDateTime")
	
	apWkTime        = Request("hidWkTime")	
	If apWkTime="" Then
		apWkTime=Format(now,"yyyy/mm/dd") & " " & format(now,"hh:nn:ss")
	End If
		
	agintHyojiKensu	= Request("selKensu")				'1ページの最大表示件数
	aglngRecNum		= Request("hidRecNum")				'ページのレコードナンバー

	'ワーク作成日時（検索用キー：初回のワーク作成時以外はPOSTデータから取得）
	agstrCreateDateTime = Request("hidDateTime")
	If agstrCreateDateTime="" Then
		agstrCreateDateTime = cfSetDatetime()
	End If
	
	If (agstrMsg <> "") Then
		Call asErrorHTML(99,"")
		Exit Sub
	End If

	'買掛締めチェック
	If Not(afChkShime()) Then Exit Sub
	
	Select Case Cstr(Request("hidPhase"))
	Case "0"
		'@@@@@@@@@@@@@@@@@@@@@@ 初回時(検索実行)
		
		If Not(afGetMstInfo()) Then Exit Sub
		'WK作成
		If Not(afGetWk()) Then	Exit Sub

		' WJ_食材別出荷入力のSELECT
		Call afGetWkData

	Case "2" '画面遷移

		agArraytenpocd = Split(Request("hidtenpocd"),",")							'店舗コード(更新用)
		agArraytenponm = Split(Request("hidtenponm"),",")							'店舗名称(更新用)
		agArraybumoncd = Split(Request("hidbumoncd"),",")							'部門コード(更新用)
		agArraybumonnm = Split(Request("hidbumonnm"),",")							'部門名称(更新用)
		
		agArraydenpyono		= Split(Request("hiddenpyono"),",")						'伝票番号(更新用)
		agArrayRowNo		= Split(Request("hidRowCnt"),",")						'行番号(更新用)
		agArraySyukkaSu		= Split(Request("hidSyukkaSu"),",")						'出荷数量(更新用)
		agArrayKingaku		= Split(Request("hidKingaku"),",")						'売上金額(更新用)
		agArrayKingaku_tenpo= Split(Request("hidKingaku_tenpo"),",")				'売上金額(更新用)
		agArrayTanka		= Split(Request("hidTanka"),",")						'単価(更新用)
		agArrayTanka_tenpo	= Split(Request("hidTanka_tenpo"),",")					'店舗単価(更新用)
		aplngArrayMTanka	= Split(Request("hidTxtMstTanka"),",")					'ﾏｽﾀ単価(更新用)
		aplngArrayMTanka_tenpo = Split(Request("hidTxtMstTenpoTanka"),",")			'ﾏｽﾀ店舗単価(更新用)

		' WJ_食材別出荷入力のUPDATE
		If Not(afUpdateWkData) Then Exit Sub

		' WJ_食材別出荷入力のSELECT
		If Not(afGetWkData) Then Exit Sub

	Case "9"    '登録or更新処理
	
		agArraytenpocd		= Split(Request("hidtenpocd"),",")						'店舗コード(更新用)
		agArraytenponm		= Split(Request("hidtenponm"),",")						'店舗名称(更新用)
		agArraybumoncd		= Split(Request("hidbumoncd"),",")						'部門コード(更新用)
		agArraybumonnm		= Split(Request("hidbumonnm"),",")						'部門名称(更新用)
		agArraydenpyono		= Split(Request("hiddenpyono"),",")						'伝票番号(更新用)
		agArrayRowNo		= Split(Request("hidRowCnt"),",")						'行番号(更新用)
		agArraySyukkaSu		= Split(Request("hidSyukkaSu"),",")						'出荷数量(更新用)
		agArrayKingaku		= Split(Request("hidKingaku"),",")						'売上金額(更新用)
		agArrayKingaku_tenpo= Split(Request("hidKingaku_tenpo"),",")				'売上金額(更新用)
		agArrayTanka		= Split(Request("hidTanka"),",")						'単価
		agArrayTanka_tenpo	= Split(Request("hidTanka_tenpo"),",")					'店舗単価
		aplngArrayMTanka	= Split(Request("hidTxtMstTanka"),",")					'ﾏｽﾀ単価(更新用)
		aplngArrayMTanka_tenpo = Split(Request("hidTxtMstTenpoTanka"),",")			'ﾏｽﾀ店舗単価(更新用)
	 
		' WJ_食材別出荷入力、ﾜｰｸﾃｰﾌﾞﾙ作成のUPDATE
		If Not(afUpdateWkData) Then Exit Sub

		'☆★☆ActionLogの作成☆★☆★☆★☆★☆★☆
		Call csPutActionLog("action_asp","EXE実行開始","","gjf211","S",aglngShiireCd)

		'VBExeを開始し
		'登録or更新処理
		Call asVbExeStart
		
		Call asEditHTML2	'exe実行中submit用html
		
	End Select

	Select Case Cstr(Request("hidPhase"))
	Case "999"  'vb処理失敗
		'☆★☆ActionLogの作成☆★☆★☆★☆★☆★☆
		Call csPutActionLog("action_asp","EXE実行終了","","gjf211","S",aglngShiireCd)

		Call asErrorHTML(99,"")
		Exit Sub	
	Case "1000" 'vb処理成功
		'☆★☆ActionLogの作成☆★☆★☆★☆★☆★☆
		Call csPutActionLog("action_asp","EXE実行終了","","gjf211","S",aglngShiireCd)
			
		Call asErrorHTML(100,"")
		Exit Sub
	End Select	


	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９９．HTML文作成
	Select Case cstr(Request("hidPhase"))
	Case 0,1,2	'初回時(検索実行),改ページ時
		Call asEditHTML
	End Select
	
End Sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'*  	      : Rev 18.5.14 No.18_023  No.18_026に統合_食材別出荷入力の新受発注対応(s-848) by 矢俣
'************************************************************************
Dim xBgColor
Dim xChiku
Dim xButtonBack
Dim xButtonNext
Dim xIdx
Dim xTenpoName
Dim xMstBtnDisable

Const COL_KIGYOCD	= 0		'企業CD
Const COL_KIGYONM	= 1		'企業名称
Const COL_TENPOCD	= 2		'店舗CD
Const COL_TENPONM	= 3		'店舗名称
Const COL_BUMONCD	= 4		'部門CD
Const COL_BUMONNM	= 5		'部門名称
Const COL_DENPNO	= 6		'企業伝票番号
Const COL_ROW		= 7		'行番号
Const COL_JUTYUSU	= 8		'受注数
Const COL_SYUKKASU	= 9		'出荷数量
Const COL_M_TANKA	= 10	'ﾏｽﾀ単価
Const COL_TANKA		= 11	'売上単価
Const COL_URIKIN	= 12	'売上金額
Const COL_M_TENTANKA= 13	'ﾏｽﾀ店舗単価
Const COL_TENTANKA	= 14	'店舗単価
Const COL_TENKIN	= 15	'店舗金額
Const COL_NOHINBI	= 16	'納品日
Const COL_SYOKUCD	= 17	'企業食材CD
Const COL_SOUBAKBN	= 18	'相場品区分
Const COL_ZEIKBN	= 19	'消費税区分
Const COL_TANKAKBN	= 20	'店舗単価適用区分
Const COL_MOTOTANKA	= 21	'元伝票単価
Const COL_FLG		= 22	'更新ﾌﾗｸﾞ
Const COL_VMTANKA_FLG  = 25  'VM単価使用判断ﾌﾗｸﾞ
Const COL_TEKIYO_KUBUN = 26  '適用区分
Const COL_TEKIYO_GAKU  = 27  '適用額

	Select Case agstrHyojiResult
	Case BUTTON_NEXT
	'次へボタン
		xButtonBack="&nbsp;"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(1);'>"
	Case BUTTON_BACK
	'前へボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(2);'>"
		xButtonNext="&nbsp;"
	Case BUTTON_BOTH
	'両ボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(2);'>"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(1);'>"
	Case Else
	'ボタン無し
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"
	End Select

	xMstBtnDisable = ""
	If aglngRecCnt = 0 Then
		xMstBtnDisable = "disabled"
	End If
%>
	
<body OnLoad="CommandRedrawOK();" onunload="asWindowClose();">

	<table width="1015px" border="0" height="100%" align="center">
	
	<tr height="86%"><td>
		<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<div id="Layer_Top" style="position:absolute; width:100%; height:40px; z-index:2;top: 5px;">
		<!--見出し・明細部-->
		<table width="990px"  border="0" cellspacing="0" cellpadding="0" align="left">
		<tr height="20px">
			<td align="right">
				<table border="0" cellspacing="0" cellpadding="0">
				<tr>
				<%If Cstr(agstrSoubaKbn) <> 2 Then%>
					<td align="right">
						<input type="button" value="マスタ単価反映" name="btnHannei" id="idHannei" style="height:25px;"
						 onclick="asClickHannei();" <%= xMstBtnDisable %>>
					</td>
				<%End If%>
					<td width="150px"></td>
				</tr>
				</table>
			</td>
		</tr>		
		<tr height="20px">
			<td>
			<table width="100%" height="28px" align="left" border="0" cellspacing="1" cellpadding="0">
			<tr height="100%" valign="bottom">
				<td nowrap align="left" width="150px">
					<input type="button" name="btnAdd" value="店舗追加" onclick="asWindowClose();csOpenTenpoBumonSubWin();" onfocus="return false"></td>
				<td width="100px" align="right"><%=xButtonBack%></td>
				<td nowrap align="center" width="300px">
					<table align="center" border="1" cellPadding="0" cellSpacing="0" width="300px">
					<tr><td nowrap bgcolor="<% = REFER_TABLE_TITLE %>" height="21px" align="center">
						<font color="white">件数：</font>
						<font color="white"><strong><% = aglngRecCnt %></strong></font>
						<font color="white">件（</font>
						<select name="selPage" style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
						<%for xIdx=1 to (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
							if xIdx = clng(aglngRecNum)/clng(agintHyojiKensu)+1 then
								%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
							else
								%><option value="<%=xIdx%>"><%=xIdx%></option><%
							end if
						next%></select>
						<font color="white"> / <% = (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu) %>ページ）
						</font></td></tr>
						<input type="hidden" name="hidPageNo" value="<%= clng(aglngRecNum)/clng(agintHyojiKensu)+1 %>">
					</table>
				</td>
				<td align="left"><%=xButtonNext%>
                    <td align="right">受注数合計：<%= FormatNumber(apstrTotalJyuchu,3,-1,0,-1) %></td>
                    <td width="20px"></td>
                    <td align="center">
                        出荷数量合計：
                        <font id="fntTotalShukka"><%= FormatNumber(apstrTotalShukka,3,-1,0,-1) %></font>
                    </td>
				</td>
			</tr>
			</table>
			</td>
		</tr>
		<tr height="20px">
			<td>
			<table align="left" border="1" cellspacing="1" cellpadding="1" width="990px"
				   bordercolor		=<% = ORDER_table_BORDERCOLOR %>
				   bordercolordark	=<% = ORDER_table_BORDERCOLORDARK %>
				   bordercolorlight	=<% = ORDER_table_BORDERCOLORLIGHT %>>
			<tr bgcolor=<% = REFER_TABLE_TITLE %> height="18px">
				<td width="60px" align="center"><font color="white">店舗ｺｰﾄﾞ</font></td>
				<td width="*"    align="center"><font color="white">店舗名称(部門名)</font></td>
				<td width="60px" align="center"><font color="white">伝票番号</font></td>
				<td width="60px" align="center"><font color="white">受注数</font></td>
				<td width="80px" align="center"><font color="white">出荷数量</font></td>
				<td width="80px" align="center"><font color="white">単価</font></td>
				<td width="75px" align="center"><font color="white">ﾏｽﾀ単価</font></td>
				<td width="80px" align="center"><font color="white">金額</font></td>
				<td width="80px" align="center"><font color="white">店舗単価</font></td>
				<td width="75px" align="center"><font color="white">ﾏｽﾀ店舗単価</font></td>
				<td width="80px" align="center"><font color="white">店舗金額</font></td>
			</tr>
			</table>
			</td>
		</tr>
		</table>
		</div>

		<div id="Layer_Bottom" style="position:absolute; width:100%; height:100%; overflow: auto;z-index:1; top:60px;">
		<table id="Meisaitbl"  align="left" border="1" cellspacing="1" cellpadding="1" width="990px"
			   bordercolor		=<% = ORDER_table_BORDERCOLOR %> 
			   bordercolordark	=<% = ORDER_table_BORDERCOLORDARK %> 
			   bordercolorlight	=<% = ORDER_table_BORDERCOLORLIGHT %>>
			<tr bgcolor=<% = REFER_TABLE_TITLE %> height="18px">
				<td width="60px" align="center"><font color="white">&nbsp;</font></td>
				<td width="*"    align="center"><font color="white">&nbsp;</font></td>
				<td width="60px" align="center"><font color="white">&nbsp;</font></td>
				<td width="60px" align="center"><font color="white">&nbsp;</font></td>
				<td width="80px" align="center"><font color="white">&nbsp;</font></td>
				<td width="80px" align="center"><font color="white">&nbsp;</font></td>
				<td width="75px" align="center"><font color="white">&nbsp;</font></td>
				<td width="80px" align="center"><font color="white">&nbsp;</font></td>
				<td width="80px" align="center"><font color="white">&nbsp;</font></td>
				<td width="75px" align="center"><font color="white">&nbsp;</font></td>
				<td width="80px" align="center"><font color="white">&nbsp;</font></td>
			</tr>
<%
	agintI=0	'初期化
	Do Until agintI = agintHyojiKensu Or aglngRecCnt=0
		If agintI > Ubound(agvalTblData,2) Then Exit Do
	
		'部門名セット判定
		If IsNull(agvalTblData(COL_BUMONNM,agintI)) Or Trim(agvalTblData(COL_BUMONNM,agintI)) = "" Then
			xTenpoName = agvalTblData(COL_TENPONM,agintI)
		Else
			xTenpoName = agvalTblData(COL_TENPONM,agintI) + "(" + agvalTblData(COL_BUMONNM,agintI) + ")"
		End If
%>
		<tr height="23px" bgcolor=<%=REFER_TABLE_FIELD%>>
			<!--店舗ｺｰﾄﾞ-->
			<td align="right"><%=agvalTblData(COL_TENPOCD,agintI)%></td>
			<!--店舗略称(部門名)-->
			<td align="left" ><%=xTenpoName%></td>
			<!--伝票番号-->
			<td align="right" id="idDenpyou"><%=agvalTblData(COL_DENPNO,agintI)%></td>
			<!--受注数-->
			<td align="right"><%=agvalTblData(COL_JUTYUSU,agintI)%></td>
            <input name="hidJyuchuNum" type="hidden" value="<%=agvalTblData(COL_JUTYUSU,agintI)%>"/>
			<!--出荷数量-->
			<td align="right">
			<%If agvalTblData(COL_FLG,agintI) = "1" Then%>
				<input name="txtHacchuryo" style="text-align:right; width:100%" maxlength="13" value="<%=FormatNumber(agvalTblData(COL_SYUKKASU,agintI),3,-1,0,-1)%>"
				 onblur="afSetKeisan(<%=agintI%>);asSetKingakuToZero(<%=agintI%>);afTotalShukkaKeisan(<%=agintI%>);" onkeydown="afEnterMove(<%=agintI%>);" onfocus="this.select();">
			<%Else%>
				<input name="txtHacchuryo" type="hidden" value="<%=agvalTblData(COL_SYUKKASU,agintI)%>"><%=FormatNumber(agvalTblData(COL_SYUKKASU,agintI),3,-1,0,-1)%>
			<%End If%>
			</td>
			<!--単価-->
			<td align="right">
			<%If agvalTblData(COL_FLG,agintI) = "1" Then%>
				<input name="txtTanka" style="text-align:right; width:100%" maxlength="12" value="<%=FormatNumber(agvalTblData(COL_TANKA,agintI),2,-1,0,-1)%>"
				 onblur="afTankaSet(<%=agintI%>);afSetKeisan(<%=agintI%>);asSetKingakuToZero(<%=agintI%>);" onfocus="this.select();">
			<%Else%>
				<input type="hidden" name="txtTanka" value="<%=FormatNumber(agvalTblData(COL_TANKA,agintI),2,-1,0,-1)%>"><%=FormatNumber(agvalTblData(COL_TANKA,agintI),2,-1,0,-1)%>
			<%End If%>
			</td>
			<!--マスタ単価-->
			<td align="right">
				<font id="fntMstTanka"><%=FormatNumber(agvalTblData(COL_M_TANKA,agintI),2,-1,0,-1)%></font>
				<input type="hidden" name="hidTxtMstTanka" value="<%=agvalTblData(COL_M_TANKA,agintI)%>">
			</td>
			<!--金額-->
			<td align="right">
				<font id="fntKingaku"><%=FormatNumber(agvalTblData(COL_URIKIN,agintI),0,-1,0,-1)%></font>
			</td>
			<!--店舗単価-->
			<td align="right">
			<%If agvalTblData(COL_TANKAKBN,agintI) = "0" Or agvalTblData(COL_FLG,agintI) = "0" Then%>
				<input name="txtTanka_tenpo" type="hidden" value="<%=agvalTblData(COL_TENTANKA,agintI)%>">
				<font id="fntTenpoTanka"><%=FormatNumber(agvalTblData(COL_TENTANKA,agintI),2,-1,0,-1)%></font>	
			<%Else%>
				<font id="fntTenpoTanka"></font>
				<input name="txtTanka_tenpo" style="text-align:right;width:100%" maxlength="12" value="<%=FormatNumber(agvalTblData(COL_TENTANKA,agintI),2,-1,0,-1)%>"
				 onblur="afTenpoTankaSet(<%=agintI%>);asSetKingakuToZero(<%=agintI%>);" onfocus="this.select();">
			<%End If%>
			</td>
			<!--マスタ店舗単価-->
			<td align="right">
				<font id="fntMstTenpoTanka"><%=FormatNumber(agvalTblData(COL_M_TENTANKA,agintI),2,-1,0,-1)%></font>
				<input type="hidden" id="hidTxtMstTenpoTanka_<%=agvalTblData(COL_TENPOCD,agintI)%>" name="hidTxtMstTenpoTanka" value="<%=agvalTblData(COL_M_TENTANKA,agintI)%>">
			</td>
			<!--店舗金額-->
			<td align="right">
				<font id="fntKingaku_tenpo"><%=FormatNumber(agvalTblData(COL_TENKIN,agintI),0,-1,0,-1)%></font>
				<input type="hidden" name="hidtenpocd"		value="<%=agvalTblData(COL_TENPOCD,agintI)%>">
				<input type="hidden" name="hidtenponm"		value="<%=agvalTblData(COL_TENPONM,agintI)%>">
				<input type="hidden" name="hidbumoncd"		value="<%=agvalTblData(COL_BUMONCD,agintI)%>">
				<input type="hidden" name="hidbumonnm"		value="<%=agvalTblData(COL_BUMONNM,agintI)%>">
				<input type="hidden" name="hiddenpyono"		value="<%=agvalTblData(COL_DENPNO,agintI)%>">
				<input type="hidden" name="hidRowCnt"		value="<%=agvalTblData(COL_ROW,agintI)%>">
				<input type="hidden" name="hidSyukkaSu"		value="<%=agvalTblData(COL_SYUKKASU,agintI)%>">
				<input type="hidden" name="hidMotoTanka"	value="<%=agvalTblData(COL_MOTOTANKA,agintI)%>">
				<input type="hidden" name="hidTenMotoTanka"	value="<%=agvalTblData(COL_TENTANKA,agintI)%>">
				<input type="hidden" name="hidTanka"		value="<%=agvalTblData(COL_TANKA,agintI)%>">
				<input type="hidden" name="hidKingaku"		value="<%=agvalTblData(COL_URIKIN,agintI)%>">
				<input type="hidden" name="hidTanka_tenpo"	value="<%=agvalTblData(COL_TENTANKA,agintI)%>">
				<input type="hidden" name="hidKingaku_tenpo"value="<%=agvalTblData(COL_TENKIN,agintI)%>">
				<input type="hidden" name="hidFckbn"		value="<%=agvalTblData(COL_TANKAKBN,agintI)%>">				
				
				<input type="hidden" id="hidVMTankaUseFlg_<%=agvalTblData(COL_TENPOCD,agintI)%>"	value="<%=agvalTblData(COL_VMTANKA_FLG,agintI)%>">
				<input type="hidden" id="hidTekiyoKbn_<%=agvalTblData(COL_TENPOCD,agintI)%>"	value="<%=agvalTblData(COL_TEKIYO_KUBUN,agintI)%>">
				<input type="hidden" id="hidTekiyoChi_<%=agvalTblData(COL_TENPOCD,agintI)%>"    value="<%=agvalTblData(COL_TEKIYO_GAKU ,agintI)%>">
			</td>
		</tr>
<%
			agintI=agintI+1
		Loop
%>
	</table>
	
	</div>
	<div id="divBango"></div>
	<tr height="20px"><td>	
	<table width="827px"  border="0" cellspacing="0" cellpadding="0" align="left">
	<tr height="20px"><td align="right">
		
	</td></tr>	
	</table>
	</td></tr>
	
	<input type="hidden" name="hidKensu_old"	value="<%=agintI%>">	
	<input type="hidden" name="hidKensu"		value="<%=agintI%>">	
	<input type="hidden" name="hidPhase"		value="1">
	<input type="hidden" name="hidRecNum"		value="<%=aglngRecNum%>">
	<input type="hidden" name="hidPageHoukou"	value="0">
	<input type="hidden" name="hidWkTime"		value="<%=apWkTime%>">
	<input type="hidden" name="selKensu"		value="<%=Request("selKensu")%>">	<!--表示件数-->
	<input type="hidden" name="hidShiireCd"		value="<%=aglngShiireCd%>">			<!--仕入先CD-->
	<input type="hidden" name="hidKShokuzaiCd"	value="<%=aglngShokuzaiCd%>">		<!--企業食材CD-->
	<input type="hidden" name="hidShokuzaiCd"	value="<%=aglngGyoshokuCd%>">		<!--業者食材CD-->
	<input type="hidden" name="hidDateTime"		value="<%=agstrCreateDateTime%>">
	<input type="hidden" name="hidHasuKbn"		value="<%=agstrHasuKbn%>">	
	<input type="hidden" name="hidHasuKeta"		value="<%=agstrHasuKeta%>">
	<input type="hidden" name="hidSoubaKbn"		value="<%=agstrSoubaKbn%>">	
	<input type="hidden" name="hidZeiKbn"		value="<%=agstrZeiKbn%>">
	<input type="hidden" name="hidTekiyoKbn"	value="<%=agstrTekiyoKbn%>">
	<input type="hidden" name="hidTekiyoChi"	value="<%=agstrTekiyoChi%>">
	<input type="hidden" name="hidMstTanka"		value="<%=agstrMstTanka%>">
<%For xIdx=0 To Ubound(apChkTanka)%>
	<input type="hidden" name="hidChktanka"		value="<%=apChkTanka(xIdx)%>">	
<%Next%>
<%For xIdx=0 To Ubound(apChkTenTanka)%>
	<input type="hidden" name="hidChkTentanka"	value="<%=apChkTenTanka(xIdx)%>">	
<%Next%>
	
	</td></tr>
	</table></center>
	<input type="hidden" name="hidselKigyo"		value="<%=aglngSelectKigyo%>">
	<input type="hidden" name="hidDate"			value="<%=agstrNohinbi%>">
	<input type="hidden" name="hidHaisoG"		value="<%=aglngHaisoG%>">
	<input type="hidden" name="hidHaisoR"		value="<%=aglngHaisoR%>">
	<input type="hidden" name="hidEigyosyoCd"	value="<%=aglngSelectEigyosyo %>">
	<input type="hidden" name="selTenpoBumon"	value="<%=Request("selTenpoBumon")%>">
	<input type="hidden" name="hidHyojiResult"	value="<%=agstrHyojiResult%>">
    <input type="hidden" name="hidTotalJyuchu"	value="<%=apstrTotalJyuchu%>">
    <input type="hidden" name="hidTotalShukka"	value="<%=apstrTotalShukka%>">
    <input type="hidden" name="hidTotalShukkaHyoji"	    value="<%=apstrTotalShukkaHyoji%>">
    <input type="hidden" name="hidTotalShukkaNotHyoji"	value="<%=apstrTotalShukkaNotHyoji%>">
	
	</form>
</body>
</html>
		
<% Call cfChgNumToStr
   Call cfFmtPoint%>
<%
End Sub
%>


<%
function afGetWk()
'************************************************************************
'*  関数名　　: sub afGetdata()
'*  版数　　　: 001
'*  機能概要　: 企業食材マスタよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2009/02/24 Ver 001 版数を001とする  by 片平
'*  	      : Rev 14.6.24 マスタ単価取得のSQLバグ修正 by 高木
'*  	      : Rev 18.5.14 No.18_023  No.18_026に統合_食材別出荷入力の新受発注対応(s-848) by 矢俣
'************************************************************************
Dim xSql
Dim xTemp()
Dim xObjArgument

   'サブクエリの準備
   Set xObjArgument = New Argument_TenpoShiyoShokuzai
   xObjArgument.Select_BaikaItem = True
   xObjArgument.Select_ShiiresakiItem = True
   xObjArgument.Condition_KigyoCd = aglngSelectKigyo
   
on error resume next
	
	afGetWk=false

'未出荷分をWKに登録
	xSql = "INSERT INTO WJ_食材別出荷入力 ("
	xSql = xSql & " SESSIONID"
	xSql = xSql & ",作成日時"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",企業名称"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",店舗名称"
	xSql = xSql & ",部門CD"
	xSql = xSql & ",部門名称"
	xSql = xSql & ",企業伝票番号"
	xSql = xSql & ",行番号"
	xSql = xSql & ",受注数"
	xSql = xSql & ",出荷数量"
	xSql = xSql & ",売上単価"
	xSql = xSql & ",売上金額"
	xSql = xSql & ",店舗単価"
	xSql = xSql & ",店舗金額"
	xSql = xSql & ",納品日"
	xSql = xSql & ",企業食材CD"
	xSql = xSql & ",相場品区分"
	xSql = xSql & ",消費税区分"
	xSql = xSql & ",店舗単価適用区分"
	xSql = xSql & ",更新ﾌﾗｸﾞ"
	xSql = xSql & ",元伝票単価"
	xSql = xSql & ",ﾏｽﾀ単価"
	xSql = xSql & ",ﾏｽﾀ店舗単価"
	xSql = xSql & ")"
	
	xSql = xSql & " SELECT"
	xSql = xSql & " '" & Session.SessionID & "'"
	xSql = xSql & ",'" & agstrCreateDateTime & "'"
	xSql = xSql & ",WK_入出荷予定伝票H.企業CD"
	xSql = xSql & ",M_企業.企業略称"
	xSql = xSql & ",WK_入出荷予定伝票H.店舗CD"
	xSql = xSql & ",M_店舗.店舗名称"
	xSql = xSql & ",WK_入出荷予定伝票H.部門CD"
	xSql = xSql & ",IsNull(M_部門.部門名称,'')"
	xSql = xSql & ",WK_入出荷予定伝票H.企業伝票番号"
	xSql = xSql & ",S_入出荷予定伝票MF.行番号"
	xSql = xSql & ",S_入出荷予定伝票MF.発注数量"
	xSql = xSql & ",S_入出荷予定伝票MF.出荷数量"
	xSql = xSql & ",S_入出荷予定伝票MF.仕入単価"
	xSql = xSql & ",S_入出荷予定伝票MF.仕入金額"
	xSql = xSql & ",S_入出荷予定伝票MF.店舗仕入単価"
	xSql = xSql & ",S_入出荷予定伝票MF.店舗仕入金額"
	xSql = xSql & ",'" & agstrNohinbi & "'"		
	xSql = xSql & ",S_入出荷予定伝票MF.企業食材CD"
	xSql = xSql & ",M_業者企業食材.相場品区分"
	xSql = xSql & ",M_業者企業食材.消費税区分"
	xSql = xSql & ",M_店舗.FC区分"
	xSql = xSql & ",CASE WHEN ((M_企業仕入先.伝票制御区分 = 1 OR M_企業仕入先.伝票制御区分 = 2) AND WK_入出荷予定伝票H.発注日<>'') "
	xSql = xSql &            " OR ((M_企業仕入先.伝票制御区分 = 2 OR M_企業仕入先.伝票制御区分 = 3) AND WK_入出荷予定伝票H.検品ﾌﾗｸﾞ=1) THEN 0 ELSE 1 END"   
	xSql = xSql & ",S_入出荷予定伝票MF.仕入単価"
	xSql = xSql & ",共通食材中間マスタ.本部売価 AS ﾏｽﾀ単価"
	xSql = xSql & ",共通食材中間マスタ.店舗売価 AS ﾏｽﾀ店舗単価"
	
	xSql = xSql & " FROM (SELECT * FROM S_入出荷予定伝票HF"
	xSql = xSql & "       WHERE 企業CD=" & aglngSelectKigyo 
	xSql = xSql & "       AND 仕入先CD=" & aglngShiireCd
	xSql = xSql & "       AND 仕入日='" & agstrNohinbi & "'"
	xSql = xSql & "       AND 伝票区分=0"
	'営業所が選択時のみ条件に加える
	if aglngSelectEigyosyo <> "" then
		xSql = xSql & " AND 仕入先営業所CD = " & aglngSelectEigyosyo 
	end if
	if aglngHaisoG<>"NOSELECT" then
		if aglngHaisoR="99999" then
			xSql = xSql & " AND S_入出荷予定伝票HF.店舗CD NOT IN "
		else
			xSql = xSql & " AND S_入出荷予定伝票HF.店舗CD IN "
		end if
		xSql = xSql & " (SELECT 店舗CD FROM M_配送ﾙｰﾄﾊﾟﾀｰﾝ"
		xSql = xSql & " LEFT JOIN M_配送ﾙｰﾄ設定"
		xSql = xSql & " ON M_配送ﾙｰﾄﾊﾟﾀｰﾝ.仕入先CD=M_配送ﾙｰﾄ設定.仕入先CD"
		xSql = xSql & " AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.営業所CD=M_配送ﾙｰﾄ設定.営業所CD"
		xSql = xSql & " AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.配送ﾙｰﾄCD=M_配送ﾙｰﾄ設定.配送ﾙｰﾄCD"
		xSql = xSql & " WHERE M_配送ﾙｰﾄﾊﾟﾀｰﾝ.仕入先CD=" & aglngShiireCd 
		xSql = xSql &  " AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.企業CD=" & aglngSelectKigyo 
		if aglngHaisoR<>"NOSELECT" and aglngHaisoR<>"99999" then
			xSql = xSql &  " AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.配送ﾙｰﾄCD=" & aglngHaisoR
		end if
		if aglngSelectEigyosyo <> "" then
			xSql = xSql & " AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.営業所CD = " & aglngSelectEigyosyo 
		end if
		if aglngHaisoG="0" then
			xSql = xSql & " AND M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD Is Null"
		else
			xSql = xSql & " AND M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD=" & aglngHaisoG
		end if
		xSql = xSql & ")"	
	end if
	xSql = xSql & "       AND 出荷確定ﾌﾗｸﾞ=0) WK_入出荷予定伝票H"
	'JOIN S_入出荷予定伝票
	xSql = xSql & " LEFT JOIN S_入出荷予定伝票MF"
	xSql = xSql &        " ON WK_入出荷予定伝票H.企業CD = S_入出荷予定伝票MF.企業CD"
	xSql = xSql &       " AND WK_入出荷予定伝票H.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号"
	'JOIN M_業者企業食材
	xSql = xSql & " LEFT JOIN M_業者企業食材"
	xSql = xSql &        " ON WK_入出荷予定伝票H.企業CD = M_業者企業食材.企業CD"
	xSql = xSql &       " AND WK_入出荷予定伝票H.仕入先CD = M_業者企業食材.業者CD"
	xSql = xSql &       " AND S_入出荷予定伝票MF.業者食材CD = M_業者企業食材.業者食材CD"
	'JOIN M_企業
	xSql = xSql & " LEFT JOIN M_企業"
	xSql = xSql &        " ON WK_入出荷予定伝票H.企業CD = M_企業.企業CD"
	'JOIN M_店舗
	xSql = xSql & " LEFT JOIN M_店舗"
	xSql = xSql &        " ON WK_入出荷予定伝票H.企業CD = M_店舗.企業CD"
	xSql = xSql &       " AND WK_入出荷予定伝票H.店舗CD = M_店舗.店舗CD"
	'JOIN M_部門
	xSql = xSql & " LEFT JOIN M_部門"
	xSql = xSql &        " ON WK_入出荷予定伝票H.企業CD = M_部門.企業CD"
	xSql = xSql &       " AND WK_入出荷予定伝票H.店舗CD = M_部門.店舗CD"
	xSql = xSql &       " AND WK_入出荷予定伝票H.部門CD = M_部門.部門CD"
	'JOIN M_企業仕入先
	xSql = xSql & " LEFT JOIN M_企業仕入先"
	xSql = xSql &        " ON WK_入出荷予定伝票H.企業CD = M_企業仕入先.企業CD"
	xSql = xSql &       " AND WK_入出荷予定伝票H.仕入先CD = M_企業仕入先.仕入先CD"
	'JOIN 共通食材中間マスタ
	xSql = xSql & " LEFT JOIN "
    xSql = xSql &           "(" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS 共通食材中間マスタ "
	xSql = xSql &       "  ON WK_入出荷予定伝票H.企業CD     = 共通食材中間マスタ.企業CD"
	xSql = xSql &       " AND WK_入出荷予定伝票H.店舗CD     = 共通食材中間マスタ.店舗CD"
	xSql = xSql &       " AND WK_入出荷予定伝票H.仕入先CD   = 共通食材中間マスタ.仕入先CD"
	xSql = xSql &       " AND S_入出荷予定伝票MF.企業食材CD = 共通食材中間マスタ.企業食材CD"
    xSql = xSql &       " AND 共通食材中間マスタ.開始日 <= " & " WK_入出荷予定伝票H.仕入日"
    xSql = xSql &       " AND 共通食材中間マスタ.終了日 > "  & " WK_入出荷予定伝票H.仕入日"
	
	xSql = xSql & " WHERE S_入出荷予定伝票MF.業者食材CD='" & aglngGyoshokuCd & "'"

	objConn.execute xSql
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "afGetWk(meisai.asp)" & Err.Description & "【SQL】" & xSql, "Error", "gjf211")
		call asErrorHTML(99,"")
		exit function
	end if

'出荷分をWKに登録
	xSql = "INSERT INTO WJ_食材別出荷入力 ("
	xSql = xSql & " SESSIONID"
	xSql = xSql & ",作成日時"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",企業名称"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",店舗名称"
	xSql = xSql & ",部門CD"
	xSql = xSql & ",部門名称"
	xSql = xSql & ",企業伝票番号"
	xSql = xSql & ",行番号"
	xSql = xSql & ",受注数"
	xSql = xSql & ",出荷数量"
	xSql = xSql & ",売上単価"
	xSql = xSql & ",売上金額"
	xSql = xSql & ",店舗単価"
	xSql = xSql & ",店舗金額"
	xSql = xSql & ",納品日"
	xSql = xSql & ",企業食材CD"
	xSql = xSql & ",相場品区分"
	xSql = xSql & ",消費税区分"
	xSql = xSql & ",店舗単価適用区分"
	xSql = xSql & ",更新ﾌﾗｸﾞ"
	xSql = xSql & ",元伝票単価"
	xSql = xSql & ",ﾏｽﾀ単価"
	xSql = xSql & ",ﾏｽﾀ店舗単価"
	xSql = xSql & ")"
	
	xSql = xSql & " SELECT"
	xSql = xSql & " '" & Session.SessionID & "'"
	xSql = xSql & ",'" & agstrCreateDateTime & "'"
	xSql = xSql & ",WK_売上伝票H.企業CD"
	xSql = xSql & ",M_企業.企業略称"
	xSql = xSql & ",WK_売上伝票H.店舗CD"
	xSql = xSql & ",M_店舗.店舗名称"
	xSql = xSql & ",WK_売上伝票H.部門CD"
	xSql = xSql & ",IsNull(M_部門.部門名称,'')"
	xSql = xSql & ",WK_売上伝票H.企業伝票番号"
	xSql = xSql & ",S_売上伝票MF.行番号"
	xSql = xSql & ",S_売上伝票MF.発注数量"
	xSql = xSql & ",S_売上伝票MF.出荷数量"
	xSql = xSql & ",S_売上伝票MF.売上単価"
	xSql = xSql & ",S_売上伝票MF.売上金額"
	xSql = xSql & ",S_売上伝票MF.店舗売上単価"
	xSql = xSql & ",S_売上伝票MF.店舗売上金額"
	xSql = xSql & ",'" & agstrNohinbi & "'"		
	xSql = xSql & ",S_売上伝票MF.企業食材CD"
	xSql = xSql & ",M_業者企業食材.相場品区分"
	xSql = xSql & ",M_業者企業食材.消費税区分"
	xSql = xSql & ",M_店舗.FC区分"
	xSql = xSql & ",CASE WHEN ((M_企業仕入先.伝票制御区分 = 1 OR M_企業仕入先.伝票制御区分 = 2) AND WK_売上伝票H.発注日<>'') "
	xSql = xSql &            " OR ((M_企業仕入先.伝票制御区分 = 2 OR M_企業仕入先.伝票制御区分 = 3) AND S_仕入伝票HF.仕入日=WK_売上伝票H.出荷日) THEN 0 ELSE 1 END"   
	xSql = xSql & ",S_売上伝票MF.売上単価"
	xSql = xSql & ",共通食材中間マスタ.本部売価 AS ﾏｽﾀ単価"
	xSql = xSql & ",共通食材中間マスタ.店舗売価 AS ﾏｽﾀ店舗単価"
	
	xSql = xSql & " FROM (SELECT * FROM S_売上伝票HF"
	xSql = xSql & "       WHERE 企業CD=" & aglngSelectKigyo 
	xSql = xSql & "       AND 仕入先CD=" & aglngShiireCd
	xSql = xSql & "       AND 出荷日='" & agstrNohinbi & "'"
	xSql = xSql & "       AND 伝票区分=0"
	'営業所が選択時のみ条件に加える
	if aglngSelectEigyosyo <> "" then
		xSql = xSql & " AND S_売上伝票HF.仕入先営業所CD = '" & aglngSelectEigyosyo & "'"
	end if 
	if aglngHaisoG<>"NOSELECT" then
		if aglngHaisoR="99999" then
			xSql = xSql & " AND S_売上伝票HF.店舗CD NOT IN "
		else
			xSql = xSql & " AND S_売上伝票HF.店舗CD IN "
		end if
		xSql = xSql & " (SELECT 店舗CD FROM M_配送ﾙｰﾄﾊﾟﾀｰﾝ"
		xSql = xSql & " LEFT JOIN M_配送ﾙｰﾄ設定"
		xSql = xSql & " ON M_配送ﾙｰﾄﾊﾟﾀｰﾝ.仕入先CD=M_配送ﾙｰﾄ設定.仕入先CD"
		xSql = xSql & " AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.営業所CD=M_配送ﾙｰﾄ設定.営業所CD"
		xSql = xSql & " AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.配送ﾙｰﾄCD=M_配送ﾙｰﾄ設定.配送ﾙｰﾄCD"
		xSql = xSql & " WHERE M_配送ﾙｰﾄﾊﾟﾀｰﾝ.仕入先CD=" & aglngShiireCd 
		xSql = xSql &  " AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.企業CD=" & aglngSelectKigyo 
		if aglngHaisoR<>"NOSELECT" and aglngHaisoR<>"99999" then
			xSql = xSql &  " AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.配送ﾙｰﾄCD=" & aglngHaisoR
		end if
		if aglngSelectEigyosyo <> "0" and  aglngSelectEigyosyo <> "" then
			xSql = xSql & " AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.営業所CD = " & aglngSelectEigyosyo 
		end if
		if aglngHaisoG="0" then
			xSql = xSql & " AND M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD Is Null"
		else
			xSql = xSql & " AND M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD=" & aglngHaisoG
		end if
		xSql = xSql & ")"
	end if
	xSql = xSql & ") WK_売上伝票H"
	'JOIN S_売上伝票
	xSql = xSql & " LEFT JOIN S_売上伝票MF"
	xSql = xSql &        " ON WK_売上伝票H.企業CD = S_売上伝票MF.企業CD"
	xSql = xSql &       " AND WK_売上伝票H.企業伝票番号 = S_売上伝票MF.企業伝票番号"
	'JOIN S_売上伝票
	xSql = xSql & " LEFT JOIN S_仕入伝票HF"
	xSql = xSql &        " ON WK_売上伝票H.企業CD = S_仕入伝票HF.企業CD"
	xSql = xSql &       " AND WK_売上伝票H.企業伝票番号 = S_仕入伝票HF.企業伝票番号"
	'JOIN M_業者企業食材
	xSql = xSql & " LEFT JOIN M_業者企業食材"
	xSql = xSql &        " ON WK_売上伝票H.企業CD = M_業者企業食材.企業CD"
	xSql = xSql &       " AND WK_売上伝票H.仕入先CD = M_業者企業食材.業者CD"
	xSql = xSql &       " AND S_売上伝票MF.業者食材CD = M_業者企業食材.業者食材CD"
	'JOIN M_企業
	xSql = xSql & " LEFT JOIN M_企業"
	xSql = xSql &        " ON WK_売上伝票H.企業CD = M_企業.企業CD"
	'JOIN M_店舗
	xSql = xSql & " LEFT JOIN M_店舗"
	xSql = xSql &        " ON WK_売上伝票H.企業CD = M_店舗.企業CD"
	xSql = xSql &       " AND WK_売上伝票H.店舗CD = M_店舗.店舗CD"
	'JOIN M_部門
	xSql = xSql & " LEFT JOIN M_部門"
	xSql = xSql &        " ON WK_売上伝票H.企業CD = M_部門.企業CD"
	xSql = xSql &       " AND WK_売上伝票H.店舗CD = M_部門.店舗CD"
	xSql = xSql &       " AND WK_売上伝票H.部門CD = M_部門.部門CD"
	'JOIN M_企業仕入先
	xSql = xSql & " LEFT JOIN M_企業仕入先"
	xSql = xSql &        " ON WK_売上伝票H.企業CD = M_企業仕入先.企業CD"
	xSql = xSql &       " AND WK_売上伝票H.仕入先CD = M_企業仕入先.仕入先CD"
	'JOIN 共通食材中間マスタ
    xSql = xSql & " LEFT JOIN "
    xSql = xSql &           "(" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS 共通食材中間マスタ "
	xSql = xSql &       "  ON WK_売上伝票H.企業CD     = 共通食材中間マスタ.企業CD"
	xSql = xSql &       " AND WK_売上伝票H.店舗CD     = 共通食材中間マスタ.店舗CD"
	xSql = xSql &       " AND WK_売上伝票H.仕入先CD   = 共通食材中間マスタ.仕入先CD"
	xSql = xSql &       " AND S_売上伝票MF.企業食材CD = 共通食材中間マスタ.企業食材CD"
    xSql = xSql &       " AND 共通食材中間マスタ.開始日 <= " & " WK_売上伝票H.出荷日"
    xSql = xSql &       " AND 共通食材中間マスタ.終了日 > "  & " WK_売上伝票H.出荷日"
	
	xSql = xSql & " WHERE S_売上伝票MF.業者食材CD='" & aglngGyoshokuCd & "'"

	objConn.execute xSql
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "afGetWk(meisai.asp)" & Err.Description & "【SQL】" & xSql, "Error", "gjf211")
		call asErrorHTML(99,"")
		exit function
	end if

    Set xObjArgument = Nothing
	afGetWk=true

end function

Function afGetMstInfo()
'************************************************************************
'*  関数名　　: afGetMstInfo()
'*  版数　　　: 001
'*  機能概要　: 業者食材マスタよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2009/03/20 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xCnt
Dim xTemp()
Dim xSql

	afGetMstInfo=False
		
	'ﾁｪｯｸ用単価取得(食材マスタ)
	xSql = "SELECT 本部旧売価,本部新売価,業者本部旧売価,業者本部新売価"
	xSql = xSql & ",前回本部旧売価,前回本部新売価,業者前回本部旧売価,業者前回本部新売価"
	xSql = xSql & ",相場品区分,消費税区分"
	xSql = xSql & ",CASE WHEN 新単価開始日>'" & agstrNohinbi & "' THEN 店舗旧単価適用区分 ELSE 店舗新単価適用区分 END 店舗単価適用区分"
	xSql = xSql & ",CASE WHEN 新単価開始日>'" & agstrNohinbi & "' THEN 店舗旧売価 ELSE 店舗新売価 END 適用値"
	xSql = xSql & ",CASE WHEN 新単価開始日>'" & agstrNohinbi & "' THEN 本部旧売価 ELSE 本部新売価 END 本部売価"
	xSql = xSql & ",企業食材CD"
	xSql = xSql & ",CASE 店舗旧単価適用区分 WHEN 0 THEN ROUND(本部旧売価 * (1 + 店舗旧売価/ 100) * 100, 0) / 100"
	xSql = xSql &                         " WHEN 1 THEN 店舗旧売価 + 本部旧売価"
	xSql = xSql &                         " ELSE 店舗旧売価 END"
	xSql = xSql & ",CASE 店舗新単価適用区分 WHEN 0 THEN ROUND(本部新売価 * (1 + 店舗新売価/ 100) * 100, 0) / 100"
	xSql = xSql &                         " WHEN 1 THEN 店舗新売価 + 本部新売価"
	xSql = xSql &                         " ELSE 店舗新売価 END"
	xSql = xSql & ",CASE 業者店舗旧単価適用区分 WHEN 0 THEN ROUND(業者本部旧売価 * (1 + 業者店舗旧売価/ 100) * 100, 0) / 100"
	xSql = xSql &                         " WHEN 1 THEN 業者店舗旧売価 + 業者本部旧売価"
	xSql = xSql &                         " ELSE 業者店舗旧売価 END"
	xSql = xSql & ",CASE 業者店舗新単価適用区分 WHEN 0 THEN ROUND(業者本部新売価 * (1 + 業者店舗新売価/ 100) * 100, 0) / 100"
	xSql = xSql &                         " WHEN 1 THEN 業者店舗新売価 + 業者本部新売価"
	xSql = xSql &                         " ELSE 業者店舗新売価 END"
	xSql = xSql & ",前回店舗旧売価,前回店舗新売価,業者前回店舗旧売価,業者前回店舗新売価"
	xSql = xSql & " FROM M_業者企業食材 WITH (NOLOCK)"
	xSql = xSql & " WHERE 業者CD=" & aglngShiireCd
	xSql = xSql & " AND 企業CD=" & aglngSelectKigyo
	xSql = xSql & " AND 業者食材CD='" & aglngGyoshokuCd & "'"
	
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'検索データ無し
		Call asErrorHTML(0,"")
		Exit Function
	Case SQL_NG
	'エラー
		Call asErrorHTML(99,"")
		Exit Function
	End Select
	
	For xCnt=0 To 7
		apChkTanka(xCnt) = xTemp(xCnt,0)
	Next
	For xCnt=14 To 21
		apChkTenTanka(xCnt-14) = xTemp(xCnt,0)
	Next
	agstrSoubaKbn	= xTemp(8,0)
	agstrZeiKbn		= xTemp(9,0)
	agstrTekiyoKbn	= xTemp(10,0)
	agstrTekiyoChi	= xTemp(11,0)
	agstrMstTanka	= xTemp(12,0)
	aglngShokuzaiCd	= xTemp(13,0)

	'企業仕入先マスタ取得
	xSql = "SELECT 合計端数処理区分,合計端数桁数"
	xSql = xSql & " FROM M_企業仕入先 WITH (NOLOCK)"
	xSql = xSql & " WHERE 仕入先CD=" & aglngShiireCd
	xSql = xSql & " AND 企業CD=" & aglngSelectKigyo
	
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'検索データ無し
		Call asErrorHTML(0,"")
		Exit Function
	Case SQL_NG
	'エラー
		Call asErrorHTML(99,"")
		Exit Function
	End Select
	
	agstrHasuKbn = xTemp(0,0)
	agstrHasuKeta = xTemp(1,0)
	
	afGetMstInfo=True
	
End Function
%>

<%
Sub asVbExeStart
'************************************************************************
'*  関数名　　: sub asVbExeStart() 
'*  版数　　　: 001
'*  機能概要　: VBExeを開始し、更新処理を行う
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: VB(gjp210.exe)にて処理実行
'*  更新履歴　: 2009/02/24 Ver 001 版数を001とする  by 片平
'*            : Rev 18.5.14 No.18_023  No.18_026に統合_食材別出荷入力の新受発注対応(s-848) by 矢俣
'************************************************************************
	Dim strExe
	
	'gjp211.exe に渡すパラメータ作成
	strExe = "gjp211.exe"
	strExe = strExe & " " & Session("wk_ComCD")			'ﾛｸﾞｲﾝ仕入先CD
	strExe = strExe & ", " & Request("hidEigyosyoCd")	'仕入先営業所CD(選択)	
	strExe = strExe & ", " & Session.SessionID			'ｾｯｼｮﾝID
	strExe = strExe & ", " & agstrDateTime				'作成日時	
	strExe = strExe & ", " & Session("PROCID")			'ﾌﾟﾛｸﾞﾗﾑID
	strExe = strExe & ", " & agstrUserID				'ﾕｰｻﾞｰID
	strExe = strExe & ", " & ASPIT_TYPE					'接続DB(1)
	strExe = strExe & ", " & aglngSelectKigyo			'企業CD
	strExe = strExe & ", " & aglngGyoshokuCd			'業者食材CD
%>
<SCRIPT language="JavaScript">
<!--
	//ｽﾃｰﾀｽｳｨﾝﾄﾞｳ開く + VB処理開始
	csOpenStatusWin('<%=Session.SessionID%>','<%=Request("hidDateTime")%>',<%=STATUS_UPD_PERSEC%>,'<%=strExe%>','<%=REFER_STYLESHEET%>','データの更新中です。しばらくお待ちください。');
 -->
</SCRIPT>
<%
End Sub
%>

<%
Function afGetWkData
'************************************************************************
'*  関数名      : Function afGetWkData()
'*  版数        : 001
'*  機能概要    : ワークテーブルWJ_食材別出荷入力のデータ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2009/02/24 Ver 001 版数を001とする  by 片平
'*  	      	: Rev 18.5.14 No.18_023  No.18_026に統合_食材別出荷入力の新受発注対応(s-848) by 矢俣
'************************************************************************
Dim xSql			'SQL文
Dim xPageHoukou		'ページ遷移方向
	
	afGetWkData = False
	
	'ページ遷移方向
	xPageHoukou = Request("hidKensakuHoukou")
	If xPageHoukou = "" Then
		xPageHoukou = 0	'初回
	End If
	
	agRcdNumber		= Request("hidRcdNumber")	'検索開始レコード位置設定
	agintHyojiKensu	= request("selKensu")		'1ページの最大表示件数
	aglngRecNum		= Request("hidRecNum")		'ページのレコードナンバー

	'SQL文
	xSql = "SELECT "
	xSql = xSql & " WJ_食材別出荷入力.企業CD"
	xSql = xSql & ",WJ_食材別出荷入力.企業名称"
	xSql = xSql & ",WJ_食材別出荷入力.店舗CD"
	xSql = xSql & ",WJ_食材別出荷入力.店舗名称"
	xSql = xSql & ",WJ_食材別出荷入力.部門CD"
	xSql = xSql & ",WJ_食材別出荷入力.部門名称"
	xSql = xSql & ",WJ_食材別出荷入力.企業伝票番号"
	xSql = xSql & ",WJ_食材別出荷入力.行番号"
	xSql = xSql & ",WJ_食材別出荷入力.受注数"
	xSql = xSql & ",WJ_食材別出荷入力.出荷数量"
	xSql = xSql & ",WJ_食材別出荷入力.ﾏｽﾀ単価"
	xSql = xSql & ",WJ_食材別出荷入力.売上単価"
	xSql = xSql & ",WJ_食材別出荷入力.売上金額"
	xSql = xSql & ",WJ_食材別出荷入力.ﾏｽﾀ店舗単価"
	xSql = xSql & ",WJ_食材別出荷入力.店舗単価"
	xSql = xSql & ",WJ_食材別出荷入力.店舗金額"
	xSql = xSql & ",WJ_食材別出荷入力.納品日"
	xSql = xSql & ",WJ_食材別出荷入力.企業食材CD"
	xSql = xSql & ",WJ_食材別出荷入力.相場品区分"
	xSql = xSql & ",WJ_食材別出荷入力.消費税区分"
	xSql = xSql & ",WJ_食材別出荷入力.店舗単価適用区分"	
	xSql = xSql & ",WJ_食材別出荷入力.元伝票単価"
	xSql = xSql & ",WJ_食材別出荷入力.更新ﾌﾗｸﾞ"
	If aglngHaisoG<>"NOSELECT" Then
		xSql = xSql & ",IsNull(TBL_配送.配送ﾙｰﾄCD,9999) AS 配送ﾙｰﾄCD"
		xSql = xSql & ",IsNull(TBL_配送.優先順位,9999) AS 優先順位"
	Else
		xSql = xSql & ",0 配送ﾙｰﾄCD"
		xSql = xSql & ",0 優先順位"
	End If 
	
	xSql = xSql & ",CASE WHEN ISNULL(VM_店舗仕入単価設定.企業CD, 0) = 0 THEN 0 ELSE 1  END AS VM単価使用判断ﾌﾗｸﾞ "
    xSql = xSql & ",CASE WHEN ISNULL(VM_店舗仕入単価設定.UP率,1) <> 1 THEN 0 "
    xSql = xSql & "      ELSE CASE WHEN ISNULL(VM_店舗仕入単価設定.UP額,0) <> 0 THEN 1 ELSE 2 END "
    xSql = xSql & "      END AS 適用区分 "	
    xSql = xSql & ",CASE WHEN ISNULL(VM_店舗仕入単価設定.UP率,1) <> 1 THEN (ISNULL(VM_店舗仕入単価設定.UP率,1) - 1) * 100 "
    xSql = xSql & "      ELSE CASE WHEN ISNULL(VM_店舗仕入単価設定.UP額,0) <> 0 THEN ISNULL(VM_店舗仕入単価設定.UP額,0) ELSE 0 END "
    xSql = xSql & "      END AS 適用額 "	
	xSql = xSql & " FROM WJ_食材別出荷入力"
	
	If aglngHaisoG<>"NOSELECT" Then
		xSql = xSql & " INNER JOIN (SELECT * FROM M_配送ﾙｰﾄﾊﾟﾀｰﾝ WHERE 仕入先CD=" & aglngShiireCd & " AND 営業所CD=" & aglngSelectEigyosyo 
		xSql = xSql &             " AND 配送ﾙｰﾄCD IN (SELECT 配送ﾙｰﾄCD FROM M_配送ﾙｰﾄ設定"
		xSql = xSql &                               " WHERE 仕入先CD=" & aglngShiireCd & " AND 営業所CD=" & aglngSelectEigyosyo 
		xSql = xSql &                               " AND 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD=" & aglngHaisoG & ")"
		xSql = xSql & " ) TBL_配送" 
		xSql = xSql & " ON WJ_食材別出荷入力.企業CD=TBL_配送.企業CD"
		xSql = xSql & " AND WJ_食材別出荷入力.店舗CD=TBL_配送.店舗CD"
	End If
	
	xSql = xSql & " LEFT JOIN VM_店舗仕入単価設定"
	xSql = xSql &   " ON VM_店舗仕入単価設定.企業CD = WJ_食材別出荷入力.企業CD"
	xSql = xSql &  " AND VM_店舗仕入単価設定.店舗CD = WJ_食材別出荷入力.店舗CD"
	xSql = xSql &  " AND VM_店舗仕入単価設定.企業食材CD = WJ_食材別出荷入力.企業食材CD"
	xSql = xSql &  " AND VM_店舗仕入単価設定.仕入先CD = " & aglngShiireCd
	xSql = xSql &  " AND VM_店舗仕入単価設定.開始日 <= '" & agstrNohinbi & "'"
	xSql = xSql &  " AND VM_店舗仕入単価設定.終了日 >  '" & agstrNohinbi & "'"
	
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrCreateDateTime & "'"
	xSql = xSql & " ORDER BY 配送ﾙｰﾄCD,優先順位,企業CD,店舗CD,部門CD,企業伝票番号,行番号"
	
	'検索実行
	agstrHyojiResult = cfMkSearchTbl(xSql,Request("hidPageHoukou"),agintHyojiKensu,aglngRecNum,aglngRecCnt,agvalTblData,false)
	Select Case agstrHyojiResult
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'検索データ無し
	'	call asErrorHTML(0)
		Exit Function
	Case SQL_NG
	'エラー
		Call asErrorHTML(99,"")
		Exit Function
	End Select	

    '明細分受注数合計/出荷数量合計
    Call asGetTotalmeisaiData()
    '全明細分受注数合計/出荷数量合計
    Call asGetTotalData()
	
	afGetWkData = True
	
End Function
%>

<%
Function asGetTotalmeisaiData()
'************************************************************************
'*  関数名      : Function asGetTotalmeisaiData()
'*  版数        : 001
'*  機能概要    : 明細表示分の出荷数量合計を算出する
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 18.5.14 No.18_023  No.18_026に統合_食材別出荷入力の新受発注対応(s-848) by 矢俣
'************************************************************************
Dim xIdx	
Const COL_SYUKKASU	= 9		'出荷数量


    '出荷数量合計(画面表示明細分)
    For xIdx = 0 To Ubound(agvalTblData,2)
	    apstrTotalShukkaHyoji = FormatNumber(apstrTotalShukkaHyoji + agvalTblData(COL_SYUKKASU,xIdx),3,-1,0,-1)
	Next
	
End Function
%>

<%
Function asGetTotalData()
'************************************************************************
'*  関数名      : Function asGetTotalData()
'*  版数        : 001
'*  機能概要    : 登録されている明細全体の受注数合計/出荷数量合計を算出する
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 18.5.14 No.18_023  No.18_026に統合_食材別出荷入力の新受発注対応(s-848) by 矢俣
'************************************************************************
Dim xCnt
Dim xTemp()
Dim xSql

    xSql = ""
	xSql = xSql & " SELECT SUM(受注数) AS 受注数総合計"
	xSql = xSql & " ,SUM(出荷数量) 出荷数量総合計"
	xSql = xSql & " FROM WJ_食材別出荷入力 "
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrCreateDateTime & "'"

    Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'検索データ無し
		Call asErrorHTML(0,"")
		Exit Function
	Case SQL_NG
	'エラー
		Call asErrorHTML(99,"")
		Exit Function
	End Select

    apstrTotalJyuchu  = FormatNumber(xTemp(0,0),3,-1,0,-1)
    apstrTotalShukka  = FormatNumber(xTemp(1,0),3,-1,0,-1)

    '表示画面外の出荷数量合計の算出
    apstrTotalShukkaNotHyoji = FormatNumber((apstrTotalShukka - apstrTotalShukkaHyoji),3,-1,0,-1)
	
End Function
%>

<%
Function afUpdateWkData
'************************************************************************
'*  関数名      : Function afUpdateWkData()
'*  版数        : 001
'*  機能概要    : ワークテーブルWJ_食材別出荷入力のデータ更新
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2009/02/24 Ver 001 版数を001とする  by 片平
'************************************************************************
Dim xSql	'SQL文
Dim xIdx	'一時INDEX
	
	afUpdateWkData = False
	
On Error Resume Next
	
	For xIdx=0 To CInt(Request("hidKensu"))-1

		'検索時の件数より少さい時は更新			
		If xIdx < CInt(Request("hidKensu_old")) Then

			xSql = "UPDATE WJ_食材別出荷入力"
			xSql = xSql & " SET 出荷数量=" & agArraySyukkaSu(xIdx)
			xSql = xSql & " ,売上単価=" & agArrayTanka(xIdx)
			xSql = xSql & " ,売上金額=" & agArrayKingaku(xIdx)	
			xSql = xSql & " ,店舗単価=" & agArrayTanka_tenpo(xIdx)
			xSql = xSql & " ,店舗金額=" & agArrayKingaku_tenpo(xIdx)							
			xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
			xSql = xSql & " AND 作成日時='"& agstrCreateDateTime &"'"
			xSql = xSql & " AND 企業CD=" & aglngSelectKigyo
			xSql = xSql & " AND 店舗CD='" & agArraytenpocd(xIdx) & "'"
			xSql = xSql & " AND 部門CD='" & agArraybumoncd(xIdx) & "'"			
			xSql = xSql & " AND 企業伝票番号='" & agArraydenpyono(xIdx) & "'"
			xSql = xSql & " AND 行番号=" & agArrayRowNo(xIdx)
			xSql = xSql & " AND 更新ﾌﾗｸﾞ=1"
			
			objConn.execute(xSql)
			'エラーチェック
			If err <> 0 Then
				call asErrorHTML(99,"")
				Exit Function
			End If			
			
		'検索時の件数より大きい時は新規なので登録					
		Else
			xSql = "INSERT INTO WJ_食材別出荷入力 ("
			xSql = xSql & " SESSIONID,作成日時,企業CD,企業名称,店舗CD,店舗名称,部門CD,部門名称"
			xSql = xSql & ",企業伝票番号,行番号,受注数,出荷数量,売上単価,売上金額,店舗単価,店舗金額"
			xSql = xSql & ",納品日"
			xSql = xSql & ",企業食材CD"
			xSql = xSql & ",相場品区分"
			xSql = xSql & ",消費税区分"
			xSql = xSql & ",更新ﾌﾗｸﾞ"
			xSql = xSql & ",元伝票単価"
			xSql = xSql & ",ﾏｽﾀ単価"
			xSql = xSql & ",ﾏｽﾀ店舗単価"
			xSql = xSql & ") "
			'VALUE
			xSql = xSql & " VALUES ("
			xSql = xSql & "'"  & Session.SessionID & "'"				'SESSIONID
			xSql = xSql & ",'" & agstrCreateDateTime & "'"				'作成日時
			xSql = xSql & ","  & Request("hidselKigyo")					'企業CD
			xSql = xSql & ",'" & Request("hidselKigyonm") & "'"			'企業名称
			xSql = xSql & ","  & Ltrim(agArraytenpocd(xIdx))			'店舗CD
			xSql = xSql & ",'" & Ltrim(agArraytenponm(xIdx)) & "'"		'店舗名称
			xSql = xSql & ","  & Ltrim(agArraybumoncd(xIdx))			'部門CD
			If Clng(Ltrim(agArraybumoncd(xIdx)))=0 Then
				xSql = xSql & ",''"		'部門名称
			Else
				xSql = xSql & ",'" & Ltrim(agArraybumonnm(xIdx)) & "'"	'部門名称
			End If
			xSql = xSql & ",0"											'企業伝票番号
			xSql = xSql & ",1"											'行番号
			xSql = xSql & ",0"											'受注数
			xSql = xSql & ","  & Ltrim(agArraySyukkaSu(xIdx))			'出荷数量
			xSql = xSql & ","  & Ltrim(agArrayTanka(xIdx))				'売上単価
			xSql = xSql & ","  & Ltrim(agArrayKingaku(xIdx))			'売上金額
			xSql = xSql & ","  & Ltrim(agArrayTanka_tenpo(xIdx))		'店舗単価
			xSql = xSql & ","  & Ltrim(agArrayKingaku_tenpo(xIdx))		'店舗金額
			xSql = xSql & ",'" & agstrNohinbi & "'"						'納品日
			xSql = xSql & ",'" & aglngShokuzaiCd & "'"					'企業食材CD
			xSql = xSql & ","  & agstrSoubaKbn							'相場品区分
			xSql = xSql & ","  & agstrZeiKbn							'消費税区分
			xSql = xSql & ",1"											'更新ﾌﾗｸﾞ
			xSql = xSql & ","  & agstrMstTanka							'元伝票単価
			xSql = xSql & ","  & Ltrim(aplngArrayMTanka(xIdx))			'ﾏｽﾀ単価
			xSql = xSql & ","  & Ltrim(aplngArrayMTanka_tenpo(xIdx))	'ﾏｽﾀ店舗金額
			xSql = xSql & ")"
					
			objConn.execute xSql
			If err<>0 Then
				Call csOutputLogTxt(Err.Number,"asUpdData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gjf211")
				Call asErrorHTML(99,"")
				Exit Function
			End If
		End If
	Next
	
	afUpdateWkData = True
	
End Function
%>

<%
Function afChkShime
'************************************************************************
'*  関数名      : Function afChkShime()
'*  版数        : 001
'*  機能概要    : 買掛締めチェック
'*  引数        : 無し
'*  戻り値      : True:成功、False:締め済み
'*  備考        :
'*  更新履歴    : 2009/03/21 Ver 001 版数を001とする  by 山村
'*				: 2010/10/18 Rev 10.10.18 買掛締の確認テーブルを『S_買掛締F』から『VJ_買掛締』に変更 by 鈴木
'************************************************************************
	Dim xSql
	Dim xStrDate

	afChkShime = False
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT 買掛締年月日"
	xSql = xSql & "  FROM VJ_買掛締"
	'xSql = xSql & "  FROM S_買掛締F"
	xSql = xSql & " WHERE 企業CD = " & aglngSelectKigyo
	xSql = xSql & "   AND 仕入先CD = " & aglngShiireCd
	xSql = xSql & "   AND 買掛締年月日 >= '" & agstrNohinbi & "'"
	'SQL実行
	If cfGetSearchData(xSql, xStrDate, False) = SQL_SUCCESS Then 
		'検索結果HTML
		Call asErrorHTML(999,xStrDate)
		Exit Function
	End If

	afChkShime = True
	
End Function
%>

<%
Sub asErrorHTML(pErr,pStr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/24 Ver 001 版数を001とする  by 片平
'************************************************************************
Dim xMsg  'エラーメッセージ
Dim xOnload
Dim xIdx
	
	'エラー分別
	Select Case Cint(pErr)
	Case 0
		xMsg = "食材マスタが削除されています。"
	Case 1
		xMsg = "更新対象データがありませんでした"
	Case 99
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	Case 100
		xMsg = "更新が終了しました"		
	Case 999
		If right(pStr,2)="99" Then
			xMsg = "買掛締済みです<BR>" & left(pStr,8) & "末日以前の売上日の入力および修正はできません" 
		Else
			xMsg="買掛締済みです<BR>" & pStr & "以前の売上日の入力および修正はできません"
		End If
	End Select
	
'HTML作成
%>
<body onload="CommandRedrawNone();">
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
			<font color="red"><strong><% = xMsg %><strong></font>
		</td>
	</tr>
	</table>
</body>
</html>
	
<%
End Sub
%>

<%
Sub asEditHTML2()
'************************************************************************
'*  関数名　　: Sub asEditHTML2() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/24 Ver 001 版数を001とする  by 片平
'************************************************************************
Dim apintI
Dim apintCnt

'HTML作成
%>
<body>
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="selKensu" value="1">
	</form>
</body>
</html>
<%
End Sub
%>

