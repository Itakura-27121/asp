<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/haisocommon.asp"-->
<!--#INCLUDE FILE="../../common/dispstatus.asp"-->

<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 食材別出荷入力の明細画面を作成
'*  備考　　　　　:
'*  更新履歴　    : 2009/02/24 Ver 001 版数を001とする  by 片平
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4のみ by 吉村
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
	
//	alert(url);
//	alert(option);
	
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
//		case 998:	//データなし
//			document.frmSyuturyoku.hidPhase.value = "999";
//			document.frmSyuturyoku.hidErrCd.value = "1";
//			break;
		case 999:	//データベースエラー
			frmMeisai.hidPhase.value = "999";
			frmMeisai.submit();
	}
	//frmMeisai.submit();
}




function afSetKeisan(pjIdx){

var jKingaku;
var jKingaku_Tenpo;

var apcurKei	//金額

var apcurTenpoKei	//金額(店舗)

var apcurTaisho	//外税対象金額

var apcurTaisho_tenpo	//外税対象金額(店舗)

var xtable = window.document.getElementById("Meisaitbl");
//行
var xRow_count = xtable.rows.length;

//行が３行以上の場合はデータが２件(新規の列を含む)以上のため[pjIdx]という配列に設定されている
if(Number(xRow_count) > 2){
	frmMeisai.hidSyukkaSu[pjIdx].value=Number(frmMeisai.txtHacchuryo[pjIdx].value)
	frmMeisai.hidTanka[pjIdx].value=Number(frmMeisai.txtTanka[pjIdx].value);
	frmMeisai.hidTanka_tenpo[pjIdx].value=Number(frmMeisai.txtTanka_tenpo[pjIdx].value);
	//明細金額セット					
	
	if (frmMeisai.txtHacchuryo.length>1){

		if(isNaN(frmMeisai.txtHacchuryo[pjIdx].value)){return;}
		jKingaku=Number(frmMeisai.hidIrisu.value)*Number(frmMeisai.txtHacchuryo[pjIdx].value)*Number(frmMeisai.hidTanka[pjIdx].value);
		jKingaku=csRoundNumber(jKingaku,1,1);
		fntKingaku[pjIdx].innerText=jKingaku;
		frmMeisai.hidKingaku[pjIdx].value=jKingaku;

			
		jKingaku_Tenpo=Number(frmMeisai.hidIrisu.value)*Number(frmMeisai.txtHacchuryo[pjIdx].value)*Number(frmMeisai.hidTanka_tenpo[pjIdx].value);
		jKingaku_Tenpo=csRoundNumber(jKingaku_Tenpo,1,1);
		fntKingaku_tenpo[pjIdx].innerText=jKingaku_Tenpo;
		frmMeisai.hidKingaku_tenpo[pjIdx].innerText=jKingaku_Tenpo;
		
		//if (frmMeisai.txtHacchuryo[pjIdx].value==""){
		//	frmMeisai.hidSu_old[pjIdx].value=0;}
		//else{
		//	frmMeisai.hidSu_old[pjIdx].value=frmMeisai.txtHacchuryo[pjIdx].value;}
		//frmMeisai.hidKinkei.value=Number(frmMeisai.hidKinkei.value)-Number(frmMeisai.hidKingaku_old[pjIdx].value)+Number(frmMeisai.hidKingaku[pjIdx].value);
		//frmMeisai.hidKingaku_old[pjIdx].value=frmMeisai.hidKingaku[pjIdx].value;
		
		}
	else{
		jKingaku=Number(frmMeisai.hidIrisu.value)*Number(frmMeisai.txtHacchuryo[pjIdx].value)*Number(frmMeisai.hidTanka[pjIdx].value);
		jKingaku=csRoundNumber(jKingaku,1,1);
		fntKingaku[pjIdx].innerText=jKingaku;
		frmMeisai.hidKingaku[pjIdx].value=jKingaku;

			
		jKingaku_Tenpo=Number(frmMeisai.hidIrisu.value)*Number(frmMeisai.txtHacchuryo[pjIdx].value)*Number(frmMeisai.hidTanka_tenpo[pjIdx].value);
		jKingaku_Tenpo=csRoundNumber(jKingaku_Tenpo,1,1);
		fntKingaku_tenpo[pjIdx].innerText=jKingaku_Tenpo;
		frmMeisai.hidKingaku_tenpo[pjIdx].innerText=jKingaku_Tenpo;
		
		}	
//行が３行以下の場合はデータが１軒のため[pjIdx]という配列に格納されていない為以下の処理を行う。
}else{
	frmMeisai.hidSyukkaSu.value=Number(frmMeisai.txtHacchuryo.value)
	frmMeisai.hidTanka.value=Number(frmMeisai.txtTanka.value);
	frmMeisai.hidTanka_tenpo.value=Number(frmMeisai.txtTanka_tenpo.value);
	//明細金額セット					
	
	if (frmMeisai.txtHacchuryo.length>1){
	
		if(isNaN(frmMeisai.txtHacchuryo.value)){return;}
		jKingaku=Number(frmMeisai.hidIrisu.value)*Number(frmMeisai.txtHacchuryo.value)*Number(frmMeisai.hidTanka.value);
		jKingaku=csRoundNumber(jKingaku,1,1);
		fntKingaku.innerText=jKingaku;
		frmMeisai.hidKingaku.value=jKingaku;

			
		jKingaku_Tenpo=Number(frmMeisai.hidIrisu.value)*Number(frmMeisai.txtHacchuryo.value)*Number(frmMeisai.hidTanka_tenpo.value);
		jKingaku_Tenpo=csRoundNumber(jKingaku_Tenpo,1,1);
		fntKingaku_tenpo.innerText=jKingaku_Tenpo;
		frmMeisai.hidKingaku_tenpo.innerText=jKingaku_Tenpo;
		
		}
	else{
	
		jKingaku=Number(frmMeisai.hidIrisu.value)*Number(frmMeisai.txtHacchuryo.value)*Number(frmMeisai.hidTanka.value);
		jKingaku=csRoundNumber(jKingaku,1,1);
		fntKingaku.innerText=jKingaku;
		frmMeisai.hidKingaku.value=jKingaku;

			
		jKingaku_Tenpo=Number(frmMeisai.hidIrisu.value)*Number(frmMeisai.txtHacchuryo.value)*Number(frmMeisai.hidTanka_tenpo.value);
		jKingaku_Tenpo=csRoundNumber(jKingaku_Tenpo,1,1);
		fntKingaku_tenpo.innerText=jKingaku_Tenpo;
		frmMeisai.hidKingaku_tenpo.innerText=jKingaku_Tenpo;
		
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
	frmMeisai.hidPageHoukou.value=1;
	frmMeisai.hidPhase.value=2;
	frmMeisai.hidRecNum.value=<% = request("selKensu")%> * (xNum - 2);
	frmMeisai.submit();
}
//次(前)ページへ移動
function NextPage(xNum)
{
	//if (ChkKoushin()){
		frmMeisai.hidPageHoukou.value=xNum;
		frmMeisai.hidPhase.value=2;
		frmMeisai.submit();
	//}
}


function csOpenTenpoBumonSubWin(apstrTenpo,apstrKigyo){
	var url	
	var option;

	url = 'tenpo_bumon/kensaku.asp?selTenpo=' + apstrTenpo + '&selKigyo=' + apstrKigyo;	
	option = 'width=520,height=550px,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
	
}


//データ更新開始
function KoushinKaishi()
{
	//ボタン制御
//	document.imgKensaku.disabled=true;
//	document.imgKensaku.src="../images/kensakukaishi_disable.gif";
//	document.imgKoushin.disabled=true;
//	document.imgKoushin.src="../images/koushin_disable.gif";
	//ボタン制御
//	parent.fraCommand.document.imgKensaku.disabled=true;
//	parent.fraCommand.document.imgKensaku.src="../images/kensakukaishi_disable.gif";
//	parent.fraCommand.document.imgKoushin.disabled=true;
//	parent.fraCommand.document.imgKoushin.src="../images/koushin_disable.gif";
	//ワーク更新 → 更新バッチ起動 → 処理結果待ち
//	parent.fraList.document.frmList.hidPhase.value=2;
//	parent.fraList.document.frmList.submit();
		frmMeisai.hidPhase.value=9;
		frmMeisai.submit();
}

//更新前チェック
function ChkKoushin()
{	
var xTankaErrFlg;

	var idx;

	var xtable = window.document.getElementById("Meisaitbl");
	//行
	var xRow_count = xtable.rows.length;

	//行が３行以上の場合はデータが２件(新規の列を含む)以上のため[pjIdx]という配列に設定されている
	if(Number(xRow_count) > 2){

		
		for (idx=0; idx<frmMeisai.txtHacchuryo.length; idx++){

		    //出荷数量チェック
			if (frmMeisai.txtHacchuryo[idx].value == ''){
				alert("出荷数量を入力してください");
				frmMeisai.txtHacchuryo[idx].focus();
				return false;}		
			<% csIsNumeric2 "frmMeisai.txtHacchuryo[idx]","8","1" %>			
			if (frmMeisai.txtHacchuryo[idx].value<0){
				alert("出荷数量はマイナス入力できません");
				frmMeisai.txtHacchuryo[idx].focus();
				return false;}
			//金額桁チェック
			if (frmMeisai.hidKingaku[idx].value > 99999999){
				alert("金額桁数が制限を超えています");
				frmMeisai.txtHacchuryo[idx].focus();
				return false;}	
			
			//単価チェック	
			if (frmMeisai.txtTanka[idx].value == ''){
				alert("単価を入力してください");
				frmMeisai.txtTanka[idx].focus();
				return false;}		
			<% csIsNumeric2 "frmMeisai.txtTanka[idx]","8","1" %>			
			if (frmMeisai.txtTanka[idx].value<0){
				alert("単価はマイナス入力できません");
				frmMeisai.txtTanka[idx].focus();
				return false;}			
				
			//店舗単価チェック
			if (frmMeisai.txtTanka_tenpo[idx].value == ''){
				alert("店舗単価を入力してください");
				frmMeisai.txtTanka_tenpo[idx].focus();
				return false;}		
			<% csIsNumeric2 "frmMeisai.txtTanka_tenpo[idx]","8","1" %>		
			if (frmMeisai.txtTanka_tenpo[idx].value<0){
				alert("店舗単価はマイナス入力できません");
				frmMeisai.txtTanka_tenpo[idx].focus();
				return false;}
			
			
			//相場品区分<>2(相場品)のみ単価値マスタ整合チェック
			if (frmMeisai.hidSoubaKbn.value!=2){
				
				//単価チェック
				xTankaErrFlg=false;
							
				if (Number(frmMeisai.txtTanka[idx].value)==Number(frmMeisai.hidHKtanka.value)){
					xTankaErrFlg=true;
				}
				if (Number(frmMeisai.txtTanka[idx].value)==Number(frmMeisai.hidHStanka.value)){
					xTankaErrFlg=true;
				}
				if (Number(frmMeisai.txtTanka[idx].value)==Number(frmMeisai.hidSHKtanka.value)){
					xTankaErrFlg=true;
				}
				if (Number(frmMeisai.txtTanka[idx].value)==Number(frmMeisai.hidSHStanka.value)){
					xTankaErrFlg=true;
				}
				if (xTankaErrFlg==false){
					alert("マスタに登録されていない単価は入力できません");
					frmMeisai.txtTanka[idx].focus();
					return;
				}
				
				//店舗単価チェック			
				xTankaErrFlg=false;

				if (Number(frmMeisai.txtTanka_tenpo[idx].value)==Number(frmMeisai.hidTKtanka.value)){
					xTankaErrFlg=true;
				}
				if (Number(frmMeisai.txtTanka_tenpo[idx].value)==Number(frmMeisai.hidTStanka.value)){
					xTankaErrFlg=true;
				}
				if (Number(frmMeisai.txtTanka_tenpo[idx].value)==Number(frmMeisai.hidSTKtanka.value)){
					xTankaErrFlg=true;
				}
				if (Number(frmMeisai.txtTanka_tenpo[idx].value)==Number(frmMeisai.hidSTStanka.value)){
					xTankaErrFlg=true;
				}			
				if (xTankaErrFlg==false){
					alert("マスタに登録されていない店舗単価は入力できません");
					frmMeisai.txtTanka_tenpo[idx].focus();
					return;
				}			
				
				
			}				

				
							
		}
	
	}else{

		    //出荷数量チェック
			if (frmMeisai.txtHacchuryo.value == ''){
				alert("出荷数量を入力してください");
				frmMeisai.txtHacchuryo.focus();
				return false;}		
			<% csIsNumeric2 "frmMeisai.txtHacchuryo","7","1" %>			
			if (frmMeisai.txtHacchuryo.value<0){
				alert("出荷数量はマイナス入力できません");
				frmMeisai.txtHacchuryo.focus();
				return false;}
			//金額桁チェック
			if (frmMeisai.hidKingaku.value > 9999999){
				alert("金額桁数が制限を超えています");
				frmMeisai.txtHacchuryo.focus();
				return false;}	
			
			//単価チェック	
			if (frmMeisai.txtTanka.value == ''){
				alert("単価を入力してください");
				frmMeisai.txtTanka.focus();
				return false;}		
			<% csIsNumeric2 "frmMeisai.txtTanka","7","1" %>			
			if (frmMeisai.txtTanka.value<0){
				alert("単価はマイナス入力できません");
				frmMeisai.txtTanka.focus();
				return false;}			
				
			//店舗単価チェック
			if (frmMeisai.txtTanka_tenpo.value == ''){
				alert("店舗単価を入力してください");
				frmMeisai.txtTanka_tenpo.focus();
				return false;}		
			<% csIsNumeric2 "frmMeisai.txtTanka_tenpo","7","1" %>		
			if (frmMeisai.txtTanka_tenpo.value<0){
				alert("店舗単価はマイナス入力できません");
				frmMeisai.txtTanka_tenpo.focus();
				return false;}
				

			//相場品区分<>2(相場品)のみ単価値マスタ整合チェック
			if (frmMeisai.hidSoubaKbn.value!=2){
				
				//単価チェック
				xTankaErrFlg=false;
							
				if (Number(frmMeisai.txtTanka.value)==Number(frmMeisai.hidHKtanka.value)){
					xTankaErrFlg=true;
				}
				if (Number(frmMeisai.txtTanka.value)==Number(frmMeisai.hidHStanka.value)){
					xTankaErrFlg=true;
				}
				if (Number(frmMeisai.txtTanka.value)==Number(frmMeisai.hidSHKtanka.value)){
					xTankaErrFlg=true;
				}
				if (Number(frmMeisai.txtTanka.value)==Number(frmMeisai.hidSHStanka.value)){
					xTankaErrFlg=true;
				}
				if (xTankaErrFlg==false){
					alert("マスタに登録されていない単価は入力できません");
					frmMeisai.txtTanka.focus();
					return;
				}
				
				//店舗単価チェック			
				xTankaErrFlg=false;

				if (Number(frmMeisai.txtTanka_tenpo.value)==Number(frmMeisai.hidTKtanka.value)){
					xTankaErrFlg=true;
				}
				if (Number(frmMeisai.txtTanka_tenpo.value)==Number(frmMeisai.hidTStanka.value)){
					xTankaErrFlg=true;
				}
				if (Number(frmMeisai.txtTanka_tenpo.value)==Number(frmMeisai.hidSTKtanka.value)){
					xTankaErrFlg=true;
				}
				if (Number(frmMeisai.txtTanka_tenpo.value)==Number(frmMeisai.hidSTStanka.value)){
					xTankaErrFlg=true;
				}			
				if (xTankaErrFlg==false){
					alert("マスタに登録されていない店舗単価は入力できません");
					frmMeisai.txtTanka_tenpo.focus();
					return;
				}			
				
				
			}				
				

	}	
	return true;
}


function afEnterMove(pjIdx)
{
	pjIdx = pjIdx +1


	var xtable = window.document.getElementById("Meisaitbl");
	//行
	var xRow_count = xtable.rows.length;

	//行が３行以上の場合はデータが２件(新規の列を含む)以上のため[pjIdx]という配列に設定されている
	if(Number(xRow_count) > 2){


		if (event.keyCode == 13){ //'ENTER'
			
			if(pjIdx < xRow_count-1){
				frmMeisai.txtHacchuryo[pjIdx].focus();
				//frmMeisai.txtHacchuryo[pjIdx].select();				
			}

		}		

//	}else{
//
//		if (event.keyCode == 13){ //'ENTER'
//			frmMeisai.txtHacchuryo.focus();
//		}	
	
	}






}


//-->
</script>

<% call csRoundNumber %>

</HEAD>

<%

Dim agvalTblData_before()		'検索結果データ
Dim agvalTblData()		'検索結果データ
Dim agvalTblCnt			'検索結果データ
Dim agstrSQL			'SQL文
Dim agintI				'ﾙｰﾌﾟｶｳﾝﾀ

Dim agintCnt				'ﾙｰﾌﾟｶｳﾝﾀ

Dim agstrUserId			'ﾕｰｻﾞｰID

Dim aglngSelectKigyo	'選択企業コード

Dim aglngSelectEigyosyo '選択営業所

Dim aglngHaisoG			'配送ﾙｰﾄｸﾞﾙｰﾌﾟCD
Dim aglngHaisoR 		'配送ﾙｰﾄCD

Dim aglngKigyoCd		'引継企業コード
Dim aglngShiireCd		'仕入先コード
Dim aglngShokuzaiCd		'食材コード
Dim agstrNohinbi		'納品日
Dim agintIrisu			'入数
Dim agintID				'ID

Dim aglngKingaku		'金額
Dim agdblRuikeiHacchu	'累計発注量
Dim agdblRuikeiKingaku	'累計金額
Dim agstrMsg			'エラーメッセージ
Dim agintHacchuryo_o	'発注量（旧）
Dim agintHacchuryo_n	'発注量（新）
	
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

Dim agintTsuika				'追加ﾌﾗｸﾞ

Dim agArraytenpocd			'店舗コード(更新用)
Dim agArraytenponm			'店舗名称(更新用)
Dim agArraybumoncd			'部門コード(更新用)
Dim agArraybumonnm			'部門名称(更新用)

Dim agArraydenpyono			'伝票番号(更新用)
Dim agArraySyukkaSu			'出荷数量(更新用)
Dim agArrayKingaku			'出荷金額(更新用)
DIm agArrayRowNo			'行番号(更新用)
Dim agArrayKingaku_tenpo	'出荷数量(更新用)

DIm agArrayTanka			'単価
Dim agArrayTanka_tenpo		'店舗単価


Dim agArrayGoukeiKingaku	'伝票合計金額
Dim agArrayZeiTaisyo		'伝票外税対象金額

Dim agArrayTenpoGoukeiKingaku	'店舗伝票合計金額
Dim agArrayTenpoZeiTaisyo		'店舗伝票外税対象金額

Dim agArrayGoukeiKingaku_old	'伝票合計金額(旧)
Dim agArrayZeiTaisyo_old		'伝票外税対象金額(旧)

Dim agArrayTenpoGoukeiKingaku_old	'店舗伝票合計金額(旧)
Dim agArrayTenpoZeiTaisyo_old		'店舗伝票外税対象金額(旧)

Dim agcurZei			'消費税

Dim agstrDateTime
Dim agstrCreateDateTime

Dim agintDenpyoSeigyoKubun	'伝票制御区分

Dim agRcdNumber			'検索開始レコード位置(IN/OUT)

Dim agstrSoubaKbn '相場品区分

Dim agstrHKtanka
Dim agstrHStanka
Dim agstrSHKtanka
Dim agstrSHStanka
Dim agstrTKtanka
Dim agstrTStanka
Dim agstrSTKtanka
Dim agstrSTStanka



'■定数
'ｽﾃｰﾀｽｳｨﾝﾄﾞｳ更新時間間隔
Const STATUS_UPD_PERSEC = 5


	'メイン
	call Main
'	call csRoundNumber
'	call cfFmtPoint
'	call cfSrchWriteEndLog(false,apWkTime)
	call cfCloseDatabase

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
	
	'セッションチェック
	if not cfSessionChk then exit sub

	'DB接続
	if Not(cfConnectdatabase) then 
		call asErrorHTML(99)
		exit sub
	end if


	'税率ｾｯﾄ
	agcurZei=afGetZei(Format(now,"yyyy/mm/dd"))


	aglngKigyoCd	= Session("Wk_ComCd")			'企業コード
	agstrUserId		= Session("LogonID")			'ﾕｰｻﾞｰID
	aglngShiireCd	= Request("hidShiireCd")		'仕入先コード
	aglngShokuzaiCd = Request("hidShokuzaiCd")		'食材コード
	agstrNohinbi	= Request("hidDate")			'納品日
	agintIrisu		= ccur(Request("hidIrisu"))		'入数
	agintID			= Request("hidID")				'ID
	agstrMsg		= Request("hidMsg")				'エラーメッセージ
	aglngGyoshokuCd	= Request("hidGyoshokuCd")		'業者食材コード
	
	'出荷先企業CDセット
	aglngSelectKigyo = Request("hidselKigyo")	
	
	aglngSelectEigyosyo = Request("hidEigyosyoCd")	
	
	
	aglngHaisoG = Request("hidHaisoG")		'配送ﾙｰﾄｸﾞﾙｰﾌﾟCD
	aglngHaisoR = Request("hidHaisoR")		'配送ﾙｰﾄCD

	agstrSoubaKbn = Request("hidSoubaKbn")	'相場品区分

    agstrHKtanka = Request("hidHKtanka")	'
    agstrHStanka = Request("hidHStanka")	'
    agstrSHKtanka = Request("hidSHKtanka")	'
    agstrSHStanka = Request("hidSHStanka")	'
    agstrTKtanka = Request("hidTKtanka")	'
    agstrTStanka = Request("hidTStanka")	'
    agstrSTKtanka = Request("hidSTKtanka")	'
    agstrSTStanka = Request("hidSTStanka")	'



'	'企業CDセット(仕入先CD)
'	agintKigyoCd = Request("hidKigyoCd")
'	'店舗CDセット(仕入先営業所CD)
'	agintEigyosyoCd = Request("hidEigyosyoCd")
'	'表示件数
'	agintHyoujiKensu = Request("selKensu")
'	'出荷先企業CDセット
'	aglngSelectKigyo = Request("hidselKigyo")
'	'納品日セット
'	agstrDate = Request("hidDate")		
	'aglngShiireCd	= Request("hidEigyosyoCd")		'仕入先コード

	agstrDateTime = Request("hidDateTime")

	select case cint(Request("hidDispPhase"))
	case 0
		agintTsuika=0
	case else
		agintTsuika=1
	end select
	
	apWkTime        = Request("hidWkTime")	
	if apWkTime="" then
		apWkTime=Format(now,"yyyy/mm/dd") & " " & format(now,"hh:nn:ss")
	end if
	call cfSrchWriteLog(false,apWkTime)
	apKamoku        = Request("selKamoku")
	if apKamoku<>"0" then
		apKamokuNm = Request("hidKamokuNM")
	end if
	
	
	
	agintHyojiKensu = request("selKensu")				'1ページの最大表示件数
	aglngRecNum = Request("hidRecNum")					'ページのレコードナンバー


'	aglngKigyoCd = "12345678"
'	aglngShiireCd	= "99999"
	'aglngShokuzaiCd = "1"

	agintIrisu = "1" '入数(金額計算にも使用する)
	
	
'	aglngGyoshokuCd = "test"
'	apKamoku        = "0"


	'ワーク作成日時（検索用キー：初回のワーク作成時以外はPOSTデータから取得）
	'agstrCreateDateTime = Request("hidNowYMDHNS")
	agstrCreateDateTime = Request("hidDateTime")
	If agstrCreateDateTime="" Then
		agstrCreateDateTime = cfSetDatetime()
	End If

	
	if (agstrMsg <> "") then
		call asErrorHTML(99)
		exit sub
	end if
	
	select case cstr(Request("hidPhase"))
	case "0"
		'@@@@@@@@@@@@@@@@@@@@@@ 初回時(検索実行)

		' M_企業仕入先より、伝票制御区分を取得

		If Not(afGetSettei) Then
			
			Exit Sub
		End If
		
'		' WS_食材別出荷入力へのINSERT
'		If Not(afCreateWkData) Then
'			Exit Sub
'		End If

'		' WS_食材別出荷入力のSELECT
'		If Not(afGetWkData) Then
'			Exit Sub
'		End If

	
	
		call afGetWk()


		' WS_食材別出荷入力のSELECT
		If Not(afGetWkData) Then
		
		''データが存在しなくても画面表示させるロジックをここに追加
		
		
			Exit Sub
		End If

			
	case "2" '画面遷移

		agArraytenpocd = Split(Request("hidtenpocd"),",")							'店舗コード(更新用)
		agArraytenponm = Split(Request("hidtenponm"),",")							'店舗名称(更新用)
		agArraybumoncd = Split(Request("hidbumoncd"),",")							'部門コード(更新用)
		agArraybumonnm = Split(Request("hidbumonnm"),",")							'部門名称(更新用)	
		
		agArraydenpyono = Split(Request("hiddenpyono"),",")							'伝票番号(更新用)		
		agArrayRowNo = Split(Request("hidRowCnt"),",")								'行番号(更新用)		
		agArraySyukkaSu = Split(Request("hidSyukkaSu"),",")							'出荷数量(更新用)
		agArrayKingaku = Split(Request("hidKingaku"),",")							'売上金額(更新用)
		agArrayKingaku_tenpo = Split(Request("hidKingaku_tenpo"),",")				'売上金額(更新用)
		agArrayTanka = Split(Request("hidTanka"),",")	
		agArrayTanka_tenpo = Split(Request("hidTanka_tenpo"),",")	
	 
		'伝票合計金額
		agArrayGoukeiKingaku = Split(Request("hidGoukei"),",")	
		'伝票外税対象金額
		agArrayZeiTaisyo = Split(Request("hidTaisyoKingaku"),",")	
		'店舗伝票合計金額
		agArrayTenpoGoukeiKingaku = Split(Request("hidGoukei_tenpo"),",")	
		'店舗伝票外税対象金額
		agArrayTenpoZeiTaisyo = Split(Request("hidTenpoTaisyoKingaku"),",")		 
	
		'伝票合計金額(旧)
		agArrayGoukeiKingaku_old = Split(Request("hidGoukei_old"),",")	
		'伝票外税対象金額(旧)
		agArrayZeiTaisyo_old = Split(Request("hidTaisyoKingaku_old"),",")	
		'店舗伝票合計金額(旧)
		agArrayTenpoGoukeiKingaku_old = Split(Request("hidGoukei_tenpo_old"),",")	
		'店舗伝票外税対象金額(旧)
		agArrayTenpoZeiTaisyo_old = Split(Request("hidTaisyoKingaku_tenpo_old"),",")	


		call afGetWk()

		' WS_食材別出荷入力のUPDATE
		If Not(afUpdateWkData) Then

		End If


		' WS_食材別出荷入力のSELECT
		If Not(afGetWkData) Then
'			Exit Sub
		End If

	case "9"    '登録or更新処理
	
		agArraytenpocd = Split(Request("hidtenpocd"),",")							'店舗コード(更新用)
		agArraytenponm = Split(Request("hidtenponm"),",")							'店舗名称(更新用)
		agArraybumoncd = Split(Request("hidbumoncd"),",")							'部門コード(更新用)
		agArraybumonnm = Split(Request("hidbumonnm"),",")							'部門名称(更新用)			
		agArraydenpyono = Split(Request("hiddenpyono"),",")							'伝票番号(更新用)		
		agArrayRowNo = Split(Request("hidRowCnt"),",")								'行番号(更新用)		
		agArraySyukkaSu = Split(Request("hidSyukkaSu"),",")							'出荷数量(更新用)
		agArrayKingaku = Split(Request("hidKingaku"),",")							'売上金額(更新用)
		agArrayKingaku_tenpo = Split(Request("hidKingaku_tenpo"),",")				'売上金額(更新用)
		agArrayTanka = Split(Request("hidTanka"),",")	
		agArrayTanka_tenpo = Split(Request("hidTanka_tenpo"),",")	
	 
		'伝票合計金額
		agArrayGoukeiKingaku = Split(Request("hidGoukei"),",")	
		'伝票外税対象金額
		agArrayZeiTaisyo = Split(Request("hidTaisyoKingaku"),",")	
		'店舗伝票合計金額
		agArrayTenpoGoukeiKingaku = Split(Request("hidGoukei_tenpo"),",")	
		'店舗伝票外税対象金額
		agArrayTenpoZeiTaisyo = Split(Request("hidTenpoTaisyoKingaku"),",")		 
	
		'伝票合計金額(旧)
		agArrayGoukeiKingaku_old = Split(Request("hidGoukei_old"),",")	
		'伝票外税対象金額(旧)
		agArrayZeiTaisyo_old = Split(Request("hidTaisyoKingaku_old"),",")	
		'店舗伝票合計金額(旧)
		agArrayTenpoGoukeiKingaku_old = Split(Request("hidGoukei_tenpo_old"),",")	
		'店舗伝票外税対象金額(旧)
		agArrayTenpoZeiTaisyo_old = Split(Request("hidTaisyoKingaku_tenpo_old"),",")		
	
	
		' WS_食材別出荷入力、ﾜｰｸﾃｰﾌﾞﾙ作成のUPDATE
		If Not(afUpdateWkData) Then

		End If

		
		'VBExeを開始し
		'登録or更新処理		
		Call asVbExeStart
		call asEditHTML2	
		
	end select

	select case cstr(Request("hidPhase"))
	case "999"  'vb処理失敗
		call asErrorHTML(99)
		exit sub	
	case "1000" 'vb処理成功
		call asErrorHTML(100)
		exit sub		
	end select	


	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９９．HTML文作成
	Select Case cstr(Request("hidPhase"))
	Case 0,1,2	'初回時(検索実行),改ページ時
		Call asEditHTML
	End Select
	
end sub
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
'************************************************************************
Dim xBgColor
Dim xChiku
Dim xButtonBack
Dim xButtonNext
Dim xIdx
Dim xOnload
Dim xTenpoName
dim xlabel_tenpotanka

	select case agstrHyojiResult
	case BUTTON_NONE
	'ボタン無し
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"
	case BUTTON_NEXT
	'次へボタン
		xButtonBack="&nbsp;"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(1);'>"
	case BUTTON_BACK
	'前へボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(2);'>"
		xButtonNext="&nbsp;"
	case BUTTON_BOTH
	'両ボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(2);'>"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(1);'>"
	end select

	xOnload=""

%>
	
<BODY OnLoad="CommandRedrawOK();">
	<table width="850px" border="0" height="100%" align="center">
	
	<tr height="80%"><td>
		<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<div id="Layer_Top" style="position:absolute; width:100%; height:40px; z-index:2;top: 5px;">
		<!--見出し・明細部-->
		<table width="827px"  BORDER="0" CELLSPACING="0" CELLPADDING="0" align="left">
		<tr height="20px"><td align="right">
			<input type="button" value="更新" name="btnKousin" style="HEIGHT: 25px; background:#FF66FF; color:white; font-weight: bold; WIDTH: 150px" onclick="if(ChkKoushin()){CommandRedrawNone();this.disabled=true;KoushinKaishi();}" id="button1" name="button1">
		</td></tr>		
		<tr height="20px"><td>
			<table WIDTH="100%" height="28px" ALIGN="left" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr height="100%" valign="bottom">
				<td NOWRAP align="left" width="150px"></td>
				<td width="100px" align="right"><%=xButtonBack%></td>
				<td NOWRAP align="center" width="300px">
					<table align="center" border="1" cellPadding="0" cellSpacing="0" width="300px">
					<tr><td NOWRAP bgcolor="<% = REFER_TABLE_TITLE %>" height="21px" align="center">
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
					</table></td>
				<td align="left"><%=xButtonNext%></td></tr>
		</table></td></tr>
		<tr height="20px"><td>
			<table ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="1" width="827px"
				   bordercolor		=<% = ORDER_table_BORDERCOLOR %> 
				   bordercolordark	=<% = ORDER_table_BORDERCOLORDARK %> 
				   bordercolorlight	=<% = ORDER_table_BORDERCOLORLIGHT %>>
			<tr bgcolor=<% = REFER_TABLE_TITLE %> height="18px">
				<td width="7%" align="center"><font color="white">店舗ｺｰﾄﾞ</font></td>
				<td width="26%" align="center"><font color="white">店舗名称(部門名)</font></td>
				<td width="15%" align="center" ><font color="white">伝票番号</font></td>
				<td width="7%" align="center"><font color="white">受注数</font></td>
				<td width="7%" align="center"><font color="white">出荷数量</font></td>
				<td width="10%" align="center"><font color="white">単価</font></td>
				<td width="10%" align="center"><font color="white">金額</font></td>
				<td width="10%" align="center"><font color="white">店舗単価</font></td>
				<td width="10%" align="center"><font color="white">店舗金額</font></td>				
			</tr>
			</table>
			</td></tr></table>
		</div>		
		<div id="Layer_Bottom" style="position:absolute; width:100%; height:400px; overflow: auto;z-index:1; top: 55px;">
		<table id="Meisaitbl"  ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="1" width="827px"
			   bordercolor		=<% = ORDER_table_BORDERCOLOR %> 
			   bordercolordark	=<% = ORDER_table_BORDERCOLORDARK %> 
			   bordercolorlight	=<% = ORDER_table_BORDERCOLORLIGHT %>>
<%
		xChiku=0
		for agintI=0 to ubound(agvalTblData,2)
'			if agintI mod 2 = 0 then
'				xBgColor = ORDER_table_FIELD		'偶数行
'			else
'				xBgColor = PURCHASE_table_SYUKKA	'奇数行
'			end if
			
			if clng(xChiku)<>clng(agvalTblData(0,agintI)) then
%>
		<tr height="20px" bgcolor="YELLOW">
			<td width="7%" align="left" colspan="9"><br><br><b>企業名：　<% = agvalTblData(0,agintI) %> &nbsp;&nbsp;<% = agvalTblData(1,agintI) %></b></td></tr>						<!--地区-->
<%	
			end if	
		
		    
		    
			if IsNull(agvalTblData(5,agintI)) or Trim(agvalTblData(5,agintI)) = ""then
				xTenpoName = agvalTblData(3,agintI)
			else
				xTenpoName = agvalTblData(3,agintI) + "(" + agvalTblData(5,agintI) + ")"
			end if
			
			
			
			if agvalTblData(18,agintI) = "0" then
				xlabel_tenpotanka = true
			else
				xlabel_tenpotanka = false
			end if
		
%>
		<tr height="23px" bgcolor=<% = REFER_TABLE_FIELD %>>
			<td width="7%" align="right"><% = agvalTblData(2,agintI) %></td>						<!--店舗CD-->
			<input type="hidden" name="hidtenpocd" value="<% = agvalTblData(2,agintI) %>">
			<td width="26%" align="left"><% = xTenpoName %></td>			<!--店舗名称-->
			<input type="hidden" name="hidtenponm" value="<% = agvalTblData(3,agintI) %>">
			<input type="hidden" name="hidbumoncd" value="<% = agvalTblData(4,agintI) %>">
			<input type="hidden" name="hidbumonnm" value="<% = agvalTblData(5,agintI) %>">
			<td width="15%" align="right"><% = agvalTblData(6,agintI) %></td>						<!--伝票番号-->
			<input type="hidden" name="hiddenpyono" value="<% = agvalTblData(6,agintI) %>">
			<td width="7%" align="right"><% = agvalTblData(8,agintI) %></td>			<!--受注数-->			
			<td width="7%" align="right"><input name="txtHacchuryo" style="text-align:right;WIDTH: 100%" maxlength="8" value="<% = afSetNull(agvalTblData(9,agintI),1) %>" onblur="afSetKeisan(<%=agintI%>);" onkeydown="afEnterMove(<%=agintI%>);"></td>			<!--発注済量-->	
																			   <input type="hidden" name="hidSyukkaSu" value="<% = afSetNull(agvalTblData(9,agintI),1) %>">
			<td width="10%" align="right"><input name="txtTanka" style="text-align:right;WIDTH: 100%" maxlength="8" value="<% = afSetNull(agvalTblData(10,agintI),1) %>" onblur="afSetKeisan(<%=agintI%>);"></td>			<!--単価-->	
																    <input type="hidden" name="hidTanka" value="<% = afSetNull(agvalTblData(10,agintI),1) %>">
			<td width="10%" align="right">&nbsp;
				<font id="fntKingaku"><% =  agvalTblData(11,agintI)%></font>
				<input type="hidden" name="hidKingaku" value="<% = agvalTblData(11,agintI)%>"><!--金額-->
				<input type="hidden" name="hidEigyosyoCd_1" value=<%= agvalTblData(2,agintI) %>>	<!--店舗CD-->
				<input type="hidden" name="hidBumonCd" value=<%= agvalTblData(4,agintI) %>>	<!--部門CD-->
				<input type="hidden" name="hidKingaku_old" value="<% = agvalTblData(11,agintI)%>"><!--金額-->
				<input type="hidden" name="hidSu_old" value="<% = agvalTblData(8,agintI)%>"><!--金額-->
			
			</td>
		
<%
		if xlabel_tenpotanka then
%>			
			<td width="10%" align="right"><input name="txtTanka_tenpo" style="text-align:right;WIDTH: 100%" maxlength="8" value="<% = afSetNull(agvalTblData(12,agintI),1) %>" onblur="afSetKeisan(<%=agintI%>);"></td>			<!--単価-->	
<%
		else
%>
			<td width="10%" align="right"><input name="txtTanka_tenpo" style="text-align:right;WIDTH: 100%" maxlength="8" value="<% = afSetNull(agvalTblData(12,agintI),1) %>" onblur="afSetKeisan(<%=agintI%>);"></td>			<!--単価-->	
<%
		end if
%>	

																					 <input type="hidden" name="hidTanka_tenpo" value="<% = afSetNull(agvalTblData(12,agintI),1) %>">
			<td width="10%" align="right">&nbsp;
				<font id="fntKingaku_tenpo"><% =  agvalTblData(13,agintI)%></font>
				<input type="hidden" name="hidKingaku_tenpo" value="<% = agvalTblData(13,agintI)%>"><!--金額-->
				<input type="hidden" name="hidEigyosyoCd_2" value=<%= agvalTblData(2,agintI) %>>	<!--店舗CD-->
				<input type="hidden" name="hidBumonCd" value=<%= agvalTblData(4,agintI) %>>	<!--部門CD-->
				<input type="hidden" name="hidKingaku_old_tenpo" value="<% = agvalTblData(13,agintI)%>"><!--金額-->
				<input type="hidden" name="hidSu_old_tenpo" value="<% = agvalTblData(8,agintI)%>"><!--金額-->
								
			</td>
		</tr>
					<input type="hidden" name="hidRowCnt" value="<%=agvalTblData(7,agintI)%>">
					<input type="hidden" name="hidDenpyoType" value="<%= agvalTblData(13,agintI) %>">		
					<input type="hidden" name="hidFckbn" value="<%= agvalTblData(18,agintI) %>">			
<%
			xChiku=agvalTblData(0,agintI)
		next
%>




		
	</table>
	
	
	</div>
	<div id="divBango"></div>
	<input type="hidden" name="hidSelectTenpoCd" value="">
	
	<input type="hidden" name="hidKensu_old" value="<%=agintI%>">	
	<input type="hidden" name="hidKensu" value="<%=agintI%>">	
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="hidRecNum" value="<%=aglngRecNum%>">
	<input type="hidden" name="hidPageHoukou" value="0">
	<input type="hidden" name="hidWkTime" value="<% = apWkTime %>">
	<input type="hidden" name="selKamoku" value="<%=Request("selKamoku")%>">		<!--科目CD-->
	<input type="hidden" name="selKensu" value="<%=Request("selKensu")%>">			<!--表示件数-->
	<input type="hidden" name="radSort" value="<%=Request("radSort")%>">			<!--表示順-->
	<input type="hidden" name="hidUserId" value="<% = agstrUserId %>">				<!--ﾕｰｻﾞｰID-->
	<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">			<!--企業CD-->
	<input type="hidden" name="hidShiireCd" value="<% = aglngShiireCd %>">			<!--仕入先CD-->
	<input type="hidden" name="hidShokuzaiCd" value="<% = aglngShokuzaiCd %>">		<!--企業食材CD-->
	<input type="hidden" name="hidNohinbi" value="<% = agstrNohinbi %>">			<!--納品日-->
	<input type="hidden" name="hidIrisu"	 value="<% = agintIrisu %>">			<!--入数-->
	<input type="hidden" name="hidSuKei"  value="0">						<!--頁方向-->
	<input type="hidden" name="hidKinkei" value="0">
								
	<input type="hidden" name="hidselKigyo" value="<%=aglngSelectKigyo%>">
	<input type="hidden" name="hidselKigyonm" value="<%=agvalTblData(1,0)%>">
	
	<input type="hidden" name="hidDate" value="<%= agstrNohinbi %>">			<!--納品日-->
	<input type="hidden" name="hidHaisoG" value="<%= aglngHaisoG %>">
	<input type="hidden" name="hidHaisoR" value="<%= aglngHaisoR %>">
	<input type="hidden" name="hidEigyosyoCd" value="<%= aglngSelectEigyosyo %>">
	<input type="hidden" name="hidZei" value="<%=agcurZei%>">
	
	<input type="hidden" name="hidDateTime" value="<%=agstrCreateDateTime%>">
	<input type="hidden" name="hidSoubaKbn" value ="<% = agvalTblData(16,0) %>">	
	
	<input type="hidden" name="hidHKtanka" value ="<% = agstrHKtanka %>">		
	<input type="hidden" name="hidHStanka" value ="<% = agstrHStanka %>">	
	<input type="hidden" name="hidSHKtanka" value ="<% = agstrSHKtanka %>">	
	<input type="hidden" name="hidSHStanka" value ="<% = agstrSHStanka %>">	
	<input type="hidden" name="hidTKtanka" value ="<% = agstrTKtanka %>">	
	<input type="hidden" name="hidTStanka" value ="<% = agstrTStanka %>">		
	<input type="hidden" name="hidSTKtanka" value ="<% = agstrSTKtanka %>">		
	<input type="hidden" name="hidSTStanka" value ="<% = agstrSTStanka %>">		
	
	</td></tr>
	<tr height="20px"><td>	
	<table width="827px"  BORDER="0" CELLSPACING="0" CELLPADDING="0" align="left">
	<tr height="20px"><td align="right">
		<input type="button" name="btnAdd" value="店舗追加" onclick="asWindowClose();csOpenTenpoBumonSubWin('frmMeisai.hidSelectTenpoCd',Number(frmMeisai.hidselKigyo.value));">
	</td></tr>	
	</table>
	</td></tr>
	</table></center>	
	
	</form>
</BODY>
</HTML>
		

<% call cfChgNumToStr %>	
<%
end sub
%>


<%
sub afGetWk()
'************************************************************************
'*  関数名　　: sub afGetdata()
'*  版数　　　: 001
'*  機能概要　: 企業食材マスタよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2009/02/24 Ver 001 版数を001とする  by 片平
'************************************************************************
Dim xSql
Dim xRow  
    
	xSql = "select  TBL_入出荷予定伝票.企業CD ,TBL_入出荷予定伝票.企業略称,TBL_入出荷予定伝票.店舗CD,TBL_入出荷予定伝票.店舗名称,M_部門.部門CD,M_部門.部門名称,TBL_入出荷予定伝票.発注数量,TBL_入出荷予定伝票.出荷数量,TBL_入出荷予定伝票.仕入単価,TBL_入出荷予定伝票.仕入金額,TBL_入出荷予定伝票.企業伝票番号,TBL_入出荷予定伝票.業者食材CD,TBL_入出荷予定伝票.FC区分,TBL_入出荷予定伝票.伝票制御区分,TBL_入出荷予定伝票.行番号,TBL_入出荷予定伝票.伝票合計金額,TBL_入出荷予定伝票.伝票外税対象金額,TBL_入出荷予定伝票.店舗伝票合計金額,TBL_入出荷予定伝票.店舗伝票外税対象金額,TBL_入出荷予定伝票.店舗仕入単価,TBL_入出荷予定伝票.店舗仕入金額,TBL_入出荷予定伝票.相場品区分,TBL_入出荷予定伝票.消費税区分 "
	xSql = xSql & ",TBL_入出荷予定伝票.本部旧売価,TBL_入出荷予定伝票.本部新売価,TBL_入出荷予定伝票.新本部旧売価,TBL_入出荷予定伝票.新本部新売価,TBL_入出荷予定伝票.店舗旧売価,TBL_入出荷予定伝票.店舗新売価,TBL_入出荷予定伝票.新店舗旧売価,TBL_入出荷予定伝票.新店舗新売価"
	
	xSql = xSql & " FROM (SELECT S_入出荷予定伝票HF.企業CD ,M_企業.企業略称,S_入出荷予定伝票HF.店舗CD,M_店舗.店舗名称,S_入出荷予定伝票MF.発注数量,S_入出荷予定伝票MF.出荷数量,S_入出荷予定伝票MF.仕入単価,S_入出荷予定伝票MF.仕入金額,S_入出荷予定伝票HF.企業伝票番号,S_入出荷予定伝票MF.業者食材CD,S_入出荷予定伝票HF.部門CD,M_店舗.FC区分,M_企業仕入先.伝票制御区分,S_入出荷予定伝票MF.行番号,S_入出荷予定伝票HF.伝票合計金額,S_入出荷予定伝票HF.伝票外税対象金額,S_入出荷予定伝票HF.店舗伝票合計金額,S_入出荷予定伝票HF.店舗伝票外税対象金額,S_入出荷予定伝票MF.店舗仕入単価,S_入出荷予定伝票MF.店舗仕入金額,VM_企業店舗食材.相場品区分"
	
	xSql = xSql & ",CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrNohinbi & "'THEN M_企業仕入先.消費税区分 ELSE VM_企業店舗食材.新消費税区分 END AS 消費税区分,"
	xSql = xSql & "VM_企業店舗食材.本部旧売価,VM_企業店舗食材.本部新売価,VM_企業店舗食材.新本部旧売価,VM_企業店舗食材.新本部新売価,VM_企業店舗食材.店舗旧売価,VM_企業店舗食材.店舗新売価,VM_企業店舗食材.新店舗旧売価,VM_企業店舗食材.新店舗新売価"
	
	
	xSql = xSql & "  FROM S_入出荷予定伝票HF,M_企業,M_店舗,M_部門,S_入出荷予定伝票MF,M_企業仕入先,VM_企業店舗食材 "
	xSql = xSql & " WHERE S_入出荷予定伝票HF.企業CD = '" & aglngSelectKigyo & "'" 
	xSql = xSql & " AND S_入出荷予定伝票HF.仕入日 = '" & agstrNohinbi & "'"
	'営業所が選択時のみ条件に加える
	if aglngSelectEigyosyo = "0" then
	else
	    if aglngSelectEigyosyo = "" then
	    else
			xSql = xSql & " AND S_入出荷予定伝票HF.仕入先営業所CD = '" & aglngSelectEigyosyo & "'"
	    end if
	end if 
'	xSql = xSql & " AND S_入出荷予定伝票HF.出荷確定フラグ = '0'" 	
	xSql = xSql & " AND S_入出荷予定伝票HF.企業CD = M_企業.企業CD"
	xSql = xSql & " AND S_入出荷予定伝票HF.企業CD = M_店舗.企業CD"
	xSql = xSql & " AND S_入出荷予定伝票HF.店舗CD = M_店舗.店舗CD"	
	xSql = xSql & " AND S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票MF.企業CD AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号 AND S_入出荷予定伝票MF.業者食材CD = '" & aglngShokuzaiCd & "'" 
	xSql = xSql & " AND S_入出荷予定伝票HF.企業CD = M_企業仕入先.企業CD AND S_入出荷予定伝票HF.仕入先CD = M_企業仕入先.仕入先CD  AND S_入出荷予定伝票MF.企業CD = VM_企業店舗食材.企業CD AND S_入出荷予定伝票MF.業者食材CD = VM_企業店舗食材.業者食材CD and S_入出荷予定伝票MF.企業食材CD = VM_企業店舗食材.企業食材CD and M_店舗.店舗CD = VM_企業店舗食材.店舗CD"
	xSql = xSql & " group by S_入出荷予定伝票HF.企業CD,M_企業.企業略称,S_入出荷予定伝票HF.店舗CD,M_店舗.店舗名称,S_入出荷予定伝票MF.発注数量,S_入出荷予定伝票MF.出荷数量,S_入出荷予定伝票MF.仕入単価,S_入出荷予定伝票MF.仕入金額,S_入出荷予定伝票HF.企業伝票番号,S_入出荷予定伝票MF.業者食材CD,S_入出荷予定伝票HF.部門CD,M_店舗.FC区分,M_企業仕入先.伝票制御区分,S_入出荷予定伝票MF.行番号,S_入出荷予定伝票HF.伝票合計金額,S_入出荷予定伝票HF.伝票外税対象金額,S_入出荷予定伝票HF.店舗伝票合計金額,S_入出荷予定伝票HF.店舗伝票外税対象金額,S_入出荷予定伝票MF.店舗仕入単価,S_入出荷予定伝票MF.店舗仕入金額,VM_企業店舗食材.相場品区分"
	
	xSql = xSql & ",CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrNohinbi & "'THEN M_企業仕入先.消費税区分 ELSE VM_企業店舗食材.新消費税区分 END,"
	xSql = xSql & "VM_企業店舗食材.本部旧売価,VM_企業店舗食材.本部新売価,VM_企業店舗食材.新本部旧売価,VM_企業店舗食材.新本部新売価,VM_企業店舗食材.店舗旧売価,VM_企業店舗食材.店舗新売価,VM_企業店舗食材.新店舗旧売価,VM_企業店舗食材.新店舗新売価"
		
	
	xSql = xSql & ") as TBL_入出荷予定伝票 "
	xSql = xSql & "       left join M_部門 on TBL_入出荷予定伝票.企業CD = M_部門.企業CD AND TBL_入出荷予定伝票.店舗CD = M_部門.店舗CD AND TBL_入出荷予定伝票.部門CD = M_部門.部門CD "
	xSql = xSql & " order by TBL_入出荷予定伝票.企業CD ,TBL_入出荷予定伝票.店舗CD ,TBL_入出荷予定伝票.企業伝票番号 "

	agstrHyojiResult = cfMkSearchTbl(xSql,"0",aglngRecCnt,aglngRecNum,aglngRecCnt,agvalTblData_before,false)
	select case agstrHyojiResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'検索データ無し
		call asErrorHTML(0)
		exit sub
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit sub
	end select		
	



	'検索ボタンを押下時にワークデータを作成
	if cstr(Request("hidPhase")) = "0" then
	
		'入出荷更新
		for xRow=0 to aglngRecCnt-1		
		
			if xRow = 0 then

				agstrHKtanka = agvalTblData_before(23,0)
				agstrHStanka = agvalTblData_before(24,0)
				agstrSHKtanka = agvalTblData_before(25,0)
				agstrSHStanka = agvalTblData_before(26,0)
				agstrTKtanka = agvalTblData_before(27,0)
				agstrTStanka = agvalTblData_before(28,0)
				agstrSTKtanka = agvalTblData_before(29,0)
				agstrSTStanka = agvalTblData_before(30,0)
			end if		
		
		
			'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@ INSERT対象
			xSql = "INSERT INTO WS_食材別出荷入力 ("
			xSql = xSql & "SESSIONID,作成日時,企業CD,企業名称,店舗CD,店舗名称"
		    if 	Isnull(agvalTblData_before(4,xRow)) then
		    else
				xSql = xSql & ",部門CD,部門名称"
		    end if
			xSql = xSql & ",企業伝票番号,行番号,受注数,出荷数量,売上単価,売上金額,店舗単価,店舗金額"
			xSql = xSql & ",納品日"
			xSql = xSql & ",企業食材CD"
			xSql = xSql & ",相場品区分"
			xSql = xSql & ",消費税区分"				
			xSql = xSql & ") "
			
			'VALUE
			xSql = xSql & " VALUES ("
			xSql = xSql & "'" & Session.SessionID & "'"
			xSql = xSql & ",'" & agstrCreateDateTime & "'"
			xSql = xSql & ",'" & agvalTblData_before(0,xRow) & "'"
			xSql = xSql & ",'" & agvalTblData_before(1,xRow) & "'"
			xSql = xSql & ",'" & agvalTblData_before(2,xRow) & "'"
			xSql = xSql & ",'" & agvalTblData_before(3,xRow) & "'"
		    if 	Isnull(agvalTblData_before(4,xRow))  then
		    else
				xSql = xSql & ",'" & agvalTblData_before(4,xRow) & "'"
				xSql = xSql & ",'" & agvalTblData_before(5,xRow) & "'"
		    end if	

			xSql = xSql & ",'" & agvalTblData_before(10,xRow) & "'"
			xSql = xSql & ",'" & agvalTblData_before(14,xRow) & "'"			
			xSql = xSql & ",'" & agvalTblData_before(6,xRow) & "'"
			xSql = xSql & ",'" & agvalTblData_before(7,xRow) & "'"
			xSql = xSql & ",'" & agvalTblData_before(8,xRow) & "'"
			xSql = xSql & ",'" & agvalTblData_before(9,xRow) & "'"
			xSql = xSql & ",'" & agvalTblData_before(19,xRow) & "'"
			xSql = xSql & ",'" & agvalTblData_before(20,xRow) & "'"
			xSql = xSql & ",'" & agstrNohinbi & "'"		
			xSql = xSql & ",'" & aglngShokuzaiCd & "'"	
			xSql = xSql & ",'" & agvalTblData_before(21,xRow) & "'"
			xSql = xSql & ",'" & agvalTblData_before(22,xRow) & "'"	
			xSql = xSql & ")"		
				
			objConn.execute xSql,"1"
			if err<>0 then
				call asErrorHTML(99)
				exit sub
			end if
			
		
		next	


	end if


end sub
%>


<%
Sub asErrorHTML(pErr)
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

	if cint(pErr)<>99 then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apWkTime)
		end if
	end if
	
	'エラー分別
	select case cint(pErr)
	case 0
		xMsg = "データがありませんでした"
	case 1
		xMsg = "更新対象データがありませんでした"
	case 2
		xMsg = "発注データを確かに更新しました"
		'xOnload="alert('更新されました');"
	case 3
		xMsg = "他ユーザからの更新がありました。検索からやり直してください"
	case 4
		xMsg = "以下の店舗は締時間を過ぎている為、更新できませんでした"
	case 99
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	case 100
		xMsg = "更新が終了しました"		
	end select
	
	'HTML作成
%>
<body onload="CommandRedrawNone();">

	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
			<font color="red"><strong><% = xMsg %><strong></font></td></tr>
<%
	if cint(pErr)=4 then
%>	
	<tr align="center">
		<td nowrap align="center">
		<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="20px">
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="230px" nowrap align=left>
				<font color="white">店舗名</font></td>
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="70px" nowrap align=left>
				<font color="white">締時間</font></td></tr>
<%'結果データ表示
		for xIdx=0 to ubound(agstrHyojiTbl,2)%>
		<tr height="20px">
			<td bgcolor="<% = ORDER_TABLE_FIELD %>" NOWRAP>
				<% = cfSetSpace(agstrHyojiTbl(1,xIdx)) %></td>
			<td bgcolor="<% = ORDER_TABLE_FIELD %>" NOWRAP>
				<% = cfSetSpace(agstrHyojiTbl(2,xIdx)) %></td></tr>
<%
		next
%>
		</table></td></tr>
<%
	end if
%>
	</table>
	
</body>
</html>
	
<%
end sub
%>


<%
Sub asMsgHTML(apstrMsg1,apstrMsg2)
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/24 Ver 001 版数を001とする  by 片平
'************************************************************************

	'HTML作成
	%>
	<BODY onload="CommandRedrawNone();">
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red">
				<strong><%=apstrMsg1%><BR><%=apstrMsg2%>
				</strong>
				</font>
			</center>
			</td>
		</tr>
	</table>
	</CENTER>
	</BODY>
	</HTML>
	<%
end sub
%>

<%
Function afSetNull(ByVal aplngNum, ByVal apintFlg)
'************************************************************************
'*  関数名　　: function afSetNull()
'*  版数　　　: 001
'*  機能概要　: 0の場合にNULLに変換。
'*  引数　　　: ByVal aplngNum 比較文字列
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2009/02/24 Ver 001 版数を001とする  by 片平
'************************************************************************
	
	if (cstr(aplngNum) = "0") then
		if (cstr(apintFlg) = "") then
			afSetNull = ""
		else
			afSetNull = "　"
		end if
	else
		afSetNull = aplngNum
	end if

End function

%>


<%
function afGetZei(pDate) 
'************************************************************************
'*  関数名　　: cfGetZei
'*  版数　　　: 001
'*  機能概要　: 消費税率の取得
'*  引数　　　: apstrDate:日付 (yyyy/mm/dd)
'*  戻り値　　: 消費税率, SQL_NG:失敗, SQL_DATA_NONE:ｺﾝﾄﾛｰﾙM未設定 
'*  備考　　　:
'*  更新履歴　: 2009/02/24 Ver 001 版数を001とする  by 片平
'************************************************************************
Dim xTemp()
Dim xCnt

	on error resume next
	
    xStr = "SELECT 新消費税開始日,新消費税率,旧消費税率 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID=1"
	select case cfMkArraySearchData(xStr,xCnt,xTemp,false)
	case SQL_SUCCESS
		if xTemp(0,0) > pDate then
			afGetZei=xTemp(2,0)
		else
			afGetZei=xTemp(1,0)
		end if
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afGetZei(headder.asp)" & Err.Description & "【SQL】" & xStr, "Error", "gjf060")
		afGetZei=SQL_NG
	case else
		afGetZei=SQL_DATA_NONE
	end select
    	
end function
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
'************************************************************************
	Dim strExe
	
	'gjp210.exe に渡すパラメータ作成
	strExe = "gjp210.exe"
	strExe = strExe & " " & Session("wk_ComCD")			'ﾛｸﾞｲﾝ仕入先CD
	strExe = strExe & ", " & Request("hidEigyosyoCd")	'仕入先営業所CD(選択)	
	strExe = strExe & ", " & Session.SessionID			'ｾｯｼｮﾝID
	strExe = strExe & ", " & agstrDateTime				'作成日時	
	strExe = strExe & ", " & Session("PROCID")			'ﾌﾟﾛｸﾞﾗﾑID
	strExe = strExe & ", " & agstrUserID				'ﾕｰｻﾞｰID
	strExe = strExe & ", " & ASPIT_TYPE					'接続DB(1)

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
Function afGetSettei
'************************************************************************
'*  関数名      : Function afGetSettei()
'*  版数        : 001
'*  機能概要    : M_企業仕入先より、伝票制御区分を取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2009/02/24 Ver 001 版数を001とする  by 片平
'************************************************************************
Dim xSql			'SQL文
Dim xResult
	
	afGetSettei = False
	
	'SQL文
	xSql = "SELECT 伝票制御区分 FROM M_企業仕入先"
	xSql = xSql & " WHERE 企業CD=" & aglngSelectKigyo & " AND 仕入先CD=" & Session("wk_ComCD")
	
	Select Case cfGetSearchData(xSql,xResult,False)
	Case SQL_NG
	'エラー時の処理
		Response.Write vbCRLF & "<!--" & xSql & "-->"
		Call asDisplayMsg(1001)
		Exit Function
	Case SQL_DATA_NONE
	'データ無し処理⇒規定値使用
		agintDenpyoSeigyoKubun = 0
	Case SQL_SUCCESS
		agintDenpyoSeigyoKubun = CInt(xResult)
	End Select
	
	afGetSettei = True
	
End Function

%>

<%
Function afGetWkData
'************************************************************************
'*  関数名      : Function afGetWkData()
'*  版数        : 001
'*  機能概要    : ワークテーブルWS_食材別出荷入力のデータ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2009/02/24 Ver 001 版数を001とする  by 片平
'************************************************************************
Dim xSql			'SQL文
Dim xPageHoukou		'ページ遷移方向
	
	afGetWkData = False
	
	'Erase agvalTblData			'表示配列クリア	
	
	'ページ遷移方向
	xPageHoukou = Request("hidKensakuHoukou")
	If xPageHoukou = "" Then
		xPageHoukou = 0	'初回
	End If
	'検索開始レコード位置設定
	agRcdNumber = Request("hidRcdNumber")

	agintHyojiKensu = request("selKensu")				'1ページの最大表示件数
	aglngRecNum = Request("hidRecNum")					'ページのレコードナンバー


	
	'SQL文
	xSql = "SELECT "
	xSql = xSql & "WS_食材別出荷入力.企業CD,WS_食材別出荷入力.企業名称,WS_食材別出荷入力.店舗CD,WS_食材別出荷入力.店舗名称,WS_食材別出荷入力.部門CD,WS_食材別出荷入力.部門名称,WS_食材別出荷入力.企業伝票番号,WS_食材別出荷入力.行番号,WS_食材別出荷入力.受注数,WS_食材別出荷入力.出荷数量,WS_食材別出荷入力.売上単価,WS_食材別出荷入力.売上金額,WS_食材別出荷入力.店舗単価,WS_食材別出荷入力.店舗金額"
	xSql = xSql & ",WS_食材別出荷入力.納品日"
	xSql = xSql & ",WS_食材別出荷入力.企業食材CD"
	xSql = xSql & ",WS_食材別出荷入力.相場品区分"
	xSql = xSql & ",WS_食材別出荷入力.消費税区分"
	xSql = xSql & ",M_店舗.FC区分"	
	xSql = xSql & " FROM WS_食材別出荷入力,M_店舗"
	xSql = xSql & " "
	xSql = xSql & "WHERE WS_食材別出荷入力.SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND WS_食材別出荷入力.作成日時='" & agstrCreateDateTime & "'"
	xSql = xSql & " AND WS_食材別出荷入力.企業CD=M_店舗.企業CD"
	xSql = xSql & " AND WS_食材別出荷入力.店舗CD=M_店舗.店舗CD"	
	
	'検索実行
	agstrHyojiResult = cfMkSearchTbl(xSql,Request("hidPageHoukou"),agintHyojiKensu,aglngRecNum,aglngRecCnt,agvalTblData,false)
	select case agstrHyojiResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'検索データ無し
'		call asErrorHTML(0)
		exit Function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit Function
	end select	
	
	afGetWkData = True
	
End Function
%>


<%
Function afUpdateWkData
'************************************************************************
'*  関数名      : Function afUpdateWkData()
'*  版数        : 001
'*  機能概要    : ワークテーブルWS_食材別出荷入力のデータ更新
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2009/02/24 Ver 001 版数を001とする  by 片平
'************************************************************************
Dim xSql			'SQL文
Dim xIdx			'一時INDEX
	
	afUpdateWkData = False
	
On Error Resume Next
	
	For xIdx=0 To CInt(Request("hidKensu"))-1

		'検索時の件数より少さい時は更新			
		if xIdx < CInt(Request("hidKensu_old")) then

			xSql = "UPDATE WS_食材別出荷入力"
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
			
			objConn.execute(xSql)
			'エラーチェック
			If err <> 0 Then
				call asErrorHTML(99)
				Exit Function
			End If			
			
		'検索時の件数より大きい時は新規なので登録					
		else
			
			
			xSql = "INSERT INTO WS_食材別出荷入力 ("
			xSql = xSql & "SESSIONID,作成日時,企業CD,企業名称,店舗CD,店舗名称,部門CD,部門名称"
			xSql = xSql & ",企業伝票番号,行番号,受注数,出荷数量,売上単価,売上金額,店舗単価,店舗金額"
			xSql = xSql & ",納品日"
			xSql = xSql & ",企業食材CD"
			xSql = xSql & ",相場品区分"
			xSql = xSql & ",消費税区分"				
			xSql = xSql & ") "
				
			'VALUE
			xSql = xSql & " VALUES ("
			xSql = xSql & "'" & Session.SessionID & "'"
			xSql = xSql & ",'" & agstrCreateDateTime & "'"
			xSql = xSql & ",'" & Request("hidselKigyo")	 & "'"			'企業CD
			xSql = xSql & ",'" & Request("hidselKigyonm") & "'"			'企業名称
			xSql = xSql & ",'" & Ltrim(agArraytenpocd(xIdx)) & "'"				'店舗CD
			xSql = xSql & ",'" & Ltrim(agArraytenponm(xIdx)) & "'"				'店舗名称
			xSql = xSql & ",'" & Ltrim(agArraybumoncd(xIdx)) & "'"				'部門CD
			xSql = xSql & ",'" & Ltrim(agArraybumonnm(xIdx)) & "'"				'部門名称
			xSql = xSql & ",'0'"										
			xSql = xSql & ",'1'"			
			xSql = xSql & ",'0'"
			xSql = xSql & ",'" & Ltrim(agArraySyukkaSu(xIdx)) & "'"
			xSql = xSql & ",'" & Ltrim(agArrayTanka_tenpo(xIdx)) & "'"
			xSql = xSql & ",'" & Ltrim(agArrayKingaku(xIdx)) & "'"
			xSql = xSql & ",'" & Ltrim(agArrayTanka_tenpo(xIdx)) & "'"
			xSql = xSql & ",'" & Ltrim(agArrayKingaku_tenpo(xIdx)) & "'"
			xSql = xSql & ",'" & agstrNohinbi & "'"		
			xSql = xSql & ",'" & aglngShokuzaiCd & "'"	
			xSql = xSql & ",'0'"
			xSql = xSql & ",'0'"	
			xSql = xSql & ")"		
					
			objConn.execute xSql,"1"
			if err<>0 then
		'			Call cfCloseDatabase	
				'Call csOutputLogTxt(Err.Number,"asUpdData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gjf170")
		'		objConn.RollbackTrans
				call asErrorHTML(99)
				exit Function
			else
				'Call csInsLog(1,xSql,xCnt,Err.number,Err.description,False)
		'		objConn.CommitTrans
			end if
			
		end if

	Next
	
	afUpdateWkData = True
	
End Function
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
end sub
%>

