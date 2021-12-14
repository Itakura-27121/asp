<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2001/02/06 Ver 001 版数を001とする  by 林田
'*              : 2005/08/18 Rev5.8.18 単価適用区分追加対応 by 安倍
'*              : 2010/12/17 Rev 10.12.17 食材承認一覧のバグ対応 by 土井
'*              : 2011/01/06 Rev 11.1.6 業者取扱開始日/終了日の追加 企業食材CD=""時の対応 by 神田
'*              : 2012/04/13 Rev 12.4.13 商品情報取得部にASPIT使用期間を考慮、商品情報取得部SQLバグ修正 by 酒匂
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************

	Dim agintRcdNum					'レコードナンバー
	Dim aglngTotalData				'検索データ総数
	Dim agstrTblData()				'検索結果データ
	Dim agblnResultFlg				'検索結果フラグ
	Dim agintHyoujiKensu			'検索結果の1ページ表示件数
	Dim agintKensakuHoukou			'検索方向
	Dim aglngKigyo					'企業コード
	Dim agstrFrom					'日付FROM
	Dim agstrTo						'日付To
	Dim agstrYuzaID					'ユーザID
	Dim agintPhase					'フェーズ
	Dim aglngSyokuzaiCd				'食材コード
	Dim agstrSql					'SQL文字列
	Dim agstrMsg					'メッセージ
	Dim agstrColor					'明細色
	Dim agstrSiireCd				'仕入先CD(NOSELECTもあり)
	Dim agstrSearchTime				'検索ボタン押下時間

'' add-sta 2009/10/30 by Y.Ikematsu
	Dim agintSafeofFoodUseKbn       '食の安全サービス使用区分
	Dim aphidflgSecretHin			'品質非公開ﾌﾗｸﾞ
	Dim aphidflgSecretKak			'価格非公開ﾌﾗｸﾞ
'' add-end 2009/10/30 by Y.Ikematsu
	
	Const COL_TOUROKUDATE = 0		'登録日付
	Const COL_SYUUSEIDATE = 1		'修正日付
	Const COL_HANEIDATE = 2			'反映日付
	Const COL_GYOSYANAME = 3		'仕入先略称
	Const COL_K_SYOKUZAICD = 4		'企業食材CD
	Const COL_K_SYOKUZAINM = 5		'企業食材名称(M_企業食材)
	Const COL_GK_SYOKUZAINM = 6		'企業食材名称(M_業者食材)
	Const COL_KIKAKUNM = 7			'規格
	Const COL_G_NEWTANKADATE = 8	'業者新単価開始日
	Const COL_G_H_TANKA = 9			'業者本部単価
	Const COL_G_T_TANKA = 10		'業者店舗単価
	Const COL_G_NH_TANKA = 11		'業者本部新単価
	Const COL_G_NT_TANKA = 12		'業者店舗新単価
	Const COL_K_NEWTANKADATE = 13	'新単価開始日
	Const COL_K_H_TANKA = 14		'本部単価
	Const COL_K_T_TANKA = 15		'店舗単価
	Const COL_K_NH_TANKA = 16		'本部新単価
	Const COL_K_NT_TANKA = 17		'店舗新単価
	Const COL_GYOSYACD = 18			'業者CD
	Const COL_G_SYOKUZAICD = 19		'業者食材CD
	Const COL_SYOKUZAIID = 20		'食材ID
	Const COL_TORIKAISIDATE = 21	'取扱開始日
	Const COL_TORIENDDATE = 22		'取扱終了日
	Const COL_G_DAIBUNRUICD = 23	'大分類CD(M_業者食材)
	Const COL_G_DAIBUNRUINM = 24	'大分類名称(M_業者食材)
	Const COL_G_CHUBUNRUICD = 25	'中分類CD(M_業者食材)
	Const COL_G_CHUBUNRUINM = 26	'中分類名称(M_業者食材)
	Const COL_K_DAIBUNRUICD = 27	'大分類CD(M_企業食材)
	Const COL_K_DAIBUNRUINM = 28	'大分類名称(M_企業食材)
	Const COL_K_CHUBUNRUICD = 29	'中分類CD(M_企業食材)
	Const COL_K_CHUBUNRUINM = 30	'中分類名称(M_企業食材)
	Const COL_SOUBAKBN = 31			'相場品区分
	Const COL_G_SOUBAHINKBN = 32	'業者相場品区分
	Const COL_SYOKUTIKBN = 33		'諸口区分
	Const COL_SOUBASIYOUKBN = 34	'相場品使用区分
	Const COL_K_TANKACD = 35		'単価単位CD
	Const COL_K_TANKANM = 36		'単価単位名称
	Const COL_G_TANKACD = 37		'業者単価単位CD
	Const COL_G_TANKANM = 38		'業者単価単位名称
	Const COL_KIGYOUPDFLG = 39      '企業更新ﾌﾗｸﾞ
	Const COL_ININFLG = 40          '委任ﾌﾗｸﾞ
	Const COL_CHK = 41				'モードチェック用
	Const COL_TIKUTANKA = 42		'食材地区単価
	Const COL_TENPOTANKA = 43		'食材店舗単価
'' add-sta 2005/08/18 by H.Abe 
	Const COL_G_T_TANKA_KBN = 44	'業者店舗旧単価適用区分
	Const COL_G_NT_TANKA_KBN = 45	'業者店舗新単価適用区分
	Const COL_K_T_TANKA_KBN = 46	'店舗旧単価適用区分
	Const COL_K_NT_TANKA_KBN = 47	'店舗新単価適用区分
'' add-end 2005/08/18 by H.Abe 
'' add-sta 2009/10/30 by Y.Ikematsu
	Const COL_INFO_DISP_FLG = 48    '商品情報ボタン表示フラグ(関連付けマスタ業者CD)
	Const COL_MAKER_CD = 49         'メーカコード
	Const COL_MAKER_PRIVATECD = 50  'メーカプライベートコード
	Const COL_COMITEM_CD = 51       '共通商品コード
	Const COL_ITF_CD = 52       'ITFコード
	Const COL_FDBFLG = 53       'FDBフラグ
	Const COL_OWNREGISTFLG = 54 '自社登録フラグ
'' add-end 2009/10/30 by Y.Ikematsu
'' add-sta 2011/01/06 by Y.Kanda
	Const P_CON_G_TORIKAISIDATE = 55	'業者取扱開始日
	Const P_CON_G_TORIENDDATE = 56		'業者取扱終了日
'' add-end 2011/01/06 by Y.Kanda
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//更新ボタン押下時のメッセージ
function afUpdateMsg(aplngRowCnt)
{
	var aplngIdx;
	var apintFlg;
	var aplngRowCnt;
	

	apintFlg = 0;
	//if (aplngRowCnt==1){
	//	if (document.frmKousin.elements["chkSentaku"].checked==true){
	//		apintFlg = ++apintFlg;
	//	}
	//}else{		
		for (var i = 0;i<aplngRowCnt;i++){
			if (document.frmKousin.elements["chkSentaku"+i].checked==true){
				apintFlg = ++apintFlg;
			}
		}
	//}	

	//チェックされていたら更新する
	if (apintFlg!=0){
		if (confirm("更新しますか？")==false){
			ajDisable(false);
			return false;
		}
	}else{
		alert("明細を選択してください");
		ajDisable(false);
		return false;
	}

	frmKousin.hidUpFlg.value=2;
	frmKousin.hidKeusu.value=aplngRowCnt;
	frmKousin.submit();		
	return true;
}
function ajImgDisable(){
	parent.fraCommand.imgZenKensaku.setAttribute("disabled", true);
	parent.fraCommand.imgZenKensaku.src = "images/zenkenkensaku_disable.gif";
	parent.fraCommand.imgSinkiKensaku.setAttribute("disabled", true);
	parent.fraCommand.imgSinkiKensaku.src = "images/shinkibunkensaku_disable.gif";
	parent.fraCommand.imgKousinKensaku.setAttribute("disabled", true);
	parent.fraCommand.imgKousinKensaku.src = "images/koushinbunkensaku_disable.gif";
	parent.fraCommand.imgMiKousinKensaku.setAttribute("disabled", true);
	parent.fraCommand.imgMiKousinKensaku.src = "images/misyoribun_disable.gif";
	parent.fraCommand.imgIkkatsuSyonin.setAttribute("disabled", true);
	parent.fraCommand.imgIkkatsuSyonin.src = "../images/ikkatusyonin_disable.gif";
}
//更新処理失敗時、入力画面の変更処理
function afRedraw_fraUpdate()
{
	parent.fraUpdate.location.href="../null.asp";
}

//*********検索実行後のコマンド画面の変更処理(検索データ有り)*************
function CommandRedrawOK()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
}

//*********検索実行後のコマンド画面の変更処理(検索データ無し)*************
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=2";
}

var SubWin

//ウインドウを開く・データセット
function asOpenWin(apstrMoji1,apstrMoji2,apstrMoji3,apstrMoji4,apstrMoji5,apstrMoji6)
{
    SubWin = window.open("../gmf430/default.asp?hdnKigyoCD=" + apstrMoji1 +
    "&hdnSyokuzaiCD=" + apstrMoji2 +
    "&hdnSiiresakiCD=" + apstrMoji3 +
    "&hdnGyosyaSyokuzaiCD=" + apstrMoji4 +
    "&hdnID=" + apstrMoji5 + 
    "&hdnTankaFlg=" + apstrMoji6  
    ,"SubWin2"
    ,",width=789,height=545,toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=yes");
}

//ウインドウを閉じる
function asWindowChk()
{
	if (SubWin==null){
		return true;
	}
	if (SubWin.closed){
		return true;
	}else{
		SubWin.close();
	}
}

//全行チェック
function afSentakuChecked(apFlg,apRecCnt)
{
	var apIdx = 0;
	while (apIdx <= apRecCnt){
		if(parent.fraMeisai.document.frmKousin.elements["chkSentaku" + apIdx].disabled != true){
			parent.fraMeisai.document.frmKousin.elements["chkSentaku" + apIdx].checked = apFlg;
		}	
		apIdx++;
	}
	return true;
}

// 表示ページ選択セレクトボックス変更イベントハンドラ
function afMovePage(apHyoujiKensu,apintPage)
{
	ajDisable(true);
	document.frmKousin.hidKensakuHoukou.value = 1;
	document.frmKousin.hidRcdNumber.value = apHyoujiKensu * (apintPage - 2);
	document.frmKousin.submit();
}


// add-sta 2009/10/30 by Y.Ikematsu
//詳細画面ｳｲﾝﾄﾞｳを開く
var apDetWin;
function asDetWindowOpen(xGyosyaCd,xMakerCD,xMakerPriCd,xComItemCd,xITFCd, xFdbFlg, xOwnRegistFlg, hidflgSecretHin, hidflgSecretKak)
{
var url;
var option;
var xPrm;
var xNewGyosyaCd;

	asDetWindowChk();

	//FDB商品のときは0,それ以外のときは登録業者CDを業者CDに渡す
	if (xFdbFlg=='1'){
		xNewGyosyaCd = 0;
	}else{
		xNewGyosyaCd = xGyosyaCd;
	}
	
	// 常に閲覧モードでOPEN
	xPrm ="GyosyaCd=" + xNewGyosyaCd + "&HyojiFlg=2" + "&MakerCd=" + xMakerCD;
	xPrm = xPrm + "&MakerPrvCd=" + xMakerPriCd + "&CmGoodsCd=" + xComItemCd + "&hidITFCode=" + xITFCd;
	xPrm = xPrm + "&OwnRegistFlg=" + xOwnRegistFlg + "&hidflgSecretHin=" + hidflgSecretHin + "&hidflgSecretKak=" + hidflgSecretKak;
	url = '../../../Safetyfood/fm/fmf020/default.asp?' + xPrm;

	option = 'width=1010,height=650,' ;
	option = option + 'status=yes, toolbar=no, location=no, menubar=no, scrollbars=yes, resizable=yes';
	
	apDetWin = window.open(url,'DetWin',option)
}

//商品情報画面ｳｲﾝﾄﾞｳを閉じる
function asDetWindowChk()
{
	if (apDetWin==null){
		return true;	}
	if (apDetWin.closed){
		return true;
	}else{
		apDetWin.close();}
}
// add-end 2009/10/30 by Y.Ikematsu

-->
</script>
<%
	'メイン
	call asMain
	
sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'変数にセット
	call asDataSet
	
	if Request("hidIkkatu") = "1" then '一括承認ボタン押下時 
		agstrYuzaID = Session("LogonID") 'ユーザID
		aglngKigyo = Session("wk_ComCD") '企業コード
		call asKoushinHTML()
		exit sub
	end if

	select case Request("hidUpFlg")
	'前／次ページボタン押下時（更新あり）	
	case "1"
		call asKoushinHTML()
		call asMeisaiHTML

	'更新ボタン押下時
	case "2"
		call asKoushinHTML()

	'初期表示、前／次ページボタン押下時（更新なし）	
	case else
		'明細表示
		call asMeisaiHTML	
	end select
End sub
%>

<%
Sub asDataSet()
'************************************************************************
'*  関数名　　: Sub asDataSet() 
'*  版数　　　: 001
'*  機能概要　: 変数に項目の値をセットする
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/25 Ver 001 版数を001とする  by 林田
'*             2001/04/25 Ver 002 前画面より仕入先CDを取得　by 林田
'*            : 2009/10/30 Rev 9.11.4 食の安心情報サービス使用区分取得 by 池松
'************************************************************************
	'変数にセット
	
	'表示件数
	if Request("selHyoujiKensuList") <> "" then
		agintHyoujiKensu = Request("selHyoujiKensuList")
	else
		agintHyoujiKensu = Request("hidHyoujiKensu")
	end if
	
	'トータルデータ
	aglngTotalData	 = Request("hidTotalData")	

	'ユーザID
	agstrYuzaID = Session("LogonID")

	'企業コード
	aglngKigyo = Session("wk_ComCD")
	

	'検索方向
	if Request("hidKensakuHoukou") = ""  then
		agintKensakuHoukou = 0
	else
		agintKensakuHoukou = Request("hidKensakuHoukou")
	end if

	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")

	'フェーズ
	agintPhase = Request("hidPhase")

	'日付
	if Request("hidFrom") = "" then
		agstrFrom   = Request("TaishoFrom_Year") _
						   & "/" & Right("00" & Request("TaishoFrom_Month"),2) _
						   & "/" & Right("00" & Request("TaishoFrom_Day"),2)
	else
		agstrFrom   = Request("hidFrom")
	end if

	if Request("hidTo") = "" then
		agstrTo   = Request("TaishoTo_Year") _
						   & "/" & Right("00" & Request("TaishoTo_Month"),2) _
						   & "/" & Right("00" & Request("TaishoTo_Day"),2)
	else
		agstrTo   = Request("hidTo")
	end if
	
'検索時間追加 2002/03/20 by yamamura ---s

	'検索ボタンを押下した時間
	if Request("hidSearchTime")="" then
		agstrSearchTime = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	else
		agstrSearchTime = Request("hidSearchTime")
	end if
	
'検索時間追加 2002/03/20 by yamamura ---e

	
	'仕入先CD
	agstrSiireCd = Request("selShiiresaki")

'add-sta 2009/10/30 by Y.Ikematsu
    ' 食の安心情報サービス使用区分設定
    afGetSafeofFoodServiseUseKbn()
'add-end 2009/10/30 by Y.Ikematsu

End sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 002
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田
'*            : 2001/04/25 Ver 002 仕入先CDも検索条件に追加　by 林田
'*            : 2001/10/04 Ver 003 画面表示項目追加　by 山村
'*            : 2009/11/02 Rev 9.11.4 画面表示項目追加(商品情報) by 池松
'*            : 2010/12/17 Rev 10.12.17  食材承認一覧のバグ対応 by 土井
'*　　　　　　: 2011/01/06 Rev 11.1.6 業者取扱開始日/終了日の追加 企業食材CD=""時の対応 by 神田
'*　　　　　　: 2012/04/13 Rev 12.4.13 ASPIT使用期間の考慮、商品情報取得部SQLバグ修正 by 酒匂
'************************************************************************
	Dim apstrSql 
	Dim apstrWhere

'SQL変更 2002/03/22 by yamamura ------ s
	'SQL作成
	apstrSql = " SELECT"
	apstrSql = apstrSql & " WK_業者ﾃﾞｰﾀ取得.登録日付"
	apstrSql = apstrSql & ",WK_業者ﾃﾞｰﾀ取得.修正日付"
	apstrSql = apstrSql & ",WK_業者ﾃﾞｰﾀ取得.企業反映日付"
	apstrSql = apstrSql & ",WK_業者ﾃﾞｰﾀ取得.仕入先略称"
	apstrSql = apstrSql & ",CASE"
	apstrSql = apstrSql & "	WHEN M_企業食材.企業食材CD Is Null THEN"
	apstrSql = apstrSql & "		 WK_業者ﾃﾞｰﾀ取得.企業食材CD"
	apstrSql = apstrSql & "	ELSE M_企業食材.企業食材CD"
	apstrSql = apstrSql & " END"
	apstrSql = apstrSql & ",M_企業食材.企業食材名称"
	apstrSql = apstrSql & ",WK_業者ﾃﾞｰﾀ取得.企業食材名称"
	apstrSql = apstrSql & ",WK_業者ﾃﾞｰﾀ取得.規格"
	apstrSql = apstrSql & ",WK_業者ﾃﾞｰﾀ取得.業者新単価開始日"
	apstrSql = apstrSql & ",WK_業者ﾃﾞｰﾀ取得.業者本部旧売価"
	apstrSql = apstrSql & ",WK_業者ﾃﾞｰﾀ取得.業者店舗旧売価"
	apstrSql = apstrSql & ",WK_業者ﾃﾞｰﾀ取得.業者本部新売価"
	apstrSql = apstrSql & ",WK_業者ﾃﾞｰﾀ取得.業者店舗新売価"
	apstrSql = apstrSql & ",WK_業者ﾃﾞｰﾀ取得.新単価開始日"
	apstrSql = apstrSql & ",WK_業者ﾃﾞｰﾀ取得.本部旧売価"
	apstrSql = apstrSql & ",WK_業者ﾃﾞｰﾀ取得.店舗旧売価"
	apstrSql = apstrSql & ",WK_業者ﾃﾞｰﾀ取得.本部新売価"
	apstrSql = apstrSql & ",WK_業者ﾃﾞｰﾀ取得.店舗新売価"
	apstrSql = apstrSql & ",WK_業者ﾃﾞｰﾀ取得.業者CD"
	apstrSql = apstrSql & ",WK_業者ﾃﾞｰﾀ取得.業者食材CD"
	apstrSql = apstrSql & ",WK_業者ﾃﾞｰﾀ取得.食材ID" 

'項目追加による追加 2001/10/04 by yamamura ----s				
	apstrSql = apstrSql & ",WK_業者ﾃﾞｰﾀ取得.取扱開始日"
	apstrSql = apstrSql & ",WK_業者ﾃﾞｰﾀ取得.取扱終了日"
	apstrSql = apstrSql & ",WK_業者ﾃﾞｰﾀ取得.大分類CD"
	apstrSql = apstrSql & ",業者大分類.大分類名称 "
	apstrSql = apstrSql & ",WK_業者ﾃﾞｰﾀ取得.中分類CD"
	apstrSql = apstrSql & ",業者中分類.中分類名称"
	apstrSql = apstrSql & ",M_企業食材.大分類CD"
	apstrSql = apstrSql & ",企業大分類.大分類名称 "
	apstrSql = apstrSql & ",M_企業食材.中分類CD"
	apstrSql = apstrSql & ",企業中分類.中分類名称"
	apstrSql = apstrSql & ",相場品区分"
	apstrSql = apstrSql & ",業者相場品区分"
	apstrSql = apstrSql & ",諸口区分"
	apstrSql = apstrSql & ",相場品使用区分"
	apstrSql = apstrSql & ",単価単位"
	apstrSql = apstrSql & ",単位名称"
	apstrSql = apstrSql & ",業者単価単位"
	apstrSql = apstrSql & ",業者単位名称" 
	apstrSql = apstrSql & ",企業更新ﾌﾗｸﾞ"
'項目追加による追加 2001/10/04 by yamamura ----e				
'◎◎◎◎◎◎◎◎◎◎◎◎◎◎◎◎02/06/24 みやぎ
	apstrSql = apstrSql & ",業者委任ﾌﾗｸﾞ "
	apstrSql = apstrSql & ",CASE WHEN 新規食材.企業食材CD IS NULL THEN "
	apstrSql = apstrSql & " CASE WHEN 地区食材.企業食材CD IS NULL THEN "
	apstrSql = apstrSql & " 店舗食材.企業食材CD ELSE "
	apstrSql = apstrSql & " 地区食材.企業食材CD END ELSE "
	apstrSql = apstrSql & " 新規食材.企業食材CD END "
	apstrSql = apstrSql & ",地区食材.企業CD"
	apstrSql = apstrSql & ",店舗食材.企業CD" 
'◎◎◎◎◎◎◎◎◎◎◎◎◎◎◎◎◎◎◎◎◎◎◎
'' add-sta 2005/08/18 by H.Abe
	apstrSql = apstrSql & ", 業者店舗旧単価適用区分"
	apstrSql = apstrSql & ", 業者店舗新単価適用区分"
	apstrSql = apstrSql & ", 店舗旧単価適用区分 "
	apstrSql = apstrSql & ", 店舗新単価適用区分 "
'' add-end 2005/08/18 by H.Abe

'' add-sta 2009/11/02 by Y.Ikematsu
	'edit-Sta Rev 12.4.13 by 酒匂 SQLバグ対応
'---- 業者コード(ﾃﾞｰﾀ有無判定用)  ----
'	apstrSql = apstrSql & ",CASE WHEN 商品関連_企業.企業CD IS NULL THEN "
'	apstrSql = apstrSql & " CASE WHEN 商品関連.業者CD IS NULL THEN "
'	apstrSql = apstrSql & " 商品基本NOTIN企業CD.業者CD ELSE "
'	apstrSql = apstrSql & " 商品基本.業者CD END ELSE "
'	apstrSql = apstrSql & " 商品基本_企業.企業CD END "
	apstrSql = apstrSql & ",CASE WHEN 商品基本_企業.企業CD IS NULL THEN "
	apstrSql = apstrSql & " CASE WHEN 商品基本_企業_自社以外.業者CD IS NULL THEN "
	apstrSql = apstrSql & " CASE WHEN 商品基本_企業_自社以外NOTIN企業CD.業者CD IS NULL THEN "
	apstrSql = apstrSql & " CASE WHEN 商品基本.業者CD IS NULL THEN "
	apstrSql = apstrSql & " 商品基本NOTIN企業CD.業者CD ELSE "
	apstrSql = apstrSql & " 商品基本.業者CD END ELSE "
	apstrSql = apstrSql & " 商品基本_企業_自社以外NOTIN企業CD.業者CD END ELSE "
	apstrSql = apstrSql & " 商品基本_企業_自社以外.業者CD END ELSE "
	apstrSql = apstrSql & " 商品基本_企業.企業CD END "
'---- メーカーコード ----
'	apstrSql = apstrSql & ",CASE WHEN 商品関連_企業.業者CD IS NULL THEN "
'	apstrSql = apstrSql & " CASE WHEN 商品関連.業者CD IS NULL THEN "
'	apstrSql = apstrSql & " 商品関連NOTIN企業CD.メーカーコード ELSE "
'	apstrSql = apstrSql & " 商品関連.メーカーコード END ELSE "
'	apstrSql = apstrSql & " 商品関連_企業.メーカーコード END "
	apstrSql = apstrSql & ",CASE WHEN 商品基本_企業.企業CD IS NULL THEN "
	apstrSql = apstrSql & " CASE WHEN 商品基本_企業_自社以外.業者CD IS NULL THEN "
	apstrSql = apstrSql & " CASE WHEN 商品基本_企業_自社以外NOTIN企業CD.業者CD IS NULL THEN "
	apstrSql = apstrSql & " CASE WHEN 商品基本.業者CD IS NULL THEN "
	apstrSql = apstrSql & " 商品基本NOTIN企業CD.メーカーコード ELSE "
	apstrSql = apstrSql & " 商品基本.メーカーコード END ELSE "
	apstrSql = apstrSql & " 商品基本_企業_自社以外NOTIN企業CD.メーカーコード END ELSE "
	apstrSql = apstrSql & " 商品基本_企業_自社以外.メーカーコード END ELSE "
	apstrSql = apstrSql & " 商品基本_企業.メーカーコード END "	
'---- メーカープライベートコード ----
'	apstrSql = apstrSql & ",CASE WHEN 商品関連_企業.業者CD IS NULL THEN "
'	apstrSql = apstrSql & " CASE WHEN 商品関連.業者CD IS NULL THEN "
'	apstrSql = apstrSql & " 商品関連NOTIN企業CD.メーカープライベートコード ELSE "
'	apstrSql = apstrSql & " 商品関連.メーカープライベートコード END ELSE "
'	apstrSql = apstrSql & " 商品関連_企業.メーカープライベートコード END "
	apstrSql = apstrSql & ",CASE WHEN 商品基本_企業.企業CD IS NULL THEN "
	apstrSql = apstrSql & " CASE WHEN 商品基本_企業_自社以外.業者CD IS NULL THEN "
	apstrSql = apstrSql & " CASE WHEN 商品基本_企業_自社以外NOTIN企業CD.業者CD IS NULL THEN "
	apstrSql = apstrSql & " CASE WHEN 商品基本.業者CD IS NULL THEN "
	apstrSql = apstrSql & " 商品基本NOTIN企業CD.メーカープライベートコード ELSE "
	apstrSql = apstrSql & " 商品基本.メーカープライベートコード END ELSE "
	apstrSql = apstrSql & " 商品基本_企業_自社以外NOTIN企業CD.メーカープライベートコード END ELSE "
	apstrSql = apstrSql & " 商品基本_企業_自社以外.メーカープライベートコード END ELSE "
	apstrSql = apstrSql & " 商品基本_企業.メーカープライベートコード END "		
'---- 共通商品コード ----
'	apstrSql = apstrSql & ",CASE WHEN 商品関連_企業.業者CD IS NULL THEN "
'	apstrSql = apstrSql & " CASE WHEN 商品関連.業者CD IS NULL THEN "
'	apstrSql = apstrSql & " 商品関連NOTIN企業CD.共通商品コード ELSE "
'	apstrSql = apstrSql & " 商品関連.共通商品コード END ELSE "
'	apstrSql = apstrSql & " 商品関連_企業.共通商品コード END "
	apstrSql = apstrSql & ",CASE WHEN 商品基本_企業.企業CD IS NULL THEN "
	apstrSql = apstrSql & " CASE WHEN 商品基本_企業_自社以外.業者CD IS NULL THEN "
	apstrSql = apstrSql & " CASE WHEN 商品基本_企業_自社以外NOTIN企業CD.業者CD IS NULL THEN "
	apstrSql = apstrSql & " CASE WHEN 商品基本.業者CD IS NULL THEN "
	apstrSql = apstrSql & " 商品基本NOTIN企業CD.共通商品コード ELSE "
	apstrSql = apstrSql & " 商品基本.共通商品コード END ELSE "
	apstrSql = apstrSql & " 商品基本_企業_自社以外NOTIN企業CD.共通商品コード END ELSE "
	apstrSql = apstrSql & " 商品基本_企業_自社以外.共通商品コード END ELSE "
	apstrSql = apstrSql & " 商品基本_企業.共通商品コード END "		
'---- ITFコード ----
'	apstrSql = apstrSql & ",CASE WHEN 商品関連_企業.業者CD IS NULL THEN "
'	apstrSql = apstrSql & " CASE WHEN 商品関連.業者CD IS NULL THEN "
'	apstrSql = apstrSql & " 商品関連NOTIN企業CD.ITFコード ELSE "
'	apstrSql = apstrSql & " 商品関連.ITFコード END ELSE "
'	apstrSql = apstrSql & " 商品関連_企業.ITFコード END "
	apstrSql = apstrSql & ",CASE WHEN 商品基本_企業.企業CD IS NULL THEN "
	apstrSql = apstrSql & " CASE WHEN 商品基本_企業_自社以外.業者CD IS NULL THEN "
	apstrSql = apstrSql & " CASE WHEN 商品基本_企業_自社以外NOTIN企業CD.業者CD IS NULL THEN "
	apstrSql = apstrSql & " CASE WHEN 商品基本.業者CD IS NULL THEN "
	apstrSql = apstrSql & " 商品関連NOTIN企業CD.ITFコード ELSE "
	apstrSql = apstrSql & " 商品関連.ITFコード END ELSE "
	apstrSql = apstrSql & " 商品関連_企業_自社以外NOTIN企業CD.ITFコード END ELSE "
	apstrSql = apstrSql & " 商品関連_企業_自社以外.ITFコード END ELSE "
	apstrSql = apstrSql & " 商品関連_企業.ITFコード END "		
'---- FDBDLG ----
'	apstrSql = apstrSql & ",CASE WHEN 商品関連_企業.業者CD IS NULL THEN "
'	apstrSql = apstrSql & " CASE WHEN 商品関連.業者CD IS NULL THEN "
'	apstrSql = apstrSql & " 商品関連NOTIN企業CD.FDBFLG ELSE "
'	apstrSql = apstrSql & " 商品関連.FDBFLG END ELSE "
'	apstrSql = apstrSql & " 商品関連_企業.FDBFLG END "
	apstrSql = apstrSql & ",CASE WHEN 商品基本_企業.企業CD IS NULL THEN "
	apstrSql = apstrSql & " CASE WHEN 商品基本_企業_自社以外.業者CD IS NULL THEN "
	apstrSql = apstrSql & " CASE WHEN 商品基本_企業_自社以外NOTIN企業CD.業者CD IS NULL THEN "
	apstrSql = apstrSql & " CASE WHEN 商品基本.業者CD IS NULL THEN "
	apstrSql = apstrSql & " 商品関連NOTIN企業CD.FDBFLG ELSE "
	apstrSql = apstrSql & " 商品関連.FDBFLG END ELSE "
	apstrSql = apstrSql & " 商品関連_企業_自社以外NOTIN企業CD.FDBFLG END ELSE "
	apstrSql = apstrSql & " 商品関連_企業_自社以外.FDBFLG END ELSE "
	apstrSql = apstrSql & " 商品関連_企業.FDBFLG END "	
'---- 自社登録フラグ ----
'	apstrSql = apstrSql & ",CASE WHEN 商品関連_企業.業者CD IS NULL THEN "
'	apstrSql = apstrSql & " CASE WHEN 商品関連.業者CD IS NULL THEN "
'	apstrSql = apstrSql & " 0 ELSE "
'	apstrSql = apstrSql & " 0 END ELSE "
'	apstrSql = apstrSql & " 1 END "
	apstrSql = apstrSql & ",CASE WHEN 商品基本_企業.企業CD IS NOT NULL THEN 1 ELSE 0 END "
	'edit-Sta Rev 12.4.13 by 酒匂 SQLバグ対応
'' add-end 2009/11/02 by Y.Ikematsu
'add-sta 2011/01/05 by Kanda
	apstrSql = apstrSql & ",WK_業者ﾃﾞｰﾀ取得.業者取扱開始日"
	apstrSql = apstrSql & ",WK_業者ﾃﾞｰﾀ取得.業者取扱終了日"
'add-end 2011/01/05 by Kanda

'項目追加による追加 2002/02/05 by yamamura ----s				
	apstrSql = apstrSql & " FROM"
	apstrSql = apstrSql & " (SELECT"
	apstrSql = apstrSql & " M_業者企業食材.登録日付"
	apstrSql = apstrSql & ",M_業者企業食材.修正日付"
	apstrSql = apstrSql & ",M_業者企業食材.企業反映日付"
	apstrSql = apstrSql & ",VM_企業仕入先.仕入先略称"
	apstrSql = apstrSql & ",M_業者企業食材.企業食材CD,M_業者企業食材.企業食材名称"
	apstrSql = apstrSql & ",M_業者企業食材.規格"
	apstrSql = apstrSql & ",M_業者企業食材.業者新単価開始日"
	apstrSql = apstrSql & ",M_業者企業食材.業者本部旧売価,M_業者企業食材.業者本部新売価"
	apstrSql = apstrSql & ",M_業者企業食材.業者店舗旧売価,M_業者企業食材.業者店舗新売価"
	apstrSql = apstrSql & ",M_業者企業食材.新単価開始日"
	apstrSql = apstrSql & ",M_業者企業食材.本部旧売価,M_業者企業食材.本部新売価"
	apstrSql = apstrSql & ",M_業者企業食材.店舗旧売価,M_業者企業食材.店舗新売価"
	apstrSql = apstrSql & ",M_業者企業食材.業者CD"
	apstrSql = apstrSql & ",M_業者企業食材.業者食材CD"
	apstrSql = apstrSql & ",M_業者企業食材.企業CD"
	apstrSql = apstrSql & ",M_業者企業食材.食材ID"
	apstrSql = apstrSql & ",M_業者企業食材.取扱開始日"
	apstrSql = apstrSql & ",M_業者企業食材.取扱終了日"
	apstrSql = apstrSql & ",M_業者企業食材.大分類CD"
	apstrSql = apstrSql & ",M_業者企業食材.中分類CD"
	apstrSql = apstrSql & ",M_業者企業食材.相場品区分"
	apstrSql = apstrSql & ",M_業者企業食材.業者相場品区分"
	apstrSql = apstrSql & ",M_業者企業食材.諸口区分"
	apstrSql = apstrSql & ",VM_企業仕入先.相場品使用区分"
	apstrSql = apstrSql & ",業者単位.単位名称 AS 業者単位名称"
	apstrSql = apstrSql & ",企業単位.単位名称"
	apstrSql = apstrSql & ",M_業者企業食材.業者単価単位"
	apstrSql = apstrSql & ",M_業者企業食材.単価単位"
	apstrSql = apstrSql & ",M_業者企業食材.企業更新ﾌﾗｸﾞ"
	apstrSql = apstrSql & ",VM_企業仕入先.業者委任ﾌﾗｸﾞ"
'' add-sta 2005/08/18 by H.Abe
	apstrSql = apstrSql & ", M_業者企業食材.業者店舗旧単価適用区分 "
	apstrSql = apstrSql & ", M_業者企業食材.業者店舗新単価適用区分 "
	apstrSql = apstrSql & ", M_業者企業食材.店舗旧単価適用区分 "
	apstrSql = apstrSql & ", M_業者企業食材.店舗新単価適用区分 "
'' add-end 2005/08/18 by H.Abe
'add-sta 2011/01/05 by Kanda
	apstrSql = apstrSql & ",M_業者企業食材.業者取扱開始日"
	apstrSql = apstrSql & ",M_業者企業食材.業者取扱終了日"
'add-end 2011/01/05 by Kanda
	apstrSql = apstrSql & _
			   " FROM M_業者企業食材 INNER JOIN VM_企業仕入先 ON" & _
			   " (M_業者企業食材.企業CD = VM_企業仕入先.企業CD) AND" & _
		 	   " (M_業者企業食材.業者CD = VM_企業仕入先.仕入先CD) " & _
		       " LEFT JOIN M_単位 業者単位 ON M_業者企業食材.業者単価単位 = 業者単位.単位CD " & _
		       " LEFT JOIN M_単位 企業単位 ON M_業者企業食材.単価単位 = 企業単位.単位CD "
		       
'項目追加による追加 2002/02/05 by yamamura ----e				

	Select Case agintPhase
	'全件
	Case "1"
'登録日付・修正日付が入っていない場合に対応
'		apstrSql = apstrSql & " WHERE (M_業者企業食材.企業CD=" & aglngKigyo & ") AND" & _
'				   " ((((M_業者企業食材.修正日付 Is Null) OR (M_業者企業食材.修正日付 = '')) AND" & _
'				   " (LEFT(M_業者企業食材.登録日付,10) BETWEEN '" & agstrFrom & "' AND '" & agstrTo & "'))" & _
'				   " OR" & _
'				   " (((M_業者企業食材.修正日付 Is Not Null) OR (M_業者企業食材.修正日付 <> '')) AND" & _
'				   " (LEFT(M_業者企業食材.修正日付,10) BETWEEN '" & agstrFrom & "' AND '" & agstrTo & "')))"
'*********************************************************************************
' 条件
'   企業ｺｰﾄﾞ=対象企業ｺｰﾄﾞ AND
'   業者食材名称・業者食材ｶﾅ名称・企業食材名称・企業食材ｶﾅ名称 Is Not Null AND
'       登録日付・修正日付が入っていない AND 企業反映日付が対象期間内
'     OR
'       修正日付が入っていない AND 登録日付が対象期間内
'     OR
'       修正日付が入っている AND 修正日付が対象期間内
'*********************************************************************************
		apstrSql = apstrSql & " WHERE (M_業者企業食材.企業CD=" & aglngKigyo & ") AND" & _
				   " (M_業者企業食材.業者食材名称 Is Not NULL OR M_業者企業食材.業者食材名称 <> '') AND" & _
				   " (M_業者企業食材.業者食材ｶﾅ名称 Is Not NULL OR M_業者企業食材.業者食材ｶﾅ名称 <> '') AND" & _
				   " (M_業者企業食材.企業食材名称 Is Not NULL OR M_業者企業食材.企業食材名称 <> '') AND" & _
				   " (M_業者企業食材.企業食材ｶﾅ名称 Is Not NULL OR M_業者企業食材.企業食材ｶﾅ名称 <> '') AND" & _
				   " (M_業者企業食材.業者食材CD Is Not NULL OR M_業者企業食材.業者食材CD <> '') AND" & _
				   " (((M_業者企業食材.登録日付 Is Null OR M_業者企業食材.登録日付 = '') AND" & _
				   "   (M_業者企業食材.修正日付 Is Null OR M_業者企業食材.修正日付 = '') AND" & _
				   "   (M_業者企業食材.企業反映日付 Is Not Null OR M_業者企業食材.企業反映日付 <> '') AND" & _
				   "   (LEFT(M_業者企業食材.企業反映日付,10) BETWEEN '" & agstrFrom & "' AND '" & agstrTo & "')" & _
				   "  ) OR" & _
				   "  ((M_業者企業食材.登録日付 Is Not Null OR M_業者企業食材.登録日付 <> '') AND" & _
				   "   (M_業者企業食材.修正日付 Is Null OR M_業者企業食材.修正日付 = '') AND" & _
				   "   (LEFT(M_業者企業食材.登録日付,10) BETWEEN '" & agstrFrom & "' AND '" & agstrTo & "')" & _
				   "  ) OR" & _
				   "  ((M_業者企業食材.修正日付 Is Not Null OR M_業者企業食材.修正日付 <> '') AND" & _
				   "   (LEFT(M_業者企業食材.修正日付,10) BETWEEN '" & agstrFrom & "' AND '" & agstrTo & "')" & _
				   "  )" & _
				   " )"

'新規分
'*********************************************************************************
' 条件
'   企業ｺｰﾄﾞ=対象企業ｺｰﾄﾞ AND
'   業者食材名称・業者食材ｶﾅ名称・企業食材名称・企業食材ｶﾅ名称 Is Not Null AND
'     企業反映日付 Is Null AND    
'       登録日付が対象期間内 OR 修正日付が対象期間内
'*********************************************************************************
	Case "2"
		apstrSql = apstrSql & " WHERE (M_業者企業食材.企業CD=" & aglngKigyo & ") AND" & _
				   " (M_業者企業食材.業者食材名称 Is Not NULL OR M_業者企業食材.業者食材名称 <> '') AND" & _
				   " (M_業者企業食材.業者食材ｶﾅ名称 Is Not NULL OR M_業者企業食材.業者食材ｶﾅ名称 <> '') AND" & _
				   " (M_業者企業食材.企業食材名称 Is Not NULL OR M_業者企業食材.企業食材名称 <> '') AND" & _
				   " (M_業者企業食材.企業食材ｶﾅ名称 Is Not NULL OR M_業者企業食材.企業食材ｶﾅ名称 <> '') AND" & _
				   " (M_業者企業食材.業者食材CD Is Not NULL OR M_業者企業食材.業者食材CD <> '') AND" & _
				   " ((M_業者企業食材.企業反映日付 Is NULL OR M_業者企業食材.企業反映日付 = '') AND" & _
				   "  ((LEFT(M_業者企業食材.登録日付,10) BETWEEN '" & agstrFrom & "' AND '" & agstrTo & "') OR" & _
				   "  (LEFT(M_業者企業食材.修正日付,10) BETWEEN '" & agstrFrom & "' AND '" & agstrTo & "'))" & _
				   " )" 
'更新分
'*********************************************************************************
' 条件
'   企業ｺｰﾄﾞ=対象企業ｺｰﾄﾞ AND
'   業者食材名称・業者食材ｶﾅ名称・企業食材名称・企業食材ｶﾅ名称 Is Not Null AND
'   企業反映日付 Is Not Null AND
'       修正日付が入っていない AND 企業反映日付<登録日付 AND
'       登録日付が対象期間内
'     OR
'       修正日付が入っている AND 企業反映日付<修正日付 AND
'       修正日付が対象期間内
'*********************************************************************************
	Case "3"
		apstrSql = apstrSql & " WHERE (M_業者企業食材.企業CD=" & aglngKigyo & ") AND" & _
				   " (M_業者企業食材.業者食材名称 Is Not NULL OR M_業者企業食材.業者食材名称 <> '') AND" & _
				   " (M_業者企業食材.業者食材ｶﾅ名称 Is Not NULL OR M_業者企業食材.業者食材ｶﾅ名称 <> '') AND" & _
				   " (M_業者企業食材.企業食材名称 Is Not NULL OR M_業者企業食材.企業食材名称 <> '') AND" & _
				   " (M_業者企業食材.企業食材ｶﾅ名称 Is Not NULL OR M_業者企業食材.企業食材ｶﾅ名称 <> '') AND" & _
				   " (M_業者企業食材.業者食材CD Is Not NULL OR M_業者企業食材.業者食材CD <> '') AND" & _
				   " (M_業者企業食材.企業反映日付 Is Not Null OR M_業者企業食材.企業反映日付 <> '') AND" & _
				   " (((M_業者企業食材.修正日付 Is Null OR M_業者企業食材.修正日付 = '') AND" & _
				   "   (M_業者企業食材.企業反映日付 < M_業者企業食材.登録日付) AND" & _
				   "   (LEFT(M_業者企業食材.登録日付,10) BETWEEN '" & agstrFrom & "' AND '" & agstrTo & "')" & _
				   "  )" & _
				   " OR" & _
				   "  ((M_業者企業食材.修正日付 Is Not Null OR M_業者企業食材.修正日付 <> '') AND" & _
				   "   (M_業者企業食材.企業反映日付 < M_業者企業食材.修正日付) AND" & _
				   "   (LEFT(M_業者企業食材.修正日付,10) BETWEEN '" & agstrFrom & "' AND '" & agstrTo & "')" & _
				   "  )" & _
				   " )"

'未処理分(新規分AND更新分)
	Case "4"
		apstrSql = apstrSql & " WHERE (M_業者企業食材.企業CD=" & aglngKigyo & ") AND" & _
				   " (M_業者企業食材.業者食材名称 Is Not NULL OR M_業者企業食材.業者食材名称 <> '') AND" & _
				   " (M_業者企業食材.業者食材ｶﾅ名称 Is Not NULL OR M_業者企業食材.業者食材ｶﾅ名称 <> '') AND" & _
				   " (M_業者企業食材.企業食材名称 Is Not NULL OR M_業者企業食材.企業食材名称 <> '') AND" & _
				   " (M_業者企業食材.企業食材ｶﾅ名称 Is Not NULL OR M_業者企業食材.企業食材ｶﾅ名称 <> '') AND" & _
				   " (M_業者企業食材.業者食材CD Is Not NULL OR M_業者企業食材.業者食材CD <> '') AND" & _
				   " (((M_業者企業食材.企業反映日付 Is NULL OR M_業者企業食材.企業反映日付 = '') AND" & _
				   "  ((LEFT(M_業者企業食材.登録日付,10) BETWEEN '" & agstrFrom & "' AND '" & agstrTo & "') OR" & _
				   "  (LEFT(M_業者企業食材.修正日付,10) BETWEEN '" & agstrFrom & "' AND '" & agstrTo & "'))" & _
				   "  )" & _
				   " OR" & _ 
				   "  ((M_業者企業食材.修正日付 Is Null OR M_業者企業食材.修正日付 = '') AND" & _
				   "   (M_業者企業食材.企業反映日付 < M_業者企業食材.登録日付) AND" & _
				   "   (LEFT(M_業者企業食材.登録日付,10) BETWEEN '" & agstrFrom & "' AND '" & agstrTo & "')" & _
				   "  )" & _
				   " OR" & _
				   "  ((M_業者企業食材.修正日付 Is Not Null OR M_業者企業食材.修正日付 <> '') AND" & _
				   "   (M_業者企業食材.企業反映日付 < M_業者企業食材.修正日付) AND" & _
				   "   (LEFT(M_業者企業食材.修正日付,10) BETWEEN '" & agstrFrom & "' AND '" & agstrTo & "')" & _
				   "  )" & _
				   " )"

	End Select

'検索押下時間追加 2002/03/20 by yamamura ---s

	apstrSql = apstrSql & " AND (CASE WHEN M_業者企業食材.修正日付 Is Not Null OR M_業者企業食材.修正日付 <> '' " & _
					      " THEN M_業者企業食材.修正日付 ELSE M_業者企業食材.登録日付 END) < ='" & agstrSearchTime & "' "
	
'検索押下時間追加 2002/03/20 by yamamura ---e


	'仕入先CDの条件に追加する
	if agstrSiireCd <> "NOSELECT" then
		apstrSql = apstrSql & " AND VM_企業仕入先.仕入先CD=" & agstrSiireCd
	end if

'' upd-sta 2005/09/26 by H.Abe クエリレスポンスアップ
	apstrSql = apstrSql & ") AS WK_業者ﾃﾞｰﾀ取得 LEFT JOIN "
'ﾚｽﾎﾟﾝｽｱｯﾌﾟ by yamamura	2005/11/11 --s
'	apstrSql = apstrSql & " (SELECT * FROM M_企業食材 WHERE 企業CD = " & aglngKigyo
	apstrSql = apstrSql & " (SELECT 企業CD,企業食材CD,旧食材ID 食材ID FROM M_企業食材 WHERE 企業CD = " & aglngKigyo
	apstrSql = apstrSql & "  UNION SELECT 企業CD,企業食材CD,新食材ID 食材ID FROM M_企業食材 WHERE 企業CD = " & aglngKigyo
	apstrSql = apstrSql & " ) AS 新規食材 ON"
'	apstrSql = apstrSql & " (WK_業者ﾃﾞｰﾀ取得.食材ID = 新規食材.旧食材ID OR"
'	apstrSql = apstrSql & " WK_業者ﾃﾞｰﾀ取得.食材ID = 新規食材.新食材ID)"
	apstrSql = apstrSql & " WK_業者ﾃﾞｰﾀ取得.食材ID = 新規食材.食材ID"
'ﾚｽﾎﾟﾝｽｱｯﾌﾟ by yamamura	2005/11/11 --e
	apstrSql = apstrSql & " LEFT JOIN M_企業食材 ON"
	apstrSql = apstrSql & " (WK_業者ﾃﾞｰﾀ取得.企業食材CD = M_企業食材.企業食材CD) AND"
	apstrSql = apstrSql & " (WK_業者ﾃﾞｰﾀ取得.企業CD = M_企業食材.企業CD)"
''	apstrSql = apstrSql & ") AS WK_業者ﾃﾞｰﾀ取得 LEFT JOIN M_企業食材 新規食材 ON" & _
''			              " (WK_業者ﾃﾞｰﾀ取得.食材ID = 新規食材.旧食材ID OR" & _
''			              " WK_業者ﾃﾞｰﾀ取得.食材ID = 新規食材.新食材ID)" & _
''			              " LEFT JOIN M_企業食材 ON" & _
''			              " (WK_業者ﾃﾞｰﾀ取得.企業食材CD = M_企業食材.企業食材CD) AND" & _
''			              " (WK_業者ﾃﾞｰﾀ取得.企業CD = M_企業食材.企業CD)" 
'' upd-end 2005/09/26 by H.Abe クエリレスポンスアップ

	apstrSql = apstrSql & " LEFT JOIN M_大分類 業者大分類 ON" & _
						  " 業者大分類.大分類CD = WK_業者ﾃﾞｰﾀ取得.大分類CD " & _
			              " AND 業者大分類.企業CD = WK_業者ﾃﾞｰﾀ取得.企業CD" & _
			              " LEFT JOIN M_中分類 業者中分類 ON 業者大分類.大分類CD = 業者中分類.大分類CD " & _
						  " AND 業者大分類.大分類CD = WK_業者ﾃﾞｰﾀ取得.大分類CD " & _
			              " AND 業者大分類.企業CD = WK_業者ﾃﾞｰﾀ取得.企業CD" & _
			              " AND WK_業者ﾃﾞｰﾀ取得.中分類CD = 業者中分類.中分類CD " & _ 
			              " AND WK_業者ﾃﾞｰﾀ取得.企業CD = 業者中分類.企業CD " 
	apstrSql = apstrSql & " LEFT JOIN M_大分類 企業大分類 ON" & _
						  " 企業大分類.大分類CD = M_企業食材.大分類CD " & _
			              " AND 企業大分類.企業CD = M_企業食材.企業CD" & _
			              " LEFT JOIN M_中分類 企業中分類 ON 企業大分類.大分類CD = 企業中分類.大分類CD " & _
						  " AND 企業大分類.大分類CD = M_企業食材.大分類CD " & _
			              " AND 企業大分類.企業CD = M_企業食材.企業CD" & _
			              " AND M_企業食材.中分類CD = 企業中分類.中分類CD " & _
			              " AND M_企業食材.企業CD = 企業中分類.企業CD " 
'	apstrSql = apstrSql & " LEFT JOIN (SELECT M_業者企業食材.食材ID,M_食材地区単価.企業CD,M_食材地区単価.企業食材CD " & _
'					      " FROM M_食材地区単価 LEFT JOIN M_業者企業食材 " & _
'						  " ON M_業者企業食材.食材ID = M_食材地区単価.新食材ID " & _
'						  " OR M_業者企業食材.食材ID = M_食材地区単価.旧食材ID " & _
'						  " GROUP BY M_業者企業食材.食材ID,M_食材地区単価.企業CD,M_食材地区単価.企業食材CD) 地区食材 " & _
'						  " ON 地区食材.食材ID = WK_業者ﾃﾞｰﾀ取得.食材ID "
'	apstrSql = apstrSql & " LEFT JOIN (SELECT M_業者企業食材.食材ID,M_食材店舗単価.企業CD,M_食材店舗単価.企業食材CD " & _
'					      " FROM M_食材店舗単価 LEFT JOIN M_業者企業食材 " & _
'						  " ON (M_業者企業食材.食材ID = M_食材店舗単価.新食材ID " & _
'						  " OR M_業者企業食材.食材ID = M_食材店舗単価.旧食材ID) " & _
'						  " GROUP BY M_業者企業食材.食材ID,M_食材店舗単価.企業CD,M_食材店舗単価.企業食材CD) 店舗食材 " & _
'						  " ON 店舗食材.食材ID = WK_業者ﾃﾞｰﾀ取得.食材ID "
'ﾚｽﾎﾟﾝｽｱｯﾌﾟ by yamamura	2005/11/11 --s
'	apstrSql = apstrSql & " LEFT JOIN (SELECT 企業CD,企業食材CD,新食材ID AS 食材ID FROM M_食材地区単価 " & _
'					      " UNION SELECT 企業CD,企業食材CD,旧食材ID AS 食材ID FROM M_食材地区単価) 地区食材 " & _
'						  " ON WK_業者ﾃﾞｰﾀ取得.食材ID = 地区食材.食材ID " 
'	apstrSql = apstrSql & " LEFT JOIN (SELECT 企業CD,企業食材CD,新食材ID AS 食材ID FROM M_食材店舗単価" & _
'					      " UNION SELECT 企業CD,企業食材CD,旧食材ID AS 食材ID FROM M_食材店舗単価) 店舗食材  " & _
'						  " ON WK_業者ﾃﾞｰﾀ取得.食材ID = 店舗食材.食材ID " 
	apstrSql = apstrSql & " LEFT JOIN (SELECT 企業CD,企業食材CD,新食材ID AS 食材ID FROM M_食材地区単価 WHERE 企業CD = " & aglngKigyo & _
					      " UNION SELECT 企業CD,企業食材CD,旧食材ID AS 食材ID FROM M_食材地区単価 WHERE 企業CD = " & aglngKigyo & ") 地区食材 " & _
						  " ON WK_業者ﾃﾞｰﾀ取得.食材ID = 地区食材.食材ID " 
	apstrSql = apstrSql & " LEFT JOIN (SELECT 企業CD,企業食材CD,新食材ID AS 食材ID FROM M_食材店舗単価 WHERE 企業CD = " & aglngKigyo & _
					      " UNION SELECT 企業CD,企業食材CD,旧食材ID AS 食材ID FROM M_食材店舗単価 WHERE 企業CD = " & aglngKigyo & ") 店舗食材  " & _
						  " ON WK_業者ﾃﾞｰﾀ取得.食材ID = 店舗食材.食材ID " 
'ﾚｽﾎﾟﾝｽｱｯﾌﾟ by yamamura	2005/11/11 --e

'' add-sta 2009/11/02 by Y.Ikematsu
	'edit-Sta Rev 12.4.13 by 酒匂 
	'【商品情報JOIN　関連付けﾕｰｻﾞ=企業,登録ﾕｰｻﾞ=企業】
	apstrSql = apstrSql & " LEFT JOIN (SELECT 業者CD,企業CD,業者食材CD,メーカーコード,メーカープライベートコード,共通商品コード,ITFコード,FDBFLG FROM M_FDB商品関連_企業" & _
						  "            WHERE TBLFLG=1) AS 商品関連_企業" & _
                          "   ON  商品関連_企業.業者CD = WK_業者ﾃﾞｰﾀ取得.業者CD  " & _
                          "   AND 商品関連_企業.企業CD = WK_業者ﾃﾞｰﾀ取得.企業CD" & _ 
                          "   AND 商品関連_企業.業者食材CD = WK_業者ﾃﾞｰﾀ取得.業者食材CD " 
	'edit-End Rev 12.4.13 by 酒匂 
	apstrSql = apstrSql & " LEFT JOIN (SELECT 企業CD,メーカーコード,メーカープライベートコード,共通商品コード FROM M_FDB商品情報_商品基本他_企業) AS 商品基本_企業" & _
                          " ON 商品関連_企業.企業CD = 商品基本_企業.企業CD AND 商品関連_企業.メーカーコード = 商品基本_企業.メーカーコード" & _ 
                          " AND 商品関連_企業.メーカープライベートコード = 商品基本_企業.メーカープライベートコード AND 商品関連_企業.共通商品コード = 商品基本_企業.共通商品コード " 

    'add-sta Rev 12.4.13 by 酒匂　
	'【商品情報JOIN　関連付けﾕｰｻﾞ=企業（企業指定有）,登録ﾕｰｻﾞ=仕入先orメーカー】
	apstrSql = apstrSql & " LEFT JOIN (SELECT 業者CD,企業CD,業者食材CD,メーカーコード,メーカープライベートコード,共通商品コード,ITFコード,FDBFLG,CASE WHEN FDBFLG='1' THEN 0 ELSE 業者CD END 関連業者CD " & _
						  "            FROM M_FDB商品関連_企業" & _
						  "            WHERE TBLFLG=0) AS 商品関連_企業_自社以外" & _
                          "   ON  商品関連_企業_自社以外.業者CD = WK_業者ﾃﾞｰﾀ取得.業者CD " & _
                          "   AND 商品関連_企業_自社以外.企業CD = WK_業者ﾃﾞｰﾀ取得.企業CD" & _ 
                          "   AND 商品関連_企業_自社以外.業者食材CD = WK_業者ﾃﾞｰﾀ取得.業者食材CD " 
	apstrSql = apstrSql & " LEFT JOIN (SELECT M_FDB商品情報_商品基本他.業者CD,M_FDB商品情報_商品基本他.メーカーコード,M_FDB商品情報_商品基本他.メーカープライベートコード,M_FDB商品情報_商品基本他.共通商品コード " & _
						  "            FROM M_FDB商品情報_商品基本他" & _
						  "            LEFT JOIN M_FDBASPIT使用期間" & _
						  "              ON  M_FDB商品情報_商品基本他.業者CD = M_FDBASPIT使用期間.業者CD" & _
						  "              AND M_FDB商品情報_商品基本他.メーカーコード = M_FDBASPIT使用期間.メーカーコード" & _
						  "              AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード" & _
						  "              AND M_FDB商品情報_商品基本他.共通商品コード = M_FDBASPIT使用期間.共通商品コード" & _
						  "            WHERE CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用開始日, '') = ''" & _
						  "                    THEN '0000/00/00'" & _
						  "                    ELSE M_FDBASPIT使用期間.ASPIT使用開始日" & _
						  "                  END <= '" & Format(now(),"yyyy/mm/dd") & "'" & _
						  "              AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用終了日, '') = ''" & _
						  "                    THEN '9999/99/99'" & _
						  "                    ELSE M_FDBASPIT使用期間.ASPIT使用終了日" & _
						  "                  END >= '" & Format(DateAdd("yyyy",-1,now()),"yyyy/mm/dd") & "'" & _
						  "            ) AS 商品基本_企業_自社以外" & _
                          "   ON  商品関連_企業_自社以外.関連業者CD = 商品基本_企業_自社以外.業者CD " & _
                          "   AND 商品関連_企業_自社以外.メーカーコード = 商品基本_企業_自社以外.メーカーコード" & _ 
                          "   AND 商品関連_企業_自社以外.メーカープライベートコード = 商品基本_企業_自社以外.メーカープライベートコード" & _
                          "   AND 商品関連_企業_自社以外.共通商品コード = 商品基本_企業_自社以外.共通商品コード " 
	'【商品情報JOIN　関連付けﾕｰｻﾞ=企業（企業指定無）,登録ﾕｰｻﾞ=仕入先orメーカー】
	apstrSql = apstrSql & " LEFT JOIN (SELECT 業者CD,企業CD,業者食材CD,メーカーコード,メーカープライベートコード,共通商品コード,ITFコード,FDBFLG,CASE WHEN FDBFLG='1' THEN 0 ELSE 業者CD END 関連業者CD " & _
						  "            FROM M_FDB商品関連_企業" & _
						  "            WHERE TBLFLG=0) AS 商品関連_企業_自社以外NOTIN企業CD" & _
                          "   ON  商品関連_企業_自社以外NOTIN企業CD.業者CD = WK_業者ﾃﾞｰﾀ取得.業者CD " & _
                          "   AND 商品関連_企業_自社以外NOTIN企業CD.企業CD = 0" & _ 
                          "   AND 商品関連_企業_自社以外NOTIN企業CD.業者食材CD = WK_業者ﾃﾞｰﾀ取得.業者食材CD " 
	apstrSql = apstrSql & " LEFT JOIN (SELECT M_FDB商品情報_商品基本他.業者CD,M_FDB商品情報_商品基本他.メーカーコード,M_FDB商品情報_商品基本他.メーカープライベートコード,M_FDB商品情報_商品基本他.共通商品コード " & _
						  "            FROM M_FDB商品情報_商品基本他" & _
						  "            LEFT JOIN M_FDBASPIT使用期間" & _
						  "              ON  M_FDB商品情報_商品基本他.業者CD = M_FDBASPIT使用期間.業者CD" & _
						  "              AND M_FDB商品情報_商品基本他.メーカーコード = M_FDBASPIT使用期間.メーカーコード" & _
						  "              AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード" & _
						  "              AND M_FDB商品情報_商品基本他.共通商品コード = M_FDBASPIT使用期間.共通商品コード" & _
						  "            WHERE CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用開始日, '') = ''" & _
						  "                    THEN '0000/00/00'" & _
						  "                    ELSE M_FDBASPIT使用期間.ASPIT使用開始日" & _
						  "                  END <= '" & Format(now(),"yyyy/mm/dd") & "'" & _
						  "              AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用終了日, '') = ''" & _
						  "                    THEN '9999/99/99'" & _
						  "                    ELSE M_FDBASPIT使用期間.ASPIT使用終了日" & _
						  "                  END >= '" & Format(DateAdd("yyyy",-1,now()),"yyyy/mm/dd") & "'" & _
						  "            ) AS 商品基本_企業_自社以外NOTIN企業CD" & _
						  "   ON  商品関連_企業_自社以外NOTIN企業CD.関連業者CD = 商品基本_企業_自社以外NOTIN企業CD.業者CD " & _
                          "   AND 商品関連_企業_自社以外NOTIN企業CD.メーカーコード = 商品基本_企業_自社以外NOTIN企業CD.メーカーコード" & _ 
                          "   AND 商品関連_企業_自社以外NOTIN企業CD.メーカープライベートコード = 商品基本_企業_自社以外NOTIN企業CD.メーカープライベートコード" & _
                          "   AND 商品関連_企業_自社以外NOTIN企業CD.共通商品コード = 商品基本_企業_自社以外NOTIN企業CD.共通商品コード " 
    'add-end Rev 12.4.13 by 酒匂　
	

	'【商品情報JOIN　関連付けﾕｰｻﾞ=仕入先（企業指定有）,登録ﾕｰｻﾞ=仕入先orメーカー】
	apstrSql = apstrSql & " LEFT JOIN (SELECT 業者CD,企業CD,業者食材CD,メーカーコード,メーカープライベートコード,共通商品コード,ITFコード,FDBFLG,CASE WHEN FDBFLG=1 THEN 0 ELSE 業者CD END 関連業者CD FROM M_FDB商品関連) AS 商品関連" & _
                          " ON 商品関連.業者CD = WK_業者ﾃﾞｰﾀ取得.業者CD AND 商品関連.企業CD = WK_業者ﾃﾞｰﾀ取得.企業CD" & _ 
                          " AND 商品関連.業者食材CD = WK_業者ﾃﾞｰﾀ取得.業者食材CD " 
	'edit-Sta Rev 12.4.13 by 酒匂
	apstrSql = apstrSql & " LEFT JOIN (SELECT M_FDB商品情報_商品基本他.業者CD,M_FDB商品情報_商品基本他.メーカーコード,M_FDB商品情報_商品基本他.メーカープライベートコード,M_FDB商品情報_商品基本他.共通商品コード " & _
						  "            FROM M_FDB商品情報_商品基本他" & _
						  "            LEFT JOIN M_FDBASPIT使用期間" & _
						  "              ON  M_FDB商品情報_商品基本他.業者CD = M_FDBASPIT使用期間.業者CD" & _
						  "              AND M_FDB商品情報_商品基本他.メーカーコード = M_FDBASPIT使用期間.メーカーコード" & _
						  "              AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード" & _
						  "              AND M_FDB商品情報_商品基本他.共通商品コード = M_FDBASPIT使用期間.共通商品コード" & _
						  "            WHERE CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用開始日, '') = ''" & _
						  "                    THEN '0000/00/00'" & _
						  "                    ELSE M_FDBASPIT使用期間.ASPIT使用開始日" & _
						  "                  END <= '" & Format(now(),"yyyy/mm/dd") & "'" & _
						  "              AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用終了日, '') = ''" & _
						  "                    THEN '9999/99/99'" & _
						  "                    ELSE M_FDBASPIT使用期間.ASPIT使用終了日" & _
						  "                  END >= '" & Format(DateAdd("yyyy",-1,now()),"yyyy/mm/dd") & "'" & _
						  "            ) AS 商品基本" & _
                          " ON 商品関連.関連業者CD = 商品基本.業者CD AND 商品関連.メーカーコード = 商品基本.メーカーコード" & _ 
                          " AND 商品関連.メーカープライベートコード = 商品基本.メーカープライベートコード AND 商品関連.共通商品コード = 商品基本.共通商品コード " 
	'edit-End Rev 12.4.13 by 酒匂 
	'【商品情報JOIN　関連付けﾕｰｻﾞ=仕入先（企業指定無）,登録ﾕｰｻﾞ=仕入先orメーカー】
	apstrSql = apstrSql & " LEFT JOIN (SELECT 業者CD,企業CD,業者食材CD,メーカーコード,メーカープライベートコード,共通商品コード,ITFコード,FDBFLG,CASE WHEN FDBFLG=1 THEN 0 ELSE 業者CD END 関連業者CD FROM M_FDB商品関連) AS 商品関連NOTIN企業CD" & _
                          " ON 商品関連NOTIN企業CD.業者CD = WK_業者ﾃﾞｰﾀ取得.業者CD AND 商品関連NOTIN企業CD.企業CD = 0" & _ 
                          " AND 商品関連NOTIN企業CD.業者食材CD = WK_業者ﾃﾞｰﾀ取得.業者食材CD " 	
	'edit-Sta Rev 12.4.13 by 酒匂 
	apstrSql = apstrSql & " LEFT JOIN (SELECT M_FDB商品情報_商品基本他.業者CD,M_FDB商品情報_商品基本他.メーカーコード,M_FDB商品情報_商品基本他.メーカープライベートコード,M_FDB商品情報_商品基本他.共通商品コード " & _
						  "            FROM M_FDB商品情報_商品基本他" & _
						  "            LEFT JOIN M_FDBASPIT使用期間" & _
						  "              ON  M_FDB商品情報_商品基本他.業者CD = M_FDBASPIT使用期間.業者CD" & _
						  "              AND M_FDB商品情報_商品基本他.メーカーコード = M_FDBASPIT使用期間.メーカーコード" & _
						  "              AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード" & _
						  "              AND M_FDB商品情報_商品基本他.共通商品コード = M_FDBASPIT使用期間.共通商品コード" & _
						  "            WHERE CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用開始日, '') = ''" & _
						  "                    THEN '0000/00/00'" & _
						  "                    ELSE M_FDBASPIT使用期間.ASPIT使用開始日" & _
						  "                  END <= '" & Format(now(),"yyyy/mm/dd") & "'" & _
						  "              AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用終了日, '') = ''" & _
						  "                    THEN '9999/99/99'" & _
						  "                    ELSE M_FDBASPIT使用期間.ASPIT使用終了日" & _
						  "                  END >= '" & Format(DateAdd("yyyy",-1,now()),"yyyy/mm/dd") & "'" & _
						  "            ) AS 商品基本NOTIN企業CD" & _
						  " ON 商品関連NOTIN企業CD.関連業者CD = 商品基本NOTIN企業CD.業者CD AND 商品関連NOTIN企業CD.メーカーコード = 商品基本NOTIN企業CD.メーカーコード" & _ 
                          " AND 商品関連NOTIN企業CD.メーカープライベートコード = 商品基本NOTIN企業CD.メーカープライベートコード AND 商品関連NOTIN企業CD.共通商品コード = 商品基本NOTIN企業CD.共通商品コード " 
	'edit-End Rev 12.4.13 by 酒匂  
  'edit-End Rev 10.12.17
'' add-end 2009/11/02 by Y.Ikematsu

	apstrSql = apstrSql & " ORDER BY WK_業者ﾃﾞｰﾀ取得.企業食材CD, WK_業者ﾃﾞｰﾀ取得.業者CD"
	
	'検索結果を配列に格納
	agblnResultFlg = cfMkSearchTbl(apstrSql,agintKensakuHoukou, _
									Cint(agintHyoujiKensu),agintRcdNum, _
									aglngTotalData,agstrTblData,True)
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_DATA(SQL_DATA_NONE)
		exit sub
	case SQL_NG
	'エラー
'' add-sta 2009/11/02 by Y.Ikematsu
		call csOutputLogTxt(err.number, "asMeisaiHTML(meisai.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gmf420")
'' add-end 2009/11/02 by Y.Ikematsu
		call asErrorHTML_DATA(SQL_NG)
		exit sub
	case else
	'HTML文作成
		'明細作成
		call asEditHTML
	end select	


End sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田 
'*            : 2005/08/18 Rev5.8.17 ページ移動セレクトボックスを追加 by 安倍
'************************************************************************
	Dim apintCounter	'ループカウンタ
	Dim apstrMode		'モード			
	Dim apChkFlg		'選択可能フラグ
	Dim apstrChk		'「Disabled」か、またはクリック時の関数呼び出し文
	Dim apstrUNChk		'「Disabled」か、またはクリック時の関数呼び出し文
	Dim apKoushinBtn
	Dim apintIdx

	'HTML作成
	
	apChkFlg = 0
	'チェック可能行が存在するか？
	for apintCounter = 0 to ubound(agstrTblData,2)
		'新規 企業食材ﾏｽﾀに存在しないか？
		if (agstrTblData(COL_HANEIDATE,apintCounter) = "") or (isnull(agstrTblData(COL_HANEIDATE,apintCounter)) = true) then
			if agstrTblData(COL_K_SYOKUZAINM,apintCounter)="" or isnull(agstrTblData(COL_K_SYOKUZAINM,apintCounter)) = true then
				if not(cint(agstrTblData(COL_G_SOUBAHINKBN,apintCounter))=2 and cint(agstrTblData(COL_SOUBASIYOUKBN,apintCounter))=0) then
					'大分類ははいっているか？
					if (cint(agstrTblData(COL_G_DAIBUNRUICD,apintCounter))<>0) then
						'企業食材CDははいっているか？
						If agstrTblData(COL_K_SYOKUZAICD,apintCounter) <> "" then
							apChkFlg = 1
							exit for
						End If
					end if
				end if
			end if			
		else
		'済	
			'修正日付　　　　　が入っていなくて企業反映日付>=登録日付 OR
			'修正日付　　　　　が入っていて　　企業反映日付>=修正日付 OR
			'登録日付・修正日付が入っていない
			if ((isnull(agstrTblData(COL_SYUUSEIDATE,apintCounter))=True OR agstrTblData(COL_SYUUSEIDATE,apintCounter) = "") AND _
				(agstrTblData(COL_HANEIDATE,apintCounter)>=agstrTblData(COL_TOUROKUDATE,apintCounter)) _
			   ) OR _
			   ((isnull(agstrTblData(COL_SYUUSEIDATE,apintCounter))=False OR agstrTblData(COL_SYUUSEIDATE,apintCounter) <> "") AND _
				(agstrTblData(COL_HANEIDATE,apintCounter)>=agstrTblData(COL_SYUUSEIDATE,apintCounter)) _
			   ) OR _
			   ((isnull(agstrTblData(COL_TOUROKUDATE,apintCounter))=True OR agstrTblData(COL_TOUROKUDATE,apintCounter) = "") AND _
				(isnull(agstrTblData(COL_SYUUSEIDATE,apintCounter))=True OR agstrTblData(COL_SYUUSEIDATE,apintCounter) = "") _
			   ) then
			else
				'更新
				if agstrTblData(COL_CHK,apintCounter)="" or isnull(agstrTblData(COL_CHK,apintCounter)) = true then
					apChkFlg = 1
					exit for
				else
					if not(cint(agstrTblData(COL_G_SOUBAHINKBN,apintCounter))=2 and cint(agstrTblData(COL_SOUBASIYOUKBN,apintCounter))=0) then
						if (cint(agstrTblData(COL_ININFLG,apintCounter))=1 and cint(agstrTblData(COL_G_DAIBUNRUICD,apintCounter))<>0) or _
							 cint(agstrTblData(COL_ININFLG,apintCounter))=0 then
							apChkFlg = 1
							exit for
						end if
					end if
				end if
			end if
		end if
	next	
	
	if apChkFlg = 0 then
		apstrChk = "disabled"
		apstrUNChk = "disabled"
		apKoushinBtn = "disabled"
	else
		apstrChk = "onclick='afSentakuChecked(true," & ubound(agstrTblData,2) & ");'"
		apstrUNChk = "onclick='afSentakuChecked(false," & ubound(agstrTblData,2) & ");'"
		apKoushinBtn = ""
	end if
	
	%>
	
	<body onUnload="asWindowChk();" onload="CommandRedrawOK();">

	<form action="meisai.asp" method="post" name="frmKousin" target="fraMeisai">
	<font color="red"><b>　　文字が赤色になっている箇所は、仕入先様が変更された項目になります。</b></font>
	<!--ボタン・件数部-->
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<tr>
			<td align="left">
				<table BORDER="0" CELLSPACING="0" CELLPADDING="1" width="750px">
					<tr>
						<td width="20%">
							<table BORDER="0" CELLSPACING="0" CELLPADDING="0">
								<tr>
									<td width="45%" ALIGN="Right">
										<input type="button" value="全件選択" name="btnChecked_All" style="WIDTH: 90px" <%=apstrChk%>>
									</td>
									<td width="10%"></td>
									<td width="45%" ALIGN="Left">
										<input type="button" value="全件選択解除" name="btnChecked_None" style="WIDTH: 90px" <%=apstrUNChk%>> 
									</td>
								</tr>
							</table>
						</td>
	<%
	'ページ判定処理
	select case agblnResultFlg
	
	'初回検索時,残りデータ無しの処理
	'最初のページのときの処理
	case BUTTON_NONE,BUTTON_NEXT
	%>
		<td width="15%" align="right">　
		</td>

	<%
	'途中のページのときの処理
	'最後のページのときの処理
	case BUTTON_BACK,BUTTON_BOTH
	%>
		<td width="15%" align="right">　
			<input type="button" value="前のデータ" name="btnBefore" style="WIDTH: 75px" onclick="frmKousin.hidKensakuHoukou.value=2;
						 ajDisable(true);ajImgDisable();
					     frmKousin.hidUpFlg.value=1;
						 frmKousin.hidKeusu.value=<%=ubound(agstrTblData,2)+1%>;
 						 frmKousin.submit();">

		</td>
	<%	
	end select
	%>

	<td width="30%" align="center">
		<table width="100%" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>		
				<td NOWRAP ALIGN="center" bgcolor="<% = MASTER_TABLE_TITLE %>" height="21px">
					<font color="white">件数：</font>
					<font color="white"><strong><% = aglngTotalData %></strong></font>
					<font color="white">件</font>
					<select name="selPage" onChange="afMovePage(<%=agintHyoujiKensu%>,this.value);ajImgDisable();">
				<%	For apintIdx = 1 To CLng((CLng(aglngTotalData) + agintHyoujiKensu - 1) \ agintHyoujiKensu) 
						If apintIdx = CLng(agintRcdNum / agintHyoujiKensu + 1) Then	
				%>			<option value="<%=apintIdx%>" selected><%=apintIdx%></option>
				<%		Else %>
							<option value="<%=apintIdx%>"><%=apintIdx%></option>
				<%		End If %>
				<%	Next %>
					</select>
					<font color="white">（<% = agintRcdNum/agintHyoujiKensu+1%> / <% = (Clng(aglngTotalData)+agintHyoujiKensu-1)\agintHyoujiKensu %>ページ）</font>
				</td>
				</tr>	
		</table>	
	</td>
						
	<%
	if (agblnResultFlg = BUTTON_BOTH) or (agblnResultFlg = BUTTON_NEXT) then
	%>
		<td width="15%" align="left">
			<input type="button" value="次のデータ" name="btnAfter" style="WIDTH: 75px" onclick="frmKousin.hidKensakuHoukou.value=1;ajImgDisable();
					 ajDisable(true);
				     frmKousin.hidUpFlg.value=1;
					 frmKousin.hidKeusu.value=<%=ubound(agstrTblData,2)+1%>;
 					 frmKousin.submit();">
		</td>
	<%
	else	
	%>
		<td width="15%" align="left"></td>
	<%
	end if	
	%>

		<td width="20%" align="right">
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0">
				<tr>
				<td nowrap>
					<input type="button" value="更新" name="btnUp" style="WIDTH: 75px" onclick="ajDisable(true);afUpdateMsg(<%=ubound(agstrTblData,2)+1%>);" <%=apKoushinBtn%>>
				</td>
				</tr>
			</table>
		</td>
		</tr>
	</table>			

	<%
	call asKekkaTbl	
	
	%>

	</td>
	</tr>
	</table>		

	</body>
	</html>

<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田
'*            : 2005/08/18 Rev5.8.18 表示項目に単価適用区分を追加 by 安倍
'*            : 2009/10/30 Rev 9.11.4 表示項目に商品情報を追加 by 池松
'************************************************************************
	Dim apintCounter	'ループカウンタ
	Dim apstrHenko		'変更			
	Dim apstrMode		'モード			
	Dim apstrTankaFlg	'単価フラグ
	Dim apstrFont
	Dim apstrFontE
	Dim apstrFontColor
	Dim apstrFontColorE
	Dim apstrSouba
	Dim apstrGSouba
	
	Dim apstrSyokuzaiNm
	Dim apstrDaibunrui
	Dim apstrChubunrui
	Dim apstrDaibunruiCd
	Dim apstrChubunruiCd
	Dim apstrTani
	Dim apstrTankaKaisi
	Dim apcutHTanka
	Dim apcurHNTanka
	Dim apcurTTanka
	Dim apcurTNTanka
	Dim apstrHikakuDate
'' add-sta 2005/08/18 by H.Abe
	Dim apstrTankaTekiyouKbn
	Dim apstrNTankaTekiyouKbn
	Dim apcurCalcTTanka
	Dim apcurCalcNTTanka
'' add-end 2005/08/18 by H.Abe
'' add-sta 2009/10/30 by Y.Ikematsu
	Dim apstrInfoDisplayFlg
	Dim apstrInfoBtnDisplayFlg
'' add-end 2009/10/30 by Y.Ikematsu

'' add-end 2009/10/30 by Y.Ikematsu	
	'商品情報カラム 表示/非表示フラグ設定
	apstrInfoDisplayFlg = "display:none"

	if(cint(agintSafeofFoodUseKbn) = 1) then
		apstrInfoDisplayFlg = "display:"
	else
		apstrInfoDisplayFlg = "display:none"
	end if	
'' add-end 2009/10/30 by Y.Ikematsu


'項目追加によるレイアウト修正 by yamamura 2001/10/04 ---s
	%>
    <center>
	<table WIDTH="1200px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">

		<tr height="20px">
			<td noWrap width="3%"  bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">モード</font></td>
			<td noWrap width="5%"  bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">変更日</font></td>
			<td noWrap width="5%"  bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">開始日</font></td>
			<td noWrap width="3%"  bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">企相</font></td>
			<td noWrap width="12%" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">企業食材コード</font></td>
			<td noWrap width="26%" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center" colspan="6"><font color="white">企業食材名</font></td>
			<td noWrap width="8%"  bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center" colspan="2"><font color="white">規格</font></td>
			<td noWrap width="6%"  bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center" colspan="2"><font color="white">単位</font></td>
			<td noWrap width="6%"  bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">本部単価</font></td>
			<td noWrap width="6%"  bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">店舗単価</font></td>
			<td nowrap width="14%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center"><font color="white">単価適用区分</font></td>
<%' add-sta 2009/10/30 by Y.Ikematsu%>
			<td nowrap width="5%"  bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="2" align="center" style="<% = apstrInfoDisplayFlg %>"><font color="white">商品<br>情報</font></td>
<%' add-end 2009/10/30 by Y.Ikematsu%>
		</tr>
		<tr height="20px">
			<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">更新</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">更新日</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">終了日</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">業相</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">仕入先名</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center" colspan="4"><font color="white">大分類</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center" colspan="4"><font color="white">中分類</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center" colspan="2"><font color="white">単価開始日</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">本部新単価</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">店舗新単価</font></td>
			<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>" align="center"><font color="white">新単価適用区分</font></td>
		</tr>
<%
		for apintCounter = 0 to ubound(agstrTblData,2)
		
			if cint(agstrTblData(COL_SYOKUTIKBN,apintCounter))=1 then
			'諸口
				apstrSouba="諸口"
				apstrGSouba="諸口"
			else
				'相場品区分
				select case cint(agstrTblData(COL_SOUBAKBN,apintCounter))
				case 0	'通常品
					apstrSouba = "通常"
				case 1	'相場品(通常)
					apstrSouba = "通相"
				case 2	'相場品
					apstrSouba = "相場"
				end select
				'業者相場品区分
				select case cint(agstrTblData(COL_G_SOUBAHINKBN,apintCounter))
				case 0	'通常品
					apstrGSouba = "通常"
				case 1	'相場品(通常)
					apstrGSouba = "通相"
				case 2	'相場品
					apstrGSouba = "相場"
				end select
			end if
			
			
			'変更日を設定
			agstrColor = MASTER_TABLE_FIELD
			if (agstrTblData(COL_HANEIDATE,apintCounter) = "") or _
				(isnull(agstrTblData(COL_HANEIDATE,apintCounter)) = true) then
				apstrMode = "新規"
				apstrSouba = apstrGSouba
				apstrFont = ""
				apstrFontE= ""
			else
				'if (agstrTblData(2,apintCounter) >= agstrTblData(1,apintCounter)) then
				'修正日付　　　　　が入っていなくて企業反映日付>=登録日付 OR
				'修正日付　　　　　が入っていて　　企業反映日付>=修正日付 OR
				'登録日付・修正日付が入っていない
				if ((isnull(agstrTblData(COL_SYUUSEIDATE,apintCounter))=True OR agstrTblData(COL_SYUUSEIDATE,apintCounter) = "") AND _
					(agstrTblData(COL_HANEIDATE,apintCounter)>=agstrTblData(COL_TOUROKUDATE,apintCounter)) _
				   ) OR _
				   ((isnull(agstrTblData(COL_SYUUSEIDATE,apintCounter))=False OR agstrTblData(COL_SYUUSEIDATE,apintCounter) <> "") AND _
					(agstrTblData(COL_HANEIDATE,apintCounter)>=agstrTblData(COL_SYUUSEIDATE,apintCounter)) _
				   ) OR _
				   ((isnull(agstrTblData(COL_TOUROKUDATE,apintCounter))=True OR agstrTblData(COL_TOUROKUDATE,apintCounter) = "") AND _
					(isnull(agstrTblData(COL_SYUUSEIDATE,apintCounter))=True OR agstrTblData(COL_SYUUSEIDATE,apintCounter) = "") _
				   ) then
					apstrMode = "済"
					if isNull(agstrTblData(COL_CHK,apintCounter)) and isNull(agstrTblData(COL_TIKUTANKA,apintCounter)) and isNull(agstrTblData(COL_TENPOTANKA,apintCounter)) then
						agstrColor = "DarkGray"
					else
						agstrColor = "Khaki"
					end if
				else
					apstrMode = "更新"
				end if
				apstrFont = ""
				apstrFontE= ""
				if cint(agstrTblData(COL_SOUBAKBN,apintCounter))<>cint(agstrTblData(COL_G_SOUBAHINKBN,apintCounter)) and apstrMode = "更新" then
					apstrFont = "<font color='red'>"
					apstrFontE= "</font>"
				end if			
			end if

			'モードを設定
			'修正日付が入っていなくて登録日付が入っていれば登録日付
			'修正日付が入っていれば　　　　　　　　　　　　修正日付
			if (agstrTblData(COL_SYUUSEIDATE,apintCounter) = "") or _
				(isnull(agstrTblData(COL_SYUUSEIDATE,apintCounter)) = true) then
				apstrHenko = cfSetSpace(left(agstrTblData(COL_TOUROKUDATE,apintCounter),10))
			else
				apstrHenko = cfSetSpace(left(agstrTblData(COL_SYUUSEIDATE,apintCounter),10))
			end if
			
		' add-sta 2010/01/26 by Y.Ikematsu 
			''品質・価格非公開ﾌﾗｸﾞを設定する
			call afGetOpenFlg(agstrTblData(COL_INFO_DISP_FLG,apintCounter),_
					          aglngKigyo, _
					          agstrTblData(COL_MAKER_CD,apintCounter), _
					          agstrTblData(COL_MAKER_PRIVATECD,apintCounter), _
					          agstrTblData(COL_COMITEM_CD,apintCounter),_
					          agstrTblData(COL_FDBFLG,apintCounter))
		' add-end 2010/01/26 by Y.Ikematsu 
			
%>
		<tr>
			<td height="1px" colspan="8" bgcolor="<% = MASTER_TABLE_TITLE %>">
			</td>
		</tr>
		<tr height="17px">
			<!--モード-->
			<td bgcolor="<% = agstrColor %>" ALIGN="center">
				<%= apstrMode %></td>
			<!--変更日-->
			<td bgcolor="<% = agstrColor %>" ALIGN="center">
				<%= right(apstrHenko,8) %></td>
			<!--取扱開始日-->
		<%'取扱開始日 = 業者取扱開始日 Or 承認済み の時は文字色変更無し
		If agstrTblData(COL_TORIKAISIDATE,apintCounter) = agstrTblData(P_CON_G_TORIKAISIDATE,apintCounter) Or apstrMode = "済" Then%>
			<td bgcolor="<% = agstrColor %>" ALIGN="center">
				<%= cfSetSpace(right(agstrTblData(COL_TORIKAISIDATE,apintCounter),8)) %></td>
		<%Else%>
			<td bgcolor="<% = agstrColor %>" ALIGN="center">
				<font color="red"><%= cfSetSpace(right(agstrTblData(P_CON_G_TORIKAISIDATE,apintCounter),8)) %></font></td>
		<%End If%>
			<!--業者相場品区分-->
<%	if apstrMode <> "更新" or apstrSouba = apstrGSouba then	%>
			<td bgcolor="<% = agstrColor %>" ALIGN="center" rowspan="2">
<%  else %>
			<td bgcolor="<% = agstrColor %>" ALIGN="center">
<%  end if %>
				<%=apstrFont%><%= cfSetSpace(apstrSouba) %><%=apstrFontE%></td>
			<!--企業食材コード-->
			<td bgcolor="<% = agstrColor %>" ALIGN="right">
<%	if apstrMode = "新規" then 
				'企業食材ﾏｽﾀに存在しているか？
				if (isNull(agstrTblData(COL_K_SYOKUZAINM,apintCounter))) then	
					'存在→地区単価・店舗単価設定可
					apstrTankaFlg = 1
				else
					'未存在→地区単価・店舗単価設定不可
					apstrTankaFlg = 0
				end if%>
				<a href="JavaScript:asOpenWin('<%=aglngKigyo%>',
											  '<%=cfSetSpace(agstrTblData(COL_K_SYOKUZAICD,apintCounter))%>',
											  '<%=agstrTblData(COL_GYOSYACD,apintCounter)%>',
											  '<%=agstrTblData(COL_G_SYOKUZAICD,apintCounter)%>',
											  '<%=agstrTblData(COL_SYOKUZAIID,apintCounter)%>',
											  '<%=apstrTankaFlg%>');">
				<%'企業食材CDが入力されているかどうか%>
				<%If agstrTblData(COL_K_SYOKUZAICD,apintCounter) <> "" Then%>
					<%= cfSetSpace(agstrTblData(COL_K_SYOKUZAICD,apintCounter))  %>
				<%Else%>
					【未設定】
				<%End If%>
				</a>
<%	else
		if  apstrMode = "更新"	then	
				'企業食材ﾏｽﾀに存在しているか？
				if (isNull(agstrTblData(COL_K_SYOKUZAINM,apintCounter)) and not isNull(agstrTblData(COL_CHK,apintCounter))) then	
					'存在→地区単価・店舗単価設定可
					apstrTankaFlg = 1
				else
					'未存在→地区単価・店舗単価設定不可
					apstrTankaFlg = 0
				end if%>
				<a href="JavaScript:asOpenWin('<%=aglngKigyo%>',
											  '<%=cfSetSpace(agstrTblData(COL_K_SYOKUZAICD,apintCounter))%>',
											  '<%=agstrTblData(COL_GYOSYACD,apintCounter)%>',
											  '<%=agstrTblData(COL_G_SYOKUZAICD,apintCounter)%>',
											  '<%=agstrTblData(COL_SYOKUZAIID,apintCounter)%>',
											  '0');">
				<%= cfSetSpace(agstrTblData(COL_K_SYOKUZAICD,apintCounter))  %>
				</a>
<%		else	%>
				<%= cfSetSpace(agstrTblData(COL_K_SYOKUZAICD,apintCounter)) %>
<%		end if
	end if %>				

			<!--企業食材名-->
			<td bgcolor="<% = agstrColor %>" ALIGN="left" colspan="6" valign="top">
<%
	'とりあえず企業情報をｾｯﾄ
	apstrTankaKaisi = agstrTblData(COL_K_NEWTANKADATE,apintCounter)
	apcutHTanka = agstrTblData(COL_K_H_TANKA,apintCounter)
	apcurHNTanka = agstrTblData(COL_K_NH_TANKA,apintCounter)
	apcurTTanka = agstrTblData(COL_K_T_TANKA,apintCounter)
	apcurTNTanka = agstrTblData(COL_K_NT_TANKA,apintCounter)
	apstrSyokuzaiNm = agstrTblData(COL_K_SYOKUZAINM,apintCounter)
	apstrDaibunrui = agstrTblData(COL_K_DAIBUNRUINM,apintCounter)
	apstrDaibunruiCd = agstrTblData(COL_K_DAIBUNRUICD,apintCounter)
	apstrChubunrui = agstrTblData(COL_K_CHUBUNRUINM,apintCounter)
	apstrChubunruiCd = agstrTblData(COL_K_CHUBUNRUICD,apintCounter)
	apstrTani = agstrTblData(COL_K_TANKANM,apintCounter)
'' add-sta 2005/08/18 by H.Abe 
	' 旧単価適用区分として店舗旧単価適用区分を設定
	apstrTankaTekiyouKbn = CStr(agstrTblData(COL_K_T_TANKA_KBN, apintCounter))
	' 新単価適用区分として店舗新単価適用区分を設定
	apstrNTankaTekiyouKbn = CStr(agstrTblData(COL_K_NT_TANKA_KBN, apintCounter))
'' add-end 2005/08/18 by H.Abe 

	' 修正日付が未設定ならば登録日付の値を比較日付として設定
	if agstrTblData(COL_SYUUSEIDATE,apintCounter)="" or isNull(agstrTblData(COL_SYUUSEIDATE,apintCounter)) then
		apstrHikakuDate = agstrTblData(COL_TOUROKUDATE,apintCounter)	'登録日付
	else
		apstrHikakuDate = agstrTblData(COL_SYUUSEIDATE,apintCounter)	'修正日付
	end if
	
	' モード判定用の企業食材CDがNULLまたは取得した比較日付が企業反映日付よりも未来ならば業者側の情報を取得
	if isNull(agstrTblData(COL_CHK,apintCounter)) or apstrHikakuDate > agstrTblData(COL_HANEIDATE,apintCounter) then
		apstrTankaKaisi = agstrTblData(COL_G_NEWTANKADATE,apintCounter)
		apcutHTanka = agstrTblData(COL_G_H_TANKA,apintCounter)
		apcurHNTanka = agstrTblData(COL_G_NH_TANKA,apintCounter)
		apcurTTanka = agstrTblData(COL_G_T_TANKA,apintCounter)
		apcurTNTanka = agstrTblData(COL_G_NT_TANKA,apintCounter)
		apstrTani = agstrTblData(COL_G_TANKANM,apintCounter)
'' add-sta 2005/08/18 by H.Abe 
		' 旧単価適用区分として業者店舗旧単価適用区分を設定
		apstrTankaTekiyouKbn = CStr(agstrTblData(COL_G_T_TANKA_KBN, apintCounter))
		' 新単価適用区分として業者店舗新単価適用区分を設定
		apstrNTankaTekiyouKbn = CStr(agstrTblData(COL_G_NT_TANKA_KBN, apintCounter))
'' add-end 2005/08/18 by H.Abe 
		' 委任フラグがオンまたはモード判定用の企業食材CDがNULLならば
		if cint(agstrTblData(COL_ININFLG,apintCounter)) = 1 or isNull(agstrTblData(COL_CHK,apintCounter)) then
			apstrSyokuzaiNm = agstrTblData(COL_GK_SYOKUZAINM,apintCounter)
			apstrDaibunrui = agstrTblData(COL_G_DAIBUNRUINM,apintCounter)
			apstrDaibunruiCd = agstrTblData(COL_G_DAIBUNRUICD,apintCounter)
			apstrChubunrui = agstrTblData(COL_G_CHUBUNRUINM,apintCounter)
			apstrChubunruiCd = agstrTblData(COL_G_CHUBUNRUICD,apintCounter)
		end if			
	end if

'' add-sta 2005/08/18 by H.Abe
	' 単価適用区分から店舗単価を計算
	apcurCalcTTanka = afCalcTenpoTanka(apcutHTanka, apcurTTanka, apstrTankaTekiyouKbn)
	' 新単価適用区分から新店舗単価を計算
	apcurCalcNTTanka = afCalcTenpoTanka(apcurHNTanka, apcurTNTanka, apstrNTankaTekiyouKbn)
'' add-end 2005/08/18 by H.Abe

	apstrFontColor = ""
	apstrFontColorE= ""
	' 更新モードでかつ中分類コードがNULLでないならば
	if apstrMode = "更新" and not isNull(agstrTblData(COL_K_CHUBUNRUICD,apintCounter)) then
		' M_業者食材テーブルとM_企業食材テーブルの企業食材名称が異なっており、かつ、委任フラグがオンならば
		if agstrTblData(COL_GK_SYOKUZAINM,apintCounter)<>agstrTblData(COL_K_SYOKUZAINM,apintCounter) and _
		   agstrTblData(COL_ININFLG,apintCounter) = "1" then
			apstrFontColor = "<font color='red'>"
			apstrFontColorE= "</font>"
		end if
	end if
%>
				<%=apstrFontColor%><%= cfSetSpace(apstrSyokuzaiNm) %><%=apstrFontColorE%></td>
			<!--規格-->
			<td bgcolor="<% = agstrColor %>" ALIGN="left" colspan="2" valign="top">
				<%= cfSetSpace(agstrTblData(COL_KIKAKUNM,apintCounter)) %></td>
<%
	apstrFontColor = ""
	apstrFontColorE= ""
	' 更新モードでかつ中分類コードがNULLでないならば
	if apstrMode = "更新" and not isNull(agstrTblData(COL_K_CHUBUNRUICD,apintCounter)) then
		' 単価単位CDと業者単価単位CDが異なっているならば
		if cstr(agstrTblData(COL_K_TANKACD,apintCounter))<>cstr(agstrTblData(COL_G_TANKACD,apintCounter)) then
			apstrFontColor = "<font color='red'>"
			apstrFontColorE= "</font>"
		end if
	end if
%>
			<!--単価単位-->
			<td bgcolor="<% = agstrColor %>" ALIGN="left" colspan="2" valign="top">
				<%=apstrFontColor%><%= cfSetSpace(apstrTani) %><%=apstrFontColorE%></td>
<%
	apstrFontColor = ""
	apstrFontColorE= ""
	' 更新モードでかつ中分類コードがNULLでないならば
	if apstrMode = "更新" and not isNull(agstrTblData(COL_K_CHUBUNRUICD,apintCounter)) then
		' 本部単価と業者本部単価が異なっているならば
		if agstrTblData(COL_K_H_TANKA,apintCounter)<>agstrTblData(COL_G_H_TANKA,apintCounter) then
			apstrFontColor = "<font color='red'>"
			apstrFontColorE= "</font>"
		end if
	end if
%>
			<!--本部単価-->
			<td bgcolor="<% = agstrColor %>" ALIGN="right">
				<%=apstrFontColor%><%= FormatNumber(cfSetZero(apcutHTanka),2,-1) %><%=apstrFontColorE%></td>
<%
	apstrFontColor = ""
	apstrFontColorE= ""
	' 更新モードでかつ中分類コードがNULLでないならば
	if apstrMode = "更新" and not isNull(agstrTblData(COL_K_CHUBUNRUICD,apintCounter)) then
		' 店舗単価と業者店舗単価が異なっているならば
		if agstrTblData(COL_K_T_TANKA,apintCounter)<>agstrTblData(COL_G_T_TANKA,apintCounter) then
			apstrFontColor = "<font color='red'>"
			apstrFontColorE= "</font>"
		end if
	end if
%>
			<!--店舗単価-->
			<td bgcolor="<% = agstrColor %>" ALIGN="right">
				<%=apstrFontColor%><%= FormatNumber(cfSetZero(apcurCalcTTanka),2,-1) %><%=apstrFontColorE%></td>
<!-- add-sta 2005/08/18 by H.Abe -->
<%	apstrFontColor = ""
	apstrFontColorE= ""
%>			<!-- 旧単価適用区分 -->
			<td bgcolor="<% = agstrColor %>" ALIGN="right">
				<%=apstrFontColor%>
				<%= FormatNumber(cfSetZero(apcurTTanka),2,-1) %>
			<%	If apstrTankaTekiyouKbn = "0" Then %>
				(UP率(%))
			<%	ElseIf apstrTankaTekiyouKbn = "1" Then %>
				(UP金額)
			<%	Else %>
				(固定金額)
			<%	End If %>
				<%=apstrFontColorE%>
			</td>
<!-- add-end 2005/08/18 by H.Abe -->


<%
'' add-sta 2009/11/02 by Y.Ikematsu
			'商品情報ボタン表示/非表示設定
			apstrInfoBtnDisplayFlg = "display:none"
			if cint(agintSafeofFoodUseKbn) = 1 and not isNull(agstrTblData(COL_INFO_DISP_FLG,apintCounter)) = true then
				apstrInfoBtnDisplayFlg = "display:"
			else
				apstrInfoBtnDisplayFlg = "display:none"
			end if						
			
			if not isNull(agstrTblData(COL_INFO_DISP_FLG,apintCounter)) then
%>
			<td bgcolor="<% = agstrColor %>" ALIGN="center" rowspan="2" style="<% = apstrInfoDisplayFlg %>">
				<SPAN style="cursor:hand">
				<img SRC="images/imgShohin.gif" 
					 name="<%="imgShohinInfo" & apintCounter%>"
					 alt="商品情報" 
					 onmouseover="if(document.<%="imgShohinInfo" & apintCounter%>.disabled == false){document.<%="imgShohinInfo" & apintCounter%>.src='images/imgShohin_on.gif';}"
					 onmouseout="if(document.<%="imgShohinInfo" & apintCounter%>.disabled == false){document.<%="imgShohinInfo" & apintCounter%>.src='images/imgShohin.gif';}"
					 style="<% = apstrInfoBtnDisplayFlg %>" border="0" height="40" width="40"
					 onclick="asDetWindowOpen(<%= agstrTblData(COL_INFO_DISP_FLG,apintCounter) %>,
											  '<%= agstrTblData(COL_MAKER_CD,apintCounter) %>',
											  '<%= agstrTblData(COL_MAKER_PRIVATECD,apintCounter) %>',
											  '<%= agstrTblData(COL_COMITEM_CD,apintCounter) %>',
											  '<%= agstrTblData(COL_ITF_CD,apintCounter) %>',
											  '<%= agstrTblData(COL_FDBFLG,apintCounter) %>',
											  '<%= agstrTblData(COL_OWNREGISTFLG,apintCounter) %>',
											  '<%= aphidflgSecretHin %>',
											  '<%= aphidflgSecretKak %>')">
				</span>
			</td>
<%
			else
%>			
			<td bgcolor="<% = agstrColor %>" ALIGN="center" rowspan="2" style="<% = apstrInfoDisplayFlg %>">&nbsp;</td>			
<%			
			end if			
'' add-end 2009/11/02 by Y.Ikematsu
%>

			<!--更新-->
		</tr>
		<tr height="18px">
			<td bgcolor="<% = agstrColor %>" align="center">
				<input type="checkbox" name="chkSentaku<%=apintCounter%>" value="<%= cfSetSpace(agstrTblData(COL_G_SYOKUZAICD,apintCounter)) %>" <%'新規ですでに企業食材ﾏｽﾀに存在しているものと、"済"のものはﾁｪｯｸできないようにする
					if (agstrTblData(COL_K_SYOKUZAINM,apintCounter)<>"" and isNull(agstrTblData(COL_CHK,apintCounter))) or _
					   (isNull(agstrTblData(COL_K_SYOKUZAINM,apintCounter)) and (not isNull(agstrTblData(COL_HANEIDATE,apintCounter)) Or agstrTblData(COL_HANEIDATE,apintCounter)<>"")) or _
					   (apstrMode = "済") or (cint(agstrTblData(COL_G_SOUBAHINKBN,apintCounter))=2 and cint(agstrTblData(COL_SOUBASIYOUKBN,apintCounter))=0) _
					   or (not isNull(agstrTblData(COL_CHK,apintCounter)) and cint(agstrTblData(COL_ININFLG,apintCounter))=1 and cint(agstrTblData(COL_G_DAIBUNRUICD,apintCounter))=0) or _
					   (isNull(agstrTblData(COL_CHK,apintCounter)) and cint(agstrTblData(COL_G_DAIBUNRUICD,apintCounter))=0) or _
					   agstrTblData(COL_K_SYOKUZAICD,apintCounter) = "" then %> disabled <% end if %>>
			</td>
			<!--更新日-->
			<td bgcolor="<% = agstrColor %>" ALIGN="center">
				<%= cfSetSpace(mid(agstrTblData(COL_HANEIDATE,apintCounter),3,8)) %></td>
			<!--取扱終了日-->
		<%'取扱終了日 = 業者取扱終了日 Or 承認済み の時は文字色変更無し
		If agstrTblData(COL_TORIENDDATE,apintCounter) = agstrTblData(P_CON_G_TORIENDDATE,apintCounter) Or apstrMode = "済" Then%>
			<td bgcolor="<% = agstrColor %>" ALIGN="center">
				<% if agstrTblData(COL_TORIENDDATE,apintCounter) <> "9999/99/99" then %>
					<%= cfSetSpace(right(agstrTblData(COL_TORIENDDATE,apintCounter),8)) %>
				<% else %>　	<% end if %></td>
		<%Else%>
			<td bgcolor="<% = agstrColor %>" ALIGN="center">
				<font color="red">
				<% if agstrTblData(P_CON_G_TORIENDDATE,apintCounter) = "9999/99/99" then %>
					<!--<%= cfSetSpace(right(agstrTblData(COL_TORIENDDATE,apintCounter),8)) %>-->
					設定なし
				<% else %><%= cfSetSpace(right(agstrTblData(P_CON_G_TORIENDDATE,apintCounter),8)) %><% end if %></font></td>
		<%End If%>
<%	' 更新モードでかつ相場品区分と業者相場品区分が異なっているならば
	if apstrSouba <> apstrGSouba AND apstrMode = "更新" then	%>
			<!--業者相場品区分-->
			<td bgcolor="<% = agstrColor %>" ALIGN="center">
				<%=apstrFont%><%= cfSetSpace(apstrGSouba) %><%=apstrFontE%></td>
<%	end if	%>
			<!--仕入先名-->
			<td bgcolor="<% =agstrColor %>" ALIGN="left" valign="top">
				<%= cfSetSpace(agstrTblData(COL_GYOSYANAME,apintCounter)) %></td>
<%
	apstrFontColor = ""
	apstrFontColorE= ""
	' 更新モードでかつ中分類コードがNULLでないならば
	if apstrMode = "更新" and not isNull(agstrTblData(COL_K_CHUBUNRUICD,apintCounter)) then
		' M_企業食材テーブルとM_業者食材テーブルの大分類CDが異なっているならば
		if cstr(agstrTblData(COL_K_DAIBUNRUICD,apintCounter))<>cstr(agstrTblData(COL_G_DAIBUNRUICD,apintCounter)) and _
		   agstrTblData(COL_ININFLG,apintCounter) = "1" then
			apstrFontColor = "<font color='red'>"
			apstrFontColorE= "</font>"
		end if
	end if
%>	
			<!--大分類-->
			<td bgcolor="<% = agstrColor %>" ALIGN="left" colspan="4" valign="top">
				<%=apstrFontColor%><%= cfSetSpace(apstrDaibunrui)  %><%=apstrFontColorE%>
				<input name="hidDaibunrui<%=apintCounter%>" type="hidden" value="<%= cfSetSpace(apstrDaibunruiCd)  %>"></td>
<%
	apstrFontColor = ""
	apstrFontColorE= ""
	' 更新モードでかつ中分類コードがNULLでないならば
	if apstrMode = "更新" and not isNull(agstrTblData(COL_K_CHUBUNRUICD,apintCounter)) then
		' M_企業食材テーブルとM_業者食材テーブルの中分類CDが異なっているならば
		if cstr(agstrTblData(COL_K_CHUBUNRUICD,apintCounter))<>cstr(agstrTblData(COL_G_CHUBUNRUICD,apintCounter)) and _
		   agstrTblData(COL_ININFLG,apintCounter) = "1" then
			apstrFontColor = "<font color='red'>"
			apstrFontColorE= "</font>"
		end if
	end if
%>	
			<!--中分類-->
			<td bgcolor="<% = agstrColor %>" ALIGN="left" colspan="4" valign="top">
				<%=apstrFontColor%><%= cfSetSpace(apstrChubunrui)  %><%=apstrFontColorE%>
				<input name="hidChubunrui<%=apintCounter%>" type="hidden" value="<%= cfSetSpace(apstrChubunruiCd)  %>"></td>
<%
	apstrFontColor = ""
	apstrFontColorE= ""
	' 更新モードでかつ中分類コードがNULLでないならば
	if apstrMode = "更新" and not isNull(agstrTblData(COL_K_CHUBUNRUICD,apintCounter)) then
		' 新単価開始日と業者新単価開始日が異なっているならば
		if agstrTblData(COL_K_NEWTANKADATE,apintCounter)<>agstrTblData(COL_G_NEWTANKADATE,apintCounter) then
			apstrFontColor = "<font color='red'>"
			apstrFontColorE= "</font>"
		end if
	end if
%>			<!--単価開始日-->
			<td bgcolor="<% = agstrColor %>" ALIGN="center" colspan="2">
				<% if apstrTankaKaisi <> "9999/99/99" then %>
					<%=apstrFontColor%><%= cfSetSpace(mid(apstrTankaKaisi,3,8)) %><%=apstrFontColorE%>
				<% else %>　	<% end if %>
			</td>
<%
	apstrFontColor = ""
	apstrFontColorE= ""
	' 更新モードでかつ中分類コードがNULLでないならば
	if apstrMode = "更新" and not isNull(agstrTblData(COL_K_CHUBUNRUICD,apintCounter)) then
		' 本部新単価と業者本部新単価が異なっているならば
		if agstrTblData(COL_K_NH_TANKA,apintCounter)<>agstrTblData(COL_G_NH_TANKA,apintCounter) then
			apstrFontColor = "<font color='red'>"
			apstrFontColorE= "</font>"
		end if
	end if
%>			<!--本部新単価-->
			<td bgcolor="<% = agstrColor %>" ALIGN="right">
				<%=apstrFontColor%><%= FormatNumber(cfSetZero(apcurHNTanka),2,-1) %><%=apstrFontColorE%></td>
<%
	apstrFontColor = ""
	apstrFontColorE= ""
	' 更新モードでかつ中分類コードがNULLでないならば
	if apstrMode = "更新" and not isNull(agstrTblData(COL_K_CHUBUNRUICD,apintCounter)) then
		' 店舗新単価と業者店舗新単価が異なっているならば
		if agstrTblData(COL_K_NT_TANKA,apintCounter)<>agstrTblData(COL_G_NT_TANKA,apintCounter) then
			apstrFontColor = "<font color='red'>"
			apstrFontColorE= "</font>"
		end if
	end if
%>			<!--店舗新単価-->
			<td bgcolor="<% = agstrColor %>" ALIGN="right">
				<%=apstrFontColor%><%= FormatNumber(cfSetZero(apcurCalcNTTanka),2,-1) %><%=apstrFontColorE%>
		<!--ﾓｰﾄﾞ-->
		<input type="hidden" name="hidMode<%=apintCounter%>" value="<%= apstrMode %>"></td>
<!-- add-sta 2005/08/18 by H.Abe -->
<%	apstrFontColor = ""
	apstrFontColorE= ""
%>			<td bgcolor="<% = agstrColor %>" ALIGN="right">
				<%=apstrFontColor%>
				<%= FormatNumber(cfSetZero(apcurTNTanka),2,-1) %>
			<%	If apstrNTankaTekiyouKbn = "0" Then %>
				(UP率(%))
			<%	ElseIf apstrNTankaTekiyouKbn = "1" Then %>
				(UP金額)
			<%	Else %>
				(固定金額)
			<%	End If %>
				<%=apstrFontColorE%>
			</td>
<!-- add-end 2005/08/18 by H.Abe -->
		</tr>
<%
		next
'項目追加によるレイアウト修正 by yamamura 2001/10/04 ---e

%>
	</table>
	</center>
	
<%
		for apintCounter = 0 to ubound(agstrTblData,2)
			
%>
		<input type="hidden" name="hidGyosyaCd<%=apintCounter%>" value="<%= cfSetSpace(agstrTblData(COL_GYOSYACD,apintCounter)) %>">
		<!--企業食材ｺｰﾄﾞ-->
		<input type="hidden" name="hidKigyoSyokuzaiCd<%=apintCounter%>" value="<%= agstrTblData(COL_K_SYOKUZAICD,apintCounter) %>">
<%
		next
%>



		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="hidTotalData" value="<% = aglngTotalData %>">
		<input type="hidden" name="hidHyoujiKensu" value="<% = agintHyoujiKensu %>">
		<input type="hidden" name="hidPhase" value="<% = agintPhase %>">
		<input type="hidden" name="hidFrom" value="<% = agstrFrom %>">
		<input type="hidden" name="hidTo" value="<% = agstrTo %>">
		<input type="hidden" name="selShiiresaki" value="<% = agstrSiireCd %>">
		<input type="hidden" name="hidSearchTime" value="<% = agstrSearchTime %>">
		<input type="hidden" name="hidUpFlg">
		<input type="hidden" name="hidIkkatu" value="0">
		<input type="hidden" name="hidKeusu">
		<input type="hidden" name="hidKensakuHoukou">
	</form>
<%
end sub
%>

<%
function afKoushinData()
'************************************************************************
'*  関数名　　: function afKoushinData()
'*  版数　　　: 001
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 林田
'*　　　　　　: 2011/01/06 Rev 11.1.6 業者取扱開始日/終了日の追加 by 神田
'************************************************************************

Dim apstrSysDate		'システム日付
Dim apintIndex			'ループカウンタ
Dim aplngReccnt			'レコードカウント
Dim apblnResult

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afKoushinData=0

	'更新日付セット
	apstrSysDate = cfSetDatetime()
	
	for apintIndex=0 to Request("hidKeusu")-1
		if Request("chkSentaku" & apintIndex) <> "" then

			'データ存在チェック
			agstrSql = " SELECT" & _
					   " 企業CD" & _
					   " FROM M_業者企業食材" & _
					   " WHERE ((企業CD=" & aglngKigyo & ")" & _
					   " AND (業者CD=" & Request("hidGyosyaCd" & apintIndex) & ")" & _
					   " AND (業者食材CD='" & Request("chkSentaku" & apintIndex) & "'))" 

			if cfGetSearchData(agstrSql,aplngReccnt,true) <> SQL_SUCCESS then
				afKoushinData=100
				aglngSyokuzaiCd=Request("chkSentaku" & apintIndex)
				exit function
			end if
			
			'データベース接続
			if cfConnectDatabase = false then	'DB接続
				afKoushinData=200
				exit function
			end if
			
			objConn.BeginTrans

			'**********************************************
			' 追加:新規の場合は、企業食材にも初期値を登録する
			'**********************************************

			if Request("hidMode" & apintIndex) = "新規" then

				'**********************************************
				' 同じ食材ｺｰﾄﾞが選択された場合は、
				' はじめだけﾏｽﾀに更新し、それ以降は更新しない
				'**********************************************

				agstrSql = " SELECT" & _
						   " 企業CD" & _
						   " FROM M_企業食材" & _
						   " WHERE (企業CD=" & aglngKigyo & ")" & _
						   " AND (企業食材CD='" & Request("hidKigyoSyokuzaiCd" & apintIndex) & "')" 

				apblnResult = cfGetSearchData(agstrSql,aplngReccnt,false)

				if (apblnResult = SQL_DATA_NONE) or (apblnResult = SQL_DATA_DEL) then 

'項目追加による修正 2001/10/04 by yamamura ----s				
					agstrSql =" INSERT INTO M_企業食材 (" & _
							  " 企業CD,企業食材CD,企業食材名称,企業食材ｶﾅ名称" & _
							  ",新仕入先開始日,旧食材ID,調理倍率,大分類CD,中分類CD,ﾕｰｻﾞID,更新日付" & _
							  " )" & _
							  " SELECT 企業CD,企業食材CD,企業食材名称,企業食材ｶﾅ名称" & _
							  ",'9999/99/99',食材ID,1," & Request("hidDaibunrui" & apintIndex) & _
							  "," & Request("hidChubunrui" & apintIndex) & ",'" & agstrYuzaID & "','" & apstrSysDate & "'" & _
							  " FROM M_業者企業食材" & _
						      " WHERE (企業CD=" & aglngKigyo & ")" & _
						      " AND (業者CD=" & Request("hidGyosyaCd" & apintIndex) & ")" & _
						      " AND (業者食材CD='" & Request("chkSentaku" & apintIndex) & "')" & _
						      " AND (企業食材CD='" & Request("hidKigyoSyokuzaiCd" & apintIndex) & "')" 
'検索押下時間追加 2002/03/20 by yamamura ---s

					agstrSql = agstrSql & " AND (CASE WHEN M_業者企業食材.修正日付 Is Not Null OR M_業者企業食材.修正日付 <> '' " & _
									      " THEN M_業者企業食材.修正日付 ELSE M_業者企業食材.登録日付 END) < ='" & agstrSearchTime & "' "
					agstrSql = agstrSql & " AND M_業者企業食材.大分類CD <> 0 "
	
'検索押下時間追加 2002/03/20 by yamamura ---e
'項目追加による修正 2001/10/04 by yamamura ----e				
			
					objConn.execute(agstrSql)

					'エラーチェック
					if err<>0 then
						'エラー有り
						objConn.RollbackTrans
						afKoushinData=err
						exit for
					end if

				end if

			end if


			if (Request("hidMode" & apintIndex) = "新規" and (apblnResult = SQL_DATA_NONE or apblnResult = SQL_DATA_DEL)) or Request("hidMode" & apintIndex) <> "新規" then
			'データが存在していたら、UPDATEする	
			'項目追加 2002/03/14 by yamamura ---s
				agstrSql = " UPDATE M_業者企業食材 SET"
				agstrSql = agstrSql & " 相場品区分         = 業者相場品区分"
				agstrSql = agstrSql & ",新単価開始日       = 業者新単価開始日"
				agstrSql = agstrSql & ",本部旧売価         = 業者本部旧売価"
				agstrSql = agstrSql & ",本部新売価         = 業者本部新売価"
				agstrSql = agstrSql & ",店舗旧売価         = 業者店舗旧売価"
				agstrSql = agstrSql & ",店舗新売価         = 業者店舗新売価"
'' add-sta 2005/08/18 by H.Abe
				agstrSql = agstrSql & ",店舗旧単価適用区分 = 業者店舗旧単価適用区分"
				agstrSql = agstrSql & ",店舗新単価適用区分 = 業者店舗新単価適用区分"
'' add-end 2005/08/18 by H.Abe
				agstrSql = agstrSql & ",単価単位           = 業者単価単位"
				agstrSql = agstrSql & ",発注入数           = 業者発注入数"
				agstrSql = agstrSql & ",発注単位           = 業者発注単位"
				agstrSql = agstrSql & ",消費税区分         = 業者消費税区分"
				agstrSql = agstrSql & ",発注区分           = 業者発注区分"
				agstrSql = agstrSql & ",物流区分           = 業者物流区分"
				agstrSql = agstrSql & ",新二次店開始日     = 業者新二次店開始日"
				agstrSql = agstrSql & ",二次店仕入先CD     = 業者二次店仕入先CD"
				agstrSql = agstrSql & ",新二次店仕入先CD   = 業者新二次店仕入先CD"
				agstrSql = agstrSql & ",企業反映ﾕｰｻﾞID='" & agstrYuzaID  & "'"
				agstrSql = agstrSql & ",企業反映日付='" & apstrSysDate & "'"
'add-sta 2011/01/06 by Y.Kanda
				agstrSql = agstrSql & ",取扱開始日		   = 業者取扱開始日"
				agstrSql = agstrSql & ",取扱終了日		   = 業者取扱終了日"
'add-end 2011/01/06 by Y.Kanda
				agstrSql = agstrSql & " FROM M_業者企業食材 LEFT JOIN M_企業仕入先 "
				agstrSql = agstrSql & " ON M_業者企業食材.企業CD = M_企業仕入先.企業CD "
				agstrSql = agstrSql & " AND M_業者企業食材.業者CD = M_企業仕入先.仕入先CD "
				agstrSql = agstrSql & " LEFT JOIN M_企業食材 企業食材 ON"
				agstrSql = agstrSql & " M_業者企業食材.食材ID = 企業食材.旧食材ID OR"
				agstrSql = agstrSql & " M_業者企業食材.食材ID = 企業食材.新食材ID "
				agstrSql = agstrSql & " WHERE (M_業者企業食材.企業CD=" & aglngKigyo & ")"
				agstrSql = agstrSql & " AND (業者CD=" & Request("hidGyosyaCd" & apintIndex) & ")"
				agstrSql = agstrSql & " AND (業者食材CD='" & Request("chkSentaku" & apintIndex) & "')" 
 			'項目追加 2002/03/14 by yamamura ---e
'検索押下時間追加 2002/03/20 by yamamura ---s

				agstrSql = agstrSql & " AND (CASE WHEN M_業者企業食材.修正日付 Is Not Null OR M_業者企業食材.修正日付 <> '' " & _
								      " THEN M_業者企業食材.修正日付 ELSE M_業者企業食材.登録日付 END) < ='" & agstrSearchTime & "' "
				
				if Request("hidMode" & apintIndex) <> "新規" then
					agstrSql = agstrSql & " AND ((M_業者企業食材.大分類CD <> 0 and M_企業仕入先.業者委任ﾌﾗｸﾞ=1) or 企業食材.企業食材CD is Null OR M_企業仕入先.業者委任ﾌﾗｸﾞ=0) "
				else
					agstrSql = agstrSql & " AND M_業者企業食材.大分類CD <> 0 "
				end if
				
'検索押下時間追加 2002/03/20 by yamamura ---e
				objConn.execute(agstrSql)

				'エラーチェック
				if err<>0 then
					'エラー有り
					objConn.RollbackTrans
					afKoushinData=err
					exit for
				end if
			end if


			if (Request("hidMode" & apintIndex)) = "更新" then
			
				agstrSql = " UPDATE M_企業食材 SET " & _ 
						   " M_企業食材.企業食材名称 = M_業者企業食材.企業食材名称 " & _
						   ",M_企業食材.企業食材ｶﾅ名称 = M_業者企業食材.企業食材ｶﾅ名称 " & _
						   ",M_企業食材.大分類CD = M_業者企業食材.大分類CD " & _
						   ",M_企業食材.中分類CD = M_業者企業食材.中分類CD " & _
						   ",M_企業食材.ﾕｰｻﾞID='" & agstrYuzaID  & "'" & _
						   ",M_企業食材.更新日付='" & apstrSysDate & "'" & _
						   " FROM M_企業食材 INNER JOIN M_業者企業食材 ON " & _
						   " M_企業食材.企業CD = M_業者企業食材.企業CD " & _
						   " AND M_企業食材.企業食材CD = M_業者企業食材.企業食材CD " & _
						   " INNER JOIN VM_企業仕入先 ON " & _
						   " VM_企業仕入先.企業CD = M_業者企業食材.企業CD " & _
						   " AND VM_企業仕入先.仕入先CD = M_業者企業食材.業者CD " & _
						   " WHERE (M_業者企業食材.企業CD=" & aglngKigyo & ")" & _
						   " AND (M_業者企業食材.業者CD=" & Request("hidGyosyaCd" & apintIndex) & ")" & _
						   " AND (M_業者企業食材.業者食材CD='" & Request("chkSentaku" & apintIndex) & "')" & _
						   " AND (M_業者企業食材.食材ID = M_企業食材.旧食材ID OR " & _
						   "      M_業者企業食材.食材ID = M_企業食材.新食材ID) " & _
						   " AND VM_企業仕入先.業者委任ﾌﾗｸﾞ = 1 " & _
						   " AND (CASE WHEN M_業者企業食材.修正日付 Is Not Null OR M_業者企業食材.修正日付 <> '' " & _
						   " THEN M_業者企業食材.修正日付 ELSE M_業者企業食材.登録日付 END) < ='" & agstrSearchTime & "' " & _
					       " AND M_業者企業食材.大分類CD <> 0 "

				objConn.execute(agstrSql)   
						   
			end if
			
			'エラーチェック
			if err=0 then
				'エラー無し
				objConn.CommitTrans
			else
				'エラー有り
				objConn.RollbackTrans
				afKoushinData=err
				exit for
			end if

		end if
	next

	'データベースクローズ
	call cfCloseDatabase

end function
%>

<%
function afIkkatsuSyonin()
'************************************************************************
'*  関数名　　: function afIkkatsuSyonin()
'*  版数　　　: 001
'*  機能概要　: 一括承認処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/05/31 Ver 001 版数を001とする  by 中本
'************************************************************************
Dim apblnResult
Dim apobjCommand		'ｺﾏﾝﾄﾞ

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afIkkatsuSyonin=0

	'DB接続
	call cfConnectDatabase

	'ｵﾌﾞｼﾞｪｸﾄ生成
	Set apobjCommand = Server.CreateObject ("ADODB.Command")
	
	'M_企業食材&M_業者企業食材一括更新処理
	With apobjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = "PM_企業食材ﾏｽﾀ一括更新"
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("Return_Value",3,4)					'結果戻り値
		.Parameters.Append .CreateParameter("KigyoCd",3,1,,aglngKigyo)			'企業CD
		.Parameters.Append .CreateParameter("UserID",200,1,8,agstrYuzaID)		'ﾕｰｻﾞｰID
'一括更新の条件追加 2002/03/20 by yamamura --- s
		if agstrSiireCd <> "NOSELECT" then
			.Parameters.Append .CreateParameter("numGyosyaCd",3,1,,agstrSiireCd)	'仕入先CD
		else
			.Parameters.Append .CreateParameter("numGyosyaCd",3,1,,0)				'仕入先CD
		end if
			.Parameters.Append .CreateParameter("chrUpdateFrom",200,1,19,agstrFrom & " 00:00:00")		'対象日付From
		if agstrTo < left(agstrSearchTime,10) then
			.Parameters.Append .CreateParameter("chrUpdateTo",200,1,19,agstrTo & " 23:59:59")		'対象日付To
		else
			.Parameters.Append .CreateParameter("chrUpdateTo",200,1,19,agstrSearchTime)				'検索開始時間
		end if
		.Parameters.Append .CreateParameter("numSerchKbn",3,1,,agintPhase)			'検索条件(2:新規,3:更新,4:新規＆更新)
		.Parameters.Append .CreateParameter("numBootKbn",3,1,,0)					'起動区分(0:画面)
'一括更新の条件追加 2002/03/20 by yamamura --- e		
		
		'実行
		.Execute
		'実行結果セット（成功時：0）
		afIkkatsuSyonin = .Parameters("Return_Value").Value
		
	End With

	'ｵﾌﾞｼﾞｪｸﾄ解放
	Set apobjCommand = Nothing
	
	'DB接続解除
	call cfCloseDatabase


end function
%>
<%
function afMisyoriChk(xValue,xGyosyaNm,xValueZen)
'************************************************************************
'*  関数名　　: function afMisyoriChk() 
'*  版数　　　: 001
'*  機能概要　: 未処理分確認
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/15 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintCnt
Dim xTemp()
	afMisyoriChk = false
	
	if agstrSiireCd <> "NOSELECT" then
		agstrSql = " SELECT 業者食材CD,仕入先略称 " & _
				   " FROM M_業者企業食材 INNER JOIN M_仕入先 " & _
				   " ON M_業者企業食材.業者CD = M_仕入先.仕入先CD " & _
				   " WHERE (M_業者企業食材.企業CD=" & aglngKigyo & ") AND" & _
				   " ((M_業者企業食材.企業反映日付 Is NULL OR M_業者企業食材.企業反映日付 = '')" & _
				   " OR" & _ 
				   "  ((M_業者企業食材.修正日付 Is Null OR M_業者企業食材.修正日付 = '') AND" & _
				   "   (M_業者企業食材.企業反映日付 < M_業者企業食材.登録日付) " & _
				   "  )" & _
				   " OR" & _
				   "  ((M_業者企業食材.修正日付 Is Not Null OR M_業者企業食材.修正日付 <> '') AND" & _
				   "   (M_業者企業食材.企業反映日付 < M_業者企業食材.修正日付) " & _
				   "  ))" 
		agstrSql = agstrSql & " AND M_業者企業食材.業者CD=" & agstrSiireCd 
		select case cfMkArraySearchData(agStrSql,apintCnt,xTemp,True)
		case SQL_NG
		'エラー
'' add-sta 2009/11/02 by Y.Ikematsu
			call csOutputLogTxt(err.number, "afMisyoriChk(meisai.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gmf420")
'' add-end 2009/11/02 by Y.Ikematsu
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			xValue = 0
			agstrSql = " SELECT 仕入先略称 " & _
					   " FROM M_仕入先 " & _
					   " WHERE 仕入先CD=" & agstrSiireCd 
			select case cfGetSearchData(agstrSql,xGyosyaNm,True)
			case SQL_NG
			'エラー
'' add-sta 2009/11/02 by Y.Ikematsu
				call csOutputLogTxt(err.number, "afMisyoriChk(meisai.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gmf420")
'' add-end 2009/11/02 by Y.Ikematsu
				exit function
			case SQL_DATA_NONE
			'検索データ無し
				exit function
			end select
		case SQL_SUCCESS
			xValue = apintCnt
			xGyosyaNm =  xTemp(1,0)
		end select
	else
		xValue = 0
		xGyosyaNm = ""
	end if
	

	agstrSql = " SELECT count(業者食材CD) " & _
			   " FROM M_業者企業食材 " & _
			   " WHERE (M_業者企業食材.企業CD=" & aglngKigyo & ") AND" & _
			   " ((M_業者企業食材.企業反映日付 Is NULL OR M_業者企業食材.企業反映日付 = '')" & _
			   " OR" & _ 
			   "  ((M_業者企業食材.修正日付 Is Null OR M_業者企業食材.修正日付 = '') AND" & _
			   "   (M_業者企業食材.企業反映日付 < M_業者企業食材.登録日付) " & _
			   "  )" & _
			   " OR" & _
			   "  ((M_業者企業食材.修正日付 Is Not Null OR M_業者企業食材.修正日付 <> '') AND" & _
			   "   (M_業者企業食材.企業反映日付 < M_業者企業食材.修正日付) " & _
			   "  ))" 
	select case cfGetSearchData(agstrSql,apintCnt,True)
	case SQL_NG
	'エラー
'' add-sta 2009/11/02 by Y.Ikematsu
		call csOutputLogTxt(err.number, "afMisyoriChk(meisai.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gmf420")
'' add-end 2009/11/02 by Y.Ikematsu
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		exit function
	end select
	
	xValueZen = apintCnt

	afMisyoriChk = true
	
end function
%>
<%
Sub asErrorHTML_DATA(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_NM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/24 Ver 001 版数を001とする  by 林田
'************************************************************************

	'HTML作成
%>
	<body onload="CommandRedrawNone();" onunload="asWindowChk();">

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
<%	if apintErrorNumber = SQL_DATA_NONE then%>	
		<font color="red"><strong>検索データはありませんでした</strong></font>
<%	else%>	
		<font color="red"><strong>処理がタイムアウトになりました<br>時間をおいて再度実行してください</strong></font>	
<%	end if%>	
	</center>
	</td></tr></table>
	</body>
	</html>
<%	
end sub
%>

<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: apintFLG(IN):0→DEL,1→UPD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/02 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim aplngReturn
	Dim apintCnt
	Dim apintZenCnt
	Dim apstrNm
	
	if Request("hidIkkatu") = "1" then	
		'一括承認時
		aplngReturn =  afIkkatsuSyonin
	else
		'ページ毎に更新時
		aplngReturn =  afKoushinData
	end if
		
	'次ページ、前ページを押されたときで正常に更新できたときはメッセージを出さない
	if (Request("hidUpFlg")="1" AND aplngReturn=0) then exit sub

	Select Case aplngReturn
	'正常終了
	Case 0
		if (afMisyoriChk(apintCnt,apstrNm,apintZenCnt)) = false then
			agstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
		else
			if agstrSiireCd <> "NOSELECT" then
				agstrMsg = "全仕入先：未承認件数　" & apintZenCnt & "件<br><br>"
				agstrMsg = agstrMsg & apstrNm & "：未承認件数　" & apintCnt & "件"
			else
				agstrMsg = "全仕入先：未承認件数　" & apintZenCnt & "件<br><br>"
			end if
		end if
	'データがすでに削除されている時の処理
	Case 100
	%>
		<body onload="CommandRedrawNone();" onunload="asWindowChk();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center">
		<td NOWRAP align="center">
		<center><font color="red"><strong>企業食材コード「<% = aglngSyokuzaiCd %>」は、他のユーザにより<br>
		データが削除されています</strong></font></center>
		</td></tr></table>
		</body>
		</html>
	<%	
	Case Else
		agstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	End Select	
	
	
	if aplngReturn <> 100 then
	'HTML作成
	%>	
		<body onunload="asWindowChk();" onload="CommandRedrawNone();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center">
		<td NOWRAP align="center">
		<center><font color="red"><strong><%=agstrMsg%></strong></font></center>
		</td></tr></table>
		</body>
		</html>
<%
	end if
End sub
%>

<%
Function afCalcTenpoTanka(apHonbuTanka,apTenpoTanka,apTankaTekiyouKbn)
'************************************************************************
'*  関数名　　: Function afCalcTenpoTanka(apHonbuTanka,apTenpoTanka,apTankaTekiyouKbn)
'*  版数　　　: 001
'*  機能概要　: 新(旧)店舗単価を単価適用区分から計算
'*  引数　　　: apHonbuTanka		: 新(旧)本部単価
'*            : apTenpoTanka		: 新(旧)店舗単価
'*            : apTankaTekiyouKbn	: 単価適用区分
'*  戻り値　　: 単価適用区分から計算した店舗単価
'*  備考　　　:
'*  更新履歴　: 2005/08/18 Rev5.8.18 版数を001とする by 安倍
'************************************************************************
	afCalcTenpoTanka = 0.0

	Select Case apTankaTekiyouKbn
		Case 0		' UP率が選択されている場合
			' UP率に0(%)が設定されている場合
			If apTenpoTanka = 0 Then
				' 店舗単価に本部単価の値をそのまま設定
				afCalcTenpoTanka = apHonbuTanka
			Else
				' 本部単価に対して店舗単価に設定されている値を掛けた値が店舗単価となる
				afCalcTenpoTanka = apHonbuTanka + (apHonbuTanka * (apTenpoTanka/100))
			End If
		Case 1		' UP金額が選択されている場合
			' 本部単価に対して店舗単価に設定されている値を足した値が店舗単価となる
			afCalcTenpoTanka = apHonbuTanka + apTenpoTanka
		Case Else	' 固定金額が選択されている場合
			' 店舗単価は計算の必要なし
			afCalcTenpoTanka = apTenpoTanka
	End Select
		
End Function
%>

<script Language="JavaScript">
<!--
// add-sta 2005/09/16 by H.Abe
// ボタン表示状態制御
function ajDisable(bMode)
{
<%	Select Case agblnResultFlg
		Case BUTTON_BACK
%>			frmKousin.btnBefore.disabled = bMode;
<%		Case BUTTON_BOTH
%>			frmKousin.btnAfter.disabled = bMode;
			frmKousin.btnBefore.disabled = bMode;
<%		Case BUTTON_NEXT
%>			frmKousin.btnAfter.disabled = bMode;
<%	End Select
%>
	frmKousin.selPage.disabled = bMode;
	frmKousin.btnChecked_All.disabled = bMode;
	frmKousin.btnChecked_None.disabled = bMode;
	frmKousin.btnUp.disabled = bMode;
}
// add-end 2005/09/16 by H.Abe
-->
</script>

<%
sub afGetSafeofFoodServiseUseKbn()
'************************************************************************
'*  関数名　　: afGetSafeofFoodServiseUseKbn()
'*  版数　　　: 001
'*  機能概要　: 食の安心情報サービス使用区分データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/10/30 Rev 9.11.4 新規作成 by 池松
'************************************************************************
Dim xSql 
Dim xGetKbn

	xSql = "select 食の安心情報ｻｰﾋﾞｽ使用区分 FROM M_企業修正"
	xSql = xSql & " where 企業CD=" & Session("wk_ComCD")
	
	'データ取得
	select case cfGetSearchData(xSql, xGetKbn, true)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		asErrorHTML_DATA(SQL_DATA_NONE)
		exit sub
    case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetSafeofFoodServiseUseKbn(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf420")
		call asErrorHTML_DATA(SQL_NG)
		exit sub
	end select
	
	agintSafeofFoodUseKbn = xGetKbn
end sub 
%>


<%
sub afGetOpenFlg(GyosyaCd, KigyoCd, MakerCd, MakerPrvCd, ComItemCd, FdbFlg)
'************************************************************************
'*  関数名　　: afGetOpenFlg()
'*  版数　　　: 001
'*  機能概要　: 非公開ﾌﾗｸﾞを取得する
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/01/26 Rev 9.11.4 新規作成 by 池松
'************************************************************************
Dim xSql
Dim xData() 
Dim xCnt	
Dim GCd

	if isnull(GyosyaCd) then
		aphidflgSecretHin = 0
		aphidflgSecretKak = 0
		exit sub
	end if

	'業者コード設定
	if cstr(FdbFlg)= "1" then
		GCd = 0
	else
		GCd = GyosyaCd
	end if
			
	xSql = "SELECT 品質非公開ﾌﾗｸﾞ,価格非公開ﾌﾗｸﾞ FROM M_FDB公開商品"
	xSql = xSql & " WHERE "
	xSql = xSql & "企業CD = " & KigyoCd & " AND " 
	xSql = xSql & "業者CD = " & GCd & " AND "
	xSql = xSql & "メーカーコード = '" & cstr(MakerCd) & "' AND "
	xSql = xSql & "メーカープライベートコード = '" & cstr(MakerPrvCd) & "' AND "
	xSql = xSql & "共通商品コード = '" & cstr(ComItemCd) & "' "
	
	'データ取得
	select case cfMkArraySearchData(xSql,xCnt,xData,True)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		aphidflgSecretHin = 0
		aphidflgSecretKak = 0
		exit sub
    case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetOpenFlg(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf420")
		call asErrorHTML_DATA(SQL_NG)
		exit sub
	case SQL_SUCCESS
		aphidflgSecretHin = xData(0,0)
		aphidflgSecretKak = xData(1,0)
	end select
end sub	
%>