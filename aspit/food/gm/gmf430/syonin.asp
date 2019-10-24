<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="koushinchk.asp"-->
<%
'************************************************************************
'*  ファイル名　  : syonin.asp
'*  機能概要　　　: 承認一覧からのリンク
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/25 Ver 001 版数を001とする  by 山村
'*                : 2005/02/22 Rev 5.2.16 配送区分等の追加　by Motono 
'*                : 2005/07/27 Rev 5.7.28 配送パターン追加対応 by 安倍
'*				  : 2010/07/30 Rev 10.7.30 PB/NB項目追加 by 神田
'*　　　　　　　　: 2011/01/11 Rev 11.1.11 食材関連対応 by 神田
'*　        　　　: 2011/03/09 Rev 11.3.9 バグ修正(取扱終了日／業者取扱終了日のチェック他) by M.Iiduka
'*　        　　　: 2011/07/26 Rev 11.7.26 新仕入先開始日は更新不要(UPDATE項目から削除) by M.Iiduka
'*　        　　　: 2011/08/05 Rev 11.8.5 本部単価のチェック処理を修正(固定金額以外で0が許可されていた) by M.Iiduka
'*　        　　　: 2011/12/26 Rev 11.12.26 企業食材CDに全角・禁則文字を入れた場合(他エラーチェックにかからない)、登録ＯＫとなるバグ修正 by M.Iiduka
'*　        　　　: 2011/12/28 Rev 11.12.28 ↑２次バグ修正（hiddenセット処理を移動したが、承認前後で行うようにした）by M.Iiduka
'*　　　　　　　　: 2012/04/13 Rev 12.4.13 商品情報取得部にASPIT使用期間を考慮 by 酒匂
'*　        　　　: 2013/02/05 Rev 13.2.5  項目『自社管理項目』追加 by 渡邉
'*　        　　　: 2013/05/29 Rev 13.5.29  項目『ロス管理対象区分』追加 by 佐藤
'*　        　　　: Rev 13.10.9    企業規格委任処理変更　by 土井
'*                : Rev 14.6.17 項目『商品情報管理区分』メンテナンスを可能とする by 森川
'************************************************************************

	Const DATA_INS_INS=1			'新規(M_企業食材にない)
	Const DATA_INS_UPD=2			'新規(M_企業食材にある)
	Const DATA_UPD_OLD=3			'更新(旧仕入先)
	Const DATA_UPD_NEW=4			'更新(新仕入先)
	
	Const DATA_INS_INS_ICHIRAN=5			'一覧遷移時新規(M_企業食材にない)
	Const DATA_INS_UPD_ICHIRAN=6			'一覧遷移時新規(M_企業食材にある)
	Const DATA_UPD_OLD_ICHIRAN=7			'一覧遷移時更新(旧仕入先)
	Const DATA_UPD_NEW_ICHIRAN=8			'一覧遷移時更新(新仕入先)
	Const DATA_UPD_TT_ICHIRAN=9				'一覧遷移時更新(地区単価設定)
	Const DATA_DELETE=10
	
	Dim agstrSql					'Sql文字列
	Dim agintFlg
	Dim agintIndx 					'カウンタ
	Dim agstrTblData()				'検索結果データ
	Dim agstrSyokuzaiData()			'検索結果データ→M_企業食材
	Dim agstrDaiBunruiData()		'検索結果データ→M_大分類
	Dim aglngDaibunruiCnt			'検索結果件数(大分類)
	Dim agstrChuBunruiData()		'検索結果データ→M_中分類
	Dim aglngChubunruiCnt			'検索結果件数(中分類)
	Dim agstrHaisouBumonData()		'検索結果データ→M_配送部門
	Dim aglngHaisoCnt				'検索結果件数(配送部門)
	Dim agstrTaniData()				'検索結果データ→M_単位
	Dim aglngTaniCnt				'検索結果件数(単位)
	Dim agstrTanabanData()			'検索結果データ→M_棚番
	Dim aglngTanabanCnt				'検索結果件数(棚番)
	Dim agstrButuryuData()			'検索結果データ
	Dim aglngButuryuCnt				'検索結果件数(物流)
	Dim agstrGyosyaData()			'検索結果データ→M_業者企業食材
	Dim agstrHanseihinData()		'半製品区分
	Dim agstrSiireData()			'仕入区分
	Dim agstrKeihiData()			'経費区分
	Dim agstrZeiKbnTbl()			'消費税区分名称
	Dim agstrSyokutiData()			'諸口区分
	Dim agstrSoubaData()			'相場品区分
	Dim agstrHaccyukbnData()		'発注区分
	Dim agblnResultFlg				'検索結果
	Dim agstrMsg					'メッセージ変数
	
	'企業情報
	Dim aglngKigyoCd				'対象企業コード
	Dim agstrSyokuzaiCd				'企業食材CD
	Dim agstrSyokuzaiNM				'食材名称
	Dim agstrSyokuzaiKana			'食材名称カナ
	Dim agstrHanseihin				'半製品区分
	Dim agstrKikaku					'規格
	Dim agstrKikakuKanaNm			'規格ｶﾅ名称
	Dim agstrToriKaisi				'取扱開始日
	Dim agstrToriSyuryo				'取扱終了日
	Dim aglngHaisobumonCd			'配送部門コード
	Dim aglngTanniCd				'単位コード
	Dim aglngBairitu				'調理倍率
	Dim aglngHaiki					'廃棄率
	Dim agintSiireKBN				'仕入区分
	Dim agintKeihiKBN				'経費区分
	Dim aglngTanabanCd				'棚番コード
	Dim agstrSinKaishi				'新仕入先開始日
	Dim aglngKyuID		 			'旧食材ID
	Dim aglngSinID		 			'新食材ID
	Dim aglngZaiko		 			'在庫単位
	Dim aglngHattyu		 			'発注単位
	Dim aglngHonbuIrisu	 			'本部入数
	Dim aglngHurikae	 			'振替単価

'∞∞∞ 項目追加 05/02/17 ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
	Dim aglngHaisoKbn				'配送区分
	Dim agstrNewHurikaeDt 			'新振替単価開始日
		Dim agstrNewHurikaeDtY 			'新振替単価開始日(年)
		Dim agstrNewHurikaeDtM 			'新振替単価開始日(月)
		Dim agstrNewHurikaeDtD 			'新振替単価開始日(日)
	Dim aglngHurikaeKbn	 			'振替単価適用区分
	Dim aglngNewHurikaeKbn	 		'新振替単価適用区分
	Dim aglngNewHurikae	 			'新振替単価
'∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞

'----Rev 10.7.30---------------s
	Dim agstrPbNbKbn				'PB/NB区分
	Dim agstrPbNbData()				'PB/NB区分配列
'----Rev 10.7.30---------------e
	
	Dim agintKikakuKbn				'規格委任フラグ(企業更新可能 1)	'2003/09/26 追加
	
	Dim	agstrProgID					'プログラムID
	Dim agstrYuzaID					'ユーザーID

	Dim agstrKGyosya				'業者名称(現状)
	Dim	agstrGGyosya				'業者名称(承認後)
	Dim agstrKGSyokuzaiNM			'業者企業食材名称(現状)
	Dim	agstrGGSyokuzaiNM			'業者企業食材名称(承認後)
	Dim agstrKKSyokuzaiNM			'企業食材名称(現状)
	Dim agstrKKSyokuzaiKanaNM		'企業食材カナ名称(現状)
	Dim aglngKDaibunruiCd			'大分類コード(現状)
	Dim aglngDaibunruiCd			'大分類コード(承認後)
	Dim aglngKChubunruiCd			'中分類コード(現状)
	Dim aglngChubunruiCd			'中分類コード(承認後)
	Dim aglngKHBaika				'本部売価(現状)
	Dim aglngGHBaika				'本部売価(承認後)
	Dim aglngKNewHBaika				'本部新売価(現状)
	Dim aglngGNewHBaika				'本部新売価(承認後)
	Dim aglngKTBaika				'店舗売価(現状)
	Dim aglngGTBaika				'店舗売価(承認後)
	Dim aglngKNewTBaika				'店舗新売価(現状)
	Dim aglngGNewTBaika				'店舗新売価(承認後)
	Dim aglngKZHBaika				'前回本部売価(現状)
	Dim aglngGZHBaika				'前回本部売価(承認後)
	Dim aglngKZNewHBaika			'前回本部新売価(現状)
	Dim aglngGZNewHBaika			'前回本部新売価(承認後)
	Dim aglngKZTBaika				'前回店舗売価(現状)
	Dim aglngGZTBaika				'前回店舗売価(承認後)
	Dim aglngKZNewTBaika			'前回店舗新売価(現状)
	Dim aglngGZNewTBaika			'前回店舗新売価(承認後)
	Dim aglngKHIrisu				'発注入数(現状)
	Dim aglngGHIrisu				'発注入数(承認後)
	Dim agintKSyokutiKbn			'諸口区分(現状)
	Dim agintGSyokutiKbn			'諸口区分(承認後)
	Dim agintKSoubahinKbn			'相場品区分(現状)
	Dim agintGSoubahinKbn			'相場品区分(承認後)
	Dim aglngKTTani					'単価単位(現状)
	Dim aglngGTTani					'単価単位(承認後)
	Dim aglngKHTani					'発注単位(現状)
	Dim aglngGHTani					'発注単位(承認後)
	Dim aglngKZeiKbn				'消費税区分(現状)
	Dim aglngGZeiKbn				'消費税区分(承認後)
	Dim agstrKKaishi				'新単価開始日(現状)
	Dim agstrGKaishi				'新単価開始日(承認後)
	Dim agstrKZKaishi				'前回新単価開始日(現状)
	Dim agstrGZKaishi				'前回新単価開始日(承認後)
	Dim agintGyosyaInin				'業者委任ﾌﾗｸﾞ
	Dim aglngGyosyaCd				'業者CD
	Dim aglngID						'食材ID
	Dim agintKoushinFlg
	
	Dim aglngGSyokuzaiCD
	Dim agstrGsyokuzaiKNM
	Dim agintHaccyuKbn
	Dim agintGbuturyuKbn
	Dim agintKbuturyuKbn
	Dim agintGhaccyukbn
	Dim agintKhaccyukbn
	
	Dim agintSyokuKbn				'使用食材設定区分
	Dim agintGyotaiDataCnt			'業態マスタ件数
	Dim agstrGyotaiDataTbl()		'業態マスタ格納配列
	Dim agintTenpoDataCnt			'店舗マスタ件数
	Dim agstrTenpoDataTbl()			'店舗マスタ格納配列

	Dim aglngKTankaTekiyouKbn		'単価適用区分(現状)
	Dim aglngGTankaTekiyouKbn		'単価適用区分(承認後)
	Dim aglngKShinTankaTekiyouKbn	'新単価適用区分(現状)
	Dim aglngGShinTankaTekiyouKbn	'新単価適用区分(承認後)
	Dim aglngHaisoPatternCd			'配送パターンCD
	Dim agstrHaisoPatternNm			'配送パターン名称
'add sta Rev 11.1.11
	Dim apstrGToriKaisi				'業者取扱開始日
	Dim apstrGToriSyuryo			'業者取扱終了日
'add end Rev 11.1.11

	Dim agstrHaisoPatternTbl()		'配送パターンCDリスト配列
	Dim aglngHaisoPatternCnt		'配送パターン検索結果件数
	Dim agintHaisoPatternResult		'配送パターン検索結果
	
 '追加 Rev 9.10.30 by hashimoto---s
	Dim agblShohinInfoEntryBtnFlg	' 商品情報登録ボタン表示フラグ
	Dim agblShohinInfoDispBtnFlg	' 商品情報表示ボタン表示フラグ
	Dim agintNextDispEntryFlg		' 遷移先用表示フラグ(登録ボタン用 0:登録モード1:更新モード)
	Dim aglngEntryGyosyaCd			' 業者CD(登録ボタン用)
	Dim aglngDispGyosyaCd			' 業者CD(表示ボタン用)
	Dim agstrEntryMekaCd			' メーカーコード(登録ボタン用)
	Dim agstrDispMekaCd				' メーカーコード(表示ボタン用)
	Dim agstrEntryMekaPrivateCd		' メーカープライベートコード(登録ボタン用)
	Dim agstrDispMekaPrivateCd		' メーカープライベートコード(表示ボタン用)
	Dim agstrEntryKyotuShohinCd		' 共通商品コード(登録ボタン用)
	Dim agstrDispKyotuShohinCd		' 共通商品コード(表示ボタン用)
	Dim agstrEntryITFCd				' ITFコード(登録ボタン用)
	Dim agstrDispITFCd				' ITFコード(表示ボタン用)
	Dim agstrEntryFDBFlg			' FDBFLG(登録ボタン用)
	Dim agstrDispFDBFlg				' FDBFLG(表示ボタン用)
	Dim apintFlgSecretHin			' 品質非公開ﾌﾗｸﾞ
	Dim apintFlgSecretKak			' 価格非公開ﾌﾗｸﾞ
 '追加 Rev 9.10.30 by hashimoto---e
	Dim apintTokusyuFlg				'食材特殊フォーマット使用フラグ
	Dim agstrJisyakanri				'自社管理項目
	
	Dim apintLossKbn				'ロス管理対象区分 2013/05/27 add sato
	
    Dim apintShohinInfoKanriDispFlg '商品情報管理区分表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
    Dim agintShohinInfoKanriKbn     '商品情報管理区分（0:対象 1:対象外）
	
	Const COL_LAST = 42

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

<%

	call csFuncIsBlank
	call csFuncToHankaku
	call csFuncChkLength
	call csFuncChkSQL
	call csFuncChkZenkaku
	call csFuncIsNumeric2
	call csFuncChkDate
	call csFuncChkSyokuzaiCd
%>

/*********検索実行後のコマンド画面の変更処理(検索データ有り)*************/
function CommandRedrawOK(apstrSyokuzai,apintFlg)
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=2&hidSyokuzaiCD=" + apstrSyokuzai + "&hidID=" + <%=request("hidID")%> + "&hidInsertFlg=" + apintFlg + "&hidKidouFlg=<%=request("hidKidouFlg")%>";
}

/*********検索実行後のコマンド画面の変更処理(検索データ無し)*************/
function CommandRedrawNone(apstrSyokuzai,apintFlg)
{

	parent.fraCommand.location.href="command.asp?hidCommandPhase=1&hidSyokuzaiCD=" + apstrSyokuzai + 
															     "&hidID=" + <%=request("hidID")%> + 
																 "&hidKidouFlg=<%=request("hidKidouFlg")%>&hidInsertFlg=" + apintFlg;
}

function afSubmit(apstrAsp) {
/**********************************************************'
'*  関数名　　: fsubmit()
'*  更新履歴　: 2000/10/17
'**********************************************************/
		//更新・承認ボタン、削除ボタンの二重クリック防止
		document.frmKakunin.btnKoushin.disabled = true;
		document.frmKakunin.reset1.disabled = true;
		if (document.frmKakunin.btnDelete != undefined) {
			document.frmKakunin.btnDelete.disabled = true;
		}
		document.frmKakunin.btnKoushin2.disabled = true;
		document.frmKakunin.reset2.disabled = true;
		if (document.frmKakunin.btnDelete2 != undefined) {
			document.frmKakunin.btnDelete2.disabled = true;
		}
		document.frmKakunin.action = apstrAsp;
		document.frmKakunin.submit();
}

function afDataSet()
/************************************************************************
'*  関数名　　: afDataSet
'*  機能概要　: 次画面データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/14 Ver 001 版数を001とする  by 林田
'*            : 2005/02/22 Rev 5.2.16 配送区分等の追加　by Motono 
'*            : 2005/08/01 Rev 5.7.28 配送パターン追加対応 by 安倍
'*			  : 2010/07/30 Rev 10.7.30 PB/NB項目追加 by 神田
'*　　　　　　: 2011/01/11 Rev 11.1.11 企業食材CD追加 by 神田
'*　        　: 2013/02/05 Rev 13.2.5  項目『自社管理項目』追加 by 渡邉
'************************************************************************/
{

var apstrYear;
var apstrMonth;
var apstrDay;

//add sta Rev 11.1.11 企業食材CDｾｯﾄ
	if (frmKakunin.hidKShokuCdFlg.value == "1"){
		frmKakunin.hidSyokuzaiCd.value = frmKakunin.txtShokuzaiCd.value;
	}
//add end Rev 11.1.11
	frmKakunin.hidGDaibunruiNM.value = frmKakunin.selDaibunrui[frmKakunin.selDaibunrui.selectedIndex].text;
	frmKakunin.hidGChubunruiNM.value = frmKakunin.selChubunrui[frmKakunin.selChubunrui.selectedIndex].text;
	frmKakunin.hidHaisoBumonNM.value = frmKakunin.selHaisoBumon[frmKakunin.selHaisoBumon.selectedIndex].text;
	frmKakunin.hidTanniNM.value = frmKakunin.selTani[frmKakunin.selTani.selectedIndex].text;
	frmKakunin.hidTanabanNM.value = frmKakunin.selTanaban[frmKakunin.selTanaban.selectedIndex].text;
	frmKakunin.hidKeihiNM.value = frmKakunin.selKeihiKBN[frmKakunin.selKeihiKBN.selectedIndex].text;
	frmKakunin.hidSiireNM.value = frmKakunin.selSiireKBN[frmKakunin.selSiireKBN.selectedIndex].text;
	
	//----Rev 10.7.30---------------s
	frmKakunin.hidPbNbNM.value = frmKakunin.selPbNb[frmKakunin.selPbNb.selectedIndex].text;
	//----Rev 10.7.30---------------e
	
	//配送部門が選択されているときのみ次画面に表示する
	if (frmKakunin.selHaisoBumon.value!='0' && frmKakunin.selHaisoBumon.value!='NOSELECT'){

		frmKakunin.hidZaikoNM.value  = frmKakunin.selZaiko[frmKakunin.selZaiko.selectedIndex].text;
		frmKakunin.hidHattyuNM.value  = frmKakunin.selHattyu[frmKakunin.selHattyu.selectedIndex].text;
	}

	frmKakunin.hidGTankaNm.value = frmKakunin.selGTTanka[frmKakunin.selGTTanka.selectedIndex].text;
	frmKakunin.hidGHTaniNm.value = frmKakunin.selGHTanka[frmKakunin.selGHTanka.selectedIndex].text;
	frmKakunin.hidGSyohizeiNm.value = frmKakunin.selGSyohizei[frmKakunin.selGSyohizei.selectedIndex].text;
	frmKakunin.hidGSoubahinNm.value = frmKakunin.selGSoubahin[frmKakunin.selGSoubahin.selectedIndex].text;
	frmKakunin.hidGhaccyukbnNm.value = frmKakunin.selGhaccyukbn[frmKakunin.selGhaccyukbn.selectedIndex].text;
	frmKakunin.hidGhaccyukbn.value = frmKakunin.selGhaccyukbn.value;
	//新単価開始日
	if ((frmKakunin.selNewTankaKaisi[0].value=="")==true){
		frmKakunin.hidGSinTanka.value =
		'9999/' + frmKakunin.selNewTankaKaisi[1].value + '/' + frmKakunin.selNewTankaKaisi[2].value 
	}else{
	frmKakunin.hidGSinTanka.value =
		frmKakunin.selNewTankaKaisi[0].value + '/' + frmKakunin.selNewTankaKaisi[1].value + '/' + frmKakunin.selNewTankaKaisi[2].value 
	}
	//仕入先開始日
	//if ((frmKakunin.selShiiresakiKaisi[0].value=="")==true){
	//frmKakunin.hidSinSiireYMD.value =
	//	'9999/' + frmKakunin.selShiiresakiKaisi[1].value + '/' + frmKakunin.selShiiresakiKaisi[2].value 
	//}
	//else{
	//frmKakunin.hidSinSiireYMD.value =
	//	frmKakunin.selShiiresakiKaisi[0].value + '/' + frmKakunin.selShiiresakiKaisi[1].value + '/' + frmKakunin.selShiiresakiKaisi[2].value 
	//}
	//取扱開始日
	if ((frmKakunin.selToriFrom[0].value=="")==true){
	frmKakunin.hidKaishiYMD.value =
		'9999/' + frmKakunin.selToriFrom[1].value + '/' + frmKakunin.selToriFrom[2].value 
	}
	else{
	frmKakunin.hidKaishiYMD.value =
		frmKakunin.selToriFrom[0].value + '/' + frmKakunin.selToriFrom[1].value + '/' + frmKakunin.selToriFrom[2].value 
	}
	//取扱終了日
	if ((frmKakunin.selToriTo[0].value=="")==true){
	frmKakunin.hidSyuryoYMD.value =
		'9999/' + frmKakunin.selToriTo[1].value + '/' + frmKakunin.selToriTo[2].value 
	}
	else{
	frmKakunin.hidSyuryoYMD.value =
		frmKakunin.selToriTo[0].value + '/' + frmKakunin.selToriTo[1].value + '/' + frmKakunin.selToriTo[2].value 
	}
//add sta Rev 11.1.11 業者取扱開始日(終了日)のｾｯﾄ
	//発注区分>2 & 登録日付=""
	<%if cstr(request("hidKidouFlg")) = "1" then '承認の場合はチェックはいらない%>
/*
	if ((frmKakunin.hidHaccyuKbn.value>2)==true){
		//業者取扱開始日
		if ((frmKakunin.selGToriFrom[0].value=="")==true){
			frmKakunin.hidGKaishiYMD.value =
				'9999/' + frmKakunin.selGToriFrom[1].value + '/' + frmKakunin.selGToriFrom[2].value 
		}else{
			frmKakunin.hidGKaishiYMD.value =
				frmKakunin.selGToriFrom[0].value + '/' + frmKakunin.selGToriFrom[1].value + '/' + frmKakunin.selGToriFrom[2].value 
		}
		//業者取扱終了日
		if ((frmKakunin.selGToriTo[0].value=="")==true){
			frmKakunin.hidGSyuryoYMD.value =
				'9999/' + frmKakunin.selGToriTo[1].value + '/' + frmKakunin.selGToriTo[2].value 
		}else{
			frmKakunin.hidGSyuryoYMD.value =
				frmKakunin.selGToriTo[0].value + '/' + frmKakunin.selGToriTo[1].value + '/' + frmKakunin.selGToriTo[2].value 
		}
	}
*/
	<%end if%>
//add end Rev 11.1.11
	frmKakunin.hidGButuryuNM.value = frmKakunin.selButuryu[frmKakunin.selButuryu.selectedIndex].text;
	frmKakunin.hidGButuryu.value = frmKakunin.selButuryu.value;
	
//∞∞∞ 項目追加 05/02/17 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
	//配送部門が選択されているとき
	if (frmKakunin.selHaisoBumon.value!='0' && frmKakunin.selHaisoBumon.value!='NOSELECT'){
		//新振替単価開始日
		if ((frmKakunin.NewHurikaeDtY.value=="")==true){
			frmKakunin.NewHurikaeDt.value ='9999/' + frmKakunin.NewHurikaeDtM.value + '/' + frmKakunin.NewHurikaeDtD.value 
		}else{
			frmKakunin.NewHurikaeDt.value =frmKakunin.NewHurikaeDtY.value + '/' + frmKakunin.NewHurikaeDtM.value + '/' + frmKakunin.NewHurikaeDtD.value 
		}
		//配送区分
		if (frmKakunin.selHaisoBumon.value=='99999'){
			frmKakunin.hidHaisoKbn.value  = '1';
		}else{
			frmKakunin.hidHaisoKbn.value  = '0';
		}
	}	
	// 配送部門が選択されていないならば
	else{
		// 配送区分
		frmKakunin.hidHaisoKbn.value = '0'
	}
//∞∞∞ 項目追加 05/02/17 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞

	// (業者が未参加もしくはFAX等)ではない場合
	if (frmKakunin.hidHaccyuKbn.value > 2){
		// 配送パターンCD
		frmKakunin.hidHaisoPatternCd.value = frmKakunin.selHaisoPattern.value;
		// 配送パターン名称
		frmKakunin.hidHaisoPatternNm.value = frmKakunin.selHaisoPattern[frmKakunin.selHaisoPattern.selectedIndex].text;
	}

	// 自社管理項目
	//if (frmKakunin.hidTokusyuFlg.value==1){
	if (frmKakunin.hidTokusyuFlg.value==1 || frmKakunin.hidTokusyuFlg.value==2){
		frmKakunin.hidJisyakanri.value = frmKakunin.txtJisyakanri.value;
	}

	return true;
}

//文字チェック
function afChkStrBlk(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apblnNum,apblnZen)
{
	if (apblnNum==true){csFuncToHankaku(apCtlNm);};						//全角⇒半角
	csFuncChkSQL(apCtlNm);												//シングルクォーテーション削除
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
	if (apblnZen==true){
		if (csFuncChkZenkaku(apCtlNm)==false){return false};			//全角チェック
		}
}

//数値チェック
function afChkNumber(apCtlNm,aglngKeta,apNumSeisu,apNumSyosu)
{
	if (apCtlNm.value.charAt(0)=="-") {
		alert("正しい数値を入力してください");

		//ロックされていない場合のみセットフォーカス
		if(apCtlNm.disabled == false){
			apCtlNm.focus();
		}
		return false;
	}
	//カンマが入っている場合は取り除く
	while(apCtlNm.value.search("[,]")!=-1){
		apCtlNm.value=apCtlNm.value.replace(",", "").replace(",", "");
	}

	csFuncToHankaku(apCtlNm);											//全角⇒半角
	if (csFuncIsNumeric2(apCtlNm,apNumSeisu,apNumSyosu)==false){return false};					//数値チェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
}

function afChkKakunin(apintIndex)
/************************************************************************
'*  関数名　　: afChkKakunin
'*  機能概要　: データチェック
'*  引数　　　: apintIndex(IN):1→登録,2→変更
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/25 Ver 001 版数を001とする  by 山村
'*            : 2005/02/22 Rev 5.2.16 配送区分等の追加　by Motono
'*　　　　　　: 2011/01/11 Rev 11.1.11 企業食材CD/業者取扱開始日/業者取扱終了日ﾁｪｯｸを追加 by 神田
'*　        　: 2011/08/05 Rev 11.8.5 本部単価のチェック処理を修正(固定金額以外で0が許可されていた) by M.Iiduka
'*　        　: 2013/02/05 Rev 13.2.5  項目『自社管理項目』追加 by 渡邉
'*            : Rev 14.6.17 項目『商品情報管理区分』メンテナンスを可能とする by 森川
'************************************************************************/
{
	var apstrYear;
	var apstrMonth;
	var apstrDay;
	var aplngTani;
	var apblnFlg;

//add end Rev 11.1.11
	//企業食材CDﾁｪｯｸ
	if (frmKakunin.hidKShokuCdFlg.value == "1"){
		if (csFuncChkSyokuzaiCd(frmKakunin.txtShokuzaiCd,'企業食材コード',false)==false){return false};
	}
	
//add sta Rev 11.1.11
	//食材名称チェック
	if (afChkStrBlk(frmKakunin.txtSyokuzaiNM,'企業食材名称',50)==false){return false};					//食材名称チェック
	//食材ｶﾅ名称チェック
	if (afChkStrBlk(frmKakunin.txtSyokuzaiKanaNM,'企業食材ｶﾅ名称',30,null,true,true)==false){return false};				//食材ｶﾅ略称チェック
	//取扱終了日
	if (frmKakunin.hidSyuryoYMD.value!='9999/99/99'){
		if (afChkNumber(frmKakunin.selToriTo[0],4,4,0)==false){return false;}
		if (frmKakunin.selToriTo[0].value!=9999&&frmKakunin.selToriTo[1]!=99&&frmKakunin.selToriTo[2]!=99){
		if (csFuncChkDate(frmKakunin.selToriTo[0],
						  frmKakunin.selToriTo[1],
						  frmKakunin.selToriTo[2])==false){return false;}
	}}
	//調理倍率チェック
	if ((frmKakunin.txtBairitu.value=="")==true){alert("調理倍率は省略できません");return false;}
	if (afChkNumber(frmKakunin.txtBairitu,10,6,3)==false){return false;}	
	//廃棄率チェック
	if ((frmKakunin.txtHaiki.value=="")==true){alert("廃棄率は省略できません");return false;}
	if (afChkNumber(frmKakunin.txtHaiki,4,2,1)==false){return false;}	
	//配送部門が選択されているときのみチェックする
	if (frmKakunin.selHaisoBumon.value!='0' && frmKakunin.selHaisoBumon.value!='NOSELECT'){
		//本部入数チェック
		if (afChkNumber(frmKakunin.txtIrisu,10,6,3)==false){return false;}	
		if (frmKakunin.txtIrisu.value<=0){alert("本部発注入数は0以上の数値を入れてください");
			frmKakunin.txtIrisu.focus();return false;}
		//振替単価チェック
//add end Rev 11.1.17
		if (frmKakunin.txtHurikae.value == ''){frmKakunin.txtHurikae.value = 0}
//add sta Rev 11.1.17
		if (afChkNumber(frmKakunin.txtHurikae,11,8,2)==false){return false;}
//∞∞∞ 項目追加 05/02/17 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
		if (frmKakunin.rdotanka[2].checked==true){
//			if (frmKakunin.txtHurikae.value<=0){alert("振替単価は0以上の数値を入れてください");frmKakunin.txtHurikae.focus();return false;}
		}
		//新振替単価開始日
		if (frmKakunin.NewHurikaeDt.value!='9999/99/99'){
			if (afChkNumber(frmKakunin.NewHurikaeDtY,4,4,0)==false){return false;}
			if (frmKakunin.NewHurikaeDtY.value!=9999&&frmKakunin.NewHurikaeDtM!=99&&frmKakunin.NewHurikaeDtD!=99){
				if (csFuncChkDate(frmKakunin.NewHurikaeDtY,frmKakunin.NewHurikaeDtM,frmKakunin.NewHurikaeDtD)==false){frmKakunin.NewHurikaeDtY.focus();return false;}
			}
		}
//chg sta Rev 11.1.17
		//新振替単価
		if (frmKakunin.txtNewHurikae.value == ''){frmKakunin.txtNewHurikae.value = 0;}
		if (afChkNumber(frmKakunin.txtNewHurikae,11,8,2)==false){return false;}
		//新振替単価開始日必須チェック
		if (frmKakunin.txtNewHurikae.value > 0){
			if (frmKakunin.NewHurikaeDt.value == '9999/99/99'){
				alert('新振替単価開始日を入れてください');
				frmKakunin.NewHurikaeDtY.focus();
				return false;
			}
		}
		//新振替単価必須チェック
		if (frmKakunin.NewHurikaeDt.value!='9999/99/99'){
			if (frmKakunin.txtNewHurikae.value < 0){
				alert('新振替単価を入れてください');
				frmKakunin.txtNewHurikae.focus();
				return false;
			}
		}
//chg end Rev 11.1.17
//∞∞∞ 項目追加 05/02/17 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
	}

	if (frmKakunin.selDaibunrui.value=='NOSELECT'){
		alert("大分類を選択してください");
		frmKakunin.selDaibunrui.focus();
		return false;}

	//本部売価チェック
	if (afChkNumber(frmKakunin.txtGHTanka,10,7,2)==false){return false;}	
	//本部新売価チェック
	if (afChkNumber(frmKakunin.txtGNewHTanka,10,7,2)==false){return false;}	
	//店舗売価チェック
	if (afChkNumber(frmKakunin.txtGTTanka,10,7,2)==false){return false;}	
	//店舗新売価チェック
	if (afChkNumber(frmKakunin.txtGNewTTanka,10,7,2)==false){return false;}	
	//新単価開始日
	if (frmKakunin.hidGSinTanka.value!='9999/99/99'){
		if (afChkNumber(frmKakunin.selNewTankaKaisi[0],4,4,0)==false){return false;}
		if (frmKakunin.selNewTankaKaisi[0].value!=9999&&frmKakunin.selNewTankaKaisi[1]!=99&&frmKakunin.selNewTankaKaisi[2]!=99){
		if (csFuncChkDate(frmKakunin.selNewTankaKaisi[0],
						  frmKakunin.selNewTankaKaisi[1],
						  frmKakunin.selNewTankaKaisi[2])==false){return false;}
	}}
	else{
		// 新売価のいずれかが設定されているのに新単価開始日が未設定ならばエラー
		if(Number(frmKakunin.txtGNewHTanka.value) != 0 || Number(frmKakunin.txtGNewTTanka.value) != 0){
			alert("新単価開始日を入力してください");
			frmKakunin.selNewTankaKaisi[0].focus();
			return false;
		}
	}
	if (afChkSoubahin(frmKakunin.txtGHTanka,frmKakunin.hidGSyokuti,frmKakunin.selGSoubahin)==false){return false};
	if (afChkSoubahin2(frmKakunin.txtGTTanka,frmKakunin.hidGSyokuti,frmKakunin.hidGTankaTekiyouKbn.value)==false){return false};
	//新単価開始日が入力されている場合のﾁｪｯｸ
	if (frmKakunin.hidGSinTanka.value != "9999/99/99"){
		if (afChkSoubahin(frmKakunin.txtGNewHTanka,frmKakunin.hidGSyokuti,frmKakunin.selGSoubahin)==false){return false};
		if (afChkSoubahin2(frmKakunin.txtGNewTTanka,frmKakunin.hidGSyokuti,frmKakunin.hidGShinTankaTekiyouKbn.value)==false){return false};
		}
	else{
		frmKakunin.txtGNewHTanka.value="0.00";
		frmKakunin.txtGNewTTanka.value="0.00";}
	if (afChkNumber(frmKakunin.txtGHIrisu,10,6,3)==false){return false;}	
	if (frmKakunin.txtGHIrisu.value<=0){
		alert("発注入数は0より大きな数値を入れてください")	
		frmKakunin.txtGHIrisu.focus();
		return false;}

	if (afChkNumber(frmKakunin.txtBairitu,10,6,3)==false){return false;}	
	if (frmKakunin.txtBairitu.value==""){
		frmKakunin.txtBairitu.value="0.000";
	}
	if (afChkNumber(frmKakunin.txtHaiki,4,2,1)==false){return false;}	

	//調理単位が選択なし以外のときで調理倍率が0のとき警告メッセージ
	if (frmKakunin.selTani.value!="NOSELECT" && eval(frmKakunin.txtBairitu.value)==0){
		if (confirm("調理倍率が入力されていませんがよろしいですか？")==false){
			frmKakunin.txtBairitu.focus();
			return false;
		}	
	}

//add sta Rev 11.1.11
	//取扱開始日
	if (frmKakunin.hidKaishiYMD.value!='9999/99/99'){
		if (afChkNumber(frmKakunin.selToriFrom[0],4,4,0)==false){return false;}
		if (frmKakunin.selToriFrom[0].value!=9999&&frmKakunin.selToriFrom[1]!=99&&frmKakunin.selToriFrom[2]!=99){
			if (csFuncChkDate(frmKakunin.selToriFrom[0],
							  frmKakunin.selToriFrom[1],
							  frmKakunin.selToriFrom[2])==false){return false;}
		}
	}
	//取扱終了日
	if (frmKakunin.hidSyuryoYMD.value!='9999/99/99'){
		if (afChkNumber(frmKakunin.selToriTo[0],4,4,0)==false){return false;}
		if (frmKakunin.selToriTo[0].value!=9999&&frmKakunin.selToriTo[1]!=99&&frmKakunin.selToriTo[2]!=99){
			if (csFuncChkDate(frmKakunin.selToriTo[0],
							  frmKakunin.selToriTo[1],
							  frmKakunin.selToriTo[2])==false){return false;}
		}
	}
	//開始日・終了日の大小ﾁｪｯｸ
	if (frmKakunin.hidKaishiYMD.value > frmKakunin.hidSyuryoYMD.value){
		alert('日付の設定に誤りがあります');
		frmKakunin.selToriTo[0].focus();
		return false;
	}

	<%if cstr(request("hidKidouFlg")) = "1" then '承認の場合はチェックはいらない%>
/*
	//発注区分>2 & 登録日付=""
	if ((frmKakunin.hidHaccyuKbn.value>2)==true){
		//業者取扱開始日
		if (frmKakunin.hidGKaishiYMD.value!='9999/99/99'){
			if (afChkNumber(frmKakunin.selGToriFrom[0],4,4,0)==false){return false;}
			if (frmKakunin.selGToriFrom[0].value!=9999&&frmKakunin.selGToriFrom[1]!=99&&frmKakunin.selGToriFrom[2]!=99){
				if (csFuncChkDate(frmKakunin.selGToriFrom[0],
								  frmKakunin.selGToriFrom[1],
								  frmKakunin.selGToriFrom[2])==false){frmKakunin.selGToriFrom[0].focus();return false;}
			}
		}
		//業者取扱終了日
		if (frmKakunin.hidGSyuryoYMD.value!='9999/99/99'){
			if (afChkNumber(frmKakunin.selGToriTo[0],4,4,0)==false){return false;}
			if (frmKakunin.selGToriTo[0].value!=9999&&frmKakunin.selGToriTo[1]!=99&&frmKakunin.selGToriTo[2]!=99){
				if (csFuncChkDate(frmKakunin.selGToriTo[0],
								  frmKakunin.selGToriTo[1],
								  frmKakunin.selGToriTo[2])==false){frmKakunin.selGToriTo[0].focus();return false;}
			}
		}
		//業者開始日・終了日の大小ﾁｪｯｸ
		if (frmKakunin.hidGKaishiYMD.value > frmKakunin.hidGSyuryoYMD.value){
			alert('日付の設定に誤りがあります');
			frmKakunin.selGToriTo[0].focus();
			return false;
		}
	}
*/
	<%end if%>	

//add end Rev 11.1.11
	
	//発注区分>2 & 登録日付=""
	if ((frmKakunin.hidHaccyuKbn.value>=2)==true)
	{
		//業者食材CD
		if (csFuncChkSyokuzaiCd(frmKakunin.hidGsyokuzaiCD,'業者食材コード',false)==false){return false}

/*del sta Rev 11.1.11		
		//取扱開始日
		if (frmKakunin.hidKaishiYMD.value!='9999/99/99'){
			if (afChkNumber(frmKakunin.selToriFrom[0],4,4,0)==false){return false;}
			if (frmKakunin.selToriFrom[0].value!=9999&&frmKakunin.selToriFrom[1]!=99&&frmKakunin.selToriFrom[2]!=99){
			if (csFuncChkDate(frmKakunin.selToriFrom[0],
							  frmKakunin.selToriFrom[1],
							  frmKakunin.selToriFrom[2])==false){return false;}
		}}
		//取扱終了日
		if (frmKakunin.hidSyuryoYMD.value!='9999/99/99'){
			if (afChkNumber(frmKakunin.selToriTo[0],4,4,0)==false){return false;}
			if (frmKakunin.selToriTo[0].value!=9999&&frmKakunin.selToriTo[1]!=99&&frmKakunin.selToriTo[2]!=99){
			if (csFuncChkDate(frmKakunin.selToriTo[0],
							  frmKakunin.selToriTo[1],
							  frmKakunin.selToriTo[2])==false){return false;}
		}}
del end Rev 11.1.11*/
		//業者食材名称
		if (afChkStrBlk(frmKakunin.hidGGyosyaSyokuzaiNM,'業者食材名称',50)==false){return false};
		//業者食材カナ名称
		if (afChkStrBlk(frmKakunin.hidGsyokuzaiKNM,'業者食材ｶﾅ名称',30,null,true,true)==false){return false};
		//規格
		if (afChkStrBlk(frmKakunin.hidKikaku,'規格',20,false,true)==false){return false};
		//規格ｶﾅ名称
		if (afChkStrBlk(frmKakunin.hidKikakuKana,'規格ｶﾅ名称',20,false,true,true)==false){return false};

	}
	
	<%if cstr(request("hidKidouFlg")) = "1" then '企業食材画面の場合%>
		//発注区分>2 & 登録日付=""
		if ((frmKakunin.hidHaccyuKbn.value>=2)==true){
			//■FAX、未使用（＝業者取扱日の修正ができる場合）
			//業者との大小ﾁｪｯｸ
			if (frmKakunin.hidKaishiYMD.value < frmKakunin.hidGKaishiYMD.value){
				//alert('取扱開始日は、業者取扱開始日以降の日付を入力してください');
				//frmKakunin.selToriFrom[0].focus();
				//return false;
				alert('取扱開始日が、業者取扱開始日以前の日付に設定されています');
			}
			if (frmKakunin.hidSyuryoYMD.value > frmKakunin.hidGSyuryoYMD.value){
				//alert('取扱終了日は、業者取扱終了日以前の日付を入力してください');
				//frmKakunin.selToriTo[0].focus();
				//return false;
				alert('取扱終了日が、業者取扱終了日以降の日付に設定されています');
			}
		}else{
			//業者との大小ﾁｪｯｸ
			if (frmKakunin.hidKaishiYMD.value < frmKakunin.hidGKaishiYMD2.value){
				//alert('取扱開始日は、業者取扱開始日以降の日付を入力してください');
				//frmKakunin.selToriFrom[0].focus();
				//return false;
				alert('取扱開始日が、業者取扱開始日以前の日付に設定されています');
			}
			if (frmKakunin.hidSyuryoYMD.value > frmKakunin.hidGSyuryoYMD2.value){
				//alert('取扱終了日は、業者取扱終了日以前の日付を入力してください');
				//frmKakunin.selToriTo[0].focus();
				//return false;
				alert('取扱終了日が、業者取扱終了日以降の日付に設定されています');
			}
		}
	<%else '承認画面の場合%>
		//業者との大小ﾁｪｯｸ
		if (frmKakunin.hidKaishiYMD.value < frmKakunin.hidGKaishiYMD2.value){
			//alert('取扱開始日は、業者取扱開始日以降の日付を入力してください');
			//frmKakunin.selToriFrom[0].focus();
			//return false;
			alert('取扱開始日が、業者取扱開始日以前の日付に設定されています');
		}
		if (frmKakunin.hidSyuryoYMD.value > frmKakunin.hidGSyuryoYMD2.value){
			//alert('取扱終了日は、業者取扱終了日以前の日付を入力してください');
			//frmKakunin.selToriTo[0].focus();
			//return false;
			alert('取扱終了日が、業者取扱終了日以降の日付に設定されています');
		}
	<%end if%>
	
	//自社管理項目の文字チェック
	if (frmKakunin.hidTokusyuFlg.value==1){
		if (afChkStrBlk(frmKakunin.txtJisyakanri,'自社管理項目',50,false)==false){return false};
		//カンマが入っている場合は取り除く
		while(frmKakunin.txtJisyakanri.value.search("[,]")!=-1){
		frmKakunin.txtJisyakanri.value=frmKakunin.txtJisyakanri.value.replace(",", "").replace(",", "")};
		
	}
	
	return true;
}
function afChkSoubahin(xCtl,xCtl2,xCtl3)
{
    //本部単価：0であるのは諸口のみ
	if (xCtl2.value==1){
		if (xCtl.value!=0 || xCtl.value==''){
			alert("諸口は単価=0を設定してください")
			xCtl.focus();
			return false;}}
	else{
		if (xCtl.value==0 || xCtl.value==''){
			alert("単価を設定してください")
			xCtl.focus();
			return false;}}		
	return true;
}

function afChkSoubahin2(xCtl,xCtl2,xValue)
{		
    //本部単価：0であるのは諸口のみ
	if (xCtl2.value==1){
		if (xCtl.value!=0 || xCtl.value==''){
			alert("諸口は店舗単価=0を設定してください")
			xCtl.focus();
			return false;}}
	else{
	if ((xCtl.value==0 && xValue == 2)||(xCtl.value=='')){
		alert("店舗単価を設定してください")
		xCtl.focus();
		return false;}}
	return true;
}



var TankaWin;


//ウインドウを閉じる
function asWindowChk()
{
	//食材使用設定ウィンドウのチェック
	asjSubSelTenpoWindowChk();

	if (TankaWin==null){
		return true;
	}
	if (TankaWin.closed){
		return true;
	}else{
		TankaWin.close();
	}
}


//情報
function afChangeInfo(apintValue)
{
	if (apintValue == "0" || apintValue == "NOSELECT"){
	//配送部門選択なし		
		selInfo.innerHTML = '';
	}else{
	//配送部門選択
		selInfo.innerHTML = agstrHTML_Haiso;
	}
}

// 売価変更イベントハンドラ
function asChangeBaika(apObject,apSel)
{
	var apKbn;

	if(afChkNumber(apObject,10,7,2)){
		return false;
	}

	// 本部売価
	if(apSel == 0){
		document.frmKakunin.txtGHTanka.value = apObject.value;
		apKbn = document.frmKakunin.hidGTankaTekiyouKbn.value;
	}
	// 本部新売価
	else if(apSel == 1){
		document.frmKakunin.txtGNewHTanka.value = apObject.value;
		apKbn = document.frmKakunin.hidGShinTankaTekiyouKbn.value;
	}
	// 店舗売価
	else if(apSel == 2){
		document.frmKakunin.txtGTTanka.value = apObject.value;
		apKbn = document.frmKakunin.hidGTankaTekiyouKbn.value;
	}
	// 店舗新売価
	else{
		document.frmKakunin.txtGNewTTanka.value = apObject.value;
		apKbn = document.frmKakunin.hidGShinTankaTekiyouKbn.value;
	}

	if(apSel == 0 || apSel == 2){
		asCalcTenpoBaika(document.frmKakunin.txtGHTanka.value,
						document.frmKakunin.txtGTTanka.value, apSel, apKbn);
	}
	else{
		asCalcTenpoBaika(document.frmKakunin.txtGNewHTanka.value,
						document.frmKakunin.txtGNewTTanka.value, apSel, apKbn);
	}
}

// 本部売価と単価適用区分から店舗売価を計算
function asCalcTenpoBaika(apHonbu,apTenpo,apSel,apKbn)
{
	var	apCalc;

	apHonbu = cfChgStrToNum(apHonbu)
	apTenpo = cfChgStrToNum(apTenpo)

	if(isNaN(apHonbu)){
		apHonbu = 0;
	}
	if(isNaN(apTenpo)){
		apTenpo = 0;
	}

	// 単価適用区分が"UP率"が選択されている場合
	if(apKbn == 0){
		apCalc = csRoundNumber( (apHonbu + (apHonbu * (apTenpo / 100))) * 1000, 1, 2 ) / 1000;
	}
	// "UP金額"が選択されている場合
	else if(apKbn == 1){
		apCalc = apHonbu + apTenpo;
	}
	// "固定金額"が選択されている場合
	else{
		apCalc = apTenpo;
	}

	if(apSel == 0 || apSel == 2){
		//Rev 9.10.30 hashimoto---s
		//calcGTTnaka.innerHTML = "<FONT>" + apCalc + "</FONT>";
		calcGTTnaka.innerHTML = apCalc;
		//Rev 9.10.30 hashimoto---e
	}
	else{
		//Rev 9.10.30 hashimoto---s
		//calcGNewTTanka.innerHTML = "<FONT>" + apCalc + "</FONT>";
		calcGNewTTanka.innerHTML = apCalc;
		//Rev 9.10.30 hashimoto---e
	}
}

var SubSelTenpo;
function ajOpenSelTenpo()
{
	asjSubSelTenpoWindowChk();
	frmKakunin.action="selTenpo.asp";
	frmKakunin.target="SubSelTenpo";
	SubSelTenpo = window.open('','SubSelTenpo','Width=400,Height=545,scrollbars=1,toolbar=no,menubar=no,status=no,location=no,resizable=yes');
	frmKakunin.submit();
	frmKakunin.action="kakunin.asp";
	frmKakunin.target="fraMeisai";

}
//追加 Rev 9.10.30 by hashimoto---s

//食材使用設定ウインドウを閉じる
function asjSubSelTenpoWindowChk()
{
	if (SubSelTenpo!=null){
		SubSelTenpo.close();
	}
}

//商品情報画面ｳｲﾝﾄﾞｳを開く
var apDetWin;
var apDisplyFlg;
function asDetWindowOpen(xDisplyFlg,xGyosyaCd,xMakerCD,xMakerPriCd,xComItemCd,xITFCd,xGCd,xGSyokuzaiCd,xFdbFlg,xFlgSecretHin,xFlgSecretKak)
{
var url;
var option;
var xPrm;
var xNewGyosyaCd;
var xProgramName;   <%'遷移先画面名 %>
    
    //商品情報管理区分が「対象外」の場合は処理を抜ける
    if (frmKakunin.rdoShohinInfoKanriKbn1.checked == true){
        switch (xDisplyFlg){
        case 0:
        case 1:
            xProgramName = "商品情報登録";
            break;
        case 2:
            xProgramName = "商品情報表示";
            break;
        }
        alert('商品情報管理区分が対象外のため' + xProgramName + 'はできません');
        return;
    }
    
   	//FDB商品のときは0,それ以外のときは登録業者CDを業者CDに渡す
	if (xFdbFlg=='1'){
		xNewGyosyaCd = 0;
	}else{
		xNewGyosyaCd = xGyosyaCd;
	}

	asDetWindowChk();
	
	//表示ﾌﾗｸﾞ(apDisplyFlg)0;登録ﾓｰﾄﾞ1;更新ﾓｰﾄﾞ
	if(xDisplyFlg == 0 || xDisplyFlg == 1){
		xPrm ="GyosyaCd=" + xNewGyosyaCd + "&HyojiFlg=" + xDisplyFlg + "&MakerCd=" + xMakerCD + "&MakerPrvCd=" + xMakerPriCd + "&CmGoodsCd=" + xComItemCd + "&hidITFCode=" + xITFCd + "&GCd=" + xGCd + "&GSyokuzaiCd=" + xGSyokuzaiCd;
		url = '../../../Safetyfood/fm/fmf025/default.asp?' + xPrm;
	}
	//表示ﾌﾗｸﾞ(apDisplyFlg) 2;閲覧ﾓｰﾄﾞ
	else if(xDisplyFlg == 2){
		xPrm ="GyosyaCd=" + xNewGyosyaCd + "&HyojiFlg=" + xDisplyFlg + "&MakerCd=" + xMakerCD + "&MakerPrvCd=" + xMakerPriCd + "&CmGoodsCd=" + xComItemCd + "&hidITFCode=" + xITFCd + "&GCd=" + xGCd + "&GSyokuzaiCd=" + xGSyokuzaiCd + "&hidflgSecretHin=" + xFlgSecretHin + "&hidflgSecretKak=" + xFlgSecretKak;
		url = '../../../Safetyfood/fm/fmf020/default.asp?' + xPrm;
	}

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
//追加 Rev 9.10.30 by hashimoto---e

//add sta Rev 11.1.11
function asjSelectReturn(vControl,vSelFlg){
var jIdx
var jSelIdx
	jSelIdx = vControl.selectedIndex;
	
	if(vControl.length==1){
		if (vSelFlg.value == 'selected'){
			vControl[0].selected = true;
		}else{
			vControl[0].selected = false;
		}
	}else{
		for (jIdx=0; jIdx<vControl.length; jIdx++){
			if (vSelFlg[jIdx].value == 'selected'){
				vControl[jIdx].selected = true;
			}else{
				vControl[jIdx].selected = false;
			}
		}
		if (vSelFlg[jSelIdx].value == 'selected'){
			vControl[jSelIdx].selected = true;
		}else{
			vControl[jSelIdx].selected = false;
		}
	}
}
//add end Rev 11.1.11

//-->
</script>

<%

	'セッションチェック
	if cfSessionChk then 	
		'メイン
		call asMain()
	end if
	
sub asMain()
	
	
	'フォーマット関数読み込み
	call cfFormatNumber
	Call csRoundNumber

	'セッション・リクエストデータゲット
	call asDataGet

	'発注基本データ取得
	If Not afGetHKihonDate() Then
		apintTokusyuFlg = 0
	End If
	
	
	if Request("hidUpdate")="1" then
		if Not(afKoushinChk) then exit sub
		call afUpdateData
		exit sub
	else
		if Not(afGetTenpo()) then exit sub
		if Not(afGetGyotai()) then exit sub
		call afGetMasterData
	end if
	
	if agstrSyokuzaiNM = "" then
		'ファイルデータゲット
		if afFieldDataGet = false then exit sub
		if afGetSyokuzaiData = false then exit sub
	end if

'' upd-sta 2005/09/16 by H.Abe
	If afGetHaisoPatternData = False Then Exit Sub
'	Call afGetHaisoPatternData
'' upd-end 2005/09/16 by H.Abe

	call asEditHTML

End sub
%>

<%
Sub asDataGet()
'************************************************************************
'*  関数名　　: asDataGet
'*  機能概要　: セッション・リクエストデータセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/25 Ver 001 版数を001とする  by 山村
'*            : 2005/02/22 Rev 5.2.16 配送区分等の追加　by Motono 
'*            : 2005/07/27 Rev5.7.28 配送パターン追加対応 by 安倍
'*			  : 2010/07/30 Rev10.7.30 PB/NB区分を追加　by 神田
'*　　　　　　: 2011/01/11 Rev 11.1.11 食材関連対応 by 神田
'*　	　　  : 2013/02/05 Rev 13.2.5  項目『自社管理項目』追加 by 渡邉
'*            : Rev 14.6.17 項目『商品情報管理区分』メンテナンスを可能とする by 森川
'************************************************************************
Dim xSql

	agintFlg = Request("hidPhase")

''chg sta Rev 11.1.11	
''	agstrSyokuzaiCd		= Request("hidSyokuzaiCd")			'企業食材CD
	agstrSyokuzaiCd		= Trim(Request("hidSyokuzaiCd"))	'企業食材CD
''chg end Rev 11.1.11
	agstrSyokuzaiNM		= Request("txtSyokuzaiNM")			'食材名称
	agstrSyokuzaiKana	= Request("txtSyokuzaiKanaNM")		'食材名称カナ
	agstrKKSyokuzaiNM	= Request("hidKKSyokuzaiNM")		'食材名称
	agstrKKSyokuzaiKanaNM= Request("hidKKSyokuzaiKanaNM")	'食材名称カナ
	agstrKikaku			= Request("hidKikaku")				'規格
	agstrKikakuKanaNm	= Request("hidKikakuKana")			'規格ｶﾅ名称
	aglngHaisobumonCd	= cfSetDefaultClear(Request("selHaisoBumon"),0)			'配送部門コード
	aglngTanniCd		= Request("selTani")				'調理単位コード
	aglngBairitu		= Request("txtBairitu")				'調理倍率
	aglngHaiki			= Request("txtHaiki")				'廃棄率
	agintSiireKBN		= Request("selSiireKBN")			'仕入区分
	agintKeihiKBN		= Request("selKeihiKBN")			'経費区分
	aglngTanabanCd		= cfSetDefaultClear(Request("selTanaban"),0)				'棚番コード
	agstrSinKaishi		= Request("hidSinSiireYMD")			'新仕入先開始日
	aglngKyuID		 	= Request("hidKyuID")				'旧食材ID
	aglngSinID		 	= Request("hidSinID")				'新食材ID
	aglngZaiko		 	= cfSetDefaultClear(Request("selZaiko"),0)				'在庫単位
	aglngHattyu		 	= cfSetDefaultClear(Request("selHattyu"),0)				'発注単位
	aglngHonbuIrisu	 	= cfSetDefaultClear(Request("txtIrisu"),1)				'本部入数
	aglngHurikae	 	= cfSetDefaultClear(Request("txtHurikae"),0)			'振替単価
	
	agstrYuzaID			= Session("LogonID")				'ユーザーID

	agstrKGyosya		= Request("hidKGyosyaNM")			'業者名称(現状)
	agstrGGyosya		= Request("hidGGyosyaNM")			'業者名称(承認後)
	agstrKGSyokuzaiNM	= Request("hidKGyosyaSyokuzaiNM")	'業者企業食材名称(現状)
	agstrGGSyokuzaiNM	= Request("hidGGyosyaSyokuzaiNM")	'業者企業食材名称(承認後)
	aglngKDaibunruiCd	= Request("hidKDaibunruiCd")		'大分類コード(現状)
	aglngDaibunruiCd	= cfSetDefaultClear(Request("selDaibunrui"),0)			'大分類コード(承認後)
	aglngKChubunruiCd	= Request("hidKChubunruiCd")		'中分類コード(現状)
	aglngChubunruiCd	= cfSetDefaultClear(Request("selChubunrui"),0)			'中分類コード(承認後)
	aglngKHBaika		= Request("hidKHBaika")				'本部売価(現状)
	aglngGHBaika		= Request("txtGHTanka")				'本部売価(承認後)
	aglngKNewHBaika		= Request("hidKNewHBaika")			'本部新売価(現状)
	aglngGNewHBaika		= Request("txtGNewHTanka")			'本部新売価(承認後)
	aglngKTBaika		= Request("hidKTBaika")				'店舗売価(現状)
	aglngGTBaika		= Request("txtGTTanka")				'店舗売価(承認後)
	aglngKNewTBaika		= Request("hidKNewTBaika")			'店舗新売価(現状)
	aglngGNewTBaika		= Request("txtGNewTTanka")			'店舗新売価(承認後)
	aglngKZHBaika		= Request("hidKZHBaika")			'前回本部売価(現状)
	aglngGZHBaika		= Request("hidGZHBaika")			'前回本部売価(承認後)
	aglngKZNewHBaika	= Request("hidKZNewHBaika")			'前回本部新売価(現状)
	aglngGZNewHBaika	= Request("hidGZNewHBaika")			'前回本部新売価(承認後)
	aglngKZTBaika		= Request("hidKZTBaika")			'前回店舗売価(現状)
	aglngGZTBaika		= Request("hidGZTBaika")			'前回店舗売価(承認後)
	aglngKZNewTBaika	= Request("hidKZNewTBaika")			'前回店舗新売価(現状)
	aglngGZNewTBaika	= Request("hidGZNewTBaika")			'前回店舗新売価(承認後)
	agintKSyokutiKbn	= Request("hidKSyokuti")			'諸口区分(現状)
	agintGSyokutiKbn	= Request("hidGSyokuti")			'諸口区分(承認後)
	agintKSoubahinKbn	= Request("hidKSoubahin")			'相場品区分(現状)
	agintGSoubahinKbn	= Request("selGSoubahin")			'相場品区分(承認後)
	if agintGSoubahinKbn="" then agintGSoubahinKbn = "2"
	aglngKTTani			= Request("hidKTTani")				'単価単位(現状)
	aglngGTTani			= Request("selGTTanka")				'単価単位(承認後)
	aglngKHIrisu		= Request("hidKHIrisu")				'発注入数(現状)
	aglngGHIrisu		= Request("txtGHIrisu")				'発注入数(承認後)
	aglngKHTani			= Request("hidKHTani")				'発注単位(現状)
	aglngGHTani			= Request("selGHTanka")				'発注単位(承認後)
	aglngKZeiKbn		= Request("hidKSyohizei")			'消費税区分(現状)
	aglngGZeiKbn		= Request("selGSyohizei")			'消費税区分(承認後)
	agstrKKaishi		= Request("hidKSinTanka")			'新単価開始日(現状)
	agstrGKaishi		= Request("hidGSinTanka")			'新単価開始日(承認後)
	agstrKZKaishi		= Request("hidKZSinTanka")			'前回新単価開始日(現状)
	agstrGZKaishi		= Request("hidGZSinTanka")			'前回新単価開始日(承認後)
	aglngGSyokuzaiCD    = Request("hidGsyokuzaiCD")			'業者食材CD
	agstrGsyokuzaiKNM   = Request("hidGsyokuzaiKNM")		'業者食材ｶﾅ名称
	agintHaccyuKbn      = Request("hidHaccyuKbn")			'発注区分
	agintKbuturyuKbn    = Request("hidKButuryu")			'物流区分(現状)
	agintGbuturyuKbn    = Request("hidGButuryu")			'物流区分(承認後)
	agintGyosyaInin		= Request("hidIninFlg")
	aglngID				= Request("hidID")					'食材ID
	aglngGyosyaCd		= Request("hidGyosyaCd")			'業者CD
	agintKhaccyukbn    = request("hidKhaccyukbn")			'物流区分(現状)
	agintGhaccyukbn    = Request("hidGhaccyukbn")			'物流区分(承認後)

'∞∞∞ 項目追加 05/02/17 ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
	aglngHaisoKbn		= cfSetZero(Request("hidHaisoKbn"))			'配送区分
	if (Request("NewHurikaeDt")="") then
		agstrNewHurikaeDt = "9999/99/99"
	else
		agstrNewHurikaeDt	= Request("NewHurikaeDt")	'新振替単価開始日
	end if	
		agstrNewHurikaeDtY	= Left(agstrNewHurikaeDt,4)		'新振替単価開始日(年)
		agstrNewHurikaeDtM	= Mid(agstrNewHurikaeDt,6,2)	'新振替単価開始日(月)
		agstrNewHurikaeDtD	= Right(agstrNewHurikaeDt,2)	'新振替単価開始日(日)
	aglngHurikaeKbn		= Request("hidHurikaeKbn")			'振替単価適用区分
	if aglngHurikaeKbn="" then aglngHurikaeKbn = "2"
	aglngNewHurikaeKbn	= Request("hidNewHurikaeKbn")		'新振替単価適用区分
	if aglngNewHurikaeKbn="" then aglngNewHurikaeKbn = "2"
	aglngNewHurikae		= cfSetDefaultClear(Request("txtNewHurikae"),0)			'新振替単価
'∞∞∞ 項目追加 05/02/17 ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
'----Rev 10.7.30---------------s
	agstrPbNbKbn	= Request("hidPbNbKBN")					'PB/NB区分
'----Rev 10.7.30---------------e
'----Rev 13.2.5---------------s
	agstrJisyakanri		= Request("hidJisyakanri")				'自社管理項目
'----Rev 13.2.5---------------e

	'add 2013/05/27
	apintLossKbn		= Request("rdoLossKbn")				'ロス管理対象区分
	
	apintShohinInfoKanriDispFlg = Request("hidShohinInfoKanriDispFlg")		'商品情報管理区分表示ﾌﾗｸﾞ
	agintShohinInfoKanriKbn = Request("rdoShohinInfoKanriKbn")              '商品情報管理区分

	aglngKigyoCd		= Session("wk_ComCd")

	'単価適用区分(現状)
	aglngKTankaTekiyouKbn = Request("hidKTankaTekiyouKbn")
	'単価適用区分(承認後)
	aglngGTankaTekiyouKbn = Request("hidGTankaTekiyouKbn")
	'新単価適用区分(現状)
	aglngKShinTankaTekiyouKbn = Request("hidKShinTankaTekiyouKbn")
	'新単価適用区分(承認後)
	aglngGShinTankaTekiyouKbn = Request("hidGShinTankaTekiyouKbn")
	'配送パターンCD
	aglngHaisoPatternCd = Request("hidHaisoPatternCd")
	if cstr(request("hidKidouFlg")) = "1" or Request("hidUpdate")="1" then
	'add sta Rev 11.1.11
		apstrGToriKaisi  = Request("hidGKaishiYMD")	'業者取扱開始日
		apstrGToriSyuryo = Request("hidGSyuryoYMD")	'業者取扱終了日
	'add end Rev 11.1.11
		agstrToriKaisi		= Request("hidKaishiYMD")			'取扱開始日
		agstrToriSyuryo		= Request("hidSyuryoYMD")			'取扱終了日
	else
	'add sta Rev 11.1.11
		apstrGToriKaisi  = Request("hidKaishiYMD")	'業者取扱開始日
		apstrGToriSyuryo = Request("hidSyuryoYMD")	'業者取扱終了日
	'add end Rev 11.1.11
		agstrToriKaisi		= Request("hidGKaishiYMD")			'取扱開始日
		agstrToriSyuryo		= Request("hidGSyuryoYMD")			'取扱終了日
	end if
	
	
	xSql = "SELECT 使用食材設定区分 FROM M_企業修正 WHERE 企業CD=" & Session("WK_ComCd") 

    agintSyokuKbn = "0" '初期化
    call cfGetSearchData(xSql, agintSyokuKbn, true)

End Sub
%>

<%
Function afFieldDataGet()
'************************************************************************
'*  関数名　　: afFieldDataGet
'*  機能概要　: データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/25 Ver 001    版数を001とする       by 山村
'*  　　　　　: 2005/02/16 Ver 5.2.16 配送区分等の項目追加  by 元野
'*            : 2005/07/28 Rev5.7.28 配送パターン追加対応 by 安倍
'*			  : 2010/07/30 Rev10.7.30 PB/NB区分を追加 by 神田
'*　        　: 2013/02/05 Rev 13.2.5  項目『自社管理項目』追加 by 渡邉
'*　        　: 2013/05/29 Rev 13.5.29 項目『ロス管理対象区分』追加 by 佐藤
'************************************************************************
Dim aplngReccnt
Dim apintTemp
Dim xTmep()

	afFieldDataGet = false
	
	'*-*-*-*-*-*-*-*-*-*-*-*
	' モードチェック
	'*-*-*-*-*-*-*-*-*-*-*-*
	agstrSql = " SELECT" & _
			   " VM_企業食材一覧.企業食材CD" & _
			   ",VM_企業食材一覧.企業食材名称" & _
			   ",VM_企業食材一覧.企業食材ｶﾅ名称" & _
			   ",VM_企業食材一覧.半製品区分" & _
			   ",VM_企業食材一覧.規格" & _
			   ",VM_企業食材一覧.規格ｶﾅ名称" & _
			   ",VM_企業食材一覧.取扱開始日" & _
			   ",VM_企業食材一覧.取扱終了日" & _
			   ",VM_企業食材一覧.大分類CD" & _
			   ",VM_企業食材一覧.中分類CD" & _
			   ",VM_企業食材一覧.配送部門CD" & _
			   ",VM_企業食材一覧.調理単位CD" & _
			   ",VM_企業食材一覧.調理倍率" & _
			   ",VM_企業食材一覧.廃棄率" & _
			   ",VM_企業食材一覧.仕入区分" & _
			   ",VM_企業食材一覧.経費区分" & _
			   ",VM_企業食材一覧.棚番CD"
			   
	agstrSql = agstrSql & _
			   ",VM_企業食材一覧.現使用区分" & _
			   ",VM_企業食材一覧.使用区分" & _
			   ",VM_企業食材一覧.本部在庫単位" & _
			   ",VM_企業食材一覧.本部発注単位" & _
			   ",case when VM_企業食材一覧.本部入数 is null then 0 else 本部入数 end" & _
			   ",VM_企業食材一覧.振替単価" & _
			   ",CASE WHEN 修正日付 IS NULL OR 修正日付 = '' THEN 登録日付 ELSE 修正日付 END " & _
			   ",CASE WHEN 企業反映日付 IS NULL THEN '' ELSE 企業反映日付 END" & _
			   ",VM_企業食材一覧.業者CD" & _
			   ",VM_企業食材一覧.配送区分" & _
			   ",VM_企業食材一覧.新振替単価開始日" & _
			   ",VM_企業食材一覧.振替単価適用区分" & _
			   ",VM_企業食材一覧.新振替単価適用区分" & _
			   ",VM_企業食材一覧.新振替単価"

'----追加-------			   
	agstrSql = agstrSql & _
			   ",VM_企業食材一覧.商品区分" & _
			   ",VM_企業食材一覧.自社管理項目"
'-----------------

				'2013/05/29 add
	agstrSql = agstrSql & _
				",VM_企業食材一覧.ロス管理対象区分"

	agstrSql = agstrSql & _
			   " FROM VM_企業食材一覧 " & _
			   " WHERE VM_企業食材一覧.食材ID=" & aglngID & ""
		

	agblnResultFlg = cfMkArraySearchData(agstrSql,aplngReccnt,agstrSyokuzaiData,True)

	Select Case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		agstrMsg = "業者食材"
		call asDispHTML(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afFieldDataGet(syonin.asp)" & "【SQL】" & agstrSql, "Error","gmf430")
		call asDispHTML(SQL_NG)
		exit function
	case else

		if not isNull(agstrSyokuzaiData(23,0)) then
			if cstr(agstrSyokuzaiData(23,0)) <= cstr(agstrSyokuzaiData(24,0)) and cstr(request("hidKidouFlg")) <> "1" then
			'他のﾕｰｻﾞにより更新済み
				call asDispHTML(200)
				exit function
			end if
		end if
		'データのセット
		agstrSyokuzaiCd			= Trim(agstrSyokuzaiData(0,0))	
		agstrKKSyokuzaiNM		= agstrSyokuzaiData(1,0)	
		agstrKKSyokuzaiKanaNM	= agstrSyokuzaiData(2,0)	
		agstrHanseihin			= agstrSyokuzaiData(3,0)	
		agstrKikaku				= agstrSyokuzaiData(4,0)	
		agstrKikakuKanaNm		= agstrSyokuzaiData(5,0)	
		agstrToriKaisi			= agstrSyokuzaiData(6,0)	
		agstrToriSyuryo			= agstrSyokuzaiData(7,0)	
		aglngDaibunruiCd		= agstrSyokuzaiData(8,0)	
		aglngChubunruiCd		= agstrSyokuzaiData(9,0)	
		aglngHaisobumonCd		= agstrSyokuzaiData(10,0)	
		aglngTanniCd			= agstrSyokuzaiData(11,0)	
		aglngBairitu			= agstrSyokuzaiData(12,0)	
		aglngHaiki				= ccur(agstrSyokuzaiData(13,0))
		agintSiireKBN			= agstrSyokuzaiData(14,0)	
		agintKeihiKBN			= agstrSyokuzaiData(15,0)	
		aglngTanabanCd			= agstrSyokuzaiData(16,0)	
		aglngKyuID				= agstrSyokuzaiData(17,0)	
		aglngSinID				= agstrSyokuzaiData(18,0)	
		aglngZaiko				= agstrSyokuzaiData(19,0)	
		aglngHattyu				= agstrSyokuzaiData(20,0)	
		aglngHonbuIrisu			= ccur(agstrSyokuzaiData(21,0))
		if aglngHonbuIrisu < 0 then aglngHonbuIrisu = 1
		aglngHurikae			= ccur(agstrSyokuzaiData(22,0))
		aglngGyosyaCd			= agstrSyokuzaiData(25,0)
'∞∞∞ 項目追加 05/02/17 ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
		aglngHaisoKbn			= agstrSyokuzaiData(26,0)
		agstrNewHurikaeDt		= agstrSyokuzaiData(27,0)
			agstrNewHurikaeDtY	= Left(agstrNewHurikaeDt,4)
			agstrNewHurikaeDtM	= Mid(agstrNewHurikaeDt,6,2)
			agstrNewHurikaeDtD	= Right(agstrNewHurikaeDt,2)
		aglngHurikaeKbn			= cfSetDefaultClear(agstrSyokuzaiData(28,0),2)
		aglngNewHurikaeKbn		= cfSetDefaultClear(agstrSyokuzaiData(29,0),2)
		aglngNewHurikae			= ccur(agstrSyokuzaiData(30,0))
'∞∞∞ 項目追加 05/02/17 ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
'----Rev 10.7.30---------------s
		agstrPbNbKbn			= agstrSyokuzaiData(31,0)
'----Rev 10.7.30---------------e
		
		if isNull(agstrSyokuzaiData(8,0)) then
		'企業食材マスタがない場合は初期値を設定	
			agstrHanseihin		= 0
			aglngHaisobumonCd	= 0
			aglngTanniCd		= 0
			aglngBairitu		= 1
			aglngHaiki			= 0
			agintSiireKBN		= 0
			agintKeihiKBN		= 0
			aglngTanabanCd		= 0
			aglngZaiko			= 0
			aglngHattyu			= 0
			aglngHonbuIrisu		= 1
			aglngHurikae		= 0
			aglngKyuID			= 0
			aglngSinID			= 0
			'----Rev 10.7.30------s
			agstrPbNbKbn = 1
			'----Rev 10.7.30------e
		end if
			 
	end select	
	
	if cstr(request("hidKidouFlg")) <> "1" then
		'企業食材マスタのデータ有無チェック
		' VM_企業食材一覧の大分類CDが未設定ならば
		if isNull(agstrSyokuzaiData(8,0)) then
				agintFlg = DATA_INS_INS		'新規モード
		else
			' VM_企業食材一覧の使用区分より条件分岐
			select case clng(aglngSinID)
			case 1
			'一致食材あり
				agintFlg = DATA_UPD_OLD		'更新モード(旧仕入先)
			case 0
			'一致食材なし
				agintFlg = DATA_INS_UPD		'新規モード(新仕入先)
			end select
		end if
	else
		select case request("hidTankaFlg")
		case "1"
			agintFlg = DATA_INS_INS_ICHIRAN		'一覧遷移時新規モード
		case "3","5"
			select case clng(aglngSinID)
			case 1
			'一致食材あり
				agintFlg = DATA_UPD_OLD_ICHIRAN		'一覧遷移時更新モード(旧仕入先)
			case 0
			'一致食材なし
				agintFlg = DATA_UPD_TT_ICHIRAN		'一覧遷移時更新モード(地区単価設定)
			end select
		case "4"
			if isNull(agstrSyokuzaiData(8,0)) then
				agintFlg = DATA_INS_INS_ICHIRAN		'一覧遷移時新規モード
			else
				agintFlg = DATA_INS_UPD_ICHIRAN		'一覧遷移時新規モード(新仕入先)
			end if
		end select
		if isNull(agstrSyokuzaiData(3,0)) then
			agintFlg = DATA_INS_INS_ICHIRAN		'一覧遷移時新規モード
		END IF
	end if
	
	'if apintTokusyuFlg = 1 then
	if (apintTokusyuFlg = 1 or apintTokusyuFlg = 2) then
		if isNull(agstrSyokuzaiData(32,0)) then
			agstrJisyakanri = ""
		else
			agstrJisyakanri = agstrSyokuzaiData(32,0)	'自社管理項目
		end if
	else
		agstrJisyakanri = ""
	end if
	
	'add 2013/05/29
	'ロス管理対象区分
	if (apintTokusyuFlg = 2) then
		if isNull(agstrSyokuzaiData(33,0)) then
			'初期値は1:対象(棚ロス、廃棄ロス)
			apintLossKbn = "1"
		else
			apintLossKbn = agstrSyokuzaiData(33,0)	'ロス管理対象区分
		end if
	else
		apintLossKbn = ""
	end if
		
	
	afFieldDataGet = true
	
end function

function afGetMasterData()
'************************************************************************
'*  関数名　　: afGetMasterData
'*  機能概要　: マスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/25 Ver 001 版数を001とする  by 山村
'*			  : 2010/07/30 Rev 10.7.30 PB/NB区分を追加　by 神田
'*　　　　　　: 2011/01/11 Rev 11.1.11 相場品(通常)を削除　by 神田
'************************************************************************

	afGetMasterData=false
	
	'*-*-*-*-*-*-*-*-*-*-*-*
	' 大分類マスタチェック
	'*-*-*-*-*-*-*-*-*-*-*-*
	agstrSql = " SELECT" & _
			   " 大分類CD" & _
			   ",大分類名称" & _
			   " FROM M_大分類" & _
			   " WHERE 企業CD=" & aglngKigyoCd & _
			   " ORDER BY 大分類CD"

	agblnResultFlg = cfMkArraySearchData(agstrSql,aglngDaibunruiCnt,agstrDaiBunruiData,True)

	Select Case agblnResultFlg
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetMasterData(syonin.asp)" & "【SQL】" & agstrSql, "Error","gmf430")
		call asDispHTML(SQL_NG)
		exit function
	case else
		'*-*-*-*-*-*-*-*-*-*-*-*
		' 中分類マスタチェック
		'*-*-*-*-*-*-*-*-*-*-*-*
		agstrSql = " SELECT" & _
				   " 大分類CD" & _
				   ",中分類CD" & _
				   ",中分類名称" & _
				   " FROM M_中分類" & _
				   " WHERE 企業CD=" & aglngKigyoCd & _
				   " ORDER BY 大分類CD,中分類CD"

		agblnResultFlg = cfMkArraySearchData(agstrSql,aglngChubunruiCnt,agstrChuBunruiData,True)

		Select Case agblnResultFlg
		case SQL_NG
		'エラー
			call csOutputLogTxt(err.number, "afGetMasterData(syonin.asp)" & "【SQL】" & agstrSql, "Error","gmf430")
			call asDispHTML(SQL_NG)
			exit function
		end select	

		'親子コンボ用の配列を作成する
		cgstrSecondValueNm	= "valChubunrui"								'中分類リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtChubunrui"									'中分類リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntChubunrui"								'中分類リスト組織上位毎カウント JAVA格納配列名
		call csMoveArray(agstrDaiBunruiData,cgintFirst)						'配列セット(大分類)
		call csMoveArray(agstrChuBunruiData,cgintSecond)					'配列セット(中分類)
		call csMakeSecondArray(agblnResultFlg,aglngDaibunruiCnt,0,0,1,2)	'Java配列セット
		'コンボ関数呼び出し
		Call csChgSecondListValue

	end select	

	'*-*-*-*-*-*-*-*-*-*-*-*
	' 配送部門マスタチェック
	'*-*-*-*-*-*-*-*-*-*-*-*
	agstrSql = " SELECT" & _
			   " 店舗CD" & _
			   ",店舗名称" & _
			   " FROM M_店舗" & _
			   " WHERE ((企業CD=" & aglngKigyoCd & ") AND " & _
			   " (店舗区分=2))" & _
			   " ORDER BY 企業CD,店舗CD"
			   
	agblnResultFlg = cfMkArraySearchData(agstrSql,aglngHaisoCnt,agstrHaisouBumonData,True)

	Select Case agblnResultFlg
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetMasterData(syonin.asp)" & "【SQL】" & agstrSql, "Error","gmf430")
		call asDispHTML(SQL_NG)
		exit function
	end select	

	'*-*-*-*-*-*-*-*-*-*-*-*
	' 単位マスタチェック
	'*-*-*-*-*-*-*-*-*-*-*-*
	agstrSql = " SELECT" & _
			   " 単位CD" & _
			   ",単位名称" & _
			   " FROM M_単位" & _
			   " ORDER BY 単位CD"

	agblnResultFlg = cfMkArraySearchData(agstrSql,aglngTaniCnt,agstrTaniData,True)

	Select Case agblnResultFlg
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetMasterData(syonin.asp)" & "【SQL】" & agstrSql, "Error","gmf430")
		call asDispHTML(SQL_NG)
		exit function
	end select	

	'*-*-*-*-*-*-*-*-*-*-*-*
	' 棚番マスタチェック
	'*-*-*-*-*-*-*-*-*-*-*-*
	agstrSql = " SELECT" & _
			   " 棚番CD" & _
			   ",棚番名称" & _
			   " FROM M_棚番" & _
			   " WHERE 企業CD=" & aglngKigyoCd & _
			   " ORDER BY 企業CD,棚番CD"

	agblnResultFlg = cfMkArraySearchData(agstrSql,aglngTanabanCnt,agstrTanabanData,True)

	Select Case agblnResultFlg
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetMasterData(syonin.asp)" & "【SQL】" & agstrSql, "Error","gmf430")
		call asDispHTML(SQL_NG)
		exit function
	end select	

	'*-*-*-*-*-*-*-*-*-*-*-*-*-
	' 仕入区分を配列にセット
	'*-*-*-*-*-*-*-*-*-*-*-*-*-
		Redim agstrSiireData(1,1)
	
		agstrSiireData(0,0)="0"
		agstrSiireData(0,1)="1"
		agstrSiireData(1,0)="仕入"
		agstrSiireData(1,1)="本部出庫"
	
	'*-*-*-*-*-*-*-*-*-*-*-*-*-
	' 経費区分を配列にセット
	'*-*-*-*-*-*-*-*-*-*-*-*-*-
		Redim agstrKeihiData(1,1)

		agstrKeihiData(0,0)="0"
		agstrKeihiData(0,1)="1"
		agstrKeihiData(1,0)="仕入"
		agstrKeihiData(1,1)="消耗品"

	'*-*-*-*-*-*-*-*-*-*-*-*-*-
	' 消費税区分を配列にセット
	'*-*-*-*-*-*-*-*-*-*-*-*-*-
		Redim agstrZeiKbnTbl(1,2)
	
		agstrZeiKbnTbl(0,0)="0"
		agstrZeiKbnTbl(0,1)="1"
		agstrZeiKbnTbl(0,2)="2"
		agstrZeiKbnTbl(1,0)="外税"
		agstrZeiKbnTbl(1,1)="内税"
		agstrZeiKbnTbl(1,2)="非課税"

	'*-*-*-*-*-*-*-*-*-*-*-*-*-
	' 諸口区分を配列にセット
	'*-*-*-*-*-*-*-*-*-*-*-*-*-
		Redim agstrSyokutiData(1,1)

		agstrSyokutiData(0,0)="0"
		agstrSyokutiData(0,1)="1"
		agstrSyokutiData(1,0)="　"
		agstrSyokutiData(1,1)="諸口"

	'*-*-*-*-*-*-*-*-*-*-*-*-*-
	' 相場品区分を配列にセット
	'*-*-*-*-*-*-*-*-*-*-*-*-*-
''chg sta Rev 11.1.11
''		Redim agstrSoubaData(1,2)
		Redim agstrSoubaData(1,1)

		agstrSoubaData(0,0)="0"
''		agstrSoubaData(0,1)="1"
''		agstrSoubaData(0,2)="2"
		agstrSoubaData(0,1)="2"
		agstrSoubaData(1,0)="　"
''		agstrSoubaData(1,1)="相場品(通常)"
''		agstrSoubaData(1,2)="相場品"
		agstrSoubaData(1,1)="相場品"
''chg end Rev 11.1.11

	'*-*-*-*-*-*-*-*-*-*-*-*-*-
	' 物流区分を配列にセット
	'*-*-*-*-*-*-*-*-*-*-*-*-*-		
		Redim agstrButuryuData(1,2)
		
		agstrButuryuData(0,0)="0"
		agstrButuryuData(0,1)="1"
		agstrButuryuData(0,2)="2"
		agstrButuryuData(1,0)="直送"
		agstrButuryuData(1,1)="一括物流"
		agstrButuryuData(1,2)="共同配送"
		
		Redim agstrHaccyukbnData(1,1)
		agstrHaccyukbnData(0,0)="0"
		agstrHaccyukbnData(0,1)="1"
		agstrHaccyukbnData(1,0)="通常"
		agstrHaccyukbnData(1,1)="二次店発注"
		
	'*-*-*-*-*-*-*-*-*-*-*-*-*-
	' PB/NB区分を配列にセット
	'*-*-*-*-*-*-*-*-*-*-*-*-*-
		Redim agstrPbNbData(1,1)

		agstrPbNbData(0,0)="1"
		agstrPbNbData(0,1)="2"
		agstrPbNbData(1,0)="NB商品"
		agstrPbNbData(1,1)="PB商品"

	afGetMasterData = true

End Function
%>

<%
Function afGetSyokuzaiData()
'************************************************************************
'*  関数名　　: afGetSyokuzaiData
'*  機能概要　: 新旧業者企業食材マスタゲット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/25 Ver 001 版数を001とする  by 山村
'*            : 2005/02/22 Rev 5.2.16 配送区分等の追加　by Motono 
'*            : 2005/07/28 Rev 5.7.28 配送パターン追加対応 by 安倍
'*　　　　　　: 2011/01/11 Rev 11.1.11 業者取扱開始日/業者取扱終了日を追加 by 神田
'*            : Rev 14.6.17 項目『商品情報管理区分』メンテナンスを可能とする by 森川
'************************************************************************
Dim aplngReccnt
Dim apintCnt

	afGetSyokuzaiData = false

	select case cint(agintFlg)
	case DATA_INS_INS,DATA_INS_INS_ICHIRAN
		agstrSql = " SELECT" & _
				   " VM_企業仕入先.仕入先略称 " & _
				   ",VM_企業仕入先.仕入先略称 " & _
				   ",M_業者企業食材.業者食材名称" & _
				   ",M_業者企業食材.業者食材名称" & _
				   ",M_業者企業食材.大分類CD" & _    
				   ",M_業者企業食材.大分類CD" & _    
				   ",M_業者企業食材.中分類CD" & _   
				   ",M_業者企業食材.中分類CD" & _   
				   ",M_業者企業食材.業者新単価開始日" & _
				   ",M_業者企業食材.業者新単価開始日" & _
				   ",M_業者企業食材.業者本部旧売価" & _
				   ",M_業者企業食材.業者本部旧売価" & _
				   ",M_業者企業食材.業者本部新売価" & _
				   ",M_業者企業食材.業者本部新売価" & _
				   ",M_業者企業食材.業者店舗旧売価" & _
				   ",M_業者企業食材.業者店舗旧売価" & _
				   ",M_業者企業食材.業者店舗新売価" & _
				   ",M_業者企業食材.業者店舗新売価" & _
				   ",M_業者企業食材.業者前回新単価開始日" & _
				   ",M_業者企業食材.前回新単価開始日" & _
				   ",M_業者企業食材.業者前回本部旧売価" & _
				   ",M_業者企業食材.前回本部旧売価" & _
				   ",M_業者企業食材.業者前回本部新売価" & _
				   ",M_業者企業食材.前回本部新売価" & _
				   ",M_業者企業食材.業者前回店舗旧売価" & _
				   ",M_業者企業食材.前回店舗旧売価" & _
				   ",M_業者企業食材.業者前回店舗新売価" & _
				   ",M_業者企業食材.前回店舗新売価" & _
				   ",M_業者企業食材.業者単価単位" & _  
				   ",M_業者企業食材.業者単価単位" & _  
				   ",M_業者企業食材.業者発注単位" & _  
				   ",M_業者企業食材.業者発注単位" & _  
				   ",M_業者企業食材.業者発注入数" & _  
				   ",M_業者企業食材.業者発注入数" & _  
				   ",M_業者企業食材.業者消費税区分" & _    
				   ",M_業者企業食材.業者消費税区分" & _    
				   ",M_業者企業食材.諸口区分" & _ 
				   ",M_業者企業食材.諸口区分" & _ 
				   ",M_業者企業食材.業者相場品区分" & _  
				   ",M_業者企業食材.業者相場品区分" & _  
				   ",M_業者企業食材.企業食材名称" & _  
				   ",M_業者企業食材.企業食材ｶﾅ名称" & _  
				   ",'9999/99/99'" & _
				   ",M_業者企業食材.業者食材ｶﾅ名称" & _  
				   ",M_業者企業食材.業者食材CD" & _
				   ",CASE WHEN M_業者企業食材.登録日付 IS NULL THEN 5 ELSE VM_企業仕入先.発注区分 END" & _
				   ",M_業者企業食材.業者物流区分" & _
				   ",M_業者企業食材.業者物流区分" & _
				   ",VM_企業仕入先.業者委任ﾌﾗｸﾞ" & _
				   ",M_業者企業食材.発注区分" & _  
				   ",M_業者企業食材.発注区分"
		' 企業食材一覧画面から遷移した場合
		If agintFlg = DATA_INS_INS_ICHIRAN Then
			agstrSql = agstrSql & ", M_業者企業食材.店舗旧単価適用区分 "
			agstrSql = agstrSql & ", M_業者企業食材.業者店舗旧単価適用区分 "
			agstrSql = agstrSql & ", M_業者企業食材.店舗新単価適用区分 "
			agstrSql = agstrSql & ", M_業者企業食材.業者店舗新単価適用区分 "
		Else
			agstrSql = agstrSql & ", M_業者企業食材.業者店舗旧単価適用区分 "
			agstrSql = agstrSql & ", M_業者企業食材.業者店舗旧単価適用区分 "
			agstrSql = agstrSql & ", M_業者企業食材.業者店舗新単価適用区分 "
			agstrSql = agstrSql & ", M_業者企業食材.業者店舗新単価適用区分 "
		End If
		agstrSql = agstrSql & ", M_業者企業食材.配送パターンCD "
'add sta Rev 11.1.11
		agstrSql = agstrSql & ", M_業者企業食材.業者取扱開始日"
		agstrSql = agstrSql & ", M_業者企業食材.業者取扱終了日"
'add end Rev 11.1.11
        agstrSql = agstrSql & ", M_業者企業食材.商品情報管理区分"
		
		agstrSql = agstrSql & _
				   " FROM M_業者企業食材 INNER JOIN VM_企業仕入先 ON " & _
				   " M_業者企業食材.業者CD = VM_企業仕入先.仕入先CD AND " & _
				   " M_業者企業食材.企業CD = VM_企業仕入先.企業CD " & _
				   " WHERE M_業者企業食材.食材ID = " & aglngID
	case DATA_UPD_OLD,DATA_INS_UPD
		agstrSql = " SELECT" & _
				   " VM_企業仕入先.仕入先略称 " & _
				   ",VM_企業仕入先.仕入先略称 " & _
				   ",M_業者企業食材.業者食材名称" & _
				   ",M_業者企業食材.業者食材名称" & _
				   ",M_企業食材.大分類CD" & _    
				   ",CASE WHEN 業者委任ﾌﾗｸﾞ=1 THEN M_業者企業食材.大分類CD ELSE M_企業食材.大分類CD END" & _    
				   ",M_企業食材.中分類CD" & _   
				   ",CASE WHEN 業者委任ﾌﾗｸﾞ=1 THEN M_業者企業食材.中分類CD ELSE M_企業食材.中分類CD END" & _    
				   ",M_業者企業食材.新単価開始日" & _
				   ",M_業者企業食材.業者新単価開始日" & _
				   ",M_業者企業食材.本部旧売価" & _
				   ",M_業者企業食材.業者本部旧売価" & _
				   ",M_業者企業食材.本部新売価" & _
				   ",M_業者企業食材.業者本部新売価" & _
				   ",M_業者企業食材.店舗旧売価" & _
				   ",M_業者企業食材.業者店舗旧売価" & _
				   ",M_業者企業食材.店舗新売価" & _
				   ",M_業者企業食材.業者店舗新売価" & _
				   ",M_業者企業食材.前回新単価開始日" & _
				   ",M_業者企業食材.前回新単価開始日" & _
				   ",M_業者企業食材.前回本部旧売価" & _
				   ",M_業者企業食材.前回本部旧売価" & _
				   ",M_業者企業食材.前回本部新売価" & _
				   ",M_業者企業食材.前回本部新売価" & _
				   ",M_業者企業食材.前回店舗旧売価" & _
				   ",M_業者企業食材.前回店舗旧売価" & _
				   ",M_業者企業食材.前回店舗新売価" & _
				   ",M_業者企業食材.前回店舗新売価" & _
				   ",M_業者企業食材.単価単位" & _  
				   ",M_業者企業食材.業者単価単位" & _  
				   ",M_業者企業食材.発注単位" & _  
				   ",M_業者企業食材.業者発注単位" & _  
				   ",M_業者企業食材.発注入数" & _  
				   ",M_業者企業食材.業者発注入数" & _  
				   ",M_業者企業食材.消費税区分" & _    
				   ",M_業者企業食材.業者消費税区分" & _    
				   ",M_業者企業食材.諸口区分" & _ 
				   ",M_業者企業食材.諸口区分" & _ 
				   ",M_業者企業食材.相場品区分" & _  
				   ",M_業者企業食材.業者相場品区分" & _  
				   ",CASE WHEN 業者委任ﾌﾗｸﾞ=1 THEN M_業者企業食材.企業食材名称 ELSE M_企業食材.企業食材名称 END" & _    
				   ",CASE WHEN 業者委任ﾌﾗｸﾞ=1 THEN M_業者企業食材.企業食材ｶﾅ名称 ELSE M_企業食材.企業食材ｶﾅ名称 END" & _    
				   ",M_企業食材.新仕入先開始日"  & _
				   ",M_業者企業食材.業者食材ｶﾅ名称" & _  
				   ",M_業者企業食材.業者食材CD" & _
				   ",CASE WHEN M_業者企業食材.登録日付 IS NULL THEN 5 ELSE VM_企業仕入先.発注区分 END" & _
				   ",M_業者企業食材.物流区分" & _
				   ",M_業者企業食材.業者物流区分" & _
				   ",VM_企業仕入先.業者委任ﾌﾗｸﾞ" & _
				   ",M_業者企業食材.発注区分" & _  
				   ",M_業者企業食材.業者発注区分"
		' 食材承認一覧画面から遷移するパターンしかない
		If agintFlg = DATA_UPD_OLD Then
			agstrSql = agstrSql & ", M_業者企業食材.店舗旧単価適用区分 "
			agstrSql = agstrSql & ", M_業者企業食材.業者店舗旧単価適用区分 "
			agstrSql = agstrSql & ", M_業者企業食材.店舗新単価適用区分 "
			agstrSql = agstrSql & ", M_業者企業食材.業者店舗新単価適用区分 "
		Else
			agstrSql = agstrSql & ", M_業者企業食材.業者店舗旧単価適用区分 "
			agstrSql = agstrSql & ", M_業者企業食材.業者店舗旧単価適用区分 "
			agstrSql = agstrSql & ", M_業者企業食材.業者店舗新単価適用区分 "
			agstrSql = agstrSql & ", M_業者企業食材.業者店舗新単価適用区分 "
		End If
		agstrSql = agstrSql & ", M_業者企業食材.配送パターンCD "
'add sta Rev 11.1.11
		agstrSql = agstrSql & ", M_業者企業食材.業者取扱開始日"
		agstrSql = agstrSql & ", M_業者企業食材.業者取扱終了日"
'add end Rev 11.1.11
        agstrSql = agstrSql & ", M_業者企業食材.商品情報管理区分"
        
		agstrSql = agstrSql & _
				   " FROM M_企業食材 INNER JOIN M_業者企業食材 ON " & _
				   " M_業者企業食材.企業CD = M_企業食材.企業CD " & _
				   " AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD " & _
				   " INNER JOIN VM_企業仕入先 ON " & _
				   " M_業者企業食材.業者CD = VM_企業仕入先.仕入先CD AND " & _
				   " M_業者企業食材.企業CD = VM_企業仕入先.企業CD " & _
				   " WHERE M_業者企業食材.食材ID = " & aglngID	   

	case DATA_UPD_OLD_ICHIRAN,DATA_UPD_NEW_ICHIRAN,DATA_UPD_TT_ICHIRAN,DATA_INS_UPD_ICHIRAN
		agstrSql = " SELECT" & _
				   " VM_企業仕入先.仕入先略称 " & _
				   ",VM_企業仕入先.仕入先略称 " & _
				   ",M_業者企業食材.業者食材名称" & _
				   ",M_業者企業食材.業者食材名称" & _
				   ",M_業者企業食材.大分類CD" & _ 
				   ",M_企業食材.大分類CD" & _    
				   ",M_業者企業食材.中分類CD" & _    
				   ",M_企業食材.中分類CD" & _   
				   ",M_業者企業食材.業者新単価開始日" & _
				   ",M_業者企業食材.新単価開始日" & _
				   ",M_業者企業食材.業者本部旧売価" & _
				   ",M_業者企業食材.本部旧売価" & _
				   ",M_業者企業食材.業者本部新売価" & _
				   ",M_業者企業食材.本部新売価" & _
				   ",M_業者企業食材.業者店舗旧売価" & _
				   ",M_業者企業食材.店舗旧売価" & _
				   ",M_業者企業食材.業者店舗新売価" & _
				   ",M_業者企業食材.店舗新売価" & _
				   ",M_業者企業食材.業者前回新単価開始日" & _
				   ",M_業者企業食材.前回新単価開始日" & _
				   ",M_業者企業食材.業者前回本部旧売価" & _
				   ",M_業者企業食材.前回本部旧売価" & _
				   ",M_業者企業食材.業者前回本部新売価" & _
				   ",M_業者企業食材.前回本部新売価" & _
				   ",M_業者企業食材.業者前回店舗旧売価" & _
				   ",M_業者企業食材.前回店舗旧売価" & _
				   ",M_業者企業食材.業者前回店舗新売価" & _
				   ",M_業者企業食材.前回店舗新売価" & _
				   ",M_業者企業食材.業者単価単位" & _  
				   ",M_業者企業食材.単価単位" & _  
				   ",M_業者企業食材.業者発注単位" & _  
				   ",M_業者企業食材.発注単位" & _  
				   ",M_業者企業食材.業者発注入数" & _ 
				   ",M_業者企業食材.発注入数" & _   
				   ",M_業者企業食材.業者消費税区分" & _  
				   ",M_業者企業食材.消費税区分" & _     
				   ",M_業者企業食材.諸口区分" & _ 
				   ",M_業者企業食材.諸口区分" & _ 
				   ",M_業者企業食材.業者相場品区分" & _ 
				   ",M_業者企業食材.相場品区分" & _   
				   ",M_企業食材.企業食材名称 " & _    
				   ",M_企業食材.企業食材ｶﾅ名称 " & _    
				   ",M_企業食材.新仕入先開始日" & _
				   ",M_業者企業食材.業者食材ｶﾅ名称" & _  
				   ",M_業者企業食材.業者食材CD" & _
				   ",CASE WHEN M_業者企業食材.登録日付 IS NULL THEN 5 ELSE VM_企業仕入先.発注区分 END" & _
				   ",M_業者企業食材.業者物流区分" & _
				   ",M_業者企業食材.物流区分" & _
				   ",VM_企業仕入先.業者委任ﾌﾗｸﾞ" & _
				   ",M_業者企業食材.業者発注区分" & _  
				   ",M_業者企業食材.発注区分"
		' 企業食材一覧画面から遷移する場合のみ
		agstrSql = agstrSql & ", M_業者企業食材.業者店舗旧単価適用区分 "
		agstrSql = agstrSql & ", M_業者企業食材.店舗旧単価適用区分 "
		agstrSql = agstrSql & ", M_業者企業食材.業者店舗新単価適用区分 "
		agstrSql = agstrSql & ", M_業者企業食材.店舗新単価適用区分 "
		agstrSql = agstrSql & ", M_業者企業食材.配送パターンCD "
'add sta Rev 11.1.11
		agstrSql = agstrSql & ", M_業者企業食材.業者取扱開始日"
		agstrSql = agstrSql & ", M_業者企業食材.業者取扱終了日"
'add end Rev 11.1.11
        agstrSql = agstrSql & ", M_業者企業食材.商品情報管理区分"
        
		agstrSql = agstrSql & _
				   " FROM M_業者企業食材 LEFT JOIN M_企業食材 ON " & _
				   " M_業者企業食材.企業CD = M_企業食材.企業CD " & _
				   " AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD " & _
				   " INNER JOIN VM_企業仕入先 ON " & _
				   " M_業者企業食材.業者CD = VM_企業仕入先.仕入先CD AND " & _
				   " M_業者企業食材.企業CD = VM_企業仕入先.企業CD " & _
				   " WHERE M_業者企業食材.食材ID = " & aglngID	 	
	case else
	    'DATA_UPD_NEW, DATA_DELETE
		agstrSql = " SELECT" & _
				   " 旧仕入先.仕入先略称 " & _
				   ",新仕入先.仕入先略称 " & _
				   ",旧食材.業者食材名称" & _
				   ",新食材.業者食材名称" & _
				   ",M_企業食材.大分類CD" & _    
				   ",CASE WHEN 新仕入先.業者委任ﾌﾗｸﾞ=1 THEN 新食材.大分類CD ELSE M_企業食材.大分類CD END" & _    
				   ",M_企業食材.中分類CD" & _   
				   ",CASE WHEN 新仕入先.業者委任ﾌﾗｸﾞ=1 THEN 新食材.中分類CD ELSE M_企業食材.中分類CD END" & _    
				   ",旧食材.新単価開始日" & _
				   ",新食材.業者新単価開始日" & _
				   ",旧食材.本部旧売価" & _
				   ",新食材.業者本部旧売価" & _
				   ",旧食材.本部新売価" & _
				   ",新食材.業者本部新売価" & _
				   ",旧食材.店舗旧売価" & _
				   ",新食材.業者店舗旧売価" & _
				   ",旧食材.店舗新売価" & _
				   ",新食材.業者店舗新売価" & _
				   ",旧食材.前回新単価開始日" & _
				   ",新食材.前回新単価開始日" & _
				   ",旧食材.前回本部旧売価" & _
				   ",新食材.前回本部旧売価" & _
				   ",旧食材.前回本部新売価" & _
				   ",新食材.前回本部新売価" & _
				   ",旧食材.前回店舗旧売価" & _
				   ",新食材.前回店舗旧売価" & _
				   ",旧食材.前回店舗新売価" & _
				   ",新食材.前回店舗新売価" & _
				   ",旧食材.単価単位" & _  
				   ",新食材.業者単価単位" & _  
				   ",旧食材.発注単位" & _  
				   ",新食材.業者発注単位" & _  
				   ",旧食材.発注入数" & _  
				   ",新食材.業者発注入数" & _  
				   ",旧食材.消費税区分" & _    
				   ",新食材.業者消費税区分" & _    
				   ",旧食材.諸口区分" & _ 
				   ",新食材.諸口区分" & _ 
				   ",旧食材.相場品区分" & _  
				   ",新食材.業者相場品区分" & _  
				   ",M_企業食材.企業食材名称 " & _    
				   ",M_企業食材.企業食材ｶﾅ名称 " 
		if cint(agintFlg)=DATA_UPD_NEW then
			agstrSql = agstrSql & ",M_企業食材.新仕入先開始日" 
		else
			agstrSql = agstrSql & ",新食材.取扱開始日" 
		end if
		agstrSql = agstrSql & _
				   ",新食材.業者食材ｶﾅ名称" & _  
				   ",新食材.業者食材CD" & _
				   ",CASE WHEN 新食材.登録日付 IS NULL THEN 5 ELSE 新食材.発注区分 END" & _
				   ",新食材.物流区分" & _
				   ",新食材.業者物流区分" & _
				   ",新仕入先.業者委任ﾌﾗｸﾞ" & _
				   ",新食材.業者発注区分" & _  
				   ",新食材.発注区分"
		agstrSql = agstrSql & ", 旧食材.店舗旧単価適用区分 "
		agstrSql = agstrSql & ", 新食材.業者店舗旧単価適用区分 "
		agstrSql = agstrSql & ", 旧食材.店舗新単価適用区分 "
		agstrSql = agstrSql & ", 新食材.業者店舗新単価適用区分 "
		agstrSql = agstrSql & ", 新食材.配送パターンCD "
'add sta Rev 11.1.11
		agstrSql = agstrSql & ", 新食材.業者取扱開始日"
		agstrSql = agstrSql & ", 新食材.業者取扱終了日"
'add end Rev 11.1.11
        agstrSql = agstrSql & ", 新食材.商品情報管理区分"

		agstrSql = agstrSql & _
				   " FROM M_企業食材 INNER JOIN M_業者企業食材 旧食材 ON " & _
				   " 旧食材.食材ID = M_企業食材.旧食材ID " & _
				   " INNER JOIN M_業者企業食材 新食材 ON " & _
				   " 新食材.企業CD = M_企業食材.企業CD AND " & _
				   " 新食材.企業食材CD = M_企業食材.企業食材CD " & _
				   " INNER JOIN VM_企業仕入先 旧仕入先 ON " & _
				   " 旧食材.業者CD = 旧仕入先.仕入先CD AND " & _
				   " 旧食材.企業CD = 旧仕入先.企業CD " & _
				   " INNER JOIN VM_企業仕入先 新仕入先 ON " & _
				   " 新食材.業者CD = 新仕入先.仕入先CD AND " & _
				   " 新食材.企業CD = 新仕入先.企業CD " & _
				   " WHERE 新食材.食材ID = " & aglngID
				   
	end select							   
	agblnResultFlg = cfMkArraySearchData(agstrSql,aplngReccnt,agstrGyosyaData,True)
	Select Case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call csOutputLogTxt(err.number, "afGetSyokuzaiData(syonin.asp)DATA_NONE:" & "【SQL】" & agstrSql, "Error","gmf430")
		call asDispHTML(200)
		exit function
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetSyokuzaiData(syonin.asp)" & "【SQL】" & agstrSql, "Error","gmf430")
		call asDispHTML(SQL_NG)
		exit function
	end select	
	agstrKGyosya		= agstrGyosyaData( 0,0)		'業者名称(現状)
	agstrGGyosya		= agstrGyosyaData( 1,0)		'業者名称(承認後)
	agstrKGSyokuzaiNM	= agstrGyosyaData( 2,0)		'業者企業食材名称(現状)
	agstrGGSyokuzaiNM	= agstrGyosyaData( 3,0)		'業者企業食材名称(承認後)
	aglngKDaibunruiCd	= agstrGyosyaData( 4,0)		'大分類コード(現状)
	aglngDaibunruiCd	= agstrGyosyaData( 5,0)		'大分類コード(承認後)
	aglngKChubunruiCd	= agstrGyosyaData( 6,0)		'中分類コード(現状)
	aglngChubunruiCd	= agstrGyosyaData( 7,0)		'中分類コード(承認後)
	agstrKKaishi		= agstrGyosyaData( 8,0)		'新単価開始日(現状)
	agstrGKaishi		= agstrGyosyaData( 9,0)		'新単価開始日(承認後)
	aglngKHBaika		= agstrGyosyaData(10,0)		'本部売価(現状)
	aglngGHBaika		= agstrGyosyaData(11,0)		'本部売価(承認後)
	aglngKNewHBaika		= agstrGyosyaData(12,0)		'本部新売価(現状)
	aglngGNewHBaika		= agstrGyosyaData(13,0)		'本部新売価(承認後)
	aglngKTBaika		= agstrGyosyaData(14,0)		'店舗売価(現状)
	aglngGTBaika		= agstrGyosyaData(15,0)		'店舗売価(承認後)
	aglngKNewTBaika		= agstrGyosyaData(16,0)		'店舗新売価(現状)
	aglngGNewTBaika		= agstrGyosyaData(17,0)		'店舗新売価(承認後)
	agstrKZKaishi		= agstrGyosyaData(18,0)		'前回新単価開始日(現状)
	agstrGZKaishi		= agstrGyosyaData(19,0)		'前回新単価開始日(承認後)
	aglngKZHBaika		= agstrGyosyaData(20,0)		'前回本部売価(現状)
	aglngGZHBaika		= agstrGyosyaData(21,0)		'前回本部売価(承認後)
	aglngKZNewHBaika	= agstrGyosyaData(22,0)		'前回本部新売価(現状)
	aglngGZNewHBaika	= agstrGyosyaData(23,0)		'前回本部新売価(承認後)
	aglngKZTBaika		= agstrGyosyaData(24,0)		'前回店舗売価(現状)
	aglngGZTBaika		= agstrGyosyaData(25,0)		'前回店舗売価(承認後)
	aglngKZNewTBaika	= agstrGyosyaData(26,0)		'前回店舗新売価(現状)
	aglngGZNewTBaika	= agstrGyosyaData(27,0)		'前回店舗新売価(承認後)
	aglngKTTani			= agstrGyosyaData(28,0)		'単価単位(現状)
	aglngGTTani			= agstrGyosyaData(29,0)		'単価単位(承認後)
	aglngKHTani			= agstrGyosyaData(30,0)		'発注単位(現状)
	aglngGHTani			= agstrGyosyaData(31,0)		'発注単位(承認後)
	aglngKHIrisu		= agstrGyosyaData(32,0)		'発注入数(現状)
	aglngGHIrisu		= agstrGyosyaData(33,0)		'発注入数(承認後)
	aglngKZeiKbn		= agstrGyosyaData(34,0)		'消費税区分(現状)
	aglngGZeiKbn		= agstrGyosyaData(35,0)		'消費税区分(承認後)
	agintKSyokutiKbn	= agstrGyosyaData(36,0)		'諸口区分(現状)
	agintGSyokutiKbn	= agstrGyosyaData(37,0)		'諸口区分(承認後)
	agintKSoubahinKbn	= agstrGyosyaData(38,0)		'相場品区分(現状)
	agintGSoubahinKbn	= agstrGyosyaData(39,0)		'相場品区分(承認後)
	agstrSyokuzaiNM		= agstrGyosyaData(40,0)		'企業食材名称(現状)
	agstrSyokuzaiKana	= agstrGyosyaData(41,0)		'企業食材カナ名称(現状)
	agstrSinKaishi		= agstrGyosyaData(42,0)		'新仕入先開始日
	agstrGsyokuzaiKNM   = agstrGyosyaData(43,0)		'業者食材ｶﾅ名称
	aglngGSyokuzaiCD    = agstrGyosyaData(44,0)		'業者食材CD
	agintHaccyuKbn      = agstrGyosyaData(45,0)		'発注区分
	agintKbuturyuKbn    = agstrGyosyaData(46,0)		'物流区分(現状)
	agintGbuturyuKbn    = agstrGyosyaData(47,0)		'物流区分(承認後)
	agintGyosyaInin		= agstrGyosyaData(48,0)
	agintKhaccyukbn		= agstrGyosyaData(49,0)
	agintGhaccyukbn		= agstrGyosyaData(50,0)
	aglngKTankaTekiyouKbn = agstrGyosyaData(51,0)		'単価適用区分(現状)
	aglngGTankaTekiyouKbn = agstrGyosyaData(52,0)		'単価適用区分(承認後)
	aglngKShinTankaTekiyouKbn = agstrGyosyaData(53,0)	'新単価適用区分(現状)
	aglngGShinTankaTekiyouKbn = agstrGyosyaData(54,0)	'新単価適用区分(承認後)
	aglngHaisoPatternCd  = agstrGyosyaData(55,0)		'配送パターンCD
'add sta Rev 11.1.11
	apstrGToriKaisi		 = agstrGyosyaData(56,0)	'業者取扱開始日
	apstrGToriSyuryo	 = agstrGyosyaData(57,0)	'業者取扱終了日
'add end Rev 11.1.11
	
	agintShohinInfoKanriKbn = agstrGyosyaData(58,0)     '商品情報管理区分
	
	afGetSyokuzaiData = true

End function
%>

<%
sub asSetDate(apstrDate,apstrCelNM,apstrKaigyo)
'************************************************************************
'*  関数名　　: asSetDate
'*  機能概要　: 明細表示時の日付HTML文作成
'*  引数　　　: apstrDate:日付 apstrCelNM:cel名称
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/25 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apYear
Dim apMonth
Dim apDay
Dim apYear_Now
Dim apintIndx

	if apstrDate = "9999/99/99" or isNull(apstrDate) or apstrDate="" then
		apYear = ""
		apMonth = 99
		apDay = 99
		apYear_Now = DatePart("yyyy",now)
	else
		apYear = left(apstrDate,len(apstrDate) - 6)
		apMonth = DatePart("m",apstrDate)
		apDay = DatePart("d",apstrDate)
		apYear_Now = apYear
	end if

	if apstrCelNM = "selNewTankaKaisi" then%>
		<input type="text" maxlength="4" name="<%=apstrCelNM%>" style="width:45px; text-align:right;" onfocus="this.select();" value="<%=cstr(apYear)%>" onblur="if ((selNewTankaKaisi[0].value!=''||selNewTankaKaisi[1].value!=99||selNewTankaKaisi[2].value!=99)==true){HSbaika.innerHTML='<%="<img src=../../common/images/necessary.gif WIDTH=41 HEIGHT=17>"%>';TSbaika.innerHTML='<%="<img src=../../common/images/necessary.gif WIDTH=41 HEIGHT=17>"%>'}else{TSbaika.innerHTML='';HSbaika.innerHTML='';}">年
	<%else%>	
		<!--年セット-->
		<input type="text" maxlength="4" name="<%=apstrCelNM%>" style="width:45px; text-align:right;" onfocus="this.select();" value="<%=cstr(apYear)%>">年
	<%end if
	if apstrCelNM = "selNewTankaKaisi" then%>
		<select size="1" name="<%=apstrCelNM%>" style="HEIGHT: 22px; WIDTH: 40px" onchange="if ((selNewTankaKaisi[0].value!=''||selNewTankaKaisi[1].value!=99||selNewTankaKaisi[2].value!=99)==true){HSbaika.innerHTML='<%="<img src=../../common/images/necessary.gif WIDTH=41 HEIGHT=17>"%>';TSbaika.innerHTML='<%="<img src=../../common/images/necessary.gif WIDTH=41 HEIGHT=17>"%>'}else{TSbaika.innerHTML='';HSbaika.innerHTML='';}">
	<%else%>
		<!--月セット-->
		<select size="1" name="<%=apstrCelNM%>" style="HEIGHT: 22px; WIDTH: 40px">
	<%end if%>
<%	if apMonth = 99 then
%>		    <option selected value="99"></option><%
	else
%>		    <option value="99"></option><%
	end if
	for apintIndx = 1 to  12
		if cstr(apintIndx) = cstr(apMonth) then 
%>		    <option selected value="<%=Right("0" & apintIndx,2)%>"><%=apintIndx%></option><%
		else        
%> 		        <option value="<%=Right("0" & apintIndx,2)%>"><%=apintIndx%></option><%
		end if
	next 
%>		</select>月
<%	if apstrCelNM = "selNewTankaKaisi" then%>
		<select size="1" name="<%=apstrCelNM%>" style="HEIGHT: 22px; WIDTH: 40px" onchange="if ((selNewTankaKaisi[0].value!=''||selNewTankaKaisi[1].value!=99||selNewTankaKaisi[2].value!=99)==true){HSbaika.innerHTML='<%="<img src=../../common/images/necessary.gif WIDTH=41 HEIGHT=17>"%>';TSbaika.innerHTML='<%="<img src=../../common/images/necessary.gif WIDTH=41 HEIGHT=17>"%>'}else{TSbaika.innerHTML='';HSbaika.innerHTML='';}">
	<%else%>
	<!--日セット-->
		<select size="1" name="<%=apstrCelNM%>" style="HEIGHT: 22px; WIDTH: 40px">
	<%end if%>
<%	if apDay = 99 then
%>		    <option selected value="99"></option><%
	else
%>		    <option value="99"></option><%
	end if
	for apintIndx = 1 to  31
		if cstr(apintIndx) = cstr(apDay) then 
%>		    <option selected value="<%=Right("0" & apintIndx,2)%>"><%=apintIndx%></option><%
		else        
%> 		        <option value="<%=Right("0" & apintIndx,2)%>"><%=apintIndx%></option><%
		end if
	next 
%>		</select>日

<%
	
end sub
%>


<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: afGetTenpo() 
'*  機能概要　: 店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql 
Dim xWhere 

	afGetTenpo= false
	
		if Request("selTenpoSyokuzai")="" then
			xWhere=""
		else
			xWhere="AND 店舗CD Not In (" & Request("selTenpoSyokuzai") & ")"
		end if
		
		'店舗マスタ取得
		xSql = "SELECT M_店舗.店舗CD,M_店舗.店舗名称,IsNull(WK_店舗食材.KeyCD,0) " _
			 & "FROM M_店舗 " 
		if agstrSyokuzaiNM="" then
			xSql = xSql & "LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 企業CD=" & aglngKigyoCd & " " _
				 & "AND 区分=1 AND 企業食材CD='" & agstrSyokuzaiCd & "') WK_店舗食材 " 
		else
			xSql = xSql & "LEFT JOIN (SELECT 企業CD,店舗CD AS KeyCD FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " " _
				 & xWhere & ") WK_店舗食材 " 
		end if
			xSql = xSql & "ON M_店舗.企業CD=WK_店舗食材.企業CD AND M_店舗.店舗CD=WK_店舗食材.KeyCD " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
			 & "ORDER BY M_店舗.店舗CD"

	select case cfMkArraySearchData(xSql,agintTenpoDataCnt,agstrTenpoDataTbl,True)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(syonin.asp)" & "【SQL】" & xSql, "Error","gmf430")
		call asDispHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agstrMsg="店舗"
		call asDispHTML(SQL_DATA_NONE)
		exit function
	end select
	
	afGetTenpo= true
	
End function
%>

<%
function afGetGyotai()
'************************************************************************
'*  関数名　　: afGetGyotai() 
'*  機能概要　: 業態データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql 
Dim xWhere

	afGetGyotai= false
	
		if Request("selGyotaiSyokuzai")="" then
			xWhere=""
		else
			xWhere="AND 業態CD Not In (" & Request("selGyotaiSyokuzai") & ")"
		end if
		'業態マスタからデータ取得
		xSql = "SELECT M_業態.業態CD,M_業態.業態名称,IsNull(WK_業態食材.KeyCD,0) " _
			 & "FROM M_業態 "
		if agstrSyokuzaiNM="" then
			xSql = xSql & "LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 企業CD=" & aglngKigyoCd & " " _
			     & "AND 区分=0 AND 企業食材CD='" & agstrSyokuzaiCd & "') WK_業態食材 " 
		else
			xSql = xSql & "LEFT JOIN (SELECT 企業CD,業態CD AS KeyCD FROM M_業態 WHERE 企業CD=" & aglngKigyoCd & " " _
				 & xWhere & ") WK_業態食材 " 
		end if
		xSql = xSql & "ON M_業態.企業CD=WK_業態食材.企業CD AND M_業態.業態CD=WK_業態食材.KeyCD " _
			 & "WHERE M_業態.企業CD = " & aglngKigyoCd & " " _
			 & "ORDER BY M_業態.業態CD"

	select case cfMkArraySearchData(xSql,agintGyotaiDataCnt,agstrGyotaiDataTbl,True)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetGyotai(syonin.asp)" & "【SQL】" & xSql, "Error","gmf430")
		call asDispHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call csOutputLogTxt(err.number, "afGetGyotai(syonin.asp)DATA_NONE:" & "【SQL】" & xSql, "Error","gmf430")
		agstrMsg="業態"
		call asDispHTML(SQL_DATA_NONE)
		exit function
	end select
	
	afGetGyotai= true
	
End function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/25 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2004/01/29 Ver 001 使用食材設定を追加  by 山村
'*            : 2005/07/27 REv5.7.28 配送パターン追加対応 by 安倍
'*			  : 2010/07/30 Rev 10.7.30 PB/NB区分を追加
'*			  :						   商品情報登録/商品情報表示ﾎﾞﾀﾝ配置変更　by 神田
'*　　　　　　: 2011/01/11 Rev 11.1.11 食材関連対応 by 神田
'*　　　　　　: 2011/03/01 Rev 11.3.1 承認時の取扱終了日、取扱開始日セット対応 by 山村
'*　      　　: 2011/12/26 Rev 11.12.26 企業食材CDに全角・禁則文字を入れた場合(他エラーチェックにかからない)、登録ＯＫとなるバグ修正 by M.Iiduka
'*　    　　　: 2011/12/28 Rev 11.12.28 ↑２次バグ修正（hiddenセット処理を移動したが、承認前後で行うようにした）by M.Iiduka
'*　        　: 2013/02/05 Rev 13.2.5  項目『自社管理項目』追加 by 渡邉
'*　        　: Rev 13.10.9  規格委任処理変更  by 土井
'*            : Rev 14.6.17 項目『商品情報管理区分』メンテナンスを可能とする by 森川
'************************************************************************
Dim xTemp
Dim xTemp2
Dim apstrMode
Dim apstrEnable
Dim xSql
Dim xSpan
Dim xSpanTenpo
Dim xIdx
Dim xSelected
Dim xChecked(2)
Dim apWidth
Dim xSelFlg()
Dim xFocus
Dim xToriStLeft
Dim xToriStRight
Dim xToriEnLeft
Dim xToriEnRight

Dim xToriStDateLeft
Dim xToriStDateRight
Dim xToriEnDateLeft
Dim xToriEnDateRight


    xSql = "SELECT 企業CD FROM M_企業規格委任 WHERE 企業CD=" & aglngKigyoCd & " AND 仕入先CD=" & aglngGyosyaCd

    agintKikakuKbn = "0" '初期化
    'Rev 13.10.9 edit
    'call cfGetSearchData(xSql, agintKikakuKbn, false)
    call cfGetSearchData(xSql, agintKikakuKbn, true)


    If cstr(agintKikakuKbn) <> "0" Then agintKikakuKbn = "1"    

	if cstr(Session("ComType"))=CON_ASPIT AND cint(agintFlg) <> DATA_INS_INS_ICHIRAN then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if	
	
	call asHaisouHTML 
	'HTML作成
	'親子コンボボックス作成
	'配送部門情報セット
	'新仕入先開始日セット
	'旧・新食材情報セット
	
	'ﾌｫｰｶｽｾｯﾄ
	If agstrSyokuzaiCd = "" Or Request("hidKShokuCdFlg") = "1" Then
		xFocus = "frmKakunin.txtShokuzaiCd.focus();" '食材CDにﾌｫｰｶｽｾｯﾄ
	End If
%>
<body onload="CommandRedrawOK('<%=agstrSyokuzaiCd%>',<%=agintFlg%>);
		csChgSecondListValue(frmKakunin.selChubunrui,frmKakunin.selDaibunrui.selectedIndex,<%=aglngChubunruiCd%>,true,true,valChubunrui,txtChubunrui,cntChubunrui);
		asChangeBaikaKbn(<%=aglngGTankaTekiyouKbn%>,0);asChangeBaikaKbn(<%=aglngGShinTankaTekiyouKbn%>,1);
		afChangeInfo(document.frmKakunin.selHaisoBumon.value);
		if(frmKakunin.selHaisoBumon.value != '0' &amp;&amp; frmKakunin.selHaisoBumon.value != 'NOSELECT')
		 {asChangeFurikae(<%=cfSetDefaultClear(aglngHurikaeKbn,2)%>,0);asChangeFurikae(<%=cfSetDefaultClear(aglngNewHurikaeKbn,2)%>,1);}
		<%=xFocus%>"
	 onUnload="asWindowChk();">
	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
	<center>
　<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
	  
<%	
	'更新・削除モード 
	if cstr(request("hidKidouFlg")) = "1" then
		apstrMode = "更新"
		xToriStLeft = "取扱開始日"
		xToriStRight = "業者取扱開始日"
		xToriEnLeft = "取扱終了日"
		xToriEnRight = "業者取扱終了日"
		xToriStDateLeft = agstrToriKaisi
		xToriStDateRight = apstrGToriKaisi
		xToriEnDateLeft = agstrToriSyuryo
		xToriEnDateRight = apstrGToriSyuryo
	else
		apstrMode = "承認"
		xToriStLeft = "取扱開始日(承認後)"
		xToriStRight = "取扱開始日(現状)"
		xToriEnLeft = "取扱終了日(承認後)"
		xToriEnRight = "取扱終了日(現状)"
		xToriStDateLeft = apstrGToriKaisi
		xToriStDateRight = agstrToriKaisi
		xToriEnDateLeft = apstrGToriSyuryo
		xToriEnDateRight = agstrToriSyuryo
	end if
%>
		<td align="center">
			<input type="button" value="<%=apstrMode%>" name="btnKoushin" style="HEIGHT: 25px; WIDTH: 110px" onclick="afDataSet();if(afChkKakunin(<%=agintFlg%>)){afDataSet();afSubmit('kakunin.asp');}">
		</td>
		
		<td align="center">
			<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" onclick="reset();
						    csChgSecondListValue(frmKakunin.selChubunrui,frmKakunin.selDaibunrui.selectedIndex,<%=aglngChubunruiCd%>,true,true,valChubunrui,txtChubunrui,cntChubunrui);
							asChangeBaikaKbn(document.frmKakunin.hidKTankaTekiyouKbn.value,0);
							asChangeBaikaKbn(document.frmKakunin.hidKShinTankaTekiyouKbn.value,1);
							afChangeInfo(document.frmKakunin.selHaisoBumon.value);
							if(frmKakunin.selHaisoBumon.value != '0' &amp;&amp; frmKakunin.selHaisoBumon.value != 'NOSELECT')
							{asChangeFurikae(<%=cfSetDefaultClear(aglngHurikaeKbn,2)%>,0);asChangeFurikae(<%=cfSetDefaultClear(aglngNewHurikaeKbn,2)%>,1);}
							">						
							
		</td>
		<%if cint(agintFlg) > DATA_UPD_NEW then%>
		<td align="center">
			<input type="button" value="削除" name="btnDelete" style="HEIGHT: 25px; WIDTH: 110px" <%=apstrEnable%> onclick="/*reset();*/afDataSet();document.frmKakunin.hidPhase.value=<%=cint(agintFlg) + 10%>;afSubmit('kakunin.asp')">
		</td>
		<%end if%>
	</table>
	
	
	<!--商品情報登録/表示ボタン-->
	<% call asGetShohinInfoBtnFlg() %> 
	<table width="650px">
		<tr>
			<td width="450px" height="25px"></td>
			<% if agblShohinInfoEntryBtnFlg then %>
				<td width="100px" height="25px">
					<a href onclick="javascript:asDetWindowOpen(<%=agintNextDispEntryFlg%>,'<%=aglngEntryGyosyaCd%>','<%=agstrEntryMekaCd%>','<%=agstrEntryMekaPrivateCd%>','<%=agstrEntryKyotuShohinCd%>','<%=agstrEntryITFCd%>',<%=aglngGyosyaCd%>,'<%=aglngGSyokuzaiCD%>',<%=agstrEntryFDBFlg%>,'0','0')">
						<input type="image" src="images/btnSyohinInput.gif" name="btnShohinInfoEntry" alt="商品情報登録" border="0" WIDTH="125" HEIGHT="43">
					</a>
				</td>
			<% else %>
				<td width="100px" height="25px"></td>
			<% end if %>
			<% if agblShohinInfoDispBtnFlg then %>
				<td width="100px" height="25px">
					<a href onclick="javascript:asDetWindowOpen(2,'<%=aglngDispGyosyaCd%>','<%=agstrDispMekaCd%>','<%=agstrDispMekaPrivateCd%>','<%=agstrDispKyotuShohinCd%>','<%=agstrDispITFCd%>',<%=aglngGyosyaCd%>,'<%=aglngGSyokuzaiCD%>',<%=agstrDispFDBFlg%>,'<%=apintFlgSecretHin%>','<%=apintFlgSecretKak%>')">
						<input type="image" src="images/btnSyohinInfo.gif" name="btnShohinInfoDisp" alt="商品情報表示" border="0" WIDTH="125" HEIGHT="43">
					</a>
				</td>
			<% else %>
				<td width="100px" height="25px"></td>
			<% end if %>
		</tr>
	</table>	
	
	
	

	
	<table border="1" width="650px" height="26px" cellspacing="1" align="center" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	  
	<!--企業食材コード-->
	<tr>
	    <td width="20%" align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">企業食材コード</font></td>
	    <td width="80%" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
<!--chd sta Rev 11.1.11-->
	    <%If agstrSyokuzaiCd = "" Or Request("hidKShokuCdFlg") = "1" Then%>
			<input type="text" name="txtShokuzaiCd" maxlength="13" value="<%=agstrSyokuzaiCd%>" style="HEIGHT: 22px; WIDTH: 110px">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
			<input type="hidden" name="hidKShokuCdFlg" value="1">
		<%Else%>
			<%=agstrSyokuzaiCd%>
			<input type="hidden" name="hidKShokuCdFlg" value="0">
		<%End If%></td></tr>
<!--chd end Rev 11.1.11-->
	<!--企業食材名称-->
	<tr>
	    <td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">企業食材名称</font></td>
	    <td width="80%" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<input type="text" name="txtSyokuzaiNM" style="HEIGHT: 22px; WIDTH: 300px" maxlength="50" value="<%=cfSetSpace(agstrSyokuzaiNM)%>" onfocus="this.select();">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
	<!--企業食材カナ名称-->
	<tr>
	    <td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">企業食材ｶﾅ名称</font></td>
	    <td width="80%&quot;" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<input type="text" name="txtSyokuzaiKanaNM" style="HEIGHT: 22px; WIDTH: 300px" maxlength="50" value="<%=cfSetSpace(agstrSyokuzaiKana)%>" onfocus="this.select();">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
	<!--企業食材名称-->
<%
	xTemp="現状企業食材名称"
	xTemp2="現状企業食材ｶﾅ名称"

	if cstr(request("hidKidouFlg")) <> "1" and (cint(agintFlg) <> DATA_INS_INS) then%>
	<tr>
	    <td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white"><% = xTemp %></font></td>
	    <td width="80%" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<%=cfSetSpace(agstrKKSyokuzaiNM)%></td></tr>
	<!--企業食材カナ名称-->
	<tr>
	    <td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white"><% = xTemp2 %></font></td>
	    <td width="80%" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<%=cfSetSpace(agstrKKSyokuzaiKanaNM)%></td></tr>
	<%end if%>
	<!--半製品区分-->
	<tr>
	    <td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">半製品区分</font></td>
	    <td width="80%" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">食材</td></tr>
	<!--規格-->
	<%if cint(agintHaccyuKbn) > 2 or cstr(agintKikakuKbn) <> "0" then%>
	<tr>
	    <td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">規格</font></td>
	    <td width="80%" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<input type="text" maxlength="20" name="hidKikaku" style="width:300px" value="<%=agstrKikaku%>" onfocus="this.select();"></td></tr>		
	<%else%>
	<tr>
	    <td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">規格</font></td>
	    <td width="80%" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<%=cfSetSpace(agstrKikaku)%></td></tr>
			<input type="hidden" name="hidKikaku" value="<%=agstrKikaku%>">		
	<%end if%>
	<!--規格カナ名称-->
	<%if cint(agintHaccyuKbn) > 2 or cstr(agintKikakuKbn) <> "0" then%>
	<tr>
	    <td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">規格ｶﾅ名称</font></td>
	    <td width="80%" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
		<input type="text" maxlength="20" name="hidKikakuKana" style="width:300px" value="<%=agstrKikakuKanaNm%>" onfocus="this.select();"></td></tr>
	<%else%>
	<tr>
	    <td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">規格ｶﾅ名称</font></td>
	    <td width="80%" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<%=cfSetSpace(agstrKikakuKanaNm)%></td></tr>
			<input type="hidden" name="hidKikakuKana" value="<%=agstrKikakuKanaNm%>">
	<%end if%>
<!--chg sta Rev 11.1.11-->
	<!--取扱開始日-->
	<tr>
	    <td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white"><%=xToriStLeft%></font></td>
	    <td width="30%" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left">
			<% Call asSetDate(xToriStDateLeft,"selToriFrom","<br>")%></td>
	    <td nowrap align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white"><%=xToriStRight%></font></td>
	    <td nowrap align="left" height="30%" bgcolor="<% = MASTER_TABLE_FIELD %>">
			&nbsp;<%=cfSetSpaceDate(xToriStDateRight)%>
		</td></tr>
	<!--取扱終了日-->
	<tr>
	    <td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white"><%=xToriEnLeft%></font></td>
	    <td width="30%" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left">
			<%If agstrToriSyuryo = "9999/99/99" And apstrGToriSyuryo <> "9999/99/99" Then
				Call asSetDate(xToriEnDateLeft,"selToriTo","<br>")	'←業者取扱終了日を表示
			Else
				Call asSetDate(xToriEnDateLeft,"selToriTo","<br>")	'←取扱終了日を表示
			End If%>
			</td>
	    <td nowrap align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white"><%=xToriEnRight%></font></td>
	    <td nowrap align="left" height="30%" bgcolor="<% = MASTER_TABLE_FIELD %>">
			&nbsp;<%=cfSetSpaceDate(xToriEnDateRight)%>
		</td></tr>
<!--
	<%'if cint(agintHaccyuKbn) > 2 then%>
	<tr>
	    <td align="left" width="20%" height="26px" bgcolor="<%' = MASTER_TABLE_TITLE %>">
			<font color="white">取扱開始日</font></td>
	    <td width="80%" nowrap bgcolor="<%' = MASTER_TABLE_FIELD %>" align="left" colspan="2">
			<%' call asSetDate(agstrToriKaisi,"selToriFrom","<br>")%></td></tr>
	<%'else%>
	<tr>
	    <td align="left" width="20%" height="26px" bgcolor="<%' = MASTER_TABLE_TITLE %>">
			<font color="white">取扱開始日</font></td>
	    <td width="80%" nowrap bgcolor="<%' = MASTER_TABLE_FIELD %>" align="left" colspan="2">
			<%'=agstrToriKaisi%>
			<input type="hidden" name="selToriFrom" value="<%' = Left(agstrToriKaisi,4)%>">
			<input type="hidden" name="selToriFrom" value="<%' = Mid(agstrToriKaisi,6,2)%>">
			<input type="hidden" name="selToriFrom" value="<%' = right(agstrToriKaisi,2)%>"></td></tr>
	<%'end if%>
-->
	<!--取扱終了日-->
<!--
	<tr>
	    <td align="left" width="20%" height="26px" bgcolor="<%' = MASTER_TABLE_TITLE %>">
			<font color="white">取扱終了日</font></td>
	    <td width="80%" nowrap bgcolor="<%' = MASTER_TABLE_FIELD %>" align="left" colspan="2">
			<%' call asSetDate(agstrToriSyuryo,"selToriTo","<br>")%></td></tr>
-->
<!--chg end Rev 11.1.11-->
	<!--配送部門-->
    <tr>
		<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">配送部門</font></td>
		<td width="80%" noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
		<select size="1" name="selHaisoBumon" style="HEIGHT: 22px; WIDTH: 280px" onchange="afChangeInfo(document.frmKakunin.selHaisoBumon.value);
		 if(frmKakunin.selHaisoBumon.value != '0' &amp;&amp; frmKakunin.selHaisoBumon.value != 'NOSELECT'){
		 asChangeFurikae(<%=cfSetDefaultClear(aglngHurikaeKbn,2)%>,0);asChangeFurikae(<%=cfSetDefaultClear(aglngNewHurikaeKbn,2)%>,1);}">
<%'∞∞∞ 項目追加 05/02/17 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
		if aglngHaisoKbn= "1" then
			xSelected="Selected"
		else
			xSelected=""
		end if	
		call csMakeList(agstrHaisouBumonData,0,1,aglngHaisobumonCd,true,aglngHaisoCnt)
%>
		<option value="99999" <%=xSelected%>>配送部門(店舗設定)</option>
<%'∞∞∞ 項目追加 05/02/17 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	</select></td></tr>
	<!--単位名称-->
    <tr>
		<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">調理単位</font></td>
		<td noWrap width="80%" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
		<select size="1" id="Taniid" name="selTani" style="HEIGHT: 22px; WIDTH: 160px">
<%
		call csMakeList(agstrTaniData,0,1,aglngTanniCd,true,aglngTaniCnt)
%>
		</select></td></tr>
	<!--調理倍率-->
    <tr>
		<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">調理倍率</font></td>
		<td width="80%" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
			<input type="text" name="txtBairitu" size="12" style="text-align:right" maxlength="11" value="<%=Formatnumber(aglngBairitu,3,-1,0,0)%>" onfocus="this.select();">
			 <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
	<!--廃棄率-->
    <tr>
		<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">廃棄率</font></td>
		<td width="80%" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
		<input type="text" name="txtHaiki" size="4" style="text-align:right" maxlength="4" value="<%=Formatnumber(aglngHaiki,1,-1,0,0)%>" onfocus="this.select();">
		 <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
	<!--仕入区分-->
    <tr>
		<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">仕入区分</font></td>
		<td width="80%" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
		<select size="1" name="selSiireKBN" style="HEIGHT: 22px; WIDTH: 160px">
<%
		call csMakeList(agstrSiireData,0,1,agintSiireKBN,false,2)
%>

    </select></td></tr>
	<!--経費区分-->
    <tr>
		<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">経費区分</font></td>
		<td width="80%" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
		<select size="1" name="selKeihiKBN" style="HEIGHT: 22px; WIDTH: 160px">
<%
		call csMakeList(agstrKeihiData,0,1,agintKeihiKBN,false,2)
%>
		</select></td></tr>
    <!--商品情報管理区分-->
	<% If (apintShohinInfoKanriDispFlg = "1") then %>
	<tr height="24px">
		<td  width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">商品情報管理区分</font>
		</td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
			<input type="radio" value="1" name="rdoShohinInfoKanriKbn" id="rdoShohinInfoKanriKbn1" <%If (agintShohinInfoKanriKbn = "1") Then Response.Write("checked") End If%>><label for="rdoShohinInfoKanriKbn1">対象外</label>
			<input type="radio" value="0" name="rdoShohinInfoKanriKbn" id="rdoShohinInfoKanriKbn0" <%If (agintShohinInfoKanriKbn = "" or agintShohinInfoKanriKbn = "0") Then Response.Write("checked") End If%>><label for="rdoShohinInfoKanriKbn0">対象</label>
		</td>
	</tr>
	<% End if %>
	<!--棚番-->
    <tr>
		<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">棚番</font></td>
		<td width="80%" noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
		<select size="1" name="selTanaban" style="HEIGHT: 22px; WIDTH: 160px">
<%
		call csMakeList(agstrTanabanData,0,1,aglngTanabanCd,true,aglngTanabanCnt)
%>
		</select></td></tr>
	<%if cint(agintFlg) <> DATA_INS_INS and agintGyosyaInin = "1" and cstr(request("hidKidouFlg")) <> "1" then%>
		<tr><td width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">&nbsp;</td>
		    <td width="40%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px">
		    <% if cint(agintFlg) = DATA_INS_UPD then %>
				<font color="white">追加承認後</font></td>
			<% else	%>
				<font color="white">承認後</font></td>
			<% end if %>
			<td width="40%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px" colspan="2">
				<font color="white">現状</font></td></tr>
			<!--大分類-->
		<tr>
		    <td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">大分類</font></td>
			<td width="40%" noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selDaibunrui" style="HEIGHT: 22px; WIDTH: 160px" onchange="csChgSecondListValue(frmKakunin.selChubunrui,this.selectedIndex,null,true,true,valChubunrui,txtChubunrui,cntChubunrui);">
	<%
			call csMakeList(agstrDaiBunruiData,0,1,aglngDaibunruiCd,true,aglngDaibunruiCnt)
	%>
			</select></td>
			<td width="40%" noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<%=afSetName(aglngKDaibunruiCd,agstrDaiBunruiData)%></td></tr>
		<!--中分類-->
	    <tr>
			<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">中分類</font></td>
			<td width="40%" noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selChubunrui" style="HEIGHT: 22px; WIDTH: 160px"> 
			</select></td>
			<td width="40%" noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<%=afSetBunruiName(aglngKDaibunruiCd,aglngKChubunruiCd,agstrChuBunruiData)%></td></tr>
	<%else%>
		<tr>
		    <td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">大分類</font></td>
			<td width="80%" noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
				<select size="1" name="selDaibunrui" style="HEIGHT: 22px; WIDTH: 160px" onchange="csChgSecondListValue(frmKakunin.selChubunrui,this.selectedIndex,null,true,true,valChubunrui,txtChubunrui,cntChubunrui);">
	<%
			call csMakeList(agstrDaiBunruiData,0,1,aglngDaibunruiCd,true,aglngDaibunruiCnt)
	%>
				</select></td></tr>
			
		<!--中分類-->
	    <tr>
			<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">中分類</font></td>
			<td width="80%" noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">	
				<select size="1" name="selChubunrui" style="HEIGHT: 22px; WIDTH: 160px"> 
				</select></td></tr>
	<%end if%>
	
<%	'----Rev 10.7.30---------------s%>
	<!--PB/NB区分-->
    <tr>
		<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">PB/NB区分</font></td>
		<td noWrap width="80%" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
		<select size="1" id="PbNbid" name="selPbNb" style="HEIGHT: 22px; WIDTH: 160px">
<%
		call csMakeList(agstrPbNbData,0,1,agstrPbNbKbn,false,2)
%>
		</select></td></tr>
		
<%	'----Rev 10.7.30---------------e%>

<%	'----Rev 13.2.5---------------s%>
	<!--自社管理項目-->
	<%'If apintTokusyuFlg = 1 then %>
	<% If (apintTokusyuFlg = 1 or apintTokusyuFlg = 2) then %>
	<tr>
	    <td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">自社管理項目</font></td>
	    <td width="80%" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<input type="text" name="txtJisyakanri" style="HEIGHT: 22px; WIDTH: 513px" maxlength="50" value="<%=agstrJisyakanri%>" onfocus="this.select();">
			</td></tr>
	<% End if %>
<%	'----Rev 13.2.5---------------e%>

<%	'----Rev 13.5.27---------------s%>
	<!--ロス管理対象区分-->
	<% If (apintTokusyuFlg = 2) then %>
	<tr>
	    <td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">ロス管理対象区分</font></td>
	    <td width="80%" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<input type="radio" value="1" name="rdoLossKbn" id="rdoLossKbn0" <%If (apintLossKbn = "" or apintLossKbn = "1") Then Response.Write("checked") End If%>><label for="rdoLossKbn0">対象(棚ロス、廃棄ロス)</label>
			<input type="radio" value="2" name="rdoLossKbn" id="rdoLossKbn1" <%If (apintLossKbn = "2") Then Response.Write("checked") End If%>><label for="rdoLossKbn1">対象(廃棄ロスのみ)</label>
			<input type="radio" value="0" name="rdoLossKbn" id="rdoLossKbn2" <%If (apintLossKbn = "0") Then Response.Write("checked") End If%>><label for="rdoLossKbn2">対象外</label>
		</td>
	</tr>
	<% End if %>
<%	'----Rev 13.5.27---------------e%>
	
    <tr>
		<td align="left" width="20%" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="2">
			<font color="white">食材使用設定</font><br><br>
			<input type="button" name="btnSelTenpo" onclick="ajOpenSelTenpo();" value="設定変更"></td>
<%	if cstr(agintSyokuKbn)="9" then
		xSpan=""
		xSpanTenpo="colspan=2"
	else
		xSpan="colspan=3"
		xSpanTenpo="colspan=3"
	end if

	' 業態、店舗の幅を設定
	If CStr(agintSyokuKbn) <> "0" And CStr(agintSyokuKbn) <> "1" Then
		apWidth = "40%"
	Else
		apWidth = "80%"
	End If

	if agintSyokuKbn<>"1" then	%>
		<td width="<%=apWidth%>" align="center" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>" <%=xSpan%>><font color="white">業態</font></td>
<%	end if	%>
<%	if agintSyokuKbn<>"0" then	%>
		<td width="<%=apWidth%>" align="center" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>" <%=xSpanTenpo%>><font color="white">店舗</font></td>
<%	end if	%>
	</tr>
	<tr>
<%	if agintSyokuKbn<>"1" then	%>
		<td width="<%=apWidth%>" align="left" bgcolor="<% = MASTER_TABLE_FIELD %>" <%=xSpan%>>
			<select size="4" name="selGyotaiSyokuzai" style="width:100%" multiple onchange="asjSelectReturn(this,hidGyotaiSelectFlg);">
<%		Redim xSelFlg(ubound(agstrGyotaiDataTbl,2))
		for xIdx=0 to ubound(agstrGyotaiDataTbl,2)
			if cstr(agstrGyotaiDataTbl(0,xIdx))=cstr(agstrGyotaiDataTbl(2,xIdx)) then	 
				xSelected=""
 			else	 
				xSelected="selected"
 			end if	
 			xSelFlg(xIdx) = xSelected%>
				<option <%=xSelected%> value="<% = agstrGyotaiDataTbl(0,xIdx) %>"><% = agstrGyotaiDataTbl(1,xIdx) %></option>	
<%		next%>
			</select></td>
<!--add sta Rev 11.1.11-->
		<%For xIdx = 0 To Ubound(xSelFlg,1)%>
			<input type="hidden" name="hidGyotaiSelectFlg" value="<%=xSelFlg(xIdx)%>">
			<%If Request("hidMstSelGyoutai") = "" Then%>
				<%If CStr(agstrGyotaiDataTbl(0,xIdx))=CStr(agstrGyotaiDataTbl(2,xIdx)) Then	'初めに選択された業態をｾｯﾄ
 				Else%>
					<input type="hidden" name="hidMstSelGyoutai" value="<%=agstrGyotaiDataTbl(0,xIdx)%>">
 				<%End If%>
 			<%End If%>
		<%Next%>
		<%If Request("hidMstSelGyoutai") <> "" Then%>
			<input type="hidden" name="hidMstSelGyoutai" value="<%=Request("hidMstSelGyoutai")%>">
		<%End If%>
<!--add end Rev 11.1.11-->
<%	end if	%>
	
<%	if agintSyokuKbn<>"0" then	%>
		<td width="<%=apWidth%>" align="left" bgcolor="<% = MASTER_TABLE_FIELD %>" <%=xSpanTenpo%>>
			<select size="4" name="selTenpoSyokuzai" style="width:100%" multiple onchange="asjSelectReturn(this,hidTenpoSelectFlg);">
<%		Redim xSelFlg(ubound(agstrTenpoDataTbl,2))
		for xIdx=0 to ubound(agstrTenpoDataTbl,2)
			if cstr(agstrTenpoDataTbl(0,xIdx))=cstr(agstrTenpoDataTbl(2,xIdx)) then	 
				xSelected=""
 			else	 
				xSelected="selected"
 			end if	
 			xSelFlg(xIdx) = xSelected%>
				<option <%=xSelected%> value="<% = agstrTenpoDataTbl(0,xIdx) %>"><% = agstrTenpoDataTbl(1,xIdx) %></option>
<%		next%>
			</select></td>
<!--add sta Rev 11.1.11-->
		<%For xIdx = 0 To Ubound(xSelFlg,1)%>
			<input type="hidden" name="hidTenpoSelectFlg" value="<%=xSelFlg(xIdx)%>">
			<%If Request("hidMstSelTenpo") = "" Then%>
				<%If CStr(agstrTenpoDataTbl(0,xIdx))=CStr(agstrTenpoDataTbl(2,xIdx)) Then	'初めに選択された業態をｾｯﾄ
 				Else%>
					<input type="hidden" name="hidMstSelTenpo" value="<%=agstrTenpoDataTbl(0,xIdx)%>">
 				<%End If%>
 			<%End If%>
		<%Next%>
		<%If Request("hidMstSelTenpo") <> "" Then%>
			<input type="hidden" name="hidMstSelTenpo" value="<%=Request("hidMstSelTenpo")%>">
		<%End If%>
<!--add end Rev 11.1.11-->
<%	end if	%>
	</tr>
	</table>
<%	if agintSyokuKbn="9" then	%>
	<font color="red">※業態もしくは店舗で選択されていない場合、その店舗ではこの食材は使用できません
<%	end if %>
	<p>
	
	<div id="selInfo"></div>
<% '追加 Rev 9.10.30 by hashimoto---s %>
	<!--商品情報登録/表示ボタン-->
<!--	<% call asGetShohinInfoBtnFlg() %> 
	<table width="650px">
		<tr>
			<td width="450px" height="25px"></td>
			<% if agblShohinInfoEntryBtnFlg then %>
				<td width="100px" height="25px">
					<a href onclick="javascript:asDetWindowOpen(<%=agintNextDispEntryFlg%>,'<%=aglngEntryGyosyaCd%>','<%=agstrEntryMekaCd%>','<%=agstrEntryMekaPrivateCd%>','<%=agstrEntryKyotuShohinCd%>','<%=agstrEntryITFCd%>',<%=aglngGyosyaCd%>,'<%=aglngGSyokuzaiCD%>',<%=agstrEntryFDBFlg%>,'0','0')">
						<input type="image" src="images/btnSyohinInput.gif" name="btnShohinInfoEntry" alt="商品情報登録" border="0" WIDTH="125" HEIGHT="43">
					</a>
				</td>
			<% else %>
				<td width="100px" height="25px"></td>
			<% end if %>
			<% if agblShohinInfoDispBtnFlg then %>
				<td width="100px" height="25px">
					<a href onclick="javascript:asDetWindowOpen(2,'<%=aglngDispGyosyaCd%>','<%=agstrDispMekaCd%>','<%=agstrDispMekaPrivateCd%>','<%=agstrDispKyotuShohinCd%>','<%=agstrDispITFCd%>',<%=aglngGyosyaCd%>,'<%=aglngGSyokuzaiCD%>',<%=agstrDispFDBFlg%>,'<%=apintFlgSecretHin%>','<%=apintFlgSecretKak%>')">
						<input type="image" src="images/btnSyohinInfo.gif" name="btnShohinInfoDisp" alt="商品情報表示" border="0" WIDTH="125" HEIGHT="43">
					</a>
				</td>
			<% else %>
				<td width="100px" height="25px"></td>
			<% end if %>
		</tr>
	</table>	
-->
<% '追加 Rev 9.10.30 by hashimoto---e %>
	<table border="1" width="650px" height="26px" cellspacing="1" align="center">
	<!--仕入先-->
	<tr>
	    <td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">仕入先</font></td>
		<td align="left" width="80%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
<%	if cint(agintFlg) = DATA_INS_INS or cint(agintFlg) = DATA_UPD_OLD or cint(agintFlg) > DATA_UPD_NEW then	%>
			<input type="hidden" name="selShiiresakiKaisi" value="<% = Left(agstrSinKaishi,4)%>">
			<input type="hidden" name="selShiiresakiKaisi" value="<% = Mid(agstrSinKaishi,6,2)%>">
			<input type="hidden" name="selShiiresakiKaisi" value="<% = right(agstrSinKaishi,2)%>">
<%	end if	%>
			<%=cfSetSpace(agstrGGyosya)%></td></tr>
	<!--業者食材CD-->
	<%if cint(agintHaccyuKbn) > 2 then%>
	<tr>
	    <td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">業者食材コード</font></td>
		<td align="left" width="80%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
			<input type="text" maxlength="13" style="width:160px" name="hidGsyokuzaiCD" value="<%=aglngGsyokuzaiCD%>" onfocus="this.select();">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
	<%else%>
	<tr>
	    <td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">業者食材コード</font></td>
		<td align="left" width="80%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
			<%=cfSetSpace(aglngGsyokuzaiCD)%>
			<input type="hidden" name="hidGsyokuzaiCD" value="<%=aglngGsyokuzaiCD%>"></td></tr>
	<%end if%>
	<!--業者食材-->
	<%if cint(agintHaccyuKbn) > 2 then%>
	<tr>
	    <td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">業者食材名称</font></td>
		<td align="left" width="80%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
			<input type="text" maxlength="50" style="width:300px" name="hidGGyosyaSyokuzaiNM" value="<%=cfSetSpace(agstrGGSyokuzaiNM)%>" onfocus="this.select();">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
	<%else%>
	<tr>
	    <td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">業者食材名称</font></td>
		<td align="left" width="80%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
			<%=cfSetSpace(agstrGGSyokuzaiNM)%><input type="hidden" name="hidGGyosyaSyokuzaiNM" value="<%=cfSetSpace(agstrGGSyokuzaiNM)%>"></td></tr>
	<%end if%>
	<!--業者食材ｶﾅ名称-->
	<%if cint(agintHaccyuKbn) > 2 then%>
	<tr>
	    <td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">業者食材ｶﾅ名称</font></td>
		<td align="left" width="80%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
			<input type="text" maxlength="50" style="width:300px" name="hidGsyokuzaiKNM" value="<%=agstrGsyokuzaiKNM%>" onfocus="this.select();">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
	<%else%>
	<tr>
	    <td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">業者食材ｶﾅ名称</font></td>
		<td align="left" width="80%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
			<%=cfSetSpace(agstrGsyokuzaiKNM)%><input type="hidden" name="hidGsyokuzaiKNM" value="<%=agstrGsyokuzaiKNM%>"></td></tr>
	<%end if%>
	
	<tr>
	    <td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">配送パターン</font>
		</td>
		<td align="left" width="80%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
	<%	' 業者が未参加もしくはFAX等であり登録日付なしの場合
		If CInt(agintHaccyuKbn) > 2 Then %>
			<select name="selHaisoPattern" style="width:250px" onChange="asChangeSelHaisoPattern()" ;>
			<%	' 配送パターンセレクトボックスを作成
				For xIdx = 0 To aglngHaisoPatternCnt - 1
					If CLng(agstrHaisoPatternTbl(0,xIdx)) = Clng(aglngHaisoPatternCd) Then
			%>	<option value="<%=agstrHaisoPatternTbl(0,xIdx)%>" selected><%=agstrHaisoPatternTbl(1,xIdx)%></option>
			<%		Else %>
				<option value="<%=agstrHaisoPatternTbl(0,xIdx)%>"><%=agstrHaisoPatternTbl(1,xIdx)%></option>
			<%		End If
				Next
			%>	<input type="hidden" name="hidHaisoPatternCd" value>
				<input type="hidden" name="hidHaisoPatternNm" value>
	<%	Else %>
			</select>
		<%	For xIdx = 0 To aglngHaisoPatternCnt - 1
				If CLng(agstrHaisoPatternTbl(0,xIdx)) = CLng(aglngHaisoPatternCd) Then
		%>	<% 'Rev9.10.30 hashimoto---s %>
			<!--<font><%=agstrHaisoPatternTbl(1,xIdx)%></font>-->
			<%=agstrHaisoPatternTbl(1,xIdx)%>
			<% 'Rev9.10.30 hashimoto---e %>
			<input type="hidden" name="hidHaisoPatternCd" value="<%=agstrHaisoPatternTbl(0,xIdx)%>">
			<input type="hidden" name="hidHaisoPatternNm" value="<%=agstrHaisoPatternTbl(1,xIdx)%>">
		<%		End If
			Next
		End If %>
		</td>
	</tr>    
	
	<tr>
		<td width="20%" width="160px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">&nbsp;</td>
	<%	select case cint(agintFlg) 
		case DATA_INS_INS%>
			<td width="50%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px" colspan="2">
				<font color="white">承認後</font></td>
			<td width="30%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px">
				<font color="white">業者</font></td></tr>
	<%	case DATA_INS_UPD%>
			<td width="50%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px" colspan="2">
				<font color="white">追加承認後</font></td>
			<td width="30%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px">
				<font color="white">業者</font></td></tr>
	<%  case DATA_UPD_OLD_ICHIRAN,DATA_UPD_NEW_ICHIRAN,DATA_INS_UPD_ICHIRAN,DATA_UPD_TT_ICHIRAN,DATA_INS_INS_ICHIRAN%>
			<td width="50%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px" colspan="2">
				<font color="white">企業</font></td>
			<td width="30%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px">
				<font color="white">業者</font></td></tr>
	<%	case else	%>
			<td width="50%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px" colspan="2">
				<font color="white">承認後</font></td>
			<td width="30%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px">
				<font color="white">現状</font></td></tr>
	<%	end select	%>
	<!--新単価開始日-->
	<tr>
	    <td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">新単価開始日</font></td>
	    <td align="left" height="50%" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<% call asSetDate(agstrGKaishi,"selNewTankaKaisi","<br>")%></td>
	    <td align="left" height="30%" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=cfSetSpaceDate(agstrKKaishi)%></td></tr>
	<!--本部売価-->
    <tr>
		<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">本部売価</font></td>
		<td width="50%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="2">
			<input type="text" name="txtGHTanka" value="<%=Formatnumber(cfSetZero(aglngGHBaika),2,-1,0,-1)%>" style="width:100px;text-align:right" maxlength="10" onfocus="this.select();" onBlur="asDataMove1();" onChange="asChangeBaika(this,0);">
			 <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td>
		<td width="30%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" align="right">
			<%=Formatnumber(cfSetZero(aglngKHBaika),2,-1,0,-1)%></td></tr>
	<!--本部新売価-->
    <tr>
		<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">本部新売価</font></td>
		<td align="left" width="50%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input type="text" name="txtGNewHTanka" value="<%=Formatnumber(cfSetZero(aglngGNewHBaika),2,-1,0,-1)%>" style="width:100px;text-align:right" maxlength="10" onfocus="this.select();" onBlur="asDataMove2();" onChange="asChangeBaika(this,1);">
			 <a id="HSbaika">
			 <%if agstrGKaishi <> "9999/99/99" or agstrGKaishi = "" then%>
			 <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
			 <%end if%>
			 </a></td>
		<td align="right" width="35%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Formatnumber(cfSetZero(aglngKNewHBaika),2,-1,0,-1)%></td></tr>
	<!--店舗売価-->
	<tr>
		<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="2">
			<font color="white"><div id="divBaika"></div></font>
		</td>
		<td align="left" WIDTH="35%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtGTTanka" value="<%=Formatnumber(cfSetZero(aglngGTBaika),2,-1,0,-1)%>" style="width:100px;text-align:right" maxlength="10" onfocus="this.select();" onBlur="asDataMove1();" onChange="asChangeBaika(this,2);">
			 <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
		</td>
		<td align="right" WIDTH="15%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<div id="calcGTTnaka"></div>
		</td>
		<td align="right" width="30%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" rowspan="2">
			<%=Formatnumber(cfSetZero(aglngKTBaika),2,-1,0,-1)%>
		<br>
	<%	If aglngKTankaTekiyouKbn = "0" Then %>
		(UP率(%))
	<%	ElseIf aglngKTankaTekiyouKbn = "1" Then %>
		(UP金額)
	<%	Else %>
		(固定金額)
	<%	End If %>
		</td>
	</tr>
	<tr>
	<%	'単価適用区分の値から選択されているラジオボタンを決定
		If aglngGTankaTekiyouKbn="" Or IsNull(aglngGTankaTekiyouKbn) Then
			' デフォルトは"固定金額"を選択
			xChecked(2)="checked"
		Else
			xChecked(aglngGTankaTekiyouKbn)="checked"
		End If %>
		<td nowrap align="center" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="radio" name="rdTankaTekiyouKbn" value="0" <%= xChecked(0) %> onclick="asChangeBaikaKbn(0,0)">UP率(%)
			<input type="radio" name="rdTankaTekiyouKbn" value="1" <%= xChecked(1) %> onclick="asChangeBaikaKbn(1,0)">UP金額
			<input type="radio" name="rdTankaTekiyouKbn" value="2" <%= xChecked(2) %> onclick="asChangeBaikaKbn(2,0)">固定金額
		</td>
		<td nowrap align="center" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			&nbsp;
		</td>
	</tr>
	<!--店舗新売価-->
	<tr>
		<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="2">
			<font color="white"><div id="divShinBaika"></div></font>
		</td>
		<td align="left" WIDTH="35%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtGNewTTanka" value="<%=Formatnumber(cfSetZero(aglngGNewTBaika),2,-1,0,-1)%>" style="width:100px;text-align:right" maxlength="10" onfocus="this.select();" onBlur="asDataMove2();" onChange="asChangeBaika(this,3);">
			<a id="TSbaika">
		<%	if agstrGKaishi <> "9999/99/99" or agstrGKaishi = "" then%>
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
		<%	end if%>
			</a>
		</td>
		<td align="right" WIDTH="15%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<div id="calcGNewTTanka"></div>
		</td>
		<td align="right" width="30%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" rowspan="2">
			<%=Formatnumber(cfSetZero(aglngKNewTBaika),2,-1,0,-1)%>
			<br>
		<%	If aglngKShinTankaTekiyouKbn = "0" Then %>
			(UP率(%))
		<%	ElseIf aglngKShinTankaTekiyouKbn = "1" Then %>
			(UP金額)
		<%	Else %>
			(固定金額)
		<%	End If %>
		</td>
	</tr>
	<tr>
		<%	'新単価適用区分の値から選択されているラジオボタンを決定
		Erase xChecked
		If aglngGShinTankaTekiyouKbn="" Or IsNull(aglngGShinTankaTekiyouKbn) Then
			' デフォルトは"固定金額"を選択
			xChecked(2)="checked"
		Else
			xChecked(aglngGShinTankaTekiyouKbn)="checked"
		End If %>
		<td nowrap align="center" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="radio" name="rdShinTankaTekiyouKbn" value="0" <%= xChecked(0) %> onclick="asChangeBaikaKbn(0,1)">UP率(%)
			<input type="radio" name="rdShinTankaTekiyouKbn" value="1" <%= xChecked(1) %> onclick="asChangeBaikaKbn(1,1)">UP金額
			<input type="radio" name="rdShinTankaTekiyouKbn" value="2" <%= xChecked(2) %> onclick="asChangeBaikaKbn(2,1)">固定金額
		</td>
		<td nowrap align="center" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			&nbsp;
		</td>
	</tr>
	<!--前回新単価開始日-->
    <tr>
		<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">前回新単価開始日</font></td>
		<td align="left" width="50%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="2">
			<%=cfSetSpaceDate(agstrGZKaishi)%></td>
		<td align="left" width="30%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=cfSetSpaceDate(agstrKZKaishi)%></td></tr>
	<!--前回本部売価-->
    <tr>
		<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">前回本部売価</font></td>
		<td width="50%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" align="right" colspan="2">
			<%=Formatnumber(cfSetZero(aglngGZHBaika),2,-1,0,-1)%></td>
		<td width="30%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" align="right">
			<%=Formatnumber(cfSetZero(aglngKZHBaika),2,-1,0,-1)%></td></tr>
	<!--前回本部新売価-->
    <tr>
		<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">前回本部新売価</font></td>
		<td width="50%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" align="right" colspan="2">
			<%=Formatnumber(cfSetZero(aglngGZNewHBaika),2,-1,0,-1)%></td>
		<td width="30%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" align="right">
			<%=Formatnumber(cfSetZero(aglngKZNewHBaika),2,-1,0,-1)%></td></tr>
	<!--前回店舗売価-->
    <tr>
		<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">前回店舗売価</font></td>
		<td width="50%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" align="right" colspan="2">
			<%=Formatnumber(cfSetZero(aglngGZTBaika),2,-1,0,-1)%></td>
		<td width="30%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" align="right">
			<%=Formatnumber(cfSetZero(aglngKZTBaika),2,-1,0,-1)%></td></tr>
	<!--前回店舗新売価-->
    <tr>
		<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">前回店舗新売価</font></td>
		<td width="50%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" align="right" colspan="2">
			<%=Formatnumber(cfSetZero(aglngGZNewTBaika),2,-1,0,-1)%></td>
		<td width="30%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" align="right">
			<%=Formatnumber(cfSetZero(aglngKZNewTBaika),2,-1,0,-1)%></td></tr>
	<!--単価単位コード-->
    <tr>
		<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">単価単位</font></td>
		<td align="left" width="50%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
		<select name="selGTTanka" style="width:100px">
<%			call csMakeList(agstrTaniData,0,1,aglngGTTani,false,aglngTaniCnt)	%>
		</select></font></td>
		<td align="left" width="30%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=afSetName(aglngKTTani,agstrTaniData)%></td></tr>
	<!--発注単位コード-->
    <tr>
		<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">発注単位</font></td>
		<td align="left" width="50%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
		<select name="selGHTanka" style="width:100px">
<%			call csMakeList(agstrTaniData,0,1,aglngGHTani,false,aglngTaniCnt)	%>
		</select></font></td>
		<td align="left" width="30%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=afSetName(aglngKHTani,agstrTaniData)%></td></tr>
	<!--発注入数-->
    <tr>
		<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">発注入数</font></td>
		<td align="left" width="50%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input type="text" style="width:100px;text-align:right" name="txtGHIrisu" maxlength="10" value="<%=Formatnumber(cfSetZero(aglngGHIrisu),3,-1,0,-1)%>" onfocus="this.select();">
			 <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td>
		<td align="right" width="30%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Formatnumber(cfSetZero(aglngKHIrisu),3,-1,0,-1)%></td></tr>
	<!--消費税区分-->
    <tr>
		<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">消費税区分</font></td>
		<td align="left" width="50%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
		<select name="selGSyohizei" style="width:100px">
<%			call csMakeList(agstrZeiKbnTbl,0,1,aglngGZeiKbn,false,2)	%>
		</select></td>
		<td align="left" width="30%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=afSetName(aglngKZeiKbn,agstrZeiKbnTbl)%></td></tr>
	
	<!--発注区分-->
    <tr>
		<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">発注区分</font></td>
		<td align="left" width="50%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
		<select name="selGhaccyukbn" style="width:100px">
<%			call csMakeList(agstrHaccyukbnData,0,1,agintGhaccyukbn,false,2)	%>
		</select></td>
		<td align="left" width="30%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=afSetName(agintKhaccyukbn,agstrHaccyukbnData)%></td></tr>					
	<!--物流区分-->
    <tr>
		<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">物流区分</font></td>
		<td align="left" width="50%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
		<select name="selButuryu" style="width:100px">
<%			call csMakeList(agstrButuryuData,0,1,agintGbuturyuKbn,false,3)	%>
		</select></font></td>
		<td align="left" width="30%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=afSetName(agintKbuturyuKbn,agstrButuryuData)%></td></tr>
	<!--諸口区分-->
    <tr>
		<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">諸口区分</font></td>
		<td align="left" width="50%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<%=afSetName(agintGSyokutiKbn,agstrSyokutiData)%></td>
		<td align="left" width="30%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=afSetName(agintKSyokutiKbn,agstrSyokutiData)%></td></tr>
	<!--相場品区分-->
    <tr>
		<td align="left" width="20%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">相場品区分</font></td>
		<td align="left" width="50%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
<%
	if cint(agintGSyokutiKbn)=0 then
%>
		<select name="selGSoubahin" style="width:100px">
<%			call csMakeList(agstrSoubaData,0,1,agintGSoubahinKbn,false,3)	
	else	
%>		<select name="selGSoubahin" style="width:100px" disabled>
<%			call csMakeList(agstrSoubaData,0,1,0,false,3)	
	end if	
%>		</select></td>
		<td align="left" width="30%" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
<%	if cint(agintGSyokutiKbn)=0 then	%>
			<%=afSetName(agintKSoubahinKbn,agstrSoubaData)%>
<%	else	%>&nbsp;
<%	end if	%>
		</td></tr>
  </table>
  <br>
　<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
		<td align="center">
			<input type="button" value="<%=apstrMode%>" name="btnKoushin2" style="HEIGHT: 25px; WIDTH: 110px" onclick="afDataSet();if(afChkKakunin(<%=agintFlg%>)){afDataSet();afSubmit('kakunin.asp');}">
		</td>
		
		<td align="center">
			<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset2" name="reset22" onclick="reset();
						    csChgSecondListValue(frmKakunin.selChubunrui,frmKakunin.selDaibunrui.selectedIndex,<%=aglngChubunruiCd%>,true,true,valChubunrui,txtChubunrui,cntChubunrui);
							asChangeBaikaKbn(document.frmKakunin.hidKTankaTekiyouKbn.value,0);
							asChangeBaikaKbn(document.frmKakunin.hidKShinTankaTekiyouKbn.value,1);
							afChangeInfo(document.frmKakunin.selHaisoBumon.value);
							if(frmKakunin.selHaisoBumon.value != '0' &amp;&amp; frmKakunin.selHaisoBumon.value != 'NOSELECT')
							{asChangeFurikae(<%=cfSetDefaultClear(aglngHurikaeKbn,2)%>,0);asChangeFurikae(<%=cfSetDefaultClear(aglngNewHurikaeKbn,2)%>,1);}
							">
		</td>
		<%if cint(agintFlg) > DATA_UPD_NEW then%>
		<td align="center">
			<input type="button" value="削除" name="btnDelete2" style="HEIGHT: 25px; WIDTH: 110px" <%=apstrEnable%> onclick="/*reset();*/afDataSet();document.frmKakunin.hidPhase.value=<%=cint(agintFlg) + 10%>;afSubmit('kakunin.asp')">
		</td>
		<%	end if	%>
		</tr>
	</table>
  
	<!--共通情報-->
	<input type="hidden" name="hidPhase" value="<%=agintFlg%>">
	  
	<!--企業情報-->
	<input type="hidden" name="hidSyokuzaiCd" value="<%=agstrSyokuzaiCd%>">
<% if Request("hidMotoSyokuzaiCdNone")="1" or agstrSyokuzaiCd="" then	%>
	<input type="hidden" name="hidMotoSyokuzaiCdNone" value="1">
<%	else	%>
	<input type="hidden" name="hidMotoSyokuzaiCdNone" value="0">
<%	end if	%>
	<input type="hidden" name="hidKKSyokuzaiNM" value="<%=cfSetSpace(agstrKKSyokuzaiNM)%>">
	<input type="hidden" name="hidKKSyokuzaiKanaNm" value="<%=cfSetSpace(agstrKKSyokuzaiKanaNM)%>">
	<input type="hidden" name="hidKaishiYMD" value="<%=agstrToriKaisi%>">
	<input type="hidden" name="hidSyuryoYMD" value="<%=agstrToriSyuryo%>">
	<input type="hidden" name="hidSinSiireYMD" value="<%=agstrSinKaishi%>">
	<input type="hidden" name="hidHaisoBumonNM">
	<input type="hidden" name="hidTanniNM">
	<input type="hidden" name="hidTanabanNM">
	<input type="hidden" name="hidKeihiNM">
	<input type="hidden" name="hidSiireNM">
	<input type="hidden" name="hidSyokuKbn" value="<%=agintSyokuKbn%>">
<%	'----Rev 10.7.30---------------s%>
	<input type="hidden" name="hidPbNbNM">
<%	'----Rev 10.7.30---------------e%>
	<!--配送部門-->
	<input type="hidden" name="hidZaikoNM">
	<input type="hidden" name="hidHattyuNM">

	<!--業者情報-->
	<input type="hidden" name="hidID" value="<%=aglngID%>">
	<input type="hidden" name="hidGyosyaCd" value="<%=aglngGyosyaCd%>">

	<input type="hidden" name="hidKyuID" value="<%=aglngKyuID%>">
	<input type="hidden" name="hidSinID" value="<%=aglngSinID%>">
	<input type="hidden" name="hidGGyosyaNM" value="<%=cfSetSpace(agstrGGyosya)%>">
	<input type="hidden" name="hidKGyosyaNM" value="<%=cfSetSpace(agstrKGyosya)%>">
	<input type="hidden" name="hidKGyosyaSyokuzaiNM" value="<%=cfSetSpace(agstrKGSyokuzaiNM)%>">
	<input type="hidden" name="hidSyokuzaiNM" value="<%=cfSetSpace(agstrSyokuzaiNM)%>">
	<input type="hidden" name="hidSyokuzaiKanaNM" value="<%=cfSetSpace(agstrSyokuzaiKana)%>">
	<input type="hidden" name="hidGDaibunruiNM">
	<input type="hidden" name="hidKDaibunruiCd" value="<%=aglngKDaibunruiCd%>">
	<input type="hidden" name="hidKDaibunruiNM" value="<%=afSetName(aglngKDaibunruiCd,agstrDaiBunruiData)%>">
	<input type="hidden" name="hidGChubunruiNM">
	<input type="hidden" name="hidKChubunruiCd" value="<%=aglngKChubunruiCd%>">
	<input type="hidden" name="hidKChubunruiNM" value="<%=afSetBunruiName(aglngKDaibunruiCd,aglngKChubunruiCd,agstrChuBunruiData)%>">
	<input type="hidden" name="hidGSinTanka" value="<%=agstrGKaishi%>">
	<input type="hidden" name="hidKSinTanka" value="<%=agstrKKaishi%>">
	<input type="hidden" name="hidKHBaika" value="<%=aglngKHBaika%>">
	<input type="hidden" name="hidKNewHBaika" value="<%=aglngKNewHBaika%>">
	<input type="hidden" name="hidKTBaika" value="<%=aglngKTBaika%>">
	<input type="hidden" name="hidKNewTBaika" value="<%=aglngKNewTBaika%>">
	<input type="hidden" name="hidGZSinTanka" value="<%=agstrGZKaishi%>">
	<input type="hidden" name="hidKZSinTanka" value="<%=agstrKZKaishi%>">
	<input type="hidden" name="hidGZHBaika" value="<%=aglngGZHBaika%>">
	<input type="hidden" name="hidKZHBaika" value="<%=aglngKZHBaika%>">
	<input type="hidden" name="hidGZNewHBaika" value="<%=aglngGZNewHBaika%>">
	<input type="hidden" name="hidKZNewHBaika" value="<%=aglngKZNewHBaika%>">
	<input type="hidden" name="hidGZTBaika" value="<%=aglngGZTBaika%>">
	<input type="hidden" name="hidKZTBaika" value="<%=aglngKZTBaika%>">
	<input type="hidden" name="hidGZNewTBaika" value="<%=aglngGZNewTBaika%>">
	<input type="hidden" name="hidKZNewTBaika" value="<%=aglngKZNewTBaika%>">
	<input type="hidden" name="hidGTankaNm" value>
	<input type="hidden" name="hidKTTani" value="<%=aglngKTTani%>">
	<input type="hidden" name="hidKTankaNm" value="<%=afSetName(aglngKTTani,agstrTaniData)%>">
	<input type="hidden" name="hidGHTaniNm" value>
	<input type="hidden" name="hidKHTani" value="<%=aglngKHTani%>">
	<input type="hidden" name="hidKHTaniNm" value="<%=afSetName(aglngKHTani,agstrTaniData)%>">
	<input type="hidden" name="hidKHIrisu" value="<%=aglngKHIrisu%>">
	<input type="hidden" name="hidGSyohizeiNm" value>
	<input type="hidden" name="hidKSyohizei" value="<%=aglngKZeiKbn%>">
	<input type="hidden" name="hidKSyohizeiNm" value="<%=afSetName(aglngKZeiKbn,agstrZeiKbnTbl)%>">
	<input type="hidden" name="hidGSyokuti" value="<%=agintGSyokutiKbn%>">
	<input type="hidden" name="hidGSyokutiNm" value="<%=afSetName(agintGSyokutiKbn,agstrSyokutiData)%>">
	<input type="hidden" name="hidKSyokuti" value="<%=agintKSyokutiKbn%>">
	<input type="hidden" name="hidKSyokutiNm" value="<%=afSetName(agintKSyokutiKbn,agstrSyokutiData)%>">
	<input type="hidden" name="hidGSoubahinNm" value>
	<input type="hidden" name="hidKSoubahin" value="<%=agintKSoubahinKbn%>">
<%	if cint(agintGSyokutiKbn)=0 then%>
	<input type="hidden" name="hidKSoubahinNm" value="<%=afSetName(agintKSoubahinKbn,agstrSoubaData)%>">
<%	else	%>
	<input type="hidden" name="hidKSoubahinNm" value="　">
<%	end if	%>
	
	<input type="hidden" name="hidKButuryuNM" value="<%=afSetName(agintKbuturyuKbn,agstrButuryuData)%>">
	<input type="hidden" name="hidGButuryuNM" value="<%=afSetName(agintGbuturyuKbn,agstrButuryuData)%>">
	<input type="hidden" name="hidKButuryu" value="<%=agintKbuturyuKbn%>">
	<input type="hidden" name="hidGButuryu" value="<%=agintGbuturyuKbn%>">
	<input type="hidden" name="hidHaccyuKbn" value="<%=agintHaccyuKbn%>">
	<input type="hidden" name="hidKidouFlg" value="<%=request("hidKidouFlg")%>">
	<input type="hidden" name="hidIninFlg" value="<%=agintGyosyaInin%>">
	<input type="hidden" name="hidKhaccyukbn" value="<%=agintKhaccyukbn%>">
	<input type="hidden" name="hidGhaccyukbn" value="<%=agintGhaccyukbn%>">
	<input type="hidden" name="hidGhaccyukbnNm" value>
	<input type="hidden" name="hidKhaccyukbnNm" value="<%=afSetName(agintKhaccyukbn,agstrHaccyukbnData)%>">

<%'∞∞∞ 項目追加 05/02/17 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	<input type="hidden" name="hidHaisoKbn" value="<%=aglngHaisoKbn%>">
	<input type="hidden" name="NewHurikaeDt" value="<%=agstrNewHurikaeDt%>">
		<input type="hidden" name="hidNewHurikaeDtY" value="<%=agstrNewHurikaeDtY%>">
		<input type="hidden" name="hidNewHurikaeDtM" value="<%=agstrNewHurikaeDtM%>">
		<input type="hidden" name="hidNewHurikaeDtD" value="<%=agstrNewHurikaeDtD%>">
	<input type="hidden" name="hidHurikaeKbn" value="<%=aglngHurikaeKbn%>">
	<input type="hidden" name="hidNewHurikaeKbn" value="<%=aglngNewHurikaeKbn%>">
	<input type="hidden" name="NewHurikae" value="<%=aglngNewHurikae%>">
<%'∞∞∞ 項目追加 05/02/17 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	<input type="hidden" name="hidKTankaTekiyouKbn" value="<%= aglngKTankaTekiyouKbn %>">
	<input type="hidden" name="hidGTankaTekiyouKbn" value="<%= Request("hidGTankaTekiyouKbn") %>">
	<input type="hidden" name="hidKShinTankaTekiyouKbn" value="<%= aglngKShinTankaTekiyouKbn %>">
	<input type="hidden" name="hidGShinTankaTekiyouKbn" value="<%= Request("hidGShinTankaTekiyouKbn") %>">
<%'add sta Rev 11.1.11	業者取扱開始日/業者取扱終了日を追加%>
	<input type="hidden" name="hidGKaishiYMD" value="<%=xToriStDateRight%>">
	<input type="hidden" name="hidGSyuryoYMD" value="<%=xToriEnDateRight%>">
	<input type="hidden" name="hidGKaishiYMD2" value="<%=apstrGToriKaisi%>">
	<input type="hidden" name="hidGSyuryoYMD2" value="<%=apstrGToriSyuryo%>">
<%'add end Rev 11.1.11%%>
	<input type="hidden" name="hidTokusyuFlg" value="<%=apintTokusyuFlg%>">
	<input type="hidden" name="hidJisyakanri" value="<%=cfSetSpace(agstrJisyakanri)%>">
	
	<input type="hidden" name="hidShohinInfoKanriDispFlg"	value="<%=apintShohinInfoKanriDispFlg%>">

	</center>
	</form>
</body>
</html>

<%
End sub
%>

<%
Function cfSetDefaultClear(ByVal aplngNum,apDefault)
'************************************************************************
'*  関数名　　: function cfSetZero()
'*  機能概要　: NULL,"",NOSELECTの場合にゼロに変換。
'*  引数　　　: ByVal aplngNum 比較文字列,apDefault 初期値
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/01/24 Ver 001 版数を001とする  by 山村
'************************************************************************
	if isnull(aplngNum) or aplngNum="" or aplngNum ="NOSELECT" then
		cfSetDefaultClear = apDefault
	else
		cfSetDefaultClear = aplngNum
	end if
End function

%>

<%
function afCntArray(aparyTemp())
'************************************************************************
'*  関数名　　: afCntArray() 
'*  機能概要　: 配列に格納された件数を返す
'*  引数　　　: aparyTemp:データが格納された配列
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/25 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xCnt

on error resume next

	xCnt = Ubound(aparyTemp,2)+1
	if err<>0 then
		afCntArray = 0
	end if
		
	
	afCntArray = xCnt
	
	
end function
%>
<% 
function afSetName(aplngCd,aparyTemp())
'************************************************************************
'*  関数名　　: afSetName() 
'*  機能概要　: 配列に格納された一致したデータの名称を返す
'*  引数　　　: aplngCd:CD aparyTemp:データが格納された配列
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/25 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apIdx

	if afCntArray(aparyTemp) = 0 then 
		afSetName = "　"
		exit function
	end if
	
	for apIdx = 0 to afCntArray(aparyTemp)-1
		if clng(aparyTemp(0,apIdx)) = clng(aplngCd) then
			exit for
		end if
	next

	if apIdx > afCntArray(aparyTemp)-1 then
		afSetName = "　"
	else
		afSetName = aparyTemp(1,apIdx)
	end if
	
end function
%>

<% 
function afSetBunruiName(aplngJouiCd,aplngCd,aparyTemp())
'************************************************************************
'*  関数名　　: afSetName() 
'*  機能概要　: 配列に格納された一致したデータの名称を返す
'*  引数　　　: aplngCd:CD aparyTemp:データが格納された配列
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/25 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apIdx

	if afCntArray(aparyTemp) = 0 then 
		afSetBunruiName = "　"
		exit function
	end if
		 
	for apIdx = 0 to afCntArray(aparyTemp)-1
		if clng(aparyTemp(0,apIdx)) = clng(aplngJouiCd) then
			if clng(aparyTemp(1,apIdx)) = clng(aplngCd) then
				exit for
			end if
		end if
	next

	if apIdx > afCntArray(aparyTemp)-1 then
		afSetBunruiName = "　"
	else
		afSetBunruiName = aparyTemp(2,apIdx)
	end if
	
end function
%>

<%
Sub asDispHTML(apintCd)
'************************************************************************
'*  関数名　　: asDispHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　:
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/27 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg
			
	Select Case clng(apintCd)
	Case 100
		apstrMsg = "企業食材コード「" & agstrSyokuzaiCd & "」は他のユーザによりデータが削除されています"
	Case 200
		apstrMsg = "企業食材コード「" & agstrSyokuzaiCd & "」は承認済みです"
	Case DATA_INS_INS,DATA_INS_INS_ICHIRAN
		apstrMsg = "登録が終了しました"
	Case DATA_INS_UPD,DATA_UPD_OLD,DATA_UPD_NEW,DATA_UPD_TT_ICHIRAN,DATA_UPD_OLD_ICHIRAN,DATA_UPD_NEW_ICHIRAN,DATA_INS_UPD_ICHIRAN
		apstrMsg = "更新が終了しました"
	case SQL_DATA_NONE
		apstrMsg = agstrMsg & "マスタにデータがありませんでした"
	Case SQL_NG
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	case DATA_DELETE
		apstrMsg = "企業食材コード「" & agstrSyokuzaiCd & "」を削除しました"
	case SQL_SUCCESS
		apstrMsg = "企業食材コード「" & agstrSyokuzaiCd & "」は<BR>店舗・地区設定されているので、削除できません"
	End Select	
	
	if agintFlg="" then	agintFlg=0
	'HTML作成
'承認遷移からの新規時と一覧からの新規時,地区店舗単価設定に自動で遷移
if clng(apintCd) = DATA_INS_UPD or clng(apintCd) = DATA_INS_INS_ICHIRAN or clng(apintCd) = DATA_INS_UPD_ICHIRAN then%>
<script language="javascript">
<!--
var TankaWin;
var SubWin_Input_Syonin;
function asOpenWin_TikuTenpo(xKigyoCD,xSyokuzaiCD,xID)
{
    TankaWin = window.open("../gmf910/default.asp?hidSyokuzaiID=" + xID + 
    "&hidSyokuzaiCd=" + xSyokuzaiCD
    ,"TankaWin"
    ,"width=789,height=545,toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=yes");
	frmClose.submit();
}
-->
</script>
<body onload="CommandRedrawNone('<%=agstrSyokuzaiCd%>',<%=agintFlg%>);asWindowChk();asOpenWin_TikuTenpo(<%=aglngKigyoCd%>,'<%=agstrSyokuzaiCd%>',<%=aglngID%>);" onUnload="asjSubSelTenpoWindowChk();">
<%else%>
<body onload="CommandRedrawOK('<%=agstrSyokuzaiCd%>',<%=agintFlg%>);" onUnload="asWindowChk();">
<%end if%>
<form action="Javascript:window.close();" method="POST" name="frmClose" target="_parent" onsubmit="return false">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="*">
	<tr align="center">
		<td NOWRAP align="center">
		<center><font color="red"><strong><%=apstrMsg%></strong></font></center>
		</td></tr></table>
	</form>
</body>
</html>
<%
End sub
%>

<%
function afUpdateData()
'************************************************************************
'*  関数名　　: afUpdateData() 
'*  機能概要　: データ更新
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/27 Ver 001 版数を001とする  by 山村
'*            : 2005/08/02 Rev5.7.28 配送パターン追加対応 by 安倍
'*			  : 2010/07/30 Rev10.7.30 PB/NB区分を追加　by 神田
'*　　　　　　: 2010/11/11 Rev10.11.11 対象仕入先が食の安心に加入ならば、商品情報管理区分を0:対象にｾｯﾄ　by 神田
'*　　　　　　: 2011/01/11 Rev11.1.11 更新項目(M_業者企業食材)に企業食材CD,業者取扱開始日(終了日)を追加 by 神田
'*　        　: 2011/03/09 Rev 11.3.9 バグ修正(取扱終了日／業者取扱終了日のチェック他) by M.Iiduka
'*　        　: 2013/02/05 Rev 13.2.5  項目『自社管理項目』追加 by 渡邉
'*            : Rev 14.6.17 項目『商品情報管理区分』メンテナンスを可能とする by 森川
'************************************************************************
Dim xTemp
Dim xTempArr()
Dim xFlg
Dim rsHaisoBumonCd		'配送部門CD
Dim rsHaisoKbn			'配送区分
Dim rsLosKanriKbn		'ロス管理対象区分
Dim rsChoriBairitsu		'調理倍率
Dim rsHaikiRitsu		'廃棄率
Dim xRecipeFlg
Dim xSysDate
Dim xCmd
Dim xErrorCd

on error resume next
	
	'データベース接続
	if cfConnectDatabase = false then	'DB接続
		call asDispHTML(SQL_NG)
		exit function
	end if
	
	objConn.beginTrans
	if cint(agintFlg) <> DATA_DELETE then		
		'M_業者企業食材の更新
		agstrSql = " UPDATE M_業者企業食材 SET " & _
				   " 本部旧売価 = " & aglngGHBaika & _
				   ",本部新売価 = " & aglngGNewHBaika & _
				   ",新単価開始日 = '" & right("0000" & agstrGKaishi,10) & "'" & _
				   ",店舗旧売価 = " & aglngGTBaika & _
				   ",店舗新売価 = " & aglngGNewTBaika & _
				   ",単価単位 = " & aglngGTTani & _
				   ",発注入数 = " & aglngGHIrisu & _
				   ",発注単位 = " & aglngGHTani & _
				   ",M_業者企業食材.発注区分 = " & agintGhaccyukbn & _
				   ",消費税区分 = " & aglngGZeiKbn & _
				   ",相場品区分 = " & agintGSoubahinKbn & _
				   ",物流区分 = " & agintGbuturyuKbn & _
				   ",規格 = '" & agstrKikaku & "'" &_
				   ",規格ｶﾅ名称 = '" & agstrKikakuKanaNm & "'" & _
				   ",業者食材CD = '" & aglngGSyokuzaiCD & "'" & _
				   ",業者食材名称 = '" & agstrGGSyokuzaiNM & "'" & _
				   ",業者食材ｶﾅ名称 = '" & agstrGsyokuzaiKNM & "'" & _
				   ",取扱開始日 = '" & right("0000" & agstrToriKaisi,10) & "' " & _
				   ",取扱終了日 = '" & right("0000" & agstrToriSyuryo,10) & "' " & _
				   ",新二次店開始日 = 業者新二次店開始日" & _
				   ",二次店仕入先CD = 業者二次店仕入先CD" & _
				   ",新二次店仕入先CD = 業者新二次店仕入先CD" & _
				   ",企業反映ﾕｰｻﾞID = '" & agstrYuzaID & "'" & _
				   ",企業反映日付 = '" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
		'FAX業者、未使用業者,登録日付無しは、企業情報を業者情報に上書き
		agstrSql = agstrSql & _
				   ",業者本部旧売価 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN " & aglngGHBaika & " ELSE 業者本部旧売価 END" & _
				   ",業者本部新売価 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN " & aglngGNewHBaika & " ELSE 業者本部新売価 END" & _
				   ",業者新単価開始日 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN '" & right("0000" & agstrGKaishi,10) & "' ELSE 業者新単価開始日 END" & _
				   ",業者店舗旧売価 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN " & aglngGTBaika & " ELSE 業者店舗旧売価 END" & _
				   ",業者店舗新売価 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN " & aglngGNewTBaika & " ELSE 業者店舗新売価 END" & _
				   ",業者単価単位 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN " & aglngGTTani & " ELSE 業者単価単位 END" & _
				   ",業者発注入数 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN " & aglngGHIrisu & " ELSE 業者発注入数 END" & _
				   ",業者発注単位 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN " & aglngGHTani & " ELSE 業者発注単位 END" & _
				   ",業者消費税区分 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN " & aglngGZeiKbn & " ELSE 業者消費税区分 END" & _
				   ",業者相場品区分 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN " & agintGSoubahinKbn & " ELSE 業者相場品区分 END" & _
				   ",業者発注区分 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN " & agintGhaccyukbn & " ELSE 業者発注区分 END" & _
				   ",業者物流区分 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN " & agintGbuturyuKbn & " ELSE 業者物流区分 END" 

		'承認画面、FAX業者or未使用業者
		if cstr(request("hidKidouFlg")) <> "1" and cint(agintHaccyuKbn) > 2 then		
			agstrSql = agstrSql & _
					   ",業者取扱開始日 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN '" & agstrToriKaisi & "' ELSE 業者取扱開始日 END" & _
					   ",業者取扱終了日 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN '" & agstrToriSyuryo & "' ELSE 業者取扱終了日 END"		
		else
			'企業食材画面、FAX業者or未使用業者
			if cint(agintHaccyuKbn) > 2 then	
				agstrSql = agstrSql & _
						   ",業者取扱開始日 = CASE WHEN 登録日付 IS NULL THEN '" & agstrToriKaisi & "' ELSE 業者取扱開始日 END" & _
						   ",業者取扱終了日 = CASE WHEN 登録日付 IS NULL THEN '" & agstrToriSyuryo & "' ELSE 業者取扱終了日 END"
			else
				agstrSql = agstrSql & _
						   ",業者取扱開始日 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN '" & apstrGToriKaisi & "' ELSE 業者取扱開始日 END" & _
						   ",業者取扱終了日 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN '" & apstrGToriSyuryo & "' ELSE 業者取扱終了日 END"
			end if
		end if

		'add sta Rev 11.1.11 業者取扱開始日(終了日)
		'agstrSql = agstrSql & _
		'		   ",業者取扱開始日 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN '" & apstrGToriKaisi & "' ELSE 業者取扱開始日 END" & _
		'		   ",業者取扱終了日 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN '" & apstrGToriSyuryo & "' ELSE 業者取扱終了日 END"
		'add end Rev 11.1.11
	
	
		'一覧から遷移時は企業更新ﾌﾗｸﾞは１
		if cint(agintFlg) > DATA_UPD_NEW then		
			agstrSql = agstrSql & ",企業更新ﾌﾗｸﾞ = CASE WHEN M_企業仕入先.発注区分 > 2 THEN 0 ELSE 1 END " & _
					  ",企業食材名称 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN '" & agstrSyokuzaiNM & "' ELSE 企業食材名称 END" & _
					  ",企業食材ｶﾅ名称 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN '" & agstrSyokuzaiKana & "' ELSE 企業食材ｶﾅ名称 END" & _
   					  ",大分類CD = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN " & aglngDaibunruiCd & " ELSE 大分類CD END" & _
					  ",中分類CD = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN " & aglngChubunruiCd & " ELSE 中分類CD END"

		else
			agstrSql = agstrSql & _
					   ",企業更新ﾌﾗｸﾞ = " & _
					   " CASE WHEN " & _
					   " 業者本部旧売価 = " & aglngGHBaika & " AND" & _
					   " 業者本部新売価 = " & aglngGNewHBaika & " AND" & _
					   " 業者新単価開始日 = '" & right("0000" & agstrGKaishi,10) & "' AND" & _
					   " 業者店舗旧売価 = " & aglngGTBaika & " AND" & _
					   " 業者店舗新売価 = " & aglngGNewTBaika & " AND" & _
					   " 業者単価単位 = " & aglngGTTani & " AND" & _
					   " 業者発注入数 = " & aglngGHIrisu & " AND" & _
					   " 業者発注単位 = " & aglngGHTani & " AND" & _
					   " 業者消費税区分 = " & aglngGZeiKbn & " AND" & _
					   " 業者相場品区分 = " & agintGSoubahinKbn & " AND" & _
					   " 業者発注区分 = " & agintGhaccyukbn & " AND" & _
					   " 業者物流区分 = " & agintGbuturyuKbn & " AND" & _
					   " 企業食材名称 = " & _
					   " CASE WHEN 業者委任ﾌﾗｸﾞ = 1 THEN '" & agstrSyokuzaiNM & "'" & _
					   "      ELSE 企業食材名称 END AND " & _
					   " 企業食材ｶﾅ名称 = " & _
					   " CASE WHEN 業者委任ﾌﾗｸﾞ = 1 THEN '" & agstrSyokuzaiKana & "'" & _
					   "      ELSE 企業食材ｶﾅ名称 END AND " & _
					   " 大分類CD = " & _
					   " CASE WHEN 業者委任ﾌﾗｸﾞ = 1 THEN " & aglngDaibunruiCd & _
					   "      ELSE 大分類CD END AND " & _
					   " 中分類CD = " & _
					   " CASE WHEN 業者委任ﾌﾗｸﾞ = 1 THEN " & aglngChubunruiCd & _
					   "      ELSE 中分類CD END " & _
					   " THEN 0 ELSE 1 END " & _
					   ",企業食材名称 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN '" & agstrSyokuzaiNM & "' ELSE 企業食材名称 END" & _
					   ",企業食材ｶﾅ名称 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN '" & agstrSyokuzaiKana & "' ELSE 企業食材ｶﾅ名称 END" & _
					   ",大分類CD = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN " & aglngDaibunruiCd & " ELSE 大分類CD END" & _
					   ",中分類CD = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN " & aglngChubunruiCd & " ELSE 中分類CD END "
		end if

		agstrSql = agstrSql & ", 店舗旧単価適用区分 = " & aglngGTankaTekiyouKbn
		agstrSql = agstrSql & ", 店舗新単価適用区分 = " & aglngGShinTankaTekiyouKbn
		agstrSql = agstrSql & ", 業者店舗旧単価適用区分 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL "
		agstrSql = agstrSql & " THEN " & aglngGTankaTekiyouKbn &  " ELSE 業者店舗旧単価適用区分 END "
		agstrSql = agstrSql & ", 業者店舗新単価適用区分 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL "
		agstrSql = agstrSql & " THEN " & aglngGShinTankaTekiyouKbn & " ELSE 業者店舗新単価適用区分 END "
		agstrSql = agstrSql & ", 配送パターンCD = " & aglngHaisoPatternCd
		'add sta Rev10.11.11
		'If Cint(agintFlg) = DATA_UPD_OLD_ICHIRAN Then
		'	agstrSql = agstrSql & ",商品情報管理区分 = CASE WHEN M_仕入先.FDB使用区分 = 1 THEN 0 ELSE 1 END "
		'End If
		'add end Rev10.11.11
        '***Rev 14.6.17 変更
		if apintShohinInfoKanriDispFlg = "1" Then		
		    agstrSql = agstrSql & ", 商品情報管理区分 = " & agintShohinInfoKanriKbn
		end if
		'add sta Rev 11.1.11 企業食材CDがTextBoxのとき、業者食材ﾏｽﾀに入力した企業食材CDを更新
		If Cstr(Trim(Request("hidKShokuCdFlg"))) = "1" Then
			agstrSql = agstrSql & ",企業食材CD = '" & agstrSyokuzaiCd & "'"
		End If
		'add end Rev 11.1.11

		agstrSql = agstrSql & _
				   " FROM M_業者企業食材 INNER JOIN M_企業仕入先 ON " & _
				   " M_業者企業食材.業者CD = M_企業仕入先.仕入先CD AND " & _
				   " M_業者企業食材.企業CD = M_企業仕入先.企業CD "
		'add sta Rev10.11.11
		If Cint(agintFlg) = DATA_UPD_OLD_ICHIRAN Then
			agstrSql = agstrSql & " LEFT JOIN M_仕入先 ON M_業者企業食材.業者CD = M_仕入先.仕入先CD "
		End If
		'add end Rev10.11.11
		agstrSql = agstrSql & " WHERE 食材ID = " & Trim(aglngID)

			   
		'一覧から遷移時、変更なければ更新しない
		if cint(agintFlg) > DATA_UPD_NEW then		   
			agstrSql = agstrSql & " AND (本部旧売価 <> " & aglngGHBaika & " or"
			agstrSql = agstrSql & " 本部新売価 <> " & aglngGNewHBaika & " or"
			agstrSql = agstrSql & " 新単価開始日 <> '" & right("0000" & agstrGKaishi,10) & "' or"
			agstrSql = agstrSql & " 店舗旧売価 <> " & aglngGTBaika & " or"
			agstrSql = agstrSql & " 店舗新売価 <> " & aglngGNewTBaika & " or"
			agstrSql = agstrSql & " 単価単位 <> " & aglngGTTani & " or"
			agstrSql = agstrSql & " 発注入数 <> " & aglngGHIrisu & " or"
			agstrSql = agstrSql & " 発注単位 <> " & aglngGHTani & " or"
			agstrSql = agstrSql & " M_業者企業食材.消費税区分 <> " & aglngGZeiKbn & " or"
			agstrSql = agstrSql & " 相場品区分 <> " & agintGSoubahinKbn & " or" 
			agstrSql = agstrSql & " M_業者企業食材.発注区分 <> " & agintGhaccyukbn & " or"
			agstrSql = agstrSql & " 物流区分 <> " & agintGbuturyuKbn & " or"
			agstrSql = agstrSql & " 業者食材CD <> '" & aglngGSyokuzaiCD & "' or"
			agstrSql = agstrSql & " 企業食材名称 <> CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN '" & agstrSyokuzaiNM & "' ELSE 企業食材名称 END or "
			agstrSql = agstrSql & " 企業食材ｶﾅ名称 <> CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN '" & agstrSyokuzaiKana & "' ELSE 企業食材ｶﾅ名称 END or "
			agstrSql = agstrSql & " 規格 <> '" & agstrKikaku & "' or "
			agstrSql = agstrSql & " 規格ｶﾅ名称 <> '" & agstrKikakuKanaNm & "' or"
			agstrSql = agstrSql & " 業者食材名称 <> '" & agstrGGSyokuzaiNM & "' or"
			agstrSql = agstrSql & " 業者食材ｶﾅ名称 <> '" & agstrGsyokuzaiKNM & "' or"
			agstrSql = agstrSql & " 取扱開始日 <> '" & right("0000" & agstrToriKaisi,10) & "' or"
			agstrSql = agstrSql & " 取扱終了日 <> '" & right("0000" & agstrToriSyuryo,10) & "' or"
			'add sta Rev 11.1.11
			agstrSql = agstrSql & " 業者取扱開始日 <> '" & right("0000" & apstrGToriKaisi,10) & "' or"
			agstrSql = agstrSql & " 業者取扱終了日 <> '" & right("0000" & apstrGToriSyuryo,10) & "' or"
			'add end Rev 11.1.11
			agstrSql = agstrSql & " 店舗旧単価適用区分 <> " & aglngGTankaTekiyouKbn
			agstrSql = agstrSql & " OR 店舗新単価適用区分 <> " & aglngGShinTankaTekiyouKbn
			agstrSql = agstrSql & " OR 配送パターンCD <> " & aglngHaisoPatternCd & " OR "
			agstrSql = agstrSql & " 大分類CD <> CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN " & aglngDaibunruiCd & " ELSE 大分類CD END or "
			agstrSql = agstrSql & " 中分類CD <> CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN " & aglngChubunruiCd & " ELSE 中分類CD END"
			if apintShohinInfoKanriDispFlg = "1" Then		
		        agstrSql = agstrSql & " OR 商品情報管理区分 <> " & agintShohinInfoKanriKbn
		    end if
		    agstrSql = agstrSql & ")"
		end if

		objConn.execute(agstrSql)
	
		if err<>0 then 
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afUpdateData(syonin.asp)" & "【SQL】" & agstrSql, "Error","gmf430")
			'データベースクローズ
			call cfCloseDatabase
			call asDispHTML(SQL_NG)
			exit function
		end if

		'M_企業食材の更新
		select case cint(agintFlg)
		case DATA_INS_INS,DATA_INS_INS_ICHIRAN
			agstrSql = " INSERT INTO M_企業食材 (" & _
					   " 企業CD" & _
					   ",企業食材CD" & _
					   ",企業食材名称" & _
					   ",企業食材ｶﾅ名称" & _
					   ",半製品区分" & _
					   ",新仕入先開始日" & _
					   ",旧食材ID" & _
					   ",新食材ID" & _
					   ",大分類CD" & _
					   ",中分類CD" & _
					   ",配送部門CD" & _
					   ",調理単位CD" & _
					   ",調理倍率" & _
					   ",廃棄率" & _
					   ",仕入区分" & _
					   ",経費区分" & _
					   ",棚番CD" & _
					   ",本部在庫単位" & _
					   ",本部発注単位" & _
					   ",本部入数" & _
					   ",振替単価" & _
					   ",半製品原価" & _
					   ",配送区分" & _
					   ",新振替単価開始日" & _
					   ",振替単価適用区分" & _
					   ",新振替単価適用区分" & _
					   ",新振替単価" & _				   
					   ",商品区分"
			'if apintTokusyuFlg = 1 then
			if (apintTokusyuFlg = 1 or apintTokusyuFlg = 2) then
				agstrSql = agstrSql & _
						   ",自社管理項目"
			end if
	
			'add 2013/05/27
			if apintTokusyuFlg = 2 then
				agstrSql = agstrSql & _
						   ",ロス管理対象区分"
			end if
	
			agstrSql = agstrSql & _
					   ",ﾕｰｻﾞID" & _
					   ",更新日付)" 
					   
			agstrSql = agstrSql & " VALUES " & _
					   "(" & aglngKigyoCd & _
					   ",'" & agstrSyokuzaiCd & "'" & _
					   ",'" & agstrSyokuzaiNM & "'" & _
					   ",'" & agstrSyokuzaiKana & "'" & _
					   ",0" & _
					   ",'9999/99/99'" & _
					   "," & Trim(aglngID) & _
					   ",0" & _
					   "," & aglngDaibunruiCd & _
					   "," & aglngChubunruiCd & _
					   ",CASE WHEN " & aglngHaisoKbn & "=1 Then 0 Else " & aglngHaisobumonCd & " END" & _
					   "," & aglngTanniCd & _
					   "," & aglngBairitu & _
					   "," & aglngHaiki & _
					   "," & agintSiireKBN & _
					   "," & agintKeihiKBN & _
					   "," & aglngTanabanCd & _
					   "," & aglngZaiko & _
					   "," & aglngHattyu & _
					   "," & aglngHonbuIrisu & _
					   "," & aglngHurikae & _
					   ",0" & _
					   "," & aglngHaisoKbn & _
					   ",'" & agstrNewHurikaeDt & "'" & _
					   "," & aglngHurikaeKbn & _
					   "," & aglngNewHurikaeKbn & _
					   "," & aglngNewHurikae & _
					   ",'" & agstrPbNbKbn & "'"	
			'if apintTokusyuFlg = 1 then
			if (apintTokusyuFlg = 1 or apintTokusyuFlg = 2) then
				agstrSql = agstrSql & _
						   ",'" & agstrJisyakanri & "'"
			end if
	
			'add 2013/05/27
			if (apintTokusyuFlg = 2) then
				agstrSql = agstrSql & _
						   "," & apintLossKbn
			end if
	
				agstrSql = agstrSql & _
						   ",'" & agstrYuzaID & "'" & _
						   ",'" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "')"
		case else
	
		
			agstrSql = "select 企業CD, CASE WHEN 配送区分 = 1 THEN 99999 ELSE 配送部門CD END 配送部門CD, "
			agstrSql = agstrSql & "配送区分, ロス管理対象区分, 調理倍率, 廃棄率 "
			agstrSql = agstrSql & "from M_企業食材 where 企業CD = " & aglngKigyoCd & " and 企業食材CD = '" & agstrSyokuzaiCd & "'"
				
			objRS.Open agstrSql,objConn,3,3
			if not objRS.EOF then
		
				rsHaisoBumonCd = objRS("配送部門CD")
				rsHaisoKbn = objRS("配送区分")
				rsLosKanriKbn = objRS("ロス管理対象区分")
				rsChoriBairitsu = objRS("調理倍率")
				rsHaikiRitsu = objRS("廃棄率")		
		
			End If		
		
			xSysDate = cfSetdatetime()
			agstrSql = " UPDATE M_企業食材 SET " & _
					   " 企業食材名称 = '" & agstrSyokuzaiNM & "'" & _
					   ",企業食材ｶﾅ名称 = '" & agstrSyokuzaiKana & "'"

			agstrSql = agstrSql & _
					   ",大分類CD = " & aglngDaibunruiCd & _
					   ",中分類CD = " & aglngChubunruiCd & _
					   ",配送部門CD = CASE WHEN " & aglngHaisoKbn & "=1 Then 0 Else " & aglngHaisobumonCd & " END" & _
					   ",調理単位CD = " & aglngTanniCd & _
					   ",調理倍率 = " & aglngBairitu & _
					   ",廃棄率 = " & aglngHaiki & _
					   ",仕入区分 = " & agintSiireKBN & _
					   ",経費区分 = " & agintKeihiKBN & _
					   ",棚番CD = " & aglngTanabanCd & _
					   ",本部在庫単位 = " & aglngZaiko & _
					   ",本部発注単位 = " & aglngHattyu & _
					   ",本部入数 = " & aglngHonbuIrisu & _
					   ",振替単価 = " & aglngHurikae & _
					   ",配送区分 = " & aglngHaisoKbn & _
					   ",新振替単価開始日 = '" & agstrNewHurikaeDt & "'" & _
					   ",振替単価適用区分 = " & aglngHurikaeKbn & _
					   ",新振替単価適用区分 = " & aglngNewHurikaeKbn & _
					   ",新振替単価 = " & aglngNewHurikae & _
					   ",商品区分 ='" & agstrPbNbKbn & "'"
	
			'if apintTokusyuFlg = 1 then
			if (apintTokusyuFlg = 1 or apintTokusyuFlg = 2) then
				agstrSql = agstrSql & _
						   ",自社管理項目 = '" & agstrJisyakanri & "'"
			end if 

			'add 2013/05/27
			if (apintTokusyuFlg = 2) then
				agstrSql = agstrSql & _
						   ",ロス管理対象区分 = " & apintLossKbn
			end if 
				
				agstrSql = agstrSql & _
						   ",ﾕｰｻﾞID = '" & agstrYuzaID & "'" & _
						   ",更新日付 = '" & xSysDate & "'" & _
						   " WHERE 企業CD = " & aglngKigyoCd & " AND" & _
						   " 企業食材CD = '" & agstrSyokuzaiCd & "'"
		end select
	
		objConn.execute(agstrSql)
	
		if err<>0 then 
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afUpdateData(syonin.asp)" & "【SQL】" & agstrSql, "Error","gmf430")
			'データベースクローズ
			call cfCloseDatabase
			call asDispHTML(SQL_NG)
			exit function
		end if
		
		'条件によってｽﾄｱﾄﾞ追加
		If (Cint(agintFlg) <> DATA_INS_INS and Cint(agintFlg) <> DATA_INS_INS_ICHIRAN) Then
		
			xRecipeFlg = False

				
			'配送部門CDが変更された場合
			If (Clng(aglngHaisobumonCd) <> Clng(rsHaisoBumonCd)) Then
			    xRecipeFlg = True
			End If

			'配送区分が変更された場合
			If (Cint(aglngHaisoKbn) <> Cint(rsHaisoKbn)) Then
			    xRecipeFlg = True
			End If

			if apintTokusyuFlg = 2 then
				'ロス管理対象区分が変更された場合
				If (Cint(apintLossKbn) <> Cint(rsLosKanriKbn)) Then
				    xRecipeFlg = True
				End If			
			End If
			

			'調理倍率が変更された場合
			If (CCur(aglngBairitu) <> CCur(rsChoriBairitsu)) Then
			    xRecipeFlg = True
			End If

			'廃棄率が変更された場合
			If (CCur(aglngHaiki) <> CCur(rsHaikiRitsu)) Then
			    xRecipeFlg = True
			End If
				
			if (xRecipeFlg) then
			
				'ストアドプロシージャ「PM_レシピ関連食材設定変更」を呼び出し
				'=========================================================
					
				'オブジェクト生成
				Set xCmd = Server.CreateObject ("ADODB.Command")

				With xCmd
				    'ｺﾈｸﾄ
				    Set .ActiveConnection = objConn
				    'TimeOut時間の設定
				    .CommandTimeout = SQL_TIMEOUT
				    'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
				    .CommandType = 4
				    'ｽﾄｱﾄﾞ名設定
				    .CommandText = "PM_レシピ関連食材設定変更"

	                'ﾊﾟﾗﾒｰﾀ設定
	                .Parameters.Append .CreateParameter("R_value", 3, 4)                                    '実行結果
	                .Parameters.Append .CreateParameter("strSessionID", 200, 1, 20, session.SessionID)      'セッションID
	                .Parameters.Append .CreateParameter("numKigyoCd", 3, 1, , aglngKigyoCd)					'企業CD
	                .Parameters.Append .CreateParameter("numTenpoCd", 3, 1, , 0)                            '店舗CD(固定0)
	                .Parameters.Append .CreateParameter("strKigyoFoodCd", 200, 1, 13, agstrSyokuzaiCd)		'半製品企業食材CD
	                .Parameters.Append .CreateParameter("numHanseihinKubun", 3, 1, , 0)						'半製品区分(0:食材 1:半製品)
	                .Parameters.Append .CreateParameter("strMstChgDateTime", 200, 1, 19, xSysDate)			'マスタ変更日時(yyyy/mm/dd hh:nn:ss)
	                .Parameters.Append .CreateParameter("numChgKubun", 3, 1, , 0)                           '変更区分(固定0)

                    '実行
                    .Execute
    
                    'ｴﾗｰｺｰﾄﾞｾｯﾄ
                    If .Parameters("R_Value").Value = "" Then
                        xErrorCd = 99
                    Else
                        xErrorCd = .Parameters("R_Value").Value
                    End If
    
                    If xErrorCd <> 0 Then
                        'ロールバック
                        objConn.RollbackTrans
                        'ｵﾌﾞｼﾞｪｸﾄ解放
                        Set xCmd = Nothing
                        Call csOutputLogTxt(Err.Number, "afUpdateData(syonin.asp)" & Err.Description, "Error", "gmf430")
                        call asDispHTML(SQL_NG)
                        Call cfCloseDatabase    'データベース接続解除
                        Exit function
                    Else
                        'ｵﾌﾞｼﾞｪｸﾄ解放
                        Set xCmd = Nothing
                    End If

				End With
				'=========================================================
			end if				
				
						
		End If
		
	
		agstrSQL = "UPDATE M_業者企業食材 SET " & _
				   "企業更新ﾌﾗｸﾞ = CASE WHEN M_企業仕入先.発注区分 > 2 THEN 0 ELSE 1 END " & _
				   ",企業食材名称 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN '" & agstrSyokuzaiNM & "' ELSE 企業食材名称 END " & _
				   ",企業食材ｶﾅ名称 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN '" & agstrSyokuzaiKana & "' ELSE 企業食材ｶﾅ名称 END " & _
   				   ",大分類CD = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN " & aglngDaibunruiCd & " ELSE 大分類CD END " & _
				   ",中分類CD = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN " & aglngChubunruiCd & " ELSE 中分類CD END " & _
				   ",企業反映日付 = CASE WHEN M_企業仕入先.発注区分 > 2 OR 登録日付 IS NULL THEN '" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "' ELSE 企業反映日付 END "
		'add sta Rev10.11.11
		If Cint(agintFlg) = DATA_UPD_OLD_ICHIRAN Then
			agstrSQL = agstrSQL & _
				   ",商品情報管理区分 = CASE WHEN M_仕入先.FDB使用区分 = 1 THEN 0 ELSE 1 END "
		End If
		'add end Rev10.11.11
		agstrSQL = agstrSQL & _
				   "FROM M_業者企業食材 INNER JOIN M_企業仕入先 ON " & _
				   " M_業者企業食材.業者CD = M_企業仕入先.仕入先CD AND " & _
				   " M_業者企業食材.企業CD = M_企業仕入先.企業CD "
		'add sta Rev10.11.11
		If Cint(agintFlg) = DATA_UPD_OLD_ICHIRAN Then
			agstrSQL = agstrSQL & _
				   " LEFT JOIN M_仕入先 ON M_業者企業食材.業者CD = M_仕入先.仕入先CD "
		End If
		'add end Rev10.11.11
		agstrSQL = agstrSQL & _
				   "WHERE M_業者企業食材.企業CD = " & aglngKigyoCd & " " & _
				   "AND 企業食材CD = '" & agstrSyokuzaiCd & "'" & _
				   "AND (企業食材名称 <> '" & agstrSyokuzaiNM & "' " & _
				   "or 企業食材ｶﾅ名称 <> '" & agstrSyokuzaiKana & "' " & _
				   "or 大分類CD <> " & aglngDaibunruiCd & " " & _
				   "or 中分類CD <> " & aglngChubunruiCd & ") " & _
				   "AND 企業反映日付 <> '' " & _
				   "AND (企業反映日付 >= 修正日付 " & _
				   "or (企業反映日付 >= 登録日付 and 修正日付 = ''))"
				   
				   
		objConn.execute(agstrSql)
	
		if err<>0 then 
			call csOutputLogTxt(err.number, "afUpdateData(syonin.asp)" & "【SQL】" & agstrSql, "Error","gmf430")
			'データベースクローズ
			call cfCloseDatabase
			call asDispHTML(SQL_NG)
			exit function
		end if
				   
				   

	'一覧削除
	else
		agstrSQL = "select 企業CD from M_食材地区単価 " & _
				   " WHERE 企業CD = " & aglngKigyoCd & " AND" & _
				   " 企業食材CD = '" & agstrSyokuzaiCd & "'" & _
				   " UNION " & _
				   " select 企業CD from M_食材店舗単価 " & _
				   " WHERE 企業CD = " & aglngKigyoCd & " AND" & _
				   " 企業食材CD = '" & agstrSyokuzaiCd & "'"
		Select Case cfMkArraySearchData(agstrSQL,xTemp,xTempArr,false)
		case SQL_SUCCESS
		'データ無し処理
			objConn.CommitTrans
			call asDispHTML(SQL_SUCCESS)
			exit function
		case SQL_NG
		'エラー
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afUpdateData(syonin.asp)" & "【SQL】" & agstrSql, "Error","gmf430")
			call asDispHTML(SQL_NG)
			exit function
		end select

		agstrSQL = "delete from M_企業食材 where 企業CD = " & aglngKigyoCd & " AND 企業食材CD = '" & agstrSyokuzaiCd & "'"

		objConn.execute(agstrSql)
	
		if err<>0 then 
			call csOutputLogTxt(err.number, "afUpdateData(syonin.asp)" & "【SQL】" & agstrSql, "Error","gmf430")
			'データベースクローズ
			call cfCloseDatabase
			call asDispHTML(SQL_NG)
			exit function
		end if


		'ストアドプロシージャ「PM_レシピ関連食材設定変更」を呼び出し
		'=========================================================
					
		'オブジェクト生成
		Set xCmd = Server.CreateObject ("ADODB.Command")

		With xCmd
		    'ｺﾈｸﾄ
		    Set .ActiveConnection = objConn
		    'TimeOut時間の設定
		    .CommandTimeout = SQL_TIMEOUT
		    'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		    .CommandType = 4
		    'ｽﾄｱﾄﾞ名設定
		    .CommandText = "PM_レシピ関連食材設定変更"

	        'ﾊﾟﾗﾒｰﾀ設定
	        .Parameters.Append .CreateParameter("R_value", 3, 4)                                    '実行結果
	        .Parameters.Append .CreateParameter("strSessionID", 200, 1, 20, session.SessionID)      'セッションID
	        .Parameters.Append .CreateParameter("numKigyoCd", 3, 1, , aglngKigyoCd)					'企業CD
	        .Parameters.Append .CreateParameter("numTenpoCd", 3, 1, , 0)                            '店舗CD(固定0)
	        .Parameters.Append .CreateParameter("strKigyoFoodCd", 200, 1, 13, agstrSyokuzaiCd)		'半製品企業食材CD
	        .Parameters.Append .CreateParameter("numHanseihinKubun", 3, 1, , 0)						'半製品区分(0:食材 1:半製品)
	        .Parameters.Append .CreateParameter("strMstChgDateTime", 200, 1, 19, cfSetdatetime())	'マスタ変更日時(yyyy/mm/dd hh:nn:ss)
	        .Parameters.Append .CreateParameter("numChgKubun", 3, 1, , 0)                           '変更区分(固定0)

            '実行
            .Execute
    
            'ｴﾗｰｺｰﾄﾞｾｯﾄ
            If .Parameters("R_Value").Value = "" Then
                xErrorCd = 99
            Else
                xErrorCd = .Parameters("R_Value").Value
            End If
    
            If xErrorCd <> 0 Then
                'ロールバック
                objConn.RollbackTrans
                'ｵﾌﾞｼﾞｪｸﾄ解放
                Set xCmd = Nothing
                Call csOutputLogTxt(Err.Number, "afUpdateData(syonin.asp)" & Err.Description, "Error", "gmf430")
                call asDispHTML(SQL_NG)
                Call cfCloseDatabase    'データベース接続解除
                Exit function
            Else
                'ｵﾌﾞｼﾞｪｸﾄ解放
                Set xCmd = Nothing
            End If

		End With
	end if
	


	
	agstrSQL = " DELETE FROM M_使用食材選択 WHERE 企業CD=" & aglngKigyoCd & " AND 企業食材CD = '" & agstrSyokuzaiCd & "'"
	objConn.execute(agstrSql)
	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afUpdateData(syonin.asp)" & "【SQL】" & agstrSql, "Error","gmf430")
		call asDispHTML(SQL_NG)
		exit function
	end if
	
	if agintSyokuKbn<>"1" then
		agstrSQL = " INSERT INTO M_使用食材選択 (企業CD,KeyCD,区分,企業食材CD,ﾕｰｻﾞID,更新日付)" & _
		           " SELECT 企業CD,業態CD,0,'" & agstrSyokuzaiCd & "','" & agstrYuzaID & "'" & _
		           ",'" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'" & _
		           " FROM M_業態 " & _
		           " WHERE 企業CD=" & aglngKigyoCd 
		if Request("selGyotaiSyokuzai")<>"" then
			agstrSQL = agstrSQL & " AND 業態CD Not In (" & Request("selGyotaiSyokuzai") & ")"
		end if
		objConn.execute(agstrSql)
		if err<>0 then 
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afUpdateData(syonin.asp)" & "【SQL】" & agstrSql, "Error","gmf430")
			call asDispHTML(SQL_NG)
			exit function
		end if  
	end if
	
	if agintSyokuKbn<>"0" then
		agstrSQL = " INSERT INTO M_使用食材選択 (企業CD,KeyCD,区分,企業食材CD,ﾕｰｻﾞID,更新日付)" & _
		           " SELECT 企業CD,店舗CD,1,'" & agstrSyokuzaiCd & "','" & agstrYuzaID & "'" & _
		           ",'" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'" & _
		           " FROM M_店舗 " & _
		           " WHERE 企業CD=" & aglngKigyoCd 
		if Request("selTenpoSyokuzai")<>"" then
		    agstrSQL = agstrSQL & " AND 店舗CD Not In (" & Request("selTenpoSyokuzai") & ")"
		end if
		objConn.execute(agstrSql)
		if err<>0 then 
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afUpdateData(syonin.asp)" & "【SQL】" & agstrSql, "Error","gmf430")
			call asDispHTML(SQL_NG)
			exit function
		end if  
	end if	
	objConn.CommitTrans

	'データベースクローズ
	call cfCloseDatabase
	call asDispHTML(agintFlg)			   
	
			   		   
End function
%>

<%
Function cfSetSpaceDate(ByVal apstrString)
'************************************************************************
'*  関数名　　: function cfSetSpaceDate()
'*  機能概要　: <TD>にNULLを表示するとき、見た目が悪いので全角スペースに変換する。
'*  　　　　　: 日付が'9999/99/99'のときにも全角スペースに変換する。
'*  引数　　　: ByVal apstrString 比較文字列
'*  戻り値　　: 文字列
'*  備考　　　:
'*  更新履歴　: 2001/05/16 Ver 001 版数を001とする  by 林田
'************************************************************************
	if isnull(apstrString) or apstrString="" or apstrString="9999/99/99" then
		cfSetSpaceDate = "　"
	else
		cfSetSpaceDate = apstrString
	end if
End function

%>

<%
Private sub asHaisouHTML()
'************************************************************************
'*  関数名　　: asHaisouHTML() 
'*  機能概要　: 更新モードによって表示を変える
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/03 Ver 001 版数を001とする  by 林田
'*  更新履歴　: 2005/02/16 Ver 5.2.16 項目追加  by 元野
'************************************************************************
Dim xIdx 
Dim xCheckd(2)
	
%>

<script Language="JavaScript">
<!--

//------------------//
//	②本部情報		//
//------------------//

var agstrHTML_Haiso;

	agstrHTML_Haiso="<table WIDTH='650px' ALIGN='center' BORDER='1' CELLSPACING='1' CELLPADDING='2' bordercolor='<% = MASTER_TABLE_BORDERCOLOR %>' bordercolordark='<% = MASTER_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = MASTER_TABLE_BORDERCOLORLIGHT %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<tr height='26px'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td bgcolor='<% = MASTER_TABLE_TITLE %>' align='center' COLSPAN='3'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<font color='white'>本部発注情報</font>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "</td></tr>";
	//在庫単位
	agstrHTML_Haiso=agstrHTML_Haiso+ "<tr height='26px'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='20%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<font color='white'>在庫単位</font></td>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='80%' noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan='2'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<select size='1' name='selZaiko' style='HEIGHT: 22px; WIDTH: 160px'>";
<%	for agintIndx = 0 to ubound(agstrTaniData,2) 
		if (cint(aglngZaiko) = cint(agstrTaniData(0,agintIndx))) then %>
			agstrHTML_Haiso=agstrHTML_Haiso+ "<option value=<% = agstrTaniData(0,agintIndx) %> selected><% = agstrTaniData(1,agintIndx) %></option>";
<%		else %>
			agstrHTML_Haiso=agstrHTML_Haiso+ "<option value=<% = agstrTaniData(0,agintIndx) %>><% = agstrTaniData(1,agintIndx) %></option>";
<%		end if 
	next %>
	agstrHTML_Haiso=agstrHTML_Haiso+ "</select></td>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "</tr>";
	//発注単位
	agstrHTML_Haiso=agstrHTML_Haiso+ "<tr height='26px'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='20%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<font color='white'>発注単位</font></td>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='80%' noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan='2'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<select size='1' name='selHattyu' style='HEIGHT: 22px; WIDTH: 160px'>";
<%	for agintIndx = 0 to ubound(agstrTaniData,2) 
		if (cint(aglngHattyu) = cint(agstrTaniData(0,agintIndx))) then %>
			agstrHTML_Haiso=agstrHTML_Haiso+ "<option value=<% = agstrTaniData(0,agintIndx) %> selected><% = agstrTaniData(1,agintIndx) %></option>";
<%		else %>
			agstrHTML_Haiso=agstrHTML_Haiso+ "<option value=<% = agstrTaniData(0,agintIndx) %>><% = agstrTaniData(1,agintIndx) %></option>";
<%		end if 
	 next %>
	agstrHTML_Haiso=agstrHTML_Haiso+ "</select></td>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "</tr>";
	//入数
	agstrHTML_Haiso=agstrHTML_Haiso+ "<tr height='26px'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='20%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<font color='white'>入数</font></td>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='80%' noWrap bgcolor='<% = MASTER_TABLE_FIELD %>' colspan='2'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input name='txtIrisu' style='text-align:right' maxlength='10' size='12' onfocus='this.select();' value='<%=Formatnumber(cfSetDefaultClear(aglngHonbuIrisu,1),3,-1)%>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'></td></tr>";
<%'∞∞∞ 項目追加 05/02/17 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	//新振替単価開始日
	agstrHTML_Haiso=agstrHTML_Haiso+ "<tr height='26px'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='20%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<font color='white'>新振替単価開始日</font></td>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='80%' nowrap bgcolor='<% = MASTER_TABLE_FIELD %>' align='left' colspan='2'>";
<%	if agstrNewHurikaeDt = "9999/99/99" or isNull(agstrNewHurikaeDt) or agstrNewHurikaeDt="" then
		agstrNewHurikaeDtY = ""
		agstrNewHurikaeDtM = 99
		agstrNewHurikaeDtD = 99
	end if %>
	agstrHTML_Haiso=agstrHTML_Haiso+ "<!--年セット-->";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input type='text' maxlength='4' name='NewHurikaeDtY' style='width:45px; text-align:right;' onfocus='this.select();'";
	agstrHTML_Haiso=agstrHTML_Haiso+ "value='<%=cstr(agstrNewHurikaeDtY)%>' onblur='ajFuriInner()'>年";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<!--月セット-->";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<select size='1' name='NewHurikaeDtM' style='HEIGHT:22px;WIDTH:40px' onchange='ajFuriInner()'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<OPTION value='99'></OPTION>";
<%	for agintIndx = 1 to 12 
		if cint(agintIndx) = cint(agstrNewHurikaeDtM) then %>
			agstrHTML_Haiso=agstrHTML_Haiso+ "<option selected value='<%=Right("0" & agintIndx,2)%>'><%=agintIndx%></option>";
<%		else %>
			agstrHTML_Haiso=agstrHTML_Haiso+ "<option value='<%=Right("0" & agintIndx,2)%>'><%=agintIndx%></option>";
<%		end if 
	next %>
	agstrHTML_Haiso=agstrHTML_Haiso+ "</select>月";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<!--日セット-->";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<select size='1' name='NewHurikaeDtD' style='HEIGHT:22px;WIDTH:40px' onchange='ajFuriInner()'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<OPTION value='99'></OPTION>";
<%	for agintIndx = 1 to 31
		if cint(agintIndx) = cint(agstrNewHurikaeDtD) then %>
			agstrHTML_Haiso=agstrHTML_Haiso+ "<option selected value='<%=Right("0" & agintIndx,2)%>'><%=agintIndx%></option>";
<%		else %>
			agstrHTML_Haiso=agstrHTML_Haiso+ "<option value='<%=Right("0" & agintIndx,2)%>'><%=agintIndx%></option>";
<%		end if 
	next %>
	agstrHTML_Haiso=agstrHTML_Haiso+ "</select>日</td></tr>";
<%'∞∞∞ 項目追加 05/02/17 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	//振替単価
	agstrHTML_Haiso=agstrHTML_Haiso+ "<tr height='26px'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='20%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<font color='white'><div id='divFurikae'></div></font></td>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='40%' noWrap bgcolor='<% = MASTER_TABLE_FIELD %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input name='txtHurikae' style='text-align:right' maxlength='10' size='12' onfocus='this.select();' value='<%=Formatnumber(cfSetZero(aglngHurikae),2,-1)%>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "</td>";
<%'∞∞∞ 項目追加 05/02/17 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	//振替単価適用区分
<%	erase xCheckd
	if aglngHurikaeKbn="" or isNull(aglngHurikaeKbn) then
		xCheckd(2)="checked"
	else	
		xCheckd(aglngHurikaeKbn)="checked"
	end if	%>
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='40%' noWrap bgcolor='<% = MASTER_TABLE_FIELD %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input type='radio' name='rdotanka' value='0' <%=xCheckd(0)%> onclick='asChangeFurikae(0,0);'>UP率(%)";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input type='radio' name='rdotanka' value='1' <%=xCheckd(1)%> onclick='asChangeFurikae(1,0);'>UP金額";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input type='radio' name='rdotanka' value='2' <%=xCheckd(2)%> onclick='asChangeFurikae(2,0);'>固定金額</td></tr>";
	//新振替単価
	agstrHTML_Haiso=agstrHTML_Haiso+ "<tr height='26px'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='20%' bgcolor='<% = MASTER_TABLE_TITLE %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<font color='white'><div id='divNewFurikae'></div></font></td>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='40%' noWrap bgcolor='<% = MASTER_TABLE_FIELD %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input name='txtNewHurikae' style='text-align:right' maxlength='10' size='12' onfocus='this.select();' value='<%=Formatnumber(cfSetZero(aglngNewHurikae),2,-1)%>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<Label id='NewHurikae'>";	
<%	if agstrNewHurikaeDt = "9999/99/99" or isNull(agstrNewHurikaeDt) or agstrNewHurikaeDt="" then
	else %>
		agstrHTML_Haiso=agstrHTML_Haiso+ "<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'>";
<%	end if %>
	agstrHTML_Haiso=agstrHTML_Haiso+ "</Label></td>";
	//新振替単価適用区分
<%	erase xCheckd
	if aglngNewHurikaeKbn="" or isNull(aglngNewHurikaeKbn) then
		xCheckd(2)="checked"
	else	
		xCheckd(aglngNewHurikaeKbn)="checked"
	end if	%>
	agstrHTML_Haiso=agstrHTML_Haiso+ "<td width='40%' noWrap bgcolor='<% = MASTER_TABLE_FIELD %>'>";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input type='radio' name='rdoNewtanka' value='0' <%=xCheckd(0)%> onclick='asChangeFurikae(0,1);'>UP率(%)";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input type='radio' name='rdoNewtanka' value='1' <%=xCheckd(1)%> onclick='asChangeFurikae(1,1);'>UP金額";
	agstrHTML_Haiso=agstrHTML_Haiso+ "<input type='radio' name='rdoNewtanka' value='2' <%=xCheckd(2)%> onclick='asChangeFurikae(2,1);'>固定金額</td>";
	
	agstrHTML_Haiso=agstrHTML_Haiso+ "</tr></table><br>";
<%'∞∞∞ 項目追加 05/02/17 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	
function ajFuriInner()
{
	if (frmKakunin.NewHurikaeDtY.value!=""||frmKakunin.NewHurikaeDtM.value!="99"||frmKakunin.NewHurikaeDtD.value!="99"){
		NewHurikae.innerHTML="<img src='../../common/images/necessary.gif' WIDTH=41 HEIGHT=17>"}
	else{
		NewHurikae.innerHTML=""}
		
}
	
// 本部発注情報の振替選択ラジオボタンクリック時ハンドラ
function asChangeFurikae(apintSel,apintDiv)
{
	var apStr=""

	if(apintSel == 0){
		apStr = apStr + "UP率(%)";
	}
	else if(apintSel == 1){
		apStr = apStr + "UP金額";
	}

	// 振替か？新振替か？
	if(apintDiv == 0){
		divFurikae.innerText = "振替単価" + apStr;
	}
	else
	{
		divNewFurikae.innerText = "新振替単価" + apStr;
	}

}

// 売価情報のラジオボタンクリック時ハンドラ
function asChangeBaikaKbn(apintSel,apintDiv)
{
	var apStr=""

	if(apintSel == 0){
		apStr = apStr + "UP率";
	}
	else if(apintSel == 1){
		apStr = apStr + "UP金額";
	}

	// 売価か新売価か?
	if(apintDiv == 0){
		divBaika.innerText = "店舗売価" + apStr;
		document.frmKakunin.hidGTankaTekiyouKbn.value = apintSel;

		asCalcTenpoBaika(document.frmKakunin.txtGHTanka.value,
						document.frmKakunin.txtGTTanka.value,
						apintDiv, apintSel);
	}
	else{
		divShinBaika.innerText = "店舗新売価" + apStr;
		document.frmKakunin.hidGShinTankaTekiyouKbn.value = apintSel;

		asCalcTenpoBaika(document.frmKakunin.txtGNewHTanka.value,
						document.frmKakunin.txtGNewTTanka.value,
						apintDiv, apintSel);
	}
}

// 配送パターンセレクトボックスonChangeイベントハンドラ
function asChangeSelHaisoPattern()
{
	document.frmKakunin.hidHaisoPatternCd.value = document.frmKakunin.selHaisoPattern.value;
	document.frmKakunin.hidHaisoPatternNm.value =
		document.frmKakunin.selHaisoPattern[document.frmKakunin.selHaisoPattern.selectedIndex].text;
}

//業者店舗売価が未入力の際、業者本部売価を設定
function asDataMove1()
{
	// 単価適用区分が固定金額であるときのみ
	if (frmKakunin.txtGTTanka.value == 0 && frmKakunin.hidGTankaTekiyouKbn.value == 2){
		frmKakunin.txtGTTanka.value = frmKakunin.txtGHTanka.value;
	}
}
//業務店舗新売価が未入力の際、業務本部新売価を設定
function asDataMove2()
{
	// 新単価適用区分が固定金額であるときのみ
	if (frmKakunin.txtGNewTTanka.value == 0 && frmKakunin.hidGShinTankaTekiyouKbn.value == 2){
		frmKakunin.txtGNewTTanka.value = frmKakunin.txtGNewHTanka.value;
	}
}

//-->

</script>
<%

end sub
%>

<%
Function afGetHaisoPatternData()
'************************************************************************
'*  関数名　　: Function afGetHaisoPatternData() 
'*  機能概要　: 配送パターンデータ取得
'*  引数　　　: 無し
'*  戻り値　　: true: 正常, false: 異常
'*  備考　　　:
'*  更新履歴　: 2005/07/28 Rev5.7.28 新規作成 by 安倍
'************************************************************************
	Dim xSql

	afGetHaisoPatternData = false

	' データ取得クエリを作成
	xSql = "SELECT 配送パターンCD, 配送パターン名称 "
	xSql = xSql & " FROM M_仕入先配送パターン "
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & " AND 仕入先CD = " & aglngGyosyaCd 
'' upd-sta 2005/09/16 by H.Abe
	xSql = xSql & " UNION (SELECT 0, '基本配送' FROM M_企業仕入先) "
''	xSql = xSql & " UNION (SELECT 0, '基本配送' FROM M_仕入先配送パターン) "
'' upd-end 2005/09/16 by H.Abe
	xSql = xSql & " ORDER BY 配送パターンCD ASC " 

	' 検索データを取得
	agintHaisoPatternResult = cfMkArraySearchData(xSql, aglngHaisoPatternCnt, agstrHaisoPatternTbl, true)

	Select Case agintHaisoPatternResult
		Case SQL_DATA_NONE, SQL_DATA_DEL
			' データ無し時
			call csOutputLogTxt(err.number, "afGetHaisoPatternData(syonin.asp)DATA_NONE:" & "【SQL】" & xSql, "Error","gmf430")
'' upd-sta 2005/09/16 by H.Abe
			Call asDispHTML(SQL_DATA_NONE)
''			Call asDisplayMsg(SQL_DATA_NONE)
'' upd-end 2005/09/16 by H.Abe
			Exit Function
		Case SQL_NG
			' DBエラー時
			call csOutputLogTxt(err.number, "afGetHaisoPatternData(syonin.asp)" & "【SQL】" & xSql, "Error","gmf430")
'' upd-sta 2005/09/16 by H.Abe
			Call asDispHTML(SQL_NG)
''			Call asDisplayMsg(SQL_NG)
'' upd-end 2005/09/16 by H.Abe
			Exit Function
	End Select

	afGetHaisoPatternData = true
End Function

%>

<% 
Sub asGetShohinInfoBtnFlg()
'************************************************************************
'*  関数名　　: Sub asGetShohinInfoBtnFlg()
'*  機能概要　: 商品情報登録/表示ボタンフラグ値取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2009/10/30 Rev9.10.30 新規作成 by hashimoto
'*  更新履歴　: 2012/04/13 Rev 12.4.13 商品情報取得部にASPIT使用期間を考慮 by 酒匂 
'*            : Rev 14.6.17 項目『商品情報管理区分』メンテナンスを可能とする by 森川
'************************************************************************
	Dim xSql
	Dim xCount
	Dim xKigyoArr()
	Dim xTempArr()
	Dim xFDBShohinKanrenKigyoArr()
	Dim xFDBShohinKanrenArr()
	Dim xFDBShohinKanrenCount
	
	agblShohinInfoDispBtnFlg = false
	
	'データベース接続
	if cfConnectDatabase = false then
		call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(syonin.asp)" & err.Description, "Error","gmf430")
		exit Sub
	else
		'M_企業修正を取得
		xSql = "SELECT 食の安心情報サービス使用区分"
		xSql = xSql & " FROM M_企業修正 "
		xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
					
		agblnResultFlg = cfMkArraySearchData(xSql,xCount,xKigyoArr,false)
	
		select case  agblnResultFlg
		case SQL_DATA_NONE,SQL_DATA_DEL
			call asDispHTML(SQL_DATA_NONE)
			call csOutputLogTxt(err.number & err.Description, "asGetShohinInfoBtnFlg(syonin.asp)DATA_NONE:" & xSql, "Error","gmf430")
			exit Sub
		case SQL_NG
			call asDispHTML(SQL_NG)
			call csOutputLogTxt(err.number & err.Description, "asGetShohinInfoBtnFlg(syonin.asp)" & xSql, "Error","gmf430")
			exit Sub
		end select
	
		' 商品情報登録ボタンフラグ設定
		if xKigyoArr(0,0) = "1" then
			agblShohinInfoEntryBtnFlg = true
		else
			agblShohinInfoEntryBtnFlg = false
		end if
		
		'商品情報管理区分表示フラグ設定(商品情報登録ボタンと同じ判断)
		if (agblShohinInfoEntryBtnFlg) then
		    apintShohinInfoKanriDispFlg = "1"
		else
		    apintShohinInfoKanriDispFlg = "0"
		end if

		'M_FDB商品関連_企業を取得
		xSql = "SELECT メーカーコード,"
		xSql = xSql & " メーカープライベートコード,"
		xSql = xSql & " 共通商品コード,"
		xSql = xSql & " ITFコード,"
		xSql = xSql & " FDBFLG"
		xSql = xSql & ", TBLFLG"	'2010/11/15 add by doi		
		xSql = xSql & " FROM M_FDB商品関連_企業 "
		xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & " AND 業者CD = " & aglngGyosyaCd
		xSql = xSql & " AND 業者食材CD = '" & aglngGSyokuzaiCD & "'"
				
		agblnResultFlg = cfMkArraySearchData(xSql,xCount,xFDBShohinKanrenKigyoArr,false)
	
		select case  agblnResultFlg
		case SQL_DATA_DEL
			call asDispHTML(SQL_DATA_NONE)
			call csOutputLogTxt(err.number, "asGetShohinInfoBtnFlg(syonin.asp):DATA_NONE" & xSql, "Error","gmf430")
			exit Sub
		case SQL_NG
			call asDispHTML(SQL_NG)
			call csOutputLogTxt(err.number, "asGetShohinInfoBtnFlg(syonin.asp)" & "【SQL】" & xSql, "Error","gmf430")
			exit Sub
		end select
	
		' 遷移先用表示フラグ設定
		if xCount = 0 then
			agintNextDispEntryFlg = 0			' 遷移先用表示フラグ
			aglngEntryGyosyaCd = 0				' 業者CD(登録ボタン用)
			agstrEntryMekaCd = ""				' メーカーコード(登録ボタン用)
			agstrEntryMekaPrivateCd = ""		' メーカープライベートコード(登録ボタン用)
			agstrEntryKyotuShohinCd = ""		' 共通商品コード(登録ボタン用)
			agstrEntryITFCd = ""				' ITFコード(登録ボタン用)
			agstrEntryFDBFlg = 0				' FDBFLG(登録ボタン用)	
		else
			if xFDBShohinKanrenKigyoArr(5,0) = "0" then		'2010/11/15 add by doi
				'商品情報詳細
				agblShohinInfoDispBtnFlg = true
				aglngDispGyosyaCd = aglngGyosyaCd						' 業者CD(表示ボタン用)
				agstrDispMekaCd = xFDBShohinKanrenKigyoArr(0,0)				' メーカーコード(表示ボタン用)
				agstrDispMekaPrivateCd = xFDBShohinKanrenKigyoArr(1,0)		' メーカープライベートコード(表示ボタン用)
				agstrDispKyotuShohinCd = xFDBShohinKanrenKigyoArr(2,0)		' 共通商品コード(表示ボタン用)
				agstrDispITFCd = xFDBShohinKanrenKigyoArr(3,0)				' ITFコード(表示ボタン用)
				agstrDispFDBFlg = xFDBShohinKanrenKigyoArr(4,0)				' FDBFLG(表示ボタン用)
				apintFlgSecretHin = 0
				apintFlgSecretKak = 0
				'apintFlgSecretHin = CInt(xFDBShohinKanrenArr(5,0))		' 品質非公開ﾌﾗｸﾞ
				'apintFlgSecretKak = CInt(xFDBShohinKanrenArr(6,0))		' 価格非公開ﾌﾗｸﾞ

				'商品情報登録
				agintNextDispEntryFlg = 0			' 遷移先用表示フラグ
				aglngEntryGyosyaCd = 0				' 業者CD(登録ボタン用)
				agstrEntryMekaCd = ""				' メーカーコード(登録ボタン用)
				agstrEntryMekaPrivateCd = ""		' メーカープライベートコード(登録ボタン用)
				agstrEntryKyotuShohinCd = ""		' 共通商品コード(登録ボタン用)
				agstrEntryITFCd = ""				' ITFコード(登録ボタン用)
				agstrEntryFDBFlg = 0				' FDBFLG(登録ボタン用)	

			else
				agintNextDispEntryFlg = 1									' 遷移<A HREF="file://C:\Documents and Settings\8187\Application Data\Microsoft\Internet Explorer\Quick Launch\デスクトップの表示 へのショートカット (2).lnk">file://C:\Documents and Settings\8187\Application Data\Microsoft\Internet Explorer\Quick Launch\デスクトップの表示 へのショートカット (2).lnk</A>先用表示フラグ
				aglngEntryGyosyaCd = 0										' 業者CD(登録ボタン用)
				agstrEntryMekaCd = xFDBShohinKanrenKigyoArr(0,0)			' メーカーコード(登録ボタン用)		
				agstrEntryMekaPrivateCd = xFDBShohinKanrenKigyoArr(1,0)		' メーカープライベートコード(登録ボタン用)
				agstrEntryKyotuShohinCd = xFDBShohinKanrenKigyoArr(2,0)		' 共通商品コード(登録ボタン用)
				agstrEntryITFCd = xFDBShohinKanrenKigyoArr(3,0)				' ITFコード(登録ボタン用)
				agstrEntryFDBFlg = xFDBShohinKanrenKigyoArr(4,0)			' FDBFLG(登録ボタン用)	
			end if
		end if


		'M_FDB商品関連を取得(ASPIT使用期間を考慮 Rev 12.4.13)
		xSql = ""
		xSql = xSql & "SELECT M_FDB商品関連.メーカーコード"
		xSql = xSql & "     , M_FDB商品関連.メーカープライベートコード"
		xSql = xSql & "     , M_FDB商品関連.共通商品コード"
		xSql = xSql & "     , M_FDB商品関連.ITFコード"
		xSql = xSql & "     , M_FDB商品関連.FDBFLG"
		xSql = xSql & "     , M_FDB公開商品.品質非公開ﾌﾗｸﾞ"
		xSql = xSql & "     , M_FDB公開商品.価格非公開ﾌﾗｸﾞ"
		xSql = xSql & "  FROM M_FDB公開商品"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT M_FDB商品関連.*"
		xSql = xSql & "          FROM M_FDB商品関連"
		xSql = xSql & "         WHERE EXISTS"
		xSql = xSql & "               (SELECT *"
		xSql = xSql & "                  FROM M_FDB商品関連 WK_TBL WITH(NOLOCK)"
		xSql = xSql & "                 WHERE M_FDB商品関連.業者CD     = WK_TBL.業者CD"
		xSql = xSql & "                   AND M_FDB商品関連.業者食材CD = WK_TBL.業者食材CD"
		xSql = xSql & "                   AND (   WK_TBL.企業CD = " & aglngKigyoCd
		xSql = xSql & "                        OR WK_TBL.企業CD = 0"
		xSql = xSql & "                       )"
		xSql = xSql & "                HAVING M_FDB商品関連.企業CD = MAX(WK_TBL.企業CD)"
		xSql = xSql & "               )"
		xSql = xSql & "           AND M_FDB商品関連.業者CD = " & aglngGyosyaCd 
		xSql = xSql & "           AND M_FDB商品関連.業者食材CD = '" & aglngGSyokuzaiCD & "'"
		xSql = xSql & "       ) M_FDB商品関連"
		xSql = xSql & "    ON M_FDB公開商品.業者CD = CASE WHEN M_FDB商品関連.FDBFLG = 1 THEN 0 ELSE M_FDB商品関連.業者CD END"
		xSql = xSql & "   AND M_FDB公開商品.メーカーコード = M_FDB商品関連.メーカーコード"
		xSql = xSql & "   AND M_FDB公開商品.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード"
		xSql = xSql & "   AND M_FDB公開商品.共通商品コード = M_FDB商品関連.共通商品コード"
		xSql = xSql & " LEFT JOIN M_FDBASPIT使用期間  "
		xSql = xSql & "    ON M_FDB公開商品.業者CD = M_FDBASPIT使用期間.業者CD"
		xSql = xSql & "   AND M_FDB公開商品.メーカーコード = M_FDBASPIT使用期間.メーカーコード"
		xSql = xSql & "   AND M_FDB公開商品.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
		xSql = xSql & "   AND M_FDB公開商品.共通商品コード = M_FDBASPIT使用期間.共通商品コード"
		xSql = xSql & " WHERE (M_FDB公開商品.企業CD = 0"
		xSql = xSql & "         OR M_FDB公開商品.企業CD = " & aglngKigyoCd & ")"
		xSql = xSql & "   AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用開始日, '') = ''"
		xSql = xSql & "         THEN '0000/00/00'"
		xSql = xSql & "         ELSE M_FDBASPIT使用期間.ASPIT使用開始日"
		xSql = xSql & "       END <= '" & Format(now(),"yyyy/mm/dd") & "'"
		xSql = xSql & "   AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用終了日, '') = ''"
		xSql = xSql & "         THEN '9999/99/99'"
		xSql = xSql & "         ELSE M_FDBASPIT使用期間.ASPIT使用終了日"
		xSql = xSql & "       END >= '" & Format(DateAdd("yyyy",-1,now()),"yyyy/mm/dd") & "'"		
			
		agblnResultFlg = cfMkArraySearchData(xSql, xFDBShohinKanrenCount, xFDBShohinKanrenArr, False)
		Select Case  agblnResultFlg
			Case SQL_DATA_DEL
				Call asDispHTML(SQL_DATA_NONE)
				Exit Sub
			Case SQL_NG
				Call csOutputLogTxt(err.number, "SQLｴﾗｰ(syonin.asp)" & "【SQL】" & xSql, "Error","gmf430")
				Call asDispHTML(SQL_NG)
				Exit Sub
		End Select
	
		' 商品情報表示ボタンフラグ設定
		if xKigyoArr(0,0) = "1" and xFDBShohinKanrenCount <> 0 and agintNextDispEntryFlg<>1 then
			agblShohinInfoDispBtnFlg = true
			aglngDispGyosyaCd = aglngGyosyaCd						' 業者CD(表示ボタン用)
			agstrDispMekaCd = xFDBShohinKanrenArr(0,0)				' メーカーコード(表示ボタン用)
			agstrDispMekaPrivateCd = xFDBShohinKanrenArr(1,0)		' メーカープライベートコード(表示ボタン用)
			agstrDispKyotuShohinCd = xFDBShohinKanrenArr(2,0)		' 共通商品コード(表示ボタン用)
			agstrDispITFCd = xFDBShohinKanrenArr(3,0)				' ITFコード(表示ボタン用)
			agstrDispFDBFlg = xFDBShohinKanrenArr(4,0)				' FDBFLG(表示ボタン用)
			apintFlgSecretHin = CInt(xFDBShohinKanrenArr(5,0))		' 品質非公開ﾌﾗｸﾞ
			apintFlgSecretKak = CInt(xFDBShohinKanrenArr(6,0))		' 価格非公開ﾌﾗｸﾞ
		end if
	'データベース接続解除
	Call cfCloseDatabase
	end if
	
End Sub
%>

<%
Function afGetHKihonDate()
'************************************************************************
'*  関数名		: Function afGetHKihonDate()
'*  機能概要	: 発注基本データ取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*　更新履歴　　: 2013/02/05 Rev 13.2.5  項目『自社管理項目』追加 by 渡邉
'************************************************************************
	Dim xSql
	Dim xCount
	Dim xKigyoArr()
	
	afGetHKihonDate = False
	
	'データベース接続
	if cfConnectDatabase = false then
		call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(syonin.asp)" & err.Description, "Error","gmf430")
		exit Function
	else
	
		'M_発注基本
		xSql = ""
		xSql = xSql & "SELECT ISNULL(食材特殊フォーマット使用フラグ,0)"
		xSql = xSql & "  FROM M_発注基本"
		xSql = xSql & " WHERE 企業CD=" & SESSION("WK_ComCD")
	
		'SQL実行
		agblnResultFlg = cfMkArraySearchData(xSql,xCount,xKigyoArr,false)

		select case  agblnResultFlg
		case SQL_DATA_NONE
			apintTokusyuFlg = 0
		case SQL_NG
			call asDispHTML(SQL_NG)
			call csOutputLogTxt(err.number & err.Description, "afGetHKihonDate(syonin.asp)" & xSql, "Error","gmf430")
			exit Function
		Case SQL_SUCCESS
			apintTokusyuFlg = Cint(xKigyoArr(0,0))
		end select
	
		'データベース接続解除
		Call cfCloseDatabase
	end if
		
	'正常終了
	afGetHKihonDate = True
	
End Function
%>
