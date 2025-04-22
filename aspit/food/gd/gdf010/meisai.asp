<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/aspitinfo.asp"-->
<!--#INCLUDE FILE="../gdf010/meisai_vbsfunction.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%= GD_StyleSheet %>">
</head>

<%
'************************************************************************
'*  ファイル名　　: meisai.asp
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/12/16 Ver 001 版数を001とする  by Motono
'*  更新履歴　　　: 2005/10/24 Ver 002 改善要望対応  by toho大森
'*  更新履歴　　　: 2007/04/26 Rev 7.4.26 引落先銀行設定機能追加 by 安倍
'*  更新履歴　　　: 2009/04/21 Rev 9.4.21 メーカー請求、複合請求対応 by 片平
'*  更新履歴　　　: 2009/06/02 Rev 9.6.2  メーカー請求、複合請求対応 by 片平
'*  更新履歴　　　: 2009/12/03 Rev 9.12.3 項目【現、新　商品固定金額】追加 by Seike
'*　更新履歴　　　: 2010/11/02 Rev 10.11.2 ﾕｰｻﾞｰ項目変更申請対応　by 神田
'*　更新履歴　　　: 2011/5/19 Rev 11.5.19 WEB確定通知項目、押しらせ自動登録処理の追加　by T.Yamamura
'*　更新履歴　　　: 2011/09/13 Rev 11.9.13 企業時、営業担当者項目の追加　by 酒匂
'*　更新履歴      : Rev 12.6.18 システム項目名追加 by 田坂
'*                : Rev 15.2.28 ﾒｰｶｰの場合、請求集計仕入先 に同じｺｰﾄﾞを選択出来る様修正 by tamura
'*              　: Rev 15.7.22 請求業務改善対応 by 藤本
'*              　: Rev 24.12.11 V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'*              　: Rev 25.02.02 V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 廣瀬
'************************************************************************
Const NAME_MAXLENGTH = "50"

	Dim aglngKigyoKbn			'企業区分
	Dim aglngKigyoCd			'企業CD
	Dim agstrKigyoNm			'企業名称
	Dim aglngKeiyakuF			'契約開始日
		Dim aglngKeiyakuFY			'契約開始日(年)
		Dim aglngKeiyakuFM			'契約開始日(月)
		Dim aglngKeiyakuFD			'契約開始日(日)
	Dim aglngKeiyakuT			'契約終了日
		Dim aglngKeiyakuTY			'契約終了日(年)
		Dim aglngKeiyakuTM			'契約終了日(月)
		Dim aglngKeiyakuTD			'契約終了日(日)
	Dim agstrPostNo				'郵便番号
	Dim agstrSyamei				'社名
	Dim agstrAddress1Nm			'住所１
	Dim agstrAddress2Nm			'住所２
	Dim agstrBusyo				'部署
	Dim agstrDaihyoNm			'代表者名
	Dim agstrYakusyoku			'役職(敬称)
	Dim agstrGenKaKbn			'現課金区分(企業,0:一律 取引先,1:固定 2:基本 3:行数 4:FAX)
	Dim aglngGHonbuKin			'現本部金額
	Dim aglngGTenpoKin			'現店舗金額
	Dim aglngGTenpoSu			'現店舗数
	Dim aglngGKakinKin			'現課金金額
	Dim aglngGRyoritu			'現料率
	Dim aglngGHatyuTanka		'現発注行課金単価
	Dim aglngGFaxTanka			'現FAX枚数課金単価
'2009/04/21:ADD-start by katahira
'▼Rev 9.12.3	add▼
	Dim aglngGShoKoteiKin		'現商品固定金額
'▲by Seike		end▲
	Dim aglngGShosuTanka		'現商品数課金単価
	Dim aglngGShoKagenKin		'現商品下限金額
	Dim aglngGShoJogenKin		'現商品上限金額	
    Dim agblnGShoNewRyokin              '現新料金体系
    Dim aglngGShoJishaKoteiKingaku      '現自社管理食材数固定金額
    Dim aglngGShoJishaKakinTanka        '現自社管理食材数課金単価
    Dim aglngGShoJishaJogenKingaku      '現自社管理食材数上限金額
    Dim aglngGShoKanrenKoteiKingaku     '現関連付け商品数固定金額
    Dim aglngGShoKanrenKakinTanka       '現関連付け商品数課金単価
    Dim aglngGShoKanrenJogenKingaku     '現関連付け商品数上限金額
    Dim agblnNShoNewRyokin              '新新料金体系
    Dim aglngNShoJishaKoteiKingaku      '新自社管理食材数固定金額
    Dim aglngNShoJishaKakinTanka        '新自社管理食材数課金単価
    Dim aglngNShoJishaJogenKingaku      '新自社管理食材数上限金額
    Dim aglngNShoKanrenKoteiKingaku     '新関連付け商品数固定金額
    Dim aglngNShoKanrenKakinTanka       '新関連付け商品数課金単価
    Dim aglngNShoKanrenJogenKingaku     '新関連付け商品数上限金額

'2009/04/21:ADD-end by katahira
	Dim aglngGKagenKin			'現下限金額
	Dim aglngGJogenKin			'現上限金額
	Dim aglngGSeiKagenKin		'現請求下限額：追加
	Dim aglngGKoteiKin			'現固定金額
	Dim aglngGKihonKin			'現基本金額
	
	Dim aglngNewKakinF			'新課金開始日
		Dim aglngNewKakinFY			'新課金開始日(年)
		Dim aglngNewKakinFM			'新課金開始日(月)
		Dim aglngNewKakinFD			'新課金開始日(日)
	Dim agstrNewKaKbn			'新課金区分(企業,0:一律 取引先,1:固定 2:基本 3:行数 4:FAX)
	Dim aglngNHonbuKin			'新本部金額
	Dim aglngNTenpoKin			'新店舗金額
	Dim aglngNTenpoSu			'新店舗数
	Dim aglngNKakinKin			'新課金金額
	Dim aglngNRyoritu			'新料率
	Dim aglngNHatyuTanka		'新発注行課金単価
	Dim aglngNFaxTanka			'新FAX枚数課金単価
'2009/04/21:ADD-start by katahira
'▼Rev 9.12.3	add▼
	Dim aglngNShoKoteiKin		'現商品固定金額
'▲by Seike		end▲
	Dim aglngNShosuTanka		'新商品数課金単価
	Dim aglngNShoKagenKin		'新商品下限金額
	Dim aglngNShoJogenKin		'新商品上限金額		
'2009/04/21:ADD-end by katahira
	Dim aglngNKagenKin			'新下限金額
	Dim aglngNJogenKin			'新上限金額
	Dim aglngNSeiKagenKin		'新請求下限額：追加
	Dim aglngNKoteiKin			'新固定金額
	Dim aglngNKihonKin			'新基本金額
	Dim agstrTyoseiNm1			'調整項目名1
	Dim agstrTyoseiKin1			'調整金額1
	Dim agstrTyoseiNm2			'調整項目名2
	Dim agstrTyoseiKin2			'調整金額2
	Dim agstrSystem(10)			'明細システム名(1～10)：追加
	Dim agstrTanka(10)			'明細単価(1～10)：追加
	Dim agstrTenpo(10)			'明細店舗(1～10)：追加
	Dim agstrKingaku(10)		'明細金額(1～10)：追加
	Dim agstrMeisaiFlg			'明細出力フラグ：追加
	Dim agstrJyoiKigyo			'上位企業コード：追加
'' add-sta 2006/01/19 by Abe
	Dim agstrJyoiTenpo			'上位店舗/営業所ｺｰﾄﾞ
'' add-end 2006/01/19 by Abe

	Dim aglngKanyuKin			'加入金
	Dim agstrStopKbn			'停止区分(0:稼動 1:停止)
	Dim agstrStopDt				'停止日付
		Dim agstrStopDtY			'停止日付(年)
		Dim agstrStopDtM			'停止日付(月)
		Dim agstrStopDtD			'停止日付(日)
	Dim agstrBikou				'備考
	Dim agstrSeiYoteigetu		'請求予定月：追加
	Dim agstrSeiYoteibi			'請求予定日：追加
	Dim agstrSeikyukbn			'請求期間区分：追加
	Dim agstrSeikyugetu			'請求開始月：追加
	Dim agstrJidou				'自動引落区分：追加
'' add-sta 2007/04/26
	Dim aglngGinkouCd			' 取引銀行CD
	Dim aglngGinkouShitenCd		' 取引銀行支店CD
	Dim aglngYokinSyubetu		' 預金種別
	Dim aglngKouzaBangou		' 口座番号
	Dim agstrKouzaMei			' 口座名
'' add-end 2007/04/26
'add sta Rev 10.11.2
	Dim apintWebHakkou			'WEB発行
	Dim apintYusenJunni			'優先順位
'add end Rev 10.11.2
	Dim apintWebClFixNotif	    'WEB請求確定通知
	Dim apstrWebClFixMailadd 	'WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ

	Dim agintPhase				'フェイズ
	
	Dim aglngCnt				'カウンタ
	Dim aglngUserCd				'ユーザID

	Dim xTable
	Dim xJotaiKbn
	
	Dim xDefKotei				'固定金額
	Dim xDefRitsu				'基本料率
	Dim xDefMeisai				'明細請求単価
	Dim xDefFax					'FAX請求単価
'2009/04/21:ADD-start by katahira
	Dim xDefShohin				'商品請求単価
'2009/04/21:ADD-end by katahira
	Dim apResultSyukeiKigyo		'集計企業検索結果
	Dim apSyukeiKigyoCnt		'集計企業検索件数
	Dim apstrSyukeiKigyoTbl()	'集計企業検索格納配列
'' add-sta 2006/01/19 by Abe
	Dim apResultSyukeiTenpo		'集計店舗/営業所検索結果
	Dim apSyukeiTenpoCnt		'集計店舗/営業所検索結果件
	Dim apstrSyukeiTenpoTbl()	'集計店舗/営業所格納配列
'' add-end 2006/01/19 by Abe
'' add-sta 2007/04/26
	Dim apstrGinkouTbl()		' 銀行配列
	Dim aplngGinkouCnt
	Dim aplngGinkouResult
	Dim apstrGinkouShitenTbl()	' 支店配列
	Dim aplngGinkouShitenCnt
	Dim aplngGinkouShitenResult
'' add-end 2007/04/26

'' add-sta 2011/09/13
	Dim apstrEigyoTantoTbl()		' 営業担当者配列
	Dim aplngEigyoTantoCnt
	Dim aplngEigyoTantoResult
	Dim aglngEigyoTantoCd
'' add-end 2011/09/13

'add sta Rev 10.11.2
'***** 申請情報変数 *****
	Dim apintShinseiFlg		'申請FLG(0:申請無し / 1:本部申請有り)
	Dim apintShinseiTenpoFlg'申請店舗FLG(0:店舗に対して申請無し / 1:店舗に対して申請有り)
	Dim apintShinKigyoKbn	'企業区分
	Dim aplngShinKigyoCd	'企業CD
	Dim aplngShinTenpoCd	'店舗CD
	Dim apstrShinYubinNo	'郵便番号
	Dim apstrShinShamei		'社名
	Dim apstrShinJusho1		'住所1
	Dim apstrShinJusho2		'住所2
	Dim apstrShinBusho		'部署
	Dim apstrShinDaihyo		'代表者名
	Dim apstrShinYakushoku	'役職
	Dim apintShinHikiKbn	'自動引落区分
	Dim apstrShinShiharai	'支払い方法
	Dim apintShinGinkouCd	'引落銀行CD
	Dim apstrShinGinkouNm	'引落銀行名
	Dim apintShinShitenCd	'引落銀行支店CD
	Dim apstrShinShitenNm	'引落銀行支店名
	Dim apintShinYokinCd	'預金種別
	Dim apstrShinYokinNm	'預金種別名
	Dim apstrShinKouzaNo	'口座番号
	Dim apstrShinKouzaNm	'口座名
	Dim apintShinWeb		'WEB発行
	Dim apstrShinWebNm		'WEB発行名
	Dim apstrShinseiDate	'申請日付
'add end Rev 10.11.2
	Dim apintShinWebClFixNotif	  'WEB請求確定通知
	Dim apstrShinWebClFixMailadd  'WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ
	
	call cfFormatNumber
	call asMain	'メイン
	
sub asMain()
	
	if not cfSessionChk then exit sub			'セッションチェック
	
	'ﾌｨｰﾙﾄﾞ項目セット
	aglngKigyoCd = Request("txtKigyoCd")	'企業CD
	aglngUserCd = Session("LogonID")		'ユーザID						
	agintPhase = Request("hidPhase")		'フェイズ設定				
		
	select Case agintPhase
	Case P_CON_PHASE_MEISAI_HYOJI
	'明細表示
		call asGetMeisai
	Case P_CON_PHASE_UPD_CANCEL
	'更新キャンセル時表示
		call asMeisaiHTML
	Case P_CON_PHASE_SHINSEI_HANEI
	'請求申請反映更新
		Call asGetMeisai
	Case P_CON_PHASE_UPD_COMPLETE
	'データ更新終了
		call asKoushinHTML
    Case P_CON_PHASE_SEIKYU_MODULE_ADD
    '請求モジュール追加ﾕｰｻﾞ更新時
        If Not afModuleAddMain() Then
            Call asDisplayMsg(P_CON_MSG_CODE_ERR)
        Else
            Call asDisplayMsg(P_CON_MSG_CODE_UPDATE_COMPLETE_SEIKYU)
        End If
	End select
End sub
%>

<%
Sub asHTML_HEADDER()
'************************************************************************
'*  関数名　　: asHTML_HEADDER
'*  版数　　　: 001
'*  機能概要　: HTML文(ﾍｯﾀﾞｰ部)作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/12/16 Ver 001 版数を001とする  by Motono
'*  更新履歴　: 2005/10/24 Ver 002 改善要望対応  by toho大森
'*  更新履歴　: 2009/04/21 Rev 9.4.21 メーカー請求、複合請求対応 by 片平
'*           : Rev 24.12.11 V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'************************************************************************

%>

<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajStopDisable()
{
	if(frmKakunin.selStopKbn.value=="0"){
		frmKakunin.txtStopDtY.disabled=true;
		frmKakunin.txtStopDtM.disabled=true;
		frmKakunin.txtStopDtD.disabled=true;
		frmKakunin.txtStopDtY.value="";
		frmKakunin.txtStopDtM.value=0;
		frmKakunin.txtStopDtD.value=0;
	}else{
		frmKakunin.txtStopDtY.disabled=false;
		frmKakunin.txtStopDtM.disabled=false;
		frmKakunin.txtStopDtD.disabled=false;
	}
	
}

function ajDisable(xStrNm)
{
//2009/04/21:ADD-start by katahira
	//ﾒｰｶｰ
	if (frmKakunin.hidJotaiKbn.value==6){

	if (xStrNm==0){	
		switch (frmKakunin.selGenKaKbn.value){
		case "1":
			frmKakunin.txtGKoteiKin.disabled=false;
			frmKakunin.txtGShosuTanka.disabled=true;
			frmKakunin.txtGShosuTanka.value=0;
			if(frmKakunin.txtGKoteiKin.value==0){
				frmKakunin.txtGKoteiKin.value="<%=FormatNumber(xDefKotei,0)%>";
			}
			frmKakunin.txtGKoteiKin.focus();
			break;
//		case "2":
//			frmKakunin.txtGKoteiKin.disabled=true;
//			frmKakunin.txtGRyoritu.disabled=false;
//			frmKakunin.txtGHatyuTanka.disabled=true;
//			frmKakunin.txtGFaxTanka.disabled=true;
//			frmKakunin.txtGShosuTanka.disabled=true;			
//			frmKakunin.txtGKoteiKin.value=0;
//			frmKakunin.txtGHatyuTanka.value=0;
//			frmKakunin.txtGFaxTanka.value=0;
//			frmKakunin.txtGShosuTanka.value=0;			
//			if(frmKakunin.txtGRyoritu.value==0){
//				frmKakunin.txtGRyoritu.value="<%=FormatNumber(xDefRitsu,2)%>";
//			}
//			frmKakunin.txtGRyoritu.focus();
//			break;
//		case "3":
//			frmKakunin.txtGKoteiKin.disabled=true;
//			frmKakunin.txtGRyoritu.disabled=true;
//			frmKakunin.txtGHatyuTanka.disabled=false;
//			frmKakunin.txtGFaxTanka.disabled=true;
//			frmKakunin.txtGShosuTanka.disabled=true;			
//			frmKakunin.txtGKoteiKin.value=0;
//			frmKakunin.txtGRyoritu.value="0.00";
//			frmKakunin.txtGFaxTanka.value=0;
//			frmKakunin.txtGShosuTanka.value=0;			
//			if(frmKakunin.txtGHatyuTanka.value==0){
//				frmKakunin.txtGHatyuTanka.value="<%=FormatNumber(xDefMeisai,0)%>";
//			}
//			frmKakunin.txtGHatyuTanka.focus();
//			break;
//		case "4":
//			frmKakunin.txtGKoteiKin.disabled=true;
//			frmKakunin.txtGRyoritu.disabled=true;
//			frmKakunin.txtGHatyuTanka.disabled=true;
//			frmKakunin.txtGFaxTanka.disabled=false;
//			frmKakunin.txtGShosuTanka.disabled=true;
//			frmKakunin.txtGKoteiKin.value=0;
//			frmKakunin.txtGRyoritu.value="0.00";
//			frmKakunin.txtGHatyuTanka.value=0;
//			if(frmKakunin.txtGFaxTanka.value==0){
//				frmKakunin.txtGFaxTanka.value="<%=FormatNumber(xDefFax,0)%>";
//			}
//			frmKakunin.txtGShosuTanka.value=0;
//			frmKakunin.txtGFaxTanka.focus();
//			break;			
		case "5":
			frmKakunin.txtGKoteiKin.disabled=true;
			frmKakunin.txtGShosuTanka.disabled=false;			
			frmKakunin.txtGKoteiKin.value=0;			
			if(frmKakunin.txtGShosuTanka.value==0){
				frmKakunin.txtGShosuTanka.value="<%=FormatNumber(xDefShohin,0)%>";
			}		
			frmKakunin.txtGShosuTanka.focus();	
			break;			
		case "6":
			frmKakunin.txtGKoteiKin.disabled=false;
			frmKakunin.txtGShosuTanka.disabled=false;			
			if(frmKakunin.txtGKoteiKin.value==0){
				frmKakunin.txtGKoteiKin.value="<%=FormatNumber(xDefKotei,0)%>";
			}		
			if(frmKakunin.txtGShosuTanka.value==0){
				frmKakunin.txtGShosuTanka.value="<%=FormatNumber(xDefShohin,0)%>";
			}		
			frmKakunin.txtGKoteiKin.focus();
			break;									
				
		default:
			frmKakunin.txtGKoteiKin.disabled=true;
			frmKakunin.txtGShosuTanka.disabled=false;
			frmKakunin.txtGKoteiKin.value=0;
			frmKakunin.txtGShosuTanka.value=0;
			frmKakunin.txtGShosuTanka.focus();
			break;
		}		
	}else{
		switch (frmKakunin.selNewKaKbn.value){
		case "1":
			frmKakunin.txtNKoteiKin.disabled=false;
			frmKakunin.txtNShosuTanka.disabled=true;
			frmKakunin.txtNShosuTanka.value=0;
			if(frmKakunin.txtNKoteiKin.value==0){
				frmKakunin.txtNKoteiKin.value="<%=FormatNumber(xDefKotei,0)%>";
			}
			frmKakunin.txtNKoteiKin.focus();
			break;
//		case "2":
//			frmKakunin.txtNKoteiKin.disabled=true;
//			frmKakunin.txtNRyoritu.disabled=false;
//			frmKakunin.txtNHatyuTanka.disabled=true;
//			frmKakunin.txtNFaxTanka.disabled=true;
//			frmKakunin.txtNShosuTanka.disabled=true;			
//			frmKakunin.txtNKoteiKin.value=0;
//			frmKakunin.txtNHatyuTanka.value=0;
//			frmKakunin.txtNFaxTanka.value=0;
//			frmKakunin.txtNShosuTanka.value=0;			
//			if(frmKakunin.txtNRyoritu.value==0){
//				frmKakunin.txtNRyoritu.value="<%=FormatNumber(xDefRitsu,2)%>";
//			}
//			frmKakunin.txtNRyoritu.focus();
//			break;
//		case "3":
//			frmKakunin.txtNKoteiKin.disabled=true;
//			frmKakunin.txtNRyoritu.disabled=true;
//			frmKakunin.txtNHatyuTanka.disabled=false;
//			frmKakunin.txtNFaxTanka.disabled=true;
//			frmKakunin.txtNShosuTanka.disabled=true;			
//			frmKakunin.txtNKoteiKin.value=0;
//			frmKakunin.txtNRyoritu.value="0.00";
//			frmKakunin.txtNFaxTanka.value=0;
//			frmKakunin.txtNShosuTanka.value=0;			
//			if(frmKakunin.txtNHatyuTanka.value==0){
//				frmKakunin.txtNHatyuTanka.value="<%=FormatNumber(xDefMeisai,0)%>";
//			}
//			frmKakunin.txtNHatyuTanka.focus();
//			break;
//		case "4":
//			frmKakunin.txtNKoteiKin.disabled=true;
//			frmKakunin.txtNRyoritu.disabled=true;
//			frmKakunin.txtNHatyuTanka.disabled=true;
//			frmKakunin.txtNFaxTanka.disabled=false;
//			frmKakunin.txtNShosuTanka.disabled=true;			
//			frmKakunin.txtNKoteiKin.value=0;
//			frmKakunin.txtNRyoritu.value="0.00";
//			frmKakunin.txtNHatyuTanka.value=0;
//			if(frmKakunin.txtNFaxTanka.value==0){
//				frmKakunin.txtNFaxTanka.value="<%=FormatNumber(xDefFax,0)%>";
//			}
//			frmKakunin.txtNShosuTanka.value=0;			
//			frmKakunin.txtNFaxTanka.focus();
//			break;	
		case "5":
			frmKakunin.txtNKoteiKin.disabled=true;
			frmKakunin.txtNShosuTanka.disabled=false;			
			frmKakunin.txtNKoteiKin.value=0;			
			if(frmKakunin.txtNShosuTanka.value==0){
				frmKakunin.txtNShosuTanka.value="<%=FormatNumber(xDefShohin,0)%>";
			}			
			frmKakunin.txtNShosuTanka.focus();
			break;	
		case "6":
			frmKakunin.txtNKoteiKin.disabled=false;
			frmKakunin.txtNShosuTanka.disabled=false;			
			if(frmKakunin.txtNKoteiKin.value==0){
				frmKakunin.txtNKoteiKin.value="<%=FormatNumber(xDefKotei,0)%>";
			}	
			if(frmKakunin.txtNShosuTanka.value==0){
				frmKakunin.txtNShosuTanka.value="<%=FormatNumber(xDefShohin,0)%>";
			}			
			frmKakunin.txtNKoteiKin.focus();
			break;								
			
		default:
			frmKakunin.txtNKoteiKin.disabled=true;
			frmKakunin.txtNShosuTanka.disabled=false;
			frmKakunin.txtNKoteiKin.value=0;
			frmKakunin.txtNShosuTanka.value=0;		
			frmKakunin.txtNShosuTanka.focus();
			break;
		}		
	}


	//ﾒｰｶｰ以外
	}else{

//2009/04/21:ADD-start by katahira
	if (xStrNm==0){	
		switch (frmKakunin.selGenKaKbn.value){
		case "1":
			frmKakunin.txtGKoteiKin.disabled=false;
			frmKakunin.txtGRyoritu.disabled=true;
			frmKakunin.txtGHatyuTanka.disabled=true;
			frmKakunin.txtGFaxTanka.disabled=true;
//2009/04/21:ADD-start by katahira
			frmKakunin.txtGShosuTanka.disabled=true;
//2009/04/21:ADD-end by katahira
			//'▼Rev 9.12.3	add▼
			frmKakunin.txtGShoKoteiKin.disabled=true;
			//'▲by Seike	end▲
			frmKakunin.txtGRyoritu.value="0.00";
			frmKakunin.txtGHatyuTanka.value=0;
			frmKakunin.txtGFaxTanka.value=0;
			if(frmKakunin.txtGKoteiKin.value==0){
				frmKakunin.txtGKoteiKin.value="<%=FormatNumber(xDefKotei,0)%>";
			}
			frmKakunin.txtGKoteiKin.focus();
			break;
		case "2":
			frmKakunin.txtGKoteiKin.disabled=true;
			frmKakunin.txtGRyoritu.disabled=false;
			frmKakunin.txtGHatyuTanka.disabled=true;
			frmKakunin.txtGFaxTanka.disabled=true;
//2009/04/21:ADD-start by katahira
			frmKakunin.txtGShosuTanka.disabled=true;
//2009/04/21:ADD-end by katahira		
			//'▼Rev 9.12.3	add▼
			frmKakunin.txtGShoKoteiKin.disabled=true;
			//'▲by Seike	end▲
			frmKakunin.txtGKoteiKin.value=0;
			frmKakunin.txtGHatyuTanka.value=0;
			frmKakunin.txtGFaxTanka.value=0;
			if(frmKakunin.txtGRyoritu.value==0){
				frmKakunin.txtGRyoritu.value="<%=FormatNumber(xDefRitsu,2)%>";
			}
			frmKakunin.txtGRyoritu.focus();
			break;
		case "3":
			frmKakunin.txtGKoteiKin.disabled=true;
			frmKakunin.txtGRyoritu.disabled=true;
			frmKakunin.txtGHatyuTanka.disabled=false;
			frmKakunin.txtGFaxTanka.disabled=true;
//2009/04/21:ADD-start by katahira
			frmKakunin.txtGShosuTanka.disabled=true;
//2009/04/21:ADD-end by katahira			
			//'▼Rev 9.12.3	add▼
			frmKakunin.txtGShoKoteiKin.disabled=true;
			//'▲by Seike	end▲
			frmKakunin.txtGKoteiKin.value=0;
			frmKakunin.txtGRyoritu.value="0.00";
			frmKakunin.txtGFaxTanka.value=0;
			if(frmKakunin.txtGHatyuTanka.value==0){
				frmKakunin.txtGHatyuTanka.value="<%=FormatNumber(xDefMeisai,0)%>";
			}
			frmKakunin.txtGHatyuTanka.focus();
			break;
//2009/04/21:UPD-start by katahira
		case "4":
			frmKakunin.txtGKoteiKin.disabled=true;
			frmKakunin.txtGRyoritu.disabled=true;
			frmKakunin.txtGHatyuTanka.disabled=true;
			frmKakunin.txtGFaxTanka.disabled=false;
			frmKakunin.txtGShosuTanka.disabled=true;			
			//'▼Rev 9.12.3	add▼
			frmKakunin.txtGShoKoteiKin.disabled=true;
			//'▲by Seike	end▲
			frmKakunin.txtGKoteiKin.value=0;
			frmKakunin.txtGRyoritu.value="0.00";
			frmKakunin.txtGHatyuTanka.value=0;
			if(frmKakunin.txtGFaxTanka.value==0){
				frmKakunin.txtGFaxTanka.value="<%=FormatNumber(xDefFax,0)%>";
			}
			frmKakunin.txtGFaxTanka.focus();
			break;			
		case "5":
			frmKakunin.txtGKoteiKin.disabled=true;
			frmKakunin.txtGRyoritu.disabled=true;
			frmKakunin.txtGHatyuTanka.disabled=true;
			frmKakunin.txtGFaxTanka.disabled=true;
			frmKakunin.txtGShosuTanka.disabled=false;			
			//'▼Rev 9.12.3	add▼
			frmKakunin.txtGShoKoteiKin.disabled=false;
			//'▲by Seike	end▲
			frmKakunin.txtGKoteiKin.value=0;
			frmKakunin.txtGRyoritu.value="0.00";
			frmKakunin.txtGHatyuTanka.value=0;
			frmKakunin.txtGFaxTanka.value=0;			
			if(frmKakunin.txtGShosuTanka.value==0){
				frmKakunin.txtGShosuTanka.value="<%=FormatNumber(xDefShohin,0)%>";
			}		
			//'▼Rev 9.12.3	add▼
			//frmKakunin.txtGShoKoteiKin.value=0;
			//'▼Rev 9.12.3	upd▼
			frmKakunin.txtGShoKoteiKin.focus();	
			//'▲▲by Seike	end▲▲
			break;			
		case "6":
			frmKakunin.txtGKoteiKin.disabled=false;
			frmKakunin.txtGRyoritu.disabled=false;
			frmKakunin.txtGHatyuTanka.disabled=false;
			frmKakunin.txtGFaxTanka.disabled=false;
			frmKakunin.txtGShosuTanka.disabled=false;			
			//'▼Rev 9.12.3	add▼
			frmKakunin.txtGShoKoteiKin.disabled=false;
			//'▲by Seike	end▲
			if(frmKakunin.txtGKoteiKin.value==0){
				frmKakunin.txtGKoteiKin.value="<%=FormatNumber(xDefKotei,0)%>";
			}
			if(frmKakunin.txtGRyoritu.value==0){
				frmKakunin.txtGRyoritu.value="<%=FormatNumber(xDefRitsu,2)%>";
			}
			if(frmKakunin.txtGHatyuTanka.value==0){
				frmKakunin.txtGHatyuTanka.value="<%=FormatNumber(xDefMeisai,0)%>";
			}
			if(frmKakunin.txtGFaxTanka.value==0){
				frmKakunin.txtGFaxTanka.value="<%=FormatNumber(xDefFax,0)%>";
			}		
			if(frmKakunin.txtGShosuTanka.value==0){
				frmKakunin.txtGShosuTanka.value="<%=FormatNumber(xDefShohin,0)%>";
			}		
			//'▼Rev 9.12.3	add▼
			//frmKakunin.txtGShoKoteiKin.value=0;
			//'▲by Seike	end▲
			frmKakunin.txtGKoteiKin.focus();
			break;									
//2009/04/21:UPD-end by katahira				
		default:
			frmKakunin.txtGKoteiKin.disabled=true;
			frmKakunin.txtGRyoritu.disabled=true;
			frmKakunin.txtGHatyuTanka.disabled=true;
			frmKakunin.txtGFaxTanka.disabled=false;
//2009/04/21:ADD-start by katahira
			frmKakunin.txtGShosuTanka.disabled=false;
//2009/04/21:ADD-end by katahira			
			//'▼Rev 9.12.3	add▼
			frmKakunin.txtGShoKoteiKin.disabled=false;
			//'▲by Seike	end▲
			frmKakunin.txtGKoteiKin.value=0;
			frmKakunin.txtGRyoritu.value="0.00";
			frmKakunin.txtGHatyuTanka.value=0;
			if(frmKakunin.txtGFaxTanka.value==0){
				frmKakunin.txtGFaxTanka.value="<%=FormatNumber(xDefFax,0)%>";
			}
			frmKakunin.txtGFaxTanka.focus();
			break;
		}
		afDisabledJishaKanren(frmKakunin.chkGShoNewRyokin.checked, xStrNm);
	}else{
		switch (frmKakunin.selNewKaKbn.value){
		case "1":
			frmKakunin.txtNKoteiKin.disabled=false;
			frmKakunin.txtNRyoritu.disabled=true;
			frmKakunin.txtNHatyuTanka.disabled=true;
			frmKakunin.txtNFaxTanka.disabled=true;
//2009/04/21:ADD-start by katahira
			frmKakunin.txtNShosuTanka.disabled=true;
//2009/04/21:ADD-end by katahira			
			//'▼Rev 9.12.3	add▼
			frmKakunin.txtNShoKoteiKin.disabled=true;
			//'▲by Seike	end▲
			frmKakunin.txtNRyoritu.value="0.00";
			frmKakunin.txtNHatyuTanka.value=0;
			frmKakunin.txtNFaxTanka.value=0;
			if(frmKakunin.txtNKoteiKin.value==0){
				frmKakunin.txtNKoteiKin.value="<%=FormatNumber(xDefKotei,0)%>";
			}
			frmKakunin.txtNKoteiKin.focus();
			break;
		case "2":
			frmKakunin.txtNKoteiKin.disabled=true;
			frmKakunin.txtNRyoritu.disabled=false;
			frmKakunin.txtNHatyuTanka.disabled=true;
			frmKakunin.txtNFaxTanka.disabled=true;
//2009/04/21:ADD-start by katahira
			frmKakunin.txtNShosuTanka.disabled=true;
//2009/04/21:ADD-end by katahira			
			//'▼Rev 9.12.3	add▼
			frmKakunin.txtNShoKoteiKin.disabled=true;
			//'▲by Seike	end▲
			frmKakunin.txtNKoteiKin.value=0;
			frmKakunin.txtNHatyuTanka.value=0;
			frmKakunin.txtNFaxTanka.value=0;
			if(frmKakunin.txtNRyoritu.value==0){
				frmKakunin.txtNRyoritu.value="<%=FormatNumber(xDefRitsu,2)%>";
			}
			frmKakunin.txtNRyoritu.focus();
			break;
		case "3":
			frmKakunin.txtNKoteiKin.disabled=true;
			frmKakunin.txtNRyoritu.disabled=true;
			frmKakunin.txtNHatyuTanka.disabled=false;
			frmKakunin.txtNFaxTanka.disabled=true;
//2009/04/21:ADD-start by katahira
			frmKakunin.txtNShosuTanka.disabled=true;
//2009/04/21:ADD-end by katahira			
			//'▼Rev 9.12.3	add▼
			frmKakunin.txtNShoKoteiKin.disabled=true;
			//'▲by Seike	end▲
			frmKakunin.txtNKoteiKin.value=0;
			frmKakunin.txtNRyoritu.value="0.00";
			frmKakunin.txtNFaxTanka.value=0;
			if(frmKakunin.txtNHatyuTanka.value==0){
				frmKakunin.txtNHatyuTanka.value="<%=FormatNumber(xDefMeisai,0)%>";
			}
			frmKakunin.txtNHatyuTanka.focus();
			break;
//2009/04/21:UPD-start by katahira
		case "4":
			frmKakunin.txtNKoteiKin.disabled=true;
			frmKakunin.txtNRyoritu.disabled=true;
			frmKakunin.txtNHatyuTanka.disabled=true;
			frmKakunin.txtNFaxTanka.disabled=false;
			frmKakunin.txtNShosuTanka.disabled=true;
			//'▼Rev 9.12.3	add▼
			frmKakunin.txtNShoKoteiKin.disabled=true;
			//'▲by Seike	end▲
			frmKakunin.txtNKoteiKin.value=0;
			frmKakunin.txtNRyoritu.value="0.00";
			frmKakunin.txtNHatyuTanka.value=0;
			if(frmKakunin.txtNFaxTanka.value==0){
				frmKakunin.txtNFaxTanka.value="<%=FormatNumber(xDefFax,0)%>";
			}
			frmKakunin.txtNFaxTanka.focus();
			break;	
		case "5":
			frmKakunin.txtNKoteiKin.disabled=true;
			frmKakunin.txtNRyoritu.disabled=true;
			frmKakunin.txtNHatyuTanka.disabled=true;
			frmKakunin.txtNFaxTanka.disabled=true;
			frmKakunin.txtNShosuTanka.disabled=false;			
			//'▼Rev 9.12.3	add▼
			frmKakunin.txtNShoKoteiKin.disabled=false;
			//'▲by Seike	end▲
			frmKakunin.txtNKoteiKin.value=0;
			frmKakunin.txtNRyoritu.value="0.00";
			frmKakunin.txtNHatyuTanka.value=0;
			frmKakunin.txtNFaxTanka.value=0;			
			if(frmKakunin.txtNShosuTanka.value==0){
				frmKakunin.txtNShosuTanka.value="<%=FormatNumber(xDefShohin,0)%>";
			}			
			//'▼Rev 9.12.3	add▼
			//frmKakunin.txtNShoKoteiKin.value=0;
			//'▼Rev 9.12.3	upd▼
			frmKakunin.txtNShoKoteiKin.focus();
			//frmKakunin.txtNShosuTanka.focus();
			//'▲by Seike	end▲
			break;	
		case "6":
			frmKakunin.txtNKoteiKin.disabled=false;
			frmKakunin.txtNRyoritu.disabled=false;
			frmKakunin.txtNHatyuTanka.disabled=false;
			frmKakunin.txtNFaxTanka.disabled=false;
			frmKakunin.txtNShosuTanka.disabled=false;			
			//'▼Rev 9.12.3	add▼
			frmKakunin.txtNShoKoteiKin.disabled=false;
			//'▲by Seike	end▲
			if(frmKakunin.txtNKoteiKin.value==0){
				frmKakunin.txtNKoteiKin.value="<%=FormatNumber(xDefKotei,0)%>";
			}
			if(frmKakunin.txtNRyoritu.value==0){
				frmKakunin.txtNRyoritu.value="<%=FormatNumber(xDefRitsu,2)%>";
			}
			if(frmKakunin.txtNHatyuTanka.value==0){
				frmKakunin.txtNHatyuTanka.value="<%=FormatNumber(xDefMeisai,0)%>";
			}
			if(frmKakunin.txtNFaxTanka.value==0){
				frmKakunin.txtNFaxTanka.value="<%=FormatNumber(xDefFax,0)%>";
			}		
			if(frmKakunin.txtNShosuTanka.value==0){
				frmKakunin.txtNShosuTanka.value="<%=FormatNumber(xDefShohin,0)%>";
			}			
			//'▼Rev 9.12.3	add▼
			//frmKakunin.txtNShoKoteiKin.value=0;
			//'▲by Seike	end▲
			frmKakunin.txtNKoteiKin.focus();
			break;								
//2009/04/21:UPD-end by katahira			
		default:
			frmKakunin.txtNKoteiKin.disabled=true;
			frmKakunin.txtNRyoritu.disabled=true;
			frmKakunin.txtNHatyuTanka.disabled=true;
			frmKakunin.txtNFaxTanka.disabled=false;
//2009/04/21:ADD-start by katahira
			frmKakunin.txtNShosuTanka.disabled=false;
//2009/04/21:ADD-end by katahira			
			//'▼Rev 9.12.3	add▼
			frmKakunin.txtNShoKoteiKin.disabled=false;
			//'▲by Seike	end▲
			frmKakunin.txtNKoteiKin.value=0;
			frmKakunin.txtNRyoritu.value="0.00";
			frmKakunin.txtNHatyuTanka.value=0;
			if(frmKakunin.txtNFaxTanka.value==0){
				frmKakunin.txtNFaxTanka.value="<%=FormatNumber(xDefFax,0)%>";
			}
			frmKakunin.txtNFaxTanka.focus();
			break;
		}		
		afDisabledJishaKanren(frmKakunin.chkNShoNewRyokin.checked, xStrNm);
	}

//2009/04/21:ADD-start by katahira
	}
//2009/04/21:ADD-start by katahira
}

function ajIkou()
{
<% '新→現 %>
	var xIdx;

	for(xIdx=1;xIdx<4;xIdx++){
		frmKakunin.elements[frmKakunin.elements["hidchkTNm"+xIdx].value].value	= frmKakunin.elements[frmKakunin.elements["hidchkTNm"+(xIdx+3)].value].value
		frmKakunin.elements[frmKakunin.elements["hidchkTNm"+(xIdx+3)].value].value	= 0
	}
	<%if xJotaiKbn=3 then	'企業%>		
		//店舗数
		frmKakunin.txtGTenpoSu.value = frmKakunin.txtNTenpoSu.value
		frmKakunin.txtNTenpoSu.value = 0
		
	//2009/04/21:UPD-start by katahira
	<%Else%>
	
	<%	if xJotaiKbn=6 then	'メーカー%>	
		//課金区分
		frmKakunin.selGenKaKbn.value = frmKakunin.selNewKaKbn.value
		frmKakunin.selNewKaKbn.value = "1"
	//2009/04/21:UPD-start by katahira
		//商品数課金単価
		frmKakunin.txtGShosuTanka.value = frmKakunin.txtNShosuTanka.value
		frmKakunin.txtNShosuTanka.value = 0
	//2009/04/21:UPD-end by katahira	

	<%	Else%>		
	//2009/04/21:UPD-end by katahira

		//課金区分
		frmKakunin.selGenKaKbn.value = frmKakunin.selNewKaKbn.value
		frmKakunin.selNewKaKbn.value = "1"
		//料率
		frmKakunin.txtGRyoritu.value = frmKakunin.txtNRyoritu.value
		frmKakunin.txtNRyoritu.value = 0
		//発注行
		frmKakunin.txtGHatyuTanka.value = frmKakunin.txtNHatyuTanka.value
		frmKakunin.txtNHatyuTanka.value = 0
		//FAX枚数
		frmKakunin.txtGFaxTanka.value = frmKakunin.txtNFaxTanka.value
		frmKakunin.txtNFaxTanka.value = 0
		//2009/04/21:UPD-start by katahira
		//商品数課金単価
		frmKakunin.txtGShosuTanka.value = frmKakunin.txtNShosuTanka.value
		frmKakunin.txtNShosuTanka.value = 0
		//2009/04/21:UPD-end by katahira
			
		//2009/04/21:ADD-start by katahira
		//請求下限額・商品の下限金額・上限金額が移行されていないため企業以外の場合はここで行う
		frmKakunin.txtGSeiKagenKin.value	= frmKakunin.txtNSeiKagenKin.value
		frmKakunin.txtNSeiKagenKin.value	= 0		
		
		frmKakunin.txtGShoKagenKin.value	= frmKakunin.txtNShoKagenKin.value
		frmKakunin.txtNShoKagenKin.value	= 0	
		
		frmKakunin.txtGShoJogenKin.value	= frmKakunin.txtNShoJogenKin.value
		frmKakunin.txtNShoJogenKin.value	= 0					
		
		//2009/04/21:ADD-end by katahira
		
		//'▼Rev 9.12.3	add▼
		frmKakunin.txtGShoKoteiKin.value	= frmKakunin.txtNShoKoteiKin.value
		frmKakunin.txtNShoKoteiKin.value	= 0
		//'▲by Seike	end▲

		//新料金体系
		frmKakunin.chkGShoNewRyokin.checked = frmKakunin.chkNShoNewRyokin.checked
		frmKakunin.chkNShoNewRyokin.checked = false
		//自社管理食材数
		frmKakunin.txtGShoJishaKoteiKingaku.value = frmKakunin.txtNShoJishaKoteiKingaku.value
		frmKakunin.txtNShoJishaKoteiKingaku.value = 0
		frmKakunin.txtGShoJishaKakinTanka.value = frmKakunin.txtNShoJishaKakinTanka.value
		frmKakunin.txtNShoJishaKakinTanka.value = 0
		frmKakunin.txtGShoJishaJogenKingaku.value = frmKakunin.txtNShoJishaJogenKingaku.value
		frmKakunin.txtNShoJishaJogenKingaku.value = 0
		//関連付け商品数
		frmKakunin.txtGShoKanrenKoteiKingaku.value = frmKakunin.txtNShoKanrenKoteiKingaku.value
		frmKakunin.txtNShoKanrenKoteiKingaku.value = 0
		frmKakunin.txtGShoKanrenKakinTanka.value = frmKakunin.txtNShoKanrenKakinTanka.value
		frmKakunin.txtNShoKanrenKakinTanka.value = 0
		frmKakunin.txtGShoKanrenJogenKingaku.value = frmKakunin.txtNShoKanrenJogenKingaku.value
		frmKakunin.txtNShoKanrenJogenKingaku.value = 0
		
	//2009/04/21:UPD-start by katahira
	<%	End if%>	
	//2009/04/21:UPD-end by katahira		
	<%End if%>
	//課金開始日
	frmKakunin.txtNewKakinFY.value = ""
	frmKakunin.txtNewKakinFM.value = "0"
	frmKakunin.txtNewKakinFD.value = "0"

}

//日付設定
function SetDays(xMonth,xDay){
	if (xMonth=="" || xDay==""){return("")}
	return(xMonth + '/' + xDay);
}

function afInputCheck()
{
	var xIdx;
	
	if ((frmKakunin.hidSeikyuHakkou.value == 1) && (frmKakunin.hidWebClFixNotif.value == 1)) {
	    if (afChkStrBlk(frmKakunin.txtWebClFixMailadd,'WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ',50,true,true,true)==false){return false};	//WEB請求通知ﾒｰﾙｱﾄﾞﾚｽチェック
	    //メール入力チェック(ASP担当メールｱﾄﾞﾚｽ)
	    moto = frmKakunin.txtWebClFixMailadd.value
	    moto = new String(moto)
	    len = moto.length
	    if (len > 0) {
	        result = moto.search(/[^0-9a-zA-Z\.~\-_@]/)
	        if (result >= 0) {
		        alert('メールアドレスに使用できない文字が含まれています。')
		        frmKakunin.txtWebClFixMailadd.focus()
		        return false;
	        }
	        result = moto.search(/([0-9a-zA-Z]|\.|~|-|_)+@([0-9a-zA-Z]|~|-|_)+\.([0-9a-zA-Z]|\.|~|-|_)+/)
	        if (result == 0) {
	        }
	        else {
		        alert('メールアドレスが不正です。\n正しいメールアドレスを入力してください。')
		        frmKakunin.txtWebClFixMailadd.focus()
		        return false;
	        }
	    }
	}
	if (afChkStrBlk(frmKakunin.txtPostNo,'郵便番号',8,true,true)==false){return false};		//郵便番号チェック
	if (afChkStrBlk(frmKakunin.txtSyamei,'請求書名称',40,false)==false){return false};		//請求書名称チェック
	if (afChkStrBlk(frmKakunin.txtAddress1Nm,'住所１',50)==false){return false};			//住所１チェック
	if (afChkStrBlk(frmKakunin.txtAddress2Nm,'住所２',50,false)==false){return false};		//住所２チェック
	if (afChkStrBlk(frmKakunin.txtBusyo,'部署',30,false)==false){return false};				//部署チェック
	if (afChkStrBlk(frmKakunin.txtDaihyoNm,'代表者名',50,false)==false){return false};		//代表者名チェック
	if (afChkStrBlk(frmKakunin.txtYakusyoku,'役職(敬称)',30,false)==false){return false};	//役職(敬称)チェック
	if (afChkStrBlk(frmKakunin.txtTyoseiNm1,'調整項目名1',50,false)==false){return false};	//調整項目名1チェック
	if (afChkStrBlk(frmKakunin.txtTyoseiNm2,'調整項目名2',50,false)==false){return false};	//調整項目名2チェック
	if (afChkStrBlk(frmKakunin.selSystem4,'',50,false)==false){return false};				//システム名4チェック：追加
	if (afChkStrBlk(frmKakunin.selSystem5,'',50,false)==false){return false};				//システム名5チェック：追加
	if (afChkStrBlk(frmKakunin.selSystem6,'',50,false)==false){return false};				//システム名6チェック：追加
	if (afChkStrBlk(frmKakunin.selSystem7,'',50,false)==false){return false};				//システム名7チェック：追加
	if (afChkStrBlk(frmKakunin.selSystem8,'',50,false)==false){return false};				//システム名8チェック：追加
	if (afChkStrBlk(frmKakunin.selSystem9,'',50,false)==false){return false};				//システム名9チェック：追加
	if (afChkStrBlk(frmKakunin.selSystem10,'',50,false)==false){return false};				//システム名10チェック：追加
	if (afChkStrBlk(frmKakunin.txtBikou,'備考',100,false)==false){return false};				//備考チェック

	//2009/04/21:ADD-start by katahira
	//単価・店舗数が空白の場合は0に置き換える
	var xCnt
	for(xCnt=1;xCnt<11;xCnt++){	
		if (frmKakunin.elements['txtTanka'+xCnt].value==null || frmKakunin.elements['txtTanka'+xCnt].value==''){
			frmKakunin.elements['txtTanka'+xCnt].value=0;
		}
		if (frmKakunin.elements['txtTenpo'+xCnt].value==null || frmKakunin.elements['txtTenpo'+xCnt].value==''){
			frmKakunin.elements['txtTenpo'+xCnt].value=0;
		}		
	}
	//2009/04/21:ADD-end by katahira	

	if (afChkCode(frmKakunin.txtTanka1,'単価',6,true,0)==false){return false};		//明細単価1チェック：追加
	if (afChkCode(frmKakunin.txtTanka2,'単価',6,true,0)==false){return false};		//明細単価2チェック：追加
	if (afChkCode(frmKakunin.txtTanka3,'単価',6,true,0)==false){return false};		//明細単価3チェック：追加
	if (afChkCode(frmKakunin.txtTanka4,'単価',6,true,0)==false){return false};		//明細単価4チェック：追加
	if (afChkCode(frmKakunin.txtTanka5,'単価',6,true,0)==false){return false};		//明細単価5チェック：追加
	if (afChkCode(frmKakunin.txtTanka6,'単価',6,true,0)==false){return false};		//明細単価6チェック：追加
	if (afChkCode(frmKakunin.txtTanka7,'単価',6,true,0)==false){return false};		//明細単価7チェック：追加
	if (afChkCode(frmKakunin.txtTanka8,'単価',6,true,0)==false){return false};		//明細単価8チェック：追加
	if (afChkCode(frmKakunin.txtTanka9,'単価',6,true,0)==false){return false};		//明細単価9チェック：追加
	if (afChkCode(frmKakunin.txtTanka10,'単価',6,true,0)==false){return false};	//明細単価10チェック：追加
	if (afChkCode(frmKakunin.txtTenpo1,'店舗数',3,true,0)==false){return false};		//明細店舗数1チェック：追加
	if (afChkCode(frmKakunin.txtTenpo2,'店舗数',3,true,0)==false){return false};		//明細店舗数2チェック：追加
	if (afChkCode(frmKakunin.txtTenpo3,'店舗数',3,true,0)==false){return false};		//明細店舗数3チェック：追加
	if (afChkCode(frmKakunin.txtTenpo4,'店舗数',3,true,0)==false){return false};		//明細店舗数4チェック：追加
	if (afChkCode(frmKakunin.txtTenpo5,'店舗数',3,true,0)==false){return false};		//明細店舗数5チェック：追加
	if (afChkCode(frmKakunin.txtTenpo6,'店舗数',3,true,0)==false){return false};		//明細店舗数6チェック：追加
	if (afChkCode(frmKakunin.txtTenpo7,'店舗数',3,true,0)==false){return false};		//明細店舗数7チェック：追加
	if (afChkCode(frmKakunin.txtTenpo8,'店舗数',3,true,0)==false){return false};		//明細店舗数8チェック：追加
	if (afChkCode(frmKakunin.txtTenpo9,'店舗数',3,true,0)==false){return false};		//明細店舗数9チェック：追加
	if (afChkCode(frmKakunin.txtTenpo10,'店舗数',3,true,0)==false){return false};	//明細店舗数10チェック：追加

	//2009/04/21:ADD-start by katahira
	//上記afChkCodeの関数内で全角数値→半角数値に変換しているので各金額の再計算を行う
	var xCnt
	for(xCnt=1;xCnt<11;xCnt++){	
		afSysKeisan('txtTanka'+xCnt,'txtTenpo'+xCnt,'hidKingaku'+xCnt,xCnt);
	}
	//2009/04/21:ADD-end by katahira	
	
	<%if xJotaiKbn=3 then%>
		if (afChkCode(frmKakunin.txtGTenpoSu,'店舗数',3,true,0)==false){return false};		//店舗数チェック
		if (afChkCode(frmKakunin.txtNTenpoSu,'店舗数',3,true,0)==false){return false};		//店舗数チェック
	<%Else%>
//2009/04/21:ADD-start by katahira
		<%if xJotaiKbn=6 then%>
//2009/04/21:ADD-end by katahira	
			if (afChkNum(frmKakunin.txtGShosuTanka,'現商品数課金単価',99999)==false){return false};	//現商品数課金単価チェック
			frmKakunin.hidGShosuTanka.value=cfChgStrToNum(frmKakunin.txtGShosuTanka.value)
			if (afChkNum(frmKakunin.txtNShosuTanka,'新商品数課金単価',99999)==false){return false};	//新商品数課金単価チェック
			frmKakunin.hidNShosuTanka.value=cfChgStrToNum(frmKakunin.txtNShosuTanka.value)		
//2009/04/21:ADD-start by katahira
		<%Else%>
			if (afChkNum(frmKakunin.txtGRyoritu,'料率',99.99+"％")==false){return false};		//料率チェック
			frmKakunin.hidGRyoritu.value=cfChgStrToNum(frmKakunin.txtGRyoritu.value)
//2009/04/21:ADD-start by katahira			
			frmKakunin.txtGRyoritu.value = cfChgStrToNum(frmKakunin.txtGRyoritu.value)
			<% csIsNumeric2 "frmKakunin.txtGRyoritu","5","2" %>									//料率(小数部桁数)チェック
//2009/04/21:ADD-end by katahira			
			if (afChkNum(frmKakunin.txtNRyoritu,'料率',99.99+"％")==false){return false};		//料率チェック
			frmKakunin.hidNRyoritu.value=cfChgStrToNum(frmKakunin.txtNRyoritu.value)
//2009/04/21:ADD-start by katahira			
			frmKakunin.txtNRyoritu.value=cfChgStrToNum(frmKakunin.txtNRyoritu.value)			
			<% csIsNumeric2 "frmKakunin.txtNRyoritu","5","2" %>									//料率(小数部桁数)チェック
//2009/04/21:ADD-end by katahira			
			if (afChkNum(frmKakunin.txtGHatyuTanka,'発注行課金単価',99999)==false){return false};	//発注行課金単価チェック
			frmKakunin.hidGHatyuTanka.value=cfChgStrToNum(frmKakunin.txtGHatyuTanka.value)
			if (afChkNum(frmKakunin.txtNHatyuTanka,'発注行課金単価',99999)==false){return false};	//発注行課金単価チェック
			frmKakunin.hidNHatyuTanka.value=cfChgStrToNum(frmKakunin.txtNHatyuTanka.value)
			if (afChkNum(frmKakunin.txtGFaxTanka,'FAX枚数課金単価',99999)==false){return false};	//FAX枚数課金単価チェック
			frmKakunin.hidGFaxTanka.value=cfChgStrToNum(frmKakunin.txtGFaxTanka.value)
			if (afChkNum(frmKakunin.txtNFaxTanka,'FAX枚数課金単価',99999)==false){return false};	//FAX枚数課金単価チェック
			frmKakunin.hidNFaxTanka.value=cfChgStrToNum(frmKakunin.txtNFaxTanka.value)		
			if (afChkNum(frmKakunin.txtGShosuTanka,'現商品数課金単価',99999)==false){return false};	//現商品数課金単価チェック
			frmKakunin.hidGShosuTanka.value=cfChgStrToNum(frmKakunin.txtGShosuTanka.value)
			if (afChkNum(frmKakunin.txtNShosuTanka,'新商品数課金単価',99999)==false){return false};	//新商品数課金単価チェック
			frmKakunin.hidNShosuTanka.value=cfChgStrToNum(frmKakunin.txtNShosuTanka.value)
			//'▼Rev 9.12.3	add▼
			if (afChkNum(frmKakunin.txtGShoKoteiKin,'現商品固定金額',99999)==false){return false};	//現商品固定金額チェック
			frmKakunin.hidGShoKoteiKin.value=cfChgStrToNum(frmKakunin.txtGShoKoteiKin.value)
			if (afChkNum(frmKakunin.txtNShoKoteiKin,'新商品固定金額',99999)==false){return false};	//新商品固定金額チェック
			frmKakunin.hidNShoKoteiKin.value=cfChgStrToNum(frmKakunin.txtNShoKoteiKin.value)
			if (afChkNum(frmKakunin.txtGShoJishaKoteiKingaku,'現自社管理食材数固定金額',99999)==false){return false};	//現自社管理食材数固定金額チェック
			frmKakunin.hidGShoJishaKoteiKingaku.value=cfChgStrToNum(frmKakunin.txtGShoJishaKoteiKingaku.value)
			if (afChkNum(frmKakunin.txtNShoJishaKoteiKingaku,'新自社管理食材数固定金額',99999)==false){return false};	//新自社管理食材数固定金額チェック
			frmKakunin.hidNShoJishaKoteiKingaku.value=cfChgStrToNum(frmKakunin.txtNShoJishaKoteiKingaku.value)
			if (afChkNum(frmKakunin.txtGShoJishaKakinTanka,'現自社管理食材数課金単価',99999)==false){return false};	//現自社管理食材数課金単価チェック
			frmKakunin.hidGShoJishaKakinTanka.value=cfChgStrToNum(frmKakunin.txtGShoJishaKakinTanka.value)
			if (afChkNum(frmKakunin.txtNShoJishaKakinTanka,'新自社管理食材数課金単価',99999)==false){return false};	//新自社管理食材数課金単価チェック
			frmKakunin.hidNShoJishaKakinTanka.value=cfChgStrToNum(frmKakunin.txtNShoJishaKakinTanka.value)
			if (afChkNum(frmKakunin.txtGShoJishaJogenKingaku,'現自社管理食材数上限金額',99999)==false){return false};	//現自社管理食材数上限金額チェック
			frmKakunin.hidGShoJishaJogenKingaku.value=cfChgStrToNum(frmKakunin.txtGShoJishaJogenKingaku.value)
			if (afChkNum(frmKakunin.txtNShoJishaJogenKingaku,'新自社管理食材数上限金額',99999)==false){return false};	//新自社管理食材数上限金額チェック
			frmKakunin.hidNShoJishaJogenKingaku.value=cfChgStrToNum(frmKakunin.txtNShoJishaJogenKingaku.value)
			if (afChkNum(frmKakunin.txtGShoKanrenKoteiKingaku,'現関連付け商品数固定金額',99999)==false){return false};	//現関連付け商品数固定金額チェック
			frmKakunin.hidGShoKanrenKoteiKingaku.value=cfChgStrToNum(frmKakunin.txtGShoKanrenKoteiKingaku.value)
			if (afChkNum(frmKakunin.txtNShoKanrenKoteiKingaku,'新関連付け商品数固定金額',99999)==false){return false};	//新関連付け商品数固定金額チェック
			frmKakunin.hidNShoKanrenKoteiKingaku.value=cfChgStrToNum(frmKakunin.txtNShoKanrenKoteiKingaku.value)
			if (afChkNum(frmKakunin.txtGShoKanrenKakinTanka,'現関連付け商品数課金単価',99999)==false){return false};	//現関連付け商品数課金単価チェック
			frmKakunin.hidGShoKanrenKakinTanka.value=cfChgStrToNum(frmKakunin.txtGShoKanrenKakinTanka.value)
			if (afChkNum(frmKakunin.txtNShoKanrenKakinTanka,'新関連付け商品数課金単価',99999)==false){return false};	//新関連付け商品数課金単価チェック
			frmKakunin.hidNShoKanrenKakinTanka.value=cfChgStrToNum(frmKakunin.txtNShoKanrenKakinTanka.value)
			if (afChkNum(frmKakunin.txtGShoKanrenJogenKingaku,'現関連付け商品数上限金額',99999)==false){return false};	//現関連付け商品数上限金額チェック
			frmKakunin.hidGShoKanrenJogenKingaku.value=cfChgStrToNum(frmKakunin.txtGShoKanrenJogenKingaku.value)
			if (afChkNum(frmKakunin.txtNShoKanrenJogenKingaku,'新関連付け商品数上限金額',99999)==false){return false};	//新関連付け商品数上限金額チェック
			frmKakunin.hidNShoKanrenJogenKingaku.value=cfChgStrToNum(frmKakunin.txtNShoKanrenJogenKingaku.value)

            //自社管理食材数上限金額・関連付け商品数上限金額桁数チェック
			if (!afChkJishaKanrenJogen(frmKakunin.txtGShoJishaJogenKingaku.value, frmKakunin.txtGShoJishaJogenKingaku)){
				return false;
			}
			if (!afChkJishaKanrenJogen(frmKakunin.txtNShoJishaJogenKingaku.value, frmKakunin.txtNShoJishaJogenKingaku)){
				return false;
			}
			if (!afChkJishaKanrenJogen(frmKakunin.txtGShoKanrenJogenKingaku.value, frmKakunin.txtGShoKanrenJogenKingaku)){
				return false;
			}
			if (!afChkJishaKanrenJogen(frmKakunin.txtNShoKanrenJogenKingaku.value, frmKakunin.txtNShoKanrenJogenKingaku)){
				return false;
			}

			//自社管理食材数・関連付け商品数整合性チェック
			if (!afChkJishaKanren(frmKakunin.txtGShoJishaKoteiKingaku.value, frmKakunin.txtGShoJishaKakinTanka.value, frmKakunin.txtGShoJishaJogenKingaku.value, frmKakunin.txtGShoJishaKoteiKingaku)) {
				return false;
			}
			frmKakunin.hidGShoJishaKoteiKingaku.value=cfChgStrToNum(frmKakunin.txtGShoJishaKoteiKingaku.value);
			frmKakunin.hidGShoJishaKakinTanka.value=cfChgStrToNum(frmKakunin.txtGShoJishaKakinTanka.value);
			frmKakunin.hidGShoJishaJogenKingaku.value=cfChgStrToNum(frmKakunin.txtGShoJishaJogenKingaku.value);

			if (!afChkJishaKanren(frmKakunin.txtGShoKanrenKoteiKingaku.value, frmKakunin.txtGShoKanrenKakinTanka.value, frmKakunin.txtGShoKanrenJogenKingaku.value, frmKakunin.txtGShoKanrenKoteiKingaku)) {
				return false;
			}
			frmKakunin.hidGShoKanrenKoteiKingaku.value=cfChgStrToNum(frmKakunin.txtGShoKanrenKoteiKingaku.value);
			frmKakunin.hidGShoKanrenKakinTanka.value=cfChgStrToNum(frmKakunin.txtGShoKanrenKakinTanka.value);
			frmKakunin.hidGShoKanrenJogenKingaku.value=cfChgStrToNum(frmKakunin.txtGShoKanrenJogenKingaku.value);

			if (!afChkJishaKanren(frmKakunin.txtNShoJishaKoteiKingaku.value, frmKakunin.txtNShoJishaKakinTanka.value, frmKakunin.txtNShoJishaJogenKingaku.value, frmKakunin.txtNShoJishaKoteiKingaku)) {
				return false;
			}
			frmKakunin.hidNShoJishaKoteiKingaku.value=cfChgStrToNum(frmKakunin.txtNShoJishaKoteiKingaku.value);
			frmKakunin.hidNShoJishaKakinTanka.value=cfChgStrToNum(frmKakunin.txtNShoJishaKakinTanka.value);
			frmKakunin.hidNShoJishaJogenKingaku.value=cfChgStrToNum(frmKakunin.txtNShoJishaJogenKingaku.value);

			if (!afChkJishaKanren(frmKakunin.txtNShoKanrenKoteiKingaku.value, frmKakunin.txtNShoKanrenKakinTanka.value, frmKakunin.txtNShoKanrenJogenKingaku.value, frmKakunin.txtNShoKanrenKoteiKingaku)) {
				return false;
			}
			frmKakunin.hidNShoKanrenKoteiKingaku.value=cfChgStrToNum(frmKakunin.txtNShoKanrenKoteiKingaku.value);
			frmKakunin.hidNShoKanrenKakinTanka.value=cfChgStrToNum(frmKakunin.txtNShoKanrenKakinTanka.value);
			frmKakunin.hidNShoKanrenJogenKingaku.value=cfChgStrToNum(frmKakunin.txtNShoKanrenJogenKingaku.value);
			
			//'▲by Seike	end▲
		<%End if%>
//2009/04/21:ADD-end by katahira		
	<%End if%>
	
	if (afChkDate(frmKakunin.txtKeiyakuFY,frmKakunin.txtKeiyakuFM,frmKakunin.txtKeiyakuFD,'契約開始日',0)==false){return false};	//契約開始日チェック
	if (afChkDate(frmKakunin.txtKeiyakuTY,frmKakunin.txtKeiyakuTM,frmKakunin.txtKeiyakuTD,'契約終了日',1)==false){return false};	//契約終了日チェック
	frmKakunin.txtKeiyakuT.value=frmKakunin.txtKeiyakuTY.value+"/"+frmKakunin.txtKeiyakuTM.value+"/"+frmKakunin.txtKeiyakuTD.value	//契約終了日
	if (frmKakunin.selStopKbn.value==0){
		if (afChkDate(frmKakunin.txtStopDtY,frmKakunin.txtStopDtM,frmKakunin.txtStopDtD,'停止日付',1)==false){return false};			//停止日付チェック
		frmKakunin.txtStopDt.value="/0/0"			//停止日付
	}else{
		if (afChkDate(frmKakunin.txtStopDtY,frmKakunin.txtStopDtM,frmKakunin.txtStopDtD,'停止日付',0)==false){return false};			//停止日付チェック
		frmKakunin.txtStopDt.value=frmKakunin.txtStopDtY.value+"/"+frmKakunin.txtStopDtM.value+"/"+frmKakunin.txtStopDtD.value			//停止日付
	}
	if (afChkDate(frmKakunin.txtNewKakinFY,frmKakunin.txtNewKakinFM,frmKakunin.txtNewKakinFD,'課金開始日',1)==false){return false};	//課金開始日チェック
	frmKakunin.txtNewKakinF.value=frmKakunin.txtNewKakinFY.value+"/"+frmKakunin.txtNewKakinFM.value+"/"+frmKakunin.txtNewKakinFD.value//課金開始日

	<%if xJotaiKbn=3 then%>
		for(xIdx=1;xIdx<10;xIdx++){
	<%Else%>
		<%if xJotaiKbn=6 then%>	
		for(xIdx=1;xIdx<12;xIdx++){
		<%Else%>
		for(xIdx=1;xIdx<16;xIdx++){	
		<%End if%>			
		
	<%End if%>
	<%	'11桁金額ﾁｪｯｸ
		'企業  ：現本部金額,現店舗金額,現課金金額,新本部金額,新店舗金額,新課金金額,調整金額1,調整金額2,加入金
		'取引先：現固定金額,現下限金額,現請求下限額,現上限金額,新固定金額,新下限金額,新請求下限額,新上限金額,調整金額1,調整金額2,加入金
		'ﾒｰｶｰ  ：現固定金額,現下限金額,現上限金額,新固定金額,新下限金額,新上限金額,調整金額1,調整金額2,加入金
	%>
		<%if xJotaiKbn=6 then%>	
			if ((xIdx!=10)&&(xIdx!=11)){	//現請求下限額と新請求下限額を除いてチェックを行う
				if (csFuncToHankaku(frmKakunin.elements[document.frmKakunin.elements["hidchkTNm"+xIdx].value])==false){return false;}
				if (cfChgStrToNum(frmKakunin.elements[frmKakunin.elements["hidchkTNm"+xIdx].value].value)==null){alert("正しい数値を入力してください");frmKakunin.elements[frmKakunin.elements["hidchkTNm"+xIdx].value].focus();return false;}
				frmKakunin.elements["hidKin"+xIdx].value=cfChgStrToNum(frmKakunin.elements[frmKakunin.elements["hidchkTNm"+xIdx].value].value)
				if (Math.abs(Number(frmKakunin.elements["hidKin"+xIdx].value))>999999999){alert("9桁以上の入力はできません");frmKakunin.elements[frmKakunin.elements["hidchkTNm"+xIdx].value].focus();return false;}
				if (csFuncIsBlank(frmKakunin.elements[document.frmKakunin.elements["hidchkTNm"+xIdx].value],frmKakunin.elements["hidchkNm"+xIdx].value)==false){return false;}
				if ((xIdx!=7)&&(xIdx!=8)){
					if (frmKakunin.elements["hidKin"+xIdx].value<0){alert("0以上を入力して下さい");frmKakunin.elements[document.frmKakunin.elements["hidchkTNm"+xIdx].value].focus();return false;}
				}			
			}
		<%Else%>	
		
			if (csFuncToHankaku(frmKakunin.elements[document.frmKakunin.elements["hidchkTNm"+xIdx].value])==false){return false;}
			if (cfChgStrToNum(frmKakunin.elements[frmKakunin.elements["hidchkTNm"+xIdx].value].value)==null){alert("正しい数値を入力してください");frmKakunin.elements[frmKakunin.elements["hidchkTNm"+xIdx].value].focus();return false;}
			frmKakunin.elements["hidKin"+xIdx].value=cfChgStrToNum(frmKakunin.elements[frmKakunin.elements["hidchkTNm"+xIdx].value].value)
			if (Math.abs(Number(frmKakunin.elements["hidKin"+xIdx].value))>999999999){alert("9桁以上の入力はできません");frmKakunin.elements[frmKakunin.elements["hidchkTNm"+xIdx].value].focus();return false;}
			if (csFuncIsBlank(frmKakunin.elements[document.frmKakunin.elements["hidchkTNm"+xIdx].value],frmKakunin.elements["hidchkNm"+xIdx].value)==false){return false;}
			if ((xIdx!=7)&&(xIdx!=8)){
				if (frmKakunin.elements["hidKin"+xIdx].value<0){alert("0以上を入力して下さい");frmKakunin.elements[document.frmKakunin.elements["hidchkTNm"+xIdx].value].focus();return false;}
			}


		<%End if%>		
		}

// add-sta 2007/04/27
	if(frmKakunin.hidJidouKbn.value == 1) {
		// 自動引落ONの場合のみチェック
		if(frmKakunin.selHikiotoshiGinkou.selectedIndex > 0) {
			// 引落銀行が選択されている場合は口座情報の入力をチェック
			if(frmKakunin.selYokinSyubetu.value == 9) {
				alert("預金種別を選択してください");
				frmKakunin.selYokinSyubetu.focus();
				return false;
			}
			if (afChkStrBlk(frmKakunin.txtKouzaBangou,'口座番号',7,true,true,true)==false){return false};
			if (afChkStrBlk(frmKakunin.txtKouzaMeigi ,'口座名義',50,true,false,true)==false){return false};
			//add sta Rev 10.11.2
			//口座名義に小文字ｶﾅﾁｪｯｸを追加
			if (afChkSmallKana(frmKakunin.txtKouzaMeigi)==false){return false};
			//add end Rev 10.11.2
		}
	}
// add-end 2007/04/27

// add-sta Rev 11.9.13
<%if xJotaiKbn=3 then%>
	if (frmKakunin.selEigyoTanto.value == 'NOSELECT') {
		if (confirm("営業担当者が選択されていませんが、よろしいですか？")==false){
			frmKakunin.selEigyoTanto.focus();
			return false};
	}
<%end if%>
// add-end Rev 11.9.13

	return true;
}

//add sta Rev 10.11.2
//半角小文字カナチェック(ャュョなど)
function afChkSmallKana(apCtlNm)
{
	var txt;
	var xValue=apCtlNm.value;
	var i;
	
	txt = "ｧｨｩｪｫｯｬｭｮ";
	cnt = 0;
	for(i=0; i<xValue.length; i++){ 
		if(txt.indexOf(xValue.charAt(i),0) != -1){
			alert("口座名義に ｧｨｩｪｫｯｬｭｮ を入力することはできません");
			apCtlNm.focus(); 
			return false;
		}
	}
	return true;
}
//add end Rev 10.11.2

//(料率)チェック
function afChkNum(apCtlNm,agstrMsg,aglngKeta)
{
	if (cfChgStrToNum(apCtlNm.value)==null){alert("正しい数値を入力してください");apCtlNm.focus();return false;}
	if (apCtlNm.value>aglngKeta){alert(aglngKeta+"以上の入力はできません");apCtlNm.focus();return false;}
	if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false;}
	if (csFuncToHankaku(apCtlNm)==false){return false;}
	if (cfChgStrToNum(apCtlNm.value)<0){alert("0以上を入力して下さい");apCtlNm.focus();return false;}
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
function afChkCode(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apNum)
{
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncToHankaku(apCtlNm)==false){return false};					//全角⇒半角
	if (csFuncIsCode(apCtlNm,apNum)==false){return false};				//コードチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
}

//日付チェック
function afChkDate(apCtlNmY,apCtlNmM,apCtlNmD,agstrMsg,apFlg)
{

	if(apFlg==0){
		if ((csFuncIsBlank(apCtlNmY,agstrMsg)==false)||(csFuncIsBlank(apCtlNmM,agstrMsg)==false)||(csFuncIsBlank(apCtlNmD,agstrMsg)==false)){return false;}
	}

	if (((apCtlNmY.value!='')&&(apCtlNmM.value==0)&&(apCtlNmD.value==0))||
	   ((apCtlNmY.value=='')&&(apCtlNmM.value!=0)&&(apCtlNmD.value==0))||
	   ((apCtlNmY.value=='')&&(apCtlNmM.value==0)&&(apCtlNmD.value!=0))||
	   ((apCtlNmY.value!='')&&(apCtlNmM.value!=0)&&(apCtlNmD.value==0))||
	   ((apCtlNmY.value!='')&&(apCtlNmM.value==0)&&(apCtlNmD.value!=0))||
	   ((apCtlNmY.value=='')&&(apCtlNmM.value!=0)&&(apCtlNmD.value!=0))){
		alert("日付を入力してください");apCtlNmY.focus();
		return false;
	   }
	

	if ((apCtlNmY.value=='') || (apCtlNmM.value==0) || (apCtlNmD.value==0)){csFuncToHankaku(apCtlNmY)};		//全角⇒半角
	if (cfChgStrToNum(apCtlNmY.value)==null){alert("正しい数値を入力してください");apCtlNmY.focus();return false;}
	//日付の妥当性チェック
	if (apCtlNmY.value != ''){
		if (apCtlNmY.value.length!=4){alert("4桁で入力してください");apCtlNmY.focus();return false;}	
		if (csFuncChkDate(apCtlNmY,apCtlNmM,apCtlNmD)==false){apCtlNmM.focus();return false;}
	}
}

//自社管理食材数・関連付け商品数項目 非活性制御
function afDisabledJishaKanren(xIsCheckNewRyokin, xIsOldNew){
    let xSelKakinKbn;
    if (xIsOldNew === 1) {
        xSelKakinKbn = frmKakunin.selNewKaKbn.value;
    } else {
        xSelKakinKbn = frmKakunin.selGenKaKbn.value;
    }
    switch (xSelKakinKbn) {
        case "5": //変動（商品数）
        case "6": //複合
            if (xIsOldNew === 1) {
                //新旧判定
                if (xIsCheckNewRyokin) {
                    //新料金体系ONの場合
                    frmKakunin.txtNShosuTanka.disabled=true;
                    frmKakunin.txtNShoKagenKin.disabled=true;
                    frmKakunin.txtNShoJogenKin.disabled=true;
                    frmKakunin.txtNShoJishaKoteiKingaku.disabled=false;
                    frmKakunin.txtNShoJishaKakinTanka.disabled=false;
                    frmKakunin.txtNShoJishaJogenKingaku.disabled=false;
                    frmKakunin.txtNShoKanrenKoteiKingaku.disabled=false;
                    frmKakunin.txtNShoKanrenKakinTanka.disabled=false;
                    frmKakunin.txtNShoKanrenJogenKingaku.disabled=false;
                } else {
                    frmKakunin.txtNShosuTanka.disabled=false;
                    frmKakunin.txtNShoKagenKin.disabled=false;
                    frmKakunin.txtNShoJogenKin.disabled=false;
                    frmKakunin.txtNShoJishaKoteiKingaku.disabled=true;
                    frmKakunin.txtNShoJishaKakinTanka.disabled=true;
                    frmKakunin.txtNShoJishaJogenKingaku.disabled=true;
                    frmKakunin.txtNShoKanrenKoteiKingaku.disabled=true;
                    frmKakunin.txtNShoKanrenKakinTanka.disabled=true;
                    frmKakunin.txtNShoKanrenJogenKingaku.disabled=true;
                }
            } else {
                if (frmKakunin.chkGShoNewRyokin.checked) {
                    frmKakunin.txtGShosuTanka.disabled=true;
                    frmKakunin.txtGShoKagenKin.disabled=true;
                    frmKakunin.txtGShoJogenKin.disabled=true;
                    frmKakunin.txtGShoJishaKoteiKingaku.disabled=false;
                    frmKakunin.txtGShoJishaKakinTanka.disabled=false;
                    frmKakunin.txtGShoJishaJogenKingaku.disabled=false;
                    frmKakunin.txtGShoKanrenKoteiKingaku.disabled=false;
                    frmKakunin.txtGShoKanrenKakinTanka.disabled=false;
                    frmKakunin.txtGShoKanrenJogenKingaku.disabled=false;
                } else {
                    frmKakunin.txtGShosuTanka.disabled=false;
                    frmKakunin.txtGShoKagenKin.disabled=false;
                    frmKakunin.txtGShoJogenKin.disabled=false;
                    frmKakunin.txtGShoJishaKoteiKingaku.disabled=true;
                    frmKakunin.txtGShoJishaKakinTanka.disabled=true;
                    frmKakunin.txtGShoJishaJogenKingaku.disabled=true;
                    frmKakunin.txtGShoKanrenKoteiKingaku.disabled=true;
                    frmKakunin.txtGShoKanrenKakinTanka.disabled=true;
                    frmKakunin.txtGShoKanrenJogenKingaku.disabled=true;
                }
            }    
            break;
        default:
            if (xIsOldNew === 1) {
                //新旧判定
                if (xIsCheckNewRyokin) {
                    //新料金体系ONの場合
                    frmKakunin.txtNShosuTanka.disabled=true;
                    frmKakunin.txtNShoKagenKin.disabled=true;
                    frmKakunin.txtNShoJogenKin.disabled=true;
                } else {
                    frmKakunin.txtNShosuTanka.disabled=true;
                    frmKakunin.txtNShoKagenKin.disabled=false;
                    frmKakunin.txtNShoJogenKin.disabled=false;
                }
                frmKakunin.txtNShoJishaKoteiKingaku.disabled=true;
                frmKakunin.txtNShoJishaKakinTanka.disabled=true;
                frmKakunin.txtNShoJishaJogenKingaku.disabled=true;
                frmKakunin.txtNShoKanrenKoteiKingaku.disabled=true;
                frmKakunin.txtNShoKanrenKakinTanka.disabled=true;
                frmKakunin.txtNShoKanrenJogenKingaku.disabled=true;
            } else {
                if (xIsCheckNewRyokin) {
                    //新料金体系ONの場合
                    frmKakunin.txtGShosuTanka.disabled=true;
                    frmKakunin.txtGShoKagenKin.disabled=true;
                    frmKakunin.txtGShoJogenKin.disabled=true;
                } else {
                    frmKakunin.txtGShosuTanka.disabled=true;
                    frmKakunin.txtGShoKagenKin.disabled=false;
                    frmKakunin.txtGShoJogenKin.disabled=false;
                }
                frmKakunin.txtGShoJishaKoteiKingaku.disabled=true;
                frmKakunin.txtGShoJishaKakinTanka.disabled=true;
                frmKakunin.txtGShoJishaJogenKingaku.disabled=true;
                frmKakunin.txtGShoKanrenKoteiKingaku.disabled=true;
                frmKakunin.txtGShoKanrenKakinTanka.disabled=true;
                frmKakunin.txtGShoKanrenJogenKingaku.disabled=true;
            }
            break;
    }
}

//自社管理食材数上限金額・関連付け商品数上限金額の桁数チェック
function afChkJishaKanrenJogen(xJogenKingaku, elem){
	if (cfChgStrToNum(xJogenKingaku) > 999999999) {
		alert("9桁以上の入力はできません");
		elem.focus();
		return false;
	}
	return true;
}

//自社管理食材数・関連付け商品数項目の整合性チェック
function afChkJishaKanren(xKoteiKingaku, xKakinTanka, xJogenKingaku, elem){
    if (cfChgStrToNum(xKoteiKingaku) > 0 && (cfChgStrToNum(xKakinTanka) > 0 || cfChgStrToNum(xJogenKingaku) > 0)){
        alert('固定金額と課金単価・上限金額は併用できません。');
        elem.focus();
        return false;
    }
    return true;
}


function afCanmaFormat(xTexNm,xFieNm,xKeta)
{	
	if (frmKakunin.elements[xTexNm].value == ''){frmKakunin.elements[xTexNm].value = 0;}
		cfFormatNumber(frmKakunin.elements[xTexNm],xKeta,0,1,false);
}

function afKakinKeisan(xHonbu,xTenpo,xKensu,xKakin)
{
	var Honbu;
	var Tenpo;
	var Kensu;
	var Kakin;
	
	<%'課金金額=本部金額+(店舗金額*店舗数)%>
	Honbu=cfChgStrToNum(frmKakunin.elements[xHonbu].value)
	Tenpo=cfChgStrToNum(frmKakunin.elements[xTenpo].value)
	Kensu=cfChgStrToNum(frmKakunin.elements[xKensu].value)

	frmKakunin.elements[xKakin].value=Number(Honbu)+(Number(Tenpo)*Number(Kensu))
	cfFormatNumber(frmKakunin.elements[xKakin],11,0,1,false);
}

//システム明細金額クリア：追加
function afClear()
{
	parent.fraMeisai.Kingaku1.innerText='<%= agstrKingaku(1) %>'
	parent.fraMeisai.Kingaku2.innerText='<%= agstrKingaku(2) %>'
	parent.fraMeisai.Kingaku3.innerText='<%= agstrKingaku(3) %>'
	parent.fraMeisai.Kingaku4.innerText='<%= agstrKingaku(4) %>'
	parent.fraMeisai.Kingaku5.innerText='<%= agstrKingaku(5) %>'
	parent.fraMeisai.Kingaku6.innerText='<%= agstrKingaku(6) %>'
	parent.fraMeisai.Kingaku7.innerText='<%= agstrKingaku(7) %>'
	parent.fraMeisai.Kingaku8.innerText='<%= agstrKingaku(8) %>'
	parent.fraMeisai.Kingaku9.innerText='<%= agstrKingaku(9) %>'
	parent.fraMeisai.Kingaku10.innerText='<%= agstrKingaku(10) %>'

	asKouzaDisable();

	// リセットなので支店も元に戻す
	frmShiten.hidGinkoCd.value = <%= aglngGinkouCd%>;
	frmShiten.hidShitenCd.value = <%= aglngGinkouShitenCd%>;
	frmShiten.hidDispMode.value = 0;
	frmShiten.hidJidouKbn.value = frmKakunin.hidJidouKbn.value;
	frmShiten.submit();
}

//システム明細計算処理：追加
function afSysKeisan(xTanka,xTenpo,xKingaku,xIdx)
{
	var Tanka;
	var Tenpo;

	<%'金額=単価*店舗数%>
	if (frmKakunin.elements[xTanka].value==null || frmKakunin.elements[xTanka].value==''){
		Tanka=0;}
	else{
		Tanka=frmKakunin.elements[xTanka].value;}

	if (frmKakunin.elements[xTenpo].value==null || frmKakunin.elements[xTenpo].value==''){
		Tenpo=0;}
	else{
		Tenpo=frmKakunin.elements[xTenpo].value;}

	frmKakunin.elements[xKingaku].value=Number(Tanka)*Number(Tenpo);

	if (xIdx==1){
		parent.fraMeisai.Kingaku1.innerText=frmKakunin.elements[xKingaku].value;}
	else if (xIdx==2){
		parent.fraMeisai.Kingaku2.innerText=frmKakunin.elements[xKingaku].value;}
	else if (xIdx==3){
		parent.fraMeisai.Kingaku3.innerText=frmKakunin.elements[xKingaku].value;}
	else if (xIdx==4){
		parent.fraMeisai.Kingaku4.innerText=frmKakunin.elements[xKingaku].value;}
	else if (xIdx==5){
		parent.fraMeisai.Kingaku5.innerText=frmKakunin.elements[xKingaku].value;}
	else if (xIdx==6){
		parent.fraMeisai.Kingaku6.innerText=frmKakunin.elements[xKingaku].value;}
	else if (xIdx==7){
		parent.fraMeisai.Kingaku7.innerText=frmKakunin.elements[xKingaku].value;}
	else if (xIdx==8){
		parent.fraMeisai.Kingaku8.innerText=frmKakunin.elements[xKingaku].value;}
	else if (xIdx==9){
		parent.fraMeisai.Kingaku9.innerText=frmKakunin.elements[xKingaku].value;}
	else if (xIdx==10){
		parent.fraMeisai.Kingaku10.innerText=frmKakunin.elements[xKingaku].value;}
}


<% call csFuncIsCode %>
<% call csFuncChkSQL %>
<% call csFuncIsBlank %>
<% call csFuncChkLength %>
<% call csFuncToHankaku %>
<% call csFuncIsNumeric2 %>
<% call csFuncChkZenkaku %>
<% call csFuncChkDate%>

//-->
</script>
<%
end sub
%>

<%
sub asGetMeisai
'************************************************************************
'*  関数名　　: asGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/12/16 Ver 001 版数を001とする  by Motono
'*  更新履歴　: 2005/10/24 Ver 002 改善要望対応  by toho大森
'*  更新履歴　: 2009/04/21 Rev 9.4.21 メーカー請求、複合請求対応 by 片平
'*  更新履歴　: 2009/12/03 Rev 9.12.3 項目追加【現,新　固定金額】 by Seike
'*　更新履歴　: 2010/11/02 Rev 10.11.2 項目追加【WEB発行,優先順位】および申請情報取得処理追加　by 神田
'*　更新履歴　: 2011/05/19 Rev 11.5.19 WEB請求項目追加　by T.Yamamura
'*  更新履歴　: 2011/09/13 Rev 11.9.13 企業時、営業担当者項目の追加　by 酒匂
'************************************************************************
on error resume next
	
	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(P_CON_MSG_CODE_ERR)
		exit sub
	end if

	if Request("rdoKbn")=0 then	'企業
		xTable="企業"
		xJotaiKbn=3
'2009/04/21:UPD-start by katahira
'	else	'仕入先	
'		xTable="仕入先"
'		xJotaiKbn=2

'メーカー追加
	else
		if Request("rdoKbn")=2 then	'メーカー	
			xTable="メーカー"
			xJotaiKbn=6
		else	'仕入先
			xTable="仕入先"
			xJotaiKbn=2
		end if
'2009/04/21:UPD-end by katahira	
	end if

'SQL文作成
	xStr = " SELECT D_請求.企業区分,M_" & xTable & "." & xTable & "名称,D_請求.契約開始日,D_請求.契約終了日,"
	xStr = xStr & " D_請求.郵便番号,isnull(D_請求.社名,'') AS 社名,D_請求.住所1,isnull(D_請求.住所2,'') AS 住所2,"
	xStr = xStr & " isnull(D_請求.部署,'') AS 部署,isnull(D_請求.代表者名,'') AS 代表者名,"
	xStr = xStr & " isnull(D_請求.役職,'') AS 役職,D_請求.現課金区分,D_請求.現本部金額,D_請求.現店舗金額,D_請求.現店舗数,"
	xStr = xStr & " D_請求.現課金金額,D_請求.現料率,D_請求.現発注行課金単価,D_請求.現FAX枚数課金単価,"
	xStr = xStr & " D_請求.現下限金額,D_請求.現上限金額,D_請求.現固定金額,D_請求.現基本金額,"
	xStr = xStr & " D_請求.新課金開始日,D_請求.新課金区分,D_請求.新本部金額,D_請求.新店舗金額,"
	xStr = xStr & " D_請求.新店舗数,D_請求.新課金金額,D_請求.新料率,D_請求.新発注行課金単価,"
	xStr = xStr & " D_請求.新FAX枚数課金単価,D_請求.新下限金額,D_請求.新上限金額,D_請求.新固定金額,"
	xStr = xStr & " D_請求.新基本金額,D_請求.調整項目名1,D_請求.調整金額1,D_請求.調整項目名2,D_請求.調整金額2,"
	xStr = xStr & " D_請求.加入金,D_請求.停止区分,D_請求.停止日付,D_請求.備考"
	'追加
	xStr = xStr & " ,D_請求.現請求下限額,D_請求.新請求下限額"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目名1,D_請求.ｼｽﾃﾑ明細項目単価1"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目店舗数1,D_請求.ｼｽﾃﾑ明細項目金額1"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目名2,D_請求.ｼｽﾃﾑ明細項目単価2"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目店舗数2,D_請求.ｼｽﾃﾑ明細項目金額2"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目名3,D_請求.ｼｽﾃﾑ明細項目単価3"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目店舗数3,D_請求.ｼｽﾃﾑ明細項目金額3"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目名4,D_請求.ｼｽﾃﾑ明細項目単価4"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目店舗数4,D_請求.ｼｽﾃﾑ明細項目金額4"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目名5,D_請求.ｼｽﾃﾑ明細項目単価5"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目店舗数5,D_請求.ｼｽﾃﾑ明細項目金額5"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目名6,D_請求.ｼｽﾃﾑ明細項目単価6"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目店舗数6,D_請求.ｼｽﾃﾑ明細項目金額6"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目名7,D_請求.ｼｽﾃﾑ明細項目単価7"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目店舗数7,D_請求.ｼｽﾃﾑ明細項目金額7"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目名8,D_請求.ｼｽﾃﾑ明細項目単価8"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目店舗数8,D_請求.ｼｽﾃﾑ明細項目金額8"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目名9,D_請求.ｼｽﾃﾑ明細項目単価9"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目店舗数9,D_請求.ｼｽﾃﾑ明細項目金額9"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目名10,D_請求.ｼｽﾃﾑ明細項目単価10"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目店舗数10,D_請求.ｼｽﾃﾑ明細項目金額10"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細出力ﾌﾗｸﾞ,D_請求.上位企業CD"
'' add-sta 2006/01/19 by Abe
	xStr = xStr & " ,D_請求.上位店舗CD "
'' add-end 2006/01/19 by Abe
	xStr = xStr & " ,D_請求.請求予定月,D_請求.請求予定日"
	xStr = xStr & " ,D_請求.請求期間区分,D_請求.請求開始月"
	xStr = xStr & " ,D_請求.自動引落区分"
'' add-sta 2007/04/26
'2009/04/21:ADD-start by katahira
'▼Rev 9.12.3	add▼
	xStr = xStr & " ,D_請求.現商品固定金額"
'▲by Seike		end▲
	xStr = xStr & " ,D_請求.現商品数課金単価"
	xStr = xStr & " ,D_請求.現商品下限金額"	
	xStr = xStr & " ,D_請求.現商品上限金額"	
	xStr = xStr & " ,D_請求.現新料金体系ﾌﾗｸﾞ"
	xStr = xStr & " ,D_請求.現自社管理食材数固定金額"
	xStr = xStr & " ,D_請求.現自社管理食材数課金単価"
	xStr = xStr & " ,D_請求.現自社管理食材数上限金額"
	xStr = xStr & " ,D_請求.現関連付け商品数固定金額"
	xStr = xStr & " ,D_請求.現関連付け商品数課金単価"
	xStr = xStr & " ,D_請求.現関連付け商品数上限金額"
'▼Rev 9.12.3	add▼
	xStr = xStr & " ,D_請求.新商品固定金額"
'▲by Seike		end▲
	xStr = xStr & " ,D_請求.新商品数課金単価"
	xStr = xStr & " ,D_請求.新商品下限金額"	
	xStr = xStr & " ,D_請求.新商品上限金額"
	xStr = xStr & " ,D_請求.新新料金体系ﾌﾗｸﾞ"
	xStr = xStr & " ,D_請求.新自社管理食材数固定金額"
	xStr = xStr & " ,D_請求.新自社管理食材数課金単価"
	xStr = xStr & " ,D_請求.新自社管理食材数上限金額"
	xStr = xStr & " ,D_請求.新関連付け商品数固定金額"
	xStr = xStr & " ,D_請求.新関連付け商品数課金単価"
	xStr = xStr & " ,D_請求.新関連付け商品数上限金額"
'2009/04/21:ADD-end by katahira


'2009/04/21:ADD-start by katahira
	if Request("rdoKbn")=2 then	'メーカー
		' 既に請求情報設定がされている場合にはD_請求の情報しか見ない
		xStr = xStr & ", case when (D_請求.契約開始日<>'' or D_請求.契約開始日<>NULL) then isnull(D_請求.引落銀行CD, 0) "
		xStr = xStr & " else case when D_請求.引落銀行CD is null then 0 else D_請求.引落銀行CD end end as 取引銀行CD "
		xStr = xStr & ", case when (D_請求.契約開始日<>'' or D_請求.契約開始日<>NULL) then isnull(D_請求.引落銀行支店CD, 0) "
		xStr = xStr & " else case when D_請求.引落銀行支店CD is null then 0 else D_請求.引落銀行支店CD end end as 取引銀行支店CD "
		xStr = xStr & ", case when (D_請求.契約開始日<>'' or D_請求.契約開始日<>NULL) then isnull(D_請求.預金種別, 9) "
		xStr = xStr & " else case when D_請求.預金種別 is null then 9 else D_請求.預金種別 end end as 預金種別 "
		xStr = xStr & ", case when (D_請求.契約開始日<>'' or D_請求.契約開始日<>NULL) then isnull(D_請求.口座番号, '') "
		xStr = xStr & " else case when D_請求.口座番号 is null then '' else D_請求.口座番号 end end as 口座番号 "
		xStr = xStr & ", case when (D_請求.契約開始日<>'' or D_請求.契約開始日<>NULL) then isnull(D_請求.口座名義, '') "
		xStr = xStr & " else case when D_請求.口座名義 is null then '' else D_請求.口座名義 end end as 口座名 "	
	else
'2009/04/21:ADD-end by katahira
	' 既に請求情報設定がされている場合にはD_請求の情報しか見ない
	xStr = xStr & ", case when (D_請求.契約開始日<>'' or D_請求.契約開始日<>NULL) then isnull(D_請求.引落銀行CD, 0) "
	xStr = xStr & " else case when D_請求.引落銀行CD is null then M_" & xTable & ".取引銀行CD else D_請求.引落銀行CD end end as 取引銀行CD "
	xStr = xStr & ", case when (D_請求.契約開始日<>'' or D_請求.契約開始日<>NULL) then isnull(D_請求.引落銀行支店CD, 0) "
	xStr = xStr & " else case when D_請求.引落銀行支店CD is null then M_" & xTable & ".取引銀行支店CD else D_請求.引落銀行支店CD end end as 取引銀行支店CD "
	xStr = xStr & ", case when (D_請求.契約開始日<>'' or D_請求.契約開始日<>NULL) then isnull(D_請求.預金種別, 9) "
	xStr = xStr & " else case when D_請求.預金種別 is null then M_" & xTable & ".預金種別 else D_請求.預金種別 end end as 預金種別 "
	xStr = xStr & ", case when (D_請求.契約開始日<>'' or D_請求.契約開始日<>NULL) then isnull(D_請求.口座番号, '') "
	xStr = xStr & " else case when D_請求.口座番号 is null then M_" & xTable & ".口座番号 else D_請求.口座番号 end end as 口座番号 "
	xStr = xStr & ", case when (D_請求.契約開始日<>'' or D_請求.契約開始日<>NULL) then isnull(D_請求.口座名義, '') "
	xStr = xStr & " else case when D_請求.口座名義 is null then M_" & xTable & ".口座名 else D_請求.口座名義 end end as 口座名 "

'2009/04/21:ADD-start by katahira
	end if
'2009/04/21:ADD-end by katahira

'' add-end 2007/04/26

'add sta Rev 10.11.2
	xStr = xStr & " ,ISNULL(D_請求.WEB発行,0) AS WEB発行"
	xStr = xStr & " ,ISNULL(D_請求.優先順位,0) AS 優先順位"
'add end Rev 10.11.2
	xStr = xStr & " ,ISNULL(D_請求.WEB請求確定通知,0) AS WEB請求確定通知"
	xStr = xStr & " ,ISNULL(D_請求.WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ,'') AS WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ"
'2009/04/21:UPD-start by katahira
'	xStr = xStr & " FROM D_請求 INNER JOIN M_" & xTable & "  ON D_請求.企業CD = M_" & xTable & "." & xTable & "CD"
'	xStr = xStr & " WHERE M_" & xTable & "." & xTable & "CD = " & aglngKigyoCd
'	xStr = xStr & " AND D_請求.企業区分 = " & xJotaiKbn

	if Request("rdoKbn")=2 then	'メーカー
		xStr = xStr & " FROM D_請求 INNER JOIN M_" & xTable & "  ON D_請求.企業CD = M_" & xTable & ".ASPITﾒｰｶｰCD"
		xStr = xStr & " WHERE M_" & xTable & ".ASPITﾒｰｶｰCD = " & aglngKigyoCd
		xStr = xStr & " AND D_請求.企業区分 = " & xJotaiKbn	
	else
		xStr = xStr & " FROM D_請求 INNER JOIN M_" & xTable & "  ON D_請求.企業CD = M_" & xTable & "." & xTable & "CD"
		xStr = xStr & " WHERE M_" & xTable & "." & xTable & "CD = " & aglngKigyoCd
		xStr = xStr & " AND D_請求.企業区分 = " & xJotaiKbn	
	end if
'2009/04/21:UPD-end by katahira	

  
	objRS.Open xStr,objConn
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSql, "Error", "gdf010")
		call asDisplayMsg(P_CON_MSG_CODE_ERR)
		exit sub
	end if
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		'ﾒｯｾｰｼﾞ表示
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSql, "Error", "gdf010")
		call asDisplayMsg(P_CON_MSG_CODE_KIGYO_CODE_DELETED)
		exit sub
	else
		aglngKigyoKbn = objRS("企業区分")
		agstrKigyoNm = objRS(xTable & "名称")
		aglngKeiyakuF = objRS("契約開始日")
		if aglngKeiyakuF = "" or isnull(aglngKeiyakuF) or aglngKeiyakuF = "9999/99/99"then
			aglngKeiyakuFY = ""							'契約開始日(年)
			aglngKeiyakuFM = 0							'契約開始日(月)
			aglngKeiyakuFD = 0							'契約開始日(日)
		else
			aglngKeiyakuFY = left(aglngKeiyakuF,4)		'契約開始日(年)
			aglngKeiyakuFM = mid(aglngKeiyakuF,6,2)		'契約開始日(月)
			aglngKeiyakuFD = mid(aglngKeiyakuF,9,2)		'契約開始日(日)
		end if
		aglngKeiyakuT = objRS("契約終了日")
		if aglngKeiyakuT = "" or isnull(aglngKeiyakuT) or aglngKeiyakuT = "9999/99/99"then
			aglngKeiyakuTY = ""							'契約終了日(年)
			aglngKeiyakuTM = 0							'契約終了日(月)
			aglngKeiyakuTD = 0							'契約終了日(日)
		else
			aglngKeiyakuTY = left(aglngKeiyakuT,4)		'契約終了日(年)
			aglngKeiyakuTM = mid(aglngKeiyakuT,6,2)		'契約終了日(月)
			aglngKeiyakuTD = mid(aglngKeiyakuT,9,2)		'契約終了日(日)
		end if
		agstrPostNo = objRS("郵便番号")
		agstrSyamei = objRS("社名")
		agstrAddress1Nm = objRS("住所1")
		agstrAddress2Nm = objRS("住所2")
		agstrBusyo = objRS("部署")
		agstrDaihyoNm = objRS("代表者名")
		agstrYakusyoku = objRS("役職")
		agstrGenKaKbn = objRS("現課金区分")
'2009/04/21:ADD-start by katahira
		if agstrGenKaKbn = "9"then
			agstrGenKaKbn = "6"	
		end if
'2009/04/21:ADD-end by katahira			
		aglngGHonbuKin = cfSetZero(objRS("現本部金額"))
		aglngGTenpoKin = cfSetZero(objRS("現店舗金額"))
		aglngGTenpoSu = cfSetZero(objRS("現店舗数"))
		aglngGKakinKin = cfSetZero(objRS("現課金金額"))			
		aglngGRyoritu = cfSetZero(objRS("現料率"))			
		aglngGHatyuTanka = cfSetZero(objRS("現発注行課金単価"))
		aglngGFaxTanka = cfSetZero(objRS("現FAX枚数課金単価"))	
			
		aglngGKagenKin = cfSetZero(objRS("現下限金額"))	
		if objRS("現上限金額") = "999999999"then
			aglngGJogenKin = 0	
		else
			aglngGJogenKin = cfSetZero(objRS("現上限金額"))	
		end if	
		aglngGSeiKagenKin = cfSetZero(objRS("現請求下限額"))		'追加
		
'2009/04/21:ADD-start by katahira
'▼Rev 9.12.3	add▼
		aglngGShoKoteiKin = cfSetZero(objRS("現商品固定金額"))
'▲by Seike		end▲
		aglngGShosuTanka = cfSetZero(objRS("現商品数課金単価"))
		aglngGShoKagenKin = cfSetZero(objRS("現商品下限金額"))	
		if objRS("現商品上限金額") = "999999999"then
			aglngGShoJogenKin = 0	
		else
			aglngGShoJogenKin = cfSetZero(objRS("現商品上限金額"))	
		end if	
		
		'メーカーのときは①現商品下限金額→現下限金額②現商品上限金額→現上限金額
		if	aglngKigyoKbn = "6" then
			aglngGKagenKin = aglngGShoKagenKin
			aglngGJogenKin = aglngGShoJogenKin
		end if
		agblnGShoNewRyokin = cfSetZero(objRS("現新料金体系ﾌﾗｸﾞ"))
		aglngGShoJishaKoteiKingaku = cfSetZero(objRS("現自社管理食材数固定金額"))
		aglngGShoJishaKakinTanka = cfSetZero(objRS("現自社管理食材数課金単価"))
		aglngGShoJishaJogenKingaku = cfSetZero(objRS("現自社管理食材数上限金額"))
		aglngGShoKanrenKoteiKingaku = cfSetZero(objRS("現関連付け商品数固定金額"))
		aglngGShoKanrenKakinTanka = cfSetZero(objRS("現関連付け商品数課金単価"))
		aglngGShoKanrenJogenKingaku = cfSetZero(objRS("現関連付け商品数上限金額"))
		agblnNShoNewRyokin = cfSetZero(objRS("新新料金体系ﾌﾗｸﾞ"))
		aglngNShoJishaKoteiKingaku = cfSetZero(objRS("新自社管理食材数固定金額"))
		aglngNShoJishaKakinTanka = cfSetZero(objRS("新自社管理食材数課金単価"))
		aglngNShoJishaJogenKingaku = cfSetZero(objRS("新自社管理食材数上限金額"))
		aglngNShoKanrenKoteiKingaku = cfSetZero(objRS("新関連付け商品数固定金額"))
		aglngNShoKanrenKakinTanka = cfSetZero(objRS("新関連付け商品数課金単価"))
		aglngNShoKanrenJogenKingaku = cfSetZero(objRS("新関連付け商品数上限金額"))
'2009/04/21:ADD-end by katahira			
		
		aglngGKoteiKin = cfSetZero(objRS("現固定金額"))
		aglngGKihonKin = cfSetZero(objRS("現基本金額"))  
		
		aglngNewKakinF = objRS("新課金開始日")
		if aglngNewKakinF = "" or isnull(aglngNewKakinF) or aglngNewKakinF = "9999/99/99"then
			aglngNewKakinFY = ""						'新課金開始日(年)
			aglngNewKakinFM = 0							'新課金開始日(月)
			aglngNewKakinFD = 0							'新課金開始日(日)
		else
			aglngNewKakinFY = left(aglngNewKakinF,4)	'新課金開始日(年)
			aglngNewKakinFM = mid(aglngNewKakinF,6,2)	'新課金開始日(月)
			aglngNewKakinFD = mid(aglngNewKakinF,9,2)	'新課金開始日(日)
		end if
		agstrNewKaKbn = objRS("新課金区分")
'2009/04/21:ADD-start by katahira
		if agstrNewKaKbn = "9"then
			agstrNewKaKbn = "6"	
		end if
'2009/04/21:ADD-end by katahira			
		aglngNHonbuKin = cfSetZero(objRS("新本部金額"))
		aglngNTenpoKin = cfSetZero(objRS("新店舗金額"))
		aglngNTenpoSu = cfSetZero(objRS("新店舗数"))
		aglngNKakinKin = cfSetZero(objRS("新課金金額"))					
		aglngNRyoritu = cfSetZero(objRS("新料率"))					
		aglngNHatyuTanka = cfSetZero(objRS("新発注行課金単価"))
		aglngNFaxTanka = cfSetZero(objRS("新FAX枚数課金単価"))
		
		aglngNKagenKin = cfSetZero(objRS("新下限金額"))
		if objRS("新上限金額") = "999999999"then
			aglngNJogenKin = 0	
		else
			aglngNJogenKin = cfSetZero(objRS("新上限金額"))	
		end if	
		
'2009/04/21:ADD-start by katahira
'▼Rev 9.12.3	add▼
		aglngNShoKoteiKin = cfSetZero(objRS("新商品固定金額"))
'▲by Seike		end▲
		aglngNShosuTanka = cfSetZero(objRS("新商品数課金単価"))
		aglngNShoKagenKin = cfSetZero(objRS("新商品下限金額"))	
		if objRS("新商品上限金額") = "999999999"then
			aglngNShoJogenKin = 0	
		else
			aglngNShoJogenKin = cfSetZero(objRS("新商品上限金額"))	
		end if	
		
		'メーカーのときは①新商品下限金額→新下限金額②新商品上限金額→新上限金額
		if	aglngKigyoKbn = "6" then
			aglngNKagenKin = aglngNShoKagenKin
			aglngNJogenKin = aglngNShoJogenKin
		end if		
'2009/04/21:ADD-end by katahira			
		
		aglngNSeiKagenKin = cfSetZero(objRS("新請求下限額"))		'追加
		aglngNKoteiKin	= cfSetZero(objRS("新固定金額"))		
		aglngNKihonKin = cfSetZero(objRS("新基本金額"))				
		agstrTyoseiNm1 = objRS("調整項目名1")					
		agstrTyoseiKin1	= cfSetZero(objRS("調整金額1"))		
		agstrTyoseiNm2 = objRS("調整項目名2")		
		agstrTyoseiKin2 = cfSetZero(objRS("調整金額2"))	

		for aglngCnt=1 to 10
			agstrSystem(aglngCnt)=objRS("ｼｽﾃﾑ明細項目名" & aglngCnt)		'追加
			if isnull(agstrSystem(aglngCnt)) then
				agstrSystem(aglngCnt)=""
			end if
			agstrTanka(aglngCnt)=objRS("ｼｽﾃﾑ明細項目単価" & aglngCnt)	'追加
			agstrTenpo(aglngCnt)=objRS("ｼｽﾃﾑ明細項目店舗数" & aglngCnt)	'追加
			agstrKingaku(aglngCnt)=objRS("ｼｽﾃﾑ明細項目金額" & aglngCnt)	'追加
		next
		agstrMeisaiFlg = objRS("ｼｽﾃﾑ明細出力ﾌﾗｸﾞ")	'追加
		agstrJyoiKigyo = objRS("上位企業CD")			'追加
'' add-sta 2006/01/19 by Abe
		agstrJyoiTenpo = objRS("上位店舗CD")
'' add-end 2006/01/19 by Abe

		aglngKanyuKin = cfSetZero(objRS("加入金"))
		if objRS("停止区分")="" or isnull(objRS("停止区分")) then
			agstrStopKbn="0"
		else	
			agstrStopKbn = objRS("停止区分")
		end if
		agstrStopDt = objRS("停止日付") 
		if agstrStopDt = "" or isnull(agstrStopDt) or agstrStopDt = "9999/99/99"then
			agstrStopDtY = ""					'停止日付(年)
			agstrStopDtM = 0					'停止日付(月)
			agstrStopDtD = 0					'停止日付(日)
		else
			agstrStopDtY = left(agstrStopDt,4)	'停止日付(年)
			agstrStopDtM = mid(agstrStopDt,6,2)	'停止日付(月)
			agstrStopDtD = mid(agstrStopDt,9,2)	'停止日付(日)
		end if
		agstrSeiYoteigetu = objRS("請求予定月")	'追加
		agstrSeiYoteibi = objRS("請求予定日")	'追加
		agstrSeikyukbn = objRS("請求期間区分")	'追加
		agstrSeikyugetu = objRS("請求開始月")	'追加
		agstrJidou = objRS("自動引落区分")		'追加

		agstrBikou = objRS("備考")
'' add-sta 2007/04/26
		aglngGinkouCd = objRS("取引銀行CD")
		aglngGinkouShitenCd = objRS("取引銀行支店CD")
		aglngYokinSyubetu = objRS("預金種別")
		aglngKouzaBangou = objRS("口座番号")
		agstrKouzaMei = objRS("口座名")
'' add-end 2007/04/26
'add sta Rev 10.11.2
		apintWebHakkou	= objRS("WEB発行")			'WEB発行
		apintYusenJunni	= objRS("優先順位")			'優先順位
'add end Rev 10.11.2
		apintWebClFixNotif	 = objRS("WEB請求確定通知")			'WEB請求確定通知
		apstrWebClFixMailadd  = objRS("WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ")	'WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ
	End if	
	objRS.close

Dim xStrSql

	'SQL文作成
'2009/04/21:UPD-start by katahira
'	xStrSql = " SELECT 固定金額,基本料率,明細請求単価,FAX請求単価"
	xStrSql = " SELECT 固定金額,基本料率,明細請求単価,FAX請求単価,商品請求単価"	
'2009/04/21:UPD-end by katahira		

	xStrSql = xStrSql & " FROM D_請求ｺﾝﾄﾛｰﾙ"

	objRS.Open xStrSql,objConn
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(P_CON_MSG_CODE_ERR)
		exit sub
	end if
	
	if objRS.EOF then
	else
		xDefKotei = objRS("固定金額")
		xDefRitsu = objRS("基本料率")
		xDefMeisai = objRS("明細請求単価")
		xDefFax = objRS("FAX請求単価")
'2009/04/21:ADD-start by katahira
		xDefShohin = objRS("商品請求単価")		
'2009/04/21:ADD-end by katahira		
	end if	
	objRS.close

	'集計対象企業抽出
	call afGetSyukeiKigyo()
'' add-sta 2006/01/19 by Abe
	'集計対象店舗/営業所抽出
	Call afGetSyukeiTenpo()

	cgstrSecondValueNm = "valPattern"
	cgstrSecondTextNm  = "txtPattern"
	cgstrSecondCountNm = "cntPattern"
	Call csMoveArray(apstrSyukeiKigyoTbl, cgintFirst)
	Call csMoveArray(apstrSyukeiTenpoTbl, cgintSecond)
	Call csMakeSecondArray(apResultSyukeiTenpo, apSyukeiKigyoCnt, 0, 0, 1, 2)
	Call csChgSecondListValue()
'' add-end 2006/01/19 by Abe

'' add-sta 2007/04/26
	' 銀行関係の情報を取得
	Call afGetGinkou()
''	cgstrSecondValueNm = "valGinkou"
''	cgstrSecondTextNm = "txtGinkou"
''	cgstrSecondCountNm = "cntGinkou"
''	Call csMoveArray(apstrGinkouTbl, cgintFirst)
''	Call csMoveArray(apstrGinkouShitenTbl, cgintSecond)
''	Call csMakeSecondArray(aplngGinkouShitenResult, aplngGinkouCnt, 0, 0, 1, 2)
''	Call csChgSecondListValue()
'' add-end 2007/04/26

'add sta Rev 10.11.2
	'申請情報を取得
	If Not(afGetShinsei) Then
		Call asDisplayMsg(P_CON_MSG_CODE_ERR)
		Exit Sub
	End If
'add end Rev 10.11.2


'add sta Rev 11.9.13
	'申請情報を取得
	If xJotaiKbn=3 then	'企業 →営業担当者取得
		If Not(afGetEigyoTanto) Then
			Exit Sub
		End If
	End If
'add end Rev 11.9.13

	call cfCloseDatabase
	call asMeisaiHTML

end sub
%>

<%
function afGetSyukeiKigyo()
'************************************************************************
'*  関数名　　: function afGetSyukeiKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の集計対象企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/10/25 Ver 001 版数を001とする  by toho大森
'*            : 2006/01/19 Rev 5.1.20 対象をD_請求にも登録されているものだけに絞込み by 安倍
'*            : Rev 15.2.28 ﾒｰｶｰの場合、請求集計仕入先 に同じｺｰﾄﾞを選択出来る様修正 by tamura
'************************************************************************
Dim xSql
'' add-sta 2006/01/19 by Abe
Dim xTable
'' add-end 2006/01/19 by Abe

	afGetSyukeiKigyo = false

'' chg-sta 2006/01/19 by Abe
	If CLng(aglngKigyoKbn) = 3 Then
		' 企業
		xTable = "企業"
	Else	' aglngKigyoKbn = 2
		' 仕入先(登録先)
		xTable = "仕入先"
	End If

	xSql = "select M_" & xTable & "." & xTable & "CD, M_" & xTable & "." & xTable & "名称 "
	xSql = xSql & " from M_" & xTable
	'▼Rev 9.12.3	upd▼
	'■メーカの場合は仕入先■
	if CLng(aglngKigyoKbn) = 6 then
		xSql = xSql & " inner join (select 企業CD from D_請求 where 企業区分 = 2 "
	else
		xSql = xSql & " inner join (select 企業CD from D_請求 where 企業区分 = " & aglngKigyoKbn
	end if
	'▲by Seike		end▲
	xSql = xSql & "  and (契約開始日 is not null or 契約開始日 <> '') "
	xSql = xSql & ") as W_D_請求 on M_" & xTable & "." & xTable & "CD = W_D_請求.企業CD "
	if Request("rdoKbn") <> 2 then	'メーカー以外
		xSql = xSql & " where M_" & xTable & "." & xTable & "CD <> " & aglngKigyoCd
	end if
	xSql = xSql & " order by M_" & xTable & "." & xTable & "CD asc "

''	select case aglngKigyoKbn
''	case "3"
''		'M_企業からデータ取得
''		xSql =		  " SELECT 企業CD,企業名称 FROM M_企業"
''		xSql = xSql & " WHERE 企業CD <> " & aglngKigyoCd & " "
''		xSql = xSql & " ORDER BY 企業CD"
''	case "2"
''		'M_仕入先からデータ取得
''		xSql =		  " SELECT 仕入先CD,仕入先名称 FROM M_仕入先"
''		xSql = xSql & " WHERE 仕入先CD <> " & aglngKigyoCd & " "
''		xSql = xSql & " ORDER BY 仕入先CD"
''	end select
'' chg-end 2006/01/19 by Abe
	
	apResultSyukeiKigyo = cfMkArraySearchData(xSql,apSyukeiKigyoCnt,apstrSyukeiKigyoTbl,false)
	select case apResultSyukeiKigyo
	case SQL_NG
	'エラー
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSql, "Error", "gdf010")
		call asDisplayMsg(P_CON_MSG_CODE_ERR)
		exit function
	end select
	
	afGetSyukeiKigyo = true

End function
%>

<!-- add-sta 2006/01/19 by Abe -->
<%
Function afGetSyukeiTenpo()
'************************************************************************
'*  関数名　　: function afGetSyukeiTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の集計対象店舗もしくは営業所データ取得
'*  引数　　　: 無し
'*  戻り値　　: True: 正常 False: 異常
'*  備考　　　:
'*  更新履歴　: 2006/01/19 Rev 5.1.20 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xTable
	Dim xField

	afGetSyukeiTenpo = False

	If CLng(aglngKigyoKbn) = 3 Then
		xSql = " select D_請求個別.企業CD, D_請求個別.店舗CD, M_店舗.店舗名称 "
		xSql = xSql & " from D_請求個別 "
		xSql = xSql & " inner join M_店舗 on "
		xSql = xSql & " 	D_請求個別.企業CD = M_店舗.企業CD and "
		xSql = xSql & " 	D_請求個別.店舗CD = M_店舗.店舗CD "
	Else
		xSql = " select D_請求個別.企業CD, D_請求個別.店舗CD, M_仕入先営業所.営業所名称 "
		xSql = xSql & " from D_請求個別 "
		xSql = xSql & " inner join M_仕入先営業所 on "
		xSql = xSql & " 	D_請求個別.企業CD = M_仕入先営業所.仕入先CD and "
		xSql = xSql & " 	D_請求個別.店舗CD = M_仕入先営業所.営業所CD "
	End If

	xSql = xSql & " where "
	xSql = xSql & " 	D_請求個別.請求書発行区分 = 1 and "
	'▼Rev 9.12.3	upd▼
	if CLng(aglngKigyoKbn) = 6 then
		xSql = xSql & " 	D_請求個別.企業区分 = 2 "
	else
		xSql = xSql & " 	D_請求個別.企業区分 = " & aglngKigyoKbn
	end if
	'▲by Seike		end▲
	xSql = xSql & " order by "
	xSql = xSql & " 	D_請求個別.企業CD, D_請求個別.店舗CD "

	apResultSyukeiTenpo = cfMkArraySearchData(xSql, apSyukeiTenpoCnt, apstrSyukeiTenpoTbl, false)
	Select Case apResultSyukeiTenpo
		Case SQL_NG
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSql, "Error", "gdf010")
			Call asDisplayMsg(P_CON_MSG_CODE_ERR)
			Exit Function
	End Select

	afGetSyukeiTenpo = True
End Function
%>
<!-- add-end 2006/01/19 by Abe -->
<!-- add-sta 2007/04/26 -->
<%
Function afGetGinkou()
'************************************************************************
'*  関数名　　: function afGetGinkou() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の銀行、銀行支店情報を取得
'*  引数　　　: 無し
'*  戻り値　　: True: 正常 False: 異常
'*  備考　　　:
'*  更新履歴　: 2007/04/26 Rev 7.4.26 新規作成 by 安倍
'************************************************************************
	Dim xSql
	afGetGinkou = False
	
	xSql = "select 銀行CD, 銀行名 from M_銀行 "
	xSql = xSql & " union select 0, '選択なし' from M_銀行 "
	xSql = xSql & " order by 銀行CD "
	aplngGinkouResult = cfMkArraySearchData(xSql, aplngGinkouCnt, apstrGinkouTbl, false)
	Select Case aplngGinkouResult
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			Redim apstrGinkouTbl(1, 0)
			apstrGinkouTbl(0, 0) = 0
			apstrGinkouTbl(1, 0) = "選択なし"
		Case Else
			Call csOutputLogtxt(aplngGinkouResult, Err.Description & "：" & xSql, "Error", "gdf010")
			Call asDisplayMsg(P_CON_MSG_CODE_NOT_EXIST_GINKO)
			Exit Function
	End Select

	xSql = "select 銀行CD, 銀行支店CD, 支店名 from M_銀行支店 where 銀行CD = " & aglngGinkouCd & " order by 銀行CD, 銀行支店CD "
	aplngGinkouShitenResult = cfMkArraySearchData(xSql, aplngGinkouShitenCnt, apstrGinkouShitenTbl, false)
	Select Case aplngGinkouShitenResult
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			Redim apstrGinkouShitenTbl(2, 0)
			apstrGinkouShitenTbl(0, 0) = 0
			apstrGinkouShitenTbl(1, 0) = 0
			apstrGinkouShitenTbl(2, 0) = "選択なし"
		Case Else
			Call csOutputLogtxt(aplngGinkouShitenResult, Err.Description & "：" & xSql, "Error", "gdf010")
			Call asDisplayMsg(P_CON_MSG_CODE_NOT_EXIST_GINKO_SHITEN)
			Exit Function
	End Select

	afGetGinkou = True
	Exit Function
End Function
%>
<!-- add-end 2007/04/26 -->
<%
Function afGetShinsei()
'************************************************************************
'*  関数名　　: Function afGetShinsei() 
'*  版数　　　: 001
'*  機能概要　: 申請情報の取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 / False:取得失敗
'*  備考　　　:
'*  更新履歴　: 2010/11/2 Rev 10.11.2 新規作成 by 神田
'*            : 2011/05/19 Rev 10.5.19 WEB請求項目追加 by T.Yamamura
'************************************************************************
Dim xSql
Dim xData()
Dim xCnt

	afGetShinsei = False
	
	xSql = ""
	xSql = xSql & " SELECT"
	'** Select項目 **
	xSql = xSql & "  D_請求_申請.企業区分"
	xSql = xSql & " ,D_請求_申請.企業CD"
	xSql = xSql & " ,D_請求_申請.店舗CD"
	xSql = xSql & " ,ISNULL(D_請求_申請.郵便番号,'')"
	xSql = xSql & " ,ISNULL(D_請求_申請.社名,'')"
	xSql = xSql & " ,ISNULL(D_請求_申請.住所1,'')"
	xSql = xSql & " ,ISNULL(D_請求_申請.住所2,'')"
	xSql = xSql & " ,ISNULL(D_請求_申請.部署,'')"
	xSql = xSql & " ,ISNULL(D_請求_申請.代表者名,'')"
	xSql = xSql & " ,ISNULL(D_請求_申請.役職,'')"
	xSql = xSql & " ,D_請求_申請.自動引落区分"
	xSql = xSql & " ,CASE WHEN D_請求_申請.自動引落区分 = 0 THEN '振込' ELSE '自動引落' END AS 支払方法"
	xSql = xSql & " ,D_請求_申請.引落銀行CD"
	xSql = xSql & " ,CASE WHEN D_請求_申請.引落銀行CD = 0 THEN '' ELSE M_銀行.銀行名 END AS 銀行名"
	xSql = xSql & " ,D_請求_申請.引落銀行支店CD"
	xSql = xSql & " ,CASE WHEN D_請求_申請.引落銀行支店CD = 0 THEN '' ELSE M_銀行支店.支店名 END AS 支店名"
	xSql = xSql & " ,D_請求_申請.預金種別"
	xSql = xSql & " ,CASE WHEN D_請求_申請.預金種別 = 0 THEN '普通' ELSE '当座' END AS 預金種別名"
	xSql = xSql & " ,ISNULL(D_請求_申請.口座番号,'')"
	xSql = xSql & " ,ISNULL(D_請求_申請.口座名,'')"
	xSql = xSql & " ,D_請求_申請.WEB発行"
	xSql = xSql & " ,CASE WHEN D_請求_申請.WEB発行 = 0 THEN '郵送' ELSE 'WEB発行' END AS WEB発行名"
	xSql = xSql & " ,D_請求_申請.申請日付"
	xSql = xSql & " ,ISNULL(D_請求_申請.WEB請求確定通知,0)"
	xSql = xSql & " ,ISNULL(D_請求_申請.WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ,'')"
	'** From **
	xSql = xSql & " FROM D_請求_申請"
	xSql = xSql & " LEFT JOIN M_銀行"
	xSql = xSql & " ON D_請求_申請.引落銀行CD = M_銀行.銀行CD"
	xSql = xSql & " LEFT JOIN M_銀行支店"
	xSql = xSql & " ON  D_請求_申請.引落銀行CD = M_銀行支店.銀行CD"
	xSql = xSql & " AND D_請求_申請.引落銀行支店CD = M_銀行支店.銀行支店CD"
	'** 条件 **
	xSql = xSql & " WHERE D_請求_申請.企業区分   = " & aglngKigyoKbn
	xSql = xSql & " AND   D_請求_申請.企業CD     = " & aglngKigyoCd
	xSql = xSql & " AND   D_請求_申請.反映済ﾌﾗｸﾞ = 0"
	xSql = xSql & " ORDER BY D_請求_申請.店舗CD"
	Select Case cfMkArraySearchData(xSql, xCnt, xData, false)
		Case SQL_SUCCESS
			'店舗CD = 0 のときのみ申請情報を掲載
			If Cstr(xData(2,0)) = "0" Then
				apintShinseiFlg = 1
				apintShinseiTenpoFlg = 0
				'店舗に対して申請があるかﾁｪｯｸ
				If xCnt > 1 Then
					apintShinseiTenpoFlg = 1
				End If
			'各店舗に申請が有る場合はﾎﾞﾀﾝのみ申請中状態にする
			Else
				apintShinseiFlg = 0
				apintShinseiTenpoFlg = 1
				afGetShinsei = True
				Exit Function
			End If
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			apintShinseiFlg = 0
			afGetShinsei = True
			Exit Function
		Case Else
		'ｴﾗｰ
			Call csOutputLogtxt(aplngGinkouResult, Err.Description & "：" & xSql, "Error", "gdf010")
			Call asDisplayMsg(P_CON_MSG_CODE_ERR)
			Exit Function
	End Select
	
	'各項目のｾｯﾄ
	apintShinKigyoKbn	= xData(0,0)	'企業区分
	aplngShinKigyoCd	= xData(1,0)	'企業CD
	aplngShinTenpoCd	= xData(2,0)	'店舗CD
	apstrShinYubinNo	= xData(3,0)	'郵便番号
	apstrShinShamei		= xData(4,0)	'社名(請求書名)
	apstrShinJusho1		= xData(5,0)	'住所1
	apstrShinJusho2		= xData(6,0)	'住所2
	apstrShinBusho		= xData(7,0)	'部署
	apstrShinDaihyo		= xData(8,0)	'代表者名
	apstrShinYakushoku	= xData(9,0)	'役職(敬称)
	apintShinHikiKbn	= xData(10,0)	'自動引落区分
	apstrShinShiharai	= xData(11,0)	'支払方法
	apintShinGinkouCd	= xData(12,0)	'引落銀行CD
	apstrShinGinkouNm	= xData(13,0)	'引落銀行名
	apintShinShitenCd	= xData(14,0)	'引落銀行支店CD
	apstrShinShitenNm	= xData(15,0)	'引落銀行支店名
	apintShinYokinCd	= xData(16,0)	'預金種別
	apstrShinYokinNm	= xData(17,0)	'預金種別名
	apstrShinKouzaNo	= xData(18,0)	'口座番号
	apstrShinKouzaNm	= xData(19,0)	'口座名
	apintShinWeb		= xData(20,0)	'WEB発行
	apstrShinWebNm		= xData(21,0)	'WEB発行名
	apstrShinseiDate	= xData(22,0)	'申請日付
	apintShinWebClFixNotif	 = xData(23,0)	'WEB請求確定通知
	apstrShinWebClFixMailadd = xData(24,0)	'WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ

	afGetShinsei = True
	
End Function
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/12/16 Ver 001 版数を001とする  by Motono
'*  更新履歴　: 2009/04/21 Rev 9.4.21 メーカー請求、複合請求対応 by 片平
'*　更新履歴　: 2010/11/02 Rev 10.11.2 申請情報を追加　by 神田
'************************************************************************
	Dim apstrEnable
		
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if

	'ヘッダー部呼び出し
	call asHTML_HEADDER
	
	'フォーマット関数呼び出し
	call cfChgNumToStr
	call cfChgStrToNum
	call cfFormatNumber
	
%>
<%
'2009/04/21:ADD-start by katahira
'onload時にaglngKigyoKbn <> 3　の場合は初期処理として課金区分による入力可否を判定するように修正
'2009/04/21:ADD-end by katahira	
%>
<body onunload="asWindowClose();"
	 onload="if(<%=aglngKigyoKbn%>!=3){ajDisable(0);ajDisable(1);}csChgSecondListValue(frmKakunin.selSyukeiTenpo, frmKakunin.selSyukeiKigyo.selectedIndex,
			<%=agstrJyoiTenpo%>, true, true, valPattern, txtPattern, cntPattern);asKouzaDisable();asSeikyuKakuteiDisable();asWebSeikyuMailDisable();
	/*		csChgSecondListValue(frmKakunin.selHikiotoshiGinkouShiten, frmKakunin.selHikiotoshiGinkou.selectedIndex,
			<%=aglngGinkouCd%>, true, true, valGinkou, txtGinkou, cntGinkou);*/">
	<form action="meisai.asp" method="post" name="frmKakunin" target="_self" onsubmit="return false">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidrdoKbn" value="<%= xJotaiKbn %>">
<!--add sta Rev 10.11.2-->
	<%If apintShinseiFlg = 1 Then%>
		<%'申請情報ｷｰ項目をhidden項目に%>
		<input type="hidden" name="hidShinKigyoKbn"value="<%=apintShinKigyoKbn%>">	<%'企業区分%>
		<input type="hidden" name="hidShinKigyoCd" value="<%=aplngShinKigyoCd%>">	<%'企業CD%>
		<input type="hidden" name="hidShinTenpoCd" value="<%=aplngShinTenpoCd%>">	<%'店舗CD%>
		<input type="hidden" name="hidShinseiDate" value="<%=apstrShinseiDate%>">	<%'申請日付%>
		<input type="hidden" name="hidHanneiFlg"   value="<%=Request("hidHanneiFlg")%>"><%'反映済ﾌﾗｸﾞ%>
	<%End If%>
		<%'企業区分を引継%>
		<input type="hidden" name="rdoKbn" value="<%=Request("rdoKbn")%>">
<!--add end Rev 10.11.2-->
<%
	call asFiledHTML
%>
		
	<tr height="27px">
		<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
			<td align="right">
				<input type="button" value="更新" name="btnKoushin" style="HEIGHT:25px;WIDTH:110px" onclick="if(parent.fraMeisai.afInputCheck()){frmKakunin.hidPhase.value=9;parent.fraMeisai.frmKakunin.submit();}" id="btnKoushin"></td>
<!--add sta Rev 10.11.2-->
			<%If apintShinseiFlg = 1 And agintPhase <> 2 Then%>
			<td align="center">
				<input type="button" value="反映更新" name="btnHanei" style="HEIGHT:25px;WIDTH:110px" id="btnHanei"
				 onclick="afHaneiFunction();frmKakunin.hidPhase.value=2;frmKakunin.hidHanneiFlg.value=1;">
			</td>
			<%End If%>
<!--add end Rev 10.11.2-->
			<td align="left">
				<input type="button" value="入力リセット" style="HEIGHT:25px;WIDTH:110px" id="reset1" name="reset1"
				onclick="frmKakunin.reset();afClear();asSeikyuKakuteiDisable();
				<%If apintShinseiFlg = 1 And agintPhase <> 2 Then%>
				btnHanei.style.display='block';
				<%End If%>
				ajStopDisable();if(<%=xJotaiKbn%>!=3){ajDisable(0);ajDisable(1);};"></td>
		</table>
		</tr>
		</td>
	</table>
	<form action="popdefault.asp" method="post" name="frmPop" target="subWindow" onsubmit="return false">
		<input type="hidden" name="hidPopPhase">
		<input type="hidden" name="hidrdoKbn" value="<%= xJotaiKbn %>">
		<input type="hidden" name="hidCd" value="<%= aglngKigyoCd %>">
	</form>
</body>
</html>
<%
End sub
%>

<%
sub asFiledHTML()
'************************************************************************
'*  関数名　　: asFiledHTML 
'*  機能概要　: ﾌｨｰﾙﾄﾞ部HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/12/16 Ver 001 版数を001とする  by Motono
'*  更新履歴　: 2005/10/24 Ver 002 改善要望対応  by toho大森
'*  更新履歴　: 2009/04/21 Rev 9.4.21 メーカー請求、複合請求対応 by 片平
'*　更新履歴　: 2010/11/02 Rev 10.11.2 申請情報を追加　by 神田
'*　更新履歴　: 2011/05/19 Rev 11.5.19 WEB請求項目を追加　by 山村
'*　更新履歴　: 2011/09/13 Rev 11.9.13 企業時、営業担当者項目の追加　by 酒匂
'*  更新履歴  : Rev 12.6.18 システム項目名追加 by 田坂
'*           : Rev 24.12.11 V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'************************************************************************
	'HTML作成
Dim apstrSelected()	'選択用配列
Dim i
Dim xSelect
'add sta Rev 10.11.2
Dim xTitleColor		'項目ﾀｲﾄﾙカラー
Dim xFontColor		'請求申請判別カラー
'add end Rev 10.11.2

%>
<script language="JavaScript">
<!--//
//chg sta Rev 10.11.2  支店CDは選択できるように変更
function asReloadShiten(jShitenCd) {
	// 現在選択中の銀行CDを設定。支店CDは強制的に選択なし
	frmShiten.hidGinkoCd.value = frmKakunin.selHikiotoshiGinkou[frmKakunin.selHikiotoshiGinkou.selectedIndex].value;
	//入力値が無い場合は選択無し
	if (jShitenCd==''){
	frmShiten.hidShitenCd.value = 0;
	//支店CDが入力されていたら、入力値を与える
	}else{
	frmShiten.hidShitenCd.value = jShitenCd;
	}
	frmShiten.hidDispMode.value = 0;
	frmShiten.hidJidouKbn.value = 1;
	// 口座情報はクリア
	frmKakunin.selYokinSyubetu.selectedIndex = 2;
	frmKakunin.txtKouzaBangou.value = "";
	frmKakunin.txtKouzaMeigi.value = "";
	frmShiten.submit();
}
//chg end Rev 10.11.2
function asKouzaDisable() {
	if(frmKakunin.hidJidouKbn.value == 1) {
		frmKakunin.selHikiotoshiGinkou.disabled = false;
		ifraGinkouShiten.frmGinkoShiten.selShiten.disabled = false;
		frmKakunin.selYokinSyubetu.disabled = false;
		frmKakunin.txtKouzaBangou.disabled = false;
		frmKakunin.txtKouzaMeigi.disabled = false;
//add sta Rev 10.11.2	検索ﾎﾞｯｸｽを追加
		frmKakunin.txtSrchGinkou.disabled = false;
		frmKakunin.btnSrchGinkou.disabled = false;
		frmKakunin.txtSrchGinShiten.disabled = false;
		frmKakunin.btnSrchGinShiten.disabled = false;
//add end Rev 10.11.2
	} else {
		frmKakunin.selHikiotoshiGinkou.disabled = true;
		ifraGinkouShiten.frmGinkoShiten.selShiten.disabled = true;
		frmKakunin.selYokinSyubetu.disabled = true;
		frmKakunin.txtKouzaBangou.disabled = true;
		frmKakunin.txtKouzaMeigi.disabled = true;
//add sta Rev 10.11.2
		frmKakunin.txtSrchGinkou.disabled = true;
		frmKakunin.btnSrchGinkou.disabled = true;
		frmKakunin.txtSrchGinShiten.disabled = true;
		frmKakunin.btnSrchGinShiten.disabled = true;
//add end Rev 10.11.2
	}
}

//add sta Rev 10.11.2
//請求集計 コード入力値チェック
// jControl:入力ﾎﾞｯｸｽ　jKeta:入力可能最大桁数
// jMode:1→引落銀行,2→引落銀行支店,3→請求集計企業(仕入先),4→請求集計店舗(営業所)
function afChkSearchSyukeiCode(jControl,jKeta,jMode)
{
	moto = jControl.value
	moto = new String(moto)
	len = moto.length
	if (len > 0) {
		result = moto.search(/[^0-9]/)
		if (len > jKeta) {
			alert('半角数字' + jKeta + '桁以内で入力してください。')
			jControl.focus()
			return false;
		}
		if (result >= 0) {
			alert('半角数字で入力してください。');
			jControl.focus()
			return false;
		}
		//ｺｰﾄﾞｾｯﾄ
		csjSetSearchCode(jControl,jMode);
	}
	jControl.value=''
	return true;
}

//ｺｰﾄﾞｾｯﾄ
// jControl:入力ﾎﾞｯｸｽ　jMode:1→引落銀行,2→引落銀行支店,3→請求集計企業(仕入先),4→請求集計店舗(営業所)
function csjSetSearchCode(jControl,jMode)
{
var jIndx;
	jIndx=0;
	switch(jMode){
		//引落銀行
		case 1:
			while (jIndx <= frmKakunin.selHikiotoshiGinkou.length-1){
				if (jControl.value==frmKakunin.selHikiotoshiGinkou[jIndx].value)
				{
					frmKakunin.selHikiotoshiGinkou[jIndx].selected=true;
					return;
				}
				jIndx++;
			}
			alert('入力されたコードは存在しません。')
			jControl.focus()
			return false;
			break;
		//引落銀行支店
		case 2:
			asReloadShiten(jControl.value);
			return;
			break;
		//請求集計企業(仕入先)
		case 3:
			while (jIndx <= frmKakunin.selSyukeiKigyo.length-1){
				if (jControl.value==frmKakunin.selSyukeiKigyo[jIndx].value)
				{
					frmKakunin.selSyukeiKigyo[jIndx].selected=true;
					return;
				}
				jIndx++;
			}
			alert('入力されたコードは存在しません。')
			jControl.focus()
			return false;
			break;
		//請求集計店舗(営業所)
		case 4:
			while (jIndx <= frmKakunin.selSyukeiTenpo.length-1){
				if (jControl.value==frmKakunin.selSyukeiTenpo[jIndx].value)
				{
					frmKakunin.selSyukeiTenpo[jIndx].selected=true;
					return;
				}
				jIndx++;
			}
			alert('入力されたコードは存在しません。')
			jControl.focus()
			return false;		
			break;
	}
}
//add end Rev 10.11.2
function afHaneiFunction() {
    if (confirm("反映更新処理を行いますか？")) {
        //支払方法
        document.frmKakunin.rdoJidouKbn[document.frmKakunin.hidShinHikiKbn.value].checked = true;
        //自動引落判定フラグ
        frmKakunin.hidJidouKbn.value = document.frmKakunin.hidShinHikiKbn.value;
        //請求書発行
        document.frmKakunin.rdoSeikyuHakkou[document.frmKakunin.hidShinWeb.value].checked = true;
        document.frmKakunin.hidSeikyuHakkou.value = document.frmKakunin.hidShinWeb.value;
        //WEB請求確定通知
        document.frmKakunin.rdoWebClFixNotif[document.frmKakunin.hidShinWebClFixNotif.value].checked = true;
        document.frmKakunin.hidWebClFixNotif.value = document.frmKakunin.hidShinWebClFixNotif.value;
        //WEB請求通知メールアドレス
        document.frmKakunin.txtWebClFixMailadd.value = document.frmKakunin.hidShinWebClFixMailadd.value;
        //引落銀行
        var target = document.frmKakunin.hidShinGinkouCd.value;
        var i;
        for (i = 0; i < document.frmKakunin.selHikiotoshiGinkou.options.length; i++) {
            if (document.frmKakunin.selHikiotoshiGinkou.options[i].value == target) {
                document.frmKakunin.selHikiotoshiGinkou.selectedIndex = i;
                break;
            }
        }
　　　　
　　　　//引落銀行支店
	    frmShiten.hidGinkoCd.value = frmKakunin.selHikiotoshiGinkou[frmKakunin.selHikiotoshiGinkou.selectedIndex].value;
        frmShiten.hidShitenCd.value = document.frmKakunin.hidShinShitenCd.value;
	    frmShiten.submit();

　　　　//口座情報：預金種別
        var target = document.frmKakunin.hidShinYokinCd.value;
        var i;
        for (i = 0; i < document.frmKakunin.selYokinSyubetu.options.length; i++) {
            if (document.frmKakunin.selYokinSyubetu.options[i].value == target) {
                document.frmKakunin.selYokinSyubetu.selectedIndex = i;
                break;
            }
        }
        asKouzaDisable();
　　　　//口座情報：口座番号
        document.frmKakunin.txtKouzaBangou.value = document.frmKakunin.hidShinKouzaNo.value;
　　　　//口座情報：口座名義
        document.frmKakunin.txtKouzaMeigi.value = document.frmKakunin.hidShinKouzaNm.value;
　　　　//口座情報：郵便番号
        document.frmKakunin.txtPostNo.value = document.frmKakunin.hidShinYubinNo.value;
　　　　//口座情報：請求書名称
        document.frmKakunin.txtSyamei.value = document.frmKakunin.hidShinShamei.value;
　　　　//口座情報：住所１
        document.frmKakunin.txtAddress1Nm.value = document.frmKakunin.hidShinJusho1.value;
　　　　//口座情報：住所２
        document.frmKakunin.txtAddress2Nm.value = document.frmKakunin.hidShinJusho2.value;
　　　　//口座情報：部署
        document.frmKakunin.txtBusyo.value = document.frmKakunin.hidShinBusho.value;
　　　　//口座情報：代表者名
        document.frmKakunin.txtDaihyoNm.value = document.frmKakunin.hidShinDaihyo.value;
　　　　//口座情報：役職(敬称)
        document.frmKakunin.txtYakusyoku.value = document.frmKakunin.hidShinYakushoku.value;
        //反映更新ボタン消去
        btnHanei.style.display = "none";
        asSeikyuKakuteiDisable();
       if (document.frmKakunin.hidShinHikiKbn.value == 1) {
		frmKakunin.selHikiotoshiGinkou.disabled = false;
		ifraGinkouShiten.frmGinkoShiten.selShiten.disabled = false;
		frmKakunin.selYokinSyubetu.disabled = false;
		frmKakunin.txtKouzaBangou.disabled = false;
		frmKakunin.txtKouzaMeigi.disabled = false;
		frmKakunin.txtSrchGinkou.disabled = false;
		frmKakunin.btnSrchGinkou.disabled = false;
		frmKakunin.txtSrchGinShiten.disabled = false;
		frmKakunin.btnSrchGinShiten.disabled = false;
       
       }
    } else {
        return false
    }
}

// WEB請求確定通知のdisabled制御
function asSeikyuKakuteiDisable() {
    if (document.frmKakunin.hidSeikyuHakkou.value == 1) {
		frmKakunin.rdoWebClFixNotif[0].disabled = false;
		frmKakunin.rdoWebClFixNotif[1].disabled = false;
		asWebSeikyuMailDisable();	
    } else {
		frmKakunin.rdoWebClFixNotif[0].disabled = true;
		frmKakunin.rdoWebClFixNotif[1].disabled = true;
		frmKakunin.txtWebClFixMailadd.disabled  = true;    
    }
}

// WEB請求ﾒｰﾙｱﾄﾞﾚｽのdisabled制御
function asWebSeikyuMailDisable() {
	if(frmKakunin.hidWebClFixNotif.value == 1) {
		// "受ける"選択時
		frmKakunin.txtWebClFixMailadd.disabled = false;
	} else {
		// "受けない"選択時
		frmKakunin.txtWebClFixMailadd.disabled = true;
	}
}

//-->
</script>

	<table border="1" cellspacing="0" cellpadding="0" align="center" height="27px" width="700px">
	<tr>
<!--edit sta Rev 11.9.13-->			
<%If xJotaiKbn<>3 Then '企業以外%>	
		<td bgcolor="<%= GD_TABLE_TITLE %>" height="22px" colspan="6" align="center">
			<font color="white"><%=xTable%>情報</font></td></tr>
			
<%Else                 '企業 (営業担当者ｾﾚｸﾄﾎﾞｯｸｽ表示)%>
		<td bgcolor="<%= GD_TABLE_TITLE %>" height="27px" colspan="6" align="center">
			<table width="100%"><tr><td width="40%"></td>
				<td width="20%" align="center"><font color="white"><%=xTable%>情報</font></td>
				<td width="40%" align="right">
					<font color="white">営業担当者</font>
					<select name="selEigyoTanto" style="width:120px;">
						<option value="NOSELECT">選択なし</option>
<%	For i = 0 To aplngEigyoTantoCnt-1 %>
<%		If CStr(apstrEigyoTantoTbl(0, i)) = CStr(aglngEigyoTantoCd) Then %>
						<option value="<%=apstrEigyoTantoTbl(0, i)%>" selected><%=apstrEigyoTantoTbl(1, i)%></option>
<%		Else %>
						<option value="<%=apstrEigyoTantoTbl(0, i)%>"><%=apstrEigyoTantoTbl(1, i)%></option>
<%		End If %>
<%	Next %>
					</select>
				</td></tr></table></td></tr>
<%End If%>		
<!--edit end Rev 11.9.13-->
			
	<tr height="27px">
		<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">コード</font></td>
		<td width="35%" bgcolor="<%= GD_TABLE_FIELD %>"><label><%= aglngKigyoCd %></label>		
			<input type="hidden" name="txtKigyoCd" value="<%= aglngKigyoCd %>"></td>
		<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">名称</font></td>
		<td width="35%" bgcolor="<%= GD_TABLE_FIELD %>" colspan="3"><label><%= agstrKigyoNm %></label>
			<input type="hidden" name="txtKigyoNm" value="<%= agstrKigyoNm %>"></td>
	<tr>
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">契約開始日</font></td>
			<td width="35%" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtKeiyakuFY" value="<%=aglngKeiyakuFY%>" onfocus="this.select();" style="HEIGHT:20px;WIDTH:40px" maxlength="4">
				年
				<select size="1" name="txtKeiyakuFM" style="WIDTH:40px">
					<% call asMakeMonth(aglngKeiyakuFM)%>
				</select>月
				<select size="1" name="txtKeiyakuFD" style="WIDTH:40px">
					<% call asMakeDate(aglngKeiyakuFD) %>
				</select>日</td>
			</td>
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">契約終了日</font></td>
			<td width="35%" nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="3">
				<input name="txtKeiyakuTY" value="<%=aglngKeiyakuTY%>" onfocus="this.select();" style="HEIGHT:20px;WIDTH:40px;" maxlength="4">
				年
				<select size="1" name="txtKeiyakuTM" style="WIDTH:40px">
					<% call asMakeMonth(aglngKeiyakuTM)%>
				</select>月
				<select size="1" name="txtKeiyakuTD" style="WIDTH:40px">
					<% call asMakeDate(aglngKeiyakuTD) %>
				</select>日　					
				<input type="hidden" name="txtKeiyakuT" value="0"></td>
			</td>
		</tr>
		<tr>
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">停止区分</font></td>
			<td width="35%" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<select size="1" name="selStopKbn" style="HEIGHT:22px; WIDTH:80px" onchange='ajStopDisable();'>
				<%
				redim apstrSelected(1,1) '配列削除
				apstrSelected(1,agstrStopKbn)="disabled"
				apstrSelected(0,agstrStopKbn)="selected"
				apstrSelected(1,1)=""%>
					<option value="0" <%=apstrSelected(0,0)%>>稼動中</option>
					<option value="1" <%=apstrSelected(0,1)%>>停止</option></select></td>
			<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">停止日付</font></td>
			<td width="35%" nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="3">
				<input name="txtStopDtY" <%=apstrSelected(1,agstrStopKbn)%> value="<%=agstrStopDtY%>" onfocus="this.select();" style="HEIGHT:20px;WIDTH:40px;" maxlength="4">
				年
				<select size="1" name="txtStopDtM" <%=apstrSelected(1,agstrStopKbn)%> style="WIDTH:40px">
					<% call asMakeMonth(agstrStopDtM)%>
				</select>月
				<select size="1" name="txtStopDtD" <%=apstrSelected(1,agstrStopKbn)%> style="WIDTH:40px">
					<% call asMakeDate(agstrStopDtD) %>
				</select>日　					
				<input type="hidden" name="txtStopDt" value="0"></td>
			</td>
		</tr>
		<tr>
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">入金予定月</font></td>
			<td width="35%" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<select size="1" name="selSeiYoteigetu" style="HEIGHT:22px;WIDTH:80px">
<%				select case agstrSeiYoteigetu
				case "0"		%>
					<option value="0" selected>翌月</option>
					<option value="1">翌々月</option>
					<option value="2">翌々々月</option>
<%				case "1"		%>
					<option value="0">翌月</option>
					<option value="1" selected>翌々月</option>
					<option value="2">翌々々月</option>
<%				case "2"		%>
					<option value="0">翌月</option>
					<option value="1">翌々月</option>
					<option value="2" selected>翌々々月</option>
<%				end select	%>
				</select>
			</td>
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">入金予定日</font></td>
<!--chg sta Rev 10.11.2-->
			<%If apintShinseiFlg <> 1 Then%>
			<td width="10%" nowrap colspan="3" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			<%Else%>
			<td width="10%" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			<%End If%>
<!--chg end Rev 10.11.2-->
				<select size="1" name="selSeiYoteibi" style="HEIGHT:22px;WIDTH:50px">
<%				for i=1 to 28
					if i = cint(agstrSeiYoteibi) then	%>
						<option value="<%= i%>" selected><%= i%></option>
<%					else	%>
						<option value="<%= i%>"><%= i%></option>
<%					end if
				next
				if cint(agstrSeiYoteibi)=99 then	%>
					<option value="99" selected>月末</option>
<%				else	%>
					<option value="99">月末</option>
<%				end if	%>
				</select> 日
			</td>
<!--add sta Rev 10.11.2-->
		<%If apintShinseiFlg = 1 Then%>
			<%If Cstr(agstrJidou) = Cstr(apintShinHikiKbn) Then	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが同じ
				xTitleColor = "red"
				xFontColor  = "black"
			Else	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが異なる
				xTitleColor = "red"
				xFontColor  = "red"
			End If%>
			<td width="10%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="<%=xTitleColor%>">支払方法(申)</font>
			</td>
			<td width="20%" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<label><font color="<%=xFontColor%>">&nbsp;<%=apstrShinShiharai%></font></label>
				<input type="hidden" name="hidShinHikiKbn" value="<%=apintShinHikiKbn%>">
			</td>
			<%If agintPhase = 2 Then	'反映更新時は請求ﾃﾞｰﾀを申請ﾃﾞｰﾀに書き換え
				agstrJidou = Request("hidShinHikiKbn")
			  End If%>
		<%End If%>
<!--add end Rev 10.11.2-->
<!--del sta Rev 10.11.2-->
<!--				&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;-->
<%'				if agstrJidou = "1" then	%>
<!--					<input type="checkbox" name="chkJidouKbn" onclick="if (chkJidouKbn.checked==true){hidJidouKbn.value=1;}else{hidJidouKbn.value=0;};asKouzaDisable()" checked>自動引落
					<input type="hidden" name="hidJidouKbn" value="1">-->
<%'				else	%>
<!--					<input type="checkbox" name="chkJidouKbn" onclick="if (chkJidouKbn.checked==true){hidJidouKbn.value=1;}else{hidJidouKbn.value=0;};asKouzaDisable()">自動引落
					<input type="hidden" name="hidJidouKbn" value="0">-->
<%'				end if	%>
<!--del end Rev 10.11.2-->
		<tr>
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">請求期間区分</font></td>
			<td width="35%" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<select size="1" name="selSeikyuKbn" style="HEIGHT:22px;WIDTH:80px">
<%				select case agstrSeikyukbn
				case "0"		%>
					<option value="0" selected>毎月</option>
					<option value="1">半年</option>
					<option value="2">一年</option>
<%				case "1"		%>
					<option value="0">毎月</option>
					<option value="1" selected>半年</option>
					<option value="2">一年</option>
<%				case "2"		%>
					<option value="0">毎月</option>
					<option value="1">半年</option>
					<option value="2" selected>一年</option>
<%				end select	%>
				</select></td>
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">請求開始月</font></td>
			<td width="10%" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<select size="1" name="selSeikyugetu" style="HEIGHT:22px;WIDTH:50px">
<%				for i=1 to 12
					if i = cint(agstrSeikyugetu) then	%>
						<option value="<%= i%>" selected><%= i%></option>
<%					else	%>
						<option value="<%= i%>"><%= i%></option>
<%					end if
				next	%>
				</select> 月</td>
<!--add sta Rev 10.11.2-->
			<td width="10%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">支払方法</font>
			</td>
			<td width="20%" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			<%If agstrJidou = "1" Then%>
				<input type="radio" name="rdoJidouKbn" value="0"
				 onclick="hidJidouKbn.value=0;asKouzaDisable()">振込
				<input type="radio" name="rdoJidouKbn" value="1" checked
				 onclick="hidJidouKbn.value=1;asKouzaDisable()">自動引落
				<input type="hidden" name="hidJidouKbn" value="1">
			<%Else%>
				<input type="radio" name="rdoJidouKbn" value="0" checked
				onclick="hidJidouKbn.value=0;asKouzaDisable()" >振込
				<input type="radio" name="rdoJidouKbn" value="1"
				 onclick="hidJidouKbn.value=1;asKouzaDisable()">自動引落
				<input type="hidden" name="hidJidouKbn" value="0">
			<%End If%>
			</td>
<!--add end Rev 10.11.2-->
		</tr>
<!--add sta Rev 10.11.2-->
		<%If apintShinseiFlg = 1 Then%>
		<tr height="27px">
			<%If Cstr(apintWebHakkou) = Cstr(apintShinWeb) Then	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが同じ
				xTitleColor = "red"
				xFontColor  = "black"
			Else	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが異なる
				xTitleColor = "red"
				xFontColor  = "red"
			End If%>
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>">&nbsp;
			</td>
			<td width="35%" nowrap bgcolor="<%= GD_TABLE_FIELD %>">&nbsp;
			</td>
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="<%=xTitleColor%>">請求書発行(申)</font>
			</td>
			<td width="35%" nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="3">
				<label><font color="<%=xFontColor%>">&nbsp;<%=apstrShinWebNm%></font></label>
				<input type="hidden" name="hidShinWeb" value="<%=apintShinWeb%>">
			</td>
			<%If agintPhase = 2 Then	'反映更新時は請求ﾃﾞｰﾀを申請ﾃﾞｰﾀに書き換え
				apintWebHakkou = Request("hidShinWeb")
			  End If%>
		</tr>
		<%End If%>
		<tr height="27px">
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">請求処理優先順位</font>
			</td>
			<td width="35%" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			<%Select Case Cstr(apintYusenJunni)%>
			<%Case "0"%>
				<input type="radio" name="rdoSeikyuJuni" value="2">高
				<input type="radio" name="rdoSeikyuJuni" value="1">中
				<input type="radio" name="rdoSeikyuJuni" value="0" checked>低
			<%Case "1"%>
				<input type="radio" name="rdoSeikyuJuni" value="2">高
				<input type="radio" name="rdoSeikyuJuni" value="1" checked>中
				<input type="radio" name="rdoSeikyuJuni" value="0">低
			<%Case "2"%>
				<input type="radio" name="rdoSeikyuJuni" value="2" checked>高
				<input type="radio" name="rdoSeikyuJuni" value="1">中
				<input type="radio" name="rdoSeikyuJuni" value="0">低
			<%End Select%>
			</td>
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">請求書発行</font>
			</td>
			<td width="35%" nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="3">
			<%If Cstr(apintWebHakkou) = "0" Then%>
				<input type="radio" name="rdoSeikyuHakkou" value="0" checked 
				 onclick="hidSeikyuHakkou.value=0;asSeikyuKakuteiDisable()">郵送
				<input type="radio" name="rdoSeikyuHakkou" value="1"
				 onclick="hidSeikyuHakkou.value=1;asSeikyuKakuteiDisable()">WEB発行
			    <input type="hidden" name="hidSeikyuHakkou" value="<% =apintWebHakkou %>">
			<%Else%>
				<input type="radio" name="rdoSeikyuHakkou" value="0"
				 onclick="hidSeikyuHakkou.value=0;asSeikyuKakuteiDisable()">郵送
				<input type="radio" name="rdoSeikyuHakkou" value="1" checked
				 onclick="hidSeikyuHakkou.value=1;asSeikyuKakuteiDisable()">WEB発行
			    <input type="hidden" name="hidSeikyuHakkou" value="<% =apintWebHakkou %>">
			<%End If%>
			<input type="hidden" name="hidSeikyuHakkou_Before" value="<% =apintWebHakkou %>">
			</td>
		</tr>
		<%If apintShinseiFlg = 1 Then%>
		<tr height="27px">
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="red">WEB請求確定(申)</font>
			</td>
			<%If Cstr(apintWebClFixNotif) = Cstr(apintShinWebClFixNotif) Then	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが同じ
				xTitleColor = "red"
				xFontColor  = "black"
			Else	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが異なる
				xTitleColor = "red"
				xFontColor  = "red"
			End If%>			
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>" >
			<%If Cstr(apintShinWebClFixNotif) = "1" Then%>
				<label><font color="<%=xFontColor%>">&nbsp;受ける</font></label>
			<%Else%>
				<label><font color="<%=xFontColor%>">&nbsp;受けない</font></label>
			<%End If%>
			<input type="hidden" name="hidShinWebClFixNotif" value="<%=apintShinWebClFixNotif%>">
			</td>
			<%If Cstr(apstrWebClFixMailadd) = Cstr(apstrShinWebClFixMailadd) Then	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが同じ
				xTitleColor = "red"
				xFontColor  = "black"
			Else	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが異なる
				xTitleColor = "red"
				xFontColor  = "red"
			End If%>			
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="<%=xTitleColor%>">WEB請求ﾒｰﾙ(申)</font>
			</td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="3">
				<label><font color="<%=xFontColor%>">&nbsp;<%=apstrShinWebClFixMailadd%></font></label>
			    <input type="hidden" name="hidShinWebClFixMailadd" value="<%=apstrShinWebClFixMailadd%>">
			</td>
		</tr>		
		<%End If%>
		<tr height="27px">
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">WEB請求確定</font>
			</td>
			<td width="35%" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			<%If apintWebClFixNotif = "1" Then%>
				<input type="radio" name="rdoWebClFixNotif" value="0"
				onclick="hidWebClFixNotif.value=0;asWebSeikyuMailDisable()">受けない
				<input type="radio" name="rdoWebClFixNotif" value="1" checked
				onclick="hidWebClFixNotif.value=1;asWebSeikyuMailDisable()">受ける
			    <input type="hidden" name="hidWebClFixNotif" value="<% =apintWebClFixNotif %>">
			<%Else%>
				<input type="radio" name="rdoWebClFixNotif" value="0" checked
				onclick="hidWebClFixNotif.value=0;asWebSeikyuMailDisable()">受けない
				<input type="radio" name="rdoWebClFixNotif" value="1"
				onclick="hidWebClFixNotif.value=1;asWebSeikyuMailDisable()">受ける
			    <input type="hidden" name="hidWebClFixNotif" value="<% =apintWebClFixNotif %>">
			<%End If%>
			</td>
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">WEB請求ﾒｰﾙ</font>
		    <td nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="3">
			<input name="txtWebClFixMailadd" value="<%= apstrWebClFixMailadd %>" onfocus="this.select();" style="HEIGHT:22px;WIDTH:100%" maxlength="50"></td></tr>
			</td>
		</tr>		
		<%If apintShinseiFlg = 1 Then%>
		<tr height="27px">
			<%If Cstr(aglngGinkouCd) = Cstr(apintShinGinkouCd) Then	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが同じ
				xTitleColor = "red"
				xFontColor  = "black"
			Else	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが異なる
				xTitleColor = "red"
				xFontColor  = "red"
			End If%>
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="<%=xTitleColor%>">引落銀行(申)</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="5">
				<label><font color="<%=xFontColor%>">&nbsp;<%=apstrShinGinkouNm%></font></label>
			<input type="hidden" name="hidShinGinkouCd" value="<%=apintShinGinkouCd%>">
			</td>
			<%If agintPhase = 2 Then	'反映更新時は請求ﾃﾞｰﾀを申請ﾃﾞｰﾀに書き換え
				aglngGinkouCd = Request("hidShinGinkouCd")
			  End If%>
		</tr>
		<%End If%>
<!--add end Rev 10.11.2-->		
		
<!-- add-sta 2007/04/26 -->
		<tr height="27px">
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">引落銀行</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="5">
				<select name="selHikiotoshiGinkou" style="width:290px;vertical-align:middle"
					onchange="asReloadShiten(0);">
<%	For i = 0 To UBound(apstrGinkouTbl, 2) %>
<%		If CStr(apstrGinkouTbl(0, i)) = CStr(aglngGinkouCd) Then %>
					<option value="<%=apstrGinkouTbl(0, i)%>" selected><%=apstrGinkouTbl(1, i)%></option>
<%		Else %>
					<option value="<%=apstrGinkouTbl(0, i)%>"><%=apstrGinkouTbl(1, i)%></option>
<%		End If %>
<%	Next %>
				</select>
<!--add sta Rev 10.11.2　検索ﾎﾞﾀﾝを追加-->
				<input type="text" name="txtSrchGinkou" value size="10" maxlength="8" style="vertical-align:middle">
				<input type="button" value="検索" name="btnSrchGinkou" id="btnSrchGinkou" style="HEIGHT:20px;WIDTH:50px;vertical-align:middle"
				 onclick="if (afChkSearchSyukeiCode(frmKakunin.txtSrchGinkou,4,1)){asReloadShiten(0);};">
<!--add end Rev 10.11.2-->
			</td>
<!--add sta Rev 10.11 2-->
		</tr>
		<%If apintShinseiFlg = 1 Then%>
		<tr height="27px">
			<%If Cstr(aglngGinkouShitenCd) = Cstr(apintShinShitenCd) Then	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが同じ
				xTitleColor = "red"
				xFontColor  = "black"
			Else	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが異なる
				xTitleColor = "red"
				xFontColor  = "red"
			End If%>
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="<%=xTitleColor%>">引落銀行支店(申)</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="5">
				<label><font color="<%=xFontColor%>">&nbsp;<%=apstrShinShitenNm%></font></label>
				<input type="hidden" name="hidShinShitenCd" value="<%=apintShinShitenCd%>">
			</td>
			<%If agintPhase = 2 Then	'反映更新時は請求ﾃﾞｰﾀを申請ﾃﾞｰﾀに書き換え
				aglngGinkouShitenCd = Request("hidShinShitenCd")
			  End If%>
		</tr>
		<%End If%>
<!--add end Rev 10.11 2-->
		<tr height="27px">
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">引落銀行支店</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="5">
				<iframe src="./iframe_ginkoshiten.asp?hidGinkoCd=<%=aglngGinkouCd%>&hidShitenCd=<%=aglngGinkouShitenCd%>&hidDispMode=0" name="ifraGinkouShiten" height="25px" width="295px" scrolling="no" frameborder="0" align="top">
				</iframe>
<!--				<select name="selHikiotoshiGinkouShiten" style="width:100%"> -->
<%	'				Call csMakeList(apstrGinkouShitenTbl, 1, 2, aglngGinkouShitenCd, true, aplngGinkouShitenCnt) %>
<!--				</select> -->
<!--add sta Rev 10.11.2　検索ﾎﾞﾀﾝを追加-->
				<input type="text" name="txtSrchGinShiten" value size="10" maxlength="8" style="vertical-align:middle">
				<input type="button" value="検索" name="btnSrchGinShiten" id="btnSrchGinShiten" style="HEIGHT:20px;WIDTH:50px;vertical-align:middle"
				 onclick="afChkSearchSyukeiCode(frmKakunin.txtSrchGinShiten,4,2);">
<!--add end Rev 10.11.2-->
			</td>
			<input type="hidden" name="hidShitenCd" value=<%=aglngGinkouShitenCd%>>
		</tr>
<!--add sta Rev 10.11.2-->
		<%If apintShinseiFlg = 1 Then%>
		<tr height="27px">
			<%If ((Cstr(aglngYokinSyubetu) = Cstr(apintShinYokinCd)) And (Cstr(aglngKouzaBangou) = Cstr(apstrShinKouzaNo)) And (Cstr(agstrKouzaMei) = Cstr(apstrShinKouzaNm))) Then	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが同じ
				xTitleColor = "red"
			Else	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが異なる
				xTitleColor = "red"
			End If%>
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="<%=xTitleColor%>">口座情報(申)</font></td>
			<td colspan="5" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<%If Cstr(aglngYokinSyubetu) = Cstr(apintShinYokinCd) Then	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが同じ
					xFontColor  = "black"
				Else	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが異なる
					xFontColor  = "red"
				End If%>

				<label>預金種別：</label>
				<input type="textbox" name="txtShinYokinNmo" readonly
				 style="width:80px;border:0;color:<%=xFontColor%>;background-color:<%=GD_TABLE_FIELD%>;"
				 value="<%=apstrShinYokinNm%>">
				<input type="hidden" name="hidShinYokinCd" value="<%=apintShinYokinCd%>">
				<%If agintPhase = 2 Then	'反映更新時は請求ﾃﾞｰﾀを申請ﾃﾞｰﾀに書き換え
					aglngYokinSyubetu = Request("hidShinYokinCd")
				  End If%>
					
				<%If Cstr(aglngKouzaBangou) = Cstr(apstrShinKouzaNo) Then	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが同じ
					xFontColor  = "black"
				Else	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが異なる
					xFontColor  = "red"
				End If%>
				<label>口座番号：</label>
				<input type="textbox" name="txtShinKouzaNo" readonly
				 style="width:80px;border:0;color:<%=xFontColor%>;background-color:<%=GD_TABLE_FIELD%>;"
				 value="<%=apstrShinKouzaNo%>">
				<input type="hidden" name="hidShinKouzaNo" value="<%=apstrShinKouzaNo%>">
				<%If agintPhase = 2 Then	'反映更新時は請求ﾃﾞｰﾀを申請ﾃﾞｰﾀに書き換え
					aglngKouzaBangou = Request("hidShinKouzaNo")
				  End If%>
					
				<%If Cstr(agstrKouzaMei) = Cstr(apstrShinKouzaNm) Then	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが同じ
					xFontColor  = "black"
				Else	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが異なる
					xFontColor  = "red"
				End If%>
				<label>口座名義：</label>
				<input type="textbox" name="txtShinKouzaNm" readonly
				 style="width:220px;border:0;color:<%=xFontColor%>;background-color:<%=GD_TABLE_FIELD%>;"
				 value="<%=apstrShinKouzaNm%>">&nbsp;
				<input type="hidden" name="hidShinKouzaNm" value="<%=apstrShinKouzaNm%>">
				<%If agintPhase = 2 Then	'反映更新時は請求ﾃﾞｰﾀを申請ﾃﾞｰﾀに書き換え
					agstrKouzaMei = Request("hidShinKouzaNm")
				  End If%>
			</td>
		</tr>
		<%End If%>
<!--add end Rev 10.11.2-->
		<tr height="27px">
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">口座情報</font></td>
			<td colspan="5" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<label>預金種別：</label>
					<select name="selYokinSyubetu" style="width:80px">
<%	Select Case CLng(aglngYokinSyubetu) %>
<%		Case 0 %>
						<option value="0" selected>普通</option>
						<option value="1">当座</option>
						<option value="9">選択なし</option>
<%		Case 1 %>
						<option value="0">普通</option>
						<option value="1" selected>当座</option>
						<option value="9">選択なし</option>
<%		Case Else %>
						<option value="0">普通</option>
						<option value="1">当座</option>
						<option value="9" selected>選択なし</option>
<%	End Select %>
					</select>
				&nbsp;<label>口座番号：</label>
					<input type="text" name="txtKouzaBangou" style="width:80px" maxlength="7" value="<%= aglngKouzaBangou %>">
				&nbsp;<label>口座名義：</label>
					<input type="text" name="txtKouzaMeigi" style="width:220px" maxlength="50" value="<%= agstrKouzaMei %>">
			</td>
		</tr>
<!-- add-end 2007/04/26 -->
<%
'▼Rev 9.12.3	del▼
'2009/04/21:ADD-start by katahira
	'if xJotaiKbn=6 then
%>
	<!--
	<select  name="selSyukeiKigyo" style="visibility:hidden">
		<%'call csMakeList(apstrSyukeiKigyoTbl,0,1,agstrJyoiKigyo,true,apSyukeiKigyoCnt)%>
	</select>
	<select name="selSyukeiTenpo" style="visibility:hidden">
		<%'Call csMakeList(apstrSyukeiTenpoTbl, 1, 2, agstrJyoiTenpo, true, apSyukeiTenpoCnt) %>
	</select>
	-->	
<%
	'else
'2009/04/21:ADD-end by katahira	
'▲by seike		end▲
%>
		<tr height="27px">
<!-- chg-sta 2006/01/19 by Abe -->
			<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">
<%			If CLng(aglngKigyoKbn) = 3 Then %>
				請求集計企業
<%			Else %>
				請求集計仕入先
<%			End If %>
			</font></td>
<!--			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">請求集計企業</font></td> -->
<!-- chg-end 2006/01/19 by Abe -->
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="5">
				<select name="selSyukeiKigyo" style="WIDTH: 350px"
				 onchange="csChgSecondListValue(frmKakunin.selSyukeiTenpo, frmKakunin.selSyukeiKigyo.selectedIndex,
				 				<%=agstrJyoiTenpo%>, true, true, valPattern, txtPattern, cntPattern);">
					<%call csMakeList(apstrSyukeiKigyoTbl,0,1,agstrJyoiKigyo,true,apSyukeiKigyoCnt)%>
				</select>
<!--add sta Rev 10.11.2　検索ﾎﾞﾀﾝを追加-->
				<input type="text" name="txtSrchKigyo" value size="10" maxlength="8">
				<input type="button" value="検索" name="btnSrchKigyo" id="btnSrchKigyo" style="HEIGHT:20px;WIDTH:50px"
				 onclick="if (afChkSearchSyukeiCode(frmKakunin.txtSrchKigyo,8,3)) 
				 {csChgSecondListValue(frmKakunin.selSyukeiTenpo, frmKakunin.selSyukeiKigyo.selectedIndex,
				 				<%=agstrJyoiTenpo%>, true, true, valPattern, txtPattern, cntPattern)};">
<!--add end Rev 10.11.2-->
			</td>
		</tr>
<!-- add-sta 2006/01/19 by Abe -->
		<tr>
			<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">
<%			If CLng(aglngKigyoKbn) = 3 Then %>
				請求集計店舗
<%			Else %>
				請求集計営業所
<%			End If %>
			</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="5">
				<select name="selSyukeiTenpo" style="WIDTH: 350px">
<%					Call csMakeList(apstrSyukeiTenpoTbl, 1, 2, agstrJyoiTenpo, true, apSyukeiTenpoCnt) %>
				</select>
<!--add sta Rev 10.11.2　検索ﾎﾞﾀﾝを追加-->
				<input type="text" name="txtSrchTenpo" value size="10" maxlength="8">
				<input type="button" value="検索" name="btnSrchTenpo" id="btnSrchTenpo" style="HEIGHT:20px;WIDTH:50px"
				 onclick="afChkSearchSyukeiCode(frmKakunin.txtSrchTenpo,4,4)">
<!--add end Rev 10.11.2-->
			</td>
		</tr>	
<!-- add-end 2006/01/19 by Abe -->
<%
'▼Rev 9.12.3	delete▼
'2009/04/21:ADD-start by katahira
		'end if
'2009/04/21:ADD-end by katahira	
'▲by Seike▲
%>	
		</Table><br>
	<table border="1" cellspacing="0" cellpadding="0" align="center" height="27px" width="700px">
	<tr>
		<td bgcolor="<%= GD_TABLE_TITLE %>" height="22px" colspan="4" align="center"><font color="white">宛名情報</font></td></tr>
<!--add sta Rev 10.11 2-->
	<%If apintShinseiFlg = 1 Then%>
	<tr height="27px">
		<%If Cstr(agstrPostNo) = Cstr(apstrShinYubinNo) Then	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが同じ
			xTitleColor = "red"
			xFontColor  = "black"
		Else	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが異なる
			xTitleColor = "red"
			xFontColor  = "red"
		End If%>
		<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="<%=xTitleColor%>">郵便番号(申)</font>
		</td>
		<td width="35%" bgcolor="<%= GD_TABLE_FIELD %>">
			<label><font color="<%=xFontColor%>">&nbsp;<%=apstrShinYubinNo%></font></label>
			<input type="hidden" name="hidShinYubinNo" value="<%=apstrShinYubinNo%>">
		</td>
		<%If agintPhase = 2 Then	'反映更新時は請求ﾃﾞｰﾀを申請ﾃﾞｰﾀに書き換え
			agstrPostNo = Request("hidShinYubinNo")
		  End If%>

		<%If Cstr(agstrSyamei) = Cstr(apstrShinShamei) Then	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが同じ
			xTitleColor = "red"
			xFontColor  = "black"
		Else	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが異なる
			xTitleColor = "red"
			xFontColor  = "red"
		End If%>				
		<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="<%=xTitleColor%>">請求書名称(申)</font>
		</td>
		<td width="35%" bgcolor="<%= GD_TABLE_FIELD %>">
			<label><font color="<%=xFontColor%>">&nbsp;<%=apstrShinShamei%></font></label>
			<input type="hidden" name="hidShinShamei" value="<%=apstrShinShamei%>">
		</td>
		<%If agintPhase = 2 Then	'反映更新時は請求ﾃﾞｰﾀを申請ﾃﾞｰﾀに書き換え
			agstrSyamei = Request("hidShinShamei")
		  End If%>
	</tr>
	<%End If%>
<!--add end Rev 10.11 2-->
	<tr>
		<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">郵便番号</font></td>
		<td width="35%" bgcolor="<%= GD_TABLE_FIELD %>">
			<input name="txtPostNo" value="<%= agstrPostNo %>" onfocus="this.select();" style="HEIGHT:22px;WIDTH:80px" maxlength="8">(例) 999-9999</td>
		<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">請求書名称</font></td>
		<td width="35%" bgcolor="<%= GD_TABLE_FIELD %>">
			<input name="txtSyamei" value="<%= agstrSyamei %>" onfocus="this.select();" style="HEIGHT:22px;WIDTH:100%" maxlength="40"></td>
<!--add sta Rev 10.11 2-->
	<%If apintShinseiFlg = 1 Then%>
	<tr height="27px">
		<%If Cstr(agstrAddress1Nm) = Cstr(apstrShinJusho1) Then	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが同じ
			xTitleColor = "red"
			xFontColor  = "black"
		Else	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが異なる
			xTitleColor = "red"
			xFontColor  = "red"
		End If%>
		<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="<%=xTitleColor%>">住所１(申)</font>
		</td>
		<td width="35%" bgcolor="<%= GD_TABLE_FIELD %>" colspan="3">
			<label><font color="<%=xFontColor%>">&nbsp;<%=apstrShinJusho1%></font></label>
			<input type="hidden" name="hidShinJusho1" value="<%=apstrShinJusho1%>">
		</td>
		<%If agintPhase = 2 Then	'反映更新時は請求ﾃﾞｰﾀを申請ﾃﾞｰﾀに書き換え
			agstrAddress1Nm	= Request("hidShinJusho1")
		  End If%>				
	</tr>
	<%End If%>
<!--add end Rev 10.11 2-->
	<tr>
		<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">住所１</font></td>
		<td nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="3">
			<input name="txtAddress1Nm" value="<%= agstrAddress1Nm %>" onfocus="this.select();" style="HEIGHT:22px;WIDTH:100%" maxlength="50"></td></tr>
<!--add sta Rev 10.11 2-->
	<%If apintShinseiFlg = 1 Then%>
	<tr height="27px">
		<%If Cstr(agstrAddress2Nm) = Cstr(apstrShinJusho2) Then	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが同じ
			xTitleColor = "red"
			xFontColor  = "black"
		Else	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが異なる
			xTitleColor = "red"
			xFontColor  = "red"
		End If%>
		<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="<%=xTitleColor%>">住所２(申)</font>
		</td>		
		<td width="35%" bgcolor="<%= GD_TABLE_FIELD %>">
			<label><font color="<%=xFontColor%>">&nbsp;<%=apstrShinJusho2%></font></label>
			<input type="hidden" name="hidShinJusho2" value="<%=apstrShinJusho2%>">
		</td>
		<%If agintPhase = 2 Then	'反映更新時は請求ﾃﾞｰﾀを申請ﾃﾞｰﾀに書き換え
			agstrAddress2Nm	= Request("hidShinJusho2")
		  End If%>	
		
		<%If Cstr(agstrBusyo) = Cstr(apstrShinBusho) Then	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが同じ
			xTitleColor = "red"
			xFontColor  = "black"
		Else	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが異なる
			xTitleColor = "red"
			xFontColor  = "red"
		End If%>				
		<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="<%=xTitleColor%>">部署(申)</font>
		</td>
		<td width="35%" bgcolor="<%= GD_TABLE_FIELD %>">
			<label><font color="<%=xFontColor%>">&nbsp;<%=apstrShinBusho%></font></label>
			<input type="hidden" name="hidShinBusho" value="<%=apstrShinBusho%>">
		</td>
		<%If agintPhase = 2 Then	'反映更新時は請求ﾃﾞｰﾀを申請ﾃﾞｰﾀに書き換え
			agstrBusyo = Request("hidShinBusho")
		  End If%>
	</tr>
	<%End If%>
<!--add end Rev 10.11 2-->
	<tr>
		<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">住所２</font></td>
		<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			<input name="txtAddress2Nm" value="<%= agstrAddress2Nm %>" onfocus="this.select();" style="HEIGHT:22px;WIDTH:100%" maxlength="50"></td>       
		<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">部署</font></td>
		<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			<input name="txtBusyo" value="<%= agstrBusyo %>" onfocus="this.select();" style="HEIGHT:22px;WIDTH:130px" maxlength="30"></td></tr>
<!--add sta Rev 10.11 2-->
	<%If apintShinseiFlg = 1 Then%>
	<tr height="27px">
		<%If Cstr(agstrDaihyoNm) = Cstr(apstrShinDaihyo) Then	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが同じ
			xTitleColor = "red"
			xFontColor  = "black"
		Else	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが異なる
			xTitleColor = "red"
			xFontColor  = "red"
		End If%>
		<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="<%=xTitleColor%>">代表者名(申)</font>
		</td>
		<td width="35%" bgcolor="<%= GD_TABLE_FIELD %>">
			<label><font color="<%=xFontColor%>">&nbsp;<%=apstrShinDaihyo%></font></label>
			<input type="hidden" name="hidShinDaihyo" value="<%=apstrShinDaihyo%>">
		</td>
		<%If agintPhase = 2 Then	'反映更新時は請求ﾃﾞｰﾀを申請ﾃﾞｰﾀに書き換え
			agstrDaihyoNm = Request("hidShinDaihyo")
		  End If%>
		
		<%If Cstr(agstrYakusyoku) = Cstr(apstrShinYakushoku) Then	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが同じ
			xTitleColor = "red"
			xFontColor  = "black"
		Else	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが異なる
			xTitleColor = "red"
			xFontColor  = "red"
		End If%>				
		<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="<%=xTitleColor%>">役職(敬称)(申)</font>
		</td>
		<td width="35%" bgcolor="<%= GD_TABLE_FIELD %>">
			<label><font color="<%=xFontColor%>">&nbsp;<%=apstrShinYakushoku%></font></label>
			<input type="hidden" name="hidShinYakushoku" value="<%=apstrShinYakushoku%>">
		</td>
		<%If agintPhase = 2 Then	'反映更新時は請求ﾃﾞｰﾀを申請ﾃﾞｰﾀに書き換え
			agstrYakusyoku = Request("hidShinYakushoku")
		  End If%>
	</tr>
	<%End If%>
<!--add end Rev 10.11 2-->
	<tr>
		<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">代表者名</font></td>
		<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			<input name="txtDaihyoNm" value="<%= agstrDaihyoNm %>" onfocus="this.select();" style="HEIGHT:22px;WIDTH:130px" maxlength="50"></td>
		<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">役職(敬称)</font></td>
		<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			<input name="txtYakusyoku" value="<%= agstrYakusyoku %>" onfocus="this.select();" style="HEIGHT:22px;WIDTH:130px" maxlength="30"></td></tr>
	</Table><br>

<%
'2009/04/21:ADD-start by katahira
	if xJotaiKbn=6 then
	else
'2009/04/21:ADD-end by katahira	
%>
<!-- add-sta 2006/01/19 by Abe -->
	<table border="1" cellspacing="0" cellpadding="0" width="700px" align="center">
		<tr>
			<td width="92%" bgcolor="<%= GD_TABLE_TITLE %>" height="22px" align="left"><font color="white">集約先選択</font></td>
			<td width="8%">
<%	If	xJotaiKbn = 3 Then %>
				<input type="button" value="選択" name="btnSyuyakuKigyo" style="HEIGHT: 22px; WIDTH: 100%"
					onclick="frmPop.hidPopPhase.value=3;asOpenMenuCopySubWin();">
<%	Else %>
				<input type="button" value="選択" name="btnSyuyakuSiiresaki" style="HEIGHT: 22px; WIDTH: 100%"
					onclick="frmPop.hidPopPhase.value=4;asOpenMenuCopySubWin();">
<%	End If %>
			</td>
		</tr>
<%
'2009/04/21:ADD-start by katahira
		end if
'2009/04/21:ADD-end by katahira	
%>			
	<table>
	<br>
<!-- add-end 2006/01/19 by Abe -->

	<table border="1" cellspacing="0" cellpadding="0" width="700px" align="center">
	<tr>
	<%if xJotaiKbn=3 then%>		
		<td width="92%" bgcolor="<%= GD_TABLE_TITLE %>" height="22px" colspan="3" align="center"><font color="white">課金情報</font></td>
		<td width="8%">
<!--chg sta Rev 10.11.2-->
		<%If apintShinseiTenpoFlg = 1 Then	'店舗(営業所)に請求申請有りの場合%>
			<input type="button" value="店舗(申請有)" style="color:red" name="btnTenpo" style="HEIGHT:22px;WIDTH:100%" onclick="frmPop.hidPopPhase.value=0;asOpenMenuCopySubWin();">
		<%Else%>
			<input type="button" value="店舗" name="btnTenpo" style="HEIGHT:22px;WIDTH:100%" onclick="frmPop.hidPopPhase.value=0;asOpenMenuCopySubWin();">
		<%End If%>
		</td>
<!--chg end Rev 10.11.2-->
	<%else%>
<%
'2009/04/21:ADD-start by katahira
		if xJotaiKbn=6 then
%>		
		<td width="100%" bgcolor="<%= GD_TABLE_TITLE %>" height="22px" colspan="5" align="center"><font color="white">課金情報</font></td>		
<%
		else
'2009/04/21:ADD-end by katahira	
%>
		<td width="84%" bgcolor="<%= GD_TABLE_TITLE %>" height="22px" colspan="3" align="center"><font color="white">課金情報</font></td>
		<td width="8%">
<!--chg sta Rev 10.11.2-->
		<%If apintShinseiTenpoFlg = 1 Then	'店舗(営業所)に請求申請有りの場合%>
			<input type="button" value="営業所(申請有)" style="color:red" name="btnEigyo" style="HEIGHT:22px;WIDTH:100%" onclick="frmPop.hidPopPhase.value=1;asOpenMenuCopySubWin();">
		<%Else%>
			<input type="button" value="営業所" name="btnEigyo" style="HEIGHT:22px;WIDTH:100%" onclick="frmPop.hidPopPhase.value=1;asOpenMenuCopySubWin();">
		<%End If%>
		</td>
<!--chg end Rev 10.11.2-->
		<td width="8%">
			<input type="button" value="企業" name="btnKigyo" style="HEIGHT:22px;WIDTH:100%" onclick="frmPop.hidPopPhase.value=2;asOpenMenuCopySubWin();"></td>
<%
'2009/04/21:ADD-start by katahira
		end if
'2009/04/21:ADD-end by katahira	
%>			
	<%end if%>
	</tr>
	<tr>
		<td width="50%" bgcolor="<%= GD_TABLE_TITLE %>" height="22px" align="center"><font color="white">現</font></td>
		<td width="5%">
			<input type="button" value="<<" name="btnIkou" style="HEIGHT:22px;WIDTH:100%" onclick="parent.fraMeisai.ajIkou();if(<%=xJotaiKbn%>!=3){ajDisable(0);ajDisable(1);}"></td>
		<%if xJotaiKbn=3 then%>		
				<td width="45%" bgcolor="<%= GD_TABLE_TITLE %>" colspan="2" height="22px" align="center">
		<%else%>
				<td width="45%" bgcolor="<%= GD_TABLE_TITLE %>" colspan="3" height="22px" align="center">
		<%end if%>
			<font color="white">新</font></td></tr>

	<tr height="27px">			
		<td>
		<table border="1" cellspacing="0" cellpadding="0" height="27px" width="100%">
		<tr height="27px">	
			<td colspan="" width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">&nbsp;</font></td>
			<td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">&nbsp;</td>
		</tr>
		<%if xJotaiKbn=3 then%>	
		<%else%>
		<tr height="27px">
			<td width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">課金区分</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<select size="1" name="selGenKaKbn" style="HEIGHT:22px;WIDTH:120px" onchange='ajDisable(0);'>
		<%
'2009/04/21:ADD-start by katahira
		if xJotaiKbn=6 then				
'2009/04/21:ADD-end by katahira	
				
'2009/04/21:UPD-start by katahira
'				redim apstrSelected(1,4) '配列削除
'変動(商品数)、複合追加

			redim apstrSelected(1,6) '配列削除
'2009/04/21:UPD-end by katahira					
			apstrSelected(1,1)="disabled"
			apstrSelected(1,2)="disabled"				
			apstrSelected(1,3)="disabled"
			apstrSelected(1,4)="disabled"				
			apstrSelected(1,5)="disabled"
			apstrSelected(1,6)="disabled"

			apstrSelected(0,agstrGenKaKbn)="selected"
			apstrSelected(1,agstrGenKaKbn)=""
			%>
			<option value="1" <%=apstrSelected(0,1)%>>固定金額</option>
			<option value="5" <%=apstrSelected(0,5)%>>変動(商品数)</option>
			<option value="6" <%=apstrSelected(0,6)%>>複合</option>

<%
		else

			redim apstrSelected(1,6) '配列削除
'2009/04/21:UPD-end by katahira					
			apstrSelected(1,1)="disabled"
			apstrSelected(1,2)="disabled"
			apstrSelected(1,3)="disabled"
			apstrSelected(1,4)="disabled"

'2009/04/21:ADD-start by katahira
'変動(商品数)、複合追加
			apstrSelected(1,5)="disabled"
			apstrSelected(1,6)="disabled"				
'2009/04/21:ADD-end by katahira	
					
			apstrSelected(0,agstrGenKaKbn)="selected"
			apstrSelected(1,agstrGenKaKbn)=""
			%>
			<option value="1" <%=apstrSelected(0,1)%>>固定金額</option>
			<option value="2" <%=apstrSelected(0,2)%>>変動(通過金額)</option>
			<option value="3" <%=apstrSelected(0,3)%>>変動(発注行数)</option>
			<option value="4" <%=apstrSelected(0,4)%>>変動(FAX枚数)</option>
<%
'2009/04/21:ADD-start by katahira
'変動(商品数)、複合追加
%>
			<option value="5" <%=apstrSelected(0,5)%>>変動(商品数)</option>
			<option value="6" <%=apstrSelected(0,6)%>>複合</option>
			
<%
		end if
'2009/04/21:ADD-end by katahira	
%>				
			</select></td>
		</tr>
		<%end if%>			
		
		</table>		
		</td>

		<td width="" colspan="4">
				
				
		<table border="1" cellspacing="0" cellpadding="0" height="27px" width="100%">
		<tr height="27px">	
		<td colspan="" width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">課金開始日</font></td>
		<td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			<input name="txtNewKakinFY" value="<%=aglngNewKakinFY%>" onfocus="this.select();" style="HEIGHT:20px;WIDTH:40px;text-align:right" maxlength="4">
			年
			<select size="1" name="txtNewKakinFM" style="WIDTH:40px">
				<% call asMakeMonth(aglngNewKakinFM)%>
			</select>月
			<select size="1" name="txtNewKakinFD" style="WIDTH:40px">
				<% call asMakeDate(aglngNewKakinFD) %>
			</select>日					
			<input type="hidden" name="txtNewKakinF" value="0"></td>
		</td>
		</tr>
		<%if xJotaiKbn=3 then%>	
		<%else%>
		<tr height="27px">
			<td width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">課金区分</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			<select size="1" name="selNewKaKbn" style="HEIGHT:22px;WIDTH:120px" onchange='ajDisable(1);'>
			<%
'2009/04/21:ADD-start by katahira
			if xJotaiKbn=6 then
'変動(商品数)、複合追加
			redim apstrSelected(1,6) '配列削除
'2009/04/21:UPD-end by katahira					
			apstrSelected(1,1)="disabled"
			apstrSelected(1,2)="disabled"				
			apstrSelected(1,3)="disabled"
			apstrSelected(1,4)="disabled"				
			apstrSelected(1,5)="disabled"
			apstrSelected(1,6)="disabled"				
'2009/04/21:ADD-end by katahira					
			apstrSelected(0,agstrNewKaKbn)="selected"
			apstrSelected(1,agstrNewKaKbn)=""
			%>
			<option value="1" <%=apstrSelected(0,1)%>>固定金額</option>
			<option value="5" <%=apstrSelected(0,5)%>>変動(商品数)</option>
			<option value="6" <%=apstrSelected(0,6)%>>複合</option>
			<%				
			else
'2009/04/21:ADD-end by katahira					
'2009/04/21:UPD-start by katahira
'				redim apstrSelected(1,4) '配列削除
'変動(商品数)、複合追加
			redim apstrSelected(1,6) '配列削除
'2009/04/21:UPD-end by katahira					
			apstrSelected(1,1)="disabled"
			apstrSelected(1,2)="disabled"
			apstrSelected(1,3)="disabled"
			apstrSelected(1,4)="disabled"
'2009/04/21:ADD-start by katahira
'変動(商品数)、複合追加
			apstrSelected(1,5)="disabled"
			apstrSelected(1,6)="disabled"				
'2009/04/21:ADD-end by katahira					
			apstrSelected(0,agstrNewKaKbn)="selected"
			apstrSelected(1,agstrNewKaKbn)=""
			%>
			<option value="1" <%=apstrSelected(0,1)%>>固定金額</option>
			<option value="2" <%=apstrSelected(0,2)%>>変動(通過金額)</option>
			<option value="3" <%=apstrSelected(0,3)%>>変動(発注行数)</option>
			<option value="4" <%=apstrSelected(0,4)%>>変動(FAX枚数)</option>
<%
'2009/04/21:ADD-start by katahira
'変動(商品数)、複合追加
%>
			<option value="5" <%=apstrSelected(0,5)%>>変動(商品数)</option>
			<option value="6" <%=apstrSelected(0,6)%>>複合</option>
<%
'2009/04/21:ADD-start by katahira
			end if
'2009/04/21:ADD-end by katahira	
%>	
				
			</select></td>
		</tr>
		<%end if%>			
		
		</table>

		</td>

		</td>
		</td></tr>	
	<%if xJotaiKbn=2 then%>	
		<tr><td bgcolor="<%= GD_TABLE_TITLE %>" height="22px" colspan="5" align="center"><font color="white">受注管理システム</font>
		</td></tr>	
	<% else %>	
		<%if xJotaiKbn=6 then%>	
		<tr><td bgcolor="<%= GD_TABLE_TITLE %>" height="22px" colspan="5" align="center"><font color="white">食の安心情報</font>
		</td></tr>	
		<%end if%>		
	<%end if%>	
		
	<tr><td>
	<table border="1" cellspacing="0" cellpadding="0" height="27px" width="100%" frame="void">				
	<%if xJotaiKbn=3 then%>		
		<tr height="27px">
			<td width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">本部金額</font></td>
				<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtGHonbuKin" value="<%= FormatNumber(aglngGHonbuKin,0) %>" onBlur="afKakinKeisan('txtGHonbuKin','txtGTenpoKin','txtGTenpoSu','txtGKakinKin');"
				 onfocus="this.select();" onchange="afCanmaFormat('txtGHonbuKin','本部金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
				<input type="hidden" name="hidchkTNm1" value="txtGHonbuKin"></font></td>
				<input type="hidden" name="hidchkNm1" value="現本部金額"></font></td>
				<input type="hidden" name="hidKin1" value="0"></td>
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">店舗金額</font></td>
				<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtGTenpoKin" value="<%= FormatNumber(aglngGTenpoKin,0) %>" onBlur="afKakinKeisan('txtGHonbuKin','txtGTenpoKin','txtGTenpoSu','txtGKakinKin');"
				 onfocus="this.select();" onchange="afCanmaFormat('txtGTenpoKin','店舗金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
				<input type="hidden" name="hidchkTNm2" value="txtGTenpoKin"></font></td>
				<input type="hidden" name="hidchkNm2" value="現店舗金額"></font></td>
				<input type="hidden" name="hidKin2" value="0"></td>
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">店舗数</font></td>
				<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtGTenpoSu" value="<%= aglngGTenpoSu%>" onBlur="afKakinKeisan('txtGHonbuKin','txtGTenpoKin','txtGTenpoSu','txtGKakinKin');"
				 onfocus="this.select();" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="3"></td></tr>
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">課金金額</font></td>
				<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtGKakinKin" value="<%= FormatNumber(aglngGKakinKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGKakinKin','課金金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
				<input type="hidden" name="hidchkTNm3" value="txtGKakinKin"></font></td>
				<input type="hidden" name="hidchkNm3" value="現課金金額"></font></td>
				<input type="hidden" name="hidKin3" value="0"></td>
	<%else%>	
		<tr height="27px">
			<td  width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">固定金額</font></td>
				<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input type="text" name="txtGKoteiKin" <%=apstrSelected(1,1) %> value="<%= FormatNumber(aglngGKoteiKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGKoteiKin','固定金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
				<input type="hidden" name="hidchkTNm1" value="txtGKoteiKin"></font></td>
				<input type="hidden" name="hidchkNm1" value="現固定金額"></font></td>
				<input type="hidden" name="hidKin1" value="0"></td>
<%
'2009/04/21:ADD-start by katahira
		if xJotaiKbn=6 then
%>
		<input type="hidden" name="hidchkTNm10" value="0">
		<input type="hidden" name="hidchkNm10" value="現請求下限額">
		<input type="hidden" name="hidKin10" value="0">
<%
		else
'2009/04/21:ADD-end by katahira	
%>				
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">料率</font></td>
				<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtGRyoritu" <%=apstrSelected(1,2) %> value="<%= FormatNumber(aglngGRyoritu,2) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGRyoritu','料率','5');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="5">％</td></tr>
				<input type="hidden" name="hidGRyoritu" value="0"></td>
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">請求下限額</font></td>
				<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtGSeiKagenKin" value="<%= FormatNumber(aglngGSeiKagenKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGSeiKagenKin','請求下限額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
				<input type="hidden" name="hidchkTNm10" value="txtGSeiKagenKin"></font></td>
				<input type="hidden" name="hidchkNm10" value="現請求下限額"></font></td>
				<input type="hidden" name="hidKin10" value="0"></td>				
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">発注行課金単価</font></td>
				<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtGHatyuTanka" <%=apstrSelected(1,3) %> value="<%= FormatNumber(aglngGHatyuTanka,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGHatyuTanka','発注行課金単価','5');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="5"></td></tr>
				<input type="hidden" name="hidGHatyuTanka" value="0"></td>
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">FAX枚数課金単価</font></td>
				<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtGFaxTanka" <%=apstrSelected(1,4) %> value="<%= FormatNumber(aglngGFaxTanka,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGFaxTanka','FAX枚数課金単価','5');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="5"></td></tr>
				<input type="hidden" name="hidGFaxTanka" value="0"></td>

<%
'2009/04/21:ADD-start by katahira
		end if
'2009/04/21:ADD-end by katahira	
%>	


			
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">下限金額</font></td>
				<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtGKagenKin" value="<%= FormatNumber(aglngGKagenKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGKagenKin','下限金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
				<input type="hidden" name="hidchkTNm2" value="txtGKagenKin"></font></td>
				<input type="hidden" name="hidchkNm2" value="現下限金額"></font></td>
				<input type="hidden" name="hidKin2" value="0"></td>				
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">上限金額</font></td>
				<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtGJogenKin" value="<%= FormatNumber(aglngGJogenKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGJogenKin','上限金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
				<input type="hidden" name="hidchkTNm3" value="txtGJogenKin"></font></td>
				<input type="hidden" name="hidchkNm3" value="現上限金額"></font></td>
				<input type="hidden" name="hidKin3" value="0"></td>
						
	<%end if%>
		
		
					
	</table></td>
	<%if xJotaiKbn=3 then%>		
		<td colspan="3">
	<%else%>
		<td colspan="4">
	<%end if%>
		<table border="1" cellspacing="0" cellpadding="0" height="27px" onfocus="this.select();" width="100%" frame="void">
	</TD>
	<%if xJotaiKbn=3 then%>		
		<tr height="27px">
			<td width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">本部金額</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtNHonbuKin" value="<%= FormatNumber(aglngNHonbuKin,0) %>" onBlur="afKakinKeisan('txtNHonbuKin','txtNTenpoKin','txtNTenpoSu','txtNKakinKin');"
				 onfocus="this.select();" onchange="afCanmaFormat('txtNHonbuKin','本部金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
				<input type="hidden" name="hidchkTNm4" value="txtNHonbuKin"></font></td>
				<input type="hidden" name="hidchkNm4" value="新本部金額"></font></td>
				<input type="hidden" name="hidKin4" value="0"></td>
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">店舗金額</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtNTenpoKin" value="<%= FormatNumber(aglngNTenpoKin,0) %>" onBlur="afKakinKeisan('txtNHonbuKin','txtNTenpoKin','txtNTenpoSu','txtNKakinKin');"
				 onfocus="this.select();" onchange="afCanmaFormat('txtNTenpoKin','店舗金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
				<input type="hidden" name="hidchkTNm5" value="txtNTenpoKin"></font></td>
				<input type="hidden" name="hidchkNm5" value="新店舗金額"></font></td>
				<input type="hidden" name="hidKin5" value="0"></td>
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">店舗数</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtNTenpoSu" value="<%= aglngNTenpoSu%>" onfocus="this.select();" onBlur="afKakinKeisan('txtNHonbuKin','txtNTenpoKin','txtNTenpoSu','txtNKakinKin');"
				 style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="3"></td></tr>
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">課金金額</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtNKakinKin" value="<%= FormatNumber(aglngNKakinKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNKakinKin','課金金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
				<input type="hidden" name="hidchkTNm6" value="txtNKakinKin"></font></td>
				<input type="hidden" name="hidchkNm6" value="新課金金額"></font></td>
				<input type="hidden" name="hidKin6" value="0"></td>
	<%else%>		

		<tr height="27px">
			<td  width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">固定金額</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtNKoteiKin" <%=apstrSelected(1,1) %> value="<%= FormatNumber(aglngNKoteiKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNKoteiKin','固定金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
				<input type="hidden" name="hidchkTNm4" value="txtNKoteiKin"></font></td>
				<input type="hidden" name="hidchkNm4" value="新固定金額"></font></td>
				<input type="hidden" name="hidKin4" value="0"></td>
<%
'2009/04/21:ADD-start by katahira
		if xJotaiKbn=6 then
%>
		<input type="hidden" name="hidchkTNm11" value="0">
		<input type="hidden" name="hidchkNm11" value="新請求下限額">
		<input type="hidden" name="hidKin11" value="0">
		<input type="hidden" name="hidGShoKoteiKin" value="0">
		<input type="hidden" name="hidNShoKoteiKin" value="0">
<%
		else
'2009/04/21:ADD-end by katahira	
%>			
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">料率</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtNRyoritu" <%=apstrSelected(1,2) %> value="<%= FormatNumber(aglngNRyoritu,2) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNRyoritu','料率','5');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="5">％</td></tr>
				<input type="hidden" name="hidNRyoritu" value="0"></td>
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">請求下限額</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtNSeiKagenKin" value="<%= FormatNumber(aglngNSeiKagenKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNSeiKagenKin','請求下限額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
				<input type="hidden" name="hidchkTNm11" value="txtNSeiKagenKin"></font></td>
				<input type="hidden" name="hidchkNm11" value="新請求下限額"></font></td>
				<input type="hidden" name="hidKin11" value="0"></td>		
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">発注行課金単価</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtNHatyuTanka" <%=apstrSelected(1,3) %> value="<%= FormatNumber(aglngNHatyuTanka,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNHatyuTanka','発注行課金単価','5');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="5"></td></tr>
				<input type="hidden" name="hidNHatyuTanka" value="0"></td>
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">FAX枚数課金単価</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtNFaxTanka" <%=apstrSelected(1,4) %> value="<%= FormatNumber(aglngNFaxTanka,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNFaxTanka','FAX枚数課金単価','5');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="5"></td></tr>
				<input type="hidden" name="hidNFaxTanka" value="0"></td>

<%
'2009/04/21:ADD-start by katahira
		end if
'2009/04/21:ADD-end by katahira	
%>	
			
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">下限金額</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtNKagenKin" value="<%= FormatNumber(aglngNKagenKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNKagenKin','下限金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
				<input type="hidden" name="hidchkTNm5" value="txtNKagenKin"></font></td>
				<input type="hidden" name="hidchkNm5" value="新下限金額"></font></td>
				<input type="hidden" name="hidKin5" value="0"></td>			
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">上限金額</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtNJogenKin" value="<%= FormatNumber(aglngNJogenKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNJogenKin','上限金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
				<input type="hidden" name="hidchkTNm6" value="txtNJogenKin"></font></td>
				<input type="hidden" name="hidchkNm6" value="新上限金額"></font></td>
				<input type="hidden" name="hidKin6" value="0"></td>
				
	<%end if%>	
		
		
			
	</table>
	</td></tr>
	
	<%if xJotaiKbn=2 then%>	
	<tr><td bgcolor="<%= GD_TABLE_TITLE %>" height="22px" colspan="5" align="center"><font color="white">食の安心情報</font>
	</td></tr>	
	<%end if%>			
	<%if xJotaiKbn<>3 then%>

	<tr height="27px">			
		<td>
		<table border="1" cellspacing="0" cellpadding="0" height="27px" width="100%">
		<%'▼Rev9.12.3	add▼%>
		<%if xJotaiKbn=2 then%>
		<tr>
		    <td colspan="" width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">新料金体系</font></td>
		    <td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
		        <input type="checkbox" name="chkGShoNewRyokin" value="1" <%If agblnGShoNewRyokin Then Response.Write("checked")%> onchange='afDisabledJishaKanren(this.checked, 0);'>
		    </td>
		</tr>
		<tr><td colspan="" width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">食の安心情報基本料金</font></td>
		<td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
		    <input name="txtGShoKoteiKin" <%=apstrSelected(1,5) %> value="<%= FormatNumber(aglngGShoKoteiKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGShoKoteiKin','固定金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
		    <input type="hidden" name="hidGShoKoteiKin" value="0">
		</td>
		<%end if%>
		<%'▲by Seike	end▲%>
		<tr><td colspan="" width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">商品数課金単価</font></td>
		<td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
		<input name="txtGShosuTanka" <%=apstrSelected(1,5) %> value="<%= FormatNumber(aglngGShosuTanka,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGShosuTanka','商品数課金単価','5');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="5"></td></tr>
		<input type="hidden" name="hidGShosuTanka" value="0">
		</td>
		<%if xJotaiKbn=2 then%>
			<tr><td colspan="" width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">下限金額</font></td>
			<td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			<input name="txtGShoKagenKin" value="<%= FormatNumber(aglngGShoKagenKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGShoKagenKin','下限金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
			<input type="hidden" name="hidchkTNm12" value="txtGShoKagenKin"></font>
			<input type="hidden" name="hidchkNm12" value="現商品下限金額"></font>
			<input type="hidden" name="hidKin12" value="0">
			
			
			</td>
			<tr><td colspan="" width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">上限金額</font></td>
			<td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			<input name="txtGShoJogenKin"  value="<%= FormatNumber(aglngGShoJogenKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGShoJogenKin','上限金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
			<input type="hidden" name="hidchkTNm13" value="txtGShoJogenKin"></font>
			<input type="hidden" name="hidchkNm13" value="現商品上限金額"></font>
			<input type="hidden" name="hidKin13" value="0">
			
			</td>
			<tr>
			    <td colspan="" width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">自社管理食材数固定金額</font></td>
			    <td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			        <input name="txtGShoJishaKoteiKingaku" value="<%= FormatNumber(aglngGShoJishaKoteiKingaku,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGShoJishaKoteiKingaku','自社管理食材数固定金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11">
			        <input type="hidden" name="hidGShoJishaKoteiKingaku" value="0">
			    </td>
			</tr>
			<tr>
			    <td colspan="" width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">自社管理食材数課金単価</font></td>
			    <td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			        <input name="txtGShoJishaKakinTanka" value="<%= FormatNumber(aglngGShoJishaKakinTanka,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGShoJishaKakinTanka','自社管理食材数課金単価','5');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="5">
			        <input type="hidden" name="hidGShoJishaKakinTanka" value="0">
			    </td>
			</tr>
			<tr>
			    <td colspan="" width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">自社管理食材数上限金額</font></td>
			    <td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			        <input name="txtGShoJishaJogenKingaku" value="<%= FormatNumber(aglngGShoJishaJogenKingaku,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGShoJishaJogenKingaku','自社管理食材数上限金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11">
			        <input type="hidden" name="hidGShoJishaJogenKingaku" value="0">
			    </td>
			</tr>
			<tr>
			    <td colspan="" width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">関連付け商品数固定金額</font></td>
			    <td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			        <input name="txtGShoKanrenKoteiKingaku" value="<%= FormatNumber(aglngGShoKanrenKoteiKingaku,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGShoKanrenKoteiKingaku','関連付け商品数固定金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11">
			        <input type="hidden" name="hidGShoKanrenKoteiKingaku" value="0">
			    </td>
			</tr>
			<tr>
			    <td colspan="" width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">関連付け商品数課金単価</font></td>
			    <td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			        <input name="txtGShoKanrenKakinTanka" value="<%= FormatNumber(aglngGShoKanrenKakinTanka,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGShoKanrenKakinTanka','関連付け商品数課金単価','5');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="5">
			        <input type="hidden" name="hidGShoKanrenKakinTanka" value="0">
			    </td>
			</tr>
			<tr>
			    <td colspan="" width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">関連付け商品数上限金額</font></td>
			    <td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			        <input name="txtGShoKanrenJogenKingaku" value="<%= FormatNumber(aglngGShoKanrenJogenKingaku,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGShoKanrenJogenKingaku','関連付け商品数上限金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11">
			        <input type="hidden" name="hidGShoKanrenJogenKingaku" value="0">
			    </td>
			</tr>
		<%end if%>
		</table>
		</td>
		<td width="" colspan="4">
		<table border="1" cellspacing="0" cellpadding="0" height="27px" width="100%">
		<%'▼Rev9.12.3	add▼%>
		<%if xJotaiKbn=2 then%>
		<tr>
		    <td colspan="" width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">新料金体系</font></td>
		    <td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
		        <input type="checkbox" name="chkNShoNewRyokin" value="1" <%If agblnNShoNewRyokin Then Response.Write("checked")%> onchange='afDisabledJishaKanren(this.checked, 1);'>
		    </td>
		</tr>
		<tr><td colspan="" width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">食の安心情報基本料金</font></td>
		<td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
		    <input name="txtNShoKoteiKin" <%=apstrSelected(1,5) %> value="<%= FormatNumber(aglngNShoKoteiKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNShoKoteiKin','固定金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
		    <input type="hidden" name="hidNShoKoteiKin" value="0">
		</td>
		<%end if%>
		<%'▲by Seike	end▲%>
		<tr><td colspan="" width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">商品数課金単価</font></td>
		<td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			<input name="txtNShosuTanka" <%=apstrSelected(1,5) %> value="<%= FormatNumber(aglngNShosuTanka,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNShosuTanka','商品数課金単価','5');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="5"></td></tr>
			<input type="hidden" name="hidNShosuTanka" value="0">
		</td>
		<%if xJotaiKbn=2 then%>
			<tr><td colspan="" width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">下限金額</font></td>
			<td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			<input name="txtNShoKagenKin" value="<%= FormatNumber(aglngNShoKagenKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNShoKagenKin','下限金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
			<input type="hidden" name="hidchkTNm14" value="txtNShoKagenKin"></font>
			<input type="hidden" name="hidchkNm14" value="新商品下限金額"></font>
			<input type="hidden" name="hidKin14" value="0">	
			</td>
			<tr><td colspan="" width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">上限金額</font></td>
			<td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			<input name="txtNShoJogenKin"  value="<%= FormatNumber(aglngNShoJogenKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNShoJogenKin','上限金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
			<input type="hidden" name="hidchkTNm15" value="txtNShoJogenKin"></font>
			<input type="hidden" name="hidchkNm15" value="新商品上限金額"></font>
			<input type="hidden" name="hidKin15" value="0">
			</td>
			<tr>
			    <td colspan="" width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">自社管理食材数固定金額</font></td>
			    <td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			        <input name="txtNShoJishaKoteiKingaku" value="<%= FormatNumber(aglngNShoJishaKoteiKingaku,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNShoJishaKoteiKingaku','自社管理食材数固定金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11">
			        <input type="hidden" name="hidNShoJishaKoteiKingaku" value="0">
			    </td>
			</tr>
			<tr>
			    <td colspan="" width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">自社管理食材数課金単価</font></td>
			    <td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			        <input name="txtNShoJishaKakinTanka" value="<%= FormatNumber(aglngNShoJishaKakinTanka,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNShoJishaKakinTanka','自社管理食材数課金単価','5');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="5">
			        <input type="hidden" name="hidNShoJishaKakinTanka" value="0">
			    </td>
			</tr>
			<tr>
			    <td colspan="" width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">自社管理食材数上限金額</font></td>
			    <td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			        <input name="txtNShoJishaJogenKingaku" value="<%= FormatNumber(aglngNShoJishaJogenKingaku,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNShoJishaJogenKingaku','自社管理食材数上限金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11">
			        <input type="hidden" name="hidNShoJishaJogenKingaku" value="0">
			    </td>
			</tr>
			<tr>
			    <td colspan="" width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">関連付け商品数固定金額</font></td>
			    <td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			        <input name="txtNShoKanrenKoteiKingaku" value="<%= FormatNumber(aglngNShoKanrenKoteiKingaku,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNShoKanrenKoteiKingaku','関連付け商品数関連付け商品数固定金額固定金額固定金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11">
			        <input type="hidden" name="hidNShoKanrenKoteiKingaku" value="0">
			    </td>
			</tr>
			<tr>
			    <td colspan="" width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">関連付け商品数課金単価</font></td>
			    <td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			        <input name="txtNShoKanrenKakinTanka" value="<%= FormatNumber(aglngNShoKanrenKakinTanka,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNShoKanrenKakinTanka','関連付け商品数課金単価','5');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="5">
			        <input type="hidden" name="hidNShoKanrenKakinTanka" value="0">
			    </td>
			</tr>
			<tr>
			    <td colspan="" width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">関連付け商品数上限金額</font></td>
			    <td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			        <input name="txtNShoKanrenJogenKingaku" value="<%= FormatNumber(aglngNShoKanrenJogenKingaku,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNShoKanrenJogenKingaku','関連付け商品数上限金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11">
			        <input type="hidden" name="hidNShoKanrenJogenKingaku" value="0">
			    </td>
			</tr>
		<%end if%>
		</table>
		</td>

		</td>
		</td></tr>
	
	
	<%end if%>

	</table>
		
	<table border="1" cellspacing="0" cellpadding="0" align="center" height="27px" width="700px" >
	<br><tr>
		<td bgcolor="<%= GD_TABLE_TITLE %>" height="22px" colspan="4" align="center"><font color="white">その他情報</font></td></tr>
	<tr>
		<tr height="27px">
			<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">調整項目名1</font></td>
			<td width="35%" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtTyoseiNm1" value="<%= agstrTyoseiNm1 %>" onfocus="this.select();" style="HEIGHT:22px;WIDTH:100%" maxlength="50"></td>
			<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">調整金額1</font></td>
			<td width="35%" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtTyoseiKin1" value="<%= FormatNumber(agstrTyoseiKin1,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtTyoseiKin1','調整金額1','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
				<input type="hidden" name="hidchkTNm7" value="txtTyoseiKin1"></font></td>
				<input type="hidden" name="hidchkNm7" value="調整金額1"></font></td>
				<input type="hidden" name="hidKin7" value="0"></td>
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">調整項目名2</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtTyoseiNm2" value="<%= agstrTyoseiNm2 %>" onfocus="this.select();" style="HEIGHT:22px;WIDTH:100%" maxlength="50"></td>
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">調整金額2</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtTyoseiKin2" value="<%= FormatNumber(agstrTyoseiKin2,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtTyoseiKin2','調整金額2','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
				<input type="hidden" name="hidchkTNm8" value="txtTyoseiKin2"></font></td>
				<input type="hidden" name="hidchkNm8" value="調整金額2"></font></td>
				<input type="hidden" name="hidKin8" value="0"></td>
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">加入金</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtKanyuKin" value="<%= FormatNumber(aglngKanyuKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtKanyuKin','加入金','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td>
				<input type="hidden" name="hidchkTNm9" value="txtKanyuKin"></font></td>
				<input type="hidden" name="hidchkNm9" value="加入金"></font></td>
				<input type="hidden" name="hidKin9" value="0"></td>
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">&nbsp;</font></td>
			<td bgcolor="<%= GD_TABLE_FIELD %>">&nbsp;</td></tr>
<%		for i=1 to 10	%>
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">システム<%= i%></font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="3">
<%			if i<4 then	%>
				<select size="1" name="selSystem<%= i%>" style="HEIGHT:22px;WIDTH:180px">
<%				select case agstrSystem(i)
				case ""		%>
					<option value="" selected>指定なし</option>
					<option value="発注買掛管理ｼｽﾃﾑ">発注買掛管理ｼｽﾃﾑ</option>
					<option value="売上管理ｼｽﾃﾑ">売上管理ｼｽﾃﾑ</option>
					<option value="新勤怠管理ｼｽﾃﾑ">新勤怠管理ｼｽﾃﾑ</option>
					<option value="簡易損益管理ｼｽﾃﾑ">簡易損益管理ｼｽﾃﾑ</option>
					<option value="受注管理ｼｽﾃﾑ">受注管理ｼｽﾃﾑ</option>
					<option value="売上管理ｼｽﾃﾑ(ﾛｰｶﾙ集信)">売上管理ｼｽﾃﾑ(ﾛｰｶﾙ集信)</option>
					<option value="売上管理ｼｽﾃﾑ(自動集信)">売上管理ｼｽﾃﾑ(自動集信)</option>
					<option value="ｼﾌﾄ管理ｼｽﾃﾑ">ｼﾌﾄ管理ｼｽﾃﾑ</option>
					<option value="棚卸管理ｼｽﾃﾑ">棚卸管理ｼｽﾃﾑ</option>
					<option value="在庫・棚卸管理ｼｽﾃﾑ">在庫・棚卸管理ｼｽﾃﾑ</option>
					<option value="勤怠管理ｼｽﾃﾑ">勤怠管理ｼｽﾃﾑ</option>
<%				case "発注買掛管理ｼｽﾃﾑ"		%>
					<option value="">指定なし</option>
					<option value="発注買掛管理ｼｽﾃﾑ" selected>発注買掛管理ｼｽﾃﾑ</option>
					<option value="売上管理ｼｽﾃﾑ">売上管理ｼｽﾃﾑ</option>
					<option value="新勤怠管理ｼｽﾃﾑ">新勤怠管理ｼｽﾃﾑ</option>
					<option value="簡易損益管理ｼｽﾃﾑ">簡易損益管理ｼｽﾃﾑ</option>
					<option value="受注管理ｼｽﾃﾑ">受注管理ｼｽﾃﾑ</option>
					<option value="売上管理ｼｽﾃﾑ(ﾛｰｶﾙ集信)">売上管理ｼｽﾃﾑ(ﾛｰｶﾙ集信)</option>
					<option value="売上管理ｼｽﾃﾑ(自動集信)">売上管理ｼｽﾃﾑ(自動集信)</option>
					<option value="ｼﾌﾄ管理ｼｽﾃﾑ">ｼﾌﾄ管理ｼｽﾃﾑ</option>
					<option value="棚卸管理ｼｽﾃﾑ">棚卸管理ｼｽﾃﾑ</option>
					<option value="在庫・棚卸管理ｼｽﾃﾑ">在庫・棚卸管理ｼｽﾃﾑ</option>
					<option value="勤怠管理ｼｽﾃﾑ">勤怠管理ｼｽﾃﾑ</option>
<%				case "売上管理ｼｽﾃﾑ"		%>
					<option value="">指定なし</option>
					<option value="発注買掛管理ｼｽﾃﾑ">発注買掛管理ｼｽﾃﾑ</option>
					<option value="売上管理ｼｽﾃﾑ" selected>売上管理ｼｽﾃﾑ</option>
					<option value="新勤怠管理ｼｽﾃﾑ">新勤怠管理ｼｽﾃﾑ</option>
					<option value="簡易損益管理ｼｽﾃﾑ">簡易損益管理ｼｽﾃﾑ</option>
					<option value="受注管理ｼｽﾃﾑ">受注管理ｼｽﾃﾑ</option>
					<option value="売上管理ｼｽﾃﾑ(ﾛｰｶﾙ集信)">売上管理ｼｽﾃﾑ(ﾛｰｶﾙ集信)</option>
					<option value="売上管理ｼｽﾃﾑ(自動集信)">売上管理ｼｽﾃﾑ(自動集信)</option>
					<option value="ｼﾌﾄ管理ｼｽﾃﾑ">ｼﾌﾄ管理ｼｽﾃﾑ</option>
					<option value="棚卸管理ｼｽﾃﾑ">棚卸管理ｼｽﾃﾑ</option>
					<option value="在庫・棚卸管理ｼｽﾃﾑ">在庫・棚卸管理ｼｽﾃﾑ</option>
					<option value="勤怠管理ｼｽﾃﾑ">勤怠管理ｼｽﾃﾑ</option>
<%				case "新勤怠管理ｼｽﾃﾑ"		%>
					<option value="">指定なし</option>
					<option value="発注買掛管理ｼｽﾃﾑ">発注買掛管理ｼｽﾃﾑ</option>
					<option value="売上管理ｼｽﾃﾑ">売上管理ｼｽﾃﾑ</option>
					<option value="新勤怠管理ｼｽﾃﾑ" selected>新勤怠管理ｼｽﾃﾑ</option>
					<option value="簡易損益管理ｼｽﾃﾑ">簡易損益管理ｼｽﾃﾑ</option>
					<option value="受注管理ｼｽﾃﾑ">受注管理ｼｽﾃﾑ</option>
					<option value="売上管理ｼｽﾃﾑ(ﾛｰｶﾙ集信)">売上管理ｼｽﾃﾑ(ﾛｰｶﾙ集信)</option>
					<option value="売上管理ｼｽﾃﾑ(自動集信)">売上管理ｼｽﾃﾑ(自動集信)</option>
					<option value="ｼﾌﾄ管理ｼｽﾃﾑ">ｼﾌﾄ管理ｼｽﾃﾑ</option>
					<option value="棚卸管理ｼｽﾃﾑ">棚卸管理ｼｽﾃﾑ</option>
					<option value="在庫・棚卸管理ｼｽﾃﾑ">在庫・棚卸管理ｼｽﾃﾑ</option>
					<option value="勤怠管理ｼｽﾃﾑ">勤怠管理ｼｽﾃﾑ</option>
<%				case "簡易損益管理ｼｽﾃﾑ"		%>
					<option value="">指定なし</option>
					<option value="発注買掛管理ｼｽﾃﾑ">発注買掛管理ｼｽﾃﾑ</option>
					<option value="売上管理ｼｽﾃﾑ">売上管理ｼｽﾃﾑ</option>
					<option value="新勤怠管理ｼｽﾃﾑ">新勤怠管理ｼｽﾃﾑ</option>
					<option value="簡易損益管理ｼｽﾃﾑ" selected>簡易損益管理ｼｽﾃﾑ</option>
					<option value="受注管理ｼｽﾃﾑ">受注管理ｼｽﾃﾑ</option>
					<option value="売上管理ｼｽﾃﾑ(ﾛｰｶﾙ集信)">売上管理ｼｽﾃﾑ(ﾛｰｶﾙ集信)</option>
					<option value="売上管理ｼｽﾃﾑ(自動集信)">売上管理ｼｽﾃﾑ(自動集信)</option>
					<option value="ｼﾌﾄ管理ｼｽﾃﾑ">ｼﾌﾄ管理ｼｽﾃﾑ</option>
					<option value="棚卸管理ｼｽﾃﾑ">棚卸管理ｼｽﾃﾑ</option>
					<option value="在庫・棚卸管理ｼｽﾃﾑ">在庫・棚卸管理ｼｽﾃﾑ</option>
					<option value="勤怠管理ｼｽﾃﾑ">勤怠管理ｼｽﾃﾑ</option>
<%				case "受注管理ｼｽﾃﾑ"		%>
					<option value="">指定なし</option>
					<option value="発注買掛管理ｼｽﾃﾑ">発注買掛管理ｼｽﾃﾑ</option>
					<option value="売上管理ｼｽﾃﾑ">売上管理ｼｽﾃﾑ</option>
					<option value="新勤怠管理ｼｽﾃﾑ">新勤怠管理ｼｽﾃﾑ</option>
					<option value="簡易損益管理ｼｽﾃﾑ">簡易損益管理ｼｽﾃﾑ</option>
					<option value="受注管理ｼｽﾃﾑ" selected>受注管理ｼｽﾃﾑ</option>
					<option value="売上管理ｼｽﾃﾑ(ﾛｰｶﾙ集信)">売上管理ｼｽﾃﾑ(ﾛｰｶﾙ集信)</option>
					<option value="売上管理ｼｽﾃﾑ(自動集信)">売上管理ｼｽﾃﾑ(自動集信)</option>
					<option value="ｼﾌﾄ管理ｼｽﾃﾑ">ｼﾌﾄ管理ｼｽﾃﾑ</option>
					<option value="棚卸管理ｼｽﾃﾑ">棚卸管理ｼｽﾃﾑ</option>
					<option value="在庫・棚卸管理ｼｽﾃﾑ">在庫・棚卸管理ｼｽﾃﾑ</option>
					<option value="勤怠管理ｼｽﾃﾑ">勤怠管理ｼｽﾃﾑ</option>
<%				case "売上管理ｼｽﾃﾑ(ﾛｰｶﾙ集信)"		%>
					<option value="">指定なし</option>
					<option value="発注買掛管理ｼｽﾃﾑ">発注買掛管理ｼｽﾃﾑ</option>
					<option value="売上管理ｼｽﾃﾑ">売上管理ｼｽﾃﾑ</option>
					<option value="新勤怠管理ｼｽﾃﾑ">新勤怠管理ｼｽﾃﾑ</option>
					<option value="簡易損益管理ｼｽﾃﾑ">簡易損益管理ｼｽﾃﾑ</option>
					<option value="受注管理ｼｽﾃﾑ">受注管理ｼｽﾃﾑ</option>
					<option value="売上管理ｼｽﾃﾑ(ﾛｰｶﾙ集信)" selected>売上管理ｼｽﾃﾑ(ﾛｰｶﾙ集信)</option>
					<option value="売上管理ｼｽﾃﾑ(自動集信)">売上管理ｼｽﾃﾑ(自動集信)</option>
					<option value="ｼﾌﾄ管理ｼｽﾃﾑ">ｼﾌﾄ管理ｼｽﾃﾑ</option>
					<option value="棚卸管理ｼｽﾃﾑ">棚卸管理ｼｽﾃﾑ</option>
					<option value="在庫・棚卸管理ｼｽﾃﾑ">在庫・棚卸管理ｼｽﾃﾑ</option>
					<option value="勤怠管理ｼｽﾃﾑ">勤怠管理ｼｽﾃﾑ</option>
<%				case "売上管理ｼｽﾃﾑ(自動集信)"		%>
					<option value="">指定なし</option>
					<option value="発注買掛管理ｼｽﾃﾑ">発注買掛管理ｼｽﾃﾑ</option>
					<option value="売上管理ｼｽﾃﾑ">売上管理ｼｽﾃﾑ</option>
					<option value="新勤怠管理ｼｽﾃﾑ">新勤怠管理ｼｽﾃﾑ</option>
					<option value="簡易損益管理ｼｽﾃﾑ">簡易損益管理ｼｽﾃﾑ</option>
					<option value="受注管理ｼｽﾃﾑ">受注管理ｼｽﾃﾑ</option>
					<option value="売上管理ｼｽﾃﾑ(ﾛｰｶﾙ集信)">売上管理ｼｽﾃﾑ(ﾛｰｶﾙ集信)</option>
					<option value="売上管理ｼｽﾃﾑ(自動集信)" selected>売上管理ｼｽﾃﾑ(自動集信)</option>
					<option value="ｼﾌﾄ管理ｼｽﾃﾑ">ｼﾌﾄ管理ｼｽﾃﾑ</option>
					<option value="棚卸管理ｼｽﾃﾑ">棚卸管理ｼｽﾃﾑ</option>
					<option value="在庫・棚卸管理ｼｽﾃﾑ">在庫・棚卸管理ｼｽﾃﾑ</option>
					<option value="勤怠管理ｼｽﾃﾑ">勤怠管理ｼｽﾃﾑ</option>
<%				case "ｼﾌﾄ管理ｼｽﾃﾑ"		%>
					<option value="">指定なし</option>
					<option value="発注買掛管理ｼｽﾃﾑ">発注買掛管理ｼｽﾃﾑ</option>
					<option value="売上管理ｼｽﾃﾑ">売上管理ｼｽﾃﾑ</option>
					<option value="新勤怠管理ｼｽﾃﾑ">新勤怠管理ｼｽﾃﾑ</option>
					<option value="簡易損益管理ｼｽﾃﾑ">簡易損益管理ｼｽﾃﾑ</option>
					<option value="受注管理ｼｽﾃﾑ">受注管理ｼｽﾃﾑ</option>
					<option value="売上管理ｼｽﾃﾑ(ﾛｰｶﾙ集信)">売上管理ｼｽﾃﾑ(ﾛｰｶﾙ集信)</option>
					<option value="売上管理ｼｽﾃﾑ(自動集信)">売上管理ｼｽﾃﾑ(自動集信)</option>
					<option value="ｼﾌﾄ管理ｼｽﾃﾑ" selected>ｼﾌﾄ管理ｼｽﾃﾑ</option>
					<option value="棚卸管理ｼｽﾃﾑ">棚卸管理ｼｽﾃﾑ</option>
					<option value="在庫・棚卸管理ｼｽﾃﾑ">在庫・棚卸管理ｼｽﾃﾑ</option>
					<option value="勤怠管理ｼｽﾃﾑ">勤怠管理ｼｽﾃﾑ</option>
<%				case "棚卸管理ｼｽﾃﾑ"		%>
					<option value="">指定なし</option>
					<option value="発注買掛管理ｼｽﾃﾑ">発注買掛管理ｼｽﾃﾑ</option>
					<option value="売上管理ｼｽﾃﾑ">売上管理ｼｽﾃﾑ</option>
					<option value="新勤怠管理ｼｽﾃﾑ">新勤怠管理ｼｽﾃﾑ</option>
					<option value="簡易損益管理ｼｽﾃﾑ">簡易損益管理ｼｽﾃﾑ</option>
					<option value="受注管理ｼｽﾃﾑ">受注管理ｼｽﾃﾑ</option>
					<option value="売上管理ｼｽﾃﾑ(ﾛｰｶﾙ集信)">売上管理ｼｽﾃﾑ(ﾛｰｶﾙ集信)</option>
					<option value="売上管理ｼｽﾃﾑ(自動集信)">売上管理ｼｽﾃﾑ(自動集信)</option>
					<option value="ｼﾌﾄ管理ｼｽﾃﾑ">ｼﾌﾄ管理ｼｽﾃﾑ</option>
					<option value="棚卸管理ｼｽﾃﾑ" selected>棚卸管理ｼｽﾃﾑ</option>
					<option value="在庫・棚卸管理ｼｽﾃﾑ">在庫・棚卸管理ｼｽﾃﾑ</option>
					<option value="勤怠管理ｼｽﾃﾑ">勤怠管理ｼｽﾃﾑ</option>
<%				case "在庫・棚卸管理ｼｽﾃﾑ"		%>
					<option value="">指定なし</option>
					<option value="発注買掛管理ｼｽﾃﾑ">発注買掛管理ｼｽﾃﾑ</option>
					<option value="売上管理ｼｽﾃﾑ">売上管理ｼｽﾃﾑ</option>
					<option value="新勤怠管理ｼｽﾃﾑ">新勤怠管理ｼｽﾃﾑ</option>
					<option value="簡易損益管理ｼｽﾃﾑ">簡易損益管理ｼｽﾃﾑ</option>
					<option value="受注管理ｼｽﾃﾑ">受注管理ｼｽﾃﾑ</option>
					<option value="売上管理ｼｽﾃﾑ(ﾛｰｶﾙ集信)">売上管理ｼｽﾃﾑ(ﾛｰｶﾙ集信)</option>
					<option value="売上管理ｼｽﾃﾑ(自動集信)">売上管理ｼｽﾃﾑ(自動集信)</option>
					<option value="ｼﾌﾄ管理ｼｽﾃﾑ">ｼﾌﾄ管理ｼｽﾃﾑ</option>
					<option value="棚卸管理ｼｽﾃﾑ">棚卸管理ｼｽﾃﾑ</option>
					<option value="在庫・棚卸管理ｼｽﾃﾑ" selected>在庫・棚卸管理ｼｽﾃﾑ</option>
					<option value="勤怠管理ｼｽﾃﾑ">勤怠管理ｼｽﾃﾑ</option>
<%				case "勤怠管理ｼｽﾃﾑ"		%>
					<option value="">指定なし</option>
					<option value="発注買掛管理ｼｽﾃﾑ">発注買掛管理ｼｽﾃﾑ</option>
					<option value="売上管理ｼｽﾃﾑ">売上管理ｼｽﾃﾑ</option>
					<option value="新勤怠管理ｼｽﾃﾑ">新勤怠管理ｼｽﾃﾑ</option>
					<option value="簡易損益管理ｼｽﾃﾑ">簡易損益管理ｼｽﾃﾑ</option>
					<option value="受注管理ｼｽﾃﾑ">受注管理ｼｽﾃﾑ</option>
					<option value="売上管理ｼｽﾃﾑ(ﾛｰｶﾙ集信)">売上管理ｼｽﾃﾑ(ﾛｰｶﾙ集信)</option>
					<option value="売上管理ｼｽﾃﾑ(自動集信)">売上管理ｼｽﾃﾑ(自動集信)</option>
					<option value="ｼﾌﾄ管理ｼｽﾃﾑ">ｼﾌﾄ管理ｼｽﾃﾑ</option>
					<option value="棚卸管理ｼｽﾃﾑ">棚卸管理ｼｽﾃﾑ</option>
					<option value="在庫・棚卸管理ｼｽﾃﾑ">在庫・棚卸管理ｼｽﾃﾑ</option>
					<option value="勤怠管理ｼｽﾃﾑ" selected>勤怠管理ｼｽﾃﾑ</option>
<%				end select	%>
				</select>
<%			else	%>
				<input name="selSystem<%= i%>" value="<%= agstrSystem(i) %>"
				 onfocus="this.select();" style="HEIGHT:22px;WIDTH:180px" maxlength="50">
<%			end if	%>
				&nbsp;&nbsp;&nbsp;
				単価<input name="txtTanka<%= i%>" value="<%= agstrTanka(i) %>"
				     onfocus="this.select();"
				     onchange="afSysKeisan('txtTanka<%= i%>','txtTenpo<%= i%>','hidKingaku<%= i%>',<%= i%>);"
				     style="text-align:right;HEIGHT:22px;WIDTH:60px" maxlength="6">
				&nbsp;&nbsp;&nbsp;
				店舗数<input name="txtTenpo<%= i%>" value="<%= agstrTenpo(i) %>"
				       onfocus="this.select();"
				       onchange="afSysKeisan('txtTanka<%= i%>','txtTenpo<%= i%>','hidKingaku<%= i%>',<%= i%>);"
				       style="text-align:right;HEIGHT:22px;WIDTH:30px" maxlength="3">
				&nbsp;&nbsp;&nbsp;
				金額：<font id="Kingaku<%= i%>" name="divKingaku<%= i%>"><%= agstrKingaku(i) %></font>
				<input type="hidden" name="hidKingaku<%= i%>" value="<%= agstrKingaku(i) %>">
			</td></tr>
<%		next	%>
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">明細出力</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="3">
<%				select case agstrMeisaiFlg
				case "1"		%>
					<input type="radio" name="rdoMeisaiFlg" value="1" onclick="hidMeisaiFlg.value =1;" checked>有
					<input type="radio" name="rdoMeisaiFlg" value="0" onclick="hidMeisaiFlg.value =0;">無
					<input type="hidden" name="hidMeisaiFlg" value="1">
<%				case else		%>
					<input type="radio" name="rdoMeisaiFlg" value="1" onclick="hidMeisaiFlg.value =1;">有
					<input type="radio" name="rdoMeisaiFlg" value="0" onclick="hidMeisaiFlg.value =0;" checked>無
					<input type="hidden" name="hidMeisaiFlg" value="0">
<%				end select	%>
			</td></tr>
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">備考</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="3">
				<input name="txtBikou" value="<%= agstrBikou %>" onfocus="this.select();" style="HEIGHT:22px;WIDTH:100%" maxlength="50"></td></tr>
		</table>
	    <table border="0" cellspacing="0" cellpadding="0" align="center" height="27px" width="700px" >		
	        <tr height="27px">
			    <td nowrap><input type="checkbox" name="chkJidouMail" value="1"><font color="red">ASPITからのお知らせを自動登録</font>
			    </td>
		    </tr>						
		</table>
<%
'2009/04/21:ADD-start by katahira
%>	
		<input type="hidden" name="hidJotaiKbn" value="<%=xJotaiKbn%>">
<%
'2009/04/21:ADD-end by katahira	
%>	
		  
	</form>
	<form name="frmShiten" action="./iframe_ginkoshiten.asp" method="post" target="ifraGinkouShiten" onsubmit="return false;">
		<input type="hidden" name="hidGinkoCd">
		<input type="hidden" name="hidShitenCd" value="<%=aglngGinkouShitenCd%>">
		<input type="hidden" name="hidDispMode" value="0">
		<input type="hidden" name="hidJidouKbn" value="<%=agstrJidou%>">
	</form>
	<p>

<%
end sub
%>
<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/12/16 Ver 001 版数を001とする  by Motono
'*  更新履歴　: 2005/10/24 Ver 002 改善要望対応  by toho大森
'*  更新履歴　: 2009/04/21 Rev 9.4.21 メーカー請求、複合請求対応 by 片平
'*　更新履歴　: 2010/11/02 Rev 10.11.2 項目【WEB発行,請求処理優先順】を追加　by 神田
'*　更新履歴　: 2011/05/20 Rev 11.5.20 WEB請求通知、ASPITお知らせ自動登録の追加　by T.Yamamura
'*　更新履歴　: 2011/09/13 Rev 11.9.13 企業時、営業担当者項目の追加　by 酒匂
'*　        　: Rev 24.12.11 V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'************************************************************************
Dim agstrTemp		'検索結果格納変数
Dim apintRecCont	'更新レコード件数
Dim apIdx			
Dim apintAspitInfoFlg			
	
	on error resume next

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(P_CON_MSG_CODE_ERR)
		exit sub
	end if
       	
	if Request("hidrdoKbn")=3 then	'企業
		xTable="企業"
		xJotaiKbn=CON_HONBU
'2009/04/21:UPD-start by katahira
'	else	'仕入先	
'		xTable="仕入先"
'		xJotaiKbn=2
	else
		if Request("hidrdoKbn")=6 then	'
			xTable="メーカー"
			xJotaiKbn=CON_MAKERKBN
		else	'仕入先
			xTable="仕入先"
			xJotaiKbn=CON_SIIRE
		end if

'2009/04/21:UPD-end by katahira			

	end if

    '請求書発行が"郵送"から"WEB発行"に切り替わった際,請求書モジュール追加の対象ﾕｰｻﾞﾃﾞｰﾀ取得
    aglngUserTotalCnt = 0
    If Request("hidSeikyuHakkou_Before") = "0" AND Request("rdoSeikyuHakkou") = "1" Then
        If Not afGetUserData(xJotaiKbn,P_CON_MEISAI_NORMAL,False) Then
            call asDisplayMsg(P_CON_MSG_CODE_ERR)
	        Exit Sub
        End If
    End If

'add sta Rev 11.9.13  

	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans	

	if xJotaiKbn=CON_HONBU then  '企業時のみ M_企業営業担当者の登録更新
		If Not(afInsertEigyoTanto) Then
			Call asDisplayMsg(P_CON_MSG_CODE_ERR)
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ add Rev 11.9.13
			Exit Sub
		End If	
	end if
'add end Rev 11.9.13




	'ASPITお知らせ自動更新処理
	'ASPITお知らせ自動更新処理
    apintAspitInfoFlg = 0
    if Request("chkJidouMail") = 1 then
        select case afAspitinfoUpd()
        case 0
            apintAspitInfoFlg = 0
        case 1
            apintAspitInfoFlg = 1
        case 2
            apintAspitInfoFlg = 2
        end select
    end if


'add sta Rev 10.11.2
	'*** D_請求_申請 の反映済ﾌﾗｸﾞの更新 ***
	'申請情報があり、かつ反映ﾎﾞﾀﾝを押下した時のみ更新処理
	If (Request("hidShinKigyoKbn") <> "") And (Request("hidHanneiFlg") <> "") Then
		If Not(afHanneiKoushin) Then
			Call asDisplayMsg(P_CON_MSG_CODE_ERR)
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ add Rev 11.9.13
			Exit Sub
		End If
	End If
'add end Rev 10.11.2
	
	'SQL文作成
	xStr = " SELECT D_請求.企業区分,M_" & xTable & "." & xTable & "名称,D_請求.契約開始日,D_請求.契約終了日,"
	xStr = xStr & " D_請求.郵便番号,D_請求.社名,D_請求.住所1,D_請求.住所2,D_請求.部署,D_請求.代表者名,"
	xStr = xStr & " D_請求.役職,D_請求.現課金区分,D_請求.現本部金額,D_請求.現店舗金額,D_請求.現店舗数,"
	xStr = xStr & " D_請求.現課金金額,D_請求.現料率,D_請求.現発注行課金単価,D_請求.現FAX枚数課金単価,"
	xStr = xStr & " D_請求.現下限金額,D_請求.現上限金額,D_請求.現固定金額,"
	xStr = xStr & " D_請求.新課金開始日,D_請求.新課金区分,D_請求.新本部金額,D_請求.新店舗金額,"
	xStr = xStr & " D_請求.新店舗数,D_請求.新課金金額,D_請求.新料率,D_請求.新発注行課金単価,"
	xStr = xStr & " D_請求.新FAX枚数課金単価,D_請求.新下限金額,D_請求.新上限金額,D_請求.新固定金額,"
	xStr = xStr & " D_請求.調整項目名1,D_請求.調整金額1,D_請求.調整項目名2,D_請求.調整金額2,"
	xStr = xStr & " D_請求.加入金,D_請求.停止区分,D_請求.停止日付,D_請求.備考"
	'追加
	xStr = xStr & " ,D_請求.現請求下限額,D_請求.新請求下限額"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目名1,D_請求.ｼｽﾃﾑ明細項目単価1"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目店舗数1,D_請求.ｼｽﾃﾑ明細項目金額1"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目名2,D_請求.ｼｽﾃﾑ明細項目単価2"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目店舗数2,D_請求.ｼｽﾃﾑ明細項目金額2"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目名3,D_請求.ｼｽﾃﾑ明細項目単価3"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目店舗数3,D_請求.ｼｽﾃﾑ明細項目金額3"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目名4,D_請求.ｼｽﾃﾑ明細項目単価4"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目店舗数4,D_請求.ｼｽﾃﾑ明細項目金額4"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目名5,D_請求.ｼｽﾃﾑ明細項目単価5"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目店舗数5,D_請求.ｼｽﾃﾑ明細項目金額5"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目名6,D_請求.ｼｽﾃﾑ明細項目単価6"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目店舗数6,D_請求.ｼｽﾃﾑ明細項目金額6"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目名7,D_請求.ｼｽﾃﾑ明細項目単価7"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目店舗数7,D_請求.ｼｽﾃﾑ明細項目金額7"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目名8,D_請求.ｼｽﾃﾑ明細項目単価8"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目店舗数8,D_請求.ｼｽﾃﾑ明細項目金額8"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目名9,D_請求.ｼｽﾃﾑ明細項目単価9"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目店舗数9,D_請求.ｼｽﾃﾑ明細項目金額9"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目名10,D_請求.ｼｽﾃﾑ明細項目単価10"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細項目店舗数10,D_請求.ｼｽﾃﾑ明細項目金額10"
	xStr = xStr & " ,D_請求.ｼｽﾃﾑ明細出力ﾌﾗｸﾞ,D_請求.上位企業CD"
	xStr = xStr & " ,D_請求.請求予定月,D_請求.請求予定日"
	xStr = xStr & " ,D_請求.請求期間区分,D_請求.請求開始月"
	xStr = xStr & " ,D_請求.自動引落区分"

'2009/04/21:UPD-start by katahira
'	xStr = xStr & " FROM D_請求 INNER JOIN M_" & xTable & "  ON D_請求.企業CD = M_" & xTable & "." & xTable & "CD"
'	xStr = xStr & " WHERE M_" & xTable & "." & xTable & "CD = " & aglngKigyoCd
'	xStr = xStr & " AND D_請求.企業区分 = " & xJotaiKbn

	if Request("hidrdoKbn")=6 then	'メーカー
		xStr = xStr & " FROM D_請求 INNER JOIN M_" & xTable & "  ON D_請求.企業CD = M_" & xTable & ".ASPITﾒｰｶｰCD"
		xStr = xStr & " WHERE M_" & xTable & ".ASPITﾒｰｶｰCD = " & aglngKigyoCd
		xStr = xStr & " AND D_請求.企業区分 = " & xJotaiKbn	
	else
		xStr = xStr & " FROM D_請求 INNER JOIN M_" & xTable & "  ON D_請求.企業CD = M_" & xTable & "." & xTable & "CD"
		xStr = xStr & " WHERE M_" & xTable & "." & xTable & "CD = " & aglngKigyoCd
		xStr = xStr & " AND D_請求.企業区分 = " & xJotaiKbn	
	end if
'2009/04/21:UPD-end by katahira

	
	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf010")
		call asDisplayMsg(P_CON_MSG_CODE_ERR)
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ add Rev 11.9.13
		exit sub
	end if

	if objRS.EOF then
		'データがすでに登録されている時の処理
'		call asDisplayMsg(P_CON_MSG_CODE_KIGYO_CODE_DUPLICATED)
	else
		'データ更新
		xStr = "UPDATE D_請求 SET "
		xStr = xStr & "契約開始日 = '" & Format(Request("txtKeiyakuFY") & "/" & Request("txtKeiyakuFM") & "/" & Request("txtKeiyakuFD"),"yyyy/mm/dd") & "',"
		if Request("txtKeiyakuT") = "" or isnull(Request("txtKeiyakuT")) or Request("txtKeiyakuT") = "/0/0"then
			xStr = xStr & "契約終了日 = '9999/99/99',"
		else
			xStr = xStr & "契約終了日 = '" & Format(Request("txtKeiyakuT"),"yyyy/mm/dd") & "',"
		end if
		xStr = xStr & "郵便番号 = '" & Request("txtPostNo") & "',"
		xStr = xStr & "社名 = '" & Request("txtSyamei") & "',"
		xStr = xStr & "住所1 = '" & Request("txtAddress1Nm") & "',"
		xStr = xStr & "住所2 = '" & Request("txtAddress2Nm") & "',"
		xStr = xStr & "部署 = '" & Request("txtBusyo") & "',"
		xStr = xStr & "代表者名 = '" & Request("txtDaihyoNm") & "',"
		xStr = xStr & "役職 = '" & Request("txtYakusyoku") & "',"
		if xJotaiKbn=3 then
			For apIdx=1 to 9
				xStr = xStr & Request("hidchkNm" & apIdx) & "=" & Request("hidKin" & apIdx) & ","
			Next
			xStr = xStr & "現課金区分 = 0,"
			xStr = xStr & "現店舗数 = " & Request("txtGTenpoSu") & "," 				
			xStr = xStr & "新課金区分 = 0,"
			xStr = xStr & "新店舗数 = " & Request("txtNTenpoSu") & "," 			
		else
		
'2009/04/21:UPD-end by katahira	
'			For apIdx=2 to 11
'				select case apIdx
'				case 4
'				case 3,6
'					if Request("hidKin" & apIdx)="" or isnull(Request("hidKin" & apIdx)) or Request("hidKin" & apIdx)=0 then	
'						xStr = xStr & Request("hidchkNm" & apIdx) & "=999999999,"
'					else
'						xStr = xStr & Request("hidchkNm" & apIdx) & "=" & Request("hidKin" & apIdx) & ","
'					end if
'				case else
''2009/04/21:UPD-start by katahira
''					xStr = xStr & Request("hidchkNm" & apIdx) & "=" & Request("hidKin" & apIdx) & ","		
'					if xJotaiKbn=6 and apIdx=10 then	'メーカー
'						apIdx=apIdx+1	
'					else
'						xStr = xStr & Request("hidchkNm" & apIdx) & "=" & Request("hidKin" & apIdx) & ","						
'					end if
''2009/04/21:UPD-end by katahira	
'				end select
'			Next
''2009/04/21:UPD-start by katahira

			'メーカー時
			if xJotaiKbn=6 then

				For apIdx=2 to 11
					select case apIdx

					case 2
						xStr = xStr & " 現商品下限金額=" & Request("hidKin" & apIdx) & ","
					case 3
						if Request("hidKin" & apIdx)="" or isnull(Request("hidKin" & apIdx)) or Request("hidKin" & apIdx)=0 then	
							xStr = xStr & " 現商品上限金額=999999999,"
						else
							xStr = xStr & " 現商品上限金額=" & Request("hidKin" & apIdx) & ","
						end if		
					case 4
					case 5
						xStr = xStr & " 新商品下限金額=" & Request("hidKin" & apIdx) & ","
					case 6
						if Request("hidKin" & apIdx)="" or isnull(Request("hidKin" & apIdx)) or Request("hidKin" & apIdx)=0 then	
							xStr = xStr & " 新商品上限金額=999999999,"
						else
							xStr = xStr & " 新商品上限金額=" & Request("hidKin" & apIdx) & ","
						end if																										
					case else	
						if xJotaiKbn=6 and apIdx=10 then	'メーカー
							apIdx=apIdx+1	
						else
							xStr = xStr & Request("hidchkNm" & apIdx) & "=" & Request("hidKin" & apIdx) & ","						
						end if

					end select
				Next
							
			'仕入先時
			else
				For apIdx=2 to 15
					select case apIdx
					case 4
					case 3,6,13,15
					    If Not ((Request("chkGShoNewRyokin") = 1 And apIdx = 13) Or (Request("chkNShoNewRyokin") = 1 And apIdx = 15)) Then
						    '上限金額が非活性時、更新対象から外す
						    if Request("hidKin" & apIdx)="" or isnull(Request("hidKin" & apIdx)) or Request("hidKin" & apIdx)=0 then	
				    		    xStr = xStr & Request("hidchkNm" & apIdx) & "=999999999,"
				    	    else
				    		    xStr = xStr & Request("hidchkNm" & apIdx) & "=" & Request("hidKin" & apIdx) & ","
				    	    end if
					    End If
					case else	
						if xJotaiKbn=6 and apIdx=10 then	'メーカー
							apIdx=apIdx+1	
						else
						    If Not ((Request("chkGShoNewRyokin") = 1 And apIdx = 12) Or (Request("chkNShoNewRyokin") = 1 And apIdx = 14)) Then
							    '下限金額が非活性時、更新対象から外す
								xStr = xStr & Request("hidchkNm" & apIdx) & "=" & Request("hidKin" & apIdx) & ","
						    End If
						end if

					end select
				Next
				If Request("chkGShoNewRyokin") = "" Then
				    xStr = xStr & "現新料金体系ﾌﾗｸﾞ = 0,"
				Else
				    xStr = xStr & "現新料金体系ﾌﾗｸﾞ = " & Request("chkGShoNewRyokin") & ","
				End If
				If Request("chkNShoNewRyokin") = "" Then
				    xStr = xStr & "新新料金体系ﾌﾗｸﾞ = 0,"
				Else
				    xStr = xStr & "新新料金体系ﾌﾗｸﾞ = " & Request("chkNShoNewRyokin") & ","
				End If
			end if			



'2009/04/21:UPD-start by katahira		


'			xStr = xStr & "現課金区分 = '" & Request("selGenKaKbn") & "',"
			if Request("selGenKaKbn") = "6" then
				xStr = xStr & "現課金区分 = 9,"
			else
				xStr = xStr & "現課金区分 = " & Request("selGenKaKbn") & ","
			end if
'2009/04/21:UPD-end by katahira			

			select case  Request("selGenKaKbn")

'2009/04/21:UPD-start by katahira
'			case 1'固定
'				xStr = xStr & Request("hidchkNm1") & "=" & Request("hidKin1") & ","
'				xStr = xStr & "現料率 = 0,"				
'				xStr = xStr & "現発注行課金単価 = 0,"			
'				xStr = xStr & "現FAX枚数課金単価 = 0,"	
'			case 2'率
'				xStr = xStr & Request("hidchkNm1") & "= 0,"
'				xStr = xStr & "現料率 = " & Request("hidGRyoritu") & ","				
'				xStr = xStr & "現発注行課金単価 = 0,"			
'				xStr = xStr & "現FAX枚数課金単価 = 0,"	
'			case 3'発注行
'				xStr = xStr & Request("hidchkNm1") & "= 0,"
'				xStr = xStr & "現料率 = 0,"				
'				xStr = xStr & "現発注行課金単価 = " & Request("hidGHatyuTanka") & ","			
'				xStr = xStr & "現FAX枚数課金単価 = 0,"	
'			case else'FAX
'				xStr = xStr & Request("hidchkNm1") & "= 0,"
'				xStr = xStr & "現料率 = 0,"				
'				xStr = xStr & "現発注行課金単価 = 0,"			
'				xStr = xStr & "現FAX枚数課金単価 = " & Request("hidGFaxTanka") & ","	

			case 1'固定
				xStr = xStr & Request("hidchkNm1") & "=" & Request("hidKin1") & ","
				xStr = xStr & "現料率 = 0,"				
				xStr = xStr & "現発注行課金単価 = 0,"			
				xStr = xStr & "現FAX枚数課金単価 = 0,"
			case 2'率
				xStr = xStr & Request("hidchkNm1") & "= 0,"
				xStr = xStr & "現料率 = " & Request("hidGRyoritu") & ","				
				xStr = xStr & "現発注行課金単価 = 0,"			
				xStr = xStr & "現FAX枚数課金単価 = 0,"
			case 3'発注行
				xStr = xStr & Request("hidchkNm1") & "= 0,"
				xStr = xStr & "現料率 = 0,"				
				xStr = xStr & "現発注行課金単価 = " & Request("hidGHatyuTanka") & ","			
				xStr = xStr & "現FAX枚数課金単価 = 0,"
			case 4'FAX
				xStr = xStr & Request("hidchkNm1") & "= 0,"
				xStr = xStr & "現料率 = 0,"				
				xStr = xStr & "現発注行課金単価 = 0,"			
				xStr = xStr & "現FAX枚数課金単価 = " & Request("hidGFaxTanka") & ","
			case 5'商品数
				xStr = xStr & Request("hidchkNm1") & "= 0,"
				xStr = xStr & "現料率 = 0,"				
				xStr = xStr & "現発注行課金単価 = 0,"	
				xStr = xStr & "現FAX枚数課金単価 = 0,"							
				'▼Rev 9.12.3	add▼
				xStr = xStr & "現商品固定金額 = " & Request("hidGShoKoteiKin") & ","
				'▲by Seike		end▲
				If Request("chkGShoNewRyokin") Then
				    xStr = xStr & "現自社管理食材数固定金額 = " & Request("hidGShoJishaKoteiKingaku") & ","
				    xStr = xStr & "現自社管理食材数課金単価 = " & Request("hidGShoJishaKakinTanka") & ","
				    xStr = xStr & "現自社管理食材数上限金額 = " & Request("hidGShoJishaJogenKingaku") & ","
				    xStr = xStr & "現関連付け商品数固定金額 = " & Request("hidGShoKanrenKoteiKingaku") & ","
				    xStr = xStr & "現関連付け商品数課金単価 = " & Request("hidGShoKanrenKakinTanka") & ","
				    xStr = xStr & "現関連付け商品数上限金額 = " & Request("hidGShoKanrenJogenKingaku") & ","
				Else
				    xStr = xStr & "現商品数課金単価 = " & Request("hidGShosuTanka") & ","
				End If
				
			case else'複合
				
				xStr = xStr & Request("hidchkNm1") & "= '" & Request("hidKin1") & "',"
				
				if Request("hidNRyoritu") = "" then
					xStr = xStr & "現料率 = 0,"	
				else
					xStr = xStr & "現料率 = " & Request("hidGRyoritu") & ","
				end if 	
							
				if Request("hidGHatyuTanka") = "" then
					xStr = xStr & "現発注行課金単価 = 0,"	
				else
					xStr = xStr & "現発注行課金単価 = " & Request("hidGHatyuTanka") & ","	
				end if 	
							
				if Request("hidGFaxTanka") = "" then
					xStr = xStr & "現FAX枚数課金単価 = 0,"	
				else
					xStr = xStr & "現FAX枚数課金単価 = " & Request("hidGFaxTanka") & ","	
				end if 
							
				'▼Rev 9.12.3	add▼
				if Request("hidGShoKoteiKin") = "" then
					xStr = xStr & "現商品固定金額 = 0,"	
				else
					xStr = xStr & "現商品固定金額 = " & Request("hidGShoKoteiKin") & ","
				end if 				
				'▲by Seike		end▲
'2009/04/21:UPD-end by katahira					
				If Request("chkGShoNewRyokin") Then
				    xStr = xStr & "現自社管理食材数固定金額 = " & Request("hidGShoJishaKoteiKingaku") & ","
				    xStr = xStr & "現自社管理食材数課金単価 = " & Request("hidGShoJishaKakinTanka") & ","
				    xStr = xStr & "現自社管理食材数上限金額 = " & Request("hidGShoJishaJogenKingaku") & ","
				    xStr = xStr & "現関連付け商品数固定金額 = " & Request("hidGShoKanrenKoteiKingaku") & ","
				    xStr = xStr & "現関連付け商品数課金単価 = " & Request("hidGShoKanrenKakinTanka") & ","
				    xStr = xStr & "現関連付け商品数上限金額 = " & Request("hidGShoKanrenJogenKingaku") & ","
				Else
				    If Request("hidGShosuTanka") = "" Then
				        xStr = xStr & "現商品数課金単価 = 0,"
				    Else
				        xStr = xStr & "現商品数課金単価 = " & Request("hidGShosuTanka") & ","
				    End If
				End If
			end select	
			
'2009/04/21:UPD-start by katahira
'			xStr = xStr & "新課金区分 = '" & Request("selNewKaKbn") & "',"
			if Request("selNewKaKbn") = "6" then
				xStr = xStr & "新課金区分 = 9,"
			else
				xStr = xStr & "新課金区分 = " & Request("selNewKaKbn") & ","
			end if
'2009/04/21:UPD-end by katahira				

			select case  Request("selNewKaKbn")	
'2009/04/21:UPD-start by katahira
'			case 1'固定
'				xStr = xStr & Request("hidchkNm4") & "= '" & Request("hidKin4") & "',"
'				xStr = xStr & "新料率 = 0,"				
'				xStr = xStr & "新発注行課金単価 = 0,"			
'				xStr = xStr & "新FAX枚数課金単価 = 0,"	
'			case 2'率
'				xStr = xStr & Request("hidchkNm4") & "= 0,"
'				xStr = xStr & "新料率 = " & Request("hidNRyoritu") & ","				
'				xStr = xStr & "新発注行課金単価 = 0,"			
'				xStr = xStr & "新FAX枚数課金単価 = 0,"	
'			case 3'発注行
'				xStr = xStr & Request("hidchkNm4") & "= 0,"
'				xStr = xStr & "新料率 = 0,"				
'				xStr = xStr & "新発注行課金単価 = " & Request("hidNHatyuTanka") & ","			
'				xStr = xStr & "新FAX枚数課金単価 = 0,"
'			case else'FAX
'				xStr = xStr & Request("hidchkNm4") & "= 0,"
'				xStr = xStr & "新料率 = 0,"				
'				xStr = xStr & "新発注行課金単価 = 0,"			
'				xStr = xStr & "新FAX枚数課金単価 = " & Request("hidNFaxTanka") & ","	

			case 1'固定
				xStr = xStr & Request("hidchkNm4") & "= '" & Request("hidKin4") & "',"
				xStr = xStr & "新料率 = 0,"				
				xStr = xStr & "新発注行課金単価 = 0,"			
				xStr = xStr & "新FAX枚数課金単価 = 0,"
			case 2'率
				xStr = xStr & Request("hidchkNm4") & "= 0,"
				xStr = xStr & "新料率 = " & Request("hidNRyoritu") & ","
				xStr = xStr & "新発注行課金単価 = 0,"			
				xStr = xStr & "新FAX枚数課金単価 = 0,"
			case 3'発注行
				xStr = xStr & Request("hidchkNm4") & "= 0,"
				xStr = xStr & "新料率 = 0,"				
				xStr = xStr & "新発注行課金単価 = " & Request("hidNHatyuTanka") & ","
				xStr = xStr & "新FAX枚数課金単価 = 0,"
			case 4'FAX
				xStr = xStr & Request("hidchkNm4") & "= 0,"
				xStr = xStr & "新料率 = 0,"				
				xStr = xStr & "新発注行課金単価 = 0,"			
				xStr = xStr & "新FAX枚数課金単価 = " & Request("hidNFaxTanka") & ","
			case 5'商品数
				xStr = xStr & Request("hidchkNm4") & "= 0,"
				xStr = xStr & "新料率 = 0,"				
				xStr = xStr & "新発注行課金単価 = 0,"	
				xStr = xStr & "新FAX枚数課金単価 = 0,"
				'▼Rev 9.12.3	add▼
				xStr = xStr & "新商品固定金額 = " & Request("hidNShoKoteiKin") & ","
				'▲by Seike		end▲
				If Request("chkNShoNewRyokin") Then
				    xStr = xStr & "新自社管理食材数固定金額 = " & Request("hidNShoJishaKoteiKingaku") & ","
				    xStr = xStr & "新自社管理食材数課金単価 = " & Request("hidNShoJishaKakinTanka") & ","
				    xStr = xStr & "新自社管理食材数上限金額 = " & Request("hidNShoJishaJogenKingaku") & ","
				    xStr = xStr & "新関連付け商品数固定金額 = " & Request("hidNShoKanrenKoteiKingaku") & ","
				    xStr = xStr & "新関連付け商品数課金単価 = " & Request("hidNShoKanrenKakinTanka") & ","
				    xStr = xStr & "新関連付け商品数上限金額 = " & Request("hidNShoKanrenJogenKingaku") & ","
				Else
				    xStr = xStr & "新商品数課金単価 = " & Request("hidNShosuTanka") & ","
				End If
			case else'複合
				
				xStr = xStr & Request("hidchkNm4") & "= '" & Request("hidKin4") & "',"
				
				if Request("hidNRyoritu") = "" then
					xStr = xStr & "新料率 = 0,"	
				else
					xStr = xStr & "新料率 = " & Request("hidNRyoritu") & ","
				end if 	
							
				if Request("hidNHatyuTanka") = "" then
					xStr = xStr & "新発注行課金単価 = 0,"	
				else
					xStr = xStr & "新発注行課金単価 = " & Request("hidNHatyuTanka") & ","	
				end if 	
							
				if Request("hidNFaxTanka") = "" then
					xStr = xStr & "新FAX枚数課金単価 = 0,"	
				else
					xStr = xStr & "新FAX枚数課金単価 = " & Request("hidNFaxTanka") & ","	
				end if 
				'▼Rev 9.12.3	add▼
				if Request("hidNShoKoteiKin") = "" then
					xStr = xStr & "新商品固定金額 = 0,"	
				else
					xStr = xStr & "新商品固定金額 = " & Request("hidNShoKoteiKin") & ","
				end if 				
				'▲by Seike		end▲
'2009/04/21:UPD-end by katahira					
				If Request("chkNShoNewRyokin") Then
				    xStr = xStr & "新自社管理食材数固定金額 = " & Request("hidNShoJishaKoteiKingaku") & ","
				    xStr = xStr & "新自社管理食材数課金単価 = " & Request("hidNShoJishaKakinTanka") & ","
				    xStr = xStr & "新自社管理食材数上限金額 = " & Request("hidNShoJishaJogenKingaku") & ","
				    xStr = xStr & "新関連付け商品数固定金額 = " & Request("hidNShoKanrenKoteiKingaku") & ","
				    xStr = xStr & "新関連付け商品数課金単価 = " & Request("hidNShoKanrenKakinTanka") & ","
				    xStr = xStr & "新関連付け商品数上限金額 = " & Request("hidNShoKanrenJogenKingaku") & ","
				Else
				    If Request("hidNShosuTanka") = "" Then
				        xStr = xStr & "新商品数課金単価 = 0,"
				    Else
				        xStr = xStr & "新商品数課金単価 = " & Request("hidNShosuTanka") & ","
				    End If
				End If
			end select
		end if
		if Request("txtNewKakinF") = "" or isnull(Request("txtNewKakinF")) or Request("txtNewKakinF") = "/0/0"then
			xStr = xStr & "新課金開始日 = '9999/99/99',"
		else
			xStr = xStr & "新課金開始日 = '" & Format(Request("txtNewKakinF"),"yyyy/mm/dd") & "',"
		end if
		xStr = xStr & "調整項目名1 = '" & Request("txtTyoseiNm1") & "',"	
		xStr = xStr & "調整項目名2 = '" & Request("txtTyoseiNm2") & "'," 

		for aglngCnt=1 to 10
			xStr = xStr & "ｼｽﾃﾑ明細項目名" & aglngCnt & " = '" & Request("selSystem" & aglngCnt) & "',"	'追加
			xStr = xStr & "ｼｽﾃﾑ明細項目単価" & aglngCnt & " = " & Request("txtTanka" & aglngCnt) & ","	'追加
			xStr = xStr & "ｼｽﾃﾑ明細項目店舗数" & aglngCnt & " = " & Request("txtTenpo" & aglngCnt) & ","	'追加
			xStr = xStr & "ｼｽﾃﾑ明細項目金額" & aglngCnt & " = " & Request("hidKingaku" & aglngCnt) & ","	'追加
		next
		xStr = xStr & "ｼｽﾃﾑ明細出力ﾌﾗｸﾞ = " & Request("hidMeisaiFlg") & ","	'追加
		if Request("selSyukeiKigyo")="NOSELECT" then 
			xStr = xStr & "上位企業CD = 0,"									'追加
		else
			xStr = xStr & "上位企業CD = " & Request("selSyukeiKigyo") & ","	'追加
		end if
'' add-sta 2006/01/19 by Abe
		If Request("selSyukeiTenpo") = "NOSELECT" Then
			xStr = xStr & " 上位店舗CD = 0, "
		Else
			xStr = xStr & " 上位店舗CD = " & Request("selSyukeiTenpo") & ", "
		End If
'' add-end 2006/01/19 by Abe

		xStr = xStr & "停止区分 = '" & Request("selStopKbn") & "',"
		if Request("txtStopDt") = "" or isnull(Request("txtStopDt")) or Request("txtStopDt") = "/0/0"then
			xStr = xStr & "停止日付 = '9999/99/99',"
		else
			xStr = xStr & "停止日付 = '" & Format(Request("txtStopDt"),"yyyy/mm/dd") & "',"
		end if
		xStr = xStr & "請求予定月 = " & Request("selSeiYoteigetu") & ","		'追加
		xStr = xStr & "請求予定日 = " & Request("selSeiYoteibi") & ","		'追加
		xStr = xStr & "請求期間区分 = " & Request("selSeikyuKbn") & ","		'追加
		xStr = xStr & "請求開始月 = " & Request("selSeikyugetu") & ","		'追加
		xStr = xStr & "自動引落区分 = " & Request("hidJidouKbn") & ","		'追加

		xStr = xStr & "備考 = '" & Request("txtBikou") & "'," 
'' add-sta 2007/04/26
		If CStr(Request("hidJidouKbn")) = "1" Then
			' 自動引落がチェックされている場合のみ更新実行
			If CStr(Request("selHikiotoshiGinkou")) <> "0" And Request("selHikiotoshiGinkou") <> "" THen
				xStr = xStr & " 引落銀行CD = " & Request("selHikiotoshiGinkou") & ", "
				xStr = xStr & " 預金種別 = " & Request("selYokinSyubetu") & ", "
				xStr = xStr & " 口座番号 = '" & Request("txtKouzaBangou") & "', "
				xStr = xStr & " 口座名義 = '" & Request("txtKouzaMeigi") & "', "
			Else
				xStr = xStr & " 引落銀行CD = null, 預金種別 = null, 口座番号 = null, 口座名義 = null, "
			End If

			If CStr(Request("hidShitenCd")) <> "0" And Request("hidShitenCd") <> "" Then
				xStr = xStr & " 引落銀行支店CD = " & Request("hidShitenCd") & ", "
			Else
				xStr = xStr & " 引落銀行支店CD = null ,"
			End If
'add sta Rev 10.11.2
		Else
			'自動引落区分が選択されていない(振込み)時は銀行CDなどを0 , ''にｾｯﾄ
			xStr = xStr & " 引落銀行CD = 0, "
			xStr = xStr & " 引落銀行支店CD = 0,"
			xStr = xStr & " 預金種別 = 0, "
			xStr = xStr & " 口座番号 = '', "
			xStr = xStr & " 口座名義 = '', "
'add end Rev 10.11.2
		End If
'' add-end 2007/04/26

'add sta Rev 10.11.2　WEB発行・優先順位の更新を追加
		xStr = xStr & " WEB発行 = " & Request("rdoSeikyuHakkou") & ","
		xStr = xStr & " 優先順位 = " & Request("rdoSeikyuJuni") & ","
'add end Rev 10.11.2
        if Request("hidSeikyuHakkou") = 1 then
 		    xStr = xStr & " WEB請求確定通知 = " & Request("rdoWebClFixNotif") & ","
        else        
		    xStr = xStr & " WEB請求確定通知 = 0,"
		end if
        if Request("hidWebClFixNotif") = 1 then
		    xStr = xStr & " WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ = '" & Request("txtWebClFixMailadd") & "',"
        else        
		    xStr = xStr & " WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ = '',"
		end if

		xStr = xStr & "更新日付 = '" & cfSetDatetime() & "'"
		xStr = xStr & " WHERE D_請求.企業CD = " & aglngKigyoCd
		xStr = xStr & " AND D_請求.企業区分 = " & xJotaiKbn
		
		objConn.EXECUTE xStr,apintRecCont
		
		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ add Rev 11.9.13
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf010")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(P_CON_MSG_CODE_ERR)
			exit sub
		else
	'		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf010")
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
            select case apintAspitInfoFlg
            case 0
		        call asDisplayMsg(P_CON_MSG_CODE_UPDATE_COMPLETE)
		    case 1
		        call asDisplayMsg(P_CON_MSG_CODE_UPDATE_NG_ASPITINFO_USER)
		    case 2
		        call asDisplayMsg(P_CON_MSG_CODE_UPDATE_NG_ASPITINFO)
		    end select
		end if
		objRS.Close
	end if
	
	
	objConn.CommitTrans		'ｺﾐｯﾄ add Rev 11.9.13
	
	
	call cfCloseDatabase
End sub
%>

<%
Function afHanneiKoushin()
'************************************************************************
'*  関数名　　: asHanneiKoushin() 
'*  版数　　　: 001
'*  機能概要　: 請求申請の反映・更新処理
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2010/11/02 Rev 10.11.2 新規作成　by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afHanneiKoushin = False

	'■■ ﾃﾞｰﾀ更新 ■■
	'*** ﾃﾞｰﾀ存在ﾁｪｯｸ ***
	xSql = ""
	xSql = xSql & " SELECT * FROM D_請求_申請"
	xSql = xSql & " WHERE 企業区分 = "  & Request("hidShinKigyoKbn")
	xSql = xSql & " AND   企業CD   = "  & Request("hidShinKigyoCd")
	xSql = xSql & " AND   店舗CD   = "  & Request("hidShinTenpoCd")
	xSql = xSql & " AND   申請日付 = '" & Request("hidShinseiDate") & "'"
	Select Case cfMkArraySearchData(xSql, xCnt, xData, false)
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
		Case Else
		'ｴﾗｰ
			Call csOutputLogtxt(aplngGinkouResult, Err.Description & "：" & xSql, "Error", "gdf010")
			Call asDisplayMsg(P_CON_MSG_CODE_ERR)
			Exit Function
	End Select

	'*** ﾃﾞｰﾀ更新 ***
	xSql = ""
	xSql = xSql & " UPDATE D_請求_申請 SET"
	xSql = xSql & "  反映済ﾌﾗｸﾞ = 1"
	xSql = xSql & " ,更新日付   = '" & cfSetDatetime & "'"
	xSql = xSql & " WHERE 企業区分 = "  & Request("hidShinKigyoKbn")
	xSql = xSql & " AND   企業CD   = "  & Request("hidShinKigyoCd")
	xSql = xSql & " AND   店舗CD   = "  & Request("hidShinTenpoCd")
	xSql = xSql & " AND   申請日付 = '" & Request("hidShinseiDate") & "'"
	objConn.Execute xSql,xCnt
	If err<>0 Then
	'ｴﾗｰ時
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSql, "Error", "gdf010")
		Call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Call asDisplayMsg(P_CON_MSG_CODE_ERR)
		Exit Function
	Else
		Call csInsLog(1,xStr,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	End If

	afHanneiKoushin = True

End Function
%>
<%
Function afGetEigyoTanto()
'************************************************************************
'*  関数名　　: function afGetEigyoTanto() 
'*  版数　　　: 001
'*  機能概要　: 営業担当者情報を取得
'*  引数　　　: 無し
'*  戻り値　　: True: 正常 False: 異常
'*  備考　　　:
'*  更新履歴　: 2011/09/13 Rev 11.9.13 新規作成（企業時、営業担当者項目の追加）　by 酒匂
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xTempResult
	
	afGetEigyoTanto = False
	
on error resume next
	
	xSql = "select 担当者CD, 担当者氏名 from M_営業担当者 "
	xSql = xSql & " order by 優先順位 "
	aplngEigyoTantoResult = cfMkArraySearchData(xSql, aplngEigyoTantoCnt, apstrEigyoTantoTbl, false)
	Select Case aplngEigyoTantoResult
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			
		Case Else
			Call csOutputLogtxt(aplngEigyoTantoResult, Err.Description & "：" & xSql, "Error", "gdf010")
			Call asDisplayMsg(P_CON_MSG_CODE_ERR)
			Exit Function
	End Select

	xSql = "select 担当者CD from M_企業営業担当者 "
	xSql = xSql & " where 企業CD= " & aglngKigyoCd
	xTempResult = cfMkArraySearchData(xSql, xTempCnt, xTempTbl, false)
	Select Case xTempResult
		Case SQL_SUCCESS
			aglngEigyoTantoCd=cstr(xTempTbl(0,0))
		Case SQL_DATA_NONE
			aglngEigyoTantoCd=""
		Case Else
			Call csOutputLogtxt(xTempResult, Err.Description & "：" & xSql, "Error", "gdf010")
			Call asDisplayMsg(P_CON_MSG_CODE_ERR)
			Exit Function
	End Select


	afGetEigyoTanto = True
	Exit Function
End Function
%>
<%
Function afInsertEigyoTanto()
'************************************************************************
'*  関数名　　: afInsertEigyoTanto() 
'*  版数　　　: 001
'*  機能概要　: M_企業営業担当者のDelete-Insert
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2011/09/13 Rev 11.9.13 新規作成（企業時、営業担当者項目の追加）　by 酒匂
'************************************************************************
Dim xSql
Dim xCnt

	afInsertEigyoTanto = False

on error resume next

	'*** ﾃﾞｰﾀ削除 ***
	xSql = ""
	xSql = xSql & " DELETE FROM M_企業営業担当者"
	xSql = xSql & " WHERE 企業CD   = "  & aglngKigyoCd

	objConn.Execute xSql,xCnt
	If err<>0 Then
	'ｴﾗｰ時
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSql, "Error", "gdf010")
		Call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Exit Function
	Else
		Call csInsLog(1,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	End If
	

	'*** ﾃﾞｰﾀ登録 ***
	if Request("selEigyoTanto") <> "NOSELECT" then
		xSql = ""
		xSql = xSql & " INSERT INTO M_企業営業担当者 "
		xSql = xSql & " (担当者CD,企業CD,ﾕｰｻﾞID,更新日付) VALUES "
		xSql = xSql & " (" & Request("selEigyoTanto") & "," & aglngKigyoCd & ","
		xSql = xSql & "'" & Session("LogonID") & "','" & cfSetDatetime & "')"

		objConn.Execute xSql,xCnt
		If err<>0 Then
		'ｴﾗｰ時
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSql, "Error", "gdf010")
			Call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Exit Function
		Else
			Call csInsLog(1,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		End If
	End If


	afInsertEigyoTanto = True

End Function
%>


<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/12/16 Ver 001 版数を001とする  by Motono
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "企業コード「" & aglngKigyoCd & "」は、他のユーザにより<br>	データが削除されています"
	case 6
		apstrMsg = "更新が終了しました"
	case 7
		apstrMsg = "企業コード「" & aglngKigyoCd & "」は登録済みです"
	Case 8
		apstrMsg = "銀行マスタが登録されていません"
	Case 9
		apstrMsg = "銀行支店マスタが登録されていません"
	case 10
		apstrMsg = "更新が終了しました<br>"
		apstrMsg = apstrMsg & "お知らせテーブルへの登録は出来ませんでした"
	case 11
		apstrMsg = "更新が終了しました <br>"
		apstrMsg = apstrMsg & "ユーザが存在しないため、お知らせ登録処理は行われませんでした"
	case 12
		apstrMsg = "請求書発行モジュールの設定が完了しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select

    if apintGetSeikyuAddUserDataKubun = SQL_DATA_NONE Then
        apstrMsg = apstrMsg & "<br>ユーザが存在しないため、請求書発行モジュールの追加はできません"
    End If
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<%= GD_StyleSheet %>">
	</head>
    <script language="JavaScript">
    <!--
        <% Call asZensentaku_JavaScriptFunction() %>
        <% Call asSubmit_frmUser_JavaScriptFunction() %>
    -->
    </script>
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center" height="200px">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center>
			</td>
		</tr>
        <%'更新が完了したとき、 請求書発行が"郵送"から"WEB発行"に切り替わった際、請求モジュール追加の表を出力する'%>
        <% Select Case apintMsgCd %>
        <% Case 6,10,11 %>
            <% If Request("hidSeikyuHakkou_Before") = "0" AND Request("rdoSeikyuHakkou") = "1" AND aglngUserTotalCnt > 0 Then %>
		        <tr style="vertical-align:top">
			        <td NOWRAP align="center">
                         <% Call asWriteHTML_SeikyushoModuleAddUser(xJotaiKbn) %>
			        </td>
		        </tr>
            <% End If %>
        <% End Select %>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>


<%
Sub asMakeMonth(asMonthValue)
'************************************************************************
'*  関数名　　: Sub asMakeMonth() 
'*  版数　　　: 1.0.0
'*  機能概要　: 月リストボックスの内容設定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/11 Rev 1.0.0 新規作成 By J.Yamaguchi
'************************************************************************
%>
<%
	Dim asIndex

	For asIndex=0 to 12
%>
		<% if cint(asMonthValue) = cint(asIndex) Then%>
			<option value=<%=asIndex%> selected><%
				if asIndex = 0 then
					Response.Write ""
				else
					Response.Write asIndex
				end if%></option>
		<%else%>
			<option value=<%=asIndex%>><%
				if asIndex = 0 then
					Response.Write ""
				else
					Response.Write asIndex
				end if%></option>
		<%end if%>
<%
	Next
%>

<%
End Sub
%>

<%
Sub asMakeDate(asDateValue)
'************************************************************************
'*  関数名　　: Sub asMakeDate() 
'*  版数　　　: 1.0.0
'*  機能概要　: 日リストボックスの内容設定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/11 Rev 1.0.0 新規作成 By J.Yamaguchi
'************************************************************************
%>
<%
	Dim asIndex

	For asIndex=0 to 31
%>
		<% if cint(asDateValue) = cint(asIndex) Then%>
			<option value=<%=asIndex%> selected><%
				if asIndex = 0 then
					Response.Write ""
				else
					Response.Write asIndex
				end if%></option>
		<%else%>
			<option value=<%=asIndex%>><%
				if asIndex = 0 then
					Response.Write ""
				else
					Response.Write asIndex
				end if%></option>
		<%end if%>
<%
	Next
%>

<%
End Sub
%>
<%
Function afAspitinfoUpd()
'************************************************************************
'*  関数名　　: Sub afAspitinfoUpd() 
'*  版数　　　: 1.0.0
'*  機能概要　: ASPITお知らせ自動登録処理
'*  引数　　　: 無し
'*  戻り値　　: 関数戻り値をそのまま返す
'*  備考　　　:
'*  更新履歴　: 2011/05/20 Rev 11.5.20 新規作成 T.Yamamura
'************************************************************************
Dim apintChangemast	'変更マスタ
Dim apintTenpoCd	'店舗CD
Dim apintTenpoNm 	'店舗名称
Dim apintReturnFlg	'戻り値
Dim xSql
Dim xCnt
Dim xData()
Dim xIdx

    'ASPITお知らせ自動登録用変数設定
    select case xJotaiKbn
    case 3
        apintChangemast = 3 '企業
	case 2 '取引先
        apintChangemast = 2 
 	case 6
        apintChangemast = 6 
    end select
   
    'ASPITお知らせ自動登録    
    select case aspitinfo(apintChangemast, Request("txtKigyoCd"), Request("txtKigyoNm"), 0, "", "","","","","0")
    case 0
 	    afAspitinfoUpd = 0
	    exit Function       
    case 1
        afAspitinfoUpd = 1
	    exit Function
    case 2
	    afAspitinfoUpd = 2
	    exit Function
    end select   

End Function
%>

<script language="JavaScript">
<!--
var subWin

		function asOpenMenuCopySubWin(){

	var url	
	var option
	
	option = 'width=1000,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

	subWin = window.open('','subWindow',option)
	frmPop.submit();
}

//ｻﾌﾞｳｨﾝﾄﾞｳのｸﾛｰｽﾞ
function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}
-->
</script>

