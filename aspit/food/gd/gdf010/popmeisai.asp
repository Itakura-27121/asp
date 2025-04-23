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
'*  ファイル名　　: popmeisai.asp
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/12/16 Ver 001 版数を001とする  by Motono
'*  更新履歴　　　: 2005/10/24 Ver 002 改善要望対応  by toho大森
'*  更新履歴　　　: 2007/04/26 Rev 7.4.26 引落先銀行設定機能追加 by 安倍
'*  更新履歴　　　: 2009/04/21 Rev 9.4.21 メーカー請求、複合請求対応 by 片平
'*  更新履歴　　　: 2009/12/3 Rev 9.12.3 項目【現、新　商品固定金額】追加 by Seike
'*　更新履歴　　　: 2010/11/02 Rev 10.11.2 ﾕｰｻﾞｰ項目変更申請対応　by 神田
'*　更新履歴　　　: 2011/05/20 Rev 11.5.20 WEB確定通知項目、押しらせ自動登録処理の追加　by T.Yamamura
'*　更新履歴      : Rev 12.6.18 システム項目名追加 by 田坂
'*                : Rev 15.7.22 請求業務改善対応 by 藤本
'*                : Rev 15.8.26 請求個別データの新規登録時の不具合対応 by 高木
'*                : Rev 24.12.11 V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'************************************************************************
Const NAME_MAXLENGTH = "50"		

	Dim aglngKigyoKbn			'企業区分		(3:企業CD/2:業者CD)
	Dim aglngKigyoCd			'企業CD			(企業CD/業者CD)
	Dim agstrKigyoNm			'企業名称		(企業名称/業者名称)
	Dim aglngSeteiKbn			'設定区分		(1:業者取引企業/2:店舗営業所)
	Dim aglngTenpoCd			'店舗CD			(店舗CD/営業所CD)･･･[設定区分1の場合:0]
	Dim agstrTenpoNm			'店舗名称		(店舗名称/営業所名称)
'	Dim aglngGKigyoCd			'業者企業CD		([設定区分1の場合]取引相手企業CD)･･･[設定区分1以外の場合:0]
'	Dim agstrGKigyoNm			'業者企業名称	(取引相手企業名称)
	Dim agstrPostNo				'郵便番号：追加
	Dim agstrSyamei				'社名：追加
	Dim agstrAddress1Nm			'住所１：追加
	Dim agstrAddress2Nm			'住所２：追加
	Dim agstrBusyo				'部署：追加
	Dim agstrDaihyoNm			'代表者名：追加
	Dim agstrYakusyoku			'役職(敬称)：追加
	Dim agstrGenKaKbn			'現課金区分		(企業,0:一律 取引先,1:固定 2:基本 3:行数 4:FAX 5:商品)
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
    Dim aglngGShoJishaRiyoryo           '現自社管理食材数利用料
    Dim aglngGShoJishaKakinTanka        '現自社管理食材数課金単価
    Dim aglngGShoJishaJogenKingaku      '現自社管理食材数上限金額
    Dim aglngGShoKanrenRiyoryo          '現関連付け商品数利用料
    Dim aglngGShoKanrenKakinTanka       '現関連付け商品数課金単価
    Dim aglngGShoKanrenJogenKingaku     '現関連付け商品数上限金額
    Dim agblnNShoNewRyokin              '新新料金体系
    Dim aglngNShoJishaRiyoryo           '新自社管理食材数利用料
    Dim aglngNShoJishaKakinTanka        '新自社管理食材数課金単価
    Dim aglngNShoJishaJogenKingaku      '新自社管理食材数上限金額
    Dim aglngNShoKanrenRiyoryo          '新関連付け商品数利用料
    Dim aglngNShoKanrenKakinTanka       '新関連付け商品数課金単価
    Dim aglngNShoKanrenJogenKingaku     '新関連付け商品数上限金額
'2009/04/21:ADD-end by katahira
	Dim aglngGKagenKin			'現下限金額
	Dim aglngGJogenKin			'現上限金額
	Dim aglngGSeiKagenKin		'現請求下限額：追加
	Dim aglngGKoteiKin			'現固定金額
	Dim aglngNewKakinF			'新課金開始日
		Dim aglngNewKakinFY			'新課金開始日(年)
		Dim aglngNewKakinFM			'新課金開始日(月)
		Dim aglngNewKakinFD			'新課金開始日(日)
	Dim agstrNewKaKbn			'新課金区分		(企業,0:一律 取引先,1:固定 2:基本 3:行数 4:FAX 5:商品)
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
	Dim agstrTyoseiNm1			'調整項目名1
	Dim agstrTyoseiKin1			'調整金額1
	Dim agstrTyoseiNm2			'調整項目名2
	Dim agstrTyoseiKin2			'調整金額2
	Dim agstrSystem(10)			'明細システム名(1～10)：追加
	Dim agstrTanka(10)			'明細単価(1～10)：追加
	Dim agstrTenpo(10)			'明細店舗(1～10)：追加
	Dim agstrKingaku(10)		'明細金額(1～10)：追加
	Dim agstrMeisaiFlg			'明細出力フラグ：追加
	Dim agstrJidou				'自動引落区分：追加
	Dim agstrSeikyukbn			'請求書発行区分：追加
	Dim agstrBikou				'備考
'' add-sta 2006/01/19 by Abe
	Dim agstrJyouiKigyo			' 上位企業/仕入先
	Dim agstrJyouiTenpo			' 上位店舗/営業所

	Dim apResultSyukeiKigyo		'集計企業検索結果
	Dim apSyukeiKigyoCnt		'集計企業検索件数
	Dim apstrSyukeiKigyoTbl()	'集計企業検索格納配列
	Dim apResultSyukeiTenpo		'集計店舗/営業所検索結果
	Dim apSyukeiTenpoCnt		'集計店舗/営業所検索結果件
	Dim apstrSyukeiTenpoTbl()	'集計店舗/営業所格納配列
'' add-end 2006/01/19 by Abe
'' add-sta 2007/04/26
	Dim aglngGinkouCd			' 取引銀行CD
	Dim aglngGinkouShitenCd		' 取引銀行支店CD
	Dim aglngYokinSyubetu		' 預金種別
	Dim aglngKouzaBangou		' 口座番号
	Dim agstrKouzaMei			' 口座名
	Dim agstrNyukinYoteiBi		' 入金予定日
'' add-end 2007/04/26
'' add-sta 2007/04/26
	Dim apstrGinkouTbl()		' 銀行配列
	Dim aplngGinkouCnt
	Dim aplngGinkouResult
	Dim apstrGinkouShitenTbl()	' 支店配列
	Dim aplngGinkouShitenCnt
	Dim aplngGinkouShitenResult
'' add-end 2007/04/26
'add sta Rev 10.11.2
	Dim apintWebHakkou			'WEB発行(請求書発行)
	Dim apintYusenJunni			'請求処理優先順位
'add end Rev 10.11.2
	Dim apintWebClFixNotif	    'WEB請求確定通知
	Dim apstrWebClFixMailadd 	'WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ

	Dim agintPopPhase			'フェイズ
	Dim agintPhase				'フェイズ
	
	Dim aglngCnt				'カウンタ
	Dim aglngUserCd				'ユーザID

	Dim xTable1
	Dim xTable2
	
	Dim xDefKotei				'固定金額
	Dim xDefRitsu				'基本料率
	Dim xDefMeisai				'明細請求単価
	Dim xDefFax					'FAX請求単価
'2009/04/21:ADD-start by katahira
	Dim xDefShohin				'商品請求単価
'2009/04/21:ADD-end by katahira	
	Dim xBtnFlg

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
	aglngKigyoCd = Request("hidKigyoCd")	'企業CD
	aglngTenpoCd = Request("hidTenpoCd")	'店舗CD
'	aglngSeteiKbn = Request("hidSeteiKbn")	'設定区分
	aglngUserCd = Session("LogonID")		'ユーザID						
	agintPopPhase = Request("hidPopPhase")	'フェイズ設定				
	agintPhase = Request("hidPhase")		'フェイズ設定				
	
	select case agintPopPhase 
	case 0 '企業
		xTable1="企業"
		xTable2="店舗"
		aglngKigyoKbn=3
		aglngSeteiKbn=2	'設定区分
	case 1 '仕入先-営業所
		xTable1="仕入先"
		xTable2="営業所"
		aglngKigyoKbn=2
		aglngSeteiKbn=2	'設定区分
	case 2 '仕入先-企業
		xTable1="仕入先"
		xTable2="企業"
		aglngKigyoKbn=2
		aglngSeteiKbn=1	'設定区分
	end select
	
	select Case agintPhase
	Case 0
	'明細表示
		call asGetMeisai
	Case 1
	'更新キャンセル時表示
		call asMeisaiHTML
		
'add sta Rev 10.11.2
	Case 2
	'請求申請反映更新
		Call asGetMeisai
'add end Rev 10.11.2

	Case 7
	'データ削除
		call asSakujyoHTML
	Case 9
	'データ更新終了
		call asKoushinHTML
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
'*  更新履歴　: 2009/04/21 Rev 9.4.21 メーカー請求、複合請求対応 by 片平
'*          　: 2011/05/20 Rev 11.5.20 WEB請求確定項目の入力チェック追加 by T.Yamamura
'*          　: Rev 24.12.11 V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'************************************************************************

%>

<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajDisable(xStrNm)
{
	if (xStrNm==0){	
		switch (frmPopKakunin.selGenKaKbn.value){
		case "1":
			frmPopKakunin.txtGKoteiKin.disabled=false;
			frmPopKakunin.txtGRyoritu.disabled=true;
			frmPopKakunin.txtGHatyuTanka.disabled=true;
			frmPopKakunin.txtGFaxTanka.disabled=true;
//2009/04/21:ADD-start by katahira
			frmPopKakunin.txtGShosuTanka.disabled=true;
//2009/04/21:ADD-end by katahira			
			//▼Rev 9.12.3	add▼
			<%if agintPopPhase="1" then%>
			frmPopKakunin.txtGShoKoteiKin.disabled=true;
			<%end if%>
			//▲by Seike	end▲
			frmPopKakunin.txtGRyoritu.value="0.00";
			frmPopKakunin.txtGHatyuTanka.value=0;
			frmPopKakunin.txtGFaxTanka.value=0;
//2009/04/21:ADD-start by katahira
			frmPopKakunin.txtGShosuTanka.value=0;
//2009/04/21:ADD-end by katahira			
			//▼Rev 9.12.3	add▼
			<%if agintPopPhase="1" then%>
			frmPopKakunin.txtGShoKoteiKin.value=0;
			<%end if%>
			//▲by Seike	end▲
			;
<%If xDefKotei <> "" Then%>
			if(frmPopKakunin.txtGKoteiKin.value==0){
				frmPopKakunin.txtGKoteiKin.value="<%=FormatNumber(xDefKotei,0)%>";
			}
<%End If%>
			frmPopKakunin.txtGKoteiKin.focus();
			break;
		case "2":
			frmPopKakunin.txtGKoteiKin.disabled=true;
			frmPopKakunin.txtGRyoritu.disabled=false;
			frmPopKakunin.txtGHatyuTanka.disabled=true;
			frmPopKakunin.txtGFaxTanka.disabled=true;
//2009/04/21:ADD-start by katahira
			frmPopKakunin.txtGShosuTanka.disabled=true;
//2009/04/21:ADD-end by katahira			
			//▼Rev 9.12.3	add▼
			<%if agintPopPhase="1" then%>
			frmPopKakunin.txtGShoKoteiKin.disabled=true;
			<%end if%>
			//▲by Seike	end▲
			frmPopKakunin.txtGKoteiKin.value=0;
			frmPopKakunin.txtGHatyuTanka.value=0;
			frmPopKakunin.txtGFaxTanka.value=0;
//2009/04/21:ADD-start by katahira
			frmPopKakunin.txtGShosuTanka.value=0;
//2009/04/21:ADD-end by katahira
			//▼Rev 9.12.3	add▼
			<%if agintPopPhase="1" then%>
			frmPopKakunin.txtGShoKoteiKin.value=0;
			<%end if%>
			//▲by Seike	end▲
<%If xDefRitsu <> "" Then%>		
			if(frmPopKakunin.txtGRyoritu.value==0){
				frmPopKakunin.txtGRyoritu.value="<%=FormatNumber(xDefRitsu,2)%>";
			}
<%End If%>
			frmPopKakunin.txtGRyoritu.focus();
			break;
		case "3":
			frmPopKakunin.txtGKoteiKin.disabled=true;
			frmPopKakunin.txtGRyoritu.disabled=true;
			frmPopKakunin.txtGHatyuTanka.disabled=false;
			frmPopKakunin.txtGFaxTanka.disabled=true;
//2009/04/21:ADD-start by katahira
			frmPopKakunin.txtGShosuTanka.disabled=true;
//2009/04/21:ADD-end by katahira			
			//▼Rev 9.12.3	add▼
			<%if agintPopPhase="1" then%>
			frmPopKakunin.txtGShoKoteiKin.disabled=true;
			<%end if%>
			//▲by Seike	end▲
			frmPopKakunin.txtGKoteiKin.value=0;
			frmPopKakunin.txtGRyoritu.value="0.00";
			frmPopKakunin.txtGFaxTanka.value=0;
//2009/04/21:ADD-start by katahira
			frmPopKakunin.txtGShosuTanka.value=0;
//2009/04/21:ADD-end by katahira
			//▼Rev 9.12.3	add▼
			<%if agintPopPhase="1" then%>
			frmPopKakunin.txtGShoKoteiKin.value=0;
			<%end if%>
			//▲by Seike	end▲
<%If xDefMeisai <> "" Then%>		
			if(frmPopKakunin.txtGHatyuTanka.value==0){
				frmPopKakunin.txtGHatyuTanka.value="<%=FormatNumber(xDefMeisai,0)%>";
			}
<%End If%>
			frmPopKakunin.txtGHatyuTanka.focus();
			break;
//2009/04/21:UPD-start by katahira
		case "4":
			frmPopKakunin.txtGKoteiKin.disabled=true;
			frmPopKakunin.txtGRyoritu.disabled=true;
			frmPopKakunin.txtGHatyuTanka.disabled=true;
			frmPopKakunin.txtGFaxTanka.disabled=false;
			frmPopKakunin.txtGShosuTanka.disabled=true;			
			//▼Rev 9.12.3	add▼
			<%if agintPopPhase="1" then%>
			frmPopKakunin.txtGShoKoteiKin.disabled=true;
			<%end if%>
			//▲by Seike	end▲
			frmPopKakunin.txtGKoteiKin.value=0;
			frmPopKakunin.txtGRyoritu.value="0.00";
			frmPopKakunin.txtGHatyuTanka.value=0;
<%If xDefFax <> "" Then%>
			if(frmPopKakunin.txtGFaxTanka.value==0){
				frmPopKakunin.txtGFaxTanka.value="<%=FormatNumber(xDefFax,0)%>";
			}
<%End If%>
			frmPopKakunin.txtGShosuTanka.value=0;		
			//▼Rev 9.12.3	add▼
			<%if agintPopPhase="1" then%>
			frmPopKakunin.txtGShoKoteiKin.value=0;
			<%end if%>
			//▲by Seike	end▲
			frmPopKakunin.txtGFaxTanka.focus();
			break;			
		case "5":
			
			frmPopKakunin.txtGKoteiKin.disabled=true;
			frmPopKakunin.txtGRyoritu.disabled=true;
			frmPopKakunin.txtGHatyuTanka.disabled=true;
			frmPopKakunin.txtGFaxTanka.disabled=true;
			frmPopKakunin.txtGShosuTanka.disabled=false;	
			//▼Rev 9.12.3	add▼
			<%if agintPopPhase="1" then%>
			frmPopKakunin.txtGShoKoteiKin.disabled=false;
			<%end if%>
			//▲by Seike	end▲
			frmPopKakunin.txtGKoteiKin.value=0;
			frmPopKakunin.txtGRyoritu.value="0.00";
			frmPopKakunin.txtGHatyuTanka.value=0;
			frmPopKakunin.txtGFaxTanka.value=0;
<%If xDefShohin <> "" Then%>	
			if(frmPopKakunin.txtGShosuTanka.value==0){
				frmPopKakunin.txtGShosuTanka.value="<%=FormatNumber(xDefShohin,0)%>";
			}
<%End If%>
			//▼Rev 9.12.3	add▼
			//frmPopKakunin.txtGShoKoteiKin.value=0;
			//▼Rev 9.12.3	upd▼
			frmPopKakunin.txtGSeiKagenKin.focus();
			//▲▲by Seike	end▲▲
			break;
		case "6":
			frmPopKakunin.txtGKoteiKin.disabled=false;
			frmPopKakunin.txtGRyoritu.disabled=false;
			frmPopKakunin.txtGHatyuTanka.disabled=false;
			frmPopKakunin.txtGFaxTanka.disabled=false;
			frmPopKakunin.txtGShosuTanka.disabled=false;
			//▼Rev 9.12.3	add▼
			<%if agintPopPhase="1" then%>
			frmPopKakunin.txtGShoKoteiKin.disabled=false;
			<%end if%>
			//▲by Seike	end▲
<%If xDefKotei <> "" Then%>			
			if(frmPopKakunin.txtGKoteiKin.value==0){
				frmPopKakunin.txtGKoteiKin.value="<%=FormatNumber(xDefKotei,0)%>";
			}
<%End If%>
<%If xDefRitsu <> "" Then%>
			if(frmPopKakunin.txtGRyoritu.value==0){
				frmPopKakunin.txtGRyoritu.value="<%=FormatNumber(xDefRitsu,2)%>";
			}
<%End If%>
<%If xDefMeisai <> "" Then%>
			if(frmPopKakunin.txtGHatyuTanka.value==0){
				frmPopKakunin.txtGHatyuTanka.value="<%=FormatNumber(xDefMeisai,0)%>";
			}
<%End If%>
<%If xDefFax <> "" Then%>
			if(frmPopKakunin.txtGFaxTanka.value==0){
				frmPopKakunin.txtGFaxTanka.value="<%=FormatNumber(xDefFax,0)%>";
			}
<%End If%>
<%If xDefShohin <> "" Then%>
			if(frmPopKakunin.txtGShosuTanka.value==0){
				frmPopKakunin.txtGShosuTanka.value="<%=FormatNumber(xDefShohin,0)%>";
			}
<%End If%>
			frmPopKakunin.txtGKoteiKin.focus();
			break;									
//2009/04/21:UPD-end by katahira				
		default:
			frmPopKakunin.txtGKoteiKin.disabled=true;
			frmPopKakunin.txtGRyoritu.disabled=true;
			frmPopKakunin.txtGHatyuTanka.disabled=true;
			frmPopKakunin.txtGFaxTanka.disabled=false;
//2009/04/21:ADD-start by katahira
			frmPopKakunin.txtGShosuTanka.disabled=false;
//2009/04/21:ADD-end by katahira			
			//▼Rev 9.12.3	add▼
			<%if agintPopPhase="1" then%>
			frmPopKakunin.txtGShoKoteiKin.disabled=false;
			<%end if%>
			//▲by Seike	end▲
			frmPopKakunin.txtGKoteiKin.value=0;
			frmPopKakunin.txtGRyoritu.value="0.00";
			frmPopKakunin.txtGHatyuTanka.value=0;
<%If xDefFax <> "" Then%>
			if(frmPopKakunin.txtGFaxTanka.value==0){
				frmPopKakunin.txtGFaxTanka.value="<%=FormatNumber(xDefFax,0)%>";
			}
<%End If%>
//2009/04/21:ADD-start by katahira
			//frmPopKakunin.txtGShosuTanka.value=0;
//2009/04/21:ADD-end by katahira			
			//▼Rev 9.12.3	add▼
			<%if agintPopPhase="1" then%>
			frmPopKakunin.txtGShoKoteiKin.value=0;
			<%end if%>
			//▲by Seike	end▲
			frmPopKakunin.txtGFaxTanka.focus();
			break;
		}
		afDisabledJishaKanren(frmPopKakunin.chkGShoNewRyokin.checked, xStrNm);	
	}else{
		switch (frmPopKakunin.selNewKaKbn.value){
		case "1":
			frmPopKakunin.txtNKoteiKin.disabled=false;
			frmPopKakunin.txtNRyoritu.disabled=true;
			frmPopKakunin.txtNHatyuTanka.disabled=true;
			frmPopKakunin.txtNFaxTanka.disabled=true;
//2009/04/21:ADD-start by katahira
			frmPopKakunin.txtNShosuTanka.disabled=true;
//2009/04/21:ADD-end by katahira			
			//▼Rev 9.12.3	add▼
			<%if agintPopPhase="1" then%>
			frmPopKakunin.txtNShoKoteiKin.disabled=true;
			<%end if%>
			//▲by Seike	end▲
			frmPopKakunin.txtNRyoritu.value="0.00";
			frmPopKakunin.txtNHatyuTanka.value=0;
			frmPopKakunin.txtNFaxTanka.value=0;
//2009/04/21:ADD-start by katahira
			frmPopKakunin.txtNShosuTanka.value=0;
//2009/04/21:ADD-end by katahira
			//▼Rev 9.12.3	add▼
			<%if agintPopPhase="1" then%>
			frmPopKakunin.txtNShoKoteiKin.value=0;
			<%end if%>
			//▲by Seike	end▲
<%If xDefKotei <> "" Then%>
			if(frmPopKakunin.txtNKoteiKin.value==0){
				frmPopKakunin.txtNKoteiKin.value="<%=FormatNumber(xDefKotei,0)%>";
			}
<%End If%>
			frmPopKakunin.txtNKoteiKin.focus();
			break;
		case "2":
			frmPopKakunin.txtNKoteiKin.disabled=true;
			frmPopKakunin.txtNRyoritu.disabled=false;
			frmPopKakunin.txtNHatyuTanka.disabled=true;
			frmPopKakunin.txtNFaxTanka.disabled=true;
//2009/04/21:ADD-start by katahira
			frmPopKakunin.txtNShosuTanka.disabled=true;
//2009/04/21:ADD-end by katahira			
			//▼Rev 9.12.3	add▼
			<%if agintPopPhase="1" then%>
			frmPopKakunin.txtNShoKoteiKin.disabled=true;
			<%end if%>
			//▲by Seike	end▲
			frmPopKakunin.txtNKoteiKin.value=0;
			frmPopKakunin.txtNHatyuTanka.value=0;
			frmPopKakunin.txtNFaxTanka.value=0;
//2009/04/21:ADD-start by katahira
			frmPopKakunin.txtNShosuTanka.value=0;
//2009/04/21:ADD-end by katahira			
			//▼Rev 9.12.3	add▼
			<%if agintPopPhase="1" then%>
			frmPopKakunin.txtNShoKoteiKin.value=0;
			<%end if%>
			//▲by Seike	end▲
<%If xDefRitsu <> "" Then%>
			if(frmPopKakunin.txtNRyoritu.value==0){
				frmPopKakunin.txtNRyoritu.value="<%=FormatNumber(xDefRitsu,2)%>";
			}
<%End If%>
			frmPopKakunin.txtNRyoritu.focus();
			break;
		case "3":
			frmPopKakunin.txtNKoteiKin.disabled=true;
			frmPopKakunin.txtNRyoritu.disabled=true;
			frmPopKakunin.txtNHatyuTanka.disabled=false;
			frmPopKakunin.txtNFaxTanka.disabled=true;
//2009/04/21:ADD-start by katahira
			frmPopKakunin.txtNShosuTanka.disabled=true;
//2009/04/21:ADD-end by katahira			
			//▼Rev 9.12.3	add▼
			<%if agintPopPhase="1" then%>
			frmPopKakunin.txtNShoKoteiKin.disabled=true;
			<%end if%>
			//▲by Seike	end▲
			frmPopKakunin.txtNKoteiKin.value=0;
			frmPopKakunin.txtNRyoritu.value="0.00";
			frmPopKakunin.txtNFaxTanka.value=0;
//2009/04/21:ADD-start by katahira
			frmPopKakunin.txtNShosuTanka.value=0;
//2009/04/21:ADD-end by katahira			
			//▼Rev 9.12.3	add▼
			<%if agintPopPhase="1" then%>
			frmPopKakunin.txtNShoKoteiKin.value=0;
			<%end if%>
			//▲by Seike	end▲
<%If xDefMeisai <> "" Then%>
			if(frmPopKakunin.txtNHatyuTanka.value==0){
				frmPopKakunin.txtNHatyuTanka.value="<%=FormatNumber(xDefMeisai,0)%>";
			}
<%End If%>
			frmPopKakunin.txtNHatyuTanka.focus();
			break;
//2009/04/21:UPD-start by katahira
		case "4":
			frmPopKakunin.txtNKoteiKin.disabled=true;
			frmPopKakunin.txtNRyoritu.disabled=true;
			frmPopKakunin.txtNHatyuTanka.disabled=true;
			frmPopKakunin.txtNFaxTanka.disabled=false;
			frmPopKakunin.txtNShosuTanka.disabled=true;			
			//▼Rev 9.12.3	add▼
			<%if agintPopPhase="1" then%>
			frmPopKakunin.txtNShoKoteiKin.disabled=true;
			<%end if%>
			//▲by Seike	end▲
			frmPopKakunin.txtNKoteiKin.value=0;
			frmPopKakunin.txtNRyoritu.value="0.00";
			frmPopKakunin.txtNHatyuTanka.value=0;
<%If xDefFax <> "" Then%>
			if(frmPopKakunin.txtNFaxTanka.value==0){
				frmPopKakunin.txtNFaxTanka.value="<%=FormatNumber(xDefFax,0)%>";
			}
<%End If%>
			frmPopKakunin.txtNShosuTanka.value=0;			
			//▼Rev 9.12.3	add▼
			<%if agintPopPhase="1" then%>
			frmPopKakunin.txtNShoKoteiKin.value=0;
			<%end if%>
			//▲by Seike	end▲
			frmPopKakunin.txtNFaxTanka.focus();
			break;	
		case "5":
			frmPopKakunin.txtNKoteiKin.disabled=true;
			frmPopKakunin.txtNRyoritu.disabled=true;
			frmPopKakunin.txtNHatyuTanka.disabled=true;
			frmPopKakunin.txtNFaxTanka.disabled=true;
			frmPopKakunin.txtNShosuTanka.disabled=false;			
			//▼Rev 9.12.3	add▼
			<%if agintPopPhase="1" then%>
			frmPopKakunin.txtNShoKoteiKin.disabled=false;
			<%end if%>
			//▲by Seike	end▲
			frmPopKakunin.txtNKoteiKin.value=0;
			frmPopKakunin.txtNRyoritu.value="0.00";
			frmPopKakunin.txtNHatyuTanka.value=0;
			frmPopKakunin.txtNFaxTanka.value=0;
<%If xDefShohin <> "" Then%>		
			if(frmPopKakunin.txtNShosuTanka.value==0){
				frmPopKakunin.txtNShosuTanka.value="<%=FormatNumber(xDefShohin,0)%>";
			}			
<%End If%>
			//▼Rev 9.12.3	add▼
			//frmPopKakunin.txtNShoKoteiKin.value=0;
			//▼Rev 9.12.3	upd▼
			frmPopKakunin.txtNSeiKagenKin.focus();
			//▲▲by Seike	end▲▲
			break;	
		case "6":
			frmPopKakunin.txtNKoteiKin.disabled=false;
			frmPopKakunin.txtNRyoritu.disabled=false;
			frmPopKakunin.txtNHatyuTanka.disabled=false;
			frmPopKakunin.txtNFaxTanka.disabled=false;
			frmPopKakunin.txtNShosuTanka.disabled=false;			
			//▼Rev 9.12.3	add▼
			<%if agintPopPhase="1" then%>
			frmPopKakunin.txtNShoKoteiKin.disabled=false;
			<%end if%>
			//▲by Seike	end▲
<%If xDefKotei <> "" Then%>
			if(frmPopKakunin.txtNKoteiKin.value==0){
				frmPopKakunin.txtNKoteiKin.value="<%=FormatNumber(xDefKotei,0)%>";
			}
<%End If%>
<%If xDefRitsu <> "" Then%>
			if(frmPopKakunin.txtNRyoritu.value==0){
				frmPopKakunin.txtNRyoritu.value="<%=FormatNumber(xDefRitsu,2)%>";
			}
<%End If%>
<%If xDefMeisai <> "" Then%>
			if(frmPopKakunin.txtNHatyuTanka.value==0){
				frmPopKakunin.txtNHatyuTanka.value="<%=FormatNumber(xDefMeisai,0)%>";
			}
<%End If%>
<%If xDefFax <> "" Then%>
			if(frmPopKakunin.txtNFaxTanka.value==0){
				frmPopKakunin.txtNFaxTanka.value="<%=FormatNumber(xDefFax,0)%>";
			}
<%End If%>
<%If xDefShohin <> "" Then%>
			if(frmPopKakunin.txtNShosuTanka.value==0){
				frmPopKakunin.txtNShosuTanka.value="<%=FormatNumber(xDefShohin,0)%>";
			}
<%End If%>
			//▼Rev 9.12.3	add▼
			//frmPopKakunin.txtNShoKoteiKin.value=0;
			//▲by Seike	end▲
			frmPopKakunin.txtNKoteiKin.focus();
			break;								
//2009/04/21:UPD-end by katahira			
		default:
			frmPopKakunin.txtNKoteiKin.disabled=true;
			frmPopKakunin.txtNRyoritu.disabled=true;
			frmPopKakunin.txtNHatyuTanka.disabled=true;
			frmPopKakunin.txtNFaxTanka.disabled=false;
//2009/04/21:ADD-start by katahira
			frmPopKakunin.txtNShosuTanka.disabled=false;
//2009/04/21:ADD-end by katahira			
			//▼Rev 9.12.3	add▼
			<%if agintPopPhase="1" then%>
			frmPopKakunin.txtNShoKoteiKin.disabled=false;
			<%end if%>
			//▲by Seike	end▲
			frmPopKakunin.txtNKoteiKin.value=0;
			frmPopKakunin.txtNRyoritu.value="0.00";
			frmPopKakunin.txtNHatyuTanka.value=0;
<%If xDefFax <> "" Then%>
			if(frmPopKakunin.txtNFaxTanka.value==0){
				frmPopKakunin.txtNFaxTanka.value="<%=FormatNumber(xDefFax,0)%>";
			}
<%End If%>
//2009/04/21:ADD-start by katahira
			frmPopKakunin.txtNShosuTanka.value=0;
//2009/04/21:ADD-end by katahira			
			//▼Rev 9.12.3	add▼
			<%if agintPopPhase="1" then%>
			frmPopKakunin.txtNShoKoteiKin.value=0;
			<%end if%>
			//▲by Seike	end▲
			frmPopKakunin.txtNFaxTanka.focus();
			break;
		}	
		afDisabledJishaKanren(frmPopKakunin.chkNShoNewRyokin.checked, xStrNm);		
	}
}

function ajIkou()
{
<% '新→現 %>
	var xIdx;

	<%if aglngKigyoKbn="3" then%>
		frmPopKakunin.txtGKakinKin.value = frmPopKakunin.txtNKakinKin.value
		frmPopKakunin.txtNKakinKin.value = 0
	<%Else%>
		for(xIdx=1;xIdx<4;xIdx++){
			frmPopKakunin.elements[frmPopKakunin.elements["hidchkTNm"+xIdx].value].value = frmPopKakunin.elements[frmPopKakunin.elements["hidchkTNm"+(xIdx+3)].value].value
			frmPopKakunin.elements[frmPopKakunin.elements["hidchkTNm"+(xIdx+3)].value].value = 0
		}
		
		//課金区分
		frmPopKakunin.selGenKaKbn.value = frmPopKakunin.selNewKaKbn.value
		frmPopKakunin.selNewKaKbn.value = "1"
		//料率
		frmPopKakunin.txtGRyoritu.value = frmPopKakunin.txtNRyoritu.value
		frmPopKakunin.txtNRyoritu.value = 0
		//発注行
		frmPopKakunin.txtGHatyuTanka.value = frmPopKakunin.txtNHatyuTanka.value
		frmPopKakunin.txtNHatyuTanka.value = 0
		//FAX枚数
		frmPopKakunin.txtGFaxTanka.value = frmPopKakunin.txtNFaxTanka.value
		frmPopKakunin.txtNFaxTanka.value = 0
//2009/04/21:ADD-start by katahira
		//商品数
		frmPopKakunin.txtGShosuTanka.value = frmPopKakunin.txtNShosuTanka.value
		frmPopKakunin.txtNShosuTanka.value = 0
//2009/04/21:ADD-end by katahira
		//▼Rev 9.12.3	add▼
		<%if agintPopPhase="1" then%>
		frmPopKakunin.txtGShoKoteiKin.value = frmPopKakunin.txtNShoKoteiKin.value
		frmPopKakunin.txtNShoKoteiKin.value = 0
		<%end if%>
		//▲by Seike	end▲
		//2009/04/21:ADD-start by katahira
		//請求下限額が移行されていないため企業以外の場合はここで行う
		frmPopKakunin.txtGSeiKagenKin.value	= frmPopKakunin.txtNSeiKagenKin.value
		frmPopKakunin.txtNSeiKagenKin.value	= 0
		
		frmPopKakunin.txtGShoKagenKin.value	= frmPopKakunin.txtNShoKagenKin.value
		frmPopKakunin.txtNShoKagenKin.value	= 0	
		
		frmPopKakunin.txtGShoJogenKin.value	= frmPopKakunin.txtNShoJogenKin.value
		frmPopKakunin.txtNShoJogenKin.value	= 0				
				
		//2009/04/21:ADD-end by katahira

		//新料金体系
		frmPopKakunin.chkGShoNewRyokin.checked = frmPopKakunin.chkNShoNewRyokin.checked
		frmPopKakunin.chkNShoNewRyokin.checked = false
		//自社管理食材数
		frmPopKakunin.txtGShoJishaRiyoryo.value = frmPopKakunin.txtNShoJishaRiyoryo.value
		frmPopKakunin.txtNShoJishaRiyoryo.value = 0
		frmPopKakunin.txtGShoJishaKakinTanka.value = frmPopKakunin.txtNShoJishaKakinTanka.value
		frmPopKakunin.txtNShoJishaKakinTanka.value = 0
		frmPopKakunin.txtGShoJishaJogenKingaku.value = frmPopKakunin.txtNShoJishaJogenKingaku.value
		frmPopKakunin.txtNShoJishaJogenKingaku.value = 0
		//関連付け商品数
		frmPopKakunin.txtGShoKanrenRiyoryo.value = frmPopKakunin.txtNShoKanrenRiyoryo.value
		frmPopKakunin.txtNShoKanrenRiyoryo.value = 0
		frmPopKakunin.txtGShoKanrenKakinTanka.value = frmPopKakunin.txtNShoKanrenKakinTanka.value
		frmPopKakunin.txtNShoKanrenKakinTanka.value = 0
		frmPopKakunin.txtGShoKanrenJogenKingaku.value = frmPopKakunin.txtNShoKanrenJogenKingaku.value
		frmPopKakunin.txtNShoKanrenJogenKingaku.value = 0
					
	<%End if%>
	//課金開始日
	frmPopKakunin.txtNewKakinFY.value = ""
	frmPopKakunin.txtNewKakinFM.value = "0"
	frmPopKakunin.txtNewKakinFD.value = "0"

}

//日付設定
function SetDays(xMonth,xDay){
	if (xMonth=="" || xDay==""){return("")}
	return(xMonth + '/' + xDay);
}

function afInputCheck()
{
	var xIdx;
	var xLoopCnt;

<%'2005/01/19 テーブル項目の削除のためコメント Start
'	if (afChkStrBlk(frmPopKakunin.txtTyoseiNm1,'調整項目名1',50,false)==false){return false};	//調整項目名1チェック
'	if (afChkStrBlk(frmPopKakunin.txtTyoseiNm2,'調整項目名2',50,false)==false){return false};	//調整項目名2チェック
'	if (afChkStrBlk(frmPopKakunin.txtBikou,'備考',50,false)==false){return false};				//備考チェック
'End %>	
// add-sta 2006/01/18 by Abe
<%	If CLng(agintPopPhase) <> 2 Then %>
	if (afChkStrBlk(frmPopKakunin.txtPostNo,'郵便番号',8,true,true)==false){return false};		//郵便番号チェック
	if (afChkStrBlk(frmPopKakunin.txtSyamei,'請求書名称',40,false)==false){return false};		//請求書名称チェック
	if (afChkStrBlk(frmPopKakunin.txtAddress1Nm,'住所１',50)==false){return false};			//住所１チェック
	if (afChkStrBlk(frmPopKakunin.txtAddress2Nm,'住所２',50,false)==false){return false};		//住所２チェック
	if (afChkStrBlk(frmPopKakunin.txtBusyo,'部署',30,false)==false){return false};				//部署チェック
	if (afChkStrBlk(frmPopKakunin.txtDaihyoNm,'代表者名',50,false)==false){return false};		//代表者名チェック
	if (afChkStrBlk(frmPopKakunin.txtYakusyoku,'役職(敬称)',30,false)==false){return false};	//役職(敬称)チェック
	if (afChkStrBlk(frmPopKakunin.selSystem4,'',50,false)==false){return false};				//システム名4チェック：追加
	if (afChkStrBlk(frmPopKakunin.selSystem5,'',50,false)==false){return false};				//システム名5チェック：追加
	if (afChkStrBlk(frmPopKakunin.selSystem6,'',50,false)==false){return false};				//システム名6チェック：追加
	if (afChkStrBlk(frmPopKakunin.selSystem7,'',50,false)==false){return false};				//システム名7チェック：追加
	if (afChkStrBlk(frmPopKakunin.selSystem8,'',50,false)==false){return false};				//システム名8チェック：追加
	if (afChkStrBlk(frmPopKakunin.selSystem9,'',50,false)==false){return false};				//システム名9チェック：追加
	if (afChkStrBlk(frmPopKakunin.selSystem10,'',50,false)==false){return false};				//システム名10チェック：追加

	if (afChkCode(frmPopKakunin.txtTanka1,'',6,false,0)==false){return false};		//明細単価1チェック：追加
	if (afChkCode(frmPopKakunin.txtTanka2,'',6,false,0)==false){return false};		//明細単価2チェック：追加
	if (afChkCode(frmPopKakunin.txtTanka3,'',6,false,0)==false){return false};		//明細単価3チェック：追加
	if (afChkCode(frmPopKakunin.txtTanka4,'',6,false,0)==false){return false};		//明細単価4チェック：追加
	if (afChkCode(frmPopKakunin.txtTanka5,'',6,false,0)==false){return false};		//明細単価5チェック：追加
	if (afChkCode(frmPopKakunin.txtTanka6,'',6,false,0)==false){return false};		//明細単価6チェック：追加
	if (afChkCode(frmPopKakunin.txtTanka7,'',6,false,0)==false){return false};		//明細単価7チェック：追加
	if (afChkCode(frmPopKakunin.txtTanka8,'',6,false,0)==false){return false};		//明細単価8チェック：追加
	if (afChkCode(frmPopKakunin.txtTanka9,'',6,false,0)==false){return false};		//明細単価9チェック：追加
	if (afChkCode(frmPopKakunin.txtTanka10,'',6,false,0)==false){return false};	//明細単価10チェック：追加
	if (afChkCode(frmPopKakunin.txtTenpo1,'',3,false,0)==false){return false};		//明細店舗数1チェック：追加
	if (afChkCode(frmPopKakunin.txtTenpo2,'',3,false,0)==false){return false};		//明細店舗数2チェック：追加
	if (afChkCode(frmPopKakunin.txtTenpo3,'',3,false,0)==false){return false};		//明細店舗数3チェック：追加
	if (afChkCode(frmPopKakunin.txtTenpo4,'',3,false,0)==false){return false};		//明細店舗数4チェック：追加
	if (afChkCode(frmPopKakunin.txtTenpo5,'',3,false,0)==false){return false};		//明細店舗数5チェック：追加
	if (afChkCode(frmPopKakunin.txtTenpo6,'',3,false,0)==false){return false};		//明細店舗数6チェック：追加
	if (afChkCode(frmPopKakunin.txtTenpo7,'',3,false,0)==false){return false};		//明細店舗数7チェック：追加
	if (afChkCode(frmPopKakunin.txtTenpo8,'',3,false,0)==false){return false};		//明細店舗数8チェック：追加
	if (afChkCode(frmPopKakunin.txtTenpo9,'',3,false,0)==false){return false};		//明細店舗数9チェック：追加
	if (afChkCode(frmPopKakunin.txtTenpo10,'',3,false,0)==false){return false};	//明細店舗数10チェック：追加

    if ((frmPopKakunin.hidWebClFixNotif.value == 1) && (frmPopKakunin.hidWebHakkou.value == 1)) {
	    if (afChkStrBlkBlnk(frmPopKakunin.txtWebClFixMailadd,'WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ',50,true,true,true,true)==false){return false};	//WEB請求通知ﾒｰﾙｱﾄﾞﾚｽチェック
	    //メール入力チェック(ASP担当メールｱﾄﾞﾚｽ)
	    moto = frmPopKakunin.txtWebClFixMailadd.value
	    moto = new String(moto)
	    len = moto.length
	    if (len > 0) {
	        result = moto.search(/[^0-9a-zA-Z\.~\-_@]/)
	        if (result >= 0) {
		        alert('メールアドレスに使用できない文字が含まれています。')
		        frmPopKakunin.txtWebClFixMailadd.focus()
		        return false;
	        }
	        result = moto.search(/([0-9a-zA-Z]|\.|~|-|_)+@([0-9a-zA-Z]|~|-|_)+\.([0-9a-zA-Z]|\.|~|-|_)+/)
	        if (result == 0) {
	        }
	        else {
		        alert('メールアドレスが不正です。\n正しいメールアドレスを入力してください。')
		        frmPopKakunin.txtWebClFixMailadd.focus()
		        return false;
	        }
	    }
    }
	if(frmPopKakunin.hidJidouKbn.value == 1) {
		// 自動引落ONのときのみチェックを行う
		if(frmPopKakunin.selHikiotoshiGinkou.selectedIndex > 0) {
			// 引落銀行が選択されている場合は口座情報の入力をチェック
			if(frmPopKakunin.selYokinSyubetu.value == 9) {
				alert("預金種別を選択してください");
				frmPopKakunin.selYokinSyubetu.focus();
				return false;
			}
			if (afChkStrBlkBlnk(frmPopKakunin.txtKouzaBangou,'口座番号',7,true,true,true)==false){return false};
			if (afChkStrBlkBlnk(frmPopKakunin.txtKouzaMeigi ,'口座名義',50,true,false,true)==false){return false};
			//add sta Rev 10.11.2
			//口座名義に小文字ｶﾅﾁｪｯｸを追加
			if (afChkSmallKana(frmPopKakunin.txtKouzaMeigi)==false){return false};
			//add end Rev 10.11.2
		}
	}
<%	End If %>
// add-end 2006/01/18 by Abe

	<%if aglngKigyoKbn="2" then%>		
		if (afChkNum(frmPopKakunin.txtGRyoritu,'料率',99.99+"％")==false){return false};		//料率チェック
		frmPopKakunin.hidGRyoritu.value=cfChgStrToNum(frmPopKakunin.txtGRyoritu.value)
//2009/04/21:ADD-start by katahira			
		frmPopKakunin.txtGRyoritu.value = cfChgStrToNum(frmPopKakunin.txtGRyoritu.value)
		<% csIsNumeric2 "frmPopKakunin.txtGRyoritu","5","2" %>									//料率(小数部桁数)チェック
//2009/04/21:ADD-end by katahira		
		if (afChkNum(frmPopKakunin.txtNRyoritu,'料率',99.99+"％")==false){return false};		//料率チェック
		frmPopKakunin.hidNRyoritu.value=cfChgStrToNum(frmPopKakunin.txtNRyoritu.value)
//2009/04/21:ADD-start by katahira			
		frmPopKakunin.txtNRyoritu.value = cfChgStrToNum(frmPopKakunin.txtNRyoritu.value)
		<% csIsNumeric2 "frmPopKakunin.txtNRyoritu","5","2" %>									//料率(小数部桁数)チェック
//2009/04/21:ADD-end by katahira		
		if (afChkNum(frmPopKakunin.txtGHatyuTanka,'発注行課金単価',99999)==false){return false};	//発注行課金単価チェック
		frmPopKakunin.hidGHatyuTanka.value=cfChgStrToNum(frmPopKakunin.txtGHatyuTanka.value)
		if (afChkNum(frmPopKakunin.txtNHatyuTanka,'発注行課金単価',99999)==false){return false};	//発注行課金単価チェック
		frmPopKakunin.hidNHatyuTanka.value=cfChgStrToNum(frmPopKakunin.txtNHatyuTanka.value)
		if (afChkNum(frmPopKakunin.txtGFaxTanka,'FAX枚数課金単価',99999)==false){return false};	//FAX枚数課金単価チェック
		frmPopKakunin.hidGFaxTanka.value=cfChgStrToNum(frmPopKakunin.txtGFaxTanka.value)
		if (afChkNum(frmPopKakunin.txtNFaxTanka,'FAX枚数課金単価',99999)==false){return false};	//FAX枚数課金単価チェック
		frmPopKakunin.hidNFaxTanka.value=cfChgStrToNum(frmPopKakunin.txtNFaxTanka.value)
		if (afChkNum(frmPopKakunin.txtGShosuTanka,'商品数課金単価',99999)==false){return false};	//商品数課金単価チェック
		frmPopKakunin.hidGShosuTanka.value=cfChgStrToNum(frmPopKakunin.txtGShosuTanka.value)
		if (afChkNum(frmPopKakunin.txtNShosuTanka,'商品数課金単価',99999)==false){return false};	//商品数課金単価チェック
		frmPopKakunin.hidNShosuTanka.value=cfChgStrToNum(frmPopKakunin.txtNShosuTanka.value)		
		//▼Rev 9.12.3	add▼
		<%if agintPopPhase="1" then%>
		if (afChkNum(frmPopKakunin.txtGShoKoteiKin,'商品数課金単価',99999)==false){return false};	//商品数課金単価チェック
		frmPopKakunin.hidGShoKoteiKin.value=cfChgStrToNum(frmPopKakunin.txtGShoKoteiKin.value)
		if (afChkNum(frmPopKakunin.txtNShoKoteiKin,'商品数課金単価',99999)==false){return false};	//商品数課金単価チェック
		frmPopKakunin.hidNShoKoteiKin.value=cfChgStrToNum(frmPopKakunin.txtNShoKoteiKin.value)  
		if (afChkNum(frmPopKakunin.txtGShoJishaRiyoryo,'現自社管理食材数利用料',99999)==false){return false};	//現自社管理食材数利用料チェック
		frmPopKakunin.hidGShoJishaRiyoryo.value=cfChgStrToNum(frmPopKakunin.txtGShoJishaRiyoryo.value)
		if (afChkNum(frmPopKakunin.txtNShoJishaRiyoryo,'新自社管理食材数利用料',99999)==false){return false};	//新自社管理食材数利用料チェック
		frmPopKakunin.hidNShoJishaRiyoryo.value=cfChgStrToNum(frmPopKakunin.txtNShoJishaRiyoryo.value)
		if (afChkNum(frmPopKakunin.txtGShoJishaKakinTanka,'現自社管理食材数課金単価',99999)==false){return false};	//現自社管理食材数課金単価チェック
		frmPopKakunin.hidGShoJishaKakinTanka.value=cfChgStrToNum(frmPopKakunin.txtGShoJishaKakinTanka.value)
		if (afChkNum(frmPopKakunin.txtNShoJishaKakinTanka,'新自社管理食材数課金単価',99999)==false){return false};	//新自社管理食材数課金単価チェック
		frmPopKakunin.hidNShoJishaKakinTanka.value=cfChgStrToNum(frmPopKakunin.txtNShoJishaKakinTanka.value)
		if (afChkNum(frmPopKakunin.txtGShoJishaJogenKingaku,'現自社管理食材数上限金額',99999)==false){return false};	//現自社管理食材数上限金額チェック
		frmPopKakunin.hidGShoJishaJogenKingaku.value=cfChgStrToNum(frmPopKakunin.txtGShoJishaJogenKingaku.value)
		if (afChkNum(frmPopKakunin.txtNShoJishaJogenKingaku,'新自社管理食材数上限金額',99999)==false){return false};	//新自社管理食材数上限金額チェック
		frmPopKakunin.hidNShoJishaJogenKingaku.value=cfChgStrToNum(frmPopKakunin.txtNShoJishaJogenKingaku.value)
		if (afChkNum(frmPopKakunin.txtGShoKanrenRiyoryo,'現関連付け商品数利用料',99999)==false){return false};	//現関連付け商品数利用料チェック
		frmPopKakunin.hidGShoKanrenRiyoryo.value=cfChgStrToNum(frmPopKakunin.txtGShoKanrenRiyoryo.value)
		if (afChkNum(frmPopKakunin.txtNShoKanrenRiyoryo,'新関連付け商品数利用料',99999)==false){return false};	//新関連付け商品数利用料チェック
		frmPopKakunin.hidNShoKanrenRiyoryo.value=cfChgStrToNum(frmPopKakunin.txtNShoKanrenRiyoryo.value)
		if (afChkNum(frmPopKakunin.txtGShoKanrenKakinTanka,'現関連付け商品数課金単価',99999)==false){return false};	//現関連付け商品数課金単価チェック
		frmPopKakunin.hidGShoKanrenKakinTanka.value=cfChgStrToNum(frmPopKakunin.txtGShoKanrenKakinTanka.value)
		if (afChkNum(frmPopKakunin.txtNShoKanrenKakinTanka,'新関連付け商品数課金単価',99999)==false){return false};	//新関連付け商品数課金単価チェック
		frmPopKakunin.hidNShoKanrenKakinTanka.value=cfChgStrToNum(frmPopKakunin.txtNShoKanrenKakinTanka.value)
		if (afChkNum(frmPopKakunin.txtGShoKanrenJogenKingaku,'現関連付け商品数上限金額',99999)==false){return false};	//現関連付け商品数上限金額チェック
		frmPopKakunin.hidGShoKanrenJogenKingaku.value=cfChgStrToNum(frmPopKakunin.txtGShoKanrenJogenKingaku.value)
		if (afChkNum(frmPopKakunin.txtNShoKanrenJogenKingaku,'新関連付け商品数上限金額',99999)==false){return false};	//新関連付け商品数上限金額チェック
		frmPopKakunin.hidNShoKanrenJogenKingaku.value=cfChgStrToNum(frmPopKakunin.txtNShoKanrenJogenKingaku.value)
		//自社管理食材数上限金額・関連付け商品数上限金額桁数チェック
		if (!afChkJishaKanrenJogen(frmPopKakunin.txtGShoJishaJogenKingaku.value, frmPopKakunin.txtGShoJishaJogenKingaku)){
			return false;
		}
		if (!afChkJishaKanrenJogen(frmPopKakunin.txtNShoJishaJogenKingaku.value, frmPopKakunin.txtNShoJishaJogenKingaku)){
			return false;
		}
		if (!afChkJishaKanrenJogen(frmPopKakunin.txtGShoKanrenJogenKingaku.value, frmPopKakunin.txtGShoKanrenJogenKingaku)){
			return false;
		}
		if (!afChkJishaKanrenJogen(frmPopKakunin.txtNShoKanrenJogenKingaku.value, frmPopKakunin.txtNShoKanrenJogenKingaku)){
			return false;
		}

		if (!afChkJishaKanren(frmPopKakunin.txtGShoJishaRiyoryo.value, frmPopKakunin.txtGShoJishaKakinTanka.value, frmPopKakunin.txtGShoJishaJogenKingaku.value, frmPopKakunin.txtGShoJishaRiyoryo)) {
			return false;
		}
		frmPopKakunin.hidGShoJishaRiyoryo.value=cfChgStrToNum(frmPopKakunin.txtGShoJishaRiyoryo.value);  //自社管理食材数整合性チェック
		frmPopKakunin.hidGShoJishaKakinTanka.value=cfChgStrToNum(frmPopKakunin.txtGShoJishaKakinTanka.value);
		frmPopKakunin.hidGShoJishaJogenKingaku.value=cfChgStrToNum(frmPopKakunin.txtGShoJishaJogenKingaku.value);

		if (!afChkJishaKanren(frmPopKakunin.txtGShoKanrenRiyoryo.value, frmPopKakunin.txtGShoKanrenKakinTanka.value, frmPopKakunin.txtGShoKanrenJogenKingaku.value, frmPopKakunin.txtGShoKanrenRiyoryo)) {
			return false;
		}
		frmPopKakunin.hidGShoKanrenRiyoryo.value=cfChgStrToNum(frmPopKakunin.txtGShoKanrenRiyoryo.value);
		frmPopKakunin.hidGShoKanrenKakinTanka.value=cfChgStrToNum(frmPopKakunin.txtGShoKanrenKakinTanka.value);
		frmPopKakunin.hidGShoKanrenJogenKingaku.value=cfChgStrToNum(frmPopKakunin.txtGShoKanrenJogenKingaku.value);

		if (!afChkJishaKanren(frmPopKakunin.txtNShoJishaRiyoryo.value, frmPopKakunin.txtNShoJishaKakinTanka.value, frmPopKakunin.txtNShoJishaJogenKingaku.value, frmPopKakunin.txtNShoJishaRiyoryo)) {
			return false;
		}
		frmPopKakunin.hidNShoJishaRiyoryo.value=cfChgStrToNum(frmPopKakunin.txtNShoJishaRiyoryo.value);
		frmPopKakunin.hidNShoJishaKakinTanka.value=cfChgStrToNum(frmPopKakunin.txtNShoJishaKakinTanka.value);
		frmPopKakunin.hidNShoJishaJogenKingaku.value=cfChgStrToNum(frmPopKakunin.txtNShoJishaJogenKingaku.value);
		
		if (!afChkJishaKanren(frmPopKakunin.txtNShoKanrenRiyoryo.value, frmPopKakunin.txtNShoKanrenKakinTanka.value, frmPopKakunin.txtNShoKanrenJogenKingaku.value, frmPopKakunin.txtNShoKanrenRiyoryo)) {
			return false;
		}
		frmPopKakunin.hidNShoKanrenRiyoryo.value=cfChgStrToNum(frmPopKakunin.txtNShoKanrenRiyoryo.value);
		frmPopKakunin.hidNShoKanrenKakinTanka.value=cfChgStrToNum(frmPopKakunin.txtNShoKanrenKakinTanka.value);
		frmPopKakunin.hidNShoKanrenJogenKingaku.value=cfChgStrToNum(frmPopKakunin.txtNShoKanrenJogenKingaku.value);
		
		<%end if%>
		//▲by Seike	end▲
	<%End if%>
	
	if (afChkDate(frmPopKakunin.txtNewKakinFY,frmPopKakunin.txtNewKakinFM,frmPopKakunin.txtNewKakinFD,'課金開始日',1)==false){return false};	//課金開始日チェック
	frmPopKakunin.txtNewKakinF.value=frmPopKakunin.txtNewKakinFY.value+"/"+frmPopKakunin.txtNewKakinFM.value+"/"+frmPopKakunin.txtNewKakinFD.value//課金開始日

	<%	'11桁金額ﾁｪｯｸ
		'企業  ：現課金金額,新課金金額
		'取引先：現固定金額,現下限金額,現請求下限額,現上限金額,新固定金額,新下限金額,新請求下限額,新上限金額
	
	if aglngKigyoKbn="3" then%>
		xLoopCnt=3
	<%else%>
		xLoopCnt=13
	<%End if%>
	for(xIdx=1;xIdx<xLoopCnt;xIdx++){
		if (csFuncToHankaku(frmPopKakunin.elements[document.frmPopKakunin.elements["hidchkTNm"+xIdx].value])==false){return false;}
		if (cfChgStrToNum(frmPopKakunin.elements[frmPopKakunin.elements["hidchkTNm"+xIdx].value].value)==null){alert("正しい数値を入力してください");frmPopKakunin.elements[frmPopKakunin.elements["hidchkTNm"+xIdx].value].focus();return false;}
		frmPopKakunin.elements["hidKin"+xIdx].value=cfChgStrToNum(frmPopKakunin.elements[frmPopKakunin.elements["hidchkTNm"+xIdx].value].value)
		if (Math.abs(Number(frmPopKakunin.elements["hidKin"+xIdx].value))>999999999){alert("9桁以上の入力はできません");frmPopKakunin.elements[frmPopKakunin.elements["hidchkTNm"+xIdx].value].focus();return false;}
		if (csFuncIsBlank(frmPopKakunin.elements[document.frmPopKakunin.elements["hidchkTNm"+xIdx].value],frmPopKakunin.elements["hidchkNm"+xIdx].value)==false){return false;}
		if (frmPopKakunin.elements["hidKin"+xIdx].value<0){alert("0以上を入力して下さい");frmPopKakunin.elements[frmPopKakunin.elements["hidchkTNm"+xIdx].value].focus();return false;}
	}

	<%	'11桁金額ﾁｪｯｸ(マイナス可)
		'企業  ：調整金額1,調整金額2
		'取引先：調整金額1,調整金額2
	%>
<%'2005/01/19 テーブル項目の削除のためコメント Start
'	for(xIdx=1;xIdx<3;xIdx++){
'		if (csFuncToHankaku(frmPopKakunin.elements[document.frmPopKakunin.elements["hidWTNm"+xIdx].value])==false){return false;}
'		if (cfChgStrToNum(frmPopKakunin.elements[frmPopKakunin.elements["hidWTNm"+xIdx].value].value)==null){alert("正しい数値を入力してください");frmPopKakunin.elements[frmPopKakunin.elements["hidWTNm"+xIdx].value].focus();return false;}
'		frmPopKakunin.elements["hidWKin"+xIdx].value=cfChgStrToNum(frmPopKakunin.elements[frmPopKakunin.elements["hidWTNm"+xIdx].value].value)
'		if (Math.abs(Number(frmPopKakunin.elements["hidWKin"+xIdx].value))>999999999){alert("9桁以上の入力はできません");frmPopKakunin.elements[frmPopKakunin.elements["hidWTNm"+xIdx].value].focus();return false;}
'		if (csFuncIsBlank(frmPopKakunin.elements[document.frmPopKakunin.elements["hidWTNm"+xIdx].value],frmPopKakunin.elements["hidWNm"+xIdx].value)==false){return false;}
'	}
'End %>	

	return true;
}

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
//	if (apblnBlk==null || apblnBlk==true){
//		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
	if (apblnZen==true){
		if (csFuncChkZenkaku(apCtlNm)==false){return false};			//全角チェック
		}
}
//文字チェック(ブランクチェック付き)
function afChkStrBlkBlnk(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apblnNum,apblnZen)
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

	if ((apCtlNmY.value=='')||(apCtlNmM.value==0)||(apCtlNmD.value==0)){csFuncToHankaku(apCtlNmY)};		//全角⇒半角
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
        xSelKakinKbn = frmPopKakunin.selNewKaKbn.value;
    } else {
        xSelKakinKbn = frmPopKakunin.selGenKaKbn.value;
    }
    switch (xSelKakinKbn) {
        case "5": //変動（商品数）
        case "6": //複合
            if (xIsOldNew === 1) {
                //新旧判定
                if (xIsCheckNewRyokin) {
                    //新料金体系ONの場合
                    frmPopKakunin.txtNShosuTanka.disabled=true;
                    frmPopKakunin.txtNShoKagenKin.disabled=true;
                    frmPopKakunin.txtNShoJogenKin.disabled=true;
                    frmPopKakunin.txtNShoJishaRiyoryo.disabled=false;
                    frmPopKakunin.txtNShoJishaKakinTanka.disabled=false;
                    frmPopKakunin.txtNShoJishaJogenKingaku.disabled=false;
                    frmPopKakunin.txtNShoKanrenRiyoryo.disabled=false;
                    frmPopKakunin.txtNShoKanrenKakinTanka.disabled=false;
                    frmPopKakunin.txtNShoKanrenJogenKingaku.disabled=false;
                } else {
                    frmPopKakunin.txtNShosuTanka.disabled=false;
                    frmPopKakunin.txtNShoKagenKin.disabled=false;
                    frmPopKakunin.txtNShoJogenKin.disabled=false;
                    frmPopKakunin.txtNShoJishaRiyoryo.disabled=true;
                    frmPopKakunin.txtNShoJishaKakinTanka.disabled=true;
                    frmPopKakunin.txtNShoJishaJogenKingaku.disabled=true;
                    frmPopKakunin.txtNShoKanrenRiyoryo.disabled=true;
                    frmPopKakunin.txtNShoKanrenKakinTanka.disabled=true;
                    frmPopKakunin.txtNShoKanrenJogenKingaku.disabled=true;
                }
            } else {
                if (frmPopKakunin.chkGShoNewRyokin.checked) {
                    frmPopKakunin.txtGShosuTanka.disabled=true;
                    frmPopKakunin.txtGShoKagenKin.disabled=true;
                    frmPopKakunin.txtGShoJogenKin.disabled=true;
                    frmPopKakunin.txtGShoJishaRiyoryo.disabled=false;
                    frmPopKakunin.txtGShoJishaKakinTanka.disabled=false;
                    frmPopKakunin.txtGShoJishaJogenKingaku.disabled=false;
                    frmPopKakunin.txtGShoKanrenRiyoryo.disabled=false;
                    frmPopKakunin.txtGShoKanrenKakinTanka.disabled=false;
                    frmPopKakunin.txtGShoKanrenJogenKingaku.disabled=false;
                } else {
                    frmPopKakunin.txtGShosuTanka.disabled=false;
                    frmPopKakunin.txtGShoKagenKin.disabled=false;
                    frmPopKakunin.txtGShoJogenKin.disabled=false;
                    frmPopKakunin.txtGShoJishaRiyoryo.disabled=true;
                    frmPopKakunin.txtGShoJishaKakinTanka.disabled=true;
                    frmPopKakunin.txtGShoJishaJogenKingaku.disabled=true;
                    frmPopKakunin.txtGShoKanrenRiyoryo.disabled=true;
                    frmPopKakunin.txtGShoKanrenKakinTanka.disabled=true;
                    frmPopKakunin.txtGShoKanrenJogenKingaku.disabled=true;
                }
            }    
            break;
        default:
            if (xIsOldNew === 1) {
                //新旧判定
                if (xIsCheckNewRyokin) {
                    //新料金体系ONの場合
                    frmPopKakunin.txtNShosuTanka.disabled=true;
                    frmPopKakunin.txtNShoKagenKin.disabled=true;
                    frmPopKakunin.txtNShoJogenKin.disabled=true;
                } else {
                    frmPopKakunin.txtNShosuTanka.disabled=true;
                    frmPopKakunin.txtNShoKagenKin.disabled=false;
                    frmPopKakunin.txtNShoJogenKin.disabled=false;
                }
                frmPopKakunin.txtNShoJishaRiyoryo.disabled=true;
                frmPopKakunin.txtNShoJishaKakinTanka.disabled=true;
                frmPopKakunin.txtNShoJishaJogenKingaku.disabled=true;
                frmPopKakunin.txtNShoKanrenRiyoryo.disabled=true;
                frmPopKakunin.txtNShoKanrenKakinTanka.disabled=true;
                frmPopKakunin.txtNShoKanrenJogenKingaku.disabled=true;
            } else {
                if (xIsCheckNewRyokin) {
                    //新料金体系ONの場合
                    frmPopKakunin.txtGShosuTanka.disabled=true;
                    frmPopKakunin.txtGShoKagenKin.disabled=true;
                    frmPopKakunin.txtGShoJogenKin.disabled=true;
                } else {
                    frmPopKakunin.txtGShosuTanka.disabled=true;
                    frmPopKakunin.txtGShoKagenKin.disabled=false;
                    frmPopKakunin.txtGShoJogenKin.disabled=false;
                }
                frmPopKakunin.txtGShoJishaRiyoryo.disabled=true;
                frmPopKakunin.txtGShoJishaKakinTanka.disabled=true;
                frmPopKakunin.txtGShoJishaJogenKingaku.disabled=true;
                frmPopKakunin.txtGShoKanrenRiyoryo.disabled=true;
                frmPopKakunin.txtGShoKanrenKakinTanka.disabled=true;
                frmPopKakunin.txtGShoKanrenJogenKingaku.disabled=true;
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
function afChkJishaKanren(xRiyoryo, xKakinTanka, JogenKingaku, elem){
    if (cfChgStrToNum(xRiyoryo) > 0 && (cfChgStrToNum(xKakinTanka) > 0 || cfChgStrToNum(JogenKingaku) > 0)){
        alert('固定金額と課金単価・上限金額は併用できません。');
        elem.focus();
        return false;
    }
    return true;
}

function afCanmaFormat(xTexNm,xFieNm,xKeta)
{	
	if (frmPopKakunin.elements[xTexNm].value == ''){frmPopKakunin.elements[xTexNm].value = 0;}
	cfFormatNumber(frmPopKakunin.elements[xTexNm],xKeta,0,1,false);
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

//システム明細金額クリア：追加
function afClear()
{
	parent.fraPopMeisai.Kingaku1.innerText='<%= agstrKingaku(1) %>'
	parent.fraPopMeisai.Kingaku2.innerText='<%= agstrKingaku(2) %>'
	parent.fraPopMeisai.Kingaku3.innerText='<%= agstrKingaku(3) %>'
	parent.fraPopMeisai.Kingaku4.innerText='<%= agstrKingaku(4) %>'
	parent.fraPopMeisai.Kingaku5.innerText='<%= agstrKingaku(5) %>'
	parent.fraPopMeisai.Kingaku6.innerText='<%= agstrKingaku(6) %>'
	parent.fraPopMeisai.Kingaku7.innerText='<%= agstrKingaku(7) %>'
	parent.fraPopMeisai.Kingaku8.innerText='<%= agstrKingaku(8) %>'
	parent.fraPopMeisai.Kingaku9.innerText='<%= agstrKingaku(9) %>'
	parent.fraPopMeisai.Kingaku10.innerText='<%= agstrKingaku(10) %>'

<%	If CLng(agintPopPhase) <> 2 Then %>
	asKouzaDisable();

	frmShiten.hidGinkoCd.value = <%=aglngGinkouCd%>;
	frmShiten.hidShitenCd.value = <%=aglngGinkouShitenCd%>;
	frmShiten.hidDispMode.value = 1;
	frmShiten.hidJidouKbn.value = frmPopKakunin.hidJidouKbn.value;
	frmShiten.submit();
<%	End If %>
}

//システム明細計算処理：追加
function afSysKeisan(xTanka,xTenpo,xKingaku,xIdx)
{
	var Tanka;
	var Tenpo;

	<%'金額=単価*店舗数%>
	if (frmPopKakunin.elements[xTanka].value==null || frmPopKakunin.elements[xTanka].value==''){
		Tanka=0;}
	else{
		Tanka=frmPopKakunin.elements[xTanka].value;}

	if (frmPopKakunin.elements[xTenpo].value==null || frmPopKakunin.elements[xTenpo].value==''){
		Tenpo=0;}
	else{
		Tenpo=frmPopKakunin.elements[xTenpo].value;}

	frmPopKakunin.elements[xKingaku].value=Number(Tanka)*Number(Tenpo);

	if (xIdx==1){
		parent.fraPopMeisai.Kingaku1.innerText=frmPopKakunin.elements[xKingaku].value;}
	else if (xIdx==2){
		parent.fraPopMeisai.Kingaku2.innerText=frmPopKakunin.elements[xKingaku].value;}
	else if (xIdx==3){
		parent.fraPopMeisai.Kingaku3.innerText=frmPopKakunin.elements[xKingaku].value;}
	else if (xIdx==4){
		parent.fraPopMeisai.Kingaku4.innerText=frmPopKakunin.elements[xKingaku].value;}
	else if (xIdx==5){
		parent.fraPopMeisai.Kingaku5.innerText=frmPopKakunin.elements[xKingaku].value;}
	else if (xIdx==6){
		parent.fraPopMeisai.Kingaku6.innerText=frmPopKakunin.elements[xKingaku].value;}
	else if (xIdx==7){
		parent.fraPopMeisai.Kingaku7.innerText=frmPopKakunin.elements[xKingaku].value;}
	else if (xIdx==8){
		parent.fraPopMeisai.Kingaku8.innerText=frmPopKakunin.elements[xKingaku].value;}
	else if (xIdx==9){
		parent.fraPopMeisai.Kingaku9.innerText=frmPopKakunin.elements[xKingaku].value;}
	else if (xIdx==10){
		parent.fraPopMeisai.Kingaku10.innerText=frmPopKakunin.elements[xKingaku].value;}
}
function afSyukeiKigyoDisable(bMode){
	frmPopKakunin.selPopSyukeiKigyo.disabled = bMode;
	frmPopKakunin.selPopSyukeiTenpo.disabled = bMode;
//add sta Rev 10.11.2	検索ﾎﾞｯｸｽも追加
	frmPopKakunin.txtSrchKigyo.disabled = bMode;
	frmPopKakunin.btnSrchKigyo.disabled = bMode;
	frmPopKakunin.txtSrchTenpo.disabled = bMode;
	frmPopKakunin.btnSrchTenpo.disabled = bMode;
//add end Rev 10.11.2
}

//add sta Rev 10.11.2	入力ﾘｾｯﾄ時におけるdisabled制御処理
function asjSyukeiKigyoDisableReset(jKbn){

	if(jKbn=="1"){
		afSyukeiKigyoDisable(true);
	}else{
		afSyukeiKigyoDisable(false);
	}
}
//add sta Rev 10.11.2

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
'*          　: 2009/04/21 Ver 002 メーカー請求、複合請求対応 by 片平
'*          　: 2009/08/06 Ver 003 D_個別請求にデータが存在する場合、D_請求ｺﾝﾄﾛｰﾙの初期値は利用しないように修正 by 鈴木
'*          　: Rev 24.12.11 V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'************************************************************************
	on error resume next
	
'------↓add-start↓ Ver003 By 鈴木
	Dim xblnInsFlg
'------↑ add-end ↑ Ver003 By 鈴木
	
	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if

	xStr = " SELECT D_請求個別.企業区分,M_" & xTable1 & "." & xTable1 & "名称,D_請求個別.設定区分,D_請求個別.店舗CD,"
	select case agintPopPhase 
	case 0 '企業
		xStr = xStr & " M_店舗.店舗名称,"
	case 1 '仕入先-営業所	
		xStr = xStr & " M_仕入先営業所.営業所名称,"
	case 2 '仕入先-企業
		xStr = xStr & " M_企業.企業名称,"
	end select
	xStr = xStr & " D_請求個別.現課金区分,D_請求個別.現課金金額,D_請求個別.現料率,D_請求個別.現発注行課金単価,"
	xStr = xStr & " D_請求個別.現FAX枚数課金単価,D_請求個別.現下限金額,D_請求個別.現上限金額,D_請求個別.現固定金額,"
	xStr = xStr & " D_請求個別.新課金開始日,D_請求個別.新課金区分,D_請求個別.新課金金額,D_請求個別.新料率,"
	xStr = xStr & " D_請求個別.新発注行課金単価,D_請求個別.新FAX枚数課金単価,D_請求個別.新下限金額,"
	xStr = xStr & " D_請求個別.新上限金額,D_請求個別.新固定金額"
'2005/01/19 テーブル項目の削除のためコメント Start
'	xStr = xStr & " D_請求個別.調整項目名1,D_請求個別.調整金額1,D_請求個別.調整項目名2,D_請求個別.調整金額2,"
'	xStr = xStr & " D_請求個別.備考"
'2005/01/19 テーブル項目の削除のためコメント End
	'追加
	xStr = xStr & " ,D_請求個別.郵便番号,D_請求個別.社名,D_請求個別.住所1,D_請求個別.住所2"
	xStr = xStr & " ,D_請求個別.部署,D_請求個別.代表者名,D_請求個別.役職"
	xStr = xStr & " ,D_請求個別.現請求下限額,D_請求個別.新請求下限額"
	xStr = xStr & " ,D_請求個別.ｼｽﾃﾑ明細項目名1,D_請求個別.ｼｽﾃﾑ明細項目単価1"
	xStr = xStr & " ,D_請求個別.ｼｽﾃﾑ明細項目店舗数1,D_請求個別.ｼｽﾃﾑ明細項目金額1"
	xStr = xStr & " ,D_請求個別.ｼｽﾃﾑ明細項目名2,D_請求個別.ｼｽﾃﾑ明細項目単価2"
	xStr = xStr & " ,D_請求個別.ｼｽﾃﾑ明細項目店舗数2,D_請求個別.ｼｽﾃﾑ明細項目金額2"
	xStr = xStr & " ,D_請求個別.ｼｽﾃﾑ明細項目名3,D_請求個別.ｼｽﾃﾑ明細項目単価3"
	xStr = xStr & " ,D_請求個別.ｼｽﾃﾑ明細項目店舗数3,D_請求個別.ｼｽﾃﾑ明細項目金額3"
	xStr = xStr & " ,D_請求個別.ｼｽﾃﾑ明細項目名4,D_請求個別.ｼｽﾃﾑ明細項目単価4"
	xStr = xStr & " ,D_請求個別.ｼｽﾃﾑ明細項目店舗数4,D_請求個別.ｼｽﾃﾑ明細項目金額4"
	xStr = xStr & " ,D_請求個別.ｼｽﾃﾑ明細項目名5,D_請求個別.ｼｽﾃﾑ明細項目単価5"
	xStr = xStr & " ,D_請求個別.ｼｽﾃﾑ明細項目店舗数5,D_請求個別.ｼｽﾃﾑ明細項目金額5"
	xStr = xStr & " ,D_請求個別.ｼｽﾃﾑ明細項目名6,D_請求個別.ｼｽﾃﾑ明細項目単価6"
	xStr = xStr & " ,D_請求個別.ｼｽﾃﾑ明細項目店舗数6,D_請求個別.ｼｽﾃﾑ明細項目金額6"
	xStr = xStr & " ,D_請求個別.ｼｽﾃﾑ明細項目名7,D_請求個別.ｼｽﾃﾑ明細項目単価7"
	xStr = xStr & " ,D_請求個別.ｼｽﾃﾑ明細項目店舗数7,D_請求個別.ｼｽﾃﾑ明細項目金額7"
	xStr = xStr & " ,D_請求個別.ｼｽﾃﾑ明細項目名8,D_請求個別.ｼｽﾃﾑ明細項目単価8"
	xStr = xStr & " ,D_請求個別.ｼｽﾃﾑ明細項目店舗数8,D_請求個別.ｼｽﾃﾑ明細項目金額8"
	xStr = xStr & " ,D_請求個別.ｼｽﾃﾑ明細項目名9,D_請求個別.ｼｽﾃﾑ明細項目単価9"
	xStr = xStr & " ,D_請求個別.ｼｽﾃﾑ明細項目店舗数9,D_請求個別.ｼｽﾃﾑ明細項目金額9"
	xStr = xStr & " ,D_請求個別.ｼｽﾃﾑ明細項目名10,D_請求個別.ｼｽﾃﾑ明細項目単価10"
	xStr = xStr & " ,D_請求個別.ｼｽﾃﾑ明細項目店舗数10,D_請求個別.ｼｽﾃﾑ明細項目金額10"
	xStr = xStr & " ,D_請求個別.ｼｽﾃﾑ明細出力ﾌﾗｸﾞ,D_請求個別.請求書発行区分"
	xStr = xStr & " ,D_請求個別.自動引落区分"
'' add-sta 2006/01/19 by Abe
	xStr = xStr & " ,D_請求個別.上位企業CD, D_請求個別.上位店舗CD "
'' add-end 2006/01/19 by Abe
'add sta Rev 10.11.2
	xStr = xStr & " ,D_請求個別.WEB発行"
	xStr = xStr & " ,D_請求個別.優先順位"
'add end Rev 10.11.2
'' add-sta 2007/04/26
	If agintPopPhase = 2 Then
		' 仕入先-企業の場合
		xStr = xStr & ", 0 as 取引銀行CD, 0 as 取引銀行支店CD, 9 as 預金種別, '' as 口座番号, '' as 口座名 "
	Else
		xStr = xStr & ", case when 企業設定.企業件数 is not null then isnull(D_請求個別.引落銀行CD, 0) "
		xStr = xStr & " 	else case when D_請求個別.引落銀行CD is null then "
		xStr = xStr & " 		case when D_請求.引落銀行CD is null then M_" & xTable1 & ".取引銀行CD else D_請求.引落銀行CD end  "
		xStr = xStr & " 			else D_請求個別.引落銀行CD end end as 取引銀行CD "

		xStr = xStr & ", case when 企業設定.企業件数 is not null then isnull(D_請求個別.引落銀行支店CD, 0) "
		xStr = xStr & " 	else case when D_請求個別.引落銀行支店CD is null then "
		xStr = xStr & " 		case when D_請求.引落銀行支店CD is null then M_" & xTable1 & ".取引銀行支店CD else D_請求.引落銀行支店CD end "
		xStr = xStr & " 				else D_請求個別.引落銀行支店CD end end as 取引銀行支店CD "

		xStr = xStr & ", case when 企業設定.企業件数 is not null then isnull(D_請求個別.預金種別, 9) "
		xStr = xStr & " 	else case when D_請求個別.預金種別 is null then "
		xStr = xStr & " 		case when D_請求.預金種別 is null then M_" & xTable1 & ".預金種別 else D_請求.預金種別 end "
		xStr = xStr & " 			else D_請求個別.預金種別 end end as 預金種別 "

		xStr = xStr & ", case when 企業設定.企業件数 is not null then isnull(D_請求個別.口座番号, '') "
		xStr = xStr & " 	else case when D_請求個別.口座番号 is null then "
		xStr = xStr & " 		case when D_請求.口座番号 is null then M_" & xTable1 & ".口座番号 else D_請求.口座番号 end "
		xStr = xStr & " 			else D_請求個別.口座番号 end end as 口座番号 "

		xStr = xStr & ", case when 企業設定.企業件数 is not null then isnull(D_請求個別.口座名義, '') "
		xStr = xStr & " 	else case when D_請求個別.口座名義 is null then "
		xStr = xStr & " 		case when D_請求.口座名義 is null then M_" & xTable1 & ".口座名 else D_請求.口座名義 end "
		xStr = xStr & " 			else D_請求個別.口座名義 end end as 口座名 "
	End If
	xStr = xStr & ", D_請求個別.請求予定日 "
	xStr = xStr & ", D_請求個別.WEB請求確定通知 "
	xStr = xStr & ", D_請求個別.WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ "
'' add-end 2007/04/26

	select case agintPopPhase 
	case 0 '企業
		xStr = xStr & " FROM D_請求個別 INNER JOIN"
		xStr = xStr & " M_店舗 ON D_請求個別.企業CD = M_店舗.企業CD AND D_請求個別.店舗CD = M_店舗.店舗CD"
		xStr = xStr & " INNER JOIN M_企業 ON M_企業.企業CD = D_請求個別.企業CD" 
		xStr = xStr & " inner join D_請求 on (M_企業.企業CD = D_請求.企業CD and D_請求.企業区分 = 3) "

		xStr = xStr & " LEFT JOIN (SELECT COUNT(企業CD) AS 企業件数,企業CD,店舗CD"
		xStr = xStr & " FROM D_請求個別"
		xStr = xStr & " GROUP BY 企業CD,店舗CD) 企業設定"
		xStr = xStr & " ON M_店舗.企業CD = 企業設定.企業CD"
		xStr = xStr & " AND M_店舗.店舗CD = 企業設定.店舗CD"

		xStr = xStr & " WHERE D_請求個別.店舗CD = " & aglngTenpoCd 
	case 1 '仕入先-営業所	
'2009/04/21:ADD-start by katahira
		'▼Rev 9.12.3	add▼
		xStr = xStr & " ,D_請求個別.現商品固定金額"
		'▲by Seike		end▲
		xStr = xStr & " ,D_請求個別.現商品数課金単価"
		xStr = xStr & " ,D_請求個別.現商品下限金額"	
		xStr = xStr & " ,D_請求個別.現商品上限金額"	
		'▼Rev 9.12.3	add▼
		xStr = xStr & " ,D_請求個別.新商品固定金額"
		'▲by Seike		end▲
		xStr = xStr & " ,D_請求個別.新商品数課金単価"
		xStr = xStr & " ,D_請求個別.新商品下限金額"	
		xStr = xStr & " ,D_請求個別.新商品上限金額"	
		xStr = xStr & " ,D_請求個別.現新料金体系ﾌﾗｸﾞ"
		xStr = xStr & " ,D_請求個別.現自社管理食材数利用料"
		xStr = xStr & " ,D_請求個別.現自社管理食材数課金単価"
		xStr = xStr & " ,D_請求個別.現自社管理食材数上限金額"
		xStr = xStr & " ,D_請求個別.現関連付け商品数利用料"
		xStr = xStr & " ,D_請求個別.現関連付け商品数課金単価"
		xStr = xStr & " ,D_請求個別.現関連付け商品数上限金額"
		xStr = xStr & " ,D_請求個別.新新料金体系ﾌﾗｸﾞ"
		xStr = xStr & " ,D_請求個別.新自社管理食材数利用料"
		xStr = xStr & " ,D_請求個別.新自社管理食材数課金単価"
		xStr = xStr & " ,D_請求個別.新自社管理食材数上限金額"
		xStr = xStr & " ,D_請求個別.新関連付け商品数利用料"
		xStr = xStr & " ,D_請求個別.新関連付け商品数課金単価"
		xStr = xStr & " ,D_請求個別.新関連付け商品数上限金額"
'2009/04/21:ADD-end by katahira	
		xStr = xStr & " FROM D_請求個別 INNER JOIN"
		xStr = xStr & " M_仕入先営業所 ON D_請求個別.企業CD = M_仕入先営業所.仕入先CD AND D_請求個別.店舗CD = M_仕入先営業所.営業所CD" 
		xStr = xStr & " INNER JOIN M_仕入先 ON M_仕入先.仕入先CD = D_請求個別.企業CD" 
		xStr = xStr & " inner join D_請求 on (M_仕入先.仕入先CD = D_請求.企業CD and D_請求.企業区分 = 2) "

		xStr = xStr & " LEFT JOIN (SELECT COUNT(企業CD) AS 企業件数,企業CD,店舗CD"
		xStr = xStr & " FROM D_請求個別"
		xStr = xStr & " GROUP BY 企業CD,店舗CD) 企業設定"
		xStr = xStr & " ON M_仕入先営業所.仕入先CD = 企業設定.企業CD"
		xStr = xStr & " AND M_仕入先営業所.営業所CD = 企業設定.店舗CD"

		xStr = xStr & " WHERE D_請求個別.店舗CD = " & aglngTenpoCd 
	case 2 '仕入先-企業
'2009/04/21:ADD-start by katahira
		'▼Rev 9.12.3	add▼
		xStr = xStr & " ,D_請求個別.現商品固定金額"
		'▲by Seike		end▲
		xStr = xStr & " ,D_請求個別.現商品数課金単価"
		xStr = xStr & " ,D_請求個別.現商品下限金額"	
		xStr = xStr & " ,D_請求個別.現商品上限金額"	
		'▼Rev 9.12.3	add▼
		xStr = xStr & " ,D_請求個別.新商品固定金額"
		'▲by Seike		end▲
		xStr = xStr & " ,D_請求個別.新商品数課金単価"
		xStr = xStr & " ,D_請求個別.新商品下限金額"	
		xStr = xStr & " ,D_請求個別.新商品上限金額"	
'2009/04/21:ADD-end by katahira	
		xStr = xStr & " FROM M_企業選択 LEFT JOIN M_仕入先 ON M_企業選択.仕入先CD = M_仕入先.仕入先CD"
		xStr = xStr & " LEFT JOIN M_企業 ON M_企業選択.企業CD = M_企業.企業CD"
		xStr = xStr & " LEFT JOIN D_請求個別 ON M_企業選択.仕入先CD = D_請求個別.企業CD"
		xStr = xStr & " AND M_企業選択.企業CD = D_請求個別.業者企業CD" 

		xStr = xStr & " LEFT JOIN(SELECT COUNT(企業区分) AS 企業件数,企業CD,業者企業CD" 
		xStr = xStr & " FROM D_請求個別" 
		xStr = xStr & " WHERE 企業CD =" & aglngKigyoCd
		xStr = xStr & " AND D_請求個別.企業区分 = 2" 
		xStr = xStr & " AND D_請求個別.設定区分 = 1" 
		xStr = xStr & " GROUP BY 企業CD,業者企業CD) 企業設定" 
		xStr = xStr & " ON M_企業選択.仕入先CD = 企業設定.企業CD" 
		xStr = xStr & " AND M_企業選択.企業CD = 企業設定.業者企業CD" 

		xStr = xStr & " WHERE D_請求個別.業者企業CD = " & aglngTenpoCd 
		xStr = xStr & " AND D_請求個別.設定区分 = 1" 
	end select
	xStr = xStr & " AND D_請求個別.企業CD = " & aglngKigyoCd  
	xStr = xStr & " AND D_請求個別.企業区分 = " & aglngKigyoKbn

	objRS.Open xStr,objConn
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf010")
		call asDisplayMsg(99)
		exit sub
	end if
	
	if objRS.EOF then
'------↓add-start↓ Ver003 By 鈴木
		xblnInsFlg = True
'------↑ add-end ↑ Ver003 By 鈴木
		objRS.close
		xBtnFlg=0
		select case agintPopPhase 
		case 0 '企業
'' chg-sta 2007/04/26
			xStr = " select M_企業.企業名称, M_店舗.店舗名称 "
			xStr = xStr & ", case when D_請求個別.引落銀行CD is null then "
			xStr = xStr & " 	case when D_請求.引落銀行CD is null then isnull(M_企業.取引銀行CD, 0) else D_請求.引落銀行CD end  "
			xStr = xStr & " else isnull(D_請求個別.引落銀行CD, 0) end as 取引銀行CD "
			xStr = xStr & ", case when D_請求個別.引落銀行支店CD is null then "
			xStr = xStr & " 	case when D_請求.引落銀行支店CD is null then M_企業.取引銀行支店CD else D_請求.引落銀行支店CD end "
			xStr = xStr & " else isnull(D_請求個別.引落銀行支店CD, 0) end as 取引銀行支店CD "
			xStr = xStr & ", case when D_請求個別.預金種別 is null then "
			xStr = xStr & " 	case when D_請求.預金種別 is null then M_企業.預金種別 else D_請求.預金種別 end "
			xStr = xStr & " else isnull(D_請求個別.預金種別, 9) end as 預金種別 "
			xStr = xStr & ", case when D_請求個別.口座番号 is null then "
			xStr = xStr & " 	case when D_請求.口座番号 is null then M_企業.口座番号 else D_請求.口座番号 end "
			xStr = xStr & " else isnull(D_請求個別.口座番号, '') end as 口座番号 "
			xStr = xStr & ", case when D_請求個別.口座名義 is null then "
			xStr = xStr & " 	case when D_請求.口座名義 is null then M_企業.口座名 else D_請求.口座名義 end "
			xStr = xStr & " else isnull(D_請求個別.口座名義, '') end as 口座名 "
			xStr = xStr & " , isnull(D_請求個別.請求予定日, 0) as 請求予定日 "
			xStr = xStr & " from M_企業 left join M_店舗 on "
			xStr = xStr & " 	M_企業.企業CD = M_店舗.企業CD "
			xStr = xStr & " left join D_請求 on "
			xStr = xStr & " 	M_企業.企業CD = D_請求.企業CD and D_請求.企業区分 = 3 "
			xStr = xStr & " left join D_請求個別 on "
			xStr = xStr & " 	M_企業.企業CD = D_請求個別.企業CD and D_請求個別.企業区分 = 3 and M_店舗.店舗CD = D_請求個別.店舗CD "
			xStr = xStr & " where M_企業.企業CD = " & aglngKigyoCd
			xStr = xStr & " and M_店舗.店舗CD = " & aglngTenpoCd
''			xStr = " SELECT M_企業.企業名称,M_店舗.店舗名称" 
''			xStr = xStr & ", 取引銀行CD, 取引銀行支店CD, 預金種別, 口座番号, 口座名 "
''			xStr = xStr & " FROM M_企業,M_店舗"
''			xStr = xStr & " WHERE M_企業.企業CD = M_店舗.企業CD"
''			xStr = xStr & " AND M_企業.企業CD = " & aglngKigyoCd
''			xStr = xStr & " AND M_店舗.店舗CD = " & aglngTenpoCd 
'' chg-end 2007/04/26
		case 1	'仕入先	
		'SQL文(仕入先-営業所Ver)
'' chg-sta 2007/04/26
			xStr = " select M_仕入先.仕入先名称, M_仕入先営業所.営業所名称 "
			xStr = xStr & ", case when D_請求個別.引落銀行CD is null then "
			xStr = xStr & " 	case when D_請求.引落銀行CD is null then M_仕入先.取引銀行CD else D_請求.引落銀行CD end  "
			xStr = xStr & " else isnull(D_請求個別.引落銀行CD, 0) end as 取引銀行CD "
			xStr = xStr & ", case when D_請求個別.引落銀行支店CD is null then "
			xStr = xStr & " 	case when D_請求.引落銀行支店CD is null then M_仕入先.取引銀行支店CD else D_請求.引落銀行支店CD end "
			xStr = xStr & " else isnull(D_請求個別.引落銀行支店CD, 0) end as 取引銀行支店CD "
			xStr = xStr & ", case when D_請求個別.預金種別 is null then "
			xStr = xStr & " 	case when D_請求.預金種別 is null then M_仕入先.預金種別 else D_請求.預金種別 end "
			xStr = xStr & " else isnull(D_請求個別.預金種別, 9) end as 預金種別 "
			xStr = xStr & ", case when D_請求個別.口座番号 is null then "
			xStr = xStr & " 	case when D_請求.口座番号 is null then M_仕入先.口座番号 else D_請求.口座番号 end "
			xStr = xStr & " else isnull(D_請求個別.口座番号, '') end as 口座番号 "
			xStr = xStr & ", case when D_請求個別.口座名義 is null then "
			xStr = xStr & " 	case when D_請求.口座名義 is null then M_仕入先.口座名 else D_請求.口座名義 end "
			xStr = xStr & " else isnull(D_請求個別.口座名義, '') end as 口座名 "
			xStr = xStr & " , isnull(D_請求個別.請求予定日, 0) as 請求予定日 "
			xStr = xStr & " from M_仕入先 left join M_仕入先営業所 on M_仕入先.仕入先CD = M_仕入先営業所.仕入先CD "
			xStr = xStr & " left join D_請求 on "
			xStr = xStr & " 	M_仕入先.仕入先CD = D_請求.企業CD and D_請求.企業区分 = 2 "
			xStr = xStr & " left join D_請求個別 on "
			xStr = xStr & " 	M_仕入先.仕入先CD = D_請求個別.企業CD and D_請求個別.企業区分 = 2 and M_仕入先営業所.営業所CD = D_請求個別.店舗CD "
			xStr = xStr & " where M_仕入先.仕入先CD = " & aglngKigyoCd
			xStr = xStr & " and M_仕入先営業所.営業所CD = " & aglngTenpoCd
''			xStr = " SELECT M_仕入先.仕入先名称,M_仕入先営業所.営業所名称" 
''			xStr = xStr & " FROM M_仕入先,M_仕入先営業所"
''			xStr = xStr & " WHERE M_仕入先.仕入先CD = M_仕入先営業所.仕入先CD"
''			xStr = xStr & " AND M_仕入先.仕入先CD = " & aglngKigyoCd
''			xStr = xStr & " AND M_仕入先営業所.営業所CD = " & aglngTenpoCd 
'' chg-end 2007/04/26
		case 2	'仕入先	
		'SQL文(仕入先-企業Ver)
			xStr = " SELECT M_仕入先.仕入先名称,M_企業.企業名称"
			xStr = xStr & ", 0 as 取引銀行CD, 0 as 取引銀行支店CD, 9 as 預金種別, '' as 口座番号, '' as 口座名 "
			xStr = xStr & ", 0 as 請求予定日 "
			xStr = xStr & " FROM M_仕入先 INNER JOIN M_企業選択"
			xStr = xStr & " ON M_仕入先.仕入先CD = M_企業選択.仕入先CD"
			xStr = xStr & " INNER JOIN M_企業 ON M_企業選択.企業CD = M_企業.企業CD"
			xStr = xStr & " WHERE M_企業選択.仕入先CD = " & aglngKigyoCd
			xStr = xStr & " AND M_企業選択.企業CD = " & aglngTenpoCd 
		end select

		objRS.Open xStr,objConn
		If Err <> 0 Then
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf010")
			Call asDisplayMsg(99)
			Exit Sub 
		End If

		agstrKigyoNm = objRS(xTable1 & "名称")
		agstrTenpoNm = objRS(xTable2 & "名称")
'' add-sta 2007/04/26
		aglngGinkouCd = objRS("取引銀行CD")
		aglngGinkouShitenCd = objRS("取引銀行支店CD")
		aglngYokinSyubetu = objRS("預金種別")
		aglngKouzaBangou = objRS("口座番号")
		agstrKouzaMei = objRS("口座名")
		agstrNyukinYoteiBi = objRS("請求予定日")
'' add-end 2007/04/26

		for aglngCnt=1 to 10
			agstrSystem(aglngCnt)=""	'追加
			agstrTanka(aglngCnt)="0"	'追加
			agstrTenpo(aglngCnt)="1"	'追加：個別設定なので1固定
			agstrKingaku(aglngCnt)="0"	'追加
		next

'' add-sta 2006/01/19 by Abe
		agstrJyouiKigyo = "0"
		agstrJyouiTenpo = "0"
'' add-end 2006/01/19 by Abe
'add sta Rev 10.11.2
		apintWebHakkou = "0"
		apintYusenJunni = "1"
'add end Rev 10.11.2
	else
'------↓add-start↓ Ver003 By 鈴木
		xblnInsFlg = False
'------↑ add-end ↑ Ver003 By 鈴木
		xBtnFlg=1
		aglngKigyoKbn = objRS("企業区分")
		agstrKigyoNm = objRS(xTable1 & "名称")
		aglngSeteiKbn = objRS("設定区分")
		agstrTenpoNm = objRS(xTable2 & "名称")

		agstrPostNo = objRS("郵便番号")			'追加
		agstrSyamei = objRS("社名")				'追加
		agstrAddress1Nm = objRS("住所1")			'追加
		agstrAddress2Nm = objRS("住所2")			'追加
		agstrBusyo = objRS("部署")				'追加
		agstrDaihyoNm = objRS("代表者名")		'追加
		agstrYakusyoku = objRS("役職")			'追加

		agstrGenKaKbn = objRS("現課金区分")
'2009/04/21:ADD-start by katahira
		if agstrGenKaKbn = "9"then
			agstrGenKaKbn = "6"	
		end if
'2009/04/21:ADD-end by katahira			
		aglngGKakinKin = objRS("現課金金額")				
		aglngGRyoritu = objRS("現料率")			
		aglngGHatyuTanka = objRS("現発注行課金単価")
		aglngGFaxTanka = objRS("現FAX枚数課金単価")	
				
		aglngGKagenKin = objRS("現下限金額")	
		if objRS("現上限金額") = "999999999"then
			aglngGJogenKin = 0	
		else
			aglngGJogenKin = objRS("現上限金額")	
		end if	
		
'2009/04/21:ADD-start by katahira
		if agintPopPhase <> 0 then '企業以外
			'▼Rev 9.12.3	add▼
			aglngGShoKoteiKin=objRS("現商品固定金額")	
			'▲by Seike		end▲
			aglngGShosuTanka = objRS("現商品数課金単価")		
			
			aglngGShoKagenKin = cfSetZero(objRS("現商品下限金額"))	
			if objRS("現商品上限金額") = "999999999"then
				aglngGShoJogenKin = 0	
			else
				aglngGShoJogenKin = cfSetZero(objRS("現商品上限金額"))	
			end if	

		end if
		
        agblnGShoNewRyokin = cfSetZero(objRS("現新料金体系ﾌﾗｸﾞ"))
        aglngGShoJishaRiyoryo = cfSetZero(objRS("現自社管理食材数利用料"))
        aglngGShoJishaKakinTanka = cfSetZero(objRS("現自社管理食材数課金単価"))
        aglngGShoJishaJogenKingaku = cfSetZero(objRS("現自社管理食材数上限金額"))
        aglngGShoKanrenRiyoryo = cfSetZero(objRS("現関連付け商品数利用料"))
        aglngGShoKanrenKakinTanka = cfSetZero(objRS("現関連付け商品数課金単価"))
        aglngGShoKanrenJogenKingaku = cfSetZero(objRS("現関連付け商品数上限金額"))
        agblnNShoNewRyokin = cfSetZero(objRS("新新料金体系ﾌﾗｸﾞ"))
        aglngNShoJishaRiyoryo = cfSetZero(objRS("新自社管理食材数利用料"))
        aglngNShoJishaKakinTanka = cfSetZero(objRS("新自社管理食材数課金単価"))
        aglngNShoJishaJogenKingaku = cfSetZero(objRS("新自社管理食材数上限金額"))
        aglngNShoKanrenRiyoryo = cfSetZero(objRS("新関連付け商品数利用料"))
        aglngNShoKanrenKakinTanka = cfSetZero(objRS("新関連付け商品数課金単価"))
        aglngNShoKanrenJogenKingaku = cfSetZero(objRS("新関連付け商品数上限金額"))

		
'2009/04/21:ADD-end by katahira			
		
		aglngGSeiKagenKin = cfSetZero(objRS("現請求下限額"))		'追加
		aglngGKoteiKin = objRS("現固定金額")
		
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
		aglngNKakinKin = objRS("新課金金額")					
		aglngNRyoritu = objRS("新料率")					
		aglngNHatyuTanka = objRS("新発注行課金単価")
		aglngNFaxTanka = objRS("新FAX枚数課金単価")
							
		aglngNKagenKin = objRS("新下限金額")			
		if objRS("新上限金額") = "999999999"then
			aglngNJogenKin = 0	
		else
			aglngNJogenKin = objRS("新上限金額")	
		end if	
		
'2009/04/21:ADD-start by katahira
		if agintPopPhase <> 0 then '企業以外
			'▼Rev 9.12.3	add▼
			aglngNShoKoteiKin = objRS("新商品固定金額")
			'▲by Seike		end▲
			aglngNShosuTanka = objRS("新商品数課金単価")

			aglngNShoKagenKin = cfSetZero(objRS("新商品下限金額"))	
			if objRS("新商品上限金額") = "999999999"then
				aglngNShoJogenKin = 0	
			else
				aglngNShoJogenKin = cfSetZero(objRS("新商品上限金額"))	
			end if	
							
		end if
		
'2009/04/21:ADD-end by katahira			
		
		aglngNSeiKagenKin = cfSetZero(objRS("新請求下限額"))		'追加
		aglngNKoteiKin	= objRS("新固定金額")		
'2005/01/19 テーブル項目の削除のためコメント Start
'		agstrTyoseiNm1 = objRS("調整項目名1")					
'		agstrTyoseiKin1	= objRS("調整金額1")		
'		agstrTyoseiNm2 = objRS("調整項目名2")		
'		agstrTyoseiKin2 = objRS("調整金額2")	
'		agstrBikou = objRS("備考")
'2005/01/19 テーブル項目の削除のためコメント End

		for aglngCnt=1 to 10
			agstrSystem(aglngCnt)=objRS("ｼｽﾃﾑ明細項目名" & aglngCnt)		'追加
			if isnull(agstrSystem(aglngCnt)) then
				agstrSystem(aglngCnt)=""
			end if
			agstrTanka(aglngCnt)=objRS("ｼｽﾃﾑ明細項目単価" & aglngCnt)	'追加
			agstrTenpo(aglngCnt)=1										'追加：個別設定なので1固定
			agstrKingaku(aglngCnt)=objRS("ｼｽﾃﾑ明細項目金額" & aglngCnt)	'追加
		next
		agstrMeisaiFlg = objRS("ｼｽﾃﾑ明細出力ﾌﾗｸﾞ")	'追加
		agstrSeikyukbn = objRS("請求書発行区分")	'追加
		agstrJidou = objRS("自動引落区分")		'追加
'' add-sta 2006/01/19 By Abe
		agstrJyouiKigyo = objRS("上位企業CD")
		agstrJyouiTenpo = objRS("上位店舗CD")
'' add-end 2006/01/19 By Abe
'add sta Rev 10.11.2
		apintWebHakkou = objRS("WEB発行")
		apintYusenJunni = objRS("優先順位")
'add end Rev 10.11.2
'' add-sta 2007/04/26
		aglngGinkouCd = objRS("取引銀行CD")
		aglngGinkouShitenCd = objRS("取引銀行支店CD")
		aglngYokinSyubetu = objRS("預金種別")
		aglngKouzaBangou = objRS("口座番号")
		agstrKouzaMei = objRS("口座名")
		agstrNyukinYoteiBi = objRS("請求予定日")
'' add-end 2007/04/26
		apintWebClFixNotif = objRS("WEB請求確定通知")
		apstrWebClFixMailadd = objRS("WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ")		

	End if	

	objRS.close

Dim xStrSql

'------↓upd-start↓ Ver003 By 鈴木
	If xblnInsFlg Then
		xStrSql = " SELECT 固定金額,基本料率,明細請求単価,FAX請求単価,商品請求単価"	
		xStrSql = xStrSql & " FROM D_請求ｺﾝﾄﾛｰﾙ"
		objRS.Open xStrSql,objConn
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStrSql, "Error", "gdf010")
			call asDisplayMsg(99)
			exit sub
		end if
		if not objRS.EOF then
			xDefKotei  = CStr(objRS("固定金額"))
			xDefRitsu  = CStr(objRS("基本料率"))
			xDefMeisai = CStr(objRS("明細請求単価"))
			xDefFax    = CStr(objRS("FAX請求単価"))
			xDefShohin = CStr(objRS("商品請求単価"))
		end if	
		objRS.close
	Else
		xDefKotei  = ""
		xDefRitsu  = ""
		xDefMeisai = ""
		xDefFax    = ""
		xDefShohin = ""
	End If
'	'SQL文作成
''2009/04/21:UPD-start by katahira
''	xStrSql = " SELECT 固定金額,基本料率,明細請求単価,FAX請求単価"
'	xStrSql = " SELECT 固定金額,基本料率,明細請求単価,FAX請求単価,商品請求単価"	
''2009/04/21:UPD-end by katahira			
'	xStrSql = xStrSql & " FROM D_請求ｺﾝﾄﾛｰﾙ"
'
'	objRS.Open xStrSql,objConn
'	
'	if err<>0 then
'	'ﾒｯｾｰｼﾞ表示
'		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStrSql, "Error", "gdf010")
'		call asDisplayMsg(99)
'		exit sub
'	end if
'	
'	if objRS.EOF then
'	else
'		xDefKotei = objRS("固定金額")
'		xDefRitsu = objRS("基本料率")
'		xDefMeisai = objRS("明細請求単価")
'		xDefFax = objRS("FAX請求単価")
''2009/04/21:ADD-start by katahira
'		xDefShohin = objRS("商品請求単価")
''2009/04/21:ADD-end by katahira		
'	end if	
'	objRS.close
'------↑ upd-end ↑ Ver003 By 鈴木
	
'' add-sta 2006/01/19 by Abe
	' 集計対象企業/仕入先抽出
	Call afGetSyukeiKigyo()
	' 集計対象店舗/営業所抽出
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
'' add-end 2007/04/26

'add sta Rev 10.11.2
	'申請情報を取得
	apintShinseiFlg = 0
	If	xblnInsFlg = false Then
	    If Not(afGetShinsei) Then
		    Call asDisplayMsg(99)
		    Exit Sub
	    End If
	End If
'add end Rev 10.11.2

	call cfCloseDatabase
	call asMeisaiHTML

end sub
%>

<!-- add-sta 2006/01/19 by Abe -->
<%
Function afGetSyukeiKigyo()
'************************************************************************
'*  関数名　　: function afGetSyukeiKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の集計対象企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/01/19 Rev 5.1.20 新規作成 by 安倍
'************************************************************************
Dim xSql
Dim xTable

	afGetSyukeiKigyo = false

	If CLng(aglngKigyoKbn) = 3 Then
		' 企業
		xTable = "企業"
	Else	' aglngKigyoKbn = 2
		' 仕入先(登録先)
		xTable = "仕入先"
	End If

	xSql = "select M_" & xTable & "." & xTable & "CD, M_" & xTable & "." & xTable & "名称 "
	xSql = xSql & " from M_" & xTable
	xSql = xSql & " inner join (select 企業CD from D_請求 where 企業区分 = " & aglngKigyoKbn
	xSql = xSql & "  and (契約開始日 is not null or 契約開始日 <> '') "
	xSql = xSql & ") as W_D_請求 on M_" & xTable & "." & xTable & "CD = W_D_請求.企業CD "
	xSql = xSql & " order by M_" & xTable & "." & xTable & "CD asc "

	apResultSyukeiKigyo = cfMkArraySearchData(xSql,apSyukeiKigyoCnt,apstrSyukeiKigyoTbl,false)
	select case apResultSyukeiKigyo
		case SQL_NG
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSql, "Error", "gdf010")
			call asDisplayMsg(99)
			exit function
	end select
	
	afGetSyukeiKigyo = true
End Function
%>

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
	xSql = xSql & " 	D_請求個別.企業区分 = " & aglngKigyoKbn
	xSql = xSql & " order by "
	xSql = xSql & " 	D_請求個別.企業CD, D_請求個別.店舗CD "

	apResultSyukeiTenpo = cfMkArraySearchData(xSql, apSyukeiTenpoCnt, apstrSyukeiTenpoTbl, false)
	Select Case apResultSyukeiTenpo
		Case SQL_NG
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSql, "Error", "gdf010")
			call asDisplayMsg(99)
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
			Call asDisplayMsg(8)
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
			Call asDisplayMsg(9)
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
	xSql = xSql & " ,D_請求_申請.WEB請求確定通知"
	xSql = xSql & " ,D_請求_申請.WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ"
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
	xSql = xSql & " AND   D_請求_申請.店舗CD     = " & aglngTenpoCd
	xSql = xSql & " AND   D_請求_申請.反映済ﾌﾗｸﾞ = 0"
	
	Select Case cfMkArraySearchData(xSql, xCnt, xData, false)
		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有り
			'申請ﾌﾗｸﾞを立てる
			apintShinseiFlg = 1

		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			apintShinseiFlg = 0
			afGetShinsei = True
			Exit Function
		Case Else
		'ｴﾗｰ
			Call csOutputLogtxt(aplngGinkouResult, Err.Description & "：" & xSql, "Error", "gdf010")
			Call asDisplayMsg(99)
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
    apintShinWebClFixNotif  = xData(23,0)   'WEB請求確定通知
    apstrShinWebClFixMailadd = xData(24,0)  'WEB請求確定通知ﾒｰﾙｱﾄﾞﾚｽ
	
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
'*            : Rev 15.7.22 請求業務改善対応 by 藤本
'************************************************************************
	Dim apstrEnable
	Dim xDisable
	
	if xBtnFlg=1 then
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
<body onload="if(<%=aglngKigyoKbn%>==2){ajDisable(0);ajDisable(1);};frmPopKakunin.txtNewKakinFY.focus();
	 csChgSecondListValue(frmPopKakunin.selPopSyukeiTenpo, frmPopKakunin.selPopSyukeiKigyo.selectedIndex,
	<%=agstrJyouiTenpo%>, true, true, valPattern, txtPattern, cntPattern);asKouzaDisable();asSeikyuKakuteiDisable();">
	<form action="popmeisai.asp" method="post" name="frmPopKakunin" target="_self" onsubmit="return false">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidKigyoCd"	value="<%=aglngKigyoCd%>">
		<input type="hidden" name="hidTenpoCd"	value="<%=aglngTenpoCd%>">
		<input type="hidden" name="hidSeteiKbn" value="<%=aglngSeteiKbn%>">
		<input type="hidden" name="hidPopPhase" value="<%=agintPopPhase%>">
<!--add sta Rev 10.11.2-->
	<%If apintShinseiFlg = 1 Then%>
		<%'申請情報ｷｰ項目をhidden項目に%>
		<input type="hidden" name="hidShinKigyoKbn"value="<%=apintShinKigyoKbn%>">	<%'企業区分%>
		<input type="hidden" name="hidShinKigyoCd" value="<%=aplngShinKigyoCd%>">	<%'企業CD%>
		<input type="hidden" name="hidShinTenpoCd" value="<%=aplngShinTenpoCd%>">	<%'店舗CD%>
		<input type="hidden" name="hidShinseiDate" value="<%=apstrShinseiDate%>">	<%'申請日付%>
	<%End If%>
		<input type="hidden" name="hidHanneiFlg"   value="<%=Request("hidHanneiFlg")%>"><%'反映済ﾌﾗｸﾞ%>
<!--add end Rev 10.11.2-->
<%
	call asFiledHTML
%>
	<tr height="27px">
		<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
			<td align="center">
				<input type="button" value="更新" name="btnKoushin" style="HEIGHT:25px;WIDTH:110px" id="btnKoushin" onclick="if(parent.fraPopMeisai.afInputCheck()){frmPopKakunin.hidPhase.value=9;parent.fraPopMeisai.frmPopKakunin.submit();}"></td>
<!--add sta Rev 10.11.2-->
			<%If apintShinseiFlg = 1 And agintPhase <> 2 Then%>
			<td align="center">
				<input type="button" value="反映更新" name="btnHanei" style="HEIGHT:25px;WIDTH:110px;display : block" id="btnHanei"
				 onclick="afHaneiFunction();frmPopKakunin.hidPhase.value=2;frmPopKakunin.hidHanneiFlg.value=1;">
			</td>
			<%End If%>
<!--add end Rev 10.11.2-->
			<td align="center">
<%
'2009/04/21:ADD-start by katahira
'入力リセット時で企業の場合は金額リセット処理を行わないように修正
'2009/04/21:ADD-end by katahira	
%>
<%'chg sta Rev 10.11.2	請求書発行区分による請求個別ｾﾚｸﾄﾎﾞｯｸｽのdisabled制御を修正%>
<%If CLng(agintPopPhase) = 2 Or CLng(agstrSeikyukbn) = 1 Then	'仕入先-企業の場合 or 請求書発行区分が有 は非表示
	xDisable = 1
End If	%>
				<input type="button" value="入力リセット" name="reset1" style="HEIGHT:25px;WIDTH:110px" id="reset1"
				onclick="frmPopKakunin.reset();if(<%=agintPopPhase%>!=2){afClear();}
				if(<%=aglngKigyoKbn%>!=3){ajDisable(0);ajDisable(1);};asKouzaDisable();asjSyukeiKigyoDisableReset(<%=xDisable%>);btnHanei.style.display='block';
				asSeikyuKakuteiDisable()"></td>
<%'chg end Rev 10.11.2%>

			<td align="center">
				<input type="button" <%=apstrEnable%> value="削除" name="btnDel" style="HEIGHT:25px;WIDTH:110px" id="btnDel" onclick="if(parent.fraPopMeisai.afInputCheck()){frmPopKakunin.hidPhase.value=7;parent.fraPopMeisai.frmPopKakunin.submit();}"></td>
		</table>
		</tr>
		</td>
	</table>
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
'*            : 2006/01/18 Rev 5.1.20 仕入先からの企業設定の場合は宛名、その他情報の項目表示をしない by 安倍
'*  更新履歴　: 2009/04/21 Rev 9.4.21 メーカー請求、複合請求対応 by 片平
'*　更新履歴　: 2010/11/02 Rev 10.11.2 申請情報を追加　by 神田
'*  更新履歴  : Rev 12.6.18 システム項目名追加 by 田坂
'*           : Rev 24.12.11 V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'************************************************************************
	'HTML作成
Dim apstrSelected()	'選択用配列
Dim xDisable
Dim i
Dim xTitleColor
Dim xFontColor

%>
<script language="JavaScript">
<!--//
//chg sta Rev 10.11.2  支店CDは選択できるように変更
function asReloadShiten(jShitenCd) {
	// 現在選択中の銀行CDを設定。支店CDは強制的に選択なし
	frmShiten.hidGinkoCd.value = frmPopKakunin.selHikiotoshiGinkou[frmPopKakunin.selHikiotoshiGinkou.selectedIndex].value;
	//入力値が無い場合は選択無し
	if (jShitenCd==''){
	frmShiten.hidShitenCd.value = 0;
	//支店CDが入力されていたら、入力値を与える
	}else{
	frmShiten.hidShitenCd.value = jShitenCd;
	}
	frmShiten.hidDispMode.value = 1;
	frmShiten.hidJidouKbn.value = 1;
	// 口座情報はクリア
	frmPopKakunin.selYokinSyubetu.selectedIndex = 2;
	frmPopKakunin.txtKouzaBangou.value = "";
	frmPopKakunin.txtKouzaMeigi.value = "";
	frmShiten.submit();
}
//chg end Rev 10.11.2

function asKouzaDisable() {
<%	If CLNg(agintPopPhase) <> 2 Then %>
	if(frmPopKakunin.hidJidouKbn.value == 1) {
		frmPopKakunin.selHikiotoshiGinkou.disabled = false;
		ifraGinkouShiten.frmGinkoShiten.selShiten.disabled = false;
		frmPopKakunin.selYokinSyubetu.disabled = false;
		frmPopKakunin.txtKouzaBangou.disabled = false;
		frmPopKakunin.txtKouzaMeigi.disabled = false;
//add sta Rev 10.11.2	検索ﾎﾞｯｸｽを追加
		frmPopKakunin.txtSrchGinkou.disabled = false;
		frmPopKakunin.btnSrchGinkou.disabled = false;
		frmPopKakunin.txtSrchGinShiten.disabled = false;
		frmPopKakunin.btnSrchGinShiten.disabled = false;
//add end Rev 10.11.2
	} else {
		frmPopKakunin.selHikiotoshiGinkou.disabled = true;
		ifraGinkouShiten.frmGinkoShiten.selShiten.disabled = true;
		frmPopKakunin.selYokinSyubetu.disabled = true;
		frmPopKakunin.txtKouzaBangou.disabled = true;
		frmPopKakunin.txtKouzaMeigi.disabled = true;
//add sta Rev 10.11.2
		frmPopKakunin.txtSrchGinkou.disabled = true;
		frmPopKakunin.btnSrchGinkou.disabled = true;
		frmPopKakunin.txtSrchGinShiten.disabled = true;
		frmPopKakunin.btnSrchGinShiten.disabled = true;
//add end Rev 10.11.2
	}
<%	End If %>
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
			while (jIndx <= frmPopKakunin.selHikiotoshiGinkou.length-1){
				if (jControl.value==frmPopKakunin.selHikiotoshiGinkou[jIndx].value)
				{
					frmPopKakunin.selHikiotoshiGinkou[jIndx].selected=true;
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
			while (jIndx <= frmPopKakunin.selPopSyukeiKigyo.length-1){
				if (jControl.value==frmPopKakunin.selPopSyukeiKigyo[jIndx].value)
				{
					frmPopKakunin.selPopSyukeiKigyo[jIndx].selected=true;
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
			while (jIndx <= frmPopKakunin.selPopSyukeiTenpo.length-1){
				if (jControl.value==frmPopKakunin.selPopSyukeiTenpo[jIndx].value)
				{
					frmPopKakunin.selPopSyukeiTenpo[jIndx].selected=true;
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
        document.frmPopKakunin.rdoJidouKbn[document.frmPopKakunin.hidShinHikiKbn.value].checked = true;
        //自動引落判定フラグ
        frmPopKakunin.hidJidouKbn.value = document.frmPopKakunin.hidShinHikiKbn.value;
        //請求書発行
        document.frmPopKakunin.rdoWebHakkou[document.frmPopKakunin.hidShinWebHakkou.value].checked = true;
        document.frmPopKakunin.hidWebHakkou.value = document.frmPopKakunin.hidShinWebHakkou.value;
        //WEB請求確定通知
        document.frmPopKakunin.rdoWebClFixNotif[document.frmPopKakunin.hidShinWebClFixNotif.value].checked = true;
        document.frmPopKakunin.hidWebClFixNotif.value = document.frmPopKakunin.hidShinWebClFixNotif.value;
        //WEB請求通知メールアドレス
        document.frmPopKakunin.txtWebClFixMailadd.value = document.frmPopKakunin.hidShinWebClFixMailadd.value;
        //引落銀行
        var target = document.frmPopKakunin.hidShinGinkouCd.value;
        var i;
        for (i = 0; i < document.frmPopKakunin.selHikiotoshiGinkou.options.length; i++) {
            if (document.frmPopKakunin.selHikiotoshiGinkou.options[i].value == target) {
                document.frmPopKakunin.selHikiotoshiGinkou.selectedIndex = i;
                break;
            }
        }
　　　　
　　　　//引落銀行支店
	    frmShiten.hidGinkoCd.value = frmPopKakunin.selHikiotoshiGinkou[frmPopKakunin.selHikiotoshiGinkou.selectedIndex].value;
        frmShiten.hidShitenCd.value = document.frmPopKakunin.hidShinShitenCd.value;
	    frmShiten.submit();

　　　　//口座情報：預金種別
        var target = document.frmPopKakunin.hidShinYokinCd.value;
        var i;
        for (i = 0; i < document.frmPopKakunin.selYokinSyubetu.options.length; i++) {
            if (document.frmPopKakunin.selYokinSyubetu.options[i].value == target) {
                document.frmPopKakunin.selYokinSyubetu.selectedIndex = i;
                break;
            }
        }
        asKouzaDisable();
　　　　//口座情報：口座番号
        document.frmPopKakunin.txtKouzaBangou.value = document.frmPopKakunin.hidShinKouzaNo.value;
　　　　//口座情報：口座名義
        document.frmPopKakunin.txtKouzaMeigi.value = document.frmPopKakunin.hidShinKouzaNm.value;
　　　　//口座情報：郵便番号
        document.frmPopKakunin.txtPostNo.value = document.frmPopKakunin.hidShinYubinNo.value;
　　　　//口座情報：請求書名称
        document.frmPopKakunin.txtSyamei.value = document.frmPopKakunin.hidShinShamei.value;
　　　　//口座情報：住所１
        document.frmPopKakunin.txtAddress1Nm.value = document.frmPopKakunin.hidShinJusho1.value;
　　　　//口座情報：住所２
        document.frmPopKakunin.txtAddress2Nm.value = document.frmPopKakunin.hidShinJusho2.value;
　　　　//口座情報：部署
        document.frmPopKakunin.txtBusyo.value = document.frmPopKakunin.hidShinBusho.value;
　　　　//口座情報：代表者名
        document.frmPopKakunin.txtDaihyoNm.value = document.frmPopKakunin.hidShinDaihyo.value;
　　　　//口座情報：役職(敬称)
        document.frmPopKakunin.txtYakusyoku.value = document.frmPopKakunin.hidShinYakushoku.value;
        //反映更新ボタン消去
        btnHanei.style.display = "none";
        asSeikyuKakuteiDisable();
    } else {
        return false
    }
}

// WEB請求確定通知のdisabled制御
function asSeikyuKakuteiDisable() {
    if( document.frmPopKakunin.hidWebHakkou != undefined ){
        if (document.frmPopKakunin.hidWebHakkou.value == 1) {
            frmPopKakunin.rdoWebClFixNotif[0].disabled = false;
            frmPopKakunin.rdoWebClFixNotif[1].disabled = false;
            asWebSeikyuMailDisable();	
        } else {
            frmPopKakunin.rdoWebClFixNotif[0].disabled = true;
            frmPopKakunin.rdoWebClFixNotif[1].disabled = true;
            frmPopKakunin.txtWebClFixMailadd.disabled  = true;    
        }
    }
}

// WEB請求ﾒｰﾙｱﾄﾞﾚｽのdisabled制御
function asWebSeikyuMailDisable() {
	if(frmPopKakunin.hidWebClFixNotif.value == 1) {
		// "受ける"選択時
		frmPopKakunin.txtWebClFixMailadd.disabled     = false;
	} else {
		// "受けない"選択時
		frmPopKakunin.txtWebClFixMailadd.disabled     = true;
	}
}

//-->
</script>
	<table border="1" cellspacing="0" cellpadding="0" align="center" height="25px" width="700px">
	<tr>
		<td bgcolor="<%= GD_TABLE_TITLE %>" height="22px" colspan="5" align="center"><font color="white"><%=xTable1%>情報</font></td></tr>
	<tr height="27px">
		<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white"><%=xTable1%>コード</font></td>
		<td width="35%" bgcolor="<%= GD_TABLE_FIELD %>"><label><%= aglngKigyoCd %></label>		
			<input type="hidden" name="txtKigyoCd" value="<%= aglngKigyoCd %>"></td>
		<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white"><%=xTable1%>名称</font></td>
		<td width="35%" bgcolor="<%= GD_TABLE_FIELD %>"><label><%= agstrKigyoNm %></label>
			<input type="hidden" name="txtKigyoNm" value="<%= agstrKigyoNm %>"></td>
	</tr>
	<tr height="27px">
		<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white"><%=xTable2%>コード</font></td>
		<td width="35%" bgcolor="<%= GD_TABLE_FIELD %>"><label><%= aglngTenpoCd %></label>		
			<input type="hidden" name="txtTenpoCd" value="<%= aglngTenpoCd %>"></td>
		<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white"><%=xTable2%>名称</font></td>
		<td width="35%" bgcolor="<%= GD_TABLE_FIELD %>"><label><%= agstrTenpoNm %></label>
			<input type="hidden" name="txtTenpoNm" value="<%= agstrTenpoNm %>"></td>
<!-- add-sta 2006/01/19 by Abe -->
	</tr>
	<!-- 仕入先-企業の場合は非表示 -->
<%	If CLng(agintPopPhase) = 2 Or CLng(agstrSeikyukbn) = 1 Then 
		xDisable = "disabled"
	End If	%>

	<tr height="27px">
		<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">
<%		If CLng(aglngKigyoKbn) = 3 Then %>
			請求個別企業
<%		Else %>
			請求個別仕入先
<%		End If %>
		</font></td>
		<td nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="3">
			<select name="selPopSyukeiKigyo" style="WIDTH: 350px"
			 onchange="csChgSecondListValue(frmPopKakunin.selPopSyukeiTenpo, frmPopKakunin.selPopSyukeiKigyo.selectedIndex,
	 				<%=agstrJyouiTenpo%>, true, true, valPattern, txtPattern, cntPattern);" <%=xDisable%>>
<%				Call csMakeList(apstrSyukeiKigyoTbl,0,1,agstrJyouiKigyo,true,apSyukeiKigyoCnt)	%>
			</select>
<!--add sta Rev 10.11.2　検索ﾎﾞﾀﾝを追加-->
			<input type="text" name="txtSrchKigyo" value size="10" maxlength="8" <%=xDisable%>>
			<input type="button" value="検索" name="btnSrchKigyo" id="btnSrchKigyo" style="HEIGHT:20px;WIDTH:50px"
			 onclick="if (afChkSearchSyukeiCode(frmPopKakunin.txtSrchKigyo,8,3)) 
			 {csChgSecondListValue(frmPopKakunin.selPopSyukeiTenpo, frmPopKakunin.selPopSyukeiKigyo.selectedIndex,
			 				<%=agstrJyouiTenpo%>, true, true, valPattern, txtPattern, cntPattern)};" <%=xDisable%>>
<!--add end Rev 10.11.2-->
		</td>
	</tr>
	<tr>
		<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">
<%		If CLng(aglngKigyoKbn) = 3 Then %>
			請求個別店舗
<%		Else %>
			請求個別営業所
<%		End If %>
		</font></td>
		<td nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="3">
			<select name="selPopSyukeiTenpo" style="WIDTH: 350px" <%=xDisable%>>
<%					Call csMakeList(apstrSyukeiTenpoTbl, 1, 2, agstrJyouiTenpo, true, apSyukeiTenpoCnt) %>
			</select>
<!--add sta Rev 10.11.2　検索ﾎﾞﾀﾝを追加-->
			<input type="text" name="txtSrchTenpo" value size="10" maxlength="8" <%=xDisable%>>
			<input type="button" value="検索" name="btnSrchTenpo" id="btnSrchTenpo" style="HEIGHT:20px;WIDTH:50px"
			 onclick="afChkSearchSyukeiCode(frmPopKakunin.txtSrchTenpo,4,4)" <%=xDisable%>>
<!--add end Rev 10.11.2-->
		</td>
	</tr>	
<!-- add-end 2006/01/19 by Abe -->
	</tr><br>
<!-- add-sta 2006/01/18 by Abe -->
<%	' 仕入先からの企業設定でなければ
	If CLng(agintPopPhase) <> 2 Then %>
<!-- add-end 2006/01/18 by Abe -->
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
			agstrPostNo	= Request("hidShinYubinNo")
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
			agstrSyamei	= Request("hidShinShamei")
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
<!-- add-sta 2006/01/18 by Abe -->
<%	End If %>
<!-- add-end 2006/01/18 by Abe -->

	<table border="1" cellspacing="0" cellpadding="0" align="center" height="27px" width="700px">
	<br><tr>
		<td bgcolor="<%= GD_TABLE_TITLE %>" height="22px" colspan="5" align="center"><font color="white">課金情報</font></td></tr>
	<tr>
		<td width="50%" bgcolor="<%= GD_TABLE_TITLE %>" height="22px" align="center"><font color="white">現</font></td>
		<td width="5%">
			<input type="button" value="<<" name="btnIkou" style="HEIGHT:22px;WIDTH:100%" onclick="parent.fraPopMeisai.ajIkou();if(<%=aglngKigyoKbn%>!=3){ajDisable(0);ajDisable(1);}"></td>
				<td width="45%" bgcolor="<%= GD_TABLE_TITLE %>" colspan="3" height="22px" align="center">
			<font color="white">新</font></td></tr>
	
	
	<tr height="27px">			
		<td>
		<table border="1" cellspacing="0" cellpadding="0" height="27px" width="100%">
		<tr height="27px">
			<td colspan="" width="43%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">&nbsp;</font></td>
			<td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">&nbsp;</td>
		</tr>
		<%if aglngKigyoKbn="3" then%>		
		<%else%>
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">課金区分</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<select size="1" name="selGenKaKbn" style="HEIGHT:22px;WIDTH:120px"  onchange='ajDisable(0);'>
			<%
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
'2009/04/21:ADD-end by katahira	
%>									
			</select></td>
		</tr>			
		<%	End If %>			
	
		</table>		
		</td>

		<td width="" colspan="4">
				
				
		<table border="1" cellspacing="0" cellpadding="0" height="27px" width="100%">
		<tr height="27px">
			<td width="43%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">課金開始日</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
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
		<%if aglngKigyoKbn="3" then%>		
		<%else%>
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">課金区分</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			<select size="1" name="selNewKaKbn" style="HEIGHT:22px;WIDTH:120px" onchange='ajDisable(1);'>
			<%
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
'2009/04/21:ADD-end by katahira	
%>							
			</select></td>
		</tr>					
		<%	End If %>		
		
		</table>

		</td>

		</td>
		</td></tr>		

	<tr><td bgcolor="<%= GD_TABLE_TITLE %>" height="22px" colspan="5" align="center"><font color="white">受注管理システム</font>
		</td></tr>	
	
	<tr><td>
	
	
	<table border="1" cellspacing="0" cellpadding="0" height="100%" width="100%" frame="void">

	<%if aglngKigyoKbn="3" then%>		
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">課金金額</font></td>
				<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtGKakinKin" value="<%= FormatNumber(aglngGKakinKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGKakinKin','課金金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
				<input type="hidden" name="hidchkTNm1" value="txtGKakinKin"></font></td>
				<input type="hidden" name="hidchkNm1" value="現課金金額"></font></td>
				<input type="hidden" name="hidKin1" value="0"></td>
	<%else%>		

		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">固定金額</font></td>
				<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input type="text" name="txtGKoteiKin" <%=apstrSelected(1,1) %> value="<%= FormatNumber(aglngGKoteiKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGKoteiKin','固定金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
				<input type="hidden" name="hidchkTNm1" value="txtGKoteiKin"></font></td>
				<input type="hidden" name="hidchkNm1" value="現固定金額"></font></td>
				<input type="hidden" name="hidKin1" value="0"></td>
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">料率</font></td>
				<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtGRyoritu" <%=apstrSelected(1,2) %> value="<%= FormatNumber(aglngGRyoritu,2) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGRyoritu','料率','5');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="5">％</td></tr>
				<input type="hidden" name="hidGRyoritu" value="0"></td>
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">請求下限額</font></td>
				<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtGSeiKagenKin" value="<%= FormatNumber(aglngGSeiKagenKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGSeiKagenKin','請求下限額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
				<input type="hidden" name="hidchkTNm7" value="txtGSeiKagenKin"></font></td>
				<input type="hidden" name="hidchkNm7" value="現請求下限額"></font></td>
				<input type="hidden" name="hidKin7" value="0"></td>				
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
	<%if aglngKigyoKbn="3" then%>		
		<td colspan="4">
	<%else%>
		<td colspan="4">
	<%end if%>
		<table border="1" cellspacing="0" cellpadding="0" height="100%" width="100%" onfocus="this.select();" frame="void">

	</TD>
	<%if aglngKigyoKbn="3" then%>		
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">課金金額</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtNKakinKin" value="<%= FormatNumber(aglngNKakinKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNKakinKin','課金金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
				<input type="hidden" name="hidchkTNm2" value="txtNKakinKin"></font></td>
				<input type="hidden" name="hidchkNm2" value="新課金金額"></font></td>
				<input type="hidden" name="hidKin2" value="0"></td>
	<%else%>		

		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">固定金額</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtNKoteiKin" <%=apstrSelected(1,1) %> value="<%= FormatNumber(aglngNKoteiKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNKoteiKin','固定金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
				<input type="hidden" name="hidchkTNm4" value="txtNKoteiKin"></font></td>
				<input type="hidden" name="hidchkNm4" value="新固定金額"></font></td>
				<input type="hidden" name="hidKin4" value="0"></td>
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">料率</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtNRyoritu" <%=apstrSelected(1,2) %> value="<%= FormatNumber(aglngNRyoritu,2) %>" onfocus="this.select();" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="5">％</td></tr>
				<input type="hidden" name="hidNRyoritu" value="0"></td>
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">請求下限額</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtNSeiKagenKin" value="<%= FormatNumber(aglngNSeiKagenKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNSeiKagenKin','請求下限額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
				<input type="hidden" name="hidchkTNm8" value="txtNSeiKagenKin"></font></td>
				<input type="hidden" name="hidchkNm8" value="新請求下限額"></font></td>
				<input type="hidden" name="hidKin8" value="0"></td>				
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
	</table></td></tr>
	<%if aglngKigyoKbn="3" then%>		
	<%else%>
		<%if agintPopPhase="2" then%>		
			<input type="hidden" name="txtGShosuTanka" value="0">
			<input type="hidden" name="hidGShosuTanka" value="0">
			<input type="hidden" name="txtGShoKagenKin" value="0">
			<input type="hidden" name="hidchkTNm9" value="txtGShoKagenKin">
			<input type="hidden" name="hidchkNm9" value="現商品下限金額">
			<input type="hidden" name="hidKin9" value="0">
			<input type="hidden" name="txtGShoJogenKin" value="0">			
			<input type="hidden" name="hidchkTNm10" value="txtGShoJogenKin">
			<input type="hidden" name="hidchkNm10" value="現商品上限金額">
			<input type="hidden" name="hidKin10" value="0">
			<%'▼Rev 9.12.3	add▼%>
			<input type="hidden" name="hidGShoKoteiKin" value="0">
			<input type="hidden" name="hidNShoKoteiKin" value="0">
			<%'▲by Seike	end▲%>
			
						
			<input type="hidden" name="txtNShosuTanka" value="0">
			<input type="hidden" name="hidNShosuTanka" value="0">
			<input type="hidden" name="txtNShoKagenKin" value="0">
			<input type="hidden" name="hidchkTNm11" value="txtNShoKagenKin">
			<input type="hidden" name="hidchkNm11" value="新商品下限金額">
			<input type="hidden" name="hidKin11" value="0">	
			<input type="hidden" name="txtNShoJogenKin" value="0">
			<input type="hidden" name="hidchkTNm12" value="txtNShoJogenKin">
			<input type="hidden" name="hidchkNm12" value="新商品上限金額">
			<input type="hidden" name="hidKin12" value="0">			
			
		
		<%else%>	
		<tr><td bgcolor="<%= GD_TABLE_TITLE %>" height="22px" colspan="5" align="center"><font color="white">食の安心情報</font>
		</td></tr>	
		
	<tr height="27px">			
		<td>
		<table border="1" cellspacing="0" cellpadding="0" height="27px" width="100%">
		
		<%'▼Rev 9.12.3	add▼%>
		<%if agintPopPhase="1" then%>
		<tr>
		    <td colspan="" width="43%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">新料金体系</font></td>
		    <td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
		        <input type="checkbox" name="chkGShoNewRyokin" value="1" <%If agblnGShoNewRyokin Then Response.Write("checked")%> onchange='afDisabledJishaKanren(this.checked, 0);'>
		    </td>
		</tr>
		<tr><td colspan="" width="43%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">食の安心情報基本料金</font></td>
		<td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			<input name="txtGShoKoteiKin" <%=apstrSelected(1,5) %> value="<%= FormatNumber(aglngGShoKoteiKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGShoKoteiKin','固定金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
			<input type="hidden" name="hidGShoKoteiKin" value="0">
		</td>
		<%end if%>
		<%'▲by Seike	end▲%>
		
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">商品数課金単価</font></td>
				<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtGShosuTanka" <%=apstrSelected(1,5) %> value="<%= FormatNumber(aglngGShosuTanka,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGShosuTanka','商品数課金単価','5');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="5"></td></tr>
				<input type="hidden" name="hidGShosuTanka" value="0"></td>		
		
		
	
		<tr><td colspan="" width="43%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">下限金額</font></td>
		<td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
		<input name="txtGShoKagenKin" value="<%= FormatNumber(aglngGShoKagenKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGShoKagenKin','下限金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
		<input type="hidden" name="hidchkTNm9" value="txtGShoKagenKin"></font>
		<input type="hidden" name="hidchkNm9" value="現商品下限金額"></font>
		<input type="hidden" name="hidKin9" value="0">	
			
			
		</td>
		<tr><td colspan="" width="43%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">上限金額</font></td>
		<td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
		<input name="txtGShoJogenKin"  value="<%= FormatNumber(aglngGShoJogenKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGShoJogenKin','上限金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
		<input type="hidden" name="hidchkTNm10" value="txtGShoJogenKin"></font>
		<input type="hidden" name="hidchkNm10" value="現商品上限金額"></font>
		<input type="hidden" name="hidKin10" value="0">
			
		</td>
		
		<tr>
		    <td colspan="" width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">自社管理食材数固定金額</font></td>
		    <td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
		        <input name="txtGShoJishaRiyoryo" value="<%= FormatNumber(aglngGShoJishaRiyoryo,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGShoJishaRiyoryo','自社管理食材数固定金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11">
		        <input type="hidden" name="hidGShoJishaRiyoryo" value="0">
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
		        <input name="txtGShoKanrenRiyoryo" value="<%= FormatNumber(aglngGShoKanrenRiyoryo,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtGShoKanrenRiyoryo','関連付け商品数固定金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11">
		        <input type="hidden" name="hidGShoKanrenRiyoryo" value="0">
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
		
		</table>		
		</td>

		<td width="" colspan="4">
				
				
		<table border="1" cellspacing="0" cellpadding="0" height="27px" width="100%">
		<%'▼Rev 9.12.3	add▼%>
		<%if agintPopPhase="1" then%>
		<tr>
		    <td colspan="" width="43%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">新料金体系</font></td>
		    <td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
		        <input type="checkbox" name="chkNShoNewRyokin" value="1" <%If agblnNShoNewRyokin Then Response.Write("checked")%> onchange='afDisabledJishaKanren(this.checked, 1);'>
		    </td>
		</tr>
		<tr><td colspan="" width="43%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">食の安心情報基本料金</font></td>
		<td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			<input name="txtNShoKoteiKin" <%=apstrSelected(1,5) %> value="<%= FormatNumber(aglngNShoKoteiKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNShoKoteiKin','固定金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
			<input type="hidden" name="hidNShoKoteiKin" value="0">
		</td>
		<%end if%>
		<%'▲by Seike	end▲%>
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">商品数課金単価</font></td>
				<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtNShosuTanka" <%=apstrSelected(1,5) %> value="<%= FormatNumber(aglngNShosuTanka,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNShosuTanka','商品数課金単価','5');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="5"></td></tr>
				<input type="hidden" name="hidNShosuTanka" value="0"></td>
	
		<tr><td colspan="" width="43%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">下限金額</font></td>
		<td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
		<input name="txtNShoKagenKin" value="<%= FormatNumber(aglngNShoKagenKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNShoKagenKin','下限金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
		<input type="hidden" name="hidchkTNm11" value="txtNShoKagenKin"></font>
		<input type="hidden" name="hidchkNm11" value="新商品下限金額"></font>
		<input type="hidden" name="hidKin11" value="0">	
		</td>
		<tr><td colspan="" width="43%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">上限金額</font></td>
		<td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
		<input name="txtNShoJogenKin"  value="<%= FormatNumber(aglngNShoJogenKin,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNShoJogenKin','上限金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11"></td></tr>
		<input type="hidden" name="hidchkTNm12" value="txtNShoJogenKin"></font>
		<input type="hidden" name="hidchkNm12" value="新商品上限金額"></font>
		<input type="hidden" name="hidKin12" value="0">
		</td>

		<tr>
		    <td colspan="" width="48%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">自社管理食材数固定金額</font></td>
		    <td colspan="" width="" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
		        <input name="txtNShoJishaRiyoryo" value="<%= FormatNumber(aglngNShoJishaRiyoryo,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNShoJishaRiyoryo','自社管理食材数固定金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11">
		        <input type="hidden" name="hidNShoJishaRiyoryo" value="0">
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
		        <input name="txtNShoKanrenRiyoryo" value="<%= FormatNumber(aglngNShoKanrenRiyoryo,0) %>" onfocus="this.select();" onchange="afCanmaFormat('txtNShoKanrenRiyoryo','関連付け商品数固定金額','11');" style="text-align:right;HEIGHT:22px;WIDTH:120px" maxlength="11">
		        <input type="hidden" name="hidNShoKanrenRiyoryo" value="0">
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
					
		</table>

		
		</td>

		</td>
		</td></tr>	
		<%end if%>				
	<%end if%>



		
	</table>

<!-- add-sta 2006/01/18 by Abe -->
<%	' 仕入先からの企業設定以外ならば
	If CLng(agintPopPhase) <> 2 Then %>
<!-- add-end 2006/01/18 by Abe -->
	<table border="1" cellspacing="0" cellpadding="0" align="center" height="27px" width="700px">
	<br><tr>
		<td bgcolor="<%= GD_TABLE_TITLE %>" height="22px" colspan="4" align="center"><font color="white">その他情報</font></td></tr>
	<tr>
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
				<input type="hidden" name="txtTenpo<%= i%>" value="<%= agstrTenpo(i) %>">
				&nbsp;&nbsp;&nbsp;
				金額：<font id="Kingaku<%= i%>" name="divKingaku<%= i%>"><%= agstrKingaku(i) %></font>
				<input type="hidden" name="hidKingaku<%= i%>" value="<%= agstrKingaku(i) %>">
			</td></tr>
<%		next	%>
		<tr height="27px">
			<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">明細出力</font></td>
<!--chg sta Rev 10.11.2-->
			<%If apintShinseiFlg <> 1 Then	'申請情報無し%>
			<td width="35%" colspan="3" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			<%Else	'申請情報有り%>
			<td width="35%" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			<%End If%>
<!--chg end Rev 10.11.2-->
<%				select case agstrMeisaiFlg
				case "1"		%>
					<input type="radio" name="rdoMeisaiFlg" value="1" onclick="frmPopKakunin.hidMeisaiFlg.value =1;" checked>有
					<input type="radio" name="rdoMeisaiFlg" value="0" onclick="frmPopKakunin.hidMeisaiFlg.value =0;">無
					<input type="hidden" name="hidMeisaiFlg" value="1">
<%				case else		%>
					<input type="radio" name="rdoMeisaiFlg" value="1" onclick="frmPopKakunin.hidMeisaiFlg.value =1;">有
					<input type="radio" name="rdoMeisaiFlg" value="0" onclick="frmPopKakunin.hidMeisaiFlg.value =0;" checked>無
					<input type="hidden" name="hidMeisaiFlg" value="0">
<%				end select	%>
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
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="<%=xTitleColor%>">支払方法(申)</font>
			</td>
			<td width="35%" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<label><font color="<%=xFontColor%>">&nbsp;<%=apstrShinShiharai%></font></label>
				<input type="hidden" name="hidShinHikiKbn" value="<%=apintShinHikiKbn%>">
			</td>
			<%If agintPhase = 2 Then	'反映更新時は請求ﾃﾞｰﾀを申請ﾃﾞｰﾀに書き換え
				agstrJidou = Request("hidShinHikiKbn")
			  End If%>
		<%End If%>
<!--add end Rev 10.11.2-->
		</tr>
		<tr height="27px">
			<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">請求書発行区分</font></td>
			<td width="35%" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
<%				select case agstrSeikyuKbn
				case "1"		%>
					<input type="radio" name="rdoSeikyuKbn" value="1" onclick="frmPopKakunin.hidSeikyuKbn.value =1;afSyukeiKigyoDisable(true);" checked>有
					<input type="radio" name="rdoSeikyuKbn" value="0" onclick="frmPopKakunin.hidSeikyuKbn.value =0;afSyukeiKigyoDisable(false);">無
					<input type="hidden" name="hidSeikyuKbn" value="1">
<%				case else		%>
					<input type="radio" name="rdoSeikyuKbn" value="1" onclick="frmPopKakunin.hidSeikyuKbn.value =1;afSyukeiKigyoDisable(true);">有
					<input type="radio" name="rdoSeikyuKbn" value="0" onclick="frmPopKakunin.hidSeikyuKbn.value =0;afSyukeiKigyoDisable(false);" checked>無
					<input type="hidden" name="hidSeikyuKbn" value="0">
<%				end select	%>
				&nbsp;&nbsp;
				<label>入金予定日：</label>
				<select name="selNyukinYoteiBi" style="width:50px; text-align:right;">
<%	For i = 0 To 99 %>
<%		xDisable = " " %>
<%		If i = 0 Then %>
<%			If CLng(i) = CLng(agstrNyukinYoteiBi) Then %>
<%				xDisable = " selected " %>
<%			End If %>
					<option value="<%=i%>" <%=xDisable%>></option>
<%		ElseIf i <= 28 Then %>
<%			If CLng(i) = CLng(agstrNyukinYoteiBi) Then %>
<%				xDisable = " selected " %>
<%			End If %>
					<option value="<%=i%>" <%=xDisable%>><%=i%></option>
<%		ElseIf i = 99 Then %>
<%			If CLng(i) = CLng(agstrNyukinYoteiBi) Then %>
<%				xDisable = " selected " %>
<%			End If %>
					<option value="99" <%=xDisable%>>月末</option>
<%		End If %>
<%	Next %>
				</select>日</td>
<!--del sta Rev 10.11.2-->
<!--				<label><font color="red">&nbsp;&nbsp;</font></label>&nbsp;&nbsp;&nbsp;-->
<%'		if agstrJidou = "1" then	%>
<!--				<input type="checkbox" name="chkJidouKbn" onclick="if (chkJidouKbn.checked==true){hidJidouKbn.value=1;}else{hidJidouKbn.value=0;};asKouzaDisable();" checked>自動引落
				<input type="hidden" name="hidJidouKbn" value="1">-->
<%'		else	%>
<!--				<input type="checkbox" name="chkJidouKbn" onclick="if (chkJidouKbn.checked==true){hidJidouKbn.value=1;}else{hidJidouKbn.value=0;};asKouzaDisable();">自動引落
				<input type="hidden" name="hidJidouKbn" value="0">-->
<%'		end if	%>
<!--del end Rev 10.11.2-->
<!--add sta Rev 10.11.2-->
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">支払方法</font>
			</td>
			<td width="35%" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			<%If agstrJidou = "1" Then%>
				<input type="radio" name="rdoJidouKbn" value="0"
				 onclick="frmPopKakunin.hidJidouKbn.value=0;asKouzaDisable()">振込
				<input type="radio" name="rdoJidouKbn" value="1" checked
				 onclick="frmPopKakunin.hidJidouKbn.value=1;asKouzaDisable()">自動引落
				<input type="hidden" name="hidJidouKbn" value="1">
			<%Else%>
				<input type="radio" name="rdoJidouKbn" value="0" checked
				onclick="frmPopKakunin.hidJidouKbn.value=0;asKouzaDisable()" >振込
				<input type="radio" name="rdoJidouKbn" value="1"
				 onclick="frmPopKakunin.hidJidouKbn.value=1;asKouzaDisable()">自動引落
				<input type="hidden" name="hidJidouKbn" value="0">
			<%End If%>
			</td>
		</tr>
		
		<%If apintShinseiFlg = 1 Then%>
		<tr height="27px">
			<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">&nbsp;</font>
			</td>
			<td width="35%" nowrap bgcolor="<%= GD_TABLE_FIELD %>">&nbsp;
			</td>
			<%If Cstr(apintWebHakkou) = Cstr(apintShinWeb) Then	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが同じ
				xTitleColor = "red"
				xFontColor  = "black"
			Else	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが異なる
				xTitleColor = "red"
				xFontColor  = "red"
			End If%>
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="<%=xTitleColor%>">請求書発行(申)</font>
			</td>
			<td width="35%" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<label><font color="<%=xFontColor%>">&nbsp;<%=apstrShinWebNm%></font></label>
			<input type="hidden" name="hidShinWebHakkou" value="<%=apintShinWeb%>">
			</td>
			<%If agintPhase = 2 Then	'反映更新時は請求ﾃﾞｰﾀを申請ﾃﾞｰﾀに書き換え
				apintWebHakkou = Request("hidShinWebHakkou")
			  End If%>
			</td>
		</tr>
		<%End If%>

		<tr height="27px">
			<td nowrap width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">請求処理優先順位</font>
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
			<td width="35%" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
			<%If apintWebHakkou = "1" Then%>
				<input type="radio" name="rdoWebHakkou" value="0" onclick="frmPopKakunin.hidWebHakkou.value=0;asSeikyuKakuteiDisable()">郵送
				<input type="radio" name="rdoWebHakkou" value="1" checked onclick="frmPopKakunin.hidWebHakkou.value=1;asSeikyuKakuteiDisable()">WEB発行
				<input type="hidden" name="hidWebHakkou" value="1">
			<%Else%>
				<input type="radio" name="rdoWebHakkou" value="0" checked onclick="frmPopKakunin.hidWebHakkou.value=0;asSeikyuKakuteiDisable()" >郵送
				<input type="radio" name="rdoWebHakkou" value="1" onclick="frmPopKakunin.hidWebHakkou.value=1;asSeikyuKakuteiDisable()">WEB発行
				<input type="hidden" name="hidWebHakkou" value="0">
			<%End If%>
            <input type="hidden" name="hidSeikyuHakkou_Before" value="<% =apintWebHakkou %>">
			</td>
		</tr>
		<%If apintShinseiFlg = 1 Then%>
		<tr height="27px">
		    <%If Cstr(apintWebClFixNotif) = Cstr(apintShinWebClFixNotif) Then	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが同じ
		    	xTitleColor = "red"
			    xFontColor  = "black"
		    Else	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが異なる
			    xTitleColor = "red"
			    xFontColor  = "red"
		    End If%>
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="<%=xTitleColor%>">WEB請求確定(申)</font>
			</td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>" >
			<%If Cstr(apintShinWebClFixNotif) = "1" Then%>
				<label><font color="<%=xFontColor%>">&nbsp;受ける</font></label>
			<%Else%>
				<label><font color="<%=xFontColor%>">&nbsp;受けない</font></label>
			<%End If%>
			<input type="hidden" name="hidShinWebClFixNotif" value="<%=apintShinWebClFixNotif%>">
			</td>
		    <%If apstrWebClFixMailadd = apstrShinWebClFixMailadd Then	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが同じ
		    	xTitleColor = "red"
		    	xFontColor  = "black"
		    Else	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが異なる
		    	xTitleColor = "red"
		    	xFontColor  = "red"
	    	End If%>
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="<%=xTitleColor%>">WEB請求ﾒｰﾙ(申)</font>
			</td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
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
				onclick="frmPopKakunin.hidWebClFixNotif.value=0;asWebSeikyuMailDisable()">受けない
				<input type="radio" name="rdoWebClFixNotif" value="1" checked
				onclick="frmPopKakunin.hidWebClFixNotif.value=1;asWebSeikyuMailDisable()">受ける
			    <input type="hidden" name="hidWebClFixNotif" value="1">
			<%Else%>
				<input type="radio" name="rdoWebClFixNotif" value="0" checked
				onclick="frmPopKakunin.hidWebClFixNotif.value=0;asWebSeikyuMailDisable()">受けない
				<input type="radio" name="rdoWebClFixNotif" value="1"
				onclick="frmPopKakunin.hidWebClFixNotif.value=1;asWebSeikyuMailDisable()">受ける
			    <input type="hidden" name="hidWebClFixNotif" value="0">
			<%End If%>
			</td>
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">WEB請求ﾒｰﾙ</font>
		    <td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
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
		<tr height="27px">
			<td nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">引落銀行</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="3">
				<select name="selHikiotoshiGinkou" style="width:290px;vertical-align:middle" onchange="asReloadShiten(0);">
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
				 onclick="if (afChkSearchSyukeiCode(frmPopKakunin.txtSrchGinkou,4,1)){asReloadShiten(0);};">
<!--add end Rev 10.11.2-->
			</td>
		</tr>

<!--add sta Rev 10.11.2-->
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
<!--add end Rev 10.11.2-->
		<tr height="27px">
			<td nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">引落銀行支店</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="3">
				<iframe src="./iframe_ginkoshiten.asp?hidGinkoCd=<%=aglngGinkouCd%>&hidShitenCd=<%=aglngGinkouShitenCd%>&hidDispMode=1" name="ifraGinkouShiten" height="25px" width="295px" scrolling="no" align="top" frameborder="0">
				</iframe>
<!--add sta Rev 10.11.2　検索ﾎﾞﾀﾝを追加-->
				<input type="text" name="txtSrchGinShiten" value size="10" style="vertical-align:top" maxlength="8">
				<input type="button" value="検索" name="btnSrchGinShiten" id="btnSrchGinShiten" style="HEIGHT:20px;WIDTH:50px;vertical-align:middle"
				 onclick="afChkSearchSyukeiCode(frmPopKakunin.txtSrchGinShiten,4,2);">
<!--add sta Rev 10.11.2-->
			</td>
			<input type="hidden" name="hidShitenCd">
		</tr>

<!--add sta Rev 10.11.2-->
		<%If apintShinseiFlg = 1 Then%>
		<tr height="27px">
			<%If Cstr(apstrShinKouzaNo) = "" Then	'口座番号が無いとき、口座情報(申)は表示しない
				xTitleColor = "red"
			ElseIf ((Cstr(aglngYokinSyubetu) = Cstr(apintShinYokinCd)) And (Cstr(aglngKouzaBangou) = Cstr(apstrShinKouzaNo)) And (Cstr(agstrKouzaMei) = Cstr(apstrShinKouzaNm))) Then	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが同じ
				xTitleColor = "red"
			Else	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが異なる
				xTitleColor = "red"
			End If%>
			<td width="15%" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="<%=xTitleColor%>">口座情報(申)</font></td>
			<td colspan="5" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<%If Cstr(apstrShinKouzaNo) = "" Then	'口座番号が無いとき、口座情報(申)は表示しない
					xFontColor  = "black"
					apstrShinYokinNm = ""
				ElseIf Cstr(aglngYokinSyubetu) = Cstr(apintShinYokinCd) Then	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが同じ
					xFontColor  = "black"
					apstrShinYokinNm = ""
				Else	'現ﾃﾞｰﾀと申請ﾃﾞｰﾀが異なる
					xFontColor  = "red"
				End If%>
				<label>預金種別：</label>
				<input type="textbox" name="txtShinYokinNmo" readonly
				 style="width:80px;border:0;color:<%=xFontColor%>;background-color:<%=GD_TABLE_FIELD%>;"
				 value="<%=apstrShinYokinNm%>">
				 <%If Cstr(apstrShinKouzaNo) = "" Then	'口座番号が無いとき、現在の預金種別を保持%>
					<input type="hidden" name="hidShinYokinCd" value="<%=aglngYokinSyubetu%>">
				 <%Else	'申請ﾃﾞｰﾀを保持%>
					<input type="hidden" name="hidShinYokinCd" value="<%=apintShinYokinCd%>">
				<%End If%>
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
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">口座情報</font></td>
			<td colspan="3" bgcolor="<%= GD_TABLE_FIELD %>">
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
				</select>&nbsp;
				<label>口座番号：</label>
				<input type="text" name="txtKouzaBangou" style="width:80px" maxlength="7" value="<%=aglngKouzaBangou%>">&nbsp;
				<label>口座名義：</label>
				<input type="text" name="txtKouzaMeigi" style="width:220px" maxlength="50" value="<%=agstrKouzaMei%>">
			</td>
		</tr>
	</table>    
<!-- add-sta 2006/01/18 by Abe -->
<%	End If %>
<!-- add-end 2006/01/18 by Abe -->
	    <table border="0" cellspacing="0" cellpadding="0" align="center" height="27px" width="700px" >		
	        <tr height="27px">
			    <td nowrap><input type="checkbox" name="chkJidouMail" value="1"><font color="red">ASPITからのお知らせを自動登録</font>
			    </td>
		    </tr>						
		</table>
	</form>
	<form name="frmShiten" action="./iframe_ginkoshiten.asp" method="post" target="ifraGinkouShiten" onsubmit="return false;">
		<input type="hidden" name="hidGinkoCd">
		<input type="hidden" name="hidShitenCd" value="<%=aglngGinkouShitenCd%>">
		<input type="hidden" name="hidDispMode" value="1">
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
'*  更新履歴　: 2009/04/21 Rev 9.4.21 メーカー請求、複合請求対応 by 片平
'*　更新履歴　: 2011/05/20 Rev 11.5.20 WEB請求通知、ASPITお知らせ自動登録の追加　by T.Yamamura
'*            : Rev 15.8.26 請求個別データの新規登録時の不具合対応 by 高木
'*            : Rev 24.12.11 V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'************************************************************************
Dim agstrTemp		'検索結果格納変数
Dim apintRecCont	'更新レコード件数
Dim apIdx			
Dim xMsg
Dim apintAspitInfoFlg

	on error resume next

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if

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

	objConn.BeginTrans

	'*** D_請求_申請 の反映済ﾌﾗｸﾞの更新 ***
	'申請情報があり、かつ反映ﾎﾞﾀﾝを押下した時のみ更新処理
	If (Request("hidShinKigyoKbn") <> "") And (Request("hidHanneiFlg") <> "") Then
		If Not(afHanneiKoushin) Then
			Call asDisplayMsg(99)
			Exit Sub
		End If
	End If
	
	'SQL文作成
	xStr = xStr & " SELECT 企業区分,設定区分,企業CD,店舗CD,業者企業CD"
	xStr = xStr & " FROM D_請求個別"
	xStr = xStr & " WHERE 企業区分=" & aglngKigyoKbn
	xStr = xStr & " AND 設定区分=" & aglngSeteiKbn
	xStr = xStr & " AND 企業CD=" & aglngKigyoCd
	if aglngSeteiKbn=1 then
		xStr = xStr & " AND 業者企業CD=" & aglngTenpoCd
	else
		xStr = xStr & " AND 店舗CD=" & aglngTenpoCd
	end if
	
	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf010")
		call asDisplayMsg(99)
		exit sub
	end if

	if objRS.EOF then
		'データ登録
		xMsg=5
		
		xStr = "INSERT INTO D_請求個別("
		xStr = xStr & "	企業区分,"
		xStr = xStr & "	企業CD,"
		xStr = xStr & "	設定区分,"
		xStr = xStr & "	郵便番号,"	'追加
		xStr = xStr & "	社名,"		'追加
		xStr = xStr & "	住所1,"		'追加
		xStr = xStr & "	住所2,"		'追加
		xStr = xStr & "	部署,"		'追加
		xStr = xStr & "	代表者名,"	'追加
		xStr = xStr & "	役職,"		'追加
		if aglngKigyoKbn=3 then
			xStr = xStr & "	店舗CD,"
			xStr = xStr & "	業者企業CD,"
			xStr = xStr & "	現課金区分,"
			xStr = xStr & "	新課金区分,"
			For apIdx=1 to 2
				xStr = xStr & Request("hidchkNm" & apIdx) & ","
			Next
		else
			xStr = xStr & "	店舗CD,"
			xStr = xStr & "	業者企業CD,"
			xStr = xStr & "	現課金区分,"
			xStr = xStr & "	新課金区分,"
			xStr = xStr & "	現料率,"
			xStr = xStr & "	新料率,"
			xStr = xStr & "	現発注行課金単価,"
			xStr = xStr & "	新発注行課金単価,"
			xStr = xStr & "	現FAX枚数課金単価,"
			xStr = xStr & "	新FAX枚数課金単価,"
			xStr = xStr & "	現商品数課金単価,"
			xStr = xStr & "	新商品数課金単価,"
			xStr = xStr & "	現商品固定金額,"
			xStr = xStr & "	新商品固定金額,"
			xStr = xStr & "	現新料金体系ﾌﾗｸﾞ,"
			xStr = xStr & "	現自社管理食材数利用料,"
			xStr = xStr & "	現自社管理食材数課金単価,"
			xStr = xStr & "	現自社管理食材数上限金額,"
			xStr = xStr & "	現関連付け商品数利用料,"
			xStr = xStr & "	現関連付け商品数課金単価,"
			xStr = xStr & "	現関連付け商品数上限金額,"
			xStr = xStr & "	新新料金体系ﾌﾗｸﾞ,"
			xStr = xStr & "	新自社管理食材数利用料,"
			xStr = xStr & "	新自社管理食材数課金単価,"
			xStr = xStr & "	新自社管理食材数上限金額,"
			xStr = xStr & "	新関連付け商品数利用料,"
			xStr = xStr & "	新関連付け商品数課金単価,"
			xStr = xStr & "	新関連付け商品数上限金額,"
			For apIdx=1 to 12	'8追加
				xStr = xStr & Request("hidchkNm" & apIdx) & ","
			Next
		end if	
		xStr = xStr & "	新課金開始日,"

		xStr = xStr & " ｼｽﾃﾑ明細項目名1,ｼｽﾃﾑ明細項目単価1"
		xStr = xStr & " ,ｼｽﾃﾑ明細項目店舗数1,ｼｽﾃﾑ明細項目金額1"
		xStr = xStr & " ,ｼｽﾃﾑ明細項目名2,ｼｽﾃﾑ明細項目単価2"
		xStr = xStr & " ,ｼｽﾃﾑ明細項目店舗数2,ｼｽﾃﾑ明細項目金額2"
		xStr = xStr & " ,ｼｽﾃﾑ明細項目名3,ｼｽﾃﾑ明細項目単価3"
		xStr = xStr & " ,ｼｽﾃﾑ明細項目店舗数3,ｼｽﾃﾑ明細項目金額3"
		xStr = xStr & " ,ｼｽﾃﾑ明細項目名4,ｼｽﾃﾑ明細項目単価4"
		xStr = xStr & " ,ｼｽﾃﾑ明細項目店舗数4,ｼｽﾃﾑ明細項目金額4"
		xStr = xStr & " ,ｼｽﾃﾑ明細項目名5,ｼｽﾃﾑ明細項目単価5"
		xStr = xStr & " ,ｼｽﾃﾑ明細項目店舗数5,ｼｽﾃﾑ明細項目金額5"
		xStr = xStr & " ,ｼｽﾃﾑ明細項目名6,ｼｽﾃﾑ明細項目単価6"
		xStr = xStr & " ,ｼｽﾃﾑ明細項目店舗数6,ｼｽﾃﾑ明細項目金額6"
		xStr = xStr & " ,ｼｽﾃﾑ明細項目名7,ｼｽﾃﾑ明細項目単価7"
		xStr = xStr & " ,ｼｽﾃﾑ明細項目店舗数7,ｼｽﾃﾑ明細項目金額7"
		xStr = xStr & " ,ｼｽﾃﾑ明細項目名8,ｼｽﾃﾑ明細項目単価8"
		xStr = xStr & " ,ｼｽﾃﾑ明細項目店舗数8,ｼｽﾃﾑ明細項目金額8"
		xStr = xStr & " ,ｼｽﾃﾑ明細項目名9,ｼｽﾃﾑ明細項目単価9"
		xStr = xStr & " ,ｼｽﾃﾑ明細項目店舗数9,ｼｽﾃﾑ明細項目金額9"
		xStr = xStr & " ,ｼｽﾃﾑ明細項目名10,ｼｽﾃﾑ明細項目単価10"
		xStr = xStr & " ,ｼｽﾃﾑ明細項目店舗数10,ｼｽﾃﾑ明細項目金額10"
		xStr = xStr & " ,ｼｽﾃﾑ明細出力ﾌﾗｸﾞ,請求書発行区分"
		xStr = xStr & " ,自動引落区分"
		xStr = xStr & " ,WEB請求確定通知,WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ,"
		xStr = xStr & " 上位企業CD, 上位店舗CD , "

		If CStr(Request("hidJidouKbn")) = "1" Then
			' 自動引落が選択されている場合のみ登録
			xStr = xStr & " 引落銀行CD, 預金種別, 口座番号, 口座名義, "
			xStr = xStr & " 引落銀行支店CD, "
		End If
		If CLng(agintPopPhase) <> 2 Then
			xStr = xStr & " 請求予定日, "
		End If

		If aglngSeteiKbn=2 Then
		'設定区分が2(企業 or 仕入先-営業所)の時
			xStr = xStr & "WEB発行,"
			xStr = xStr & "優先順位,"
		End If

		xStr = xStr & "	更新日付"
		xStr = xStr & "	)VALUES("
		xStr = xStr & aglngKigyoKbn & ","
		xStr = xStr & aglngKigyoCd & ","
		xStr = xStr & aglngSeteiKbn & ","

		xStr = xStr & "'" & Request("txtPostNo") & "',"		'追加
		xStr = xStr & "'" & Request("txtSyamei") & "',"		'追加
		xStr = xStr & "'" & Request("txtAddress1Nm") & "',"	'追加
		xStr = xStr & "'" & Request("txtAddress2Nm") & "',"	'追加
		xStr = xStr & "'" & Request("txtBusyo") & "',"		'追加
		xStr = xStr & "'" & Request("txtDaihyoNm") & "',"	'追加
		xStr = xStr & "'" & Request("txtYakusyoku") & "',"	'追加

		if aglngKigyoKbn=3 then
			xStr = xStr & aglngTenpoCd & ","
			xStr = xStr & "0,"
			xStr = xStr & "0,"
			xStr = xStr & "0,"
			For apIdx=1 to 2
				xStr = xStr & Request("hidKin" & apIdx) & ","
			Next
		else
			If aglngSeteiKbn=1 then
				xStr = xStr & "0,"
				xStr = xStr & aglngTenpoCd & ","
			else
				xStr = xStr & aglngTenpoCd & ","
				xStr = xStr & "0,"
			End if	
			if Request("selGenKaKbn") = "6" then
				xStr = xStr & "'9',"
			else
				xStr = xStr & "'" & Request("selGenKaKbn") & "',"
			end if
			if Request("selNewKaKbn") = "6" then
				xStr = xStr & "'9',"
			else
				xStr = xStr & "'" & Request("selNewKaKbn") & "',"
			end if

			xStr = xStr & cfSetZero(Request("hidGRyoritu")) & ","
			xStr = xStr & cfSetZero(Request("hidNRyoritu")) & ","
			xStr = xStr & cfSetZero(Request("hidGHatyuTanka")) & ","
			xStr = xStr & cfSetZero(Request("hidNHatyuTanka")) & ","
			xStr = xStr & cfSetZero(Request("hidGFaxTanka")) & ","
			xStr = xStr & cfSetZero(Request("hidNFaxTanka")) & ","
			xStr = xStr & cfSetZero(Request("hidGShosuTanka")) & ","
			xStr = xStr & cfSetZero(Request("hidNShosuTanka")) & ","
			xStr = xStr & cfSetZero(Request("hidGShoKoteiKin")) & ","
			xStr = xStr & cfSetZero(Request("hidNShoKoteiKin")) & ","
			If Request("chkGShoNewRyokin") = "" Then
			    xStr = xStr & "0,"
			Else
			    xStr = xStr & Request("chkGShoNewRyokin") & ","
			End If
			xStr = xStr & cfSetZero(Request("hidGShoJishaRiyoryo")) & ","
			xStr = xStr & cfSetZero(Request("hidGShoJishaKakinTanka")) & ","
			xStr = xStr & cfSetZero(Request("hidGShoJishaJogenKingaku")) & ","
			xStr = xStr & cfSetZero(Request("hidGShoKanrenRiyoryo")) & ","
			xStr = xStr & cfSetZero(Request("hidGShoKanrenKakinTanka")) & ","
			xStr = xStr & cfSetZero(Request("hidGShoKanrenJogenKingaku")) & ","
			If Request("chkNShoNewRyokin") = "" Then
			    xStr = xStr & "0,"
			Else
			    xStr = xStr & Request("chkNShoNewRyokin") & ","
			End If
			xStr = xStr & cfSetZero(Request("hidNShoJishaRiyoryo")) & ","
			xStr = xStr & cfSetZero(Request("hidNShoJishaKakinTanka")) & ","
			xStr = xStr & cfSetZero(Request("hidNShoJishaJogenKingaku")) & ","
			xStr = xStr & cfSetZero(Request("hidNShoKanrenRiyoryo")) & ","
			xStr = xStr & cfSetZero(Request("hidNShoKanrenKakinTanka")) & ","
			xStr = xStr & cfSetZero(Request("hidNShoKanrenJogenKingaku")) & ","

			For apIdx=1 to 12
				select case apIdx
				case 3,6,10,12
					if Request("hidKin" & apIdx)="" or isnull(Request("hidKin" & apIdx)) or Request("hidKin" & apIdx)=0 then	
						xStr = xStr & "999999999,"
					else
						xStr = xStr & Request("hidKin" & apIdx) & ","
					end if
				case else
					xStr = xStr & Request("hidKin" & apIdx) & ","
				end select
			Next
		End if
		if Request("txtNewKakinF") = "" or isnull(Request("txtNewKakinF")) or Request("txtNewKakinF") = "/0/0"then
			xStr = xStr & "'9999/99/99',"
		else
			xStr = xStr & "'" & Format(Request("txtNewKakinF"),"yyyy/mm/dd") & "',"
		end if

		for aglngCnt=1 to 10
			xStr = xStr & "'" & Request("selSystem" & aglngCnt) & "',"	'追加
			if isnull(Request("txtTanka" & aglngCnt)) or Request("txtTanka" & aglngCnt)="" then
				xStr = xStr & Request("txtTanka" & aglngCnt) & "0,"			'追加
			else
				xStr = xStr & Request("txtTanka" & aglngCnt) & ","			'追加
			end if
			if isnull(Request("txtTenpo" & aglngCnt)) or Request("txtTenpo" & aglngCnt)="" then
				xStr = xStr & Request("txtTenpo" & aglngCnt) & "0,"			'追加
			else
				xStr = xStr & Request("txtTenpo" & aglngCnt) & ","			'追加
			end if
			if isnull(Request("hidKingaku" & aglngCnt)) or Request("hidKingaku" & aglngCnt)="" then
				xStr = xStr & Request("hidKingaku" & aglngCnt) & "0,"		'追加
			else
				xStr = xStr & Request("hidKingaku" & aglngCnt) & ","		'追加
			end if
		next

		If IsNull(Request("hidMeisaiFlg")) Or Request("hidMeisaiFlg") = "" Then
			' 表示されていないのですべて無に設定
			xStr = xStr & " 0, 0, 0, "
		Else
			xStr = xStr & Request("hidMeisaiFlg") & ","		'追加
			xStr = xStr & Request("hidSeikyuKbn") & ","		'追加
			xStr = xStr & Request("hidJidouKbn") & ","		'追加
		End If
        if Request("hidWebHakkou") = 1 then
 		    xStr = xStr & Request("hidWebClFixNotif") & ","
        else        
		    xStr = xStr & " 0,"
		end if
        if Request("hidWebClFixNotif") = 1 then
		    xStr = xStr & "'" & Request("txtWebClFixMailadd") & "',"
        else        
		    xStr = xStr & "'',"
		end if

		' 上位企業が未選択もしくは、請求書発行区分が非表示状態か発行有りの場合は上位企業の設定は無し
		If Request("selPopSyukeiKigyo") = "NOSELECT" Or Request("selPopSyukeiKigyo") = "" Or _
		  (IsNull(Request("hidSeikyuKbn")) Or Request("hidSeikyuKbn") = "" Or CLng(Request("hidSeikyuKbn")) = 1) Then
			xStr = xStr & " 0, "
		Else
			xStr = xStr & Request("selPopSyukeiKigyo") & ", "
		End If
		
		' 上位店舗が未選択もしくは、請求書発行区分が非表示状態か発行有りの場合は上位店舗の設定は無し
		If Request("selPopSyukeiTenpo") = "NOSELECT" Or Request("selPopSyukeiTenpo") = "" Or _
		  (IsNull(Request("hidSeikyuKbn")) Or Request("hidSeikyuKbn") = "" Or CLng(Request("hidSeikyuKbn")) = 1) Then
			xStr = xStr & " 0, "
		Else
			xStr = xStr & Request("selPopSyukeiTenpo") & ", "
		End If

		If CStr(Request("hidJidouKbn")) = "1" Then
			' 自動引落が選択されている場合のみ登録
			If CStr(Request("selHikiotoshiGinkou")) <> "0" And Request("selHikiotoshiGinkou") <> "" Then
				xStr = xStr & Request("selHikiotoshiGinkou") & ", "
				xStr = xStr & Request("selYokinSyubetu") & ", "
				xStr = xStr & " '" & Request("txtKouzaBangou") & "', "
				xStr = xStr & " '" & Request("txtKouzaMeigi") & "', "
			Else
				xStr = xStr & " null, null, null, null, "
			End If

			If CStr(Request("hidShitenCd")) <> "0" And Request("hidShitenCd") <> "" Then
				xStr = xStr & Request("hidShitenCd") & ", "
			Else
				xStr = xStr & " null ,"
			End If
		End If

		If CLng(agintPopPhase) <> 2 Then
			xStr = xStr & Request("selNyukinYoteiBi") & ", "
		End If

		If aglngSeteiKbn=2 Then
		'設定区分が2(企業 or 仕入先-営業所)の時
			xStr = xStr & Request("hidWebHakkou") & ","		'WEB発行
			xStr = xStr & Request("rdoSeikyuJuni") & ","	'優先順位
		End If
			xStr = xStr & "'" & cfSetDatetime() & "')"
	Else		
		'データ更新
		xMsg=6
		
		xStr = "UPDATE D_請求個別 SET "
		xStr = xStr & "郵便番号 = '" & Request("txtPostNo") & "',"	'追加
		xStr = xStr & "社名 = '" & Request("txtSyamei") & "',"		'追加
		xStr = xStr & "住所1 = '" & Request("txtAddress1Nm") & "',"	'追加
		xStr = xStr & "住所2 = '" & Request("txtAddress2Nm") & "',"	'追加
		xStr = xStr & "部署 = '" & Request("txtBusyo") & "',"		'追加
		xStr = xStr & "代表者名 = '" & Request("txtDaihyoNm") & "',"	'追加
		xStr = xStr & "役職 = '" & Request("txtYakusyoku") & "',"	'追加

		if aglngKigyoKbn=3 then
			For apIdx=1 to 2
				xStr = xStr & Request("hidchkNm" & apIdx) & "=" & Request("hidKin" & apIdx) & ","
			Next
			xStr = xStr & "現課金区分 = '0',"
			xStr = xStr & "新課金区分 = '0',"
		else
			For apIdx=2 to 12
				select case apIdx
				case 4
				case 3,6,10,12
				    If Not ((Request("chkGShoNewRyokin") = 1 And apIdx = 10) Or (Request("chkNShoNewRyokin") = 1 And apIdx = 12)) Then
					    '上限金額が非活性時、更新対象から外す
					    if Request("hidKin" & apIdx)="" or isnull(Request("hidKin" & apIdx)) or Request("hidKin" & apIdx)=0 then	
						    xStr = xStr & Request("hidchkNm" & apIdx) & "=999999999,"
					    else
						    xStr = xStr & Request("hidchkNm" & apIdx) & "=" & Request("hidKin" & apIdx) & ","
					    end if
				    End If
				case else
				    If Not ((Request("chkGShoNewRyokin") = 1 And apIdx = 9) Or (Request("chkNShoNewRyokin") = 1 And apIdx = 11)) Then
					    '下限金額が非活性時、更新対象から外す
					    xStr = xStr & Request("hidchkNm" & apIdx) & "=" & Request("hidKin" & apIdx) & ","
				    End If
				end select
			Next
			
			if Request("selGenKaKbn") = "6" then
				xStr = xStr & "現課金区分 = '9',"
			else
				xStr = xStr & "現課金区分 = '" & Request("selGenKaKbn") & "',"
			end if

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

			select case  Request("selGenKaKbn")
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
				xStr = xStr & "現商品固定金額 = " & Request("hidGShoKoteiKin") & ","
				If Request("chkGShoNewRyokin") Then
				    xStr = xStr & "現自社管理食材数利用料 = " & Request("hidGShoJishaRiyoryo") & ","
				    xStr = xStr & "現自社管理食材数課金単価 = " & Request("hidGShoJishaKakinTanka") & ","
				    xStr = xStr & "現自社管理食材数上限金額 = " & Request("hidGShoJishaJogenKingaku") & ","
				    xStr = xStr & "現関連付け商品数利用料 = " & Request("hidGShoKanrenRiyoryo") & ","
				    xStr = xStr & "現関連付け商品数課金単価 = " & Request("hidGShoKanrenKakinTanka") & ","
				    xStr = xStr & "現関連付け商品数上限金額 = " & Request("hidGShoKanrenJogenKingaku") & ","
				Else
				    xStr = xStr & "現商品数課金単価 = " & Request("hidGShosuTanka") & ","
				End If
			case else'複合
				xStr = xStr & Request("hidchkNm1") & "=" & Request("hidKin1") & ","
				if Request("hidGRyoritu") = "" then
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
				if Request("hidGShoKoteiKin") = "" then
					xStr = xStr & "現商品固定金額 = 0,"	
				else
					xStr = xStr & "現商品固定金額 = " & Request("hidGShoKoteiKin") & ","
				end if
				If Request("chkGShoNewRyokin") Then
				    xStr = xStr & "現自社管理食材数利用料 = " & Request("hidGShoJishaRiyoryo") & ","
				    xStr = xStr & "現自社管理食材数課金単価 = " & Request("hidGShoJishaKakinTanka") & ","
				    xStr = xStr & "現自社管理食材数上限金額 = " & Request("hidGShoJishaJogenKingaku") & ","
				    xStr = xStr & "現関連付け商品数利用料 = " & Request("hidGShoKanrenRiyoryo") & ","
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

			if Request("selNewKaKbn") = "6" then
				xStr = xStr & "新課金区分 = '9',"
			else
				xStr = xStr & "新課金区分 = '" & Request("selNewKaKbn") & "',"
			end if

			select case  Request("selNewKaKbn")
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
				xStr = xStr & "新商品固定金額 = " & Request("hidNShoKoteiKin") & ","
				If Request("chkNShoNewRyokin") Then
				    xStr = xStr & "新自社管理食材数利用料 = " & Request("hidNShoJishaRiyoryo") & ","
				    xStr = xStr & "新自社管理食材数課金単価 = " & Request("hidNShoJishaKakinTanka") & ","
				    xStr = xStr & "新自社管理食材数上限金額 = " & Request("hidNShoJishaJogenKingaku") & ","
				    xStr = xStr & "新関連付け商品数利用料 = " & Request("hidNShoKanrenRiyoryo") & ","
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
				if Request("hidNShoKoteiKin") = "" then
					xStr = xStr & "新商品固定金額 = 0,"	
				else
					xStr = xStr & "新商品固定金額 = " & Request("hidNShoKoteiKin") & ","
				end if
				If Request("chkNShoNewRyokin") Then
				    xStr = xStr & "新自社管理食材数利用料 = " & Request("hidNShoJishaRiyoryo") & ","
				    xStr = xStr & "新自社管理食材数課金単価 = " & Request("hidNShoJishaKakinTanka") & ","
				    xStr = xStr & "新自社管理食材数上限金額 = " & Request("hidNShoJishaJogenKingaku") & ","
				    xStr = xStr & "新関連付け商品数利用料 = " & Request("hidNShoKanrenRiyoryo") & ","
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

		for aglngCnt=1 to 10
			xStr = xStr & "ｼｽﾃﾑ明細項目名" & aglngCnt & " = '" & Request("selSystem" & aglngCnt) & "',"	'追加
			if isnull(Request("txtTanka" & aglngCnt)) or Request("txtTanka" & aglngCnt)="" then
				xStr = xStr & "ｼｽﾃﾑ明細項目単価" & aglngCnt & " = 0,"	'追加
			else
				xStr = xStr & "ｼｽﾃﾑ明細項目単価" & aglngCnt & " = " & Request("txtTanka" & aglngCnt) & ","	'追加
			end if
			if isnull(Request("txtTenpo" & aglngCnt)) or Request("txtTenpo" & aglngCnt)="" then
				xStr = xStr & "ｼｽﾃﾑ明細項目店舗数" & aglngCnt & " = 0,"	'追加
			else
				xStr = xStr & "ｼｽﾃﾑ明細項目店舗数" & aglngCnt & " = " & Request("txtTenpo" & aglngCnt) & ","	'追加
			end if
			if isnull(Request("hidKingaku" & aglngCnt)) or Request("hidKingaku" & aglngCnt)="" then
				xStr = xStr & "ｼｽﾃﾑ明細項目金額" & aglngCnt & " = 0,"	'追加
			else
				xStr = xStr & "ｼｽﾃﾑ明細項目金額" & aglngCnt & " = " & Request("hidKingaku" & aglngCnt) & ","	'追加
			end if
		next

		If CLng(agintPopPhase) <> 2 Then
			If IsNull(Request("hidMeisaiFlg")) Or Request("hidMeisaiFlg") = "" Then
				xStr = xStr & "ｼｽﾃﾑ明細出力ﾌﾗｸﾞ = 0, "
				xStr = xStr & "請求書発行区分 = 0, "
				xStr = xStr & "自動引落区分 = 0, "
			Else
				xStr = xStr & "ｼｽﾃﾑ明細出力ﾌﾗｸﾞ = " & Request("hidMeisaiFlg") & ","	'追加
				xStr = xStr & "請求書発行区分 = " & Request("hidSeikyuKbn") & ","	'追加
				xStr = xStr & "自動引落区分 = " & Request("hidJidouKbn") & ","		'追加
			End If
		End If
        if Request("hidWebHakkou") = 1 then
 		    xStr = xStr & " WEB請求確定通知 = " & Request("rdoWebClFixNotif") & ","
        else        
		    xStr = xStr & " WEB請求確定通知 = 0,"
		end if
        if Request("hidWebClFixNotif") = 1 then
		    xStr = xStr & " WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ = '" & Request("txtWebClFixMailadd") & "',"
        else        
		    xStr = xStr & " WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ = '',"
		end if
		
		' 上位企業が未選択もしくは、請求書発行区分が非表示状態か発行有りの場合は上位企業の設定は無し
		If Request("selPopSyukeiKigyo") = "NOSELECT" Or Request("selPopSyukeiKigyo") = "" Or _
		  (IsNull(Request("hidSeikyuKbn")) Or Request("hidSeikyuKbn") = "" Or CLng(Request("hidSeikyuKbn")) = 1) Then
			xStr = xStr & " 上位企業CD = 0, "
		Else
			xStr = xStr & " 上位企業CD = " & Request("selPopSyukeiKigyo") & ", "
		End If

		' 上位店舗が未選択もしくは、請求書発行区分が非表示状態か発行有りの場合は上位店舗の設定は無し
		If Request("selPopSyukeiTenpo") = "NOSELECT" Or Request("selPopSyukeiTenpo") = "" Or _
		  (IsNull(Request("hidSeikyuKbn")) Or Request("hidSeikyuKbn") = "" Or CLng(Request("hidSeikyuKbn")) = 1) Then
			xStr = xStr & " 上位店舗CD = 0, "
		Else
			xStr = xStr & " 上位店舗CD = " & Request("selPopSyukeiTenpo") & ", "
		End If

		If CStr(Request("hidJidouKbn")) = "1" Then
			' 自動引落が選択されている場合のみ更新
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
		Else
			'自動引落区分が選択されていない(振込み)時は銀行CDなどを0 , ''にｾｯﾄ
			xStr = xStr & " 引落銀行CD = 0, "
			xStr = xStr & " 引落銀行支店CD = 0,"
			xStr = xStr & " 預金種別 = 0, "
			xStr = xStr & " 口座番号 = '', "
			xStr = xStr & " 口座名義 = '', "
		End If
		If CLng(agintPopPhase) <> 2 Then
			xStr = xStr & " 請求予定日 = " & Request("selNyukinYoteiBi") & ", "
		End If

		If aglngSeteiKbn=2 Then
		'設定区分が2(企業 or 仕入先-営業所)の時
			xStr = xStr & "WEB発行 = " & Request("hidWebHakkou") & ","
			xStr = xStr & "優先順位 = " & Request("rdoSeikyuJuni") & ","
		End If
		xStr = xStr & "更新日付 = '" & cfSetDatetime() & "'"
		xStr = xStr & " WHERE 企業区分=" & aglngKigyoKbn
		xStr = xStr & " AND 設定区分=" & aglngSeteiKbn
		xStr = xStr & " AND 企業CD=" & aglngKigyoCd
		if aglngSeteiKbn=1 then
			xStr = xStr & " AND 業者企業CD=" & aglngTenpoCd
		else
			xStr = xStr & " AND 店舗CD=" & aglngTenpoCd
		end if
		
	end if
	        
	objConn.EXECUTE xStr,apintRecCont

	objRS.Close

	'ﾒｯｾｰｼﾞ表示
	if err<>0 then
		'ﾛｰﾙﾊﾞｯｸ
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf010")
		objConn.RollbackTrans	
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
	else
		'ｺﾐｯﾄ
		objConn.CommitTrans
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
        aglngUserTotalCnt = 0
		if xMsg = 5 then
            '請求書モジュール追加の対象ﾕｰｻﾞﾃﾞｰﾀ取得(新規登録時)
            If Not afGetUserData(aglngKigyoKbn,P_CON_MEISAI_POPUP_KOBETU,True) Then
	            Exit Sub
            End If
            select case apintAspitInfoFlg
            case 0
		        call asDisplayMsg(xMsg)
		    case 1
		        call asDisplayMsg(9)
		    case 2
		        call asDisplayMsg(8)
		    end select
		else
            '請求書モジュール追加の対象ﾕｰｻﾞﾃﾞｰﾀ取得(更新時は、"郵送"→"WEB"に変更時のみ)
            If ( Request("hidSeikyuHakkou_Before") = "0" ) AND Request("rdoWebHakkou") = "1" Then
                If Not afGetUserData(aglngKigyoKbn,P_CON_MEISAI_POPUP_KOBETU,True) Then
	                Exit Sub
                End If
            End If
            select case apintAspitInfoFlg
            case 0
		        call asDisplayMsg(xMsg)
		    case 1
		        call asDisplayMsg(11)
		    case 2
		        call asDisplayMsg(10)
		    end select
		end if						
	end if
	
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
			Call asDisplayMsg(99)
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
		Call asDisplayMsg(99)
		Exit Function
	Else
		Call csInsLog(1,xStr,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	End If
	
	
	'■■ 申請ﾃﾞｰﾀを画面上にｾｯﾄ ■■
	agstrJidou			= Request("hidShinHikiKbn")		'支払い方法(自動引落区分)
	aglngGinkouCd		= Request("hidShinGinkouCd")	'引落銀行
	aglngGinkouShitenCd = Request("hidShinShitenCd")	'引落銀行支店
	aglngYokinSyubetu	= Request("hidShinYokinCd")		'預金種別
	aglngKouzaBangou	= Request("hidShinKouzaNo")		'口座番号
	agstrKouzaMei		= Request("hidShinKouzaNm")		'口座名
	agstrPostNo			= Request("hidShinYubinNo")		'郵便番号
	agstrSyamei			= Request("hidShinShamei")		'請求書名(社名)
	agstrAddress1Nm		= Request("hidShinJusho1")		'住所1
	agstrAddress2Nm		= Request("hidShinJusho2")		'住所2
	agstrBusyo			= Request("hidShinBusho")		'部署
	agstrDaihyoNm		= Request("hidShinDaihyo")		'代表者名
	agstrYakusyoku		= Request("hidShinYakushoku")	'役職
	
	'申請ﾌﾗｸﾞのｾｯﾄ	
	apintShinseiFlg = 0
	apintShinseiTenpoFlg = 0	

	afHanneiKoushin = True

End Function
%>

<%
Sub asSakujyoHTML()
'************************************************************************
'*  関数名　　: Sub asSakujyoHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/01/07 Ver 001 版数を001とする  by Motono
'************************************************************************
Dim agstrTemp		'検索結果格納変数
Dim apintRecCont	'更新レコード件数
Dim apIdx			
Dim xMsg

	on error resume next

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if

	objConn.BeginTrans
	
	'SQL文作成
	xStr = xStr & " SELECT 企業区分,設定区分,企業CD,店舗CD,業者企業CD"
	xStr = xStr & " FROM D_請求個別"
	xStr = xStr & " WHERE 企業区分=" & aglngKigyoKbn
	xStr = xStr & " AND 設定区分=" & aglngSeteiKbn
	xStr = xStr & " AND 企業CD=" & aglngKigyoCd
	if aglngSeteiKbn=1 then
		xStr = xStr & " AND 業者企業CD=" & aglngTenpoCd
	else
		xStr = xStr & " AND 店舗CD=" & aglngTenpoCd
	end if
	
	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf010")
		call asDisplayMsg(99)
		exit sub
	end if

	if objRS.EOF then
		xMsg=1
	Else		
		'データ削除
		xMsg=7
		
		xStr = "DELETE FROM D_請求個別"
		xStr = xStr & " WHERE 企業区分=" & aglngKigyoKbn
		xStr = xStr & " AND 設定区分=" & aglngSeteiKbn
		xStr = xStr & " AND 企業CD=" & aglngKigyoCd
		if aglngSeteiKbn=1 then
			xStr = xStr & " AND 業者企業CD=" & aglngTenpoCd
		else
			xStr = xStr & " AND 店舗CD=" & aglngTenpoCd
		end if
		
	end if

	objConn.EXECUTE xStr,apintRecCont

	objRS.Close

	'ﾒｯｾｰｼﾞ表示
	if err<>0 then
		'ﾛｰﾙﾊﾞｯｸ
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf010")
		objConn.RollbackTrans	
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
	else
		'ｺﾐｯﾄ
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf010")
		objConn.CommitTrans
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(xMsg)
	end if
	
	call cfCloseDatabase
End sub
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
		apstrMsg = xTable1 & "コード「" & aglngKigyoCd & "」は、他のユーザにより<br>	データが削除されています"
	case 6
		apstrMsg = "更新が終了しました"
	case 5
		apstrMsg = "登録が終了しました"
	case 7
		apstrMsg = "削除が終了しました"
	case 8
		apstrMsg = "登録が終了しました<br>"
		apstrMsg = apstrMsg & "お知らせテーブルへの登録は出来ませんでした"
	case 9
		apstrMsg = "登録が終了しました <br>"
		apstrMsg = apstrMsg & "ユーザが存在しないため、お知らせ登録処理は行われませんでした"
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
		<tr align="center" height="180px">
			<td NOWRAP align="center">
				<center>
					<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
        <%'新規登録時の"WEB発行"登録、または更新前が"郵送"で更新後が"WEB発行"に切り替わった際に、請求モジュール追加の表を出力する'%>
        <% Select Case apintMsgCd %>
        <% Case 5,6,8,9,10,11 %>
            <% If ( apintMsgCd = 5 OR Request("hidSeikyuHakkou_Before") = "0" ) AND Request("rdoWebHakkou") = "1" AND aglngUserTotalCnt > 0 Then %>
		        <tr style="vertical-align:top">
			        <td NOWRAP align="center">
                         <% Call asWriteHTML_SeikyushoModuleAddUser(aglngKigyoKbn) %>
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
Dim apinttKigyoCd	'企業CD
Dim apstrKigyoNm	'企業名称
Dim apintTenpoCd	'店舗CD
Dim apstrTenpoNm	'店舗名称
Dim apintReturnFlg	'戻り値
    
    'ASPITお知らせ自動登録用変数設定
	select case agintPopPhase 
	case 0 '企業
        apintChangemast = 4
        apinttKigyoCd = Request("txtKigyoCd") 
        apstrKigyoNm  = Request("txtKigyoNm")
        apintTenpoCd  = Request("txtTenpoCd")
        apstrTenpoNm  = Request("txtTenpoNm")
	case 1 '仕入先-営業所
        apintChangemast = 7
        apinttKigyoCd = Request("txtKigyoCd") 
        apstrKigyoNm  = Request("txtKigyoNm")
        apintTenpoCd  = Request("txtTenpoCd")
        apstrTenpoNm  = Request("txtTenpoNm")
	case 2 '仕入先-企業
        apintChangemast = 3
        apinttKigyoCd = Request("txtTenpoCd")
        apstrKigyoNm  = Request("txtTenpoNm")
        apintTenpoCd  = ""
        apstrTenpoNm  = ""
	end select

    'ASPITお知らせ自動登録        
    apintReturnFlg = aspitinfo(apintChangemast, apinttKigyoCd, apstrKigyoNm, apintTenpoCd, apstrTenpoNm, "","","","","0")
     
    if apintReturnFlg=1 then
	    afAspitinfoUpd = 1
        exit Function
    else
        if apintReturnFlg=2 then
	        afAspitinfoUpd = 2
            exit Function 
        end if       
	end if

 	afAspitinfoUpd = 0

End Function
%>