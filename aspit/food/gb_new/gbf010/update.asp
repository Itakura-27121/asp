<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : update.asp
'*  機能概要　　　: 登録画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/07/24 Ver 001 版数を001とする  by 田中
'*  更新履歴　　　: 2002/02/07 Ver 002 応援先検索時の店舗CDの受け渡しを修正  by 宮城
'*  更新履歴　　　: 2002/02/07 Ver 002 応援先・応援元を同じフォーマットに修正  by 宮城
'*  更新履歴　　　: 2005/04/08 Ver 5.4.8 FC対応。B_応援Fに項目追加の対応。応援開始、終了時間の選択時間の
'*                                       リストボックスの間隔変更。 入力時間の時間チェックの不具合に対応。
'*                                        by 後藤
'*                  2005/04/25 Ver.5.4.25 基本単価の算出に基本単価UP設定,基本単価UP設定区分を
'*                                        使用するように修正
'*										  勤怠ファイルの実労働時間が0の場合は
'*                                        エラーにするように修正        
'*                                        障害対応(No.99) 応援入力後、社員の店舗を変更して、応援データの変更、削除を
'*                                        行うとエラーになる不具合に対応。
'*                                        障害対応(No.117) 応援時間の重複チェックに不具合がある。
'*                                        日跨ぎの場合にチェックできないパターンがある。
'*                                        障害対応(No.132)。出退勤時間と応援時間の
'*                                        チェック方法を修正。 
'*                                        新店舗開始日から応援日の店舗をチェックするように修正。
'*                                        応援元店舗が勤怠Fの店舗CDと一致するかチェックするように修正 by 後藤
'*               : 2005/09/09 Rev5.9.10 勤怠入力制御機能追加対応 by 安倍
'*                : 2006/01/25 Rev 7.1.25 時間給個別UP対応 by 香山
'*　　　　　　      : 2011/09/12 Rev 11.9.12 勤怠応援先人件費対応 by 橋本
'*                  : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/cKintai.asp" -->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../gbf050/ouenjinkenhi.asp"-->
<!--#INCLUDE FILE="../gbf050/tankatime.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = WORK_STYLESHEET %>">
<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//検索ボタン使用不可解除//曜日名表示
function CommandRedrawOK()
{
    parent.fraCommand.imgKensaku.removeAttribute("disabled");
    parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
}

//曜日名表示
function afGetYoubi()
{
	if (Number(document.frmNyuryoku.hidDay.value)>Number(document.frmNyuryoku.hidShime.value)){
		document.frmNyuryoku.hidYear.value=document.frmNyuryoku.hidMonthS.value.substr(0,4);
		document.frmNyuryoku.hidMonth.value=document.frmNyuryoku.hidMonthS.value.substr(5,2);}
	else{
		document.frmNyuryoku.hidYear.value=document.frmNyuryoku.hidMonthE.value.substr(0,4);
		document.frmNyuryoku.hidMonth.value=document.frmNyuryoku.hidMonthE.value.substr(5,2);}
	
	<% csGetDayname "document.frmNyuryoku.hidYear", _
					"document.frmNyuryoku.hidMonth", _
					"document.frmNyuryoku.hidDay","Youbi" %>
	return true;
}
//登録ボタン押下時データ処理
function afTourokuChk()
{	
	//選択年月日妥当チェック
	if (afChkDate(document.frmNyuryoku.hidYear,document.frmNyuryoku.hidMonth,document.frmNyuryoku.hidDay)==false){return false};
	//社員
	if ((document.frmNyuryoku.hidSyainCd.value!="")==false){
	alert("社員が選択されていません")
	return false};

	//登録確認
	<% csAskAdd "document.frmNyuryoku.hidDay" %>
	//値を取得
	document.frmNyuryoku.hidPhase.value=0;
	document.frmNyuryoku.hidExeFlg.value=0;
	return true;
}
//更新ボタン押下時データ処理
function afKousinChk()
{	
	//if ((parent.fraList.frmSearch.hidselOuen.value==1)==true){
	<% csAskEdit "document.frmNyuryoku.selBusyoList" %>
	//}
	//else{
	//更新確認
	//<%' csAskEdit "document.frmNyuryoku.selTenpoList" %>//}
	//値を取得
	document.frmNyuryoku.hidPhase.value=0;
	document.frmNyuryoku.hidExeFlg.value=1;
	return true;
}

//削除ボタン押下時データ処理
function afSakujyoChk()
{	
	//if ((parent.fraList.frmSearch.hidselOuen.value==1)==true){
	//削除確認
	<% csAskDel "document.frmNyuryoku.selBusyoList" %>
	//}
	//else{
	//削除確認
	//<%' csAskDel "document.frmNyuryoku.selTenpoList" %>//}
	//値を取得
	document.frmNyuryoku.hidPhase.value=0;
	document.frmNyuryoku.hidExeFlg.value=2;
	return true;
}

//日付妥当チェック
function afChkDate(xYearCtlNm,xMonthCtlNm,xDayCtlNm)
{
	var xYear = xYearCtlNm.value;
	var xMonth = xMonthCtlNm.value;
	var xDay = xDayCtlNm.value;
	var xDate = new Date(xYear,xMonth-1,xDay);
	var chkMonth
		
	chkMonth = xDate.getMonth();
	if (xMonth-1 != chkMonth){
		alert("日付の設定が誤っています");
		if(parent.fraCommand.afIsEnabled(document.xDayCtlNm)){
			xDayCtlNm.focus();
		}
		return false;
	}
	return true;	
}
-->
</script>
</head>

<%
	
	'◆ 変数宣言 ◆
	Dim aglngKigyoCd			'引継企業CD
	Dim aglngMotoTenpoCd		'引継店舗CD(所属店舗)
	Dim aglngSakiTenpoCd
	Dim agintKensu				'引継表示件数
	Dim agintHyoji				'引継表示条件
	Dim aglngYear				'引継年月(年)
	Dim aglngMonth				'引継年月(月)
	
	Dim aglngSyainCd			'選択社員CD
	Dim agstrDate				'選択年月日
	
	Dim agstrKaisi				'選択開始時刻
	Dim agstrDefKaisi			'開始時間(初期値)
	Dim aglngKaisiH				'開始時刻(時)
	Dim aglngKaisiM				'開始時刻(分)
	Dim aglngKaisi				'開始時間
	
	Dim agstrSyuryo				'選択終了時刻
	Dim aglngSyuryoH			'終了時刻(時)
	Dim aglngSyuryoM			'終了時刻(分)
	Dim aglngSyuryo				'終了時間
	
	Dim agstrMonthS				'月度始め
	Dim agstrMonthE				'月度末日
	Dim agstrShimeMonthS		'月度始め
	Dim agstrShimeMonthE		'月度末日
	Dim agstrGetudo				'月度
	'2005/04/08 出勤時間追加 by goto -----s
	Dim agintShukkinJikan	   	'出勤時間
	'2005/04/08 出勤時間追加 by goto -----e
	
	
	Dim agstrOuenData()			'応援F検索結果データ
	Dim aglngOuenTotalData		'応援F検索データ総数

	Dim agstrSyainData()		'社員検索結果データ
	Dim aglngSyainTotalData		'社員検索データ総数
	
	Dim agstrTenpoData()		'店舗検索結果データ
	Dim aglngTenpoTotalData		'店舗検索データ総数
	
	Dim agstrBusyoData()		'部署検索結果データ
	Dim aglngBusyoTotalData		'部署検索データ総数
	
	Dim agstrResultFlg			'検索結果フラグ
	
	Dim agintPhase				'フェイズ【0:登録 1:更新】
	Dim agintExeFlg				'実行フラグ【0:登録 1:更新 2:削除 99:未実行】
	
	
	Const PHASE_ADD = 0			'登録フェイズ
	Const PHASE_UPD = 1			'更新フェイズ
	
	Dim agstrSyukkin			'出勤時間
	Dim agstrTaikin				'退勤時間
	
	Dim agstrShimeM				'勤怠締済月
	Dim agstrGetudoSDay			'月度初日
	Dim agstrGetudoEDay			'月度最終日 
	
	Dim agintShimeDay
	
	Dim agintSyainKbn
	
	'----02/01/11 miyagi
	Dim agintradioOuen			'応援先or応援元
	Dim agstrResultFlg_Syain	'社員検索戻り値
	Dim agMotoTenpoMei			'応援元店舗名
	Dim agSakiTenpoMei
	Dim Xsql
	'----
	
	'2005/04/08 B_応援Fに実労働時間,単価1-4時間,残業時間,人件費追加用 by goto	----s
	Dim agintJiturodo			'実労働時間	
	Dim agintTankaTimes(4)		'単価時間(1～4)	
	Dim agintZangyo				'残業時間
	Dim agintJinkenhi			'人件費
	
	'労働時間,人件費計算用の検索データ保持用
	Dim agstrKintaiKData()		'M_勤怠基本
	Dim agintKintaiKTotalData	'M_勤怠基本データ数

	Dim agstrTankaTData()		'M_単価時間設定	
	Dim agintTankaTTotalData	'M_単価時間設定データ数

	'応援入力方法の変更に伴い追加 2005/04/25 by goto ----------s
	Dim aglngSyukkin				'出勤時間
	'応援入力方法の変更に伴い追加 2005/04/25 by goto ----------e

	'配列の添字
	'M_勤怠基本データ配列
	Const COL_KINTAI_SIMENEN = 0		'締年月度
	Const COL_KINTAI_SIMEBI = 1			'締日
	Const COL_KINTAI_GETUDOF = 2		'月度フラグ
	Const COL_KINTAI_TAN1S = 3		'単価1開始時間
	Const COL_KINTAI_TAN2S = 4		'単価2開始時間
	Const COL_KINTAI_TAN3S = 5		'単価3開始時間
	Const COL_KINTAI_TAN4S = 6		'単価4開始時間
	Const COL_KINTAI_SHUKKIN = 7		'出勤時間
	Const COL_KINTAI_KYUKEI = 8			'休憩時間
	Const COL_KINTAI_SINKBN1 = 9		'深夜区分1
	Const COL_KINTAI_SINKBN2 = 10		'深夜区分2
	Const COL_KINTAI_SINKBN3 = 11		'深夜区分3
	Const COL_KINTAI_SINKBN4 = 12		'深夜区分4
	Const COL_KINTAI_HASU = 13			'金額計算端数
	Const COL_KINTAI_KIRIKAE = 14		'日付切り替え時刻
	Const COL_KINTAI_MARUKBN = 15		'人件費まるめ区分

	Const COL_KINTAI_JINKENHI = 16		'人件費適用区分

	Const COL_KINTAI_LAST = 17			'M_勤怠基本データ配列の列数

	'M_単価時間設定データ配列
	Const COL_TANKAT_GYOTAI = 0		'業態CD
	Const COL_TANKAT_TENPO = 1		'店舗CD
	Const COL_TANKAT_TEKIKBN = 2	'適用区分
	Const COL_TANKAT_TAN1S = 3		'単価1開始時間
	Const COL_TANKAT_TAN2S = 4		'単価2開始時間
	Const COL_TANKAT_TAN3S = 5		'単価3開始時間
	Const COL_TANKAT_TAN4S = 6		'単価4開始時間
	Const COL_TANKAT_TOKUF = 7		'特殊日付FROM
	Const COL_TANKAT_TOKUT = 8		'特殊日付TO
	Const COL_TANKAT_TAN1KBN = 9	'単価1UP設定区分
	Const COL_TANKAT_TAN2KBN = 10	'単価2UP設定区分
	Const COL_TANKAT_TAN3KBN = 11	'単価3UP設定区分
	Const COL_TANKAT_TAN4KBN = 12	'単価4UP設定区分
	Const COL_TANKAT_TAN1UP = 13	'単価1UP設定
	Const COL_TANKAT_TAN2UP = 14	'単価2UP設定
	Const COL_TANKAT_TAN3UP = 15	'単価3UP設定
	Const COL_TANKAT_TAN4UP = 16	'単価4UP設定
	Const COL_TANKAT_SINKBN1 = 17	'深夜区分1
	Const COL_TANKAT_SINKBN2 = 18	'深夜区分2
	Const COL_TANKAT_SINKBN3 = 19	'深夜区分3
	Const COL_TANKAT_SINKBN4 = 20	'深夜区分4
	Const COL_TANKAT_ZANKBN = 21	'残業UP設定区分
	Const COL_TANKAT_ZANUP = 22		'残業UP設定
	'2005/04/25 基本単価UP設定,基本単価UP設定区分追加 by goto ---------s
	Const COL_TANKAT_KTANKBN = 23	'基本単価UP設定区分
	Const COL_TANKAT_KTANUP  = 24	'基本単価UP設定
	Const COL_TANKAT_TOKUTEIUP = 25	'特定単価UP区分
	Const COL_TANKAT_LAST = 26		'M_単価時間設定データ配列の列数
	'2005/04/25 基本単価UP設定,基本単価UP設定区分追加 by goto ---------e

	'M_社員データ配列
	Const COL_SHAIN_NENGAPPI = 0		'年月日
	Const COL_SHAIN_SHAIN = 1			'社員CD
	Const COL_SHAIN_KIGYO = 2			'企業CD
	Const COL_SHAIN_TENPO = 3			'店舗CD
	Const COL_SHAIN_GYOTAI = 4			'業態CD
	Const COL_SHAIN_KTAN = 5			'基本単価
	Const COL_SHAIN_TAN1 = 6			'単価1
	Const COL_SHAIN_TAN2 = 7			'単価2
	Const COL_SHAIN_TAN3 = 8			'単価3
	Const COL_SHAIN_TAN4 = 9			'単価4
	Const COL_SHAIN_KKINMU = 10			'基本勤務時間
	Const COL_SHAIN_SHUKKIN = 11		'出勤時間
	Const COL_SHAIN_TAIKIN = 12			'退勤時間
	Const COL_SHAIN_KYU1S = 13			'休憩1開始時間
	Const COL_SHAIN_KYU1E = 14			'休憩1終了時間
	Const COL_SHAIN_KYU2S = 15			'休憩2開始時間
	Const COL_SHAIN_KYU2E = 16			'休憩2終了時間
	Const COL_SHAIN_KYU3S = 17			'休憩3開始時間
	Const COL_SHAIN_KYU3E = 18			'休憩3終了時間
	Const COL_SHAIN_NENGETU = 19		'年月
	Const COL_SHAIN_SHUKU = 20			'祝祭日

	'2005/04/25 新店舗開始日から応援日の店舗をチェックするように修正。 by goto --------------s
	Const COL_SHAIN_TENPONOW = 21		'応援日の所属店舗
	Const COL_SHAIN_TENPONOWNM = 22		'応援日の所属店舗名
	'2005/04/25 新店舗開始日から応援日の店舗をチェックするように修正。 by goto --------------e
	'2005/04/25 応援元店舗が勤怠Fの店舗CDと一致するかチェックするように修正 by goto ---------s
	Const COL_SHAIN_KINTAITENPO = 23	'勤怠Fの店舗CD
	'2005/04/25 応援元店舗が勤怠Fの店舗CDと一致するかチェックするように修正 by goto ---------e

	Const COL_SHAIN_UPKBN = 24			'UP適用区分
	Const COL_SHAIN_NIKKYU = 25			'日給
	Const COL_SHAIN_KYUYOKBN = 26		'給与区分
	Const COL_SHAIN_JITSUDO = 27		'UP実労働時間

	Const COL_SHAIN_LAST = 27			'M_社員データ配列の列数

	'2005/04/08 B_応援Fに実労働時間,単価1-4時間,残業時間,人件費追加用 by goto	----e
	
	'2005/04/08 FC対応 by goto ---------s
	Dim agFcOwnerKigyoCd				'FCｵｰﾅｰ企業
	'2005/04/08 FC対応 by goto ---------e
	
	Dim apZanTime(4)		'単価1～4残業時間
	Dim apSinyaTimes		'深夜時間
	Dim apSinyaZanTimes		'深夜残業時間
	Dim agIntOuenDataCnt	'B_応援Fデータ件数
	Dim agArrOuenData()		'B_応援データ
	Dim agintKintaiJiturodo	'B_勤怠Fの実労働時間
	Dim agIntUpdTenpoCd		'店舗CD(B_応援F更新用)

	'メイン
	call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/24 Ver 001 版数を001とする  by 田中
'*              2005/04/08 Ver 5.04.08 FC対応
'*                                     B_勤怠締Fに店舗CD追加対応。
'*                                     M_勤怠基本に出勤時間追加対応 by 後藤
'*              Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
Dim apstrTemp()
Dim apintTemp
Dim apstrToday
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'◆ データを変数に格納 ◆
	'引継企業CD
	'2005/04/08 FC対応 by goto ------------s 
'	aglngKigyoCd = Session("wk_ComCD")
	aglngKigyoCd = Request("hidKigyoList")
	agFcOwnerKigyoCd = Request("hidFcOwnerKigyoCd")
	'2005/04/08 FC対応 by goto ------------e


	'引継店舗CD
	aglngMotoTenpoCd = Request("hidTenpoList")
	'引継社員CD
	aglngSyainCd = Request("hidSyainCd")
	'引継件数
	agintKensu = cint(Request("selHyoujiKensuList"))
	'引継表示
	agintHyoji = cint(Request("hidHyoji"))
	'引継年月(年)
	aglngYear = Request("hidYear")
	'引継年月(月)
	aglngMonth = Request("hidMonth")
	'フェイズ	
	agintPhase = cint(Request("hidPhase"))
	'実行フラグ
	agintExeFlg = cint(Request("hidExeFlg"))
	'引継社員区分
	agintSyainKbn = Request("hidselSyain")
	
	if aglngSyainCd<>"" then
		'社員区分再取得
		xStr = "SELECT 社員区分 FROM M_社員 WHERE 企業CD=" & aglngKigyoCd & " AND 社員CD=" & aglngSyainCd
		select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,true)
		case SQL_NG
		'エラー
			'エラーログ
			call csOutputLogTxt(err.number, "asMain(update.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf010")
			call asErrorHTML(99)
			exit sub
		case SQL_SUCCESS
			if apstrTemp(0,0)="0" then
				agintSyainKbn=apstrTemp(0,0)
			else
				agintSyainKbn="1"
			end if
		end select
	end if

	agintShimeDay = Request("hidShime")
	
	'---02/01/11 miyagi
	'引継入力店舗
	agintradioOuen = request("hidselOuen")
	'---
	
	'開始時間
	agstrDefKaisi = Request("hidKaisi")
	'選択年月日を求める
	agstrDate = cfFormatDate(Request("hidYear"),Request("hidMonth"),Request("hidDay"))
	
	agstrGetudo = Request("hidGetudo")
	
	'02/02/07	miyagi
	aglngSakiTenpoCd = request("hidSaki")
	if request("hidkbn") = "0" and agintPhase = PHASE_ADD then
		aglngSakiTenpoCd = Request("hidTenpoList")
	end if
	'----------------
	
	'2005/04/08 B_勤怠締Fに店舗CD追加対応。企業の締めファイルを検索するよう変更 by goto --------s
	'FC対応でagintSyainKbn = "2"追加
'締の取得方法修正　締が小さい方を取得 2006/01/20 yamamura -s	
	select case agintSyainKbn
	case "2"
		xStr = "SELECT 締年月度,締年月度PA FROM B_勤怠締F WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD=0 "
	case "1"
		xStr = "SELECT 締年月度PA,締年月度PA FROM B_勤怠締F WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD=0 "
	case else
		xStr = "SELECT 締年月度,締年月度 FROM B_勤怠締F WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD=0 "
	end select
	
'	if agintSyainKbn="0" or agintSyainKbn="" or agintSyainKbn = "2" then
'		xStr = "SELECT 締年月度 FROM B_勤怠締F WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD=0 "
'	else
'		xStr = "SELECT 締年月度PA FROM B_勤怠締F WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD=0 "
'	end if
	'2005/04/08 B_勤怠締Fに店舗CD追加対応。企業の締めファイルを検索するよう変更 by goto --------e

	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,true)
	case SQL_NG
	'エラー
		'エラーログ
		call csOutputLogTxt(err.number, "asMain(update.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf010")
		call asErrorHTML(99)
		exit sub
	case SQL_SUCCESS
		if apstrTemp(0,0)>apstrTemp(1,0) then
			apstrTemp(0,0)=apstrTemp(1,0)
		end if
		agstrShimeM=apstrTemp(0,0)
	end select
'締の取得方法修正　締が小さい方を取得 2006/01/20 yamamura -e	
	
	if agstrShimeM="" then
		agstrShimeM="1900/01"
	end if

'' add-sta 2005/09/09 by H.Abe Rev5.9.10
	' すでに締められているならばメッセージ表示して処理を抜ける
	if agstrShimeM>=agstrGetudo then
		call asErrorHTML(17)
		exit sub
	end if
'' add-end 2005/09/09 by H.Abe Rev5.9.10

	'2005/04/08 出勤時間追加対応 by goto -----------s
	'2005/04/08 FC対応でagintSyainKbn = "2"追加 by goto
	if agintSyainKbn="0" or agintSyainKbn="" or agintSyainKbn = "2" then
		xStr = "SELECT 締日,月度ﾌﾗｸﾞ,日付切替時刻,出勤時間 FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
	else
		xStr = "SELECT 締日PA,月度ﾌﾗｸﾞPA,日付切替時刻,出勤時間 FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
	end if
	'2005/04/08 出勤時間追加対応 by goto -----------e
	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,true)
	case SQL_NG
	'エラー
		'エラーログ
		call csOutputLogTxt(err.number, "asMain(update.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf010")
		call asErrorHTML(99)
		exit sub
	case SQL_DATA_NONE,SQL_DATA_DEL
	'検索データ無し
		call asErrorHTML(2)
		exit sub
	end select

	'2005/04/08 出勤時間追加対応 by goto -----------s
	'出勤時間取得
	if apstrTemp(3,0) <> "" and apstrTemp(3,0) <> "0" then
		agintShukkinJikan = cint(apstrTemp(3,0))
	else
		agintShukkinJikan = 15
	end if
	'2005/04/08 出勤時間追加対応 by goto -----------e

	agintShimeDay=cint(apstrTemp(0,0))
	'月度初/月度末を求める
    call csGetGetudoDate(agstrShimeM,agintShimeDay,cint(apstrTemp(1,0)),agstrShimeMonthS,agstrShimeMonthE)	'月度開始日･終了日取得
	'月度初/月度末を求める
    call csGetGetudoDate(agstrGetudo,agintShimeDay,cint(apstrTemp(1,0)),agstrMonthS,agstrMonthE)	'月度開始日･終了日取得
	
'' del-sta 2005/09/09 by H.Abe Rev5.9.10
''	if agstrShimeM>=agstrGetudo then
''		call asErrorHTML(17)
''		exit sub
''	end if
'' del-sta 2005/09/09 by H.Abe Rev5.9.10

	'◆ メイン処理 ◆
	'実行フラグが「99:未実行」以外の場合
	if agintExeFlg <> 99 then
		'実行処理
		if afExecuteDone() = false then exit sub
		call asKoushinHTML
	else
		if Request("chkError")="on" and agintPhase = PHASE_ADD then
			call asErrorHTML(15)
			exit sub
		end if
		
		'◆ データを配列に格納 ◆
		'M_社員を検索し、データを配列に格納
		if afGet_SyainM() = false then exit sub
		'M_部署を検索し、データを配列に格納
		if afGet_BusyoM() = false then exit sub	
		'M_店舗を検索し、データを配列に格納
		if afGet_TenpoM() = false then exit sub
		
		'if agintradioOuen = 1 then
			'-----店舗第１階層
			call csMoveArray(agstrTenpoData,cgintFirst)							'配列セット(応援元店舗)
			'-------------店舗第２階層
			cgstrSecondValueNm	= "valSyain"									'名称リストボックスVALUE JAVA格納配列名
			cgstrSecondTextNm	= "txtSyain"									'名称リストボックスTEXT JAVA格納配列名
			cgstrSecondCountNm	= "cntSyain"									'名称リスト社員毎カウント JAVA格納配列名
			call csMoveArray(agstrSyainData,cgintSecond)						'配列セット(社員)
			call csMakeSecondArray(agstrResultFlg_Syain,aglngTenpoTotalData,0,0,1,2)	'Java配列セット
			call csResetSel
			'関数呼出
			call csChgSecondListValue()
			'if agintPhase <> PHASE_ADD then
			if asGetMotoTenpo() = false then exit sub
			'end if
		'end if
		if agintPhase = 0 then
			redim agstrOuenData(6,0)
			agstrOuenData(0,0)=0
			agstrOuenData(1,0)=agstrMonthS
			agstrOuenData(2,0)=0
			agstrOuenData(3,0)=0
			agstrOuenData(4,0)="00:00"
			agstrOuenData(5,0)="00:00"
			agstrOuenData(6,0)=""
		else
			'データベース接続
			if not(cfConnectDatabase) then
				'エラーログ
				call csOutputLogTxt(err.number, "asMain(update.asp)" , "Error", "gbf010")
				call asErrorHTML(99)	
				exit sub
			end if
			if afOuenFChk() = false then exit sub
			'データベース接続解除
			call cfCloseDatabase			
		end if
	
%>	
<script language="javascript">
<!--
    CommandRedrawOK();
//-->
</script>
<%

		'入力画面表示
		call asNyuryokuHTML	
	end if
	
end sub
%>

<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ更新後処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/28 Ver 001 版数を001とする  by 山村
'*              2005/04/08 Ver 5.04.08 FC対応 by 後藤
'************************************************************************
%>

<body onload="frmMeisai.submit();frmMeisai.action='update.asp';frmMeisai.target='fraUpdate';frmMeisai.submit();">	
<!--<body onload="parent.fraMeisai.frmMeisai.submit();">-->
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintKensu %>">			<!--表示件数-->
		<input type="hidden" name="hidHyoji" value="<% = agintHyoji %>">					<!--表示条件-->
		<input type="hidden" name="hidTenpoList" value="<% = request("hidTenpoList") %>">			<!--店舗CD(所属店舗)-->
		<input type="hidden" name="hidYear" value="<% = aglngYear %>">						<!--年月(年)-->		
		<input type="hidden" name="hidMonth" value="<% = aglngMonth %>">					<!--年月(月)-->
		<input type="hidden" name="hidGetudoFlg" value="<% = Request("hidGetudoFlg") %>">	<!--月度ﾌﾗｸﾞ-->		
		<input type="hidden" name="hidGetudo" value="<% = agstrGetudo %>">					<!--月度-->		
		<input type="hidden" name="hidselSyain" value="<%=Request("hidselSyain")%>">	
		<input type="hidden" name="hidShime" value="<% = agintShimeDay %>">			<!--締日-->		
		<input type="hidden" name="hidPhase" value="0">										<!--フェイズ(0:登録)-->
		<input type="hidden" name="hidExeFlg" value="99">									<!--実行フラグ(99：未実行)-->
		<input type="hidden" name="chkError" value="<% = Request("chkError") %>">			<!--エラーのみ表示-->
		<input type="hidden" name="hidselOuen" value=<%= request("hidselOuen") %>>
		<input type="hidden" name="hidSaki" value="<%=request("hidSaki")%>">				<!--02/02/07作成 宮城-->
		<input type="hidden" name="hidKbn" value="<% =request("hidKbn")%>">
		<% 'FC対応 2005/04/08 by goto -----------s %>
		<input type="hidden" name="hidKigyoList" value="<%=aglngKigyoCd%>">
		<input type="hidden" name="hidFcOwnerKigyoCd" value="<%=agFcOwnerKigyoCd%>">
		<% 'FC対応 2005/04/08 by goto -----------e %>
	</form>
</body>
</html>
	
<%	
End Sub
%>
<%
Sub asNyuryokuHTML()
'************************************************************************
'*  関数名　　: Sub asNyuryokuHTML() 
'*  版数　　　: 001
'*  機能概要　: 入力画面表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/24 Ver 001 版数を001とする  by 田中
'*              2005/04/08 Ver 5.04.08 分の表示間隔を指定できるように修正
'*                         FC対応 by 後藤
'************************************************************************
	
Dim apintIdx			'ループカウンタ
Dim aplngIdxT			'ループカウンタ(店舗データ)
Dim apstrOnload			'ｵﾝﾛｰﾄﾞ時ｊａｖａ
	
	'HTML文作成
	%>
	
	<%'登録の場合%>
	<%if agintPhase = PHASE_ADD then
		apstrOnload = "afGetYoubi();document.frmNyuryoku.hidDay.focus();"
	else 
		apstrOnload = "document.frmNyuryoku.selBusyoList.focus();"
	end if
	%>
<%'if agintradioOuen = 0 then%>
	<!--<body onload="<%=apstrOnload%>">	-->
<%'else%>
	<%if agintPhase = PHASE_ADD then%>
		<%if request("hidkbn") = "0" and agintradioOuen = 0 then%>
		<body onload="<%=apstrOnload%>">
		<%else%>
		<body onload="<%=apstrOnload%>
			csChgSecondListValue(frmNyuryoku.hidSyainCd,frmNyuryoku.selTenpoList.selectedIndex,null,false,false,valSyain,txtSyain,cntSyain);">
		<%end if%>
	<%else%>
		<body onload="<%=apstrOnload%>">	
	<%end if%>
<%'end if%>
	<center><%=Xsql%>
	<form action="update.asp" method="post" name="frmNyuryoku" target="fraUpdate" onsubmit="return false">
	
	<table width="760px" align="center" border="1" cellspacing="1" cellpadding="1" 
		   bordercolor		="<% = WORK_TABLE_BORDERCOLOR %>" 
		   bordercolordark	="<% = WORK_TABLE_BORDERCOLORDARK %>" 
		   bordercolorlight	="<% = WORK_TABLE_BORDERCOLORLIGHT %>">
		   
		<!--見出し部-->
		<tr height="22px">
		<%if agintPhase = PHASE_ADD then%>
			<td nowrap width="80px" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">日</font></td>
		<%else%>
			<td nowrap width="40px" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">日付</font></td>
			<td nowrap width="40px" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">曜日</font></td>
		<%end if%>
		<%'if agintradioOuen = 0 then%>
			<!--<td nowrap width="110px" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">従業員名</font></td>
			<td nowrap width="130px" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">応援先店舗名</font></td>-->
		<%'else%>
			<td nowrap width="135px" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">応援元店舗名</font></td>
			<td nowrap width="110px" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">従業員名</font></td>			
			<td nowrap width="135px" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">応援先店舗名</font></td>
		<%'end if%>
			<td nowrap width="85px" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">応援先部署名</font></td>
			<td nowrap width="90px" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color="white">開始時刻</font></td>
			<td nowrap width="90px" align="center" bgcolor="<% = WORK_TABLE_TITLE %>">
				<font color=white>終了時刻</font></td>
			<td nowrap width="35px" align="center" bgcolor="<% = WORK_TABLE_FIELD %>" rowspan=2>
		<%if agintPhase = PHASE_ADD then%>
			<input type="button" value="登録" style="HEIGHT: 22px; WIDTH: 40px"
				id="button1" name="btnTouroku" onclick="if(afTourokuChk()){frmNyuryoku.submit();}">
		
		<%'更新・削除の場合%>
		<%else%>
			<input type="button" value="更新" style="HEIGHT: 22px; WIDTH: 40px"
				id="button2" name="btnKousin" onclick="if(afKousinChk()){frmNyuryoku.submit();}"><br>
			<input type="button" value="削除" style="HEIGHT: 22px; WIDTH: 40px"
				id="button3" name="btnSakujyo" onclick="if(afSakujyoChk()){frmNyuryoku.submit();}">
		<%end if%>
				</td></tr>
		<!--明細部-->
		<tr bgcolor="<% = WORK_TABLE_FIELD %>" height="22px">
			<!--日-->
			<%'登録の場合%>
			<%if agintPhase = PHASE_ADD then%>
				<td nowrap>
					<select size="1" id="DayList" name="hidDay" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi();">
					<%
						for apintIdx = 1 to  31
							if apintIdx = DatePart("d",agstrMonthS) then	'システム日%>
								<option value="<% = apintIdx %>" selected><% = apintIdx %></option><%
							else
								%><option value="<% = apintIdx %>"><% = apintIdx %></option><%
							end if			
						next 
					%>
					</select>日&nbsp;<font id="Youbi"></font></td>
			<%'更新・削除の場合%>
			<%else%>
				<td nowrap align="right">
					<input type="hidden" name="hidDay" value="<% = cint(right(agstrOuenData(1,0),2)) %>"><% = cint(right(agstrOuenData(1,0),2)) %></td>
				<td nowrap align="center"><% = Format(agstrOuenData(1,0),"aaa") %></td>
			<%end if%>
	<%'if agintradioOuen = 0 then%>
			<!--社員名-->
			<!--<%'登録の場合%>
			<%'if agintPhase = PHASE_ADD then%>
				<td nowrap>
					<select size="1" id="SyainCdList" name="hidSyainCd" style="WIDTH:100%">
					<%
						call csMakeList(agstrSyainData,0,1,0,False,aglngSyainTotalData)
					%>
					</select>
					<input type="hidden" name="hidSyainTotalData" value="<% = aglngSyainTotalData %>"></td>
				
			<%'更新・削除の場合%>
			<%'else%>
				<td nowrap>
					<input type="hidden" name="hidSyainCd" value="<% = agstrOuenData(0,0) %>"><% = agstrOuenData(6,0) %></td>
			<%'end if%>
			
			店舗名
			<td nowrap>
				<select size="1" id="TenpoCdList" name="selTenpoList" style="WIDTH:100%">
				<%
					call csMakeList(agstrTenpoData,0,1,agstrOuenData(2,0),False,aglngTenpoTotalData)
				%>	
				</select></td>-->
	<%'else%>
	
		<!--応援元店舗名-->
			<%'登録の場合%>
			<%if agintPhase = PHASE_ADD then%>
				<%if request("hidKbn") = "0" and agintradioOuen = "0" then%>
					<td nowrap>
						<input type="hidden" name="selTenpoList" value="<% = aglngMotoTenpoCd %>"><% = agMotoTenpoMei %></td>
				<%else%>
					<td >
						<select size="1" id="TenpoCdList" name="selTenpoList" style="WIDTH:100%" 
						onchange="csChgSecondListValue(SyainCdList,TenpoCdList.selectedIndex,null,false,false,valSyain,txtSyain,cntSyain);">
						<%
							call csMakeList(agstrTenpoData,0,1,aglngMotoTenpoCd,False,aglngTenpoTotalData)
						%>	
						</select></td>
				<%end if%>	
			<%'更新・削除の場合%>
			<%else%>
				<td nowrap>
					<input type="hidden" name="selTenpoList" value="<% = aglngMotoTenpoCd %>"><% = agMotoTenpoMei %></td>
			<%end if%>
		<!--社員名-->
			<%'登録の場合%>
			<%if agintPhase = PHASE_ADD then%>
				<td nowrap>
					<select size="1" id="SyainCdList" name="hidSyainCd" style="WIDTH:100%">
					<%
						call csMakeList(agstrSyainData,1,2,0,False,aglngSyainTotalData)
					%>
					</select>
					<input type="hidden" name="hidSyainTotalData" value="<% = aglngSyainTotalData %>"></td>
				
			<%'更新・削除の場合%>
			<%else%>
				<td nowrap>
					<input type="hidden" name="hidSyainCd" value="<% = agstrOuenData(0,0) %>"><% = agstrOuenData(6,0) %></td>
			<%end if%>
		<!--応援先店舗名-->
			<%'登録の場合%>
			<%if agintPhase = PHASE_ADD then%>
				<%if request("hidKbn") = "0" and agintradioOuen = 1 then%>
					<td nowrap>
						<input type="hidden" name="selSakiTenpo" value="<% = aglngSakiTenpoCd %>"><% = agSakiTenpoMei %></td>
				<%else%>
					<td >
						<select size="1" id="SakiTenpoCdList" name="selSakiTenpo" style="WIDTH:100%">
						<%
							call csMakeList(agstrTenpoData,0,1,aglngMotoTenpoCd,False,aglngTenpoTotalData)
						%>	
						</select></td>
				<%end if%>
			<%'更新・削除の場合%>
			<%else%>
				<td nowrap>
					<input type="hidden" name="selSakiTenpo" value="<% = aglngSakiTenpoCd %>"><% = agSakiTenpoMei %></td>
			<%end if%>
	<%'end if%>
			<!--部署名-->
			<td nowrap>
				<select size="1" id="BusyoCdList" name="selBusyoList" style="WIDTH:100%">
				<%
					call csMakeList(agstrBusyoData,0,1,agstrOuenData(3,0),False,aglngBusyoTotalData)
				%>	
				</select></td>
			
			<!--開始時間-->
			<td nowrap align="center">
				<select size="1" name="selKaisiHList" style="WIDTH:40px">
				<%
					'2005/04/08 分の表示間隔を指定できるように修正 by goto ----s
					call asListBox_Time(0,agstrOuenData(4,0),1)
					'2005/04/08 分の表示間隔を指定できるように修正 by goto ----e
				%>
				</select>：
				<select size="1" name="selKaisiMList" style="WIDTH:40px">
				<%
					'2005/04/08 分の表示間隔を指定できるように修正 by goto ----s
					call asListBox_Time(1,agstrOuenData(4,0),agintShukkinJikan)
					'2005/04/08 分の表示間隔を指定できるように修正 by goto ----e
				%>
				</select>
				<input type="hidden" name="hidDefTime" value="<% = agstrOuenData(4,0) %>"></td>
			
			<!--終了時間-->
			<td nowrap align="center">
				<select size="1" name="selSyuryoHList" style="WIDTH:40px">
				<%
					'2005/04/08 分の表示間隔を指定できるように修正 by goto ----s
					call asListBox_Time(0,agstrOuenData(5,0),1)
					'2005/04/08 分の表示間隔を指定できるように修正 by goto ----e
				%>
				</select>：
				<select size="1" name="selSyuryoMList" style="WIDTH:40px">
				<%
					'2005/04/08 分の表示間隔を指定できるように修正 by goto ----s
					call asListBox_Time(1,agstrOuenData(5,0),agintShukkinJikan)
					'2005/04/08 分の表示間隔を指定できるように修正 by goto ----e
				%>
				</select></td></tr>		
	</table>
	<br>
		<!--ボタン部-->
		<%'登録の場合%>
		<input type="hidden" name="hidTenpoList" value="<% = Request("hidTenpoList") %>">			<!--店舗CD(所属店舗)-->
		<input type="hidden" name="hidYear" value="<% = aglngYear %>">			<!--年月(年)-->		
		<input type="hidden" name="hidMonth" value="<% = aglngMonth %>">		<!--年月(月)-->
	
		<input type="hidden" name="hidGetudoFlg" value="<% = Request("hidGetudoFlg") %>">	<!--月度ﾌﾗｸﾞ-->		
		<input type="hidden" name="hidGetudo" value="<% = agstrGetudo %>">					<!--月度-->
		<input type="hidden" name="hidShime" value="<% = agintShimeDay %>">			<!--締日-->		
		<input type="hidden" name="hidMonthS" value="<% = agstrMonthS %>">					<!--月度始め-->
		<input type="hidden" name="hidMonthE" value="<% = agstrMonthE %>">					<!--月度末日-->
	
		<input type="hidden" name="hidKensakuHoukou" value="<% = Request("hidKensakuHoukou") %>">		<!--検索方向-->
		<input type="hidden" name="hidRcdNumber" value="<% = Request("hidRcdNumber") %>">				<!--表示先頭位置-->
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">	<!--表示件数-->
		<input type="hidden" name="hidHyoji" value="<% = Request("hidHyoji") %>">						<!--表示-->
		<input type="hidden" name="hidPhase">															<!--フェイズ-->
		<input type="hidden" name="hidExeFlg">															<!--実行フラグ-->
		<input type="hidden" name="hidselSyain" value="<%=Request("hidselSyain")%>">	
		<input type="hidden" name="hidselOuen" value="<%= agintradioOuen %>">														
		<input type="hidden" name="chkError" value="<% = Request("chkError") %>">			<!--エラーのみ表示-->
		<input type="hidden" name="hidSaki" value="<%=request("hidSaki")%>">	<!--02/02/07作成 宮城-->
		<input type="hidden" name="hidKbn" value="<% = request("hidKbn") %>">
		<% 'FC対応 2005/04/08 by goto -----------s %>
		<input type="hidden" name="hidKigyoList" value="<%=aglngKigyoCd%>">
		<input type="hidden" name="hidFcOwnerKigyoCd" value="<%=agFcOwnerKigyoCd%>">
		<% 'FC対応 2005/04/08 by goto -----------e %>
	</form>
	</center>
</body>

</html>
	
<%	
End Sub
%>
<%
function asGetMotoTenpo()
'************************************************************************
'*  関数名　　    : Sub asGetMotoTenpo
'*  版数　　　    : 001
'*  機能概要　    : 応援元取得
'*  引数　　　    : 
'*  戻り値　　    : 
'*  備考　　　    : 
'*  更新履歴　    : 2002/01/11 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apTemp
	asGetMotoTenpo = false

	'02/02/07	登録時チェック
	'02/05/21   更新・削除時にはmeisai.aspに表示されている応援元店舗CDを使用するよう修正
	if agintPhase <> PHASE_ADD and agintPhase <> 1 then
		xstr = "select case when 新店舗開始日 <= '" & agstrDate & "' then 新店舗CD else 店舗CD end from M_社員 "
		xstr = xstr & "where 企業CD = " & aglngKigyoCd & " and 社員CD = " & aglngSyainCd 

		select case cfGetSearchData(xstr,apTemp,true)	
		case SQL_SUCCESS
			aglngMotoTenpoCd = apTemp
		case SQL_DATA_NONE
			call asErrorHTML(18)
			exit function
		case SQL_NG
			'エラーログ
			call csOutputLogTxt(err.number, "asGetMotoTenpo(update.asp):" & err.Description & "【SQL】:" & xstr, "Error", "gbf010")
			call asErrorHTML(99)
			exit function
		end select
	else
		if agintPhase = 1 then
			aglngMotoTenpoCd = request("hidMoto")
		end if
	end if
	
	
	if aglngMotoTenpoCd <> "NOSELECT" then
		xstr = "select 店舗名称 from M_店舗 "
		xstr = xstr & "where M_店舗.企業CD = " & aglngKigyoCd & " and M_店舗.店舗CD = " & aglngMotoTenpoCd 
		select case cfGetSearchData(xstr,apTemp,true)	
		case SQL_SUCCESS
			agMotoTenpoMei = apTemp
		case SQL_DATA_NONE
			call asErrorHTML(1)
			exit function
		case SQL_NG
			'エラーログ
			call csOutputLogTxt(err.number, "asGetMotoTenpo(update.asp):" & err.Description & "【SQL】:" & xstr, "Error", "gbf010")
			call asErrorHTML(99)
			exit function
		end select
	end if
	
	if aglngSakiTenpoCd <> "" then
		xstr = "select 店舗名称 from M_店舗 "
		xstr = xstr & "where M_店舗.企業CD = " & aglngKigyoCd & " and M_店舗.店舗CD = " & aglngSakiTenpoCd 
		select case cfGetSearchData(xstr,apTemp,true)	
		case SQL_SUCCESS
			agSakiTenpoMei = apTemp
		case SQL_DATA_NONE
			call asErrorHTML(1)
			exit function
		case SQL_NG
			'エラーログ
			call csOutputLogTxt(err.number, "asGetMotoTenpo(update.asp):" & err.Description & "【SQL】:" & xstr, "Error", "gbf010")
			call asErrorHTML(99)
			exit function
		end select
	end if
	
	asGetMotoTenpo = true
	
end function
%>
<%
'2005/04/08 表示間隔を指定できるように改造 by goto -----s
Sub asListBox_Time(apintSelFlg,apstrTime,apintKankaku)
'2005/04/08 表示間隔を指定できるように改造 by goto -----e
'************************************************************************
'*  関数名　　    : Sub asListBox_Time(apintSelFlg,apstrTime)
'*  版数　　　    : 001
'*  機能概要　    : リストボックス表示HTML文作成
'*  引数　　　    : apintSelFlg : リストボックス選択フラグ
'*　　　　　      : apstrTime : 時刻
'*　　　　　      : apintKankaku : 間隔指定
'*  戻り値　　    : 無し
'*  備考　　　    : 
'*  更新履歴　    : 2001/07/24 Ver 001 版数を001とする  by 田中
'*                  2005/04/08 Ver 5.04.08 表示間隔を指定できるように改造 by 後藤
'************************************************************************
Dim i					'ループカウンタ
Dim j					'ループカウンタ

	'HTML文
	if apintSelFlg = 0 then
		for i = 0 to 23						
			j = cfZeroFmt(i,2)			
			if  cstr(j)= cstr(left(apstrTime,2)) then
				%><option value="<% = j %>" selected><% = j %></option><%
			else
				%><option value="<% = j %>"><% = j %></option><%
			end if					
		next	
	else
		'2005/04/08 分の表示間隔を指定できるように改造 by goto -----s
		for i = 0 to 59 step apintKankaku			
		'2005/04/08 分の表示間隔を指定できるように改造 by goto -----e
			j = cfZeroFmt(i,2)			
			if cstr(j) = cstr(right(apstrTime,2)) then
				%><option value="<% = j %>" selected><% = j %></option><%
			else
				%><option value="<% = j %>"><% = j %></option><%
			end if					
		next	
	end if
End Sub
%>

<%
function afExecuteDone()
'************************************************************************
'*  関数名　　    : function afExecuteDone()
'*  版数　　　    : 001
'*  機能概要　    : 実行処理
'*  引数　　　    : 無し
'*  戻り値　　    : True : 成功  False : 失敗
'*  備考　　　    : 
'*  更新履歴　    : 2001/07/24 Ver 001 版数を001とする  by 田中
'*                  2005/04/08 Ver 5.4.8 B_応援Fに項目追加対応。
'*                                       登録,変更時に勤務時間、人件費等の計算を行い、
'*                                       B_応援Fに反映させる処理を追加。
'*                                       FC対応。 
'*                                       新店舗開始日から応援日の店舗をチェックするように修正。
'*                                       応援元店舗が勤怠Fの店舗CDと一致するかチェックするように修正 by 後藤
'*                : 2005/09/09 Rev5.9.10 勤怠締制御機能追加対応 by 安倍
'*　　　　　　      : 2011/09/12 Rev 11.9.12 勤怠応援先人件費対応 by 橋本
'************************************************************************
	
'◆ 変数宣言 ◆
Dim aplngTenpoCd	'選択店舗CD
Dim aplngBusyoCd	'選択部署CD
Dim apintRecCont	'更新レコード件数
Dim apstrTemp()
Dim apintTemp
Dim apstrSQL

Dim apintOuenRecCont
Dim xOuenOtherZanTime(4)		'単価時間1～4の残業時間(応援他店舗)
Dim xOuenSelfZanTime(4)			'単価時間1～4の残業時間(応援自店舗)
Dim xIdxOuen					'カウンタ
Dim xarrKinmuTime(1)			'勤務開始終了時間
Dim xArrOuenTime(7)				'応援開始終了時間、休憩開始終了時間
Dim xOtherTanka(4)				'他店舗単価金額
Dim xSelfTanka(4)				'自店舗単価金額
Dim xOuenSelfTenpoJinkenhi		'応援自店舗人件費(ループ内で使用)
Dim xOuenOtherTenpoJinkenhi		'応援他店舗人件費(ループ内で使用)
Dim xOuenSelfWorkTime(4)		'応援自店舗単価時間1～4(ループ内で使用)
Dim xOuenOtherWorkTime(4)		'応援他店舗単価時間1～4(ループ内で使用)
Dim xOuenTankaSettei()			'応援他店舗単価設定
Dim xTankaSettei()				'応援自店舗単価設定
Dim xKTanka						'基本単価
Dim xTankaT()					'単価設定(ループ内で使用)
Dim xZanGyoTanka				'残業単価
Dim xIdx						'カウンタ
Dim apOuenOtherWorkTime(4)		'応援他店舗単価時間1～4(DB更新用)
Dim apOuenSelfWorkTime(4)		'応援自店舗単価時間1～4(DB更新用)
Dim apOuenOtherTenpoJinkenhi	'応援他店舗人件費の合計(DB更新用)
Dim apOuenSelfTenpoJinkenhi		'応援自店舗人件費の合計(DB更新用)
Dim xOuenOtherJinkenhi			'応援他店舗人件費(DB更新用)
Dim xJiturodo					'実労働時間(DB更新用)
Dim xOuenOtherWorkT(4)			'応援単価時間1～4(DB更新用)
Dim xOuenZanTime				'応援残業時間(DB更新用)
Dim apOuenOtherZanTime(3)		'応援他店舗単価時間1～4残業時間(DB更新用)
Dim apOuenSelfZanTime(3)		'応援自店舗単価時間1～4残業時間(DB更新用)
Dim apOuenOtherShinyaTime		'応援他店舗深夜時間(DB更新用)
Dim apOuenSelfShinyaTime		'応援自店舗深夜時間(DB更新用)
Dim apOuenOtherShinyaZan		'応援他店舗深夜時間(DB更新用)
Dim apOuenSelfShinyaZan			'応援自店舗深夜残業時間(DB更新用)
Dim apOuenOtherGyotaiCd			'応援他店舗の業態CD
Dim xOuenJinkenhi				'応援人件費(DB更新用)

	on Error Resume next
	
	
	'◆ 戻り値セット ◆
	afExecuteDone = false
	

	'データベース接続
	if not(cfConnectDatabase) then
		'エラーログ
		call csOutputLogTxt(err.number, "afExecuteDone(update.asp)" , "Error", "gbf010")
		call asErrorHTML(99)	
		exit function
	end if
	
	'------------02/02/07  店舗CD取得部修正
	'◆ データを変数に格納 ◆
	'if agintradioOuen = 0 then
		'選択店舗CD
		aplngTenpoCd = Request("selSakiTenpo")
		'引継店舗CD
		aglngMotoTenpoCd = Request("selTenpoList")
	'else	'---02/10/11 miyagi 変更
	'	aplngTenpoCd = request("hidSaki")
	'end if
	'----------------------------------------
	
	'選択部署CD
	aplngBusyoCd = Request("selBusyoList")
	'選択開始時間・選択終了時間を求める
	call asGet_Time
	
	'2005/04/08 B_勤怠締Fに店舗CD追加対応。B_勤怠締F.店舗CD=0を追加。
	'         B_応援Fに項目追加対応。人件費計算用のデータを取るように修正 by goto --------s
	
'	if agintSyainKbn="0" or agintSyainKbn="" then
'		apstrSQL = "SELECT 締年月度,締日,月度ﾌﾗｸﾞ FROM M_勤怠基本 LEFT JOIN B_勤怠締F " & _
'		           "ON M_勤怠基本.企業CD = B_勤怠締F.企業CD WHERE M_勤怠基本.企業CD = " & aglngKigyoCd"
'	else
'		apstrSQL = "SELECT 締年月度PA,締日PA,月度ﾌﾗｸﾞPA FROM M_勤怠基本 LEFT JOIN B_勤怠締F " & _
'		           "ON M_勤怠基本.企業CD = B_勤怠締F.企業CD WHERE M_勤怠基本.企業CD = " & aglngKigyoCd"
'	end if
	'2005/04/08 FC対応でagintSyainKbn="2"追加 by goto --------s
	if agintSyainKbn="0" or agintSyainKbn="" or agintSyainKbn="2" then
	'2005/04/08 FC対応でagintSyainKbn="2追加" by goto --------e
		apstrSQL = "SELECT 締年月度,締日,月度ﾌﾗｸﾞ,単価1開始時間,単価2開始時間,単価3開始時間,単価4開始時間,出勤時間," &_
						   "休憩時間,深夜区分1,深夜区分2,深夜区分3,深夜区分4,金額計算端数,日付切替時刻,人件費まるめ区分,人件費適用区分 "&_
						   "FROM M_勤怠基本 LEFT JOIN B_勤怠締F ON M_勤怠基本.企業CD = B_勤怠締F.企業CD " & "AND B_勤怠締F.店舗CD=0 " &_
						   "WHERE M_勤怠基本.企業CD = " & aglngKigyoCd
	else
		apstrSQL = "SELECT 締年月度PA,締日PA,月度ﾌﾗｸﾞPA,単価1開始時間,単価2開始時間,単価3開始時間,単価4開始時間,出勤時間," &_
						   "休憩時間,深夜区分1,深夜区分2,深夜区分3,深夜区分4,金額計算端数,日付切替時刻,人件費まるめ区分,人件費適用区分 "&_
						   "FROM M_勤怠基本 LEFT JOIN B_勤怠締F ON M_勤怠基本.企業CD = B_勤怠締F.企業CD " & "AND B_勤怠締F.店舗CD=0 " &_
						   "WHERE M_勤怠基本.企業CD = " & aglngKigyoCd
	end if
'	select case cfMkArraySearchData(apstrSQL,apintTemp,apstrTemp,false)
	select case cfMkArraySearchData(apstrSQL,agintKintaiKTotalData,agstrKintaiKData,false)

	'2005/4/8 B_勤怠締Fに店舗CD追加対応。B_勤怠締F.店舗CD=0を追加。
	'         B_応援Fに項目追加対応。人件費計算用のデータを取るように修正 by goto --------e
	
	case SQL_NG
	'エラー
		'エラーログ
		call csOutputLogTxt(err.number, "afExecuteDone(update.asp):" & err.Description & "【SQL】:" & apstrSQL, "Error", "gbf010")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(2)
		exit function	
	case SQL_SUCCESS
		'2005/04/08 apstrTemp→agstrKintaiKData by goto ----s
		if isnull(apstrTemp(0,0)) or agstrKintaiKData(0,0)="" then
			agstrShimeM = "1900/01"
		else
			agstrShimeM = agstrKintaiKData(0,0)
		end if	
		'2005/04/08 apstrTemp→agstrKintaiK by goto ----e
	end select

	'2005/04/08 apstrTemp→agstrKintaiKData by goto ----s
	call csGetGetudoDate(agstrShimeM,agstrKintaiK(1,0),agstrKintaiK(2,0),agstrGetudoSDay,agstrGetudoEDay)
	'2005/04/08 apstrTemp→agstrKintaiK by goto ----e

	if agstrGetudoEDay >= agstrDate then
		call asErrorHTML(17)
		exit function
	end if

'' add-sta 2005/09/09 by H.Abe Rev5.9.10
	' 勤怠締制御が行われているならば実行不可として処理を抜ける
'' upd-sta 2005/09/26 by H.Abe
	If afCheckKintaiShimeSeigyo(aglngMotoTenpoCd) = False Then
''	If afCheckKintaiShimeSeigyo(aplngTenpoCd) = False Then
'' upd-end 2005/09/26 by H.Abe
		Exit Function
	End If
'' add-end 2005/09/09 by H.Abe Rev5.9.10

	'◆ エラーチェック ◆
	'◇ B_勤怠F存在 & 勤務区分チェック ◇
'	if afKintaiFChk() = false then exit function

	if agintExeFlg=0 then
		agstrDefKaisi = agstrKaisi
	end if

	'◇ B_応援F存在チェック ◇
	if afOuenFChk() = false then exit function
	
	
	'実行フラグが「2:削除」以外の場合、エラーチェック
	if agintExeFlg<>2 then
		
		'◇ 出退勤時間 & 日付切替時刻チェック ◇
		if afSyututaikin_KirikaeChk() = false then exit function
		
	
		'◇ 入力時間チェック ◇
		if afNyuryokuChk() = false then exit function	
		
	end if

	'2005/04/08 人件費計算用のデータ取得&締日チェックby goto --------s

	'M_単価時間設定ファイルからデータ取得
	if afGetTankaTime(Request("selTenpoList"),Request("selSakiTenpo")) = false then exit function

	'社員データ取得
	call afGetSyainData()

	'2005/04/25 新店舗開始日から応援日の店舗をチェックするように修正。 by goto --------------s
	'新規登録時にチェック
	if agintExeFlg = 0 then
		if clng(Request("selTenpoList")) <> clng(agstrSyainData(COL_SHAIN_TENPONOW,0)) then
			call asErrorHTML(20)
			exit function
		end if
	end if
	'2005/04/25 新店舗開始日から応援日の店舗をチェックするように修正。 by goto --------------e

	'2005/04/25 応援元店舗が勤怠Fの店舗CDと一致するかチェックするように修正 by goto ---------s
	'新規登録時にチェック
	if agintExeFlg = 0 then
		if clng(Request("selTenpoList")) <> clng(agstrSyainData(COL_SHAIN_KINTAITENPO,0)) then
			call asErrorHTML(21)
			exit function
		end if
	end if
	'2005/04/25 応援元店舗が勤怠Fの店舗CDと一致するかチェックするように修正 by goto ---------e


	'勤怠締め集計Fの締め日をチェック
	if agstrSyainData(COL_SHAIN_NENGETU,0) >= agstrGetudo then
		call asErrorHTML(17)
		exit function
	end if

	'勤務時間取得(実労働時間,単価1時間,単価2時間,単価3時間,単価4時間,残業時間),人件費取得
	'登録、変更時
	if agintExeFlg = 0 or agintExeFlg = 1 then
		if afGetJinkenhi() = false then exit function
	end if

	'2005/04/08 人件費計算用のデータ取得&締日チェック by goto --------e

	objConn.begintrans

	'M_勤怠基本の人件費適用区分＝1の場合
	If Cint(agstrKintaiKData(COL_KINTAI_JINKENHI,0)) = 1 Then

		'B_応援Fデータ取得(同日に複数応援データ存在する可能性あり)
		If Not afSelectOuenF() Then
			Exit Function
		End If
		
		For xIdxOuen = 0 To agIntOuenDataCnt
		
			'出勤時間,退勤時間取得
			xarrKinmuTime(0) = agstrSyainData(COL_SHAIN_SHUKKIN,0)
			xarrKinmuTime(1) = agstrSyainData(COL_SHAIN_TAIKIN,0)
			
			If xIdxOuen = 0 Then
				xArrOuenTime(0) = agstrKaisi
				xArrOuenTime(1) = agstrSyuryo
				agIntUpdTenpoCd = aplngTenpoCd
			Else
				xArrOuenTime(0) = agArrOuenData(0,xIdxOuen-1)
				xArrOuenTime(1) = agArrOuenData(1,xIdxOuen-1)
				aplngTenpoCd = agArrOuenData(2,xIdxOuen-1)
			End If
			xArrOuenTime(2) = ""
			xArrOuenTime(3) = ""
			xArrOuenTime(4) = ""
			xArrOuenTime(5) = ""
			xArrOuenTime(6) = ""
			xArrOuenTime(7) = ""
			
			'休憩時間を設定
			xArrOuenTime(2) = agstrSyainData(COL_SHAIN_KYU1S,0)
			xArrOuenTime(3) = agstrSyainData(COL_SHAIN_KYU1E,0)
			xArrOuenTime(4) = agstrSyainData(COL_SHAIN_KYU2S,0)
			xArrOuenTime(5) = agstrSyainData(COL_SHAIN_KYU2E,0)
			xArrOuenTime(6) = agstrSyainData(COL_SHAIN_KYU3S,0)
			xArrOuenTime(7) = agstrSyainData(COL_SHAIN_KYU3E,0)
			
			'単価時間1～4の残業時間(応援他店舗)
			xOuenOtherZanTime(0) = 0
			xOuenOtherZanTime(1) = 0
			xOuenOtherZanTime(2) = 0
			xOuenOtherZanTime(3) = 0
			
			'単価時間1～4の残業時間(応援自店舗)
			xOuenSelfZanTime(0) = 0
			xOuenSelfZanTime(1) = 0
			xOuenSelfZanTime(2) = 0
			xOuenSelfZanTime(3) = 0
		
			'深夜時間
			apSinyaTimes         = 0
			apOuenSelfShinyaTime  = 0
			apOuenOtherShinyaTime = 0
			'深夜残業時間
			apSinyaZanTimes     = 0
			apOuenSelfShinyaZan  = 0
			apOuenOtherShinyaZan = 0
			
			Erase xOuenTankaSettei
			
			If agintExeFlg = 2 And xIdxOuen = 0 And agIntOuenDataCnt = 0 Then
			Else
				Select Case afGetTankaJikan(aglngKigyoCd,aplngTenpoCd,Trim(agstrDate),agstrSyainData(COL_SHAIN_SHUKU,0),xOuenTankaSettei)
				Case SQL_NG	
					Call asErrorHTML(99)
					Exit Function
				Case SQL_DATA_NONE
					Call asErrorHTML(23)
					Exit Function
				End Select
			
				If Not afGetGyotaiCd(aplngTenpoCd,apOuenOtherGyotaiCd) Then
					Call asErrorHTML(1)
					Exit Function
				End If
				
				'単価設定配列初期化
				Erase xTankaT
				
				'M_単価時間設定,M_勤怠基本のデータ取得
				If Not afGetTankaTime(aglngMotoTenpoCd,aplngTenpoCd) Then
					Call asErrorHTML(23)
					Exit Function
				End If
				
				'M_単価時間設定,M_勤怠基本から単価時間等取得(afSetKTanka,afSetTanka利用のため)
				Call afSetTankaTime(aplngTenpoCd,apOuenOtherGyotaiCd,agstrDate,xTankaT)
			
				'単価設定
				xOtherTanka(0) = Cint(agstrSyainData(COL_SHAIN_TAN1,0))
				xOtherTanka(1) = Cint(agstrSyainData(COL_SHAIN_TAN2,0))
				xOtherTanka(2) = Cint(agstrSyainData(COL_SHAIN_TAN3,0))
				xOtherTanka(3) = Cint(agstrSyainData(COL_SHAIN_TAN4,0))
				'暫定単価(単価1～4の入力ﾁｪｯｸ用)→残業単価に変更
				xOtherTanka(4) = Cint(agstrSyainData(COL_SHAIN_TAN1,0)) +  Cint(agstrSyainData(COL_SHAIN_TAN2,0)) _
							+ Cint(agstrSyainData(COL_SHAIN_TAN3,0)) +  Cint(agstrSyainData(COL_SHAIN_TAN4,0))
				xKTanka = 0
				'基本単価計算
				Call afSetKTanka(agstrSyainData(COL_SHAIN_KTAN,0),xTankaT(COL_TANKAT_KTANKBN), _
								xTankaT(COL_TANKAT_KTANUP),xKTanka)
				'単価計算
				If xKTanka <> 0 Or xOtherTanka(4) <> 0 Then
					Call afSetTanka(xKTanka,xTankaT,agstrSyainData(COL_SHAIN_UPKBN,0), _
									xTankaT(COL_TANKAT_KTANKBN),xTankaT(COL_TANKAT_KTANUP), _
									xTankaT(COL_TANKAT_TOKUTEIUP),xOtherTanka)
					If xKTanka = 0 Then
						xOtherTanka(4) = 0
					End If
				End If
		
				If Not afGetJiturodo Then
					Call asErrorHTML(99)
					Exit Function
				End If
				
				'応援先店舗(他店舗)情報で応援分の人件費計算
				If Not afGetOuenJinkenhi(xarrKinmuTime,xArrOuenTime,xOtherTanka, xOuenTankaSettei,agstrSyainData(COL_SHAIN_KKINMU,0), _
									Cint(agstrKintaiKData(COL_KINTAI_MARUKBN,0)),Cint(agstrKintaiKData(COL_KINTAI_HASU,0)),agintKintaiJiturodo, _
									Cint(agstrSyainData(COL_SHAIN_KTAN,0)),xOuenOtherTenpoJinkenhi,xOuenOtherWorkTime,xOuenOtherZanTime) Then
					Call asErrorHTML(99)
					Exit Function
				End If
			
				'応援先店舗(他店舗)情報の合計
				If agintExeFlg = 2 And xIdxOuen = 0 Then
				Else
					'給与区分が日給でない場合は人件費計算
					If Cint(agstrSyainData(COL_SHAIN_KYUYOKBN,0)) <> 1 Then
						apOuenOtherTenpoJinkenhi = Ccur(apOuenOtherTenpoJinkenhi) + Ccur(xOuenOtherTenpoJinkenhi)
					End If
					apOuenOtherWorkTime(1) = apOuenOtherWorkTime(1) + xOuenOtherWorkTime(1)
					apOuenOtherWorkTime(2) = apOuenOtherWorkTime(2) + xOuenOtherWorkTime(2)
					apOuenOtherWorkTime(3) = apOuenOtherWorkTime(3) + xOuenOtherWorkTime(3)
					apOuenOtherWorkTime(4) = apOuenOtherWorkTime(4) + xOuenOtherWorkTime(4)
					apOuenOtherZanTime(0) = apOuenOtherZanTime(0) + xOuenOtherZanTime(0)
					apOuenOtherZanTime(1) = apOuenOtherZanTime(1) + xOuenOtherZanTime(1)
					apOuenOtherZanTime(2) = apOuenOtherZanTime(2) + xOuenOtherZanTime(2)
					apOuenOtherZanTime(3) = apOuenOtherZanTime(3) + xOuenOtherZanTime(3)
				End If

				Select Case afGetTankaJikan(aglngKigyoCd,aglngMotoTenpoCd,Trim(agstrDate),agstrSyainData(COL_SHAIN_SHUKU,0),xTankaSettei)
				Case SQL_NG	
					Call asErrorHTML(99)
					Exit Function
				Case SQL_DATA_NONE
					Call asErrorHTML(23)
					Exit Function
				End Select
		
				'M_単価時間設定,M_勤怠基本から単価時間等取得(afSetKTanka,afSetTanka利用のため)
				Call afSetTankaTime(aglngMotoTenpoCd,agstrSyainData(COL_SHAIN_GYOTAI,0),agstrDate,xTankaT)
			
				'単価設定
				xSelfTanka(0) = Cint(agstrSyainData(COL_SHAIN_TAN1,0))
				xSelfTanka(1) = Cint(agstrSyainData(COL_SHAIN_TAN2,0))
				xSelfTanka(2) = Cint(agstrSyainData(COL_SHAIN_TAN3,0))
				xSelfTanka(3) = Cint(agstrSyainData(COL_SHAIN_TAN4,0))
				'暫定単価(単価1～4の入力ﾁｪｯｸ用)→残業単価に変更
				xSelfTanka(4) = Cint(agstrSyainData(COL_SHAIN_TAN1,0)) +  Cint(agstrSyainData(COL_SHAIN_TAN2,0)) _
							+ Cint(agstrSyainData(COL_SHAIN_TAN3,0)) +  Cint(agstrSyainData(COL_SHAIN_TAN4,0))
			
				'基本単価計算
				Call afSetKTanka(agstrSyainData(COL_SHAIN_KTAN,0),xTankaT(COL_TANKAT_KTANKBN), _
								xTankaT(COL_TANKAT_KTANUP),xKTanka)
				'単価計算
				If xKTanka <> 0 Or xSelfTanka(4) <> 0Then
					Call afSetTanka(xKTanka,xTankaT,agstrSyainData(COL_SHAIN_UPKBN,0), _
									xTankaT(COL_TANKAT_KTANKBN),xTankaT(COL_TANKAT_KTANUP), _
									xTankaT(COL_TANKAT_TOKUTEIUP),xSelfTanka)
					If xKTanka = 0 Then
						xSelfTanka(4) = 0
					End If
				End If
		
				'応援元店舗(自店舗)情報で応援分の人件費計算
				If Not afGetOuenJinkenhi(xarrKinmuTime,xArrOuenTime,xSelfTanka,xTankaSettei,agstrSyainData(COL_SHAIN_KKINMU,0), _
									Cint(agstrKintaiKData(COL_KINTAI_MARUKBN,0)),Cint(agstrKintaiKData(COL_KINTAI_HASU,0)),agintKintaiJiturodo, _
									Cint(agstrSyainData(COL_SHAIN_KTAN,0)),xOuenSelfTenpoJinkenhi,xOuenSelfWorkTime,xOuenSelfZanTime) Then
						Call asErrorHTML(99)
						Exit Function
				End If
			
				'応援先店舗(自店舗)情報の合計
				If agintExeFlg = 2 And xIdxOuen = 0 Then
				Else
					'給与区分が日給でない場合は人件費計算
					If Cint(agstrSyainData(COL_SHAIN_KYUYOKBN,0)) <> 1 Then
						apOuenSelfTenpoJinkenhi = Ccur(apOuenSelfTenpoJinkenhi) + Ccur(xOuenSelfTenpoJinkenhi)
					End If
					apOuenSelfWorkTime(1) = apOuenSelfWorkTime(1) + xOuenSelfWorkTime(1)
					apOuenSelfWorkTime(2) = apOuenSelfWorkTime(2) + xOuenSelfWorkTime(2)
					apOuenSelfWorkTime(3) = apOuenSelfWorkTime(3) + xOuenSelfWorkTime(3)
					apOuenSelfWorkTime(4) = apOuenSelfWorkTime(4) + xOuenSelfWorkTime(4)
					apOuenSelfZanTime(0) = apOuenSelfZanTime(0) + xOuenSelfZanTime(0)
					apOuenSelfZanTime(1) = apOuenSelfZanTime(1) + xOuenSelfZanTime(1)
					apOuenSelfZanTime(2) = apOuenSelfZanTime(2) + xOuenSelfZanTime(2)
					apOuenSelfZanTime(3) = apOuenSelfZanTime(3) + xOuenSelfZanTime(3)
				End If

				If xIdxOuen = 0 Then
					'応援データ更新用
					xOuenOtherJinkenhi = apOuenOtherTenpoJinkenhi
					xJiturodo          = xOuenOtherWorkTime(1) + xOuenOtherWorkTime(2) + xOuenOtherWorkTime(3) + xOuenOtherWorkTime(4)
					xOuenOtherWorkT(1) = xOuenOtherWorkTime(1)
					xOuenOtherWorkT(2) = xOuenOtherWorkTime(2)
					xOuenOtherWorkT(3) = xOuenOtherWorkTime(3)
					xOuenOtherWorkT(4) = xOuenOtherWorkTime(4)
					xOuenZanTime       = xOuenOtherZanTime(0) + xOuenOtherZanTime(1) + xOuenOtherZanTime(2) + xOuenOtherZanTime(3)
					If xJiturodo < xOuenZanTime Then
						xOuenZanTime = xJiturodo
					End If
				End If
			End If
		Next		
		
		'応援他店舗残業時間
		If apOuenOtherWorkTime(1) < apOuenOtherZanTime(0) Then
			apOuenOtherZanTime(0) = apOuenOtherWorkTime(1)
		End If
		If apOuenOtherWorkTime(2) < apOuenOtherZanTime(1) Then
			apOuenOtherZanTime(1) = apOuenOtherWorkTime(2)
		End If
		If apOuenOtherWorkTime(3) < apOuenOtherZanTime(2) Then
			apOuenOtherZanTime(2) = apOuenOtherWorkTime(3)
		End If
		If apOuenOtherWorkTime(4) < apOuenOtherZanTime(3) Then
			apOuenOtherZanTime(3) = apOuenOtherWorkTime(4)
		End If
		
		'応援自店舗残業時間
		If apOuenSelfWorkTime(1) < apOuenSelfZanTime(0) Then
			apOuenSelfZanTime(0) = apOuenSelfWorkTime(1)
		End If
		If apOuenSelfWorkTime(2) < apOuenSelfZanTime(1) Then
			apOuenSelfZanTime(1) = apOuenSelfWorkTime(2)
		End If
		If apOuenSelfWorkTime(3) < apOuenSelfZanTime(2) Then
			apOuenSelfZanTime(2) = apOuenSelfWorkTime(3)
		End If
		If apOuenSelfWorkTime(4) < apOuenSelfZanTime(3) Then
			apOuenSelfZanTime(3) = apOuenSelfWorkTime(4)
		End If
		
		'勤務自店舗深夜時間
		For xIdx = 0 To 3
			If Cint(xTankaSettei(4 + xIdx,0))=1 Then
				'(深夜時間)
				apSinyaTimes = apSinyaTimes + agintTankaTimes(xIdx+1)
				'(深夜残業時間)
				apSinyaZanTimes = apSinyaZanTimes + xOuenSelfZanTime(xIdx)
			End If
		Next
		
		'応援他店舗深夜時間
		For xIdx = 0 To 3
			If Cint(xOuenTankaSettei(4 + xIdx,0))=1 Then
				'(深夜時間)
				apOuenOtherShinyaTime = apOuenOtherShinyaTime + apOuenOtherWorkTime(xIdx+1)
				'(深夜残業時間)
				apOuenOtherShinyaZan = apOuenOtherShinyaZan + apOuenOtherZanTime(xIdx)
			End If
		Next		
		
		'応援自店舗深夜時間
		For xIdx = 0 To 3
			If Cint(xTankaSettei(4 + xIdx,0))=1 Then
				'(深夜時間)
				apOuenSelfShinyaTime = apOuenSelfShinyaTime + apOuenSelfWorkTime(xIdx+1)
				'(深夜残業時間)
				apOuenSelfShinyaZan = apOuenSelfShinyaZan + apOuenSelfZanTime(xIdx)
			End If
		Next

		'B_勤怠人件費Fより勤務自店舗分のデータを取得
		If Not afSelectKintaiJinkenhiF() Then
			Exit Function
		End If
		
		If agintExeFlg <> 2 Then
			'給与区分が日給の場合は人件費=日給/B_勤怠Fの実労働時間 * 応援時間
			If Cint(agstrSyainData(COL_SHAIN_KYUYOKBN,0)) = 1 Then
				If Not afGetJiturodo Then
					Call asErrorHTML(99)
					Exit Function
				End If
				apOuenSelfTenpoJinkenhi = agintJinkenhi / agintKintaiJiturodo * (apOuenSelfWorkTime(1) + apOuenSelfWorkTime(2) + apOuenSelfWorkTime(3) + apOuenSelfWorkTime(4))
				apOuenOtherTenpoJinkenhi = agintJinkenhi / agintKintaiJiturodo * (apOuenSelfWorkTime(1) + apOuenSelfWorkTime(2) + apOuenSelfWorkTime(3) + apOuenSelfWorkTime(4))
				'丸め処理
				If Cint(agstrKintaiKData(COL_KINTAI_MARUKBN,0)) = 0 Then
					apOuenSelfTenpoJinkenhi = cfRoundNumber(Cint(agstrKintaiKData(COL_KINTAI_HASU,0)),apOuenSelfTenpoJinkenhi)
					apOuenOtherTenpoJinkenhi = cfRoundNumber(Cint(agstrKintaiKData(COL_KINTAI_HASU,0)),apOuenOtherTenpoJinkenhi)
				End If
			End If
			'B_勤怠人件費FのDELETE-INSERT
			If Not afUpDateKintaiJinkenhiF(agintJinkenhi,apOuenSelfTenpoJinkenhi,apOuenOtherTenpoJinkenhi, _
											agintTankaTimes,apOuenSelfWorkTime,apOuenOtherWorkTime, _
											apZanTime,apOuenSelfZanTime,apOuenOtherZanTime, _
											apSinyaTimes,apOuenSelfShinyaTime,apOuenOtherShinyaTime,_
											apSinyaZanTimes,apOuenSelfShinyaZan,apOuenOtherShinyaZan, _
											aglngKigyoCd,aglngSyainCd,agstrDate) Then
						
				Call asErrorHTML(99)
				Exit Function
			End If
		End If
	End if
	
	'初期化
	xOuenJinkenhi = 0
	
	'◆ 実行処理 ◆			
	'SQL文作成

	select case agintExeFlg
	case 0
		'登録
		'2005/04/08 実労働時間,単価1時間～単価4時間,残業時間,人件費追加 by goto -----s
'		xStr = "Insert Into B_応援F(企業CD,社員CD,年月日,店舗CD,部署CD,応援開始時間,応援終了時間,ﾕｰｻﾞID,更新日付) "
		xStr = "Insert Into B_応援F(企業CD,社員CD,年月日,店舗CD,部署CD,応援開始時間,応援終了時間,"
		xStr = xStr & "実労働時間,単価1時間,単価2時間,単価3時間,単価4時間,残業時間,人件費,ﾕｰｻﾞID,更新日付) "
		xStr = xStr & "Values(" & aglngKigyoCd & "," & aglngSyainCd & ",'" & agstrDate & "'," 
'		xStr = xStr & "'" & agstrSyuryo & "','" & Session("LogonID") & "','" & cfSetDatetime() & "')"
		'人件費適用区分=1の場合
		If Cint(agstrKintaiKData(COL_KINTAI_JINKENHI,0)) = 1 Then
			xStr = xStr & "" & agIntUpdTenpoCd & "," & aplngBusyoCd & ",'" & agstrKaisi & "',"
			xStr = xStr & "'" & agstrSyuryo & "'," & xJiturodo & "," & xOuenOtherWorkT(1) & ","
			xStr = xStr & xOuenOtherWorkT(2) & "," & xOuenOtherWorkT(3) & "," & xOuenOtherWorkT(4) & ","
			xStr = xStr & xOuenZanTime & ","
			'給与区分が日給の場合は人件費=日給/実労働時間
			If Cint(agstrSyainData(COL_SHAIN_KYUYOKBN,0)) = 1 Then
				xOuenJinkenhi = Ccur(agintJinkenhi) / agintKintaiJiturodo * xJiturodo
				'丸め処理
				If Cint(agstrKintaiKData(COL_KINTAI_MARUKBN,0)) = 0 Then
					xOuenJinkenhi = cfRoundNumber(Cint(agstrKintaiKData(COL_KINTAI_HASU,0)),xOuenJinkenhi)
				End If
				xStr = xStr & xOuenJinkenhi & ","
			Else
				xStr = xStr & xOuenOtherJinkenhi & ","
			End If
		Else
			xStr = xStr & "" & aplngTenpoCd & "," & aplngBusyoCd & ",'" & agstrKaisi & "',"
			xStr = xStr & "'" & agstrSyuryo & "'," & agintJiturodo & "," & agintTankaTimes(1) & ","
			xStr = xStr & agintTankaTimes(2) & "," & agintTankaTimes(3) & "," & agintTankaTimes(4) & ","
			xStr = xStr & agintZangyo & "," & agintJinkenhi & ","
		End If

		xStr = xStr & "'" & Session("LogonID") & "','" & cfSetDatetime() & "')"	
		'2005/04/08 実労働時間,単価1時間～単価4時間,残業時間,人件費追加 by goto -----e
	case 1
		'更新
		'2005/04/08 実労働時間,単価1時間～単価4時間,残業時間,人件費追加 by goto -----s
		xStr = "Update B_応援F Set "
		'人件費適用区分=1の場合
		If Cint(agstrKintaiKData(COL_KINTAI_JINKENHI,0)) = 1 Then
			xStr = xStr & "店舗CD=" & agIntUpdTenpoCd & ",部署CD=" & aplngBusyoCd & ","
			xStr = xStr & "応援開始時間='" & agstrKaisi & "',応援終了時間='" & agstrSyuryo & "',"
			xStr = xStr & "実労働時間 = " & xJiturodo & ",単価1時間=" & xOuenOtherWorkT(1) & ","
			xStr = xStr & "単価2時間 = " & xOuenOtherWorkT(2) & ",単価3時間=" & xOuenOtherWorkT(3) & ","
			xStr = xStr & "単価4時間 = " & xOuenOtherWorkT(4) & ","
			xStr = xStr & "残業時間 = " & xOuenZanTime & ","
			'給与区分が日給の場合は人件費=日給
			If Cint(agstrSyainData(COL_SHAIN_KYUYOKBN,0)) = 1 Then
				xOuenJinkenhi = Ccur(agintJinkenhi) / agintKintaiJiturodo * xJiturodo
				'丸め処理
				If Cint(agstrKintaiKData(COL_KINTAI_MARUKBN,0)) = 0 Then
					xOuenJinkenhi = cfRoundNumber(Cint(agstrKintaiKData(COL_KINTAI_HASU,0)),xOuenJinkenhi)
				End If
				xStr = xStr & "人件費=" & xOuenJinkenhi & ","
			Else
				xStr = xStr & "人件費=" & xOuenOtherJinkenhi & ","
			End If
		Else
			xStr = xStr & "店舗CD=" & aplngTenpoCd & ",部署CD=" & aplngBusyoCd & ","
			xStr = xStr & "応援開始時間='" & agstrKaisi & "',応援終了時間='" & agstrSyuryo & "',"
			xStr = xStr & "実労働時間=" & agintJiturodo & ",単価1時間=" & agintTankaTimes(1) & ","
			xStr = xStr & "単価2時間=" & agintTankaTimes(2) & ",単価3時間=" & agintTankaTimes(3) & ","
			xStr = xStr & "単価4時間=" & agintTankaTimes(4) & ",残業時間=" & agintZangyo & ","
			xStr = xStr & "人件費=" & agintJinkenhi & ","
		End If

		xStr = xStr & "ﾕｰｻﾞID='" & Session("LogonID") & "',更新日付='" & cfSetDatetime() & "' "
		xStr = xStr & "Where 企業CD=" & aglngKigyoCd & " And 社員CD=" & aglngSyainCd & " "
		xStr = xStr & "And 年月日='" & agstrDate & "' And 応援開始時間='" & agstrDefKaisi & "'"
		'2005/04/08 実労働時間,単価1時間～単価4時間,残業時間,人件費追加 by goto -----e
	case 2
		'削除
		xStr = "Delete From B_応援F "
		xStr = xStr & "Where 企業CD=" & aglngKigyoCd & " And 社員CD=" & aglngSyainCd & " "
		xStr = xStr & "And 年月日='" & agstrDate & "' And 応援開始時間='" & agstrDefKaisi & "'"
	end select

	objConn.execute xStr,apintOuenRecCont
	
	'ﾛｸﾞ出力
	if ERR.NUMBER = 0 then
		'実行成功
		call csInsLog(1,xStr,apintOuenRecCont,ERR.NUMBER,ERR.DESCRIPTION,false)
	else
		'実行失敗
		call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,false)
		'エラーログ
		call csOutputLogTxt(err.number, "afExecuteDone(update.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf010")
		
		select case agintExeFlg
		case 0
			'登録失敗
			call asErrorHTML(11)	
		case 1
			'更新失敗
			call asErrorHTML(12)
		case 2
			'削除失敗
			call asErrorHTML(13)
		end select  
		
		objconn.rollbacktrans
		
		'データベース接続解除
		call cfCloseDatabase
		exit function
	end if	
	

	'if agintExeFlg=2 then
		'xStr = "UPDATE B_勤怠F SET 更新日付 = '" & cfSetDatetime() & "'," & _
		'	   "ﾕｰｻﾞID = '" & Session("LogonID") & "' " & _
		'	   "WHERE 企業CD=" & aglngKigyoCd & " And 社員CD=" & aglngSyainCd & " " & _
		'	   "AND 年月日='" & agstrDate & "'"
		xStr = "UPDATE B_勤怠F SET "
		If Cint(agstrKintaiKData(COL_KINTAI_JINKENHI,0)) = 1 And agintExeFlg <> 2 Then
			xStr = xStr & "単価1時間 = " & agintTankaTimes(1) - apOuenSelfWorkTime(1) + apOuenOtherWorkTime(1) & ","
			xStr = xStr & "単価2時間 = " & agintTankaTimes(2) - apOuenSelfWorkTime(2) + apOuenOtherWorkTime(2) & ","
			xStr = xStr & "単価3時間 = " & agintTankaTimes(3) - apOuenSelfWorkTime(3) + apOuenOtherWorkTime(3) & ","
			xStr = xStr & "単価4時間 = " & agintTankaTimes(4) - apOuenSelfWorkTime(4) + apOuenOtherWorkTime(4) & ","
			xStr = xStr & "単価1残業時間 = " & apZanTime(1) - apOuenSelfZanTime(0) + apOuenOtherZanTime(0) & ","
			xStr = xStr & "単価2残業時間 = " & apZanTime(2) - apOuenSelfZanTime(1) + apOuenOtherZanTime(1) & ","
			xStr = xStr & "単価3残業時間 = " & apZanTime(3) - apOuenSelfZanTime(2) + apOuenOtherZanTime(2) & ","
			xStr = xStr & "単価4残業時間 = " & apZanTime(4) - apOuenSelfZanTime(3) + apOuenOtherZanTime(3) & ","
			xStr = xStr & "深夜時間 = " & apSinyaTimes - apOuenSelfShinyaTime + apOuenOtherShinyaTime & ","
			xStr = xStr & "深夜残業時間 = " & apSinyaZanTimes - apOuenSelfShinyaZan + apOuenOtherShinyaZan & ","
			'給与区分が日給の場合は人件費=日給
			If Cint(agstrSyainData(COL_SHAIN_KYUYOKBN,0)) = 1 Then
				xStr = xStr & "人件費 = " & agintJinkenhi & ","
			Else
				xStr = xStr & "人件費 = " & agintJinkenhi - apOuenSelfTenpoJinkenhi + apOuenOtherTenpoJinkenhi & ","
			End If
		ElseIf  Cint(agstrKintaiKData(COL_KINTAI_JINKENHI,0)) = 1 And agintExeFlg = 2 And agIntOuenDataCnt <> 0 Then
			xStr = xStr & "単価1時間 = " & agintTankaTimes(1) - apOuenSelfWorkTime(1) + apOuenOtherWorkTime(1) & ","
			xStr = xStr & "単価2時間 = " & agintTankaTimes(2) - apOuenSelfWorkTime(2) + apOuenOtherWorkTime(2) & ","
			xStr = xStr & "単価3時間 = " & agintTankaTimes(3) - apOuenSelfWorkTime(3) + apOuenOtherWorkTime(3) & ","
			xStr = xStr & "単価4時間 = " & agintTankaTimes(4) - apOuenSelfWorkTime(4) + apOuenOtherWorkTime(4) & ","
			xStr = xStr & "単価1残業時間 = " & apZanTime(1) - xOuenSelfZanTime(0) + xOuenOtherZanTime(0) & ","
			xStr = xStr & "単価2残業時間 = " & apZanTime(2) - xOuenSelfZanTime(1) + xOuenOtherZanTime(1) & ","
			xStr = xStr & "単価3残業時間 = " & apZanTime(3) - xOuenSelfZanTime(2) + xOuenOtherZanTime(2) & ","
			xStr = xStr & "単価4残業時間 = " & apZanTime(4) - xOuenSelfZanTime(3) + xOuenOtherZanTime(3) & ","
			xStr = xStr & "深夜時間 = " & apSinyaTimes - apOuenSelfShinyaTime + apOuenOtherShinyaTime & ","
			xStr = xStr & "深夜残業時間 = " & apSinyaZanTimes - apOuenSelfShinyaZan + apOuenOtherShinyaZan & ","
			'給与区分が日給の場合は人件費=日給
			If Cint(agstrSyainData(COL_SHAIN_KYUYOKBN,0)) = 1 Then
				xStr = xStr & "人件費 = " & agintJinkenhi & ","
			Else
				xStr = xStr & "人件費 = " & agintJinkenhi - apOuenSelfTenpoJinkenhi + apOuenOtherTenpoJinkenhi - xOuenOtherJinkenhi & ","
			End If
		ElseIf Cint(agstrKintaiKData(COL_KINTAI_JINKENHI,0)) = 1 And agintExeFlg = 2 And agIntOuenDataCnt = 0 Then
			xStr = xStr & "単価1時間 = " & agintTankaTimes(1) & ","
			xStr = xStr & "単価2時間 = " & agintTankaTimes(2) & ","
			xStr = xStr & "単価3時間 = " & agintTankaTimes(3) & ","
			xStr = xStr & "単価4時間 = " & agintTankaTimes(4) & ","
			xStr = xStr & "単価1残業時間 = " & apZanTime(1) & ","
			xStr = xStr & "単価2残業時間 = " & apZanTime(2) & ","
			xStr = xStr & "単価3残業時間 = " & apZanTime(3) & ","
			xStr = xStr & "単価4残業時間 = " & apZanTime(4) & ","
			xStr = xStr & "深夜時間 = " & apSinyaTimes & ","
			xStr = xStr & "深夜残業時間 = " & apSinyaZanTimes & ","
			xStr = xStr & "人件費 = " & agintJinkenhi & ","
		End If
		xStr = xStr & " 更新日付 = '" & cfSetDatetime() & "',"
		xStr = xStr & " ﾕｰｻﾞID = '" & Session("LogonID") & "'"
		xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
		xStr = xStr & " AND 社員CD = " & aglngSyainCd
		xStr = xStr & " AND 年月日 = '" & agstrDate & "'"

		objConn.execute xStr,apintRecCont
		if ERR.NUMBER = 0 then
			'実行成功
			call csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,false)
		else
			objconn.rollbacktrans
			'実行失敗
			call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,false)
			'エラーログ
			call csOutputLogTxt(err.number, "afExecuteDone(update.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf010")
			'更新失敗
			call asErrorHTML(16)
			exit function
		end if
		

	If agintExeFlg = 2 Then
		'応援Fには削除対象のデータしかない場合
		If agIntOuenDataCnt = 0 Then
			'B_勤怠人件費FのDELETEのみ
			xStr = "DELETE FROM B_勤怠人件費F"
			xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
			xStr = xStr & " AND 社員CD = " & aglngSyainCd
			xStr = xStr & " AND 年月日 = '" & agstrDate & "'"
			
			objConn.execute xStr,apintRecCont

			If ERR.NUMBER = 0 then
				Call csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,False)
			Else
				Call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,False)
				Call csOutputLogTxt(err.number, "afExecuteDone(update.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf010")
				Call asErrorHTML(13)
			End If
		Else
			'給与区分が日給の場合は人件費=日給/B_勤怠Fの実労働時間 * 応援時間
			If Cint(agstrSyainData(COL_SHAIN_KYUYOKBN,0)) = 1 Then
				If Not afGetJiturodo Then
					Call asErrorHTML(99)
					Exit Function
				End If
				
				apOuenSelfTenpoJinkenhi = agintJinkenhi / agintKintaiJiturodo * (apOuenSelfWorkTime(1) + apOuenSelfWorkTime(2) + apOuenSelfWorkTime(3) + apOuenSelfWorkTime(4))
				apOuenOtherTenpoJinkenhi = agintJinkenhi / agintKintaiJiturodo * (apOuenSelfWorkTime(1) + apOuenSelfWorkTime(2) + apOuenSelfWorkTime(3) + apOuenSelfWorkTime(4))
				'丸め処理
				If Cint(agstrKintaiKData(COL_KINTAI_MARUKBN,0)) = 0 Then
					apOuenSelfTenpoJinkenhi = cfRoundNumber(Cint(agstrKintaiKData(COL_KINTAI_HASU,0)),apOuenSelfTenpoJinkenhi)
					apOuenOtherTenpoJinkenhi = cfRoundNumber(Cint(agstrKintaiKData(COL_KINTAI_HASU,0)),apOuenOtherTenpoJinkenhi)
				End If
			End If
			'B_勤怠人件費FのDELETE-INSERT
			If Not afUpDateKintaiJinkenhiF(agintJinkenhi,apOuenSelfTenpoJinkenhi,apOuenOtherTenpoJinkenhi, _
										agintTankaTimes,apOuenSelfWorkTime,apOuenOtherWorkTime, _
										apZanTime,apOuenSelfZanTime,apOuenOtherZanTime, _
										apSinyaTimes,apOuenSelfShinyaTime,apOuenOtherShinyaTime,_
										apSinyaZanTimes,apOuenSelfShinyaZan,apOuenOtherShinyaZan, _
										aglngKigyoCd,aglngSyainCd,agstrDate) Then
				objconn.rollbacktrans
				Call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,False)
				Call asErrorHTML(13)
			End If
		End If

	end if 
	objconn.committrans
	'データベース接続解除
	call cfCloseDatabase	
	
	'◆ 戻り値セット ◆
	afExecuteDone = true
	
end function
%>

<%
Sub asGet_Time()
'************************************************************************
'*  関数名　　    : Sub asGet_Time() 
'*  版数　　　    : 001
'*  機能概要　    : 選択開始時間・選択終了時間を求める
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : 
'*  更新履歴　    : 2001/07/24 Ver 001 版数を001とする  by 田中
'************************************************************************
	
	'選択開始時刻を求める
	agstrKaisi = cstr(Request("selKaisiHList")) + ":" + cstr(Request("selKaisiMList"))
	agstrDefKaisi = Request("hidDefTime")
	'選択終了時刻を求める
	agstrSyuryo = cstr(Request("selSyuryoHList")) + ":" + cstr(Request("selSyuryoMList"))
	
	'開始時間を求める
	aglngKaisiH = clng(Left(agstrKaisi,2))
	aglngKaisiM = clng(Right(agstrKaisi,2))
	aglngKaisi = ((aglngKaisiH*60)+aglngKaisiM)/60
	
	'終了時間を求める
	aglngSyuryoH = clng(Left(agstrSyuryo,2))
	aglngSyuryoM = clng(Right(agstrSyuryo,2))
	aglngSyuryo = ((aglngSyuryoH*60)+aglngSyuryoM)/60
	
end sub
%>

<%
function afOuenFChk()
'************************************************************************
'*  関数名　　    : function afOuenFChk() 
'*  版数　　　    : 001
'*  機能概要　    : B_応援F存在チェック
'*  引数　　　    : 無し
'*  戻り値　　    : True : 成功  False : 失敗
'*  備考　　　    : 
'*  更新履歴　    : 2001/07/24 Ver 001 版数を001とする  by 田中
'************************************************************************
	
	'◆ 変数宣言 ◆
	Dim apstrTemp			'検索結果格納変数
	
	
	'◆ 戻り値セット ◆
	afOuenFChk = false
	
	'◆ B_応援F検索 ◆
	'SQL文作成
	xStr = "Select B_応援F.社員CD,B_応援F.年月日,B_応援F.店舗CD,B_応援F.部署CD,応援開始時間,応援終了時間,氏名 "
	xStr = xStr & "From B_応援F Left Join M_社員 On M_社員.企業CD=B_応援F.企業CD and M_社員.社員CD=B_応援F.社員CD "
	xStr = xStr & "Where B_応援F.企業CD=" & aglngKigyoCd & " And B_応援F.社員CD=" & aglngSyainCd & " "
	xStr = xStr & "And 年月日='" & agstrDate & "' And 応援開始時間='" & agstrDefKaisi & "'"
	
	agstrResultFlg = cfMkArraySearchData(xStr,aglngOuenTotalData,agstrOuenData,false)
	select case agstrResultFlg
	case SQL_SUCCESS
	'登録はエラー
		if agintExeFlg=0 then
			call asErrorHTML(5)
			'データベース接続解除
			call cfCloseDatabase
			exit function
		end if
	case SQL_DATA_NONE
	'更新・削除はエラー
		if agintExeFlg<>0 then
			call asErrorHTML(6)
			'データベース接続解除
			call cfCloseDatabase
			exit function
		end if
	case SQL_NG
	'Dbエラー時処理
		'エラーログ
		call csOutputLogTxt(err.number, "afOuenFChk(update.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf010")
		call asErrorHTML(99)
		'データベース接続解除
		call cfCloseDatabase
		exit function
	end select
	
	'◆ 戻り値セット ◆
	afOuenFChk = true
	
end function
%>

<%
function afSyututaikin_KirikaeChk()
'************************************************************************
'*  関数名　　: function afSyututaikin_KirikaeChk()
'*  版数　　　: 001
'*  機能概要　: 出退勤時間 & 日付切替時刻チェック
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2001/07/24 Ver 001 版数を001とする  by 田中
'*            : 2005/04/25 Ver 5.4.25 勤怠ファイルの実労働時間が0の場合は
'*                                    エラーにするように修正
'*                                    障害対応(No.132)。出退勤時間と応援時間の
'*                                    チェック方法を修正。 by goto
'************************************************************************
'◆ 変数宣言 ◆
Dim apstrTblData()		'検索結果データ
Dim aplngTotalData		'検索データ総数
	
Dim aplngSyukkinH		'出勤時刻(時)
Dim aplngSyukkinM		'出勤時間(分)
Dim aplngSyukkin		'出勤時間
	
Dim aplngTaikinH		'退勤時刻(時)
Dim aplngTaikinM		'退勤時間(分)
Dim aplngTaikin			'退勤時間
	
Dim apstrKirikae		'日付切替時刻格納変数
Dim aplngKirikaeH		'日付切替時刻(時)
Dim aplngKirikaeM		'日付切替時刻(分)
Dim aplngKirikae		'日付切替時間
	
Dim aplngKaisi			'開始時間
Dim aplngSyuryo			'終了時間
	
	'◆ 戻り値セット ◆
	afSyututaikin_KirikaeChk = false
	
	'◆ B_勤怠F検索 ◆
	'SQL文作成
	'実労働時間が0の場合はエラーにするように修正 2005/04/25 by goto -----------s
	xStr = "Select 出勤時間,退勤時間,勤務区分,実労働時間 From B_勤怠F "
	'実労働時間が0の場合はエラーにするように修正 2005/04/25 by goto -----------e
	xStr = xStr & "Where 企業CD=" & aglngKigyoCd & " And 社員CD=" & aglngSyainCd & " "
	xStr = xStr & "And 年月日='" & agstrDate & "'"
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,aplngTotalData,apstrTblData,false)
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(3)
		'データベース接続解除
		call cfCloseDatabase
		exit function
	case SQL_NG
	'Dbエラー時処理
		'エラーログ
		call csOutputLogTxt(err.number, "afSyututaikin_KirikaeChk(update.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf010")
		call asErrorHTML(99)
		'データベース接続解除
		call cfCloseDatabase
		exit function
	end select
	
	'勤務区分が「0:通常」・「1:休出」以外はエラー
	if cint(apstrTblData(2,0))>1 then
		call asErrorHTML(4)
		'データベース接続解除
		call cfCloseDatabase
		exit function
	end if

	'実労働時間が0の場合はエラーにするように修正 2005/04/25 by goto -----------s
	if ccur(apstrTblData(3,0))=0 then
		call asErrorHTML(19)
		'データベース接続解除
		call cfCloseDatabase
		exit function
	end if
	'実労働時間が0の場合はエラーにするように修正 2005/04/25 by goto -----------e
	
	'◆ M_勤怠基本検索 ◆
	'SQL文作成
'	xStr = "Select 日付切替時刻 From M_勤怠基本 Where 企業CD=" & aglngKigyoCd & ""
'	agstrResultFlg = cfGetSearchData(xStr,apstrKirikae,false)
'	select case agstrResultFlg
'	case SQL_DATA_NONE
	'データ無し処理		
'		call asErrorHTML(7)
		'データベース接続解除
'		call cfCloseDatabase
'		exit function
						
'	case SQL_NG
	'Dbエラー時処理
'		call asErrorHTML(99)
		'データベース接続解除
'		call cfCloseDatabase
'		exit function
'	end select
	
'	if isnull(apstrTblData(0,0)) or apstrTblData(0,0)="" or isnull(apstrTblData(1,0)) or apstrTblData(1,0)="" then
'		call asErrorHTML(14)
		'データベース接続解除
'		call cfCloseDatabase
'		exit function
'	end if		 		
	
	'◆ 算出 ◆
	'出勤時間を求める
	aplngSyukkinH = clng(Left(apstrTblData(0,0),2))
	aplngSyukkinM = clng(Right(apstrTblData(0,0),2))
	aplngSyukkin = ((aplngSyukkinH*60)+aplngSyukkinM)/60
	agstrSyukkin = apstrTblData(0,0)
	
	'退勤時間を求める
	aplngTaikinH = clng(Left(apstrTblData(1,0),2))
	aplngTaikinM = clng(Right(apstrTblData(1,0),2))
	aplngTaikin = ((aplngTaikinH*60)+aplngTaikinM)/60
	agstrTaikin = apstrTblData(1,0)
	
	'日付切替時間を求める
'	aplngKirikaeH = clng(Left(apstrKirikae,2))
'	aplngKirikaeM = clng(Right(apstrKirikae,2))
'	aplngKirikae = ((aplngKirikaeH*60)+aplngKirikaeM)/60



	'◆ 比較 ◆
	'2005/04/25 障害対応(No.132)。チェック方法を修正。 by goto ---------s

	aplngKaisi = aglngKaisi
	aplngSyuryo = aglngSyuryo

	'出勤時間>退勤時間の場合
	if aplngSyukkin >= aplngTaikin then
		'退勤時間に24時間加算
		aplngTaikin = 24 + aplngTaikin
		'応援開始時間 > 応援終了時間
		if aplngKaisi > aplngSyuryo then
			'応援終了時間に24時間加算
			aplngSyuryo = 24 + aplngSyuryo
		else
			'応援終了時間 < 出勤時間
			if aplngSyuryo < aplngSyukkin then
				' 応援開始、終了時間に24時間加算
				aplngKaisi = 24 + aplngKaisi
				aplngSyuryo = 24 + aplngSyuryo
			end if		
		end if
	end if	
	'出勤時間>退勤時間の場合
'	if aplngSyukkin >= aplngTaikin then
'		aplngTaikin = 24 + aplngTaikin
'	end if
	
	'出勤時間>日付切替時間の場合
'	if aplngSyukkin >= aplngKirikae then
'		aplngKirikae = 24 + aplngKirikae
'	end if
	
	'出勤時間>開始時間の場合
'	if aplngSyukkin > aglngKaisi then
'		aplngKaisi = 24 + aglngKaisi
'	else
'		aplngKaisi = aglngKaisi
'	end if
			
	'開始時間>終了時間の場合
'	if aplngKaisi >= aglngSyuryo then
'		aplngSyuryo = 24 + aglngSyuryo
'	else
'		aplngSyuryo = aglngSyuryo
'	end if

	'02/04/16 条件追加 miyagi
	if (aplngKaisi = aplngSyuryo) and (-aplngSyukkin + aplngTaikin<>24) then
		call asErrorHTML(8)
		'データベース接続解除
		call cfCloseDatabase
		exit function
	end if
	
	'出勤時間>開始時間 Or 開始時間>退勤時間の場合、エラー
'	if (aplngSyukkin > aplngKaisi) Or (aplngKaisi > aplngTaikin) then
'		call asErrorHTML(8)
		'データベース接続解除
'		call cfCloseDatabase
'		exit function
'	end if
	
	'出勤時間>終了時間 Or 終了時間>退勤時間の場合、エラー
'	if (aplngSyukkin > aplngSyuryo) Or (aplngSyuryo > aplngTaikin) then
'		call asErrorHTML(8)
		'データベース接続解除
'		call cfCloseDatabase
'		exit function
'	end if

	'出勤時間<=応援開始時間<=応援終了時間<=退勤時間以外はエラー
	if (aplngSyukkin <= aplngKaisi) and (aplngKaisi <= aplngSyuryo ) and _
	   (aplngSyuryo  <= aplngTaikin) then
	else
		call asErrorHTML(8)
		'データベース接続解除
		call cfCloseDatabase
		exit function
	end if   
	

	'2005/04/25 障害対応。チェック方法を修正。 by goto ---------e
	
	'開始時間<>日付切替時間の場合
'	if aplngKaisi <> aplngKirikae then
		'出勤時間<日付切替時間 And 日付切替時間<退勤時間 And 終了時間>日付切替時間の場合、エラー
'		if ((aplngSyukkin < aplngKirikae) And (aplngKirikae < aplngTaikin)) And (aplngSyuryo > aplngKirikae) then
'			call asErrorHTML(9)
			'データベース接続解除
'			call cfCloseDatabase
'			exit function
'		end if
'	end if

	'応援入力チェックのため追加 2005/04/25 by goto --------------s
	aglngSyukkin = aplngSyukkin
	'応援入力チェックのため追加 2005/04/25 by goto --------------e
	
	'◆ 戻り値セット ◆
	afSyututaikin_KirikaeChk = true
	
end function
%>

<%
function afNyuryokuChk()
'************************************************************************
'*  関数名　　    : function afNyuryokuChk() 
'*  版数　　　    : 001
'*  機能概要　    : 入力時間チェック
'*  引数　　　    : 無し
'*  戻り値　　    : True : 成功  False : 失敗
'*  備考　　　    : 
'*  更新履歴　    : 2001/07/24 Ver 001 版数を001とする  by 田中
'*                  2005/04/08 Ver 5.4.8 時間チェックの不具合に対応。 by 後藤
'************************************************************************
	
	'◆ 変数宣言 ◆
	Dim apstrTblData()			'検索結果データ
	Dim aplngTotalData			'検索データ総数
	Dim aplngIdx				'カウンタ
	
	Dim aplngOuenKaisiH			'応援開始時間(時)
	Dim aplngOuenKaisiM			'応援開始時間(分)
	Dim aplngOuenKaisi			'応援開始時間
	
	Dim aplngOuenSyuryoH		'応援終了時間(時)
	Dim aplngOuenSyuryoM		'応援終了時間(分)
	Dim aplngOuenSyuryo			'応援終了時間
	
	Dim aplngSyuryo				'終了時間
	'2005/04/08 時間チェックの不具合に対応。 by goto ---------s
	Dim aplngKaisi				'開始時間
	'2005/04/08 時間チェックの不具合に対応。 by goto ---------e
	
	'◆ 戻り値セット ◆
	afNyuryokuChk = false

	'◆ B_応援F検索 ◆
	'SQL文作成
	xStr = "Select 企業CD,応援開始時間,応援終了時間 From B_応援F "
	xStr = xStr & "Where 企業CD=" & aglngKigyoCd & " And 社員CD=" & aglngSyainCd & " "
	xStr = xStr & "And 年月日='" & agstrDate & "' "
	'実行フラグが「0:登録」の場合 
	if agintExeFlg = 1 then		
		xStr = xStr & "And 応援開始時間<>'" & agstrDefKaisi & "'"
	end if
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,aplngTotalData,apstrTblData,false)
	
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		'戻り値セット
		afNyuryokuChk = true
		exit function
	case SQL_NG
	'Dbエラー時処理
		'エラーログ
		call csOutputLogTxt(err.number, "afNyuryokuChk(update.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf010")
		call asErrorHTML(99)
		'データベース接続解除
		call cfCloseDatabase
		exit function
	end select
	
	'◆ 取得レコード分繰り返す ◆
	aplngIdx = 0
	Do until aplngIdx > ubound(apstrTblData,2)

		'◇ 算出 ◇
		'応援開始時間を求める
		aplngOuenKaisiH = clng(Left(apstrTblData(1,aplngIdx),2))
		aplngOuenKaisiM = clng(Right(apstrTblData(1,aplngIdx),2))
		aplngOuenKaisi = ((aplngOuenKaisiH*60)+aplngOuenKaisiM)/60	
		'応援終了時間を求める
		aplngOuenSyuryoH = clng(Left(apstrTblData(2,aplngIdx),2))
		aplngOuenSyuryoM = clng(Right(apstrTblData(2,aplngIdx),2))
		aplngOuenSyuryo = ((aplngOuenSyuryoH*60)+aplngOuenSyuryoM)/60	
		'◇ 比較 ◇


		'応援入力の日跨ぎチェックに出勤時間を使用するために修正
		'従来の日跨ぎ方法を削除して新規に追加 2005/04/25 by goto ------------------s

		'応援開始時間>応援終了時間の場合
		'2005/04/08 時間チェックの不具合に対応 by goto -------------s
'		aplngKaisi = aglngKaisi
		'2005/04/08 時間チェックの不具合に対応 by goto -------------e

'		if aplngOuenKaisi >= aplngOuenSyuryo then
			'2005/04/08 時間チェックの不具合に対応 by goto -------------s
			'開始時間<応援終了時間の場合
'			if aglngKaisi < aplngOuenSyuryo then
'				aplngKaisi	= aglngKaisi + 24
'			else
'				aplngKaisi = aglngKaisi
'			end if
			'2005/04/08 時間チェックの不具合に対応 by goto -------------e

'			aplngOuenSyuryo = 24 + aplngOuenSyuryo
'		end if

		'開始時間>終了時間の場合
		'2005/04/08 時間チェックの不具合に対応 by goto -------------s
'		if aplngKaisi >= aglngSyuryo then
		'2005/04/08 時間チェックの不具合に対応 by goto -------------e
'			aplngSyuryo = 24 + aglngSyuryo
'		else
'			aplngSyuryo = aglngSyuryo
'		end if

		'応援開始時間が出勤時間より小さい場合は日跨ぎとみなす(入力時間のチェック)
		if aglngSyukkin > aglngKaisi then
			aplngKaisi = aglngKaisi + 24
		else
			aplngKaisi = aglngKaisi
		end if

		'応援開始が応援終了より大きい場合は日跨ぎとする
		if 	aplngKaisi > aglngSyuryo then
			aplngSyuryo = aglngSyuryo + 24
		else	
			aplngSyuryo = aglngSyuryo
		end if


		'応援開始時間が出勤時間より小さい場合は日跨ぎとみなす(SQL検索結果のチェック)
		if aglngSyukkin > aplngOuenKaisi then
			aplngOuenKaisi = aplngOuenKaisi + 24
		else
			aplngOuenKaisi = aplngOuenKaisi
		end if

		'応援開始が応援終了より大きい場合は日跨ぎとする
		if 	aplngOuenKaisi > aplngOuenSyuryo then
			aplngOuenSyuryo = aplngOuenSyuryo + 24
		else	
			aplngOuenSyuryo = aplngOuenSyuryo
		end if

		'応援入力の日跨ぎチェックに出勤時間を使用するために修正
		'従来の日跨ぎ方法を削除して新規に追加 2005/04/25 by goto ------------------e


		'応援開始時間<開始時間 And 開始時間<応援終了時間の場合、エラー
		'2005/04/08 時間チェックの不具合に対応。 by goto ---------s
'		if (aplngOuenKaisi < aglngKaisi) And (aglngKaisi < aplngOuenSyuryo) then
		if (aplngOuenKaisi < aplngKaisi) And (aplngKaisi < aplngOuenSyuryo) then
		'2005/04/08 時間チェックの不具合に対応。 by goto ---------e
			call asErrorHTML(10)
			'データベース接続解除
			call cfCloseDatabase
			exit function
		end if
			
		'応援開始時間<終了時間 And 終了時間<応援終了時間の場合、エラー
		if (aplngOuenKaisi < aplngSyuryo) And (aplngSyuryo < aplngOuenSyuryo) then
			call asErrorHTML(10)
			'データベース接続解除
			call cfCloseDatabase
			exit function
		end if
			
		'開始時間<応援開始時間 And 応援開始時間<終了時間の場合、エラー
		'2005/04/08 時間チェックの不具合に対応。 by goto ---------s
'		if (aglngKaisi < aplngOuenKaisi) And (aplngOuenKaisi < aplngSyuryo) then
		if (aplngKaisi < aplngOuenKaisi) And (aplngOuenKaisi < aplngSyuryo) then
		'2005/04/08 時間チェックの不具合に対応。 by goto ---------e
			call asErrorHTML(10)
			'データベース接続解除
			call cfCloseDatabase
			exit function
		end if		

		aplngIdx = aplngIdx + 1		
	loop
	
	'◆ 戻り値セット ◆
	afNyuryokuChk = true
	
end function
%>

<%
function afGet_SyainM()
'************************************************************************
'*  関数名　　    : function afGet_SyainM() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件の社員データ取得
'*  引数　　　    : 無し
'*  戻り値　　    : True : 成功  False : 失敗
'*  備考　　　    : 
'*  更新履歴　    : 2001/07/24 Ver 001 版数を001とする  by 田中
'*				 : 2001/12/04 Ver 002 店舗選択なし追加  by miyagi 
'*				 : 2002/02/07 Ver 003 新店舗でも出てくるコンボに変更  by miyagi 
'*               : 2005/04/08 Ver 5.4.8 FC対応で"全員"ラジオボタン追加対応。 by 後藤
'************************************************************************
Dim apstrDateFrom
Dim apstrDateTo
Dim apintidx

	afGet_SyainM = false

    'apstrDateFrom = Format(DateAdd("d", -7, agstrMonthS), "yyyy/mm/dd")       '入力月度の1週前
    apstrDateFrom = Format(agstrMonthS, "yyyy/mm/dd")
    apstrDateTo = Format(DateAdd("d", 7, agstrMonthE), "yyyy/mm/dd")          '入力月度の1週後
	
	'M_社員検索
	'SQL文	
	
	'---02/01/11 miyagi	変更
	'if agintradioOuen = 0 then
	'	xStr = "Select 社員CD,氏名 "
	'else
		xStr = "Select 店舗CD,社員CD,氏名 "
	'end if
	'---end
	
	xStr = xStr & "From M_社員 " 
	xStr = xStr & "Where (企業CD = " & aglngKigyoCd & ") "
	
	'---02/01/11 miyagi	変更
	'if agintradioOuen = 0 then
		'if aglngMotoTenpoCd <> "NOSELECT" then	'店舗選択なし
		'	xStr = xStr & "And ((店舗CD = " & aglngMotoTenpoCd & ") Or (新店舗CD = " & aglngMotoTenpoCd & ")) "
		'end if
   ' end if
    '---end
    for apintidx = 0 to 1
		if apintidx = 0 then
			xStr = " select 店舗CD,社員CD,氏名 from M_社員 where 企業CD = " & aglngKigyoCd & " and 店舗CD <> 0 "
			if request("hidkbn") = "0" and  agintradioOuen = 0 then
				xStr = xStr & " AND 店舗CD = " & aglngMotoTenpoCd
			end if
		else
			xStr = xStr & " union "
			xStr = xStr & " select 新店舗CD as 店舗CD,社員CD,氏名 from M_社員 where 企業CD = " & aglngKigyoCd & " and 新店舗CD <> 0 "
			if request("hidkbn") = "0" and  agintradioOuen = 0 then
				xStr = xStr & " AND 新店舗CD = " & aglngMotoTenpoCd
			end if
		end if
		xStr = xStr & " AND 入社年月日 <= '" & apstrDateTo & "' " 
		xStr = xStr & " AND (退社年月日 >= '" & apstrDateFrom & "' OR 退社年月日 IS NULL OR 退社年月日='') "    

		'2005/04/08 FC対応でagintSyainKbn<>"2"追加 by goto----------s
		if agintSyainKbn<>"" and agintSyainKbn<>"2" then
		'2005/04/08 FC対応でagintSyainKbn<>"2"追加 by goto----------e
			if agintSyainKbn="0" then
				xStr = xStr & " AND M_社員.社員区分 = 0 " 
			else
				xStr = xStr & " AND M_社員.社員区分 <> 0 " 
			end if
		end if
	next
	'if agintradioOuen = 0 then
	'	xStr = xStr & "Order By 社員CD"
	'else
		xStr = xStr & "Order By 店舗CD,社員CD"
	'end if
	'Xsql = xstr
	
	'検索データの取得
	agstrResultFlg_Syain = cfMkArraySearchData(xStr,aglngSyainTotalData,agstrSyainData,True)
	agstrResultFlg = agstrResultFlg_Syain
	select case agstrResultFlg_Syain
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(0)
		exit function
	case SQL_NG
	'Dbエラー時処理
		'エラーログ
		call csOutputLogTxt(err.number, "afGet_SyainM(update.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf010")
		call asErrorHTML(99)
		exit function
	end select
	
	afGet_SyainM = true
	
end function
%>

<%
'2005/04/08 人件費計算用に社員データ取得用関数追加 by goto ----------s
function afGetSyainData() 
'************************************************************************
'*  関数名　　: asGetSyainData()
'*  版数　　　: 5.3.9
'*  機能概要　: 社員データ取得(人件費計算用)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/04/04 Ver 001 版数を001とする  by 後藤
'*              2005/04/25 Ver 5.4.25 	障害対応(No.99) 応援入力後、社員の店舗を変更して、
'*                                      応援データの変更、削除を行うとエラーになる不具合に対応。
'*                                      新店舗開始日から応援日の店舗をチェックするように修正。
'*                                      応援元店舗が勤怠Fの店舗CDと一致するかチェックするように修正 by 後藤
'*            : 2006/01/25 Rev 7.1.25 時間給個別UP対応 by 香山
'************************************************************************
Dim xStr

		'M_社員から基本単価、単価１～４、基本勤務時間０～７ を取得、M_社員基準にデータを抽出
		xStr = "SELECT B_勤怠F2.年月日"
		xStr = xStr & ",M_社員.社員CD,M_社員.企業CD,M_店舗2.店舗CD,M_店舗2.業態CD"
		xStr = xStr & ",(CASE WHEN 新単価開始日<='" & agstrDate & "' THEN 新基本単価 ELSE M_社員.基本単価 END) AS 基本単価"
		xStr = xStr & ",(CASE WHEN 新単価開始日<='" & agstrDate & "' THEN 新単価1 ELSE M_社員.単価1 END) AS 単価1"
		xStr = xStr & ",(CASE WHEN 新単価開始日<='" & agstrDate & "' THEN 新単価2 ELSE M_社員.単価2 END) AS 単価2"
		xStr = xStr & ",(CASE WHEN 新単価開始日<='" & agstrDate & "' THEN 新単価3 ELSE M_社員.単価3 END) AS 単価3"
		xStr = xStr & ",(CASE WHEN 新単価開始日<='" & agstrDate & "' THEN 新単価4 ELSE M_社員.単価4 END) AS 単価4"
		xStr = xStr & ",(CASE WHEN M_祝祭日2.年月日 IS NOT NULL THEN 基本勤務時間7 ELSE"
		xStr = xStr & " CASE WHEN DATEPART(WEEKDAY,'" & agstrDate & "') = 1 THEN 基本勤務時間0 ELSE"
		xStr = xStr & " CASE WHEN DATEPART(WEEKDAY,'" & agstrDate & "') = 2 THEN 基本勤務時間1 ELSE"
		xStr = xStr & " CASE WHEN DATEPART(WEEKDAY,'" & agstrDate & "') = 3 THEN 基本勤務時間2 ELSE"
		xStr = xStr & " CASE WHEN DATEPART(WEEKDAY,'" & agstrDate & "') = 4 THEN 基本勤務時間3 ELSE"
		xStr = xStr & " CASE WHEN DATEPART(WEEKDAY,'" & agstrDate & "') = 5 THEN 基本勤務時間4 ELSE"
		xStr = xStr & " CASE WHEN DATEPART(WEEKDAY,'" & agstrDate & "') = 6 THEN 基本勤務時間5 ELSE"
		xStr = xStr & " 基本勤務時間6"
		xStr = xStr & " END END END END END END END"
		xStr = xStr & " ) AS 基本勤務時間"
		xStr = xStr & ",B_勤怠F2.出勤時間,B_勤怠F2.退勤時間,"
		xStr = xStr & "B_勤怠F2.休憩1開始時間,B_勤怠F2.休憩1終了時間,B_勤怠F2.休憩2開始時間,B_勤怠F2.休憩2終了時間,"
		xStr = xStr & "B_勤怠F2.休憩3開始時間,B_勤怠F2.休憩3終了時間,勤怠締集計CHK.年月,M_祝祭日2.名称 AS 祝祭日 "
		'2005/04/25 新店舗開始日から応援日の店舗をチェックするように修正。 by goto --------------s
		xStr = xStr & ",(CASE WHEN 新店舗開始日<='" & agstrDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END) AS 所属店舗 "
		xStr = xStr & ",(SELECT 店舗名称 FROM M_店舗 WHERE "
		xStr = xStr & "店舗CD= (CASE WHEN 新店舗開始日<='2005/05/11' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END) "
		xStr = xStr & "AND 企業CD= " & aglngKigyoCd & ")"
		'2005/04/25 新店舗開始日から応援日の店舗をチェックするように修正。 by goto --------------e
		'2005/04/25 応援元店舗が勤怠Fの店舗CDと一致するかチェックするように修正 by goto ---------s
		xStr = xStr & ",B_勤怠F2.店舗CD "
		'2005/04/25 応援元店舗が勤怠Fの店舗CDと一致するかチェックするように修正 by goto ---------e
		xStr = xStr & ",(CASE WHEN 新単価開始日<='" & agstrDate & "' THEN 新単価UP適用区分 ELSE 単価UP適用区分 END) AS 単価UP適用区分 "
		xStr = xStr & ",(CASE WHEN 新単価開始日<='" & agstrDate & "' THEN 新日給 ELSE M_社員.日給 END) AS 日給"
		xStr = xStr & ",給与区分"
		xStr = xStr & ",実労働時間"
		'M_社員を基準に抽出
		xStr = xStr & " FROM M_社員 "
		xStr = xStr & " LEFT JOIN "
		'B_勤怠F
		xStr = xStr & " (SELECT 企業CD,B_勤怠F.社員CD,店舗CD,年月日,出勤時間,退勤時間,実労働時間"
		xStr = xStr & ",休憩1開始時間,休憩1終了時間,休憩2開始時間,休憩2終了時間,休憩3開始時間,休憩3終了時間 "
		xStr = xStr & " FROM B_勤怠F"
		xStr = xStr & " WHERE 年月日 = '" & agstrDate & "'"
		xStr = xStr & " ) AS B_勤怠F2"
		xStr = xStr & " ON B_勤怠F2.企業CD = M_社員.企業CD"
		xStr = xStr & " AND B_勤怠F2.社員CD = M_社員.社員CD "
		'M_祝祭日
		xStr = xStr & "LEFT JOIN"
		xStr = xStr & " (SELECT 年月日,名称"
		xStr = xStr & " FROM M_祝祭日) AS M_祝祭日2"
		xStr = xStr & " ON B_勤怠F2.年月日 = M_祝祭日2.年月日 "
		'B_勤怠締集計F
		xStr = xStr & "LEFT JOIN"
		xStr = xStr & " (SELECT 社員CD,企業CD,Max(年月) AS 年月"
		xStr = xStr & " FROM B_勤怠締集計F"
		xStr = xStr & " GROUP BY 社員CD,企業CD ) AS 勤怠締集計CHK "
		xStr = xStr & " ON M_社員.企業CD = 勤怠締集計CHK.企業CD"
		xStr = xStr & " AND M_社員.社員CD = 勤怠締集計CHK.社員CD "
		'M_店舗
		xStr = xStr & "LEFT JOIN "
		xStr = xStr & "(SELECT 企業CD,店舗CD,業態CD FROM M_店舗) "
		xStr = xStr & "	AS M_店舗2 ON M_社員.企業CD = M_店舗2.企業CD AND M_店舗2.店舗CD=" & aglngMotoTenpoCd
		
		xStr = xStr & " WHERE M_社員.企業CD = " & aglngKigyoCd
		'2005/04/25 by goto ----------------------------------------------------------------------------s
		'障害対応(No.99) 応援入力後、社員の店舗を変更して、応援データの変更、削除を行うとエラーになる不具合に対応。
		xStr = xStr & " AND M_社員.社員CD =" & aglngSyainCd
'		xStr = xStr & " AND M_社員.社員CD =" & aglngSyainCd
'		xStr = xStr & " AND (M_社員.店舗CD=" & aglngMotoTenpoCd & " OR M_社員.新店舗CD=" & aglngMotoTenpoCd & ")"
		'2005/04/25 by goto ----------------------------------------------------------------------------e

		'
		'データ存在チェック
		select case cfMkArraySearchData(xStr,aglngSyainTotalData,agstrSyainData,false)

		case SQL_SUCCESS
		case SQL_DATA_NONE			'社員マスタが削除された場合
			call asErrorHTML(6)
			exit function
		
		case else
			'エラーログ
			call csOutputLogTxt(err.number, "asGetSyainData(update.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf010")
			call asErrorHTML(99)
			exit function
		end select
			

end function
'2005/04/08 人件費計算用に社員データ取得用関数追加 by goto ----------e
%>

<%
function afGet_TenpoM()
'************************************************************************
'*  関数名　　    : function asGet_TenpoM() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件の店舗データ取得
'*  引数　　　    : 無し
'*  戻り値　　    : True : 成功  False : 失敗
'*  備考　　　    : 
'*  更新履歴　    : 2001/07/24 Ver 001 版数を001とする  by 田中
'*                  2005/04/08 Ver 5.4.8 FC対応。　by 後藤
'************************************************************************
	
	afGet_TenpoM = false
	
	'M_店舗検索
	'SQL文	
	xStr = "Select 店舗CD,店舗名称 From M_店舗 Where 企業CD = " & aglngKigyoCd & " "
	'2005/04/08 FC対応 by goto -------------s
	if agFcOwnerKigyoCd <> "" then
		xStr = xStr & "And 店舗区分 = 0 And FCｵｰﾅｰ企業CD = " & agFcOwnerKigyoCd & " "
	end if
	'2005/04/08 FC対応 by goto -------------e
	xStr = xStr & "Order By 店舗CD"
	
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,aglngTenpoTotalData,agstrTenpoData,True)
		
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(1)
		exit function
	case SQL_NG
	'Dbエラー時処理
		'エラーログ
		call csOutputLogTxt(err.number, "asGet_TenpoM(update.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf010")
		call asErrorHTML(99)
		exit function
	end select
	
	afGet_TenpoM = true
	
end function
%>

<%
function afGet_BusyoM()
'************************************************************************
'*  関数名　　    : function afGet_BusyoM() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件の部署データ取得
'*  引数　　　    : 無し
'*  戻り値　　    : True : 成功  False : 失敗
'*  備考　　　    : 
'*  更新履歴　    : 2001/07/24 Ver 001 版数を001とする  by 田中
'************************************************************************
	
	afGet_BusyoM = false
	
	'M_部署検索
	'SQL文	
	xStr = "Select 部署CD,部署名称 From M_部署 Where 企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "Order By 部署CD"
	
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,aglngBusyoTotalData,agstrBusyoData,True)
		
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(2)
		exit function
	case SQL_NG
	'Dbエラー時処理
		'エラーログ
		call csOutputLogTxt(err.number, "afGet_BusyoM(update.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf010")
		call asErrorHTML(99)
		exit function
	end select
	
	afGet_BusyoM = true
	
end function
%>

<%
'2005/04/08 人件費計算用に追加 by goto ----------s
function afGetJinkenhi() 
'************************************************************************
'*  関数名　　: afGetJinkenhi()
'*  版数　　　: 1.0.0
'*  機能概要　: 人件費,勤務時間計算用
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2005/04/08 Ver 001 版数を001とする  by 後藤
'*              2005/04/25 Ver.5.4.25 基本単価の算出に基本単価UP設定,基本単価UP設定区分を
'*                                    使用するように修正 by 後藤
'*
'************************************************************************
Dim i
Dim xStr
Dim xTankaT()  '勤務時間取得のために使用するM_単価時間設定データ
Dim xTime_ST(1)		'出勤時間,退勤時間
Dim xTime(7)		'応援開始、終了、休憩開始、終了時間
Dim xTanka(4)		'単価1～4,残業単価
Dim xTankaStaTime(3)'単価開始時間1～4
'2005/04/25 基本単価UP設定,基本単価UP設定区分追加に伴う基本単価計算用に追加 by goto ---s
Dim xKTanka			'基本単価
'2005/04/25 基本単価UP設定,基本単価UP設定区分追加に伴う基本単価計算用に追加 by goto ---e

on error resume next

	afGetJinkenhi = false

	'M_単価時間設定,M_勤怠基本から単価時間等取得
	call afSetTankaTime(aglngMotoTenpoCd,agstrSyainData(COL_SHAIN_GYOTAI,0),agstrDate,xTankaT)

	'出勤時間,退勤時間取得
	xTime_ST(0) = agstrSyainData(COL_SHAIN_SHUKKIN,0)
	xTime_ST(1) = agstrSyainData(COL_SHAIN_TAIKIN,0)

	'応援開始時間、応援終了時間、休憩開始時間1～3、休憩終了時間1～3取得
	xTime(0) = agstrKaisi
	xTime(1) = agstrSyuryo
	xTime(2) = agstrSyainData(COL_SHAIN_KYU1S,0)
	xTime(3) = agstrSyainData(COL_SHAIN_KYU1E,0)
	xTime(4) = agstrSyainData(COL_SHAIN_KYU2S,0)
	xTime(5) = agstrSyainData(COL_SHAIN_KYU2E,0)
	xTime(6) = agstrSyainData(COL_SHAIN_KYU3S,0)
	xTime(7) = agstrSyainData(COL_SHAIN_KYU3E,0)


	if cint(agstrSyainData(COL_SHAIN_KYUYOKBN,0))=1 then
	'日給の場合
		for i=0 to 3
			if ccur(agstrSyainData(COL_SHAIN_JITSUDO,0))=0 then
				xTanka(i)=0
			else
				xTanka(i)=ccur(agstrSyainData(COL_SHAIN_NIKKYU,0))/ccur(agstrSyainData(COL_SHAIN_JITSUDO,0))
			end if
		next
		xTanka(4)=0	'残業代は無条件に0
	else
	
		'単価１～４,残業単価取得
		xTanka(0) = cint(agstrSyainData(COL_SHAIN_TAN1,0))
		xTanka(1) = cint(agstrSyainData(COL_SHAIN_TAN2,0))
		xTanka(2) = cint(agstrSyainData(COL_SHAIN_TAN3,0))
		xTanka(3) = cint(agstrSyainData(COL_SHAIN_TAN4,0))
		'暫定単価(単価1～4の入力ﾁｪｯｸ用)→残業単価に変更
		xTanka(4) = cint(agstrSyainData(COL_SHAIN_TAN1,0))+cint(agstrSyainData(COL_SHAIN_TAN2,0))+cint(agstrSyainData(COL_SHAIN_TAN3,0))+cint(agstrSyainData(COL_SHAIN_TAN4,0))

		'2005/04/25 基本単価UP設定,基本単価UP設定区分追加に伴う基本単価計算用に追加 by goto ---s
		call afSetKTanka(agstrSyainData(COL_SHAIN_KTAN,0), _	
						 xTankaT(COL_TANKAT_KTANKBN), _			
						 xTankaT(COL_TANKAT_KTANUP) ,_			
						 xKTanka )								
		'2005/04/25 基本単価UP設定,基本単価UP設定区分追加に伴う基本単価計算用に追加 by goto ---e
		
		'2005/04/25 基本単価UP設定,基本単価UP設定区分追加に伴う修正 by goto ---s
		'単価取得
	'	call afSetTanka(agstrSyainData(COL_SHAIN_KTAN,0),xTankaT,xTanka)
	'	call afSetTanka(xKTanka,xTankaT,xTanka)
		call afSetTanka(xKTanka, _
		                xTankaT, _
		                agstrSyainData(COL_SHAIN_UPKBN,0), _
		                xTankaT(COL_TANKAT_KTANKBN), _
		                xTankaT(COL_TANKAT_KTANUP), _
		                xTankaT(COL_TANKAT_TOKUTEIUP), _
		                xTanka)
		'2005/04/25 基本単価UP設定,基本単価UP設定区分追加に伴う修正 by goto ---e
	end if
	'単価開始時間1～4取得
	xTankaStaTime(0) = xTankaT(COL_TANKAT_TAN1S)
	xTankaStaTime(1) = xTankaT(COL_TANKAT_TAN2S)
	xTankaStaTime(2) = xTankaT(COL_TANKAT_TAN3S)
	xTankaStaTime(3) = xTankaT(COL_TANKAT_TAN4S)
	
	'実労働時間・単価1～4時間・残業時間・人件費の計算
	if cfGetJinkenhi(xTime_ST,_
					 xTime,_
					 xTanka,_
					 xTankaStaTime,_
					 cint(agstrSyainData(COL_SHAIN_KKINMU,0)),_
					 cint(agstrKintaiKData(COL_KINTAI_MARUKBN,0)),_
					 cint(agstrKintaiKData(COL_KINTAI_HASU,0)),_
	                 agintJinkenhi,_
	                 agintZangyo,_
	                 agintTankaTimes) then 
		call asErrorHTML(98)
		exit function
	end if

	agintJiturodo = 0
	for i = 0 to 3
		agintJiturodo = agintJiturodo + agintTankaTimes(i+1)
	next 

	afGetJinkenhi = true

end function
'2005/04/08 人件費計算用に追加 by goto ----------e
%>

<%
'2005/04/08 単価計算追加 by goto---------------s
function afSetTanka(inKTanka,inTanka(),inTekiyou,inKihonUpkbn,inKihonUp,inTokutei,ByRef ioTanka() ) 
'************************************************************************
'*  関数名　　: afSetTanka()
'*  版数　　　: 1.0.0
'*  機能概要　: 単価計算
'*  引数　　　:  inKTanka:基本単価
'                inTanka:M_単価時間設定から取得した単価情報,
'*				 inTekiyou:単価UP適用
'*				 inKihonUpkbn:基本単価UP設定区分
'*				 inKihonUp:基本単価UP設定
'*				 inTokutei:特定単価UP区分
'*				 ioTanka:単価(1～4)+残業単価
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2005/04/08 Ver 001 版数を001とする  by 後藤
'*  　　　　　: 2011/09/12 Rev 11.9.12 勤怠応援先人件費対応 by 橋本
'************************************************************************
Dim i
Dim xidx
Dim xidx2
Dim xTanka	'単価時間の項目数
Dim xblnTekiyou

on Error Resume next 

	xTanka = 4  '単価1～4で4つ
	xidx = COL_TANKAT_TAN1UP
	xidx2 = COL_TANKAT_TAN1KBN

	'初期値
	xblnTekiyou = false

	'M_社員の単価UP適用を確認
	select case cint(inTekiyou)
	'基本設定に準拠()
	case 0
		if cint(inTokutei) = 1 then
			xblnTekiyou = true
		end if	
	'単価UP適用
	case 1
		xblnTekiyou = true
	'単価UP適用しない
	case 2
	end select

	for i = 0 to 3
		'単価が設定されている時は基本UPを適用する
		if cint(ioTanka(4)) > 0 then
			'単価UP適用無し
			if xblnTekiyou = false then
				ioTanka(i) = ioTanka(i)
			'金額でUP
			elseif cint(inKihonUpkbn) = 0 then
				'単価が0円でない場合、UP適用
				If ccur(ioTanka(i)) <> 0 Then
					ioTanka(i) = ccur(ioTanka(i)) + ccur(inKihonUp)
				End If
			'率でUP
			elseif cint(inKihonUpkbn) = 1 then
				ioTanka(i) = ccur(ioTanka(i)) * (1 + ccur(inKihonUp))
			'適用無し
			else
				ioTanka(i) = ioTanka(i)
			end if
		'単価が設定されていない場合単価を計算する
		else
			'単価UP適用無し
'			if xblnTekiyou = false then
'				ioTanka(i) = inKTanka
			'金額でUP
'			elseif cint(inTanka(xidx2 + i)) = 0 then
			if cint(inTanka(xidx2 + i)) = 0 then
				'基本単価が0円でない場合、UP適用
				If ccur(inKTanka) <> 0 Then
					ioTanka(i) = ccur(inKTanka) + ccur(inTanka(xidx + i))
				End If
			'率でUP
			elseif cint(inTanka(xidx2 + i)) = 1 then
				ioTanka(i) = ccur(inKTanka) * (1 + ccur(inTanka(xidx + i)))
			'基本単価を適用		
			else
				ioTanka(i) = inKTanka
			end if
		end if 
	next

	'最後に残業単価を追加
	If inKTanka <> 0 Then
		'金額でUP
		if cint(inTanka(COL_TANKAT_ZANKBN)) = 0 then
			ioTanka(xTanka) = ccur(inTanka(COL_TANKAT_ZANUP))
		'率でUP
		elseif cint(inTanka(COL_TANKAT_ZANKBN)) = 1 then
			ioTanka(xTanka) = ccur(inKTanka) * ccur(inTanka(COL_TANKAT_ZANUP))
		end if
	Else
		ioTanka(xTanka) = 0
	End If

end function


'2005/04/08 単価計算追加 by goto---------------e
%>

<%
'2005/04/25 基本単価UP設定,基本単価UP設定区分追加に伴う基本単価計算用に追加 by goto---------------s
function afSetKTanka(inKTanka,inTankaKbn,inTankaUP,ByRef outTanka ) 
'************************************************************************
'*  関数名　　: afSetKTanka()
'*  版数　　　: 1.0.0
'*  機能概要　: 基本単価計算
'*  引数　　　:  inKTanka:基本単価
'*               inTankaKbn:基本単価UP設定区分,
'*				 inTankaUP:基本単価UP設定
'*				 outKTanka:計算後基本単価
'*            
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2005/04/25 Ver 001 版数を001とする  by 後藤
'*  　　　　　: 2011/09/12 Rev 11.9.12 勤怠応援先人件費対応 by 橋本
'************************************************************************

on Error Resume next 

afSetKTanka = false

'基本単価が0円でない場合、UP適用
If ccur(inKTanka) <> 0 Then
	'金額でUP
	if cint(inTankaKbn) = 0 then
			outTanka = ccur(inKTanka) + ccur(inTankaUP)
	'率でUP
	else
		outTanka = ccur(inKTanka) * (1 + ccur(inTankaUP))
	end if
End If

afSetKTanka = true

end function
'2005/04/25 基本単価UP設定,基本単価UP設定区分追加に伴う基本単価計算用に追加 by goto---------------e
%>

<%
'2005/04/08 M_単価時間設定取得用に追加 by goto ----------s
function afGetTankaTime(vMotoTenpoCd,vSakiTenpoCd) 
'************************************************************************
'*  関数名　　: afGetTankaTime()
'*  版数　　　: 5.3.9
'*  機能概要　: M_単価時間設定を取得
'*  引数　　　: vMotoTenpoCd:応援元店舗CD
'*  　　　　　: vSakiTenpoCd:応援先店舗CD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/04/08 Ver 001 版数を001とする by 後藤
'*            : 2006/01/25 Rev 7.1.25 時間給個別UP対応 by 香山
'************************************************************************
Dim xIdx				'ｶｳﾝﾀ
Dim xWhereFlg
Dim xStr

    afGetTankaTime = False   '戻値初期化
	xWhereFlg = 0
	
	'M_単価時間設定からデータ抽出
	
	xStr = "SELECT [業態CD], [店舗CD], [適用区分]"
	xStr = xStr & ", [単価1開始時間], [単価2開始時間], [単価3開始時間], [単価4開始時間]"
	xStr = xStr & ", [特殊日付FROM], [特殊日付TO] "
	xStr = xStr & ", [単価1UP設定区分], [単価2UP設定区分], [単価3UP設定区分], [単価4UP設定区分]"
	xStr = xStr & ", [単価1UP設定], [単価2UP設定], [単価3UP設定], [単価4UP設定]"
	xStr = xStr & ", [深夜区分1], [深夜区分2], [深夜区分3], [深夜区分4]"
	'2005/04/25 基本単価UP設定,基本単価UP設定区分追加 by goto ---------s
	xStr = xStr & ", [残業UP設定区分], [残業UP設定], [基本単価UP設定区分], [基本単価UP設定] "
	xStr = xStr & ", [特定単価UP区分] "
	'2005/04/25 基本単価UP設定,基本単価UP設定区分追加 by goto ---------e
	xStr = xStr & "FROM [M_単価時間設定]"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd 
	
	'店舗CD指定
	xStr = xStr & " AND 店舗CD IN (0" & "," &  vMotoTenpoCd & "," & vSakiTenpoCd & ")"
	
	xStr = xStr & " ORDER BY 業態CD DESC,店舗CD DESC,適用区分 DESC"

	select case cfMkArraySearchData(xStr,agintTankaTTotalData,agstrTankaTData,false)
	case SQL_NG
	'エラー
		'エラーログ
		call csOutputLogTxt(err.number, "afGetTankaTime(update.asp):" & err.Description & "【SQL】:" & xStr, "Error", "gbf010")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
		'検索データなし
		agintTankaTTotalData = 0
	end select

	afGetTankaTime = true	'戻値設定  
	
end function
'2005/04/08 M_単価時間設定取得用に追加 by goto ----------e
%>

<%
'2005/04/08 人件費計算用に追加 by goto ----------s
function afSetTankaTime(inTempcd,inGyotaicd,inDate,byRef outTankaT() ) 
'************************************************************************
'*  関数名　　: afSetTankaTime()
'*  版数　　　: 5.3.9
'*  機能概要　: 単価時間１～４取得
'*  引数　　　: inTempcd:店舗CD,inGyotaicd:業態CD,inDate:対象日付,outTankaT:単価時間設定情報
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2005/04/08 Ver 001 版数を001とする by 後藤
'*              2005/04/25 Ver.5.4.25 基本単価の算出に基本単価UP設定,基本単価UP設定区分を
'*                                    使用するように修正 by 後藤
'************************************************************************
Dim xIdx				'ｶｳﾝﾀ
Dim xIdx2				'ｶｳﾝﾀ

	on Error Resume next
    afSetTankaTime = False   '戻値初期化
	
	'変数の初期化
	Redim outTankaT(COL_TANKAT_LAST - 1)

	outTankaT(COL_TANKAT_GYOTAI)=inGyotaicd
	outTankaT(COL_TANKAT_TENPO)=inTempcd
	outTankaT(COL_TANKAT_TEKIKBN)=0
	outTankaT(COL_TANKAT_TAN1S)=""
	outTankaT(COL_TANKAT_TAN2S)=""
	outTankaT(COL_TANKAT_TAN3S)=""
	outTankaT(COL_TANKAT_TAN4S)=""
	outTankaT(COL_TANKAT_TOKUF)=""
	outTankaT(COL_TANKAT_TOKUT)=""
	outTankaT(COL_TANKAT_TAN1KBN)=1
	outTankaT(COL_TANKAT_TAN2KBN)=1
	outTankaT(COL_TANKAT_TAN3KBN)=1
	outTankaT(COL_TANKAT_TAN4KBN)=1
	outTankaT(COL_TANKAT_TAN1UP)=0
	outTankaT(COL_TANKAT_TAN2UP)=0
	outTankaT(COL_TANKAT_TAN3UP)=0
	outTankaT(COL_TANKAT_TAN4UP)=0
	outTankaT(COL_TANKAT_SINKBN1)=0
	outTankaT(COL_TANKAT_SINKBN2)=0
	outTankaT(COL_TANKAT_SINKBN3)=0
	outTankaT(COL_TANKAT_SINKBN4)=0
	outTankaT(COL_TANKAT_ZANKBN)=1
	outTankaT(COL_TANKAT_ZANUP)=0
	'2005/04/25 基本単価UP設定,基本単価UP設定区分追加 by goto ---------s
	outTankaT(COL_TANKAT_KTANKBN)=1
	outTankaT(COL_TANKAT_KTANUP)=0
	'2005/04/25 基本単価UP設定,基本単価UP設定区分追加 by goto ---------e
	'2007/01/25 特定単価UP区分を追加
	outTankaT(COL_TANKAT_TOKUTEIUP)=0

	'M_単価時間設定のデータが無い場合はM_勤怠基本から持ってくる(単価開始時間,深夜区分)
	if agintTankaTTotalData = 0 then
		outTankaT(COL_TANKAT_TAN1S) = agstrKintaiKData(COL_KINTAI_TAN1S,0)
		outTankaT(COL_TANKAT_TAN2S) = agstrKintaiKData(COL_KINTAI_TAN2S,0)
		outTankaT(COL_TANKAT_TAN3S) = agstrKintaiKData(COL_KINTAI_TAN3S,0)
		outTankaT(COL_TANKAT_TAN4S) = agstrKintaiKData(COL_KINTAI_TAN4S,0)
		outTankaT(COL_TANKAT_SINKBN1) = agstrKintaiKData(COL_KINTAI_SINKBN1,0)
		outTankaT(COL_TANKAT_SINKBN2) = agstrKintaiKData(COL_KINTAI_SINKBN2,0)
		outTankaT(COL_TANKAT_SINKBN3) = agstrKintaiKData(COL_KINTAI_SINKBN3,0)
		outTankaT(COL_TANKAT_SINKBN4) = agstrKintaiKData(COL_KINTAI_SINKBN4,0)
	end if
	
	
	'0:店舗検索、1:業態検索、2:企業検索
	for xIdx2 = 0 to 2
		
		for xIdx = 0 to agintTankaTTotalData - 1 
			
			'------------------------------------
			'店舗・業態・企業一致データ検索
			'------------------------------------
			
			
			if (xIdx2 = 0 and cstr(inTempcd) = cstr(agstrTankaTData(COL_TANKAT_TENPO,xIdx))) or _
			   (xIdx2 = 1 and cstr(inGyotaicd) = cstr(agstrTankaTData(COL_TANKAT_GYOTAI,xIdx)) and cstr(agstrTankaTData(COL_TANKAT_TENPO,xIdx)) = "0") or _
			   (xIdx2 = 2 and cstr(agstrTankaTData(COL_TANKAT_GYOTAI,xIdx)) = "0" and cstr(agstrTankaTData(COL_TANKAT_TENPO,xIdx)) = "0") then

			
				'ＳＰ３～１
				if agstrTankaTData(COL_TANKAT_TEKIKBN ,xIdx) >= "3" and _
					((agstrTankaTData(COL_TANKAT_TOKUF,xIdx) <= agstrTankaTData(COL_TANKAT_TOKUT,xIdx) and _
						agstrTankaTData(COL_TANKAT_TOKUF,xIdx) <= mid(inDate,6,5) and mid(inDate,6,5) <= agstrTankaTData(COL_TANKAT_TOKUT,xIdx)) _
					or (agstrTankaTData(COL_TANKAT_TOKUF,xIdx) > agstrTankaTData(COL_TANKAT_TOKUT,xIdx) and _
						( agstrTankaTData(COL_TANKAT_TOKUF,xIdx) <= mid(inDate,6,5) or mid(inDate,6,5) <= agstrTankaTData(COL_TANKAT_TOKUT,xIdx))) ) then
					
					outTankaT(COL_TANKAT_TEKIKBN)=agstrTankaTData(COL_TANKAT_TEKIKBN,xIdx)
					outTankaT(COL_TANKAT_TAN1S)=agstrTankaTData(COL_TANKAT_TAN1S,xIdx)
					outTankaT(COL_TANKAT_TAN2S)=agstrTankaTData(COL_TANKAT_TAN2S,xIdx)
					outTankaT(COL_TANKAT_TAN3S)=agstrTankaTData(COL_TANKAT_TAN3S,xIdx)
					outTankaT(COL_TANKAT_TAN4S)=agstrTankaTData(COL_TANKAT_TAN4S,xIdx)
					outTankaT(COL_TANKAT_TOKUF)=agstrTankaTData(COL_TANKAT_TOKUF,xIdx)
					outTankaT(COL_TANKAT_TOKUT)=agstrTankaTData(COL_TANKAT_TOKUT,xIdx)
					outTankaT(COL_TANKAT_TAN1KBN)=agstrTankaTData(COL_TANKAT_TAN1KBN,xIdx)
					outTankaT(COL_TANKAT_TAN2KBN)=agstrTankaTData(COL_TANKAT_TAN2KBN,xIdx)
					outTankaT(COL_TANKAT_TAN3KBN)=agstrTankaTData(COL_TANKAT_TAN3KBN,xIdx)
					outTankaT(COL_TANKAT_TAN4KBN)=agstrTankaTData(COL_TANKAT_TAN4KBN,xIdx)
					outTankaT(COL_TANKAT_TAN1UP)=agstrTankaTData(COL_TANKAT_TAN1UP,xIdx)
					outTankaT(COL_TANKAT_TAN2UP)=agstrTankaTData(COL_TANKAT_TAN2UP,xIdx)
					outTankaT(COL_TANKAT_TAN3UP)=agstrTankaTData(COL_TANKAT_TAN3UP,xIdx)
					outTankaT(COL_TANKAT_TAN4UP)=agstrTankaTData(COL_TANKAT_TAN4UP,xIdx)
					outTankaT(COL_TANKAT_SINKBN1)=agstrTankaTData(COL_TANKAT_SINKBN1,xIdx)
					outTankaT(COL_TANKAT_SINKBN2)=agstrTankaTData(COL_TANKAT_SINKBN2,xIdx)
					outTankaT(COL_TANKAT_SINKBN3)=agstrTankaTData(COL_TANKAT_SINKBN3,xIdx)
					outTankaT(COL_TANKAT_SINKBN4)=agstrTankaTData(COL_TANKAT_SINKBN4,xIdx)
					outTankaT(COL_TANKAT_ZANKBN)=agstrTankaTData(COL_TANKAT_ZANKBN,xIdx)
					outTankaT(COL_TANKAT_ZANUP)=agstrTankaTData(COL_TANKAT_ZANUP,xIdx)
					'2005/04/25 基本単価UP設定,基本単価UP設定区分追加 by goto ---------s
					outTankaT(COL_TANKAT_KTANKBN) = agstrTankaTData(COL_TANKAT_KTANKBN,xIdx)
					outTankaT(COL_TANKAT_KTANUP) = agstrTankaTData(COL_TANKAT_KTANUP,xIdx)
					'2005/04/25 基本単価UP設定,基本単価UP設定区分追加 by goto ---------e
					'2007/01/25 特定単価UP区分を追加
					outTankaT(COL_TANKAT_TOKUTEIUP) = agstrTankaTData(COL_TANKAT_TOKUTEIUP,xIdx)

					afSetTankaTime = true   '戻値初期化
					exit function

				'日曜日・祝日
				elseif agstrTankaTData(COL_TANKAT_TEKIKBN,xIdx) = "2" and _
					   ( weekday(inDate) = vbSunday or agstrSyainData(COL_SHAIN_SHUKU,0) <> "" ) then 
					
					outTankaT(COL_TANKAT_TEKIKBN)=agstrTankaTData(COL_TANKAT_TEKIKBN,xIdx)
					outTankaT(COL_TANKAT_TAN1S)=agstrTankaTData(COL_TANKAT_TAN1S,xIdx)
					outTankaT(COL_TANKAT_TAN2S)=agstrTankaTData(COL_TANKAT_TAN2S,xIdx)
					outTankaT(COL_TANKAT_TAN3S)=agstrTankaTData(COL_TANKAT_TAN3S,xIdx)
					outTankaT(COL_TANKAT_TAN4S)=agstrTankaTData(COL_TANKAT_TAN4S,xIdx)
					outTankaT(COL_TANKAT_TOKUF)=agstrTankaTData(COL_TANKAT_TOKUF,xIdx)
					outTankaT(COL_TANKAT_TOKUT)=agstrTankaTData(COL_TANKAT_TOKUT,xIdx)
					outTankaT(COL_TANKAT_TAN1KBN)=agstrTankaTData(COL_TANKAT_TAN1KBN,xIdx)
					outTankaT(COL_TANKAT_TAN2KBN)=agstrTankaTData(COL_TANKAT_TAN2KBN,xIdx)
					outTankaT(COL_TANKAT_TAN3KBN)=agstrTankaTData(COL_TANKAT_TAN3KBN,xIdx)
					outTankaT(COL_TANKAT_TAN4KBN)=agstrTankaTData(COL_TANKAT_TAN4KBN,xIdx)
					outTankaT(COL_TANKAT_TAN1UP)=agstrTankaTData(COL_TANKAT_TAN1UP,xIdx)
					outTankaT(COL_TANKAT_TAN2UP)=agstrTankaTData(COL_TANKAT_TAN2UP,xIdx)
					outTankaT(COL_TANKAT_TAN3UP)=agstrTankaTData(COL_TANKAT_TAN3UP,xIdx)
					outTankaT(COL_TANKAT_TAN4UP)=agstrTankaTData(COL_TANKAT_TAN4UP,xIdx)
					outTankaT(COL_TANKAT_SINKBN1)=agstrTankaTData(COL_TANKAT_SINKBN1,xIdx)
					outTankaT(COL_TANKAT_SINKBN2)=agstrTankaTData(COL_TANKAT_SINKBN2,xIdx)
					outTankaT(COL_TANKAT_SINKBN3)=agstrTankaTData(COL_TANKAT_SINKBN3,xIdx)
					outTankaT(COL_TANKAT_SINKBN4)=agstrTankaTData(COL_TANKAT_SINKBN4,xIdx)
					outTankaT(COL_TANKAT_ZANKBN)=agstrTankaTData(COL_TANKAT_ZANKBN,xIdx)
					outTankaT(COL_TANKAT_ZANUP)=agstrTankaTData(COL_TANKAT_ZANUP,xIdx)
					'2005/04/25 基本単価UP設定,基本単価UP設定区分追加 by goto ---------s
					outTankaT(COL_TANKAT_KTANKBN) = agstrTankaTData(COL_TANKAT_KTANKBN,xIdx)
					outTankaT(COL_TANKAT_KTANUP) = agstrTankaTData(COL_TANKAT_KTANUP,xIdx)
					'2005/04/25 基本単価UP設定,基本単価UP設定区分追加 by goto ---------e
					'2007/01/25 特定単価UP区分を追加
					outTankaT(COL_TANKAT_TOKUTEIUP) = agstrTankaTData(COL_TANKAT_TOKUTEIUP,xIdx)

					afSetTankaTime = true   '戻値初期化
					exit function

				'土曜日
				elseif agstrTankaTData(COL_TANKAT_TEKIKBN,xIdx) = "1" and weekday(inDate) = vbSaturday then
					
					outTankaT(COL_TANKAT_TEKIKBN)=agstrTankaTData(COL_TANKAT_TEKIKBN,xIdx)
					outTankaT(COL_TANKAT_TAN1S)=agstrTankaTData(COL_TANKAT_TAN1S,xIdx)
					outTankaT(COL_TANKAT_TAN2S)=agstrTankaTData(COL_TANKAT_TAN2S,xIdx)
					outTankaT(COL_TANKAT_TAN3S)=agstrTankaTData(COL_TANKAT_TAN3S,xIdx)
					outTankaT(COL_TANKAT_TAN4S)=agstrTankaTData(COL_TANKAT_TAN4S,xIdx)
					outTankaT(COL_TANKAT_TOKUF)=agstrTankaTData(COL_TANKAT_TOKUF,xIdx)
					outTankaT(COL_TANKAT_TOKUT)=agstrTankaTData(COL_TANKAT_TOKUT,xIdx)
					outTankaT(COL_TANKAT_TAN1KBN)=agstrTankaTData(COL_TANKAT_TAN1KBN,xIdx)
					outTankaT(COL_TANKAT_TAN2KBN)=agstrTankaTData(COL_TANKAT_TAN2KBN,xIdx)
					outTankaT(COL_TANKAT_TAN3KBN)=agstrTankaTData(COL_TANKAT_TAN3KBN,xIdx)
					outTankaT(COL_TANKAT_TAN4KBN)=agstrTankaTData(COL_TANKAT_TAN4KBN,xIdx)
					outTankaT(COL_TANKAT_TAN1UP)=agstrTankaTData(COL_TANKAT_TAN1UP,xIdx)
					outTankaT(COL_TANKAT_TAN2UP)=agstrTankaTData(COL_TANKAT_TAN2UP,xIdx)
					outTankaT(COL_TANKAT_TAN3UP)=agstrTankaTData(COL_TANKAT_TAN3UP,xIdx)
					outTankaT(COL_TANKAT_TAN4UP)=agstrTankaTData(COL_TANKAT_TAN4UP,xIdx)
					outTankaT(COL_TANKAT_SINKBN1)=agstrTankaTData(COL_TANKAT_SINKBN1,xIdx)
					outTankaT(COL_TANKAT_SINKBN2)=agstrTankaTData(COL_TANKAT_SINKBN2,xIdx)
					outTankaT(COL_TANKAT_SINKBN3)=agstrTankaTData(COL_TANKAT_SINKBN3,xIdx)
					outTankaT(COL_TANKAT_SINKBN4)=agstrTankaTData(COL_TANKAT_SINKBN4,xIdx)
					outTankaT(COL_TANKAT_ZANKBN)=agstrTankaTData(COL_TANKAT_ZANKBN,xIdx)
					outTankaT(COL_TANKAT_ZANUP)=agstrTankaTData(COL_TANKAT_ZANUP,xIdx)
					'2005/04/25 基本単価UP設定,基本単価UP設定区分追加 by goto ---------s
					outTankaT(COL_TANKAT_KTANKBN) = agstrTankaTData(COL_TANKAT_KTANKBN,xIdx)
					outTankaT(COL_TANKAT_KTANUP) = agstrTankaTData(COL_TANKAT_KTANUP,xIdx)
					'2005/04/25 基本単価UP設定,基本単価UP設定区分追加 by goto ---------e
					'2007/01/25 特定単価UP区分を追加
					outTankaT(COL_TANKAT_TOKUTEIUP) = agstrTankaTData(COL_TANKAT_TOKUTEIUP,xIdx)

					afSetTankaTime = true   '戻値初期化
					exit function

				'平日
				elseif agstrTankaTData(COL_TANKAT_TEKIKBN,xIdx) = "0" then
					
					outTankaT(COL_TANKAT_TEKIKBN)=agstrTankaTData(COL_TANKAT_TEKIKBN,xIdx)
					outTankaT(COL_TANKAT_TAN1S)=agstrTankaTData(COL_TANKAT_TAN1S,xIdx)
					outTankaT(COL_TANKAT_TAN2S)=agstrTankaTData(COL_TANKAT_TAN2S,xIdx)
					outTankaT(COL_TANKAT_TAN3S)=agstrTankaTData(COL_TANKAT_TAN3S,xIdx)
					outTankaT(COL_TANKAT_TAN4S)=agstrTankaTData(COL_TANKAT_TAN4S,xIdx)
					outTankaT(COL_TANKAT_TOKUF)=agstrTankaTData(COL_TANKAT_TOKUF,xIdx)
					outTankaT(COL_TANKAT_TOKUT)=agstrTankaTData(COL_TANKAT_TOKUT,xIdx)
					outTankaT(COL_TANKAT_TAN1KBN)=agstrTankaTData(COL_TANKAT_TAN1KBN,xIdx)
					outTankaT(COL_TANKAT_TAN2KBN)=agstrTankaTData(COL_TANKAT_TAN2KBN,xIdx)
					outTankaT(COL_TANKAT_TAN3KBN)=agstrTankaTData(COL_TANKAT_TAN3KBN,xIdx)
					outTankaT(COL_TANKAT_TAN4KBN)=agstrTankaTData(COL_TANKAT_TAN4KBN,xIdx)
					outTankaT(COL_TANKAT_TAN1UP)=agstrTankaTData(COL_TANKAT_TAN1UP,xIdx)
					outTankaT(COL_TANKAT_TAN2UP)=agstrTankaTData(COL_TANKAT_TAN2UP,xIdx)
					outTankaT(COL_TANKAT_TAN3UP)=agstrTankaTData(COL_TANKAT_TAN3UP,xIdx)
					outTankaT(COL_TANKAT_TAN4UP)=agstrTankaTData(COL_TANKAT_TAN4UP,xIdx)
					outTankaT(COL_TANKAT_SINKBN1)=agstrTankaTData(COL_TANKAT_SINKBN1,xIdx)
					outTankaT(COL_TANKAT_SINKBN2)=agstrTankaTData(COL_TANKAT_SINKBN2,xIdx)
					outTankaT(COL_TANKAT_SINKBN3)=agstrTankaTData(COL_TANKAT_SINKBN3,xIdx)
					outTankaT(COL_TANKAT_SINKBN4)=agstrTankaTData(COL_TANKAT_SINKBN4,xIdx)
					outTankaT(COL_TANKAT_ZANKBN)=agstrTankaTData(COL_TANKAT_ZANKBN,xIdx)
					outTankaT(COL_TANKAT_ZANUP)=agstrTankaTData(COL_TANKAT_ZANUP,xIdx)
					'2005/04/25 基本単価UP設定,基本単価UP設定区分追加 by goto ---------s
					outTankaT(COL_TANKAT_KTANKBN) = agstrTankaTData(COL_TANKAT_KTANKBN,xIdx)
					outTankaT(COL_TANKAT_KTANUP) = agstrTankaTData(COL_TANKAT_KTANUP,xIdx)
					'2005/04/25 基本単価UP設定,基本単価UP設定区分追加 by goto ---------e
					'2007/01/25 特定単価UP区分を追加
					outTankaT(COL_TANKAT_TOKUTEIUP) = agstrTankaTData(COL_TANKAT_TOKUTEIUP,xIdx)

					afSetTankaTime = true   '戻値初期化
					exit function

				end if
			
			end if

		next
	next 
	
end function
'2005/04/08 人件費計算用に追加 by goto ----------e

%>


<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML(apintError) 
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/24 Ver 001 版数を001とする  by 田中
'*              2005/04/08 Ver 5.4.8 エラーに応援データ計算エラーを追加 by 後藤
'*            : 2005/09/10 Rev5.9.10 勤怠締制御機能追加対応 by 安倍
'*            : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
	
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case apintError
	case 0
		apstrMsg = "該当する社員が存在しませんでした"
	case 1
		apstrMsg = "店舗マスタに必要なデータが存在しませんでした"
	case 2
		apstrMsg = "部署マスタに必要なデータが存在しませんでした"
	case 3,4
		apstrMsg = "「" & agstrDate & "」の勤務区分が出勤ではありません"	
'	case 4
'		apstrMsg = "勤務区分が出勤ではありません"
	case 5
		apstrMsg = "社員コード「" & aglngSyainCd & "」・<br>"
		apstrMsg = apstrMsg & "年月日「" & agstrDate & "」・開始時間「" & agstrKaisi & "」は既に登録済みです"
	case 6
		apstrMsg = "社員コード「" & aglngSyainCd & "」・<br>"
		apstrMsg = apstrMsg & "年月日「" & agstrDate & "」・開始時間「" & agstrKaisi & "」は、"
		apstrMsg = apstrMsg & "データが削除されています"
	case 7
		apstrMsg = "勤怠基本マスタに日付切替時刻が設定されていませんでした"
	case 8
		apstrMsg = "出勤時間「" & agstrSyukkin & "」と退勤時間「" & agstrTaikin & "」の間の時間を入力してください"
	case 9
		apstrMsg = "営業開始時刻を越える入力は2回に分けて入力してください"
	case 10
		apstrMsg = "社員コード「" & aglngSyainCd & "」・"
		apstrMsg = apstrMsg & "年月日「" & agstrDate & "」の<br>応援時間が重複しています"
	case 11
		apstrMsg = "登録に失敗しました"
	case 12
		apstrMsg = "更新に失敗しました"
	case 13
		apstrMsg = "削除に失敗しました"			
	case 14
		apstrMsg = "勤怠Ｆのデータが正しくありません"			
	case 15
		apstrMsg = "エラーデータのみ表示時は登録はできません"			
	case 16
		apstrMsg = "勤怠Fの更新に失敗しました"
	case 17
		apstrMsg = "『" & left(agstrGetudo,4) & "年" & right(agstrGetudo,2) & "月度』は締済です。データは入力できません"
	case 18
		apstrMsg = "社員マスタに必要なデータが存在しませんでした"
	'2005/04/27 追加 by goto -----s
	case 19
		apstrMsg = "「" & agstrDate & "」の労働時間が0です"	
	'2005/04/27 追加 by goto -----e

	'2005/04/25 追加 by goto -----s
	case 20
		apstrMsg = "「" & agstrDate & "」は 「" & agstrSyainData(COL_SHAIN_TENPONOWNM,0) & "」店に所属しています。"
	case 21
		apstrMsg = " 勤怠ファイルに登録されている店舗と応援元の店舗が不一致です。"
	'2005/04/25 追加 by goto -----e
'' add-sta 2005/09/09 by H.Abe Rev5.9.10
	Case 22
		apstrMsg = "『" & left(agstrDate,4) & "年" & Mid(agstrDate,6,2) & "月" & right(agstrDate,2) & "日』は締制御済です。データは入力できません"
	Case 23
		apstrMsg = "勤怠基本マスタに必要なデータが存在しませんでした"
'' add-end 2005/09/09 by H.Abe Rev5.9.10

	'2004/04/08 追加 by goto------s
	case 98
		apstrMsg = "応援データの計算でエラーが発生しました"
	'2004/04/08 追加 by goto------e
	case 99
		apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select
	

%>
<script language="javascript">
<!--
    CommandRedrawOK();
//-->
</script>
	<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg %><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
	
<%
end sub
%>

<!-- add-sta 2005/09/09 by H.Abe Rev5.9.10 -->
<%
Function afCheckKintaiShimeSeigyo(apintTenpoCd)
'************************************************************************
'*  関数名　　: Function afCheckKintaiShimeSeigyo()
'*  版数　　　: 001
'*  機能概要　: 勤怠締制御判定
'*  引数　　　: apintTenpoCd   : 応援先店舗CD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/09/09 Rev5.9.10 版数を001とする  by 安倍
'************************************************************************
	Dim xSql
	Dim xCount
	Dim xTempTbl()
	Dim xStartDate
	Dim xEndDate
	Dim xShimebi			' 締日
	DIm xGetudoFlg				' 月度ﾌﾗｸﾞ
	Dim xShimeNengetu		' 締年月度
	Dim xKubun				' 区分
	Dim xNissu				' 日数
	Dim xHiduke				' 日付

	afCheckKintaiShimeSeigyo = False

	' 締日取得クエリを作成
	If agintSyainKbn = "" Or agintSyainKbn = "0" Or agintSyainKbn = "2" Then
		' 社員もしくは全員が選択されているならば
		xSql = "SELECT 締日, 月度ﾌﾗｸﾞ FROM M_勤怠基本"
		xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	Else
		' PAが選択されているならば
		xSql = "SELECT 締日PA, 月度ﾌﾗｸﾞ FROM M_勤怠基本"
		xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	End If
	' クエリを実行
	Select Case cfMkArraySearchData(xSql, xCount, xTempTbl, False)
		Case SQL_NG
			' DBエラー発生
			'エラーログ
			call csOutputLogTxt(err.number, "afCheckKintaiShimeSeigyo(update.asp):" & err.Description & "【SQL】:" & xSql, "Error", "gbf010")
			Call asErrorHTML(99)
			' データベース接続解除
			Call cfCloseDatabase
			Exit Function
		Case SQL_SUCCESS
			' 取得した締日, 月度ﾌﾗｸﾞを保持
			xShimebi = xTempTbl(0,0)
			xGetudoFlg  = xTempTbl(1,0)
		Case SQL_DATA_NONE
			' 該当データ無し
			Call asErrorHTML(23)
			' データベース接続解除
			Call cfCloseDatabase
			Exit Function
	End Select

	' 締年月度取得クエリを作成
	If agintSyainKbn = "" Or agintSyainKbn = "0" Or agintSyainKbn = "2" Then
		' 社員もしくは全員が選択されているならば
		xSql = "SELECT 店舗CD, 締年月度 FROM "
		xSql = xSql & " (SELECT 店舗CD, 締年月度 "
		xSql = xSql & " FROM B_勤怠締F "
		xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & " AND	店舗CD = 0 "
		xSql = xSql & " UNION SELECT 店舗CD, 締年月度 "
		xSql = xSql & " FROM B_勤怠締F "
		xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & " AND	店舗CD = " & apintTenpoCd
		xSql = xSql & " ) AS WK_B_勤怠締F "
		xSql = xSql & " ORDER BY 店舗CD ASC"
	Else
		' PAが選択されているならば
		xSql = "SELECT 店舗CD, 締年月度PA FROM "
		xSql = xSql & " (SELECT 店舗CD, 締年月度PA "
		xSql = xSql & " FROM B_勤怠締F "
		xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & " AND	店舗CD = 0 "
		xSql = xSql & " UNION SELECT 店舗CD, 締年月度PA "
		xSql = xSql & " FROM B_勤怠締F "
		xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & " AND	店舗CD = " & apintTenpoCd
		xSql = xSql & " ) AS WK_B_勤怠締F "
		xSql = xSql & " ORDER BY 店舗CD ASC"
	End If
	' クエリを実行
	Select Case cfMkArraySearchData(xSql, xCount, xTempTbl, False)
		Case SQL_NG
			' DBエラー発生
			'エラーログ
			call csOutputLogTxt(err.number, "afCheckKintaiShimeSeigyo(update.asp):" & err.Description & "【SQL】:" & xSql, "Error", "gbf010")
			Call asErrorHTML(99)
			' データベース接続解除
			Call cfCloseDatabase
			Exit Function
		Case SQL_SUCCESS
			' 取得した締年月度を取得
			' ※ 指定店舗CDでみつかればその店舗CDでの締年月度を取得
			'    見つからなければ本部(店舗CD = 0)での締年月度を取得
			xShimeNengetu = Trim(xTempTbl(1,xCount - 1))

			' 指定店舗CDの締年月度に値が設定されていなければ
			If xCount > 1 And (xShimeNengetu = "" Or IsNull(xShimeNengetu)) Then
				' 本部の締年月度を取得
				xShimeNengetu = xTempTbl(1,0)
			End If
				
			' 取得した締年月度に値が設定されていなければ
			If xShimeNengetu = "" Or IsNull(xShimeNengetu) Then
				' 現在年月を取得
			'	xShimeNengetu = Format(now, "yyyy/mm")
			End If
		Case SQL_DATA_NONE
			' 該当データがなかったので現在年月を取得
		'	xShimeNengetu = Format(now, "yyyy/mm")
	End Select

	' 勤怠制御情報取得クエリを作成
	xSql = "SELECT 区分, 日数, 日付 FROM M_勤怠ｺﾝﾄﾛｰﾙ"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & " AND (店舗CD = " & apintTenpoCd & " OR 店舗CD = 0)"
	If agintSyainKbn = "" Or agintSyainKbn = "0" Or agintSyainKbn = "2" Then
		' 社員もしくは全員が選択されているならば
		xSql = xSql & " AND PA識別ﾌﾗｸﾞ = 0"
	Else
		' PAが選択されているならば
		xSql = xSql & " AND PA識別ﾌﾗｸﾞ = 1"
	End If
	xSql = xSql & " ORDER BY 店舗CD DESC"
	' クエリを実行
	Select Case cfMkArraySearchData(xSql, xCount, xTempTbl, False)
		Case SQL_NG
			' DBエラー発生
			'エラーログ
			call csOutputLogTxt(err.number, "afCheckKintaiShimeSeigyo(update.asp):" & err.Description & "【SQL】:" & xSql, "Error", "gbf010")
			Call asErrorHTML(99)
			' データベース接続解除
			Call cfCloseDatabase
			Exit Function
		Case SQL_SUCCESS
			' 取得した区分、日数、日付を保持
			xKubun = xTempTbl(0,0)
			xNissu = xTempTbl(1,0)
			xHiduke = xTempTbl(2,0)
		Case SQL_DATA_NONE
			' 該当無しの場合は区分を"勤怠締日"に設定
			xKubun = "0"
	End Select

	' 制御方法に"日数"が指定されているならば
	If xKubun = "1" Then
		' 現在日付から日数分前の日付の翌日から締制御対象外
		xShimebi = Format(DateAdd("d", -1 * (CInt(xNissu)) + 1, now), "yyyy/mm/dd")
	' 制御方法に"日付"が指定されているならば
	ElseIf xKubun = "2" Then
		' 勤怠ｺﾝﾄﾛｰﾙマスタから取得した"日付"の翌日から締制御対象外
		xShimebi = Format(DateAdd("d", 1, xHiduke), "yyyy/mm/dd")
	' 制御方法が"勤怠締日"
	Else
		if xShimeNengetu="" then
			xShimebi=""
		else
			' 締年月度、締日、月度ﾌﾗｸﾞから締開始日と締終了日を取得
			Call csGetGetudoDate(xShimeNengetu, xShimebi, xGetudoFlg, xStartDate, xEndDate)

			' 締終了日の翌日から締制御対象外
			xShimebi = Format(DateAdd("d", 1, xEndDate), "yyyy/mm/dd")
		end if
	End If

	' 求められた締制御対象外日付と選択された年月日を比較
	If agstrDate < xShimebi Then
		' 選択年月日が締制御対象日付内
		Call asErrorHTML(22)
		' データベース接続解除
		Call cfCloseDatabase
		Exit Function
	End If

	afCheckKintaiShimeSeigyo = True
End Function
%>
<!-- add-end 2005/09/09 by H.Abe Rev5.9.10 -->
<%
Function afSelectOuenF()
'************************************************************************
'*  関数名　　: Function afSelectOuenF()
'*  機能概要　: B_応援Fデータ取得
'*  引数　　　: 
'*  戻り値　　: True(成功),False(失敗)
'*  備考　　　:
'*　更新履歴　: 2011/09/12 Rev 11.9.12 勤怠応援先人件費対応 by 橋本
'************************************************************************
	Dim xSql
	
	afSelectOuenF = False
	
	xSql = "SELECT 応援開始時間,応援終了時間,店舗CD"
	xSql = xSql & " FROM B_応援F"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & " AND 社員CD = " & aglngSyainCd
	xSql = xSql & " AND 年月日 = '" & agstrDate & "'"
	xSql = xSql & " AND 応援開始時間 <> '" & Request("hidDefTime") & "'"
	xSql = xSql & " ORDER BY 応援開始時間"
	
	Select Case cfMkArraySearchData(xSql,agIntOuenDataCnt,agArrOuenData,False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afSelectOuenF(update.asp):" & err.Description & "【SQL】:" & xSql, "Error", "gbf010")
		Call asErrorHTML(99)
		Exit Function
	End Select
	
	afSelectOuenF = True
	
End Function

Function afSelectKintaiJinkenhiF()
'************************************************************************
'*  関数名　　: Function afSelectKintaiJinkenhiF()
'*  機能概要　: B_勤怠人件費Fデータ取得
'*  引数　　　: 
'*  戻り値　　: True(成功),False(失敗)
'*  備考　　　:
'*　更新履歴　: 2011/09/12 Rev 11.9.12 勤怠応援先人件費対応 by 橋本
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xArrData()
	
	afSelectKintaiJinkenhiF = False
	
	xSql = "SELECT 勤怠自店舗人件費,勤怠自店舗単価1時間,勤怠自店舗単価2時間,勤怠自店舗単価3時間,勤怠自店舗単価4時間,"
	xSql = xSql & " 勤怠自店舗単価1残業時間,勤怠自店舗単価2残業時間,勤怠自店舗単価3残業時間,勤怠自店舗単価4残業時間,"
	xSql = xSql & " 勤怠自店舗深夜時間,勤怠自店舗深夜残業時間"
	xSql = xSql & " FROM B_勤怠人件費F"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & " AND 社員CD = " & aglngSyainCd
	xSql = xSql & " AND 年月日 = '" & agstrDate & "'"
	
	Select Case cfMkArraySearchData(xSql,xCnt,xArrData,False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afSelectKintaiJinkenhiF(update.asp):" & err.Description & "【SQL】:" & xSql, "Error", "gbf010")
		Call asErrorHTML(99)
		Exit Function
	Case SQL_DATA_NONE
		If Not afGetKintaiF() Then
			Call asErrorHTML(0)
			Exit Function
		End If
	Case SQL_SUCCESS
		agintJinkenhi   = xArrData(0,0)
		agintTankaTimes(1)  = xArrData(1,0)
		agintTankaTimes(2)  = xArrData(2,0)
		agintTankaTimes(3)  = xArrData(3,0)
		agintTankaTimes(4)  = xArrData(4,0)
		apZanTime(1)    = xArrData(5,0)
		apZanTime(2)    = xArrData(6,0)
		apZanTime(3)    = xArrData(7,0)
		apZanTime(4)    = xArrData(8,0)
		apSinyaTimes    = xArrData(9,0)
		apSinyaZanTimes = xArrData(10,0)
	End Select

	afSelectKintaiJinkenhiF = True
	
End Function

Function afGetKintaiF()
'************************************************************************
'*  関数名　　: Function afGetKintaiF()
'*  機能概要　: B_勤怠Fデータ取得
'*  引数　　　: 
'*  戻り値　　: True(成功),False(失敗)
'*  備考　　　: 
'*　更新履歴　: 2011/09/12 Rev 11.9.12 勤怠応援先人件費対応 by 橋本
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xArrData()
	
	afGetKintaiF = False
	
	xSql = "SELECT 実労働時間,単価1時間,単価2時間,単価3時間,単価4時間,"
	xSql = xSql & "単価1残業時間,単価2残業時間,単価3残業時間,単価4残業時間,人件費,"
	xSql = xSql & "深夜時間,深夜残業時間"
	xSql = xSql & " FROM B_勤怠F"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & " AND 社員CD = " & aglngSyainCd
	xSql = xSql & " AND 年月日 = '" & agstrDate & "'"

	Select Case cfMkArraySearchData(xSql,xCnt,xArrData,False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetKintaiF(update.asp):" & err.Description & "【SQL】:" & xSql, "Error", "gbf010")
		Call asErrorHTML(99)
		Exit Function
	Case SQL_DATA_NONE
		Call asErrorHTML(0)
		Exit Function
	End Select
	
	agintJiturodo      = xArrData(0,0)
	agintTankaTimes(1) = xArrData(1,0)
	agintTankaTimes(2) = xArrData(2,0)
	agintTankaTimes(3) = xArrData(3,0)
	agintTankaTimes(4) = xArrData(4,0)
	apZanTime(1)       = xArrData(5,0)
	apZanTime(2)       = xArrData(6,0)
	apZanTime(3)       = xArrData(7,0)
	apZanTime(4)       = xArrData(8,0)
	agintJinkenhi      = xArrData(9,0)
	apSinyaTimes	   = xArrData(10,0)
	apSinyaZanTimes    = xArrData(11,0)
	
	afGetKintaiF = True
	
End Function 

Function afGetGyotaiCd(vTenpoCd,rGyotaiCd)
'************************************************************************
'*  関数名　　: Function afGetGyotaiCd()
'*  機能概要　: 業態CD取得(応援先店舗)
'*  引数　　　: vTenpoCd:店舗CD
'*  戻り値　　: True(成功),False(失敗)
'*  備考　　　: 
'*　更新履歴　: 2011/09/12 Rev 11.9.12 勤怠応援先人件費対応 by 橋本
'************************************************************************
	Dim xSql
	
	afGetGyotaiCd = False
	
	xSql = "SELECT 業態CD"
	xSql = xSql & " FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & " AND 店舗CD = " & vTenpoCd
	
	Select Case cfGetSearchData(xSql,rGyotaiCd,False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetGyotaiCd(update.asp):" & err.Description & "【SQL】:" & xSql, "Error", "gbf010")
		Exit Function
	Case SQL_DATA_NONE
		Exit Function
	End Select
	
	afGetGyotaiCd = True

End Function

Function afGetJiturodo()
'************************************************************************
'*  関数名　　: Function afGetJiturodo()
'*  機能概要　: B_勤怠Fの実労働時間取得
'*  引数　　　: 
'*  戻り値　　: True(成功),False(失敗)
'*  備考　　　: 
'*　更新履歴　: 2011/09/12 Rev 11.9.12 勤怠応援先人件費対応 by 橋本
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xArrData()
	
	afGetJiturodo = False
	
	xSql = "SELECT 実労働時間"
	xSql = xSql & " FROM B_勤怠F"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & " AND 社員CD = " & aglngSyainCd
	xSql = xSql & " AND 年月日 = '" & agstrDate & "'"

	Select Case cfMkArraySearchData(xSql,xCnt,xArrData,False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetKintaiF(update.asp):" & err.Description & "【SQL】:" & xSql, "Error", "gbf010")
		Call asErrorHTML(99)
		Exit Function
	Case SQL_DATA_NONE
		Call asErrorHTML(0)
		Exit Function
	End Select
	
	agintKintaiJiturodo = xArrData(0,0)
		
	afGetJiturodo = True
	
End Function 
%>


