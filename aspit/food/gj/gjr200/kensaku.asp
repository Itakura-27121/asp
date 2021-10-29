<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->

<%
'************************************************************************
'*  ファイル名  : kensaku.asp
'*  機能概要    : 検索画面
'*  備考        :
'*  更新履歴    : 2009/02/09 Ver 001 版数を001とする  by 土井
'*              : 2009/10/23 Ver 002 出力順・出力対象選択を追加、帳票への備考出力を追加  by 鈴木
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">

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
	
	if (afTaishobiChk()==false) {	//対象日チェック
		return false;
	}
	if (afCompNameChk()==false) {	//会社名チェック
		return false;
	}
	// 出力対象チェック 2009/10/23追加 By 鈴木
	if ((document.frmKensaku.chkOutput.checked == false) && (document.frmKensaku.chkOutputHikae.checked == false)) {
		alert('出力対象を一つ以上選択して下さい');
		return false;
	}
	
	return true;
}
//対象日チェック
function afTaishobiChk()
{
	//日付の妥当性チェック
	<% csChkDate "document.frmKensaku.TaishoFrom_Year","document.frmKensaku.TaishoFrom_Month","document.frmKensaku.TaishoFrom_Day" %>
	<% csChkDate "document.frmKensaku.TaishoTo_Year","document.frmKensaku.TaishoTo_Month","document.frmKensaku.TaishoTo_Day" %>
	//大小比較チェック
	<% csDatecompare "document.frmKensaku.TaishoFrom_Year","document.frmKensaku.TaishoFrom_Month","document.frmKensaku.TaishoFrom_Day","document.frmKensaku.TaishoTo_Year","document.frmKensaku.TaishoTo_Month","document.frmKensaku.TaishoTo_Day" %>	
	return true;
}
//会社名チェック
function afCompNameChk()
{
	//SQLチェック
	if (csFuncChkSQL(document.frmKensaku.outputCompName)==false) {
		return false
	}
	//桁数チェック
	if (cfChkLength(document.frmKensaku.outputCompName, 50)==false) {
		return false
	}
	return true;
}
//SQLチェック
function csFuncChkSQL(txtBox)
{
	var xValue=txtBox.value;
	<%'シングルクォーテーションを削除%>
	while(xValue.search("[']")!=-1){
		xValue=xValue.replace("'", "");
	}
	<%'ダブルクォーテーションを削除%>
	while(xValue.search('["]')!=-1){
		xValue=xValue.replace('"', '');
	}
	txtBox.value = xValue;
	return true;
}
//桁数チェック
function cfChkLength(apData, maxLength)
{
	var txt;
	var xValue=apData.value;
	var i;
	var cnt;
	txt = "ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝｧｨｩｪｫｯｬｭｮｰ､｡｢｣ﾞﾟ･";
	cnt = 0;
	for(i=0; i<xValue.length; i++){ 
		if (escape(xValue.charAt(i)).length >= 4){
			if (txt.indexOf(xValue.charAt(i),0) == -1){
				cnt+=2; 
			}else{
				cnt++;}
		}else{ 
			cnt++;}
	}
	if (cnt > maxLength){
		alert(maxLength + "字数以内で入力してください(全角文字の文字数は２で数える)");
		if(apData.disabled == false){
			document.frmKensaku.outputCompName.focus();
		}
		return false;
	}
	return true;
}

//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmKensaku.TaishoFrom_Year","document.frmKensaku.TaishoFrom_Month","document.frmKensaku.TaishoFrom_Day","YoubiFrom" %>
	return true;
}
function afGetYoubiTo()
{
	<% csGetDayname "document.frmKensaku.TaishoTo_Year","document.frmKensaku.TaishoTo_Month","document.frmKensaku.TaishoTo_Day","YoubiTo" %>
	return true;
}

//店舗検索ポップアップ画面
function asOpenTenpoSubWin(apstrTenpo,apstrKigyo,apstrEigyo,apstrTaisyoToYear,apstrTaisyoToMonth,apstrTaisyoToDay){
	var url
	var option
	var apstrTaisyoToDate = apstrTaisyoToYear + '/' + apstrTaisyoToMonth + '/' + apstrTaisyoToDay
	url = 'subwin_tenpo/tenpo_serch.asp?selTenpo=' + apstrTenpo + '&apstrKigyo=' + apstrKigyo + '&apstrEigyo=' + apstrEigyo + '&apstrBaseDate=' + apstrTaisyoToDate;
	//url = '../subwin/tenpo/tenpo_serch.asp?selTenpo=' + apstrTenpo + '&apstrKigyo=' + apstrKigyo
	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}

//会社名チェック制御
function asCompChk()
{
	if (document.frmKensaku.chkCompName.checked==true) {
		document.frmKensaku.outputCompName.disabled=true
	} else {
		document.frmKensaku.outputCompName.disabled=false
	}
}

function afPreview()
{
	frmReset.action='crw.asp';
	//frmReset.action='crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	frmReset.target = "RptFrame";
	frmReset.submit();
}

//クッキー取得、チェックボックスセット
function asjGetCookie()
{
	var xchk1 = csGetCookie("gjr200CompHyoji");
	var xchk2 = csGetCookie("gjr200KamokuHyoji");
	var xchk3 = csGetCookie("gjr200SokeiHyoji");
	var xchk4 = csGetCookie("gjr200Order");
	var xchk5 = csGetCookie("gjr200Output");
	var xchk6 = csGetCookie("gjr200OutputHikae");
		
	//会社名表示ﾌﾗｸﾞ
	if (xchk1=='true'){
		frmKensaku.chkCompName.checked = true
	} else {
		frmKensaku.chkCompName.checked = false
	}
	//科目計表示ﾌﾗｸﾞ
	if (xchk2=='true'){
		frmKensaku.chkKamoku.checked = true
	} else {
		frmKensaku.chkKamoku.checked = false
	}
	//総計表示ﾌﾗｸﾞ
	if (xchk3=='true'){
		frmKensaku.chkSokei.checked = true
	} else {
		frmKensaku.chkSokei.checked = false
	}
	//出力順 2009/10/23追加 By 鈴木
	if (xchk4=='true'){
		frmKensaku.selOrder[1].selected = true
	} else {
		frmKensaku.selOrder[0].selected = true
	}
	//出力対象 - 納品明細書 2009/10/23追加 By 鈴木
	frmKensaku.chkOutput.checked = !(xchk5=='false')
	//出力対象 - 納品明細書(控) 2009/10/23追加 By 鈴木
	frmKensaku.chkOutputHikae.checked = !(xchk6=='false')
}

//クッキー保存
function asjSetCookie()
{
	csSetCookie("gjr200CompHyoji",frmKensaku.chkCompName.checked);
	csSetCookie("gjr200KamokuHyoji",frmKensaku.chkKamoku.checked);
	csSetCookie("gjr200SokeiHyoji",frmKensaku.chkSokei.checked);
	csSetCookie("gjr200Order",frmKensaku.selOrder[1].selected);
	csSetCookie("gjr200Output",frmKensaku.chkOutput.checked);
	csSetCookie("gjr200OutputHikae",frmKensaku.chkOutputHikae.checked);
}

function csSetCookie(key,val){
         tmp = key+"="+escape(val)+ ";";
         tmp+= "expires=Fri, 31-Dec-2030 23:59:59;" ;
         document.cookie=tmp;
}

//-->
</script>
</head>

<%
'変数宣言
Dim aglngGyoshaCd						'所属企業コード
Dim aglngTenpoCd						'所属店舗コード
Dim agstrEigyoDataTbl()					'営業所保存配列
Dim agintEigyoDataCnt					'営業所保存配列・件数
Dim agblnEigyoResultFlg					'営業検索結果フラグ
Dim agstrHaisoGroupDataTbl()			'配送ﾙｰﾄｸﾞﾙｰﾌﾟ保存配列
Dim agintHaisoGroupDataCnt				'配送ﾙｰﾄｸﾞﾙｰﾌﾟ保存配列・件数
Dim agblnHaisoGResultFlg				'配送ﾙｰﾄｸﾞﾙｰﾌﾟ検索結果フラグ
Dim agstrHaisoRouteDataTbl()			'配送ﾙｰﾄ保存配列
Dim agintHaisoRouteDataCnt				'配送ﾙｰﾄ保存配列・件数
Dim agblnHaisoRResultFlg				'配送ﾙｰﾄ検索結果フラグ
Dim agstrKigyoDataTbl()					'企業所保存配列
Dim agintKigyoDataCnt					'企業所保存配列・件数
Dim agblnKigyoResultFlg					'企業検索結果フラグ
Dim agstrTenpoDataTbl()					'店舗保存配列
Dim agintTenpoDataCnt					'店舗保存配列・件数
Dim agblnTenpoResultFlg					'店舗検索結果フラグ
Dim agintError							'エラー処理コード
Dim i									'カウンタ
Dim agstrSysDate						'システム日付


Dim agintGyoshaEigyoCd					'営業所CD

	'クッキー値取得
	call csGetCookie

	'メイン
	call asMain()

    'データベース接続解除
	call cfCloseDatabase

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by 土井
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngGyoshaCd = Session("wk_ComCD")
	agintGyoshaEigyoCd = Session("wk_BrcCD")

	'検索ウィンドウJava発行
	call csOpenTenpoSubWin

	'データベース接続
	if Not(cfConnectDatabase) then 
		call csOutputLogTxt(err.number, "asMain(kensaku.asp):ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ " &  err.Description, "Error","gjr200")
		agintError=99
		call asErrorHTML
		exit sub
	end if
	
	'検索条件の営業所配送ルートデータ取得
	if not (afGetEigyoData()) then
		call asErrorHTML
		exit sub
	end if
	cgstrSecondValueNm	= "valHaisoG"									'配送ﾙｰﾄｸﾞﾙｰﾌﾟﾘｽﾄﾎﾞｯｸｽALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtHaisoG"									'配送ﾙｰﾄｸﾞﾙｰﾌﾟﾘｽﾄﾎﾞｯｸｽTEXT  JAVA格納配列名
	cgstrSecondCountNm	= "cntHaisoG"									'配送ﾙｰﾄｸﾞﾙｰﾌﾟﾘｽﾄ企業毎ｶｳﾝﾄJAVA格納配列名
	call csMoveArray(agstrEigyoDataTbl,cgintFirst)						'配列セット(営業所)
	call csMoveArray(agstrHaisoGroupDataTbl,cgintSecond)				'配列セット(配送ﾙｰﾄｸﾞﾙｰﾌﾟ)
	call csMakeSecondArray(agblnHaisoGResultFlg,agintEigyoDataCnt,0,0,1,2)	'Java配列セット
	cgstrThirdValueNm = "valHaisoR"										'配送ﾙｰﾄﾘｽﾄﾎﾞｯｸｽVALUE JAVA格納配列名
	cgstrThirdTextNm = "txtHaisoR"										'配送ﾙｰﾄﾘｽﾄﾎﾞｯｸｽTEXT JAVA格納配列名
	cgstrThirdCountNm = "cntHaisoR"										'配送ﾙｰﾄﾘｽﾄ組織上位毎ｶｳﾝﾄ JAVA格納配列名
	call csResetSel
	call csMoveArray(agstrHaisoRouteDataTbl,cgintThird)					'配列セット(配送ﾙｰﾄ)
	call csMakeThirdArray(agblnHaisoRResultFlg,agintEigyoDataCnt,0,0,1,0,1,2,3)	'Java配列セット
	call csChgSecondListValue
	call csChgThirdListValue 

	'検索条件の企業データ取得
	if not (afGetKigyo()) then
		call asErrorHTML
		exit sub
	end if
	
	'検索条件の店舗データ取得
	if not (afGetTenpo()) then
		call asErrorHTML
		exit sub
	end if

	cgstrSecondValueNm	= "valKigyo"									'企業ﾘｽﾄﾎﾞｯｸｽALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtKigyo"									'企業ﾘｽﾄﾎﾞｯｸｽTEXT  JAVA格納配列名
	cgstrSecondCountNm	= "cntKigyo"									'企業ﾘｽﾄ企業毎ｶｳﾝﾄJAVA格納配列名
	call csMoveArray(agstrEigyoDataTbl,cgintFirst)						'配列セット(営業所)
	call csMoveArray(agstrKigyoDataTbl,cgintSecond)						'配列セット(企業)
	call csMakeSecondArray(agblnKigyoResultFlg,agintEigyoDataCnt,0,0,1,2)	'Java配列セット
	cgstrThirdValueNm = "valTenpo"										'店舗ﾘｽﾄﾎﾞｯｸｽVALUE JAVA格納配列名
	cgstrThirdTextNm = "txtTenpo"										'店舗ﾘｽﾄﾎﾞｯｸｽTEXT JAVA格納配列名
	cgstrThirdCountNm = "cntTenpo"										'店舗ﾘｽﾄ組織上位毎ｶｳﾝﾄ JAVA格納配列名
	call csResetSel
	call csMoveArray(agstrTenpoDataTbl,cgintThird)					'配列セット(店舗)
	call csMakeThirdArray(agblnTenpoResultFlg,agintEigyoDataCnt,0,0,1,0,1,2,3)	'Java配列セット
	call csChgSecondListValue
	call csChgThirdListValue 
	
'	cgstrSecondValueNm	= "valTenpo"									'店舗リストボックスVALUE JAVA格納配列名
'	cgstrSecondTextNm	= "txtTenpo"									'店舗リストボックスTEXT  JAVA格納配列名
'	cgstrSecondCountNm	= "cntTenpo"									'店舗リスト企業毎カウントJAVA格納配列名
'	call csMoveArray(agstrKigyoDataTbl,cgintFirst)						'配列セット(企業)
'	call csMoveArray(agstrTenpoDataTbl,cgintSecond)						'配列セット(店舗)
'	call csMakeSecondArray(agblnTenpoResultFlg,agintKigyoDataCnt,0,0,1,2)	'Java配列セット
'	call csResetSel
'	call csChgSecondListValue()

	'システム日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)

	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
function afGetEigyoData()
'************************************************************************
'*  関数名　　: function afGetEigyoData() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の営業所関連データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xSql	'SQL文

	afGetEigyoData = false
	
	'営業所マスタからデータ取得
	xSql = ""
	if Session("Wk_BrcCd") = "0" then
		xSql = "SELECT 0, '未設定' UNION "
	end if
	xSql = xSql & "SELECT DISTINCT 営業所CD, 営業所名称 FROM M_仕入先営業所 "
	xSql = xSql & " WHERE 仕入先CD = " & aglngGyoshaCd
	if Session("Wk_BrcCd") <> "0" then
		xSql = xSql & " AND 営業所CD = " & Session("Wk_BrcCd")
	end if
	agblnEigyoResultFlg = cfMkArraySearchData(xSql,agintEigyoDataCnt,agstrEigyoDataTbl,false)
	select case agblnEigyoResultFlg
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetEigyoData(crw.asp):【SQL】(" & xSQL & ") " &  err.Description, "Error","gjr200")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 99
		exit function
	end select

	'配送ルートグループマスタからデータ取得
	xSql = "SELECT 営業所CD, 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD, 配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称 FROM M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ "
	xSql = xSql & "WHERE 仕入先CD=" & aglngGyoshaCd
	if Session("Wk_BrcCd") <> "0" then
		xSql = xSql & " AND 営業所CD = " & Session("Wk_BrcCd")
	end if
	xSql = xSql & "ORDER BY 1,2"
	agblnHaisoGResultFlg = cfMkArraySearchData(xSql,agintHaisoGroupDataCnt,agstrHaisoGroupDataTbl,false)
	select case agblnHaisoGResultFlg
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetEigyoData(crw.asp):【SQL】(" & xSQL & ") " &  err.Description, "Error","gjr200")
		agintError = 99
		exit function
	end select
	
	'配送ルートマスタからデータ取得
	xSql = "SELECT M_配送ﾙｰﾄ設定.営業所CD, M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD, M_配送ﾙｰﾄ設定.配送ﾙｰﾄCD, M_配送ﾙｰﾄ.配送ﾙｰﾄ名称 "
	xSql = xSql & "FROM M_配送ﾙｰﾄ設定 INNER JOIN M_配送ﾙｰﾄ ON "
	xSql = xSql & "(M_配送ﾙｰﾄ設定.仕入先CD = M_配送ﾙｰﾄ.仕入先CD AND M_配送ﾙｰﾄ設定.営業所CD = M_配送ﾙｰﾄ.営業所CD "
	xSql = xSql & "AND M_配送ﾙｰﾄ設定.配送ﾙｰﾄCD = M_配送ﾙｰﾄ.配送ﾙｰﾄCD) "
	xSql = xSql & " WHERE M_配送ﾙｰﾄ設定.仕入先CD=" & aglngGyoshaCd & " AND M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD<>0"
	if Session("Wk_BrcCd") <> "0" then
		xSql = xSql & " AND M_配送ﾙｰﾄ設定.営業所CD = " & Session("Wk_BrcCd")
	end if
	'各営業所、配送ﾙｰﾄｸﾞﾙｰﾌﾟごとに『配送ﾙｰﾄ未設定』を追加する
	xSql = xSql & " UNION "
	xSql = xSql & " SELECT M_配送ﾙｰﾄ設定.営業所CD, M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD , 99999 as 配送ﾙｰﾄCD, '配送ルート未設定店舗' as 配送ﾙｰﾄ名称 "
	xSql = xSql & " FROM (M_配送ﾙｰﾄ設定 "
	xSql = xSql & " INNER JOIN M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ "
	xSql = xSql & " ON (M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD = M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD) "
	xSql = xSql & " AND (M_配送ﾙｰﾄ設定.営業所CD = M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.営業所CD) "
	xSql = xSql & " AND	(M_配送ﾙｰﾄ設定.仕入先CD = M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.仕入先CD)) "
	xSql = xSql & " INNER JOIN M_配送ﾙｰﾄ "
	xSql = xSql & " ON (M_配送ﾙｰﾄ設定.配送ﾙｰﾄCD = M_配送ﾙｰﾄ.配送ﾙｰﾄCD) "
	xSql = xSql & " AND	(M_配送ﾙｰﾄ設定.営業所CD = M_配送ﾙｰﾄ.営業所CD) "
	xSql = xSql & " AND	(M_配送ﾙｰﾄ設定.仕入先CD = M_配送ﾙｰﾄ.仕入先CD) "
	xSql = xSql & " GROUP BY M_配送ﾙｰﾄ設定.仕入先CD, M_配送ﾙｰﾄ設定.営業所CD, M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD "
	xSql = xSql & " HAVING M_配送ﾙｰﾄ設定.仕入先CD=" & aglngGyoshaCd
	if Session("Wk_BrcCd") <> "0" then
		xSql = xSql & " AND M_配送ﾙｰﾄ設定.営業所CD = " & clng(Session("Wk_BrcCd"))
	end if
	xSql = xSql & " ORDER BY 1,2,3"
	
	agblnHaisoRResultFlg = cfMkArraySearchData(xSql,agintHaisoRouteDataCnt,agstrHaisoRouteDataTbl,false)
	select case agblnHaisoRResultFlg
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetEigyoData(crw.asp):【SQL】(" & xSQL & ") " &  err.Description, "Error","gjr200")
		agintError = 99
		exit function
	end select

	afGetEigyoData = true
	
End function
%>


<%
function afGetKigyo()
'************************************************************************
'*  関数名　　: function afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xSql	'SQL文

	afGetKigyo = false
	
	'企業マスタからデータ取得
	'xSql =	"SELECT DISTINCT M_店舗仕入先選択.企業CD, M_企業.企業略称 "
	xSql =	"SELECT DISTINCT "
	xSql = xSql & "IsNull(M_仕入先営業所設定.営業所CD,0) AS 営業所CD, "
	xSql = xSql & "M_店舗仕入先選択.企業CD, M_企業.企業略称 "
	xSql = xSql & "FROM M_店舗仕入先選択 LEFT JOIN M_仕入先営業所設定 ON "
	xSql = xSql & "(M_店舗仕入先選択.企業CD = M_仕入先営業所設定.企業CD "
	xSql = xSql & "AND M_店舗仕入先選択.店舗CD = M_仕入先営業所設定.店舗CD AND M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD) "
	xSql = xSql & "INNER JOIN M_企業仕入先 ON "
	xSql = xSql & "(M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD) "
	xSql = xSql & "INNER JOIN M_企業 ON M_店舗仕入先選択.企業CD = M_企業.企業CD "
	xSql = xSql & "WHERE M_店舗仕入先選択.仕入先CD = " & aglngGyoshaCd
	if Session("Wk_BrcCd") <> "0" then
		xSql = xSql & " AND M_仕入先営業所設定.営業所CD = " & Session("Wk_BrcCd")
	end if
	xSql = xSql & " ORDER BY 1,2"

	select case cfMkArraySearchData(xSql,agintKigyoDataCnt,agstrKigyoDataTbl,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetKigyo(crw.asp):【SQL】(" & xSQL & ") " &  err.Description, "Error","gjr200")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	end select
	
	afGetKigyo = true
	
End function
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xSql	'SQL文


	afGetTenpo = false
	
	'相手先店舗取得
	xSql = " SELECT"
	xSql = xSql & " IsNull(M_仕入先営業所設定.営業所CD,0),"
	xSql = xSql & " M_店舗.企業CD"
	xSql = xSql & ",M_店舗.店舗CD"
	xSql = xSql & ",M_店舗.店舗名称"
	xSql = xSql & " FROM M_店舗"
	xSql = xSql & " INNER JOIN M_店舗仕入先選択"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗仕入先選択.企業CD" 
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗仕入先選択.店舗CD" 
	xSql = xSql & " Left join (Select * from M_仕入先営業所設定 where 仕入先CD=" & Session("WK_ComCd") & ") M_仕入先営業所設定"
	xSql = xSql & "   On M_店舗仕入先選択.企業CD=M_仕入先営業所設定.企業CD"
	xSql = xSql & "  And M_店舗仕入先選択.店舗CD=M_仕入先営業所設定.店舗CD"
	xSql = xSql & "  And M_店舗仕入先選択.仕入先CD=M_仕入先営業所設定.仕入先CD"
	'閉店対応
	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_店舗仕入先選択.仕入先CD= " & aglngGyoshaCd
	'xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & " ELSE '9999/99/99' END)>='" & format(now(),"yyyy/mm/dd") & "'"
	if Session("Wk_BrcCd") <> "0" then
		xSql = xSql & " and M_仕入先営業所設定.営業所CD = " & Session("Wk_BrcCd")
	end if
	xSql = xSql & " ORDER BY 1,2,3"
	 
	agblnTenpoResultFlg = cfMkArraySearchData(xSql,agintTenpoDataCnt,agstrTenpoDataTbl,false)
	select case agblnTenpoResultFlg
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetKigyo(crw.asp):【SQL】(" & xSQL & ") " &  err.Description, "Error","gjr200")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 2
		exit function
	case SQL_SUCCESS
	end select
	afGetTenpo = true
	
End function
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
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xYear_First		'年始め
Dim xYear_Last		'年終わり
Dim xIdx			'ループカウンタ
Dim xDay
Dim xYear
Dim xMonth

	'年始め、終わりセット
	xYear_First = DatePart("yyyy",dateadd("yyyy",-1,now))
	xYear_Last = DatePart("yyyy",dateadd("yyyy",1,now))
	
	xYear=DatePart("yyyy",now)			'当年
	xMonth=DatePart("m",now)			'当月
	xDay=cint(right(agstrSysDate,2))	'月末日


%>
<!--HTML本文開始-->
<body onload="asjGetCookie();frmKensaku.TaishoFrom_Year.focus();afGetYoubiFrom();afGetYoubiTo();
			csChgSecondListValue(frmKensaku.selKigyo,frmKensaku.selEigyo.selectedIndex,null,false,true,valKigyo,txtKigyo,cntKigyo);
			csChgThirdListValue(frmKensaku.selTenpo,frmKensaku.selEigyo.selectedIndex,frmKensaku.selKigyo.selectedIndex,null,false,true,true,valTenpo,txtTenpo,cntTenpo,1);
			csChgSecondListValue(frmKensaku.selHaisoG,frmKensaku.selEigyo.selectedIndex,null,false,true,valHaisoG,txtHaisoG,cntHaisoG);
			csChgThirdListValue(frmKensaku.selHaisoR,frmKensaku.selEigyo.selectedIndex,frmKensaku.selHaisoG.selectedIndex,null,false,true,true,valHaisoR,txtHaisoR,cntHaisoR,1);
			KiteiSentaku();">
	<!--検索条件ヘッダ-->
	<table height="100%" width="100%" align="center">
	<tr><td>
	<form action method="POST" name="frmKensaku">	
		<!--検索条件-->
		<table WIDTH="550px" BORDER="1" CELLSPACING="1" CELLPADDING="0" align="center" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" 
				bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
		<tr HEIGHT="43px">
			<td WIDTH="80px" align="left" bgcolor="<% = REFER_TABLE_TITLE %>"><font color="white">&nbsp;売上日</font></td>
			<td nowrap bgcolor="<% = REFER_TABLE_FIELD %>" colspan="2">
				<!--年From-->
				<select size="1" name="TaishoFrom_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiFrom();">
			<%
				for xIdx = xYear_First to  xYear_Last
					if xIdx = xYear then
			%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<%
					else
			%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
			<%
					end if			
				next 
			%>
				</select>年				
				<!--月From-->
				<select size="1" name="TaishoFrom_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiFrom();">
			<%
				for xIdx = 1 to  12
					if xIdx = xMonth then
			%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<%
					else
			%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
			<%
					end if
				next 
			%>
				</select>月		
				<!--日From-->
				<select size="1" name="TaishoFrom_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiFrom();">
			<%
				for xIdx = 1 to  31
					if xIdx = xDay then
			%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<%
					else
			%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
			<%
					end if			
				next 
			%>
				</select>日
				<font id="YoubiFrom"></font>&nbsp;&nbsp;～<br>
				<!--年To-->
				<select size="1" name="TaishoTo_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiTo();">
			<%
				for xIdx = xYear_First to  xYear_Last
					if xIdx = xYear then
			%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<%
					else
			%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
			<%
					end if			
				next 
			%>
				</select>年				
				<!--月To-->
				<select size="1" name="TaishoTo_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
			<%
				for xIdx = 1 to  12
					if xIdx = xMonth then
			%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<%
					else
			%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
			<%
					end if			
				next 
			%>
				</select>月
				<!--日To-->
				<select size="1" name="TaishoTo_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
			<%
				for xIdx = 1 to  31
					if (xIdx = xDay) then
			%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<%
					else
			%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
			<%
					end if			
				next 
			%>
				</select>日
				<font id="YoubiTo"></font>
			</td>
			<td bgcolor="<% = REFER_TABLE_FIELD %>" align="center">
				<input type="button" value="入力リセット" style="HEIGHT:20x; WIDTH:80px;" name="btnReset" 
						onclick="asWindowClose();reset();asjGetCookie();afGetYoubiFrom();afGetYoubiTo();
								csChgSecondListValue(frmKensaku.selKigyo,frmKensaku.selEigyo.selectedIndex,null,false,true,valKigyo,txtKigyo,cntKigyo);
								csChgThirdListValue(frmKensaku.selTenpo,frmKensaku.selEigyo.selectedIndex,frmKensaku.selKigyo.selectedIndex,null,false,true,true,valTenpo,txtTenpo,cntTenpo,1);
								csChgSecondListValue(frmKensaku.selHaisoG,frmKensaku.selEigyo.selectedIndex,null,false,true,valHaisoG,txtHaisoG,cntHaisoG);
								csChgThirdListValue(frmKensaku.selHaisoR,frmKensaku.selEigyo.selectedIndex,frmKensaku.selHaisoG.selectedIndex,null,false,true,true,valHaisoR,txtHaisoR,cntHaisoR,1);
								KiteiSentaku();">
			</td>
		</tr>
		<tr HEIGHT="22px">
			<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap><font color="white">&nbsp;営業所</font></td>
			<td bgcolor="<% = REFER_TABLE_FIELD %>" colspan="3">
				<select name="selEigyo" style="WIDTH:380px" 
				onchange="csChgSecondListValue(frmKensaku.selHaisoG,frmKensaku.selEigyo.selectedIndex,null,false,true,valHaisoG,txtHaisoG,cntHaisoG);
						csChgThirdListValue(frmKensaku.selHaisoR,frmKensaku.selEigyo.selectedIndex,frmKensaku.selHaisoG.selectedIndex,null,false,true,true,valHaisoR,txtHaisoR,cntHaisoR,1);
						csChgSecondListValue(frmKensaku.selKigyo,frmKensaku.selEigyo.selectedIndex,null,false,true,valKigyo,txtKigyo,cntKigyo);
						csChgThirdListValue(frmKensaku.selTenpo,frmKensaku.selEigyo.selectedIndex,frmKensaku.selKigyo.selectedIndex,null,false,true,true,valTenpo,txtTenpo,cntTenpo,1);
						KiteiSentaku();">
				<% call csMakeList(agstrEigyoDataTbl,0,1,null,false,agintEigyoDataCnt) %>
				</select>
			</td>
		</tr>
		<tr HEIGHT="22px">
			<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap><font color="white">&nbsp;配送ルートグループ</font></td>
			<td bgcolor="<% = REFER_TABLE_FIELD %>" colspan="3">
				<select name="selHaisoG" style="WIDTH: 380px" 
				onchange="csChgThirdListValue(frmKensaku.selHaisoR,frmKensaku.selEigyo.selectedIndex,frmKensaku.selHaisoG.selectedIndex,null,false,true,true,valHaisoR,txtHaisoR,cntHaisoR,1);">
				</select>
			</td>
		</tr>
		<tr HEIGHT="22px">
			<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap><font color="white">&nbsp;配送ルート</font></td>
			<td bgcolor="<% = REFER_TABLE_FIELD %>" colspan="3">
				<select name="selHaisoR" style="WIDTH: 380px">
				</select>
			</td>
		</tr>
		<tr HEIGHT="22px">
			<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap><font color="white">&nbsp;企業名</font></td>
			<td NOWRAP bgcolor="<% = REFER_TABLE_FIELD %>" nowrap colspan="3">
				<select name="selKigyo" style="WIDTH:290px" 
					onchange="csChgThirdListValue(frmKensaku.selTenpo,frmKensaku.selEigyo.selectedIndex,frmKensaku.selKigyo.selectedIndex,null,false,true,true,valTenpo,txtTenpo,cntTenpo,1);">
				 <!--onchange="csChgSecondListValue(frmKensaku.selTenpo,frmKensaku.selKigyo.selectedIndex,null,true,true,valTenpo,txtTenpo,cntTenpo);">
				<% call csMakeList(agstrKigyoDataTbl,0,1,null,true,agintKigyoDataCnt) %>-->
				</select>
			</td>
		</tr>
		<tr HEIGHT="22px">
			<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap><font color="white">&nbsp;店舗名</font></td>
			<td NOWRAP bgcolor="<% = REFER_TABLE_FIELD %>" nowrap colspan="3">
				<select name="selTenpo" style="WIDTH:290px"></select>&nbsp;
				<input type="button" name="btnSearch" value="店舗名検索" style="width:80px" onclick="asOpenTenpoSubWin('frmKensaku.selTenpo',frmKensaku.selKigyo.value,frmKensaku.selEigyo.value,frmKensaku.TaishoTo_Year.value,frmKensaku.TaishoTo_Month.value,frmKensaku.TaishoTo_Day.value);">
			</td>
		</tr>
		<tr HEIGHT="22px">
			<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap><font color="white">&nbsp;出力区分</font></td>
			<td bgcolor="<% = REFER_TABLE_FIELD %>">
				<select name="selKbn" style="WIDTH: 100px">
					<option selected value="0">確定分のみ</option>
					<option value="1">全て</option>
				</select>
			</td>
<%'*********************************** add-start Ver002 By 鈴木 出力順選択追加%>
			<td bgcolor="<% = REFER_TABLE_TITLE %>" width="80px"><font color="white">&nbsp;出力順</font></td>
			<td bgcolor="<% = REFER_TABLE_FIELD %>">
				<select name="selOrder" style="WIDTH:100%">
					<option selected value="0">伝票毎出力</option>
					<option value="1">｢本｣･｢控｣毎出力</option>
				</select>
			</td>
<%'*********************************** add-end   Ver002 By 鈴木%>
		</tr>
		<tr HEIGHT="22px">
			<td bgcolor="<% = REFER_TABLE_TITLE %>"><font color="white">&nbsp;会社名</font></td>
			<td bgcolor="<% = REFER_TABLE_FIELD %>" width="120px"><input type="checkbox" name="chkCompName" onclick="asCompChk()">非表示</td>
			<td bgcolor="<% = REFER_TABLE_TITLE %>" width="80px"><font color="white">&nbsp;出力会社名</font></td>
			<td bgcolor="<% = REFER_TABLE_FIELD %>"><input type="text" style="width:170px" name="outputCompName"></td>
		</tr>
		<tr>
			<td WIDTH="60px" HEIGHT="44px" bgcolor="<% = REFER_TABLE_TITLE %>" rowspan="2"><font color="white">&nbsp;表示条件</font></td>
			<td HEIGHT="22px" bgcolor="<% = REFER_TABLE_FIELD %>"><input type="checkbox" name="chkKamoku">科目計出力</td>
<%'*********************************** add-start Ver002 By 鈴木 出力対象選択追加%>
			<td bgcolor="<% = REFER_TABLE_TITLE %>" width="80px" rowspan="2"><font color="white">&nbsp;出力対象</font></td>
			<td bgcolor="<% = REFER_TABLE_FIELD %>">
				<input type="checkbox" name="chkOutput" onclick="asCompChk()">納品明細書
			</td>
<%'*********************************** add-end   Ver002 By 鈴木%>
		</tr>
		<tr>
			<td HEIGHT="22px" bgcolor="<% = REFER_TABLE_FIELD %>"><input type="checkbox" name="chkSokei">総計出力</td>
<%'*********************************** add-start Ver002 By 鈴木 出力対象選択追加%>
			<td bgcolor="<% = REFER_TABLE_FIELD %>">
				<input type="checkbox" name="chkOutputHikae" onclick="asCompChk()">納品明細書(控)
			</td>
<%'*********************************** add-end   Ver002 By 鈴木%>
		</table>
		
		<%'[gjr250]とあわせるため、hiddenとして値を指定%>
		<input type="hidden" name="chkOutputFC" value="">
		
		<input type="hidden" name="hidHakkoKbn" value="0">
		<input type="hidden" name="hidGyoshaCd" value="<%=aglngGyoshaCd%>">
		<input type="hidden" name="hidUserId" value="<%=Session("LogonID")%>">
		<input type="hidden" name="hidSessionId" value="<%=session.SessionID%>">

	</form>
	<form name="frmReset" target="" action="" method="POST">
		<input type="hidden" name="hidReset" value="1">
		<input type="hidden" name="hidSessionId" value="<%=session.SessionID%>">
		<input type="hidden" name="hidSystime" value="">
		<input type="hidden" name="hidHakkoKbn" value="0">
	</form>
	</td></tr>	
	</table>			
</body>
<script Language="JavaScript">
<!--
//規定データ選択設定
wkSyokiHyojiTbl = new Array;
for (i=0;i < 8;i++){wkSyokiHyojiTbl[i] = new Array;}
<%for i=0 to ubound(agstrEigyoDataTbl,2) %>
wkSyokiHyojiTbl[0][<%=i%>] = <% = agstrEigyoDataTbl(0,i) %>; //営業所CD
wkSyokiHyojiTbl[1][<%=i%>] = <% = agstrEigyoDataTbl(0,i) %>; //配送ﾙｰﾄｸﾞﾙｰﾌﾟCD
wkSyokiHyojiTbl[2][<%=i%>] = '<% = agstrEigyoDataTbl(0,i) %>'; //配送ﾙｰﾄCD
<%next%>
wkSyokiHyojiTbl2 = new Array;
for (i=0;i < 8;i++){wkSyokiHyojiTbl2[i] = new Array;}
<%for i=0 to ubound(agstrEigyoDataTbl,2) %>
wkSyokiHyojiTbl2[0][<%=i%>] = <% = agstrEigyoDataTbl(0,i) %>; //営業所CD
wkSyokiHyojiTbl2[1][<%=i%>] = <% = agstrEigyoDataTbl(0,i) %>; //企業CD
wkSyokiHyojiTbl2[2][<%=i%>] = '<% = agstrEigyoDataTbl(0,i) %>'; //店舗CD
<%next%>
//規定選択
function KiteiSentaku()
{
var selectFlg;
var SyokiEigyoCd='';
//	for (i=0; i < <% = i %>; i++){
//		SyokiEigyoCd = '' + wkSyokiHyojiTbl[0][i]
//		switch(SyokiEigyoCd.length){
//			case 1:SyokiEigyoCd = '000' + SyokiEigyoCd;break;
//			case 2:SyokiEigyoCd = '00' + SyokiEigyoCd;break;
//			case 3:SyokiEigyoCd = '0' + SyokiEigyoCd;break;
//			case 4:SyokiEigyoCd = '' + SyokiEigyoCd;break;}
//
//		if (wkSyokiHyojiTbl[0][i] == document.frmKensaku.selEigyo.value.slice(0,4)){
//			for (j=0; j < document.frmKensaku.selHaisoG.length; j++){
//				if (wkSyokiHyojiTbl[1][i] == document.frmKensaku.selHaisoG.options[j].value){
//						document.frmKensaku.selHaisoG.selectedIndex = j;}
//			}
//		}
//		if (wkSyokiHyojiTbl[0][i] == document.frmKensaku.selEigyo.value.slice(0,4)){
//			for (j=0; j < document.frmKensaku.selHaisoR.length; j++){
//				if (wkSyokiHyojiTbl[2][i] == document.frmKensaku.selHaisoR.options[j].value){
//						document.frmKensaku.selHaisoR.selectedIndex = j;}
//			}
//		}
//	}
}

-->
</script>

</html>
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
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by 土井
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
