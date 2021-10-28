<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : kensaku.asp
'*  機能概要    : 検索画面
'*  備考        :
'*  更新履歴    : 2009/02/09 Ver 001 版数を001とする  by 東嶋
'*              : Rev 12.8.10 バックアップセンター対応 by 吉村
'*              : Rev 19.5.17 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 21.10.26 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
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
var subWin;
//選択･入力値チェック
function afInputChk()
{
	//alert (document.frmKensaku.TaishoTo_Year.value);
	if (afTaishobiChk()==false) {	//対象日チェック
		return false;
	}
	return true;
}
//対象日チェック
function afTaishobiChk()
{
	//日付の妥当性チェック
	<% csChkDate "document.frmKensaku.TaishoFrom_Year","document.frmKensaku.TaishoFrom_Month","document.frmKensaku.TaishoFrom_Day" %>
	
	if(document.frmKensaku.selHaisoG.value==''){
		alert("配送グループ設定マスタが設定されていません");
		document.frmKensaku.selHaisoG.focus();
		return false;
	}
	if(document.frmKensaku.rdoCompName[1].checked==false){
		if(document.frmKensaku.TaishoTo_Year.value =='0'){
			if(document.frmKensaku.TaishoTo_Month.value =='0'){
				if(document.frmKensaku.TaishoTo_Day.value =='0'){
					return true;
				}
			}
		}
	}
	
	
	if(document.frmKensaku.TaishoTo_Year.value =='0'){
		alert ("日付の設定が間違っています");
		document.frmKensaku.TaishoTo_Year.focus();
		return false;
	}
	
	<% csChkDate "document.frmKensaku.TaishoTo_Year","document.frmKensaku.TaishoTo_Month","document.frmKensaku.TaishoTo_Day" %>
	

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

function afInsSime()
{
		document.getElementById("idSentakuSime").innerHTML = '';
		document.frmKensaku.TxtstrWk.value = '';
	return true;
}
//締め時間検索ポップアップ画面
function asOpenTenpoSubWin(apstrKigyo,apstrTaisyoToYear,apstrTaisyoToMonth,apstrTaisyoToDay){
	var url
	var option
	var apstrTaisyoToDate = apstrTaisyoToYear + '/' + apstrTaisyoToMonth + '/' + apstrTaisyoToDay
<% If Request("bkcenter") = "1" Then %>
	url = 'subwin_simeymd_bk/tenpo_simeymd.asp?apstrKigyo=' + apstrKigyo + '&apstrBaseDate=' + apstrTaisyoToDate;
<% Else %>
	url = 'subwin_simeymd/tenpo_simeymd.asp?apstrKigyo=' + apstrKigyo + '&apstrBaseDate=' + apstrTaisyoToDate;
<% End If %>
	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,scrolling=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}


function asCompChk()
{
	if (document.frmKensaku.rdoCompName.checked==true) {
		document.frmKensaku.outputCompName.disabled=true
	} else {
		document.frmKensaku.outputCompName.disabled=false
	}
}


//クッキー取得、チェックボックスセット
function asjGetCookie()
{
	var xchk1 = csGetCookie("GJR190CompHyoji");
	var xchk2 = csGetCookie("GJR190KamokuHyoji");
	var xchk3 = csGetCookie("GJR190SokeiHyoji");
		
	//会社名表示ﾌﾗｸﾞ
	if (xchk1=='true'){
		frmKensaku.rdoCompName.checked = true
	} else {
		frmKensaku.rdoCompName.checked = false
	}
	//科目計表示ﾌﾗｸﾞ
	if (xchk2=='true'){
		frmKensaku.chkKamoku.checked = true
	} else {
		frmKensaku.chkKamoku.checked = false
	}

}

//クッキー保存
function asjSetCookie()
{
	csSetCookie("GJR190CompHyoji",frmKensaku.rdoCompName.checked);
	csSetCookie("GJR190KamokuHyoji",frmKensaku.chkKamoku.checked);
}

function csSetCookie(key,val){
         tmp = key+"="+escape(val)+ ";";
         tmp+= "expires=Fri, 31-Dec-2030 23:59:59;" ;
         document.cookie=tmp;
}

function asWindowClose()
{
	
	if (subWin!=null){
		subWin.close();
	}
}

//営業所セレクトボックス変更時の連動処理
function asChangeKigyoText(){
    frmKensaku.selKigyo.options[0].text = "全ての企業";
}
//配送ルートグループセレクトボックス変更時の連動処理
function asChangeHaisoRouteText(){
    frmKensaku.selHaisoR.options[0].text = "全ての配送ルート";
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
Dim agstrKigyouDataTbl()					'店舗保存配列
Dim agintKigyouDataCnt					'店舗保存配列・件数
Dim agblnKigyouResultFlg					'店舗検索結果フラグ
Dim agintError							'エラー処理コード
Dim i									'カウンタ
Dim agstrSysDate						'システム日付
dim agstrHacchuDay						'システム切り替え時間

Dim agintGyoshaEigyoCd					'営業所CD
Dim xYear_First		'年始め
Dim xYear_Last		'年終わり
Dim xIdx			'ループカウンタ
Dim xDay
Dim xYear
Dim xMonth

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
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by 東嶋
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngGyoshaCd = Session("wk_ComCD")
	agintGyoshaEigyoCd = clng(Session("wk_BrcCD"))

	'検索ウィンドウJava発行
	call csOpenTenpoSubWin

	'データベース接続
	if Not(cfConnectDatabase) then 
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
	
	'検索条件の企業データ取得
	'if not (afGetKigyou()) then
	'	call asErrorHTML
	'	exit sub
	'end if
	
	cgstrSecondValueNm	= "valKigyou"									'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtKigyou"									'店舗リストボックスTEXT  JAVA格納配列名
	cgstrSecondCountNm	= "cntKigyou"									'店舗リスト企業毎カウントJAVA格納配列名
	call csMoveArray(agstrEigyoDataTbl,cgintFirst)						'配列セット(営業所)
	call csMoveArray(agstrKigyouDataTbl,cgintSecond)						'配列セット(企業)
	call csMakeSecondArray(agblnKigyouResultFlg,agintEigyoDataCnt,0,0,1,2)	'Java配列セット
	call csResetSel
	call csChgSecondListValue()
	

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
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim xSql	'SQL文
dim xTemp

	afGetEigyoData = false
	
	'営業所マスタからデータ取得
	xSql = ""
	if Session("Wk_BrcCd") = "0" then
		xSql = "SELECT 0, '未設定' UNION "
	end if
	xSql = xSql & "SELECT DISTINCT 営業所CD, 営業所名称 FROM M_仕入先営業所 "
	xSql = xSql & " WHERE 仕入先CD = " & aglngGyoshaCd
	if Session("Wk_BrcCd") <> "0" then
		xSql = xSql & " AND 営業所CD = " & clng(Session("Wk_BrcCd"))
	end if
	agblnEigyoResultFlg = cfMkArraySearchData(xSql,agintEigyoDataCnt,agstrEigyoDataTbl,false)
	select case agblnEigyoResultFlg
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetEigyoData(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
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
		xSql = xSql & " AND 営業所CD = " & clng(Session("Wk_BrcCd"))
	end if
	
	xSql = xSql & "ORDER BY 1,2"
	
	if cfGetSearchData(xSql,xTemp,false) <> SQL_SUCCESS then
		agintError = 1
		call asErrorHTML()
		exit function
	end if
	
	agblnHaisoGResultFlg = cfMkArraySearchData(xSql,agintHaisoGroupDataCnt,agstrHaisoGroupDataTbl,false)
	select case agblnHaisoGResultFlg
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetEigyoData(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		afGetEigyoData = true
		exit function
	end select
	

	
	xSql = " SELECT				M_配送ﾙｰﾄ設定.営業所CD, M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD, M_配送ﾙｰﾄ設定.配送ﾙｰﾄCD, M_配送ﾙｰﾄ.配送ﾙｰﾄ名称 "
	xSql = xSql & " FROM		(M_配送ﾙｰﾄ設定 INNER JOIN M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ "
	xSql = xSql & " ON			(M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD = M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD) "
	xSql = xSql & " AND			(M_配送ﾙｰﾄ設定.営業所CD = M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.営業所CD) "
	xSql = xSql & " AND			(M_配送ﾙｰﾄ設定.仕入先CD = M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.仕入先CD)) "
	xSql = xSql & " INNER JOIN	M_配送ﾙｰﾄ "
	xSql = xSql & " ON			(M_配送ﾙｰﾄ設定.配送ﾙｰﾄCD = M_配送ﾙｰﾄ.配送ﾙｰﾄCD) "
	xSql = xSql & " AND			(M_配送ﾙｰﾄ.営業所CD = M_配送ﾙｰﾄ設定.営業所CD) "
	xSql = xSql & " AND			(M_配送ﾙｰﾄ設定.仕入先CD = M_配送ﾙｰﾄ.仕入先CD) "
	xSql = xSql & " WHERE M_配送ﾙｰﾄ設定.仕入先CD=" & aglngGyoshaCd
	if Session("Wk_BrcCd") <> "0" then
		xSql = xSql & " AND M_配送ﾙｰﾄ設定.営業所CD = " & clng(Session("Wk_BrcCd"))
	end if
	xSql = xSql & " union "
	
	xSql = xSql & " SELECT		M_配送ﾙｰﾄ設定.営業所CD, M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD , 99999 as 配送ﾙｰﾄCD, '配送ルート未設定店舗' as 配送ﾙｰﾄ名称 "
	xSql = xSql & " FROM		(M_配送ﾙｰﾄ設定 "
	xSql = xSql & " INNER JOIN	M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ "
	xSql = xSql & " ON			(M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD = M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD) "
	xSql = xSql & " AND			(M_配送ﾙｰﾄ設定.営業所CD = M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.営業所CD) "
	xSql = xSql & " AND			(M_配送ﾙｰﾄ設定.仕入先CD = M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.仕入先CD)) "
	xSql = xSql & " INNER JOIN	M_配送ﾙｰﾄ "
	xSql = xSql & " ON			(M_配送ﾙｰﾄ設定.配送ﾙｰﾄCD = M_配送ﾙｰﾄ.配送ﾙｰﾄCD) "
	xSql = xSql & " AND			(M_配送ﾙｰﾄ設定.営業所CD = M_配送ﾙｰﾄ.営業所CD) "
	xSql = xSql & " AND			(M_配送ﾙｰﾄ設定.仕入先CD = M_配送ﾙｰﾄ.仕入先CD) "
	xSql = xSql & " GROUP BY	M_配送ﾙｰﾄ設定.仕入先CD, M_配送ﾙｰﾄ設定.営業所CD, M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD "
	xSql = xSql & " HAVING		M_配送ﾙｰﾄ設定.仕入先CD=" & aglngGyoshaCd
	if Session("Wk_BrcCd") <> "0" then
		xSql = xSql & " AND M_配送ﾙｰﾄ設定.営業所CD = " & clng(Session("Wk_BrcCd"))
	end if

	agblnHaisoRResultFlg = cfMkArraySearchData(xSql,agintHaisoRouteDataCnt,agstrHaisoRouteDataTbl,false)
	select case agblnHaisoRResultFlg
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetEigyoData(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		afGetEigyoData = true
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
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim xSql	'SQL文

	afGetKigyo = false
	
	'企業マスタからデータ取得
	xSql =	"SELECT distinct isnull(M_仕入先営業所設定.営業所CD,0), M_店舗仕入先選択.企業CD, M_企業.企業略称 "
	xSql = xSql & " FROM ((M_店舗仕入先選択 "
	xSql = xSql & " left JOIN M_仕入先営業所設定 "
	xSql = xSql & " ON (M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD) "
	xSql = xSql & " AND (M_仕入先営業所設定.店舗CD = M_店舗仕入先選択.店舗CD) "
	xSql = xSql & " AND (M_店舗仕入先選択.企業CD = M_仕入先営業所設定.企業CD)) "
	xSql = xSql & " INNER JOIN M_企業仕入先 "
	xSql = xSql & " ON (M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD) "
	xSql = xSql & " AND (M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD)) "
	xSql = xSql & " INNER JOIN M_企業 ON M_企業仕入先.企業CD = M_企業.企業CD  "
	xSql = xSql & " WHERE M_店舗仕入先選択.仕入先CD = " & aglngGyoshaCd
	
	if Session("Wk_BrcCd")<>"0" then
		xSql = xSql & " AND M_仕入先営業所設定.営業所CD = " & clng(Session("Wk_BrcCd"))
	end if
	
	agblnKigyouResultFlg = cfMkArraySearchData(xSql,agintKigyouDataCnt,agstrKigyouDataTbl,false)

	select case agblnKigyouResultFlg
	
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetKigyo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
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
Sub asMakeHTML()
'************************************************************************
'*	関数名		: Sub asMakeHTML() 
'*	機能概要	: HTML文作成
'*	引数		: 無し
'*	更新履歴	: 2009/02/09 Ver 001 版数を001とする  by 東嶋
'*				: Rev 12.8.10 バックアップセンター対応 by 吉村
'************************************************************************

	call afGetData    '日付データ取得
	
	

%>
<!--HTML本文開始-->
<body onload="	asjGetCookie();frmKensaku.TaishoFrom_Year.focus();afGetYoubiFrom();afGetYoubiTo();
				csChgSecondListValue(frmKensaku.selHaisoG,frmKensaku.selEigyo.selectedIndex,null,false,false,valHaisoG,txtHaisoG,cntHaisoG);
				csChgThirdListValue(frmKensaku.selHaisoR,frmKensaku.selEigyo.selectedIndex,frmKensaku.selHaisoG.selectedIndex,null,false,false,true,valHaisoR,txtHaisoR,cntHaisoR,1);
				csChgSecondListValue(frmKensaku.selKigyo,frmKensaku.selEigyo.selectedIndex,null,false,true,valKigyou,txtKigyou,cntKigyou);
				KiteiSentaku();asChangeKigyoText();asChangeHaisoRouteText();"
	onunload="asWindowClose();">
	<!--検索条件ヘッダ-->
	<table height="100%" width="100%" align="center">
	<tr><td>
	<form action method="POST" name="frmKensaku">	
		<!--検索条件-->
		<table WIDTH="550px" BORDER="1" CELLSPACING="1" CELLPADDING="0" align="center" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" 
				bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td align="left" bgcolor="<% = REFER_TABLE_TITLE %>"><font color="white">&nbsp;納品日</font></td>
			<td  nowrap bgcolor="<% = REFER_TABLE_FIELD %>" >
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
				<font id="YoubiFrom"></font>&nbsp;&nbsp;
			
				<td align="right" bgcolor="<% = REFER_TABLE_FIELD %>">
				<input type="button" value="入力リセット" style="HEIGHT:20x; WIDTH:80px;" name="btnReset" 
						onclick="reset();asjGetCookie();afGetYoubiFrom();afGetYoubiTo();
								csChgSecondListValue(frmKensaku.selHaisoG,frmKensaku.selEigyo.selectedIndex,null,false,false,valHaisoG,txtHaisoG,cntHaisoG);
								csChgThirdListValue(frmKensaku.selHaisoR,frmKensaku.selEigyo.selectedIndex,frmKensaku.selHaisoG.selectedIndex,wkSyokiHyojiTbl[2][this.selectedIndex],false,false,true,valHaisoR,txtHaisoR,cntHaisoR,1);
								csChgSecondListValue(frmKensaku.selKigyo,frmKensaku.selEigyo.selectedIndex,null,false,true,valKigyou,txtKigyou,cntKigyou);
								afInsSime();afGetYoubiTo();asWindowClose();asChangeKigyoText();asChangeHaisoRouteText();
								">
				</td>
		</tr>
		<tr WIDTH="43px">
			<td WIDTH="43px" align="left" bgcolor="<% = REFER_TABLE_TITLE %>"><font color="white">&nbsp;締日時</font></td>
			<td WIDTH="150px" nowrap bgcolor="<% = REFER_TABLE_FIELD %>" align="left" colspan="1" >
				<font bgcolor="<% = REFER_TABLE_FIELD %>" >&nbsp;<label id="idSentakuSime"></label></font>
			</td>
			<td align="right" bgcolor="<% = REFER_TABLE_FIELD %>">
			
			<input type="hidden" name="TxtstrWk" value=""style="HEIGHT: 20px; WIDTH: 35px">
			
				<input type="button" value="クリア" style="HEIGHT:20x; WIDTH:80px;" name="btnReset" 
						onclick="afInsSime();">
				&nbsp;&nbsp;
				<input type="button" value="検　索" style="HEIGHT:20x; WIDTH:80px;" name="btnReset" 
						onclick="asOpenTenpoSubWin('<% = aglngGyoshaCd %>',
											<% = xYear %>,
											<% = xMonth %>,
											<% = xDay %>);">
			</td>

		</tr>
		<tr >
			<td align="left" bgcolor="<% = REFER_TABLE_TITLE %>"><font color="white">&nbsp;受注日指定</font></td>
			<td  nowrap bgcolor="<% = REFER_TABLE_FIELD %>" >
				<!--年To-->
				<select size="1" name="TaishoTo_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiTo();">
				<option value='0'>　</option>
			<%
				for xIdx = xYear_First to  xYear_Last
			%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
			<%
				next 
			%>
				</select>年				
				<!--月To-->
				<select size="1" name="TaishoTo_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
				<option value='0'>　</option>
			<%
				for xIdx = 1 to  12
			%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
			<%
				next 
			%>
				</select>月
				<!--日To-->
				<select size="1" name="TaishoTo_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
				<option value='0'selected >　</option>
			<%
				for xIdx = 1 to  31
			%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
			<%
		
				next 
			%>
				</select>日
				<font id="YoubiTo"></font>
				
			&nbsp;
			</td>
			<td align="right" HEIGHT="22px" bgcolor="<% = REFER_TABLE_FIELD %>">
				<INPUT type="button" value=" 指定なし " name=btnSearchblank 
					onclick="document.frmKensaku.TaishoTo_Year.value=0;
							 document.frmKensaku.TaishoTo_Month.value=0;
							 document.frmKensaku.TaishoTo_Day.value=0;
							 afGetYoubiTo();">
			</td>
			
						
		</tr>
		<tr HEIGHT="22px">
			<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap><font color="white">&nbsp;営業所</font></td>
			<td bgcolor="<% = REFER_TABLE_FIELD %>" colspan="3">
				<select name="selEigyo" style="WIDTH:380px" 
				onchange="csChgSecondListValue(frmKensaku.selHaisoG,frmKensaku.selEigyo.selectedIndex,null,false,false,valHaisoG,txtHaisoG,cntHaisoG);
						csChgThirdListValue(frmKensaku.selHaisoR,frmKensaku.selEigyo.selectedIndex,frmKensaku.selHaisoG.selectedIndex,wkSyokiHyojiTbl[2][this.selectedIndex],false,false,true,valHaisoR,txtHaisoR,cntHaisoR,1);
						
						csChgSecondListValue(frmKensaku.selKigyo,frmKensaku.selEigyo.selectedIndex,null,false,true,valKigyou,txtKigyou,cntKigyou);
						KiteiSentaku();asChangeKigyoText();asChangeHaisoRouteText();">
				<% call csMakeList(agstrEigyoDataTbl,0,1,null,false,agintEigyoDataCnt) %>
				</select>
			</td>
		</tr>
		<tr HEIGHT="22px">
			<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap><font color="white">&nbsp;配送ルートグループ</font></td>
			<td bgcolor="<% = REFER_TABLE_FIELD %>" colspan="3">
				<select name="selHaisoG" style="WIDTH: 380px" 
				onchange="csChgThirdListValue(frmKensaku.selHaisoR,frmKensaku.selEigyo.selectedIndex,frmKensaku.selHaisoG.selectedIndex,null,false,false,true,valHaisoR,txtHaisoR,cntHaisoR,1);asChangeHaisoRouteText();">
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
				<select name="selKigyo" style="WIDTH:380px">
				<% call csMakeList(agstrKigyoDataTbl,0,1,null,true,agintKigyoDataCnt) %>
				</select>
			</td>
		</tr>

		<tr HEIGHT="22px">
			<td bgcolor="<% = REFER_TABLE_TITLE %>"><font color="white">&nbsp;店休日基点</font></td>
			<td bgcolor="<% = REFER_TABLE_FIELD %>" colspan="2" >
			<label for="rdoCompName_0"><input type="radio" name="rdoCompName" id="rdoCompName_0" value="0"  checked>納品日</label>
			<label for="rdoCompName_1"><input type="radio" name="rdoCompName" id="rdoCompName_1" value="1"  >受注日</label>
			</td>
			
		</tr>
		<tr>
			<td WIDTH="60px" HEIGHT="22px" bgcolor="<% = REFER_TABLE_TITLE %>" rowspan="2"><font color="white">&nbsp;出力条件</font></td>
			<td HEIGHT="22px" bgcolor="<% = REFER_TABLE_FIELD %>" colspan="3">
				<label for="chkKamoku"><input type="checkbox" name="chkKamoku" id="chkKamoku">店休日店舗を表示する</label>
			</td>
		</table>
		
		<input type="hidden" name="hidHakkoKbn" value="0">
		<input type="hidden" name="hidGyoshaCd" value="<%=aglngGyoshaCd%>">
		<input type="hidden" name="hidUserId" value="<%=Session("LogonID")%>">
		<input type="hidden" name="hidSessionId" value="<%=session.SessionID%>">
		<input type="hidden" name="hidPhase" value = 0>
		<input type="hidden" name="bkcenter" value="<% = Request("bkcenter") %>" />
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
//規定選択
function KiteiSentaku()
{
var selectFlg;
var SyokiEigyoCd='';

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
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by 東嶋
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

<%
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: 発注日切り替え時間をもとに日付を取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by 東嶋
'************************************************************************
function afGetData()
Dim apstrTime			'現在時間
dim xTemp

	afGetData = false

	'M_ｺﾝﾄﾛｰﾙからデータ取得
	xStr = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
	
	select case cfGetSearchData(xStr,xTemp,false)
	case SQL_DATA_NONE
	'なし
		agintError = 1
		exit function
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "asErrorHTML(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error", SESSION("PROCID"))
		agintError = 99
		exit function
	end select
	'発注日設定
	apstrTime = cfSetDatetime()
	if cstr(xTemp) > cstr(mid(apstrTime,12,5)) then
	'システム日付－1
		agstrHacchuDay = left(apstrTime,10)
	else
	'システム日付
		agstrHacchuDay = left(dateadd("d",1,apstrTime),10)
		
	end if
			
		'年始め、終わりセット
	xYear_First = DatePart("yyyy",dateadd("yyyy",-1,agstrHacchuDay))
	xYear_Last = DatePart("yyyy",dateadd("yyyy",1,agstrHacchuDay))
	
	xYear=DatePart("yyyy",agstrHacchuDay)			'当年
	xMonth=DatePart("m",agstrHacchuDay)			'当月
	xDay=DatePart("d",agstrHacchuDay)	'			'当日

	afGetData = true
	
End function
%>