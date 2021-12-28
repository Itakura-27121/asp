<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/vbscript.asp"-->
<!--#INCLUDE FILE="./apcommon.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 検索条件を表示
'*  備考        :
'*  更新履歴    : 2010/06/11 Rev 10.6.11 新規登録 by oisi
'*              : Rev 12.2.1 出荷確定ﾌﾗｸﾞを追加 by 神田
'*              : Rev 13.1.29 納品先追加対応(広島駅弁当) by 福岡
'*              : Rev 13.9.17 食材特殊フォーマット使用フラグが"2"の場合のバグ対応 by 鈴木
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<title>未検品伝票ダウンロード</title>

<script Language="JavaScript">
<%	Call csFuncIsBlank
	Call csFuncChkLength %>
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//ダウンロードボタン押下処理
function ajSubmit()
{

	//検索画面チェック
	if (parent.fraKensaku.afKensakuCheck()==false){return false;}

//桁数ﾁｪｯｸ
	//DLファイル名
	if (csFuncChkLength(document.frmDL.txtDLName,50)==false){return false};
	//DLパターン名
	if (csFuncChkLength(document.frmDL.txtDLPattern,50)==false){return false};

	//明細画面チェック
	if (afMeisaiCheck()==false){
		alert("ダウンロードする項目を選択してください");
		return false;
	}

	//DL用項目のセット
	asSetDLKoumoku();

	//SubWindowのOpen
	ajOpenWin();
	//Submit
	frmDL.submit();
}

//明細画面チェック
function afMeisaiCheck(){

var jIdx;
var jValue;

	for (jIdx=0;jIdx<frmDL.chkKoumoku.length;jIdx++){
		if (frmDL.chkKoumoku[jIdx].checked==true){
			frmDL.btnDL[0].disabled=true;
			frmDL.btnDL[1].disabled=true;
			
			frmDL.hidDLTouroku.value = 1;
			// DLパターン登録の場合はDLパターン名が入力されているかチェック
			frmDL.txtDLPattern.value=ajChkChar(frmDL.txtDLPattern.value);
			if(frmDL.txtDLPattern.value.length > 0) {
				if(! csFuncIsBlank(frmDL.txtDLPattern, "ダウンロードパターン名")) {
					// 空白文字しか入力されていなかった場合
					frmDL.btnDL[0].disabled=false;
					frmDL.btnDL[1].disabled=false;
					return true;
				}

				if(confirm("ダウンロードパターンの登録を行いますか？(キャンセルを選択した場合はダウンロードのみが行われます)")) {
					frmDL.hidDLTouroku.value = 0;
				}
			}
			return true;
		}
	}
	
	//一件もチェックされていない場合、false
	return false;
}

//DL用項目のセット
function asSetDLKoumoku()
{
	var jIdx2;
	
	// 検索日付
	for (jIdx2=0; jIdx2<parent.fraKensaku.frmKensaku.rdoDatePtn.length; jIdx2++){
		if (parent.fraKensaku.frmKensaku.rdoDatePtn[jIdx2].checked==true){
			frmDL.rdoDatePtn.value = parent.fraKensaku.frmKensaku.rdoDatePtn[jIdx2].value;
		}
	}

	// 仕入日
	frmDL.hidFromDate.value = parent.fraKensaku.frmKensaku.hidFromDate.value;
	frmDL.hidToDate.value   = parent.fraKensaku.frmKensaku.hidToDate.value;

	// 出荷確定
	for (jIdx2=0; jIdx2<parent.fraKensaku.frmKensaku.rdoShukka.length; jIdx2++){
		if (parent.fraKensaku.frmKensaku.rdoShukka[jIdx2].checked==true){
			frmDL.rdoShukka.value = parent.fraKensaku.frmKensaku.rdoShukka[jIdx2].value;
		}
	}

	// 伝票
	for (jIdx2=0; jIdx2<parent.fraKensaku.frmKensaku.rdoDenpyo.length; jIdx2++){
		if (parent.fraKensaku.frmKensaku.rdoDenpyo[jIdx2].checked==true){
			frmDL.rdoDenpyo.value = parent.fraKensaku.frmKensaku.rdoDenpyo[jIdx2].value;
		}
	}
<%
	if cint(Session("Wk_ComType"))=3 then
		If Request("selKigyo")<>"" Then
%>	// 企業
	jValue = "";
	for (jIdx2=0; jIdx2<parent.fraKensaku.frmKensaku.selKigyo.length; jIdx2++){
		if (parent.fraKensaku.frmKensaku.selKigyo[jIdx2].selected==true){
			jValue = parent.fraKensaku.frmKensaku.selKigyo[jIdx2].value;
		}
	}
	frmDL.selKigyo.value = jValue;
<%
		End If
		
%>
	// 地区
	jValue = "";
	for (jIdx2=0; jIdx2<parent.fraKensaku.frmKensaku.selChiku.length; jIdx2++){
		if (parent.fraKensaku.frmKensaku.selChiku[jIdx2].selected==true){
			if (jValue != ""){jValue = jValue + ","}
			jValue = jValue + parent.fraKensaku.frmKensaku.selChiku[jIdx2].value;
		}
	}
	frmDL.selChiku.value = jValue;

	// 業態
	jValue = "";
	for (jIdx2=0; jIdx2<parent.fraKensaku.frmKensaku.selGyotai.length; jIdx2++){
		if (parent.fraKensaku.frmKensaku.selGyotai[jIdx2].selected==true){
			if (jValue != ""){jValue = jValue + ","}
			jValue = jValue+parent.fraKensaku.frmKensaku.selGyotai[jIdx2].value;
		}
	}
	frmDL.selGyotai.value = jValue;

	// 店舗
	jValue = "";
	for (jIdx2=0; jIdx2<parent.fraKensaku.frmKensaku.selTenpo.length; jIdx2++){
		if (parent.fraKensaku.frmKensaku.selTenpo[jIdx2].selected==true){
			if (jValue != ""){jValue = jValue + ","}
			jValue = jValue+parent.fraKensaku.frmKensaku.selTenpo[jIdx2].value;
		}
	}
	frmDL.selTenpo.value = jValue;
<%
	end if
%>
	// 部門
	jValue = "";
	for (jIdx2=0; jIdx2<parent.fraKensaku.frmKensaku.selBumon.length; jIdx2++){
		if (parent.fraKensaku.frmKensaku.selBumon[jIdx2].selected==true){
			if (jValue != ""){jValue = jValue + ","}
			jValue = jValue+parent.fraKensaku.frmKensaku.selBumon[jIdx2].value;
		}
	}
	frmDL.selBumon.value = jValue;

	// 仕入先
	jValue = "";
	for (jIdx2=0; jIdx2<parent.fraKensaku.frmKensaku.selShiire.length; jIdx2++){
		if (parent.fraKensaku.frmKensaku.selShiire[jIdx2].selected==true){
			if (jValue != ""){jValue = jValue + ","}
			jValue = jValue+parent.fraKensaku.frmKensaku.selShiire[jIdx2].value;
		}
	}
	frmDL.selShiire.value = jValue;

	// 科目
	jValue = "";
	for (jIdx2=0; jIdx2<parent.fraKensaku.frmKensaku.selKamoku.length; jIdx2++){
		if (parent.fraKensaku.frmKensaku.selKamoku[jIdx2].selected==true){
			if (jValue != ""){jValue = jValue + ","}
			jValue = jValue+parent.fraKensaku.frmKensaku.selKamoku[jIdx2].value;
		}
	}
	frmDL.selKamoku.value = jValue;

	// 分類
	jValue = "";
	for (jIdx2=0; jIdx2<parent.fraKensaku.frmKensaku.selDBunrui.length; jIdx2++){
		if (parent.fraKensaku.frmKensaku.selDBunrui[jIdx2].selected==true){
			if (jValue != ""){jValue = jValue + ","}
			jValue = jValue+parent.fraKensaku.frmKensaku.selDBunrui[jIdx2].value;
		}
	}
	frmDL.selDBunrui.value = jValue;

	// 食材コード
	frmDL.txtSyokuFrom.value = parent.fraKensaku.frmKensaku.txtSyokuFrom.value;
	frmDL.txtSyokuTo.value   = parent.fraKensaku.frmKensaku.txtSyokuTo.value;

	// 食材名
	frmDL.txtSyokuNm.value = parent.fraKensaku.frmKensaku.txtSyokuNm.value;

}

//textbox入力チェック
function ajChkChar(xValue)
{	
	<%'シングルクォーテーションを削除%>
	while(xValue.search("[']")!=-1){
		xValue=xValue.replace("'", "");
	}
	<%'ダブルクォーテーションを削除%>
	while(xValue.search('["]')!=-1){
		xValue=xValue.replace('"', '');
	}
	<%'両側半角全角スペースを削除%>
	while(xValue.charAt(0)==" "||xValue.charAt(0)=="　"){xValue = xValue.slice(1,99)}
	while(xValue.charAt(xValue.length-1)==" "||xValue.charAt(xValue.length-1)=="　"){xValue = xValue.slice(0,xValue.length-1)}

	return xValue;
}

//全選択・選択解除ボタン押下処理
function ajAllChk(pFlg)
{
	var jIdx;
	for (jIdx=0;jIdx<frmDL.chkKoumoku.length;jIdx++){
		frmDL.chkKoumoku[jIdx].checked=pFlg;
	}
}

// サブウィンドウ
var subWin;
// サブウィンドウをポップアップで開く
function ajOpenWin()
{
	ajWindowClose();
	var url;
	var name;
	var style;
	
	url = '';
	
	name = 'StatusWin';
	
	var screenh=(parent.window.screen.height-100)/2;
	var screenw=(parent.window.screen.width-400)/2;
	
	style = 'width=400,height=100';
	style = style + ',left=' + screenw + ',top=' + screenh;
	style = style + ',toolbar=no,menubar=no,';
	style = style + ',scrollbar=no,status=no,location=no,resizable=no';
<%
	If afIsDebug() Then
		Response.Write vbTab & vbCRLF & vbTab & "style = 'width=900,height=650';"
		Response.Write vbCRLF & vbTab & "style = style + ',left=0,top=0';"
		Response.Write vbCRLF & vbTab & "style = style + ',toolbar=no,menubar=no,';"
		Response.Write vbCRLF & vbTab & "style = style + ',scrollbar=yes,status=yes,location=yes,resizable=yes';"
	End If
%>
	
	subWin = window.open(url, name, style);
}
// サブウィンドウを閉じる
function ajWindowClose()
{
	if (subWin!=null) {
		if (!subWin.closed) {
			subWin.close();
		}
		subWin = null;
	}
}
//// ダウンロードパターン名称テキストボックスを無効状態にする
//function afTxtDLPatternDisabled(apValue) {
//	// 登録チェックボックスのチェック状態からダウンロードパターンテキストボックス状態を制御
//	frmDL.chkDLTouroku.value = (apValue == 0) ? 1 : 0;
//	frmDL.txtDLPattern.disabled = (frmDL.chkDLTouroku.value == 0) ? false : true;
//}

//-->
</script>
</head>

<%
'変数宣言
Dim aplngKigyoCd				'所属企業コード
Dim aplngTenpoCd				'所属店舗コード
Dim apstrDLPatternId			'DLﾊﾟﾀｰﾝID
Dim apstrDLPatternNm			'DLﾊﾟﾀｰﾝ名称
Dim apintComType				'ComType(ログイン情報 3:本部,4:店舗)
Dim apintPhase					'ﾌｪｰｽﾞ
Dim apstrKoumoku()				'DL項目
Dim apstrSession				'SESSIONID
Dim apstrWkTime					'作成日時
Dim apstrDLPattern()			'DLﾊﾟﾀｰﾝ
Dim aplngDLPatternCnt
'Add -S- Rev 13.1.29 Fukuoka
Dim apintSubmitFlg				'サブミットフラグ(0:項目選択>>押下 / 1:抽出済ダウンロード押下)
Dim apintSpFmtUseFlg			'食材特殊フォーマット使用フラグ
Dim apintNouhinsakiUseFlg		'納品先使用フラグ
Dim apstrMikenpinOutputResult()	'WS_未検品ﾃﾞｰﾀ抽出結果の配列
'Add -E- Rev 13.1.29 Fukuoka

	if cfSessionChk then 
		'データベース接続
		if cfConnectDatabase then
			call asMain()
			call cfCloseDatabase
		else
			call asErrorHTML(99)
		end if
	end if
	

Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/10/04 Ver 001 版数を001とする  by 山村
'************************************************************************

	aplngKigyoCd     = Session("WK_ComCD")
	apstrSession     = Session.SessionID
	apstrDLPatternId = Left(Request("selDLPattern"), 3)
	If apstrDLPatternId = "" Or IsNull(apstrDLPatternId) Then
		apstrDLPatternId = 0
	End If
	apstrDLPatternNm = Mid(Request("selDLPattern"), 4)
	apintComType     = Session("Wk_ComType")
	apintPhase       = Request("hidPhase")

'Add -S- Rev 13.1.29 Fukuoka
	apintSubmitFlg = Request("hidSubmit")
	'M_発注基本取得
	'apintSpFmtUseFlg, apintNouhinsakiUseFlgのセット
	If Not afGetHkihonData Then
		Exit Sub
	End If
'Add -E- Rev 13.1.29 Fukuoka

'Add -S- Rev 13.1.29 Fukuoka
	'0:項目選択>>押下
	If apintSubmitFlg = 0 Then
'Add -E- Rev 13.1.29 Fukuoka

		'項目表示
		If Not(afGetData()) Then
			Exit Sub
		End If

		' ダウンロードパターン取得
		If Not afGetDLPattern Then
			Exit Sub
		End If

		'HTML作成
		Call asMakeHTML

'Add -S- Rev 13.1.29 Fukuoka
	'1:抽出済ダウンロード押下
	Else
		'WS_未検品ﾃﾞｰﾀ抽出結果の取得
		'apstrMikenpinOutputResult()のセット
		If Not(afGetMikenpinOutputResult()) Then
			Exit Sub
		End If

		'HTML作成
		Call asMakeHTML_OutputFlieList

	End If
'Add -E- Rev 13.1.29 Fukuoka

End Sub

function afGetData()
'************************************************************************
'*  関数名      : function afGetData()
'*  版数        : 001
'*  機能概要    : ダウンロード項目リスト取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/10/04 Ver 001 版数を001とする  by 山村
'*              : 2007/04/11 Rev7.4.4 DLﾊﾟﾀｰﾝ対応 by 安倍
'*              : Rev 13.1.29 納品先追加対応(広島駅弁当) by 福岡
'************************************************************************
	Dim xSql
	Dim xTable
	Dim xWhere
	Dim xTemp
'Add -S- Rev 13.1.29 Fukuoka
	Dim xWhereOutputFlg
'Add -E- Rev 13.1.29 Fukuoka

	afGetData=false

'Add -S- Rev 13.1.29 Fukuoka
	'食材特殊フォーマット使用フラグ = 0(使用しない)/納品先使用フラグ = 0(使用しない)
	If apintSpFmtUseFlg = 0 And apintNouhinsakiUseFlg = 0 Then
		xWhereOutputFlg = " AND 出力ﾌﾗｸﾞ = 0 "
	End If
	'食材特殊フォーマット使用フラグ = 1(使用する)  /納品先使用フラグ = 0(使用しない)
	If apintSpFmtUseFlg <> 0 And apintNouhinsakiUseFlg = 0 Then
		xWhereOutputFlg = " AND (出力ﾌﾗｸﾞ = 0 OR 出力ﾌﾗｸﾞ = 1)"
	End If
	'食材特殊フォーマット使用フラグ = 0(使用しない)/納品先使用フラグ = 1(使用する)
	If apintSpFmtUseFlg = 0 And apintNouhinsakiUseFlg = 1 Then
		xWhereOutputFlg = " AND (出力ﾌﾗｸﾞ = 0 OR 出力ﾌﾗｸﾞ = 2)"
	End If
	'食材特殊フォーマット使用フラグ = 1(使用する)  /納品先使用フラグ = 1(使用する)
	If apintSpFmtUseFlg <> 0 And apintNouhinsakiUseFlg = 1 Then
		xWhereOutputFlg = " AND (出力ﾌﾗｸﾞ = 0 OR 出力ﾌﾗｸﾞ = 1 OR 出力ﾌﾗｸﾞ = 2)"
	End If
'Add -E- Rev 13.1.29 Fukuoka

	xSql = "SELECT DL項目名,項目列番,集計区分,表示順位 "
'Upd -S- Rev 13.1.29 Fukuoka
'	xSql = xSql & " FROM (SELECT * FROM M_未検品伝票DL管理 WHERE 利用区分=0 AND 企業CD=0"
'	xSql = xSql & " UNION SELECT * FROM M_未検品伝票DL管理 WHERE 利用区分=" & apintComType 
'	xSql = xSql & " UNION SELECT * FROM M_未検品伝票DL管理 WHERE 利用区分=0 AND 企業CD=" & aplngKigyoCd 
'	xSql = xSql & " UNION SELECT * FROM M_未検品伝票DL管理 WHERE 利用区分=" & apintComType & " AND 企業CD=" & aplngKigyoCd & ") TBL_DL"
	xSql = xSql & " FROM (SELECT * FROM M_未検品伝票DL管理 WHERE 利用区分=0 AND 企業CD=0 " & xWhereOutputFlg
	xSql = xSql & " UNION SELECT * FROM M_未検品伝票DL管理 WHERE 利用区分=" & apintComType & " " & xWhereOutputFlg
	xSql = xSql & " UNION SELECT * FROM M_未検品伝票DL管理 WHERE 利用区分=0 AND 企業CD=" & aplngKigyoCd & " " & xWhereOutputFlg
	xSql = xSql & " UNION SELECT * FROM M_未検品伝票DL管理 WHERE 利用区分=" & apintComType & " AND 企業CD=" & aplngKigyoCd & " " & xWhereOutputFlg & ") TBL_DL"
'Upd -E- Rev 13.1.29 Fukuoka
	if Request("chkSoshikiK")<>"" then
		xWhere = xWhere & " OR SUM(条件_企業)>=1"
	end if	
	if Request("chkSoshikiC")<>"" then
		xWhere = xWhere & " OR SUM(条件_地区)>=1"
	end if	
	if Request("chkSoshikiG")<>"" then
		xWhere = xWhere & " OR SUM(条件_業態)>=1"
	end if	
	if Request("chkSoshikiT")<>"" then
		xWhere = xWhere & " OR SUM(条件_店舗)>=1"
	end if	
	if Request("chkSoshikiB")<>"" then
		xWhere = xWhere & " OR SUM(条件_部門)>=1"
	end if	
	if Request("chkDenpyoH")<>"" then
		xWhere = xWhere & " OR SUM(条件_日付)>=1"
	end if	
	if Request("chkDenpyoS")<>"" then
		xWhere = xWhere & " OR SUM(条件_仕入先)>=1"
	end if	

	if Request("chkDenpyoK")<>"" then
		xWhere = xWhere & " OR SUM(条件_科目)>=1"
	end if	
	if Request("chkDenpyoD")<>"" then
		xWhere = xWhere & " OR SUM(条件_伝票)>=1"
	end if	
	if Request("chkDenpyoDM")<>"" then
		xWhere = xWhere & " OR SUM(条件_伝票明細)>=1"
	end if	
	if Request("chkSyokuzaiD")<>"" then
		xWhere = xWhere & " OR SUM(条件_大分類)>=1"
	end if	
	if Request("chkSyokuzaiC")<>"" then
		xWhere = xWhere & " OR SUM(条件_中分類)>=1"
	end if	
	if Request("chkSyokuzaiS")<>"" then
		xWhere = xWhere & " OR SUM(条件_食材)>=1"
	end if
	
	if xWhere="" then
		xWhere = " OR SUM(条件_基本)>=1"
	end if

	xSql = xSql & " GROUP BY DL項目名,項目列番,集計区分,表示順位 HAVING " & MID(xWhere,5) & " ORDER BY 表示順位"

	select case cfMkArraySearchData(xSql,xTemp,apstrKoumoku,false)
	case SQL_NG
	'エラー
		Call csOutputLogtxt(Err.Number, "afGetData(meisai.asp) " & err.Description & "：" & xSql, "Error", SESSION("PROCID"))
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(1)
		exit function
	end select

	afGetData=true

end function
%>

<%
Function afGetDLPattern()
'************************************************************************
'*  関数名      : Function afGetDLPattern
'*  版数        : 001
'*  機能概要    : ダウンロードパターン情報を取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/04/12 Rev7.4.4 新規作成 by 安倍
'************************************************************************
Dim xSql

	afGetDLPattern = False

	xSql = "select 項目列番 from M_未検品伝票DLﾊﾟﾀｰﾝ管理 "
	xSql = xSql & " where 企業CD = " & aplngKigyoCd
	xSql = xSql & " and 更新ﾕｰｻﾞID = '" & Session("LogonID") & "' "
	xSql = xSql & " and ﾊﾟﾀｰﾝID = " & CLng(apstrDLPatternId)
	Select Case cfMkArraySearchData(xSql, aplngDLPatternCnt, apstrDLPattern, false)
		Case SQL_SUCCESS
			aplngDLPatternCnt = aplngDLPatternCnt - 1
		Case SQL_DATA_NONE
			Redim apstrDLPattern(1, 0)
			aplngDLPatternCnt = -1
		Case Else
			Call csOutputLogtxt(Err.Number, "afGetDLPattern(meisai.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
			call asErrorHTML(99)
			Exit Function
	End Select

	afGetDLPattern = True

End Function
%>

<%
'Add -S- Rev 13.1.29 Fukuoka
Function afGetHkihonData()
'************************************************************************
'*  関数名      : Function afGetHkihonData()
'*  版数        : 001
'*  機能概要    : M_発注基本データ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        : 
'*  更新履歴    : 2013/01/29 Ver 001 版数を001とする  by 福岡
'************************************************************************
Dim xSql
Dim xTemp
Dim xHkihonData()

	afGetHkihonData = False
	
	'M_伝票抽出設定_ﾊﾟﾀｰﾝよりﾊﾟﾀｰﾝIDを取得
	xSql = "SELECT 食材特殊フォーマット使用フラグ, 納品先使用フラグ FROM M_発注基本 WHERE 企業CD=" & aplngKigyoCd
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,xTemp,xHkihonData,False)
	Case SQL_DATA_NONE
		' M_発注基本にデータがない場合、0(使用しない)をセット
		apintSpFmtUseFlg = 0						'食材特殊フォーマット使用フラグ
		apintNouhinsakiUseFlg = 0					'納品先使用フラグ
		afGetHkihonData = True	
		Exit Function
	Case SQL_NG
		Call csOutputLogtxt(Err.Number, "afGetHkihonData(meisai.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
		asHTMLComment(xSql)
		Call asErrorHTML(99)
		Exit Function
	End Select

	apintSpFmtUseFlg = CInt(xHkihonData(0,0))		'食材特殊フォーマット使用フラグ
	apintNouhinsakiUseFlg = CInt(xHkihonData(1,0))	'納品先使用フラグ

	afGetHkihonData = True	

End Function

Function afGetMikenpinOutputResult()
'************************************************************************
'*  関数名      : Function afGetMikenpinOutputResult()
'*  版数        : 001
'*  機能概要    : WS_未検品ﾃﾞｰﾀ抽出結果取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        : 
'*  更新履歴    : 2013/01/29 Ver 001 版数を001とする  by 福岡
'************************************************************************
Dim xSql
Dim xTemp
Dim xMikenpinOutputResult()

	afGetMikenpinOutputResult = False
	
	'WS_未検品ﾃﾞｰﾀよりファイル情報を取得
	xSql = ""
xSql = xSql & "SELECT "
xSql = xSql & "    WS_未検品ﾃﾞｰﾀ抽出結果.ﾌｧｲﾙﾊﾟｽ "
xSql = xSql & "  , WS_未検品ﾃﾞｰﾀ抽出結果.納品日 "
xSql = xSql & "  , WS_未検品ﾃﾞｰﾀ抽出結果.抽出日時 "
xSql = xSql & "FROM( "
xSql = xSql & "    SELECT "
xSql = xSql & "        企業CD "
xSql = xSql & "      , 納品日 "
xSql = xSql & "      , MAX(抽出日時) AS 抽出日時 "
xSql = xSql & "    FROM "
xSql = xSql & "        WS_未検品ﾃﾞｰﾀ抽出結果 "
xSql = xSql & "    WHERE "
xSql = xSql & "        企業CD = " & aplngKigyoCd
xSql = xSql & "    GROUP BY "
xSql = xSql & "        企業CD "
xSql = xSql & "      , 納品日 "
xSql = xSql & ") MAX_TBL "
xSql = xSql & "INNER JOIN "
xSql = xSql & "    WS_未検品ﾃﾞｰﾀ抽出結果 "
xSql = xSql & "ON "
xSql = xSql & "    MAX_TBL.企業CD = WS_未検品ﾃﾞｰﾀ抽出結果.企業CD "
xSql = xSql & "AND "
xSql = xSql & "    MAX_TBL.納品日 = WS_未検品ﾃﾞｰﾀ抽出結果.納品日 "
xSql = xSql & "AND "
xSql = xSql & "    MAX_TBL.抽出日時 = WS_未検品ﾃﾞｰﾀ抽出結果.抽出日時 "
xSql = xSql & "ORDER BY "
xSql = xSql & "    納品日 "
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,xTemp,apstrMikenpinOutputResult,False)
	Case SQL_DATA_NONE
		Call asErrorHTML(2)
		Exit Function
	Case SQL_NG
		Call csOutputLogtxt(Err.Number, "afGetMikenpinOutputResult(meisai.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
		asHTMLComment(xSql)
		Call asErrorHTML(99)
		Exit Function
	End Select

	afGetMikenpinOutputResult = True	

End Function
'
'Add -E- Rev 13.1.29 Fukuoka
%>

<%
Sub asMakeHTML
'************************************************************************
'*  関数名      : sub asMakeHTML()
'*  版数        : 001
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/10/04 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx
Dim xBgColor
Dim xCtlNm
Dim xFlg
Dim xChecked
Dim xIdx2

	xFlg = false
%>
<body onunload="ajWindowClose();">
	<center>
	<form action="download.asp" method="POST" name="frmDL" onsubmit="return false" target="StatusWin">
	<input type="button" value="全選択"       name="btnChecked_All"  style="WIDTH: 75px" onclick="ajAllChk(true);">&nbsp;
	<input type="button" value="選択解除"     name="btnChecked_None" style="WIDTH: 75px" onclick="ajAllChk(false);">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
	<input type="button" value="ダウンロード" name="btnDL"           style="width:100px" onclick="ajSubmit();">
	<br>
	<br>
	<!--検索条件-->
	<table ALIGN="center" WIDTH="350px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = PURCHASE_TABLE_BORDERCOLOR %>" bordercolordark="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
	<tr height="22px">
		<td align="center" WIDTH="33%" bgcolor="<% = PURCHASE_TABLE_TITLE %>" nowrap>
			<font color="white">ダウンロード項目</font></td>
		<td align="center" width="17%" bgcolor="<% = PURCHASE_TABLE_FIELD %>" nowrap>要/不要</td>
		<td align="center" WIDTH="33%" bgcolor="<% = PURCHASE_TABLE_TITLE %>" nowrap>
			<font color="white">ダウンロード項目</font></td>
		<td align="center" width="17%" bgcolor="<% = PURCHASE_TABLE_FIELD %>" nowrap>要/不要</td>
	</tr>
<%
For xIdx=0 to ubound(apstrKoumoku,2) step 2	%>
	<tr height="22px">
<%	Select Case CInt(apstrKoumoku(2,xIdx))
	Case 1	
		xBgColor = "MediumBlue"
		xCtlNm   = "hidSum"
	Case 2
		xBgColor = "MidnightBlue"
		xCtlNm   = "hidAvg"
		xFlg=true
	Case Else
		xBgColor = PURCHASE_TABLE_TITLE
		xCtlNm   = "hidNormal"
	End Select
%>
		<td align="left" bgcolor="<% = xBgColor %>" nowrap>
			<font color="white"><%=apstrKoumoku(0,xIdx)%></font>
		</td>
		<td align="center" bgcolor="<% = PURCHASE_TABLE_FIELD %>" nowrap>
<%	xChecked = "checked"
	For xIdx2 = 0 To aplngDLPatternCnt
		xChecked = ""
		If CStr(apstrKoumoku(1, xIdx)) = CStr(apstrDLPattern(0, xIdx2)) Then
			'DLﾊﾟﾀｰﾝ管理テーブルに登録があるので選択状態にする
			xChecked = "checked"
			Exit For
		End If
	Next %>
			<input type="checkbox" name="chkKoumoku"  value="<%=apstrKoumoku(3,xIdx)%>" <%=xChecked%>>
			<input type="hidden"   name="<%=xCtlNm%>" value="<%=apstrKoumoku(3,xIdx)%>" >
		</td>
<%	If xIdx+1 <= Ubound(apstrKoumoku,2) Then	
		Select Case CInt(apstrKoumoku(2,xIdx+1))
		Case 1	
			xBgColor = "MediumBlue"
			xCtlNm   = "hidSum"
		Case 2
			xBgColor = "MidnightBlue"
			xCtlNm   = "hidAvg"
			xFlg     = true
		Case Else
			xBgColor = PURCHASE_TABLE_TITLE
			xCtlNm   = "hidNormal"
		End Select
%>
		<td align="left" bgcolor="<% = xBgColor %>" nowrap>
			<font color="white"><%=apstrKoumoku(0,xIdx+1)%></font></td>
		<td align="center" bgcolor="<% = PURCHASE_TABLE_FIELD %>" nowrap>
<%		xChecked = "checked"
		For xIdx2 = 0 To aplngDLPatternCnt
			xChecked = ""
			If CStr(apstrKoumoku(1, xIdx+1)) = CStr(apstrDLPattern(0, xIdx2)) Then
				'DLﾊﾟﾀｰﾝ管理テーブルに登録があるので選択状態にする
				xChecked = "checked"
				Exit For
			End If
		Next %>
			<input type="checkbox" value="<%=apstrKoumoku(3,xIdx+1)%>" name="chkKoumoku" <%=xChecked%>>
				<input type="hidden" name="<%=xCtlNm%>" value="<%=apstrKoumoku(3,xIdx+1)%>" >
			</td></tr>
<%	Else	%>
		<td align="left" bgcolor="<% = PURCHASE_TABLE_FIELD %>" nowrap colspan="2">&nbsp;</td></tr>
<%	End If	%>
<%
Next%>
	</table>

	<table ALIGN="center" WIDTH="350px">
	<tr height="20px">
		<td align="center" WIDTH="10%" bgcolor="MediumBlue" nowrap>&nbsp;</td>
		<td align="left" WIDTH="*"  nowrap>集計項目</td>
<%	If xFlg=true Then%>
		<td align="center" WIDTH="10%" bgcolor="MidnightBlue" nowrap>&nbsp;</td>
		<td align="left" WIDTH="60%" nowrap>
			<input type="radio" name="rdoAvg" id="idrdoAvg_0" value="0" checked><label for="idrdoAvg_0">集計無</label>
<!--			<input type="radio" name="rdoAvg" value="1">平均-->
			<input type="radio" name="rdoAvg" id="idrdoAvg_2" value="2"><label for="idrdoAvg_2">最高値</label>
			<input type="radio" name="rdoAvg" id="idrdoAvg_3" value="3"><label for="idrdoAvg_3">最安値</label>
		</td>
<%	End If	%>
	</tr>		
	</table>
	<table align="center" width="350px" border="0">
		<tr height="20px">
			<td align="right" width="20px"><input type="checkbox" name="chkSyokuzaiKakko" id="idchkSyokuzaiKakko" value="1" style="width:20px"></td>
			<td align="left" width="320px"><label for="idchkSyokuzaiKakko">食材CDを [] つきでダウンロード </label>(例) [0000000000001]</td>
		</tr>
	</table>
	<table align="center" width="350px" border="0">
		<tr height="20px">
			<td align="right" width="140px">ダウンロードファイル名：</td>
			<td align="left" width="200px"><input type="text" name="txtDLName" value="未検品伝票F" maxlength="50" style="width:150px"></td>
		</tr>
<%	If CStr(Session("ComType")) <> "1" Then %>
		<tr height="20px">
			<td align="right" width="140px">ダウンロードパターン名：</td>
			<td align="left" width="200px"><input type="text" name="txtDLPattern" value="<%=apstrDLPatternNm%>" maxlength="50" style="width:150px"></td>
		</tr>
<%	Else %>
		<input type="hidden" name="txtDLPattern" value="">
<%	End If %>
	</table>
	<br>
	<input type="button" value="全選択"       name="btnChecked_All"  style="WIDTH: 75px" onclick="ajAllChk(true);">&nbsp;
	<input type="button" value="選択解除"     name="btnChecked_None" style="WIDTH: 75px" onclick="ajAllChk(false);">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
	<input type="button" value="ダウンロード" name="btnDL"           style="width:100px" onclick="ajSubmit();">

	<!-- hidden項目 -->
	<input type="hidden" name="hidPhase"     value="1" >
	<input type="hidden" name="rdoDatePtn"   value="<%= Request("rdoDatePtn") %>">
	<input type="hidden" name="hidFromDate"  value="<%= Request("hidFromDate") %>">
	<input type="hidden" name="hidToDate"    value="<%= Request("hidToDate") %>">
	<input type="hidden" name="rdoShukka"    value="<%= Request("rdoShukka") %>">
	<input type="hidden" name="rdoDenpyo"    value="<%= Request("rdoDenpyo") %>">
	<input type="hidden" name="selKigyo"     value="<%= Request("selKigyo") %>">
	<input type="hidden" name="selChiku"     value="<%= Request("selChiku") %>">
	<input type="hidden" name="selGyotai"    value="<%= Request("selGyotai") %>">
	<input type="hidden" name="selTenpo"     value="<%= Request("selTenpo") %>">
	<input type="hidden" name="selBumon"     value="<%= Request("selBumon") %>">
	<input type="hidden" name="selShiire"    value="<%= Request("selShiire") %>">
	<input type="hidden" name="selKamoku"    value="<%= Request("selKamoku") %>">
	<input type="hidden" name="selDBunrui"   value="<%= Request("selDBunrui") %>">
	<input type="hidden" name="txtSyokuFrom" value="<%= Request("txtSyokuFrom") %>">
	<input type="hidden" name="txtSyokuTo"   value="<%= Request("txtSyokuTo") %>">
	<input type="hidden" name="txtSyokuNm"   value="<%= Request("txtSyokuNm") %>">
	<input type="hidden" name="chkSoshikiK"  value="<%= Request("chkSoshikiK") %>">
	<input type="hidden" name="chkSoshikiC"  value="<%= Request("chkSoshikiC") %>">
	<input type="hidden" name="chkSoshikiG"  value="<%= Request("chkSoshikiG") %>">
	<input type="hidden" name="chkSoshikiT"  value="<%= Request("chkSoshikiT") %>">
	<input type="hidden" name="chkSoshikiB"  value="<%= Request("chkSoshikiB") %>">
	<input type="hidden" name="chkDenpyoH"   value="<%= Request("chkDenpyoH") %>">
	<input type="hidden" name="chkDenpyoS"   value="<%= Request("chkDenpyoS") %>">
	<input type="hidden" name="chkDenpyoK"   value="<%= Request("chkDenpyoK") %>">
	<input type="hidden" name="chkDenpyoD"   value="<%= Request("chkDenpyoD") %>">
	<input type="hidden" name="chkDenpyoDM"  value="<%= Request("chkDenpyoDM") %>">
	<input type="hidden" name="chkSyokuzaiD" value="<%= Request("chkSyokuzaiD") %>">
	<input type="hidden" name="chkSyokuzaiC" value="<%= Request("chkSyokuzaiC") %>">
	<input type="hidden" name="chkSyokuzaiS" value="<%= Request("chkSyokuzaiS") %>">
	<input type="hidden" name="hidDLTouroku">
	</center>
	</form>
	
</body>
</html>
<%
End Sub
%>

<%
'Add -S- Rev 13.1.29 Fukuoka
Sub asMakeHTML_OutputFlieList
'************************************************************************
'*  関数名      : sub asMakeHTML_OutputFlieList()
'*  版数        : 001
'*  機能概要    : HTML文作成(抽出済ダウンロードファイル一覧)
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2013/01/29 Ver 001 版数を001とする  by 福岡
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
Dim xIdx
Dim xFileNm

%>
<body onunload="ajWindowClose();">
	<center>
	<P><font color="red"><b>ダウンロードファイル名のリンクを右クリックして「<% = cfGetSaveCommandName() %>」を選択して下さい。</b></font>
	</center>
	<br>
	<table ALIGN="center" WIDTH="350px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = PURCHASE_TABLE_BORDERCOLOR %>" bordercolordark="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
	<tr height="22px">
		<td align="center" WIDTH="50%" bgcolor="<% = PURCHASE_TABLE_TITLE %>" nowrap>
			<font color="white">ダウンロードファイル名</font></td>
		<td align="center" WIDTH="20%" bgcolor="<% = PURCHASE_TABLE_TITLE %>" nowrap>
			<font color="white">納品日</font></td>
		<td align="center" WIDTH="30%" bgcolor="<% = PURCHASE_TABLE_TITLE %>" nowrap>
			<font color="white">抽出日時</font></td>
	</tr>
<%
For xIdx=0 to ubound(apstrMikenpinOutputResult,2)
%>
	<tr height="22px">
		<td align="left" bgcolor="<% = PURCHASE_TABLE_FIELD %>" nowrap>
<%
	xFileNm = Split(apstrMikenpinOutputResult(0, xIdx),"\")(ubound(Split(apstrMikenpinOutputResult(0, xIdx),"\")))
%>
			<a href="<%=apLoadAlias & "\" & xFileNm%>"><%=xFileNm%>
			</a>
		</td>
		<td align="left" bgcolor="<% = PURCHASE_TABLE_FIELD %>" nowrap><%=apstrMikenpinOutputResult(1, xIdx)%></td>
		<td align="left" bgcolor="<% = PURCHASE_TABLE_FIELD %>" nowrap><%=apstrMikenpinOutputResult(2, xIdx)%></td>
	</tr>
<%
Next
%>
	</table>
</body>
</html>
<%
End Sub
'Add -E- Rev 13.1.29 Fukuoka
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名      : Sub asErrorHTML(pErr)
'*  版数        : 001
'*  機能概要    : DBエラー時のHTML文作成
'*  引数        : pErr :エラーの種類
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/10/01 Ver 001 版数を001とする  by 山村
'*              : Rev 13.1.29 納品先追加対応(広島駅弁当) by 福岡
'************************************************************************
Dim xMsg  'エラーメッセージ
	
	'エラー分別
	select case cint(pErr)
	case 1
		xMsg = "DLできる項目がありませんでした"
'Add -S- Rev 13.1.29 Fukuoka
	Case 2
		xMsg="抽出済ダウンロードファイルがありません"
'Add -E- Rev 13.1.29 Fukuoka
	case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
%>
<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = xMsg %><strong></font>
	</td></tr>
	</table>
	</center>

</body>
</html>
	
<%
end sub
%>
