<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*	ファイル名	: list.asp
'*	機能概要	: 検索条件表示
'*	備考		: SVR機能
'*	更新履歴	: 2010/03/04 Ver 001 新規作成 by 鈴木
'*				: 2010/12/28 Rev 10.12.28 ﾊﾞｸﾞ修正;検索部のﾎﾟｯﾌﾟ画面を表示 by 神田
'*				: Rev 12.6.26 【案件No.369】[アイビイケイ] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*  　　　　　　: Rev 12.8.24  発注コメント機能追加対応 by tamura
'*				: 2012/12/25 Rev 12.12.25 帳票のポップアップ機能追加　by 渡邉
'************************************************************************
	
	'■ 変数宣言
	Dim aplngKigyoCd		'引継企業コード
	Dim apintComType		'ComType
	Dim aplngTenpoCd		'引継店舗コード
	Dim apstrUserId			'ﾛｸﾞｵﾝﾕｰｻﾞｰID
	Dim apstrKitenbi		'基点日
	'店舗選択用配列/件数
	Dim aparrTenpoDataTbl()
    Dim apintTenpoDataCnt
    Dim apstrTenpoData		'全店舗ｺｰﾄﾞ格納文字列
    '部門選択用配列/件数
    Dim aparrBumonDataTbl()
    Dim apintBumonDataCnt
	'科目選択用配列/件数
	Dim aparrKamokuDataTbl()
	Dim apintKamokuDataCnt
	'仕入先選択用配列/件数
	Dim aparrShiireDataTbl()
	Dim apintShiireDataCnt
	
	Dim apstrLblNouhinbiDate	'納品日ラベル
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script language="JavaScript">
<!--

// ブラウザの戻るボタンを無効化
	history.forward();

// 指定日チェック(プレビューボタン押下時)
function afShiteiChk(intPhase)
{
	ajCloseWin();
	
	var xintPop       = frmSearch.hidPop.value;
	
	// クッキー値保存
	csSetCookie("DefaultShutsuryokuKubun", frmSearch.hidKubun.value);
	csSetCookie("DefaultShutsuryokuJun", frmSearch.hidOrder.value);
	csSetCookie("DefaultHyojiTani", frmSearch.hidTani.value);
	csSetCookie("DefaultShokuzaiCD", frmSearch.hidDisp.value);
	csSetCookie("DefaultSelKikann", frmSearch.selKikan.selectedIndex);
	csSetCookie("DefaultDispNaiyou", frmSearch.hidDispNaiyou.value);
	csSetCookie("DefaultHattyuComment", frmSearch.hidHattyuCommentChkFlg.value);
	csSetCookie("DefaultPop"       , xintPop);
	
	// 指定日妥当チェック
	<% csChkDate "parent.fraList.document.frmSearch.selYear", _
			     "parent.fraList.document.frmSearch.selMonth", _
			     "parent.fraList.document.frmSearch.selDay" %>
	
	// 出力順チェック
//del sta Rev 10.12.28 
/*	if (document.frmSearch.hidDispNaiyou.value == "0") {
		// 表示内容が"数量"の場合、特定の出力は指定不可
		if ((document.frmSearch.selSyuturyokuJyun.selectedIndex == 9)
				|| (document.frmSearch.selSyuturyokuJyun.selectedIndex == 10)
				|| (document.frmSearch.selSyuturyokuJyun.selectedIndex == 11)) {
			alert("表示内容が数量の場合、選択された出力順を出力することは出来ません。");
			return false;
		}
	}*/
//del end Rev 10.12.28
//add sta Rev 10.12.28
	// 出力順チェック
	if (document.frmSearch.hidDispNaiyou.value == "0") {
		// 表示内容が"数量"の場合、特定の出力は指定不可
		if ((document.frmSearch.selSyuturyokuJyun.selectedIndex == 11)
				|| (document.frmSearch.selSyuturyokuJyun.selectedIndex == 12)
				|| (document.frmSearch.selSyuturyokuJyun.selectedIndex == 13)) {
			alert("表示内容が数量の場合、選択された出力順を出力することは出来ません。");
			return false;
		}
	}
//add end Rev 10.12.28
	
	//発注コメント表示によるアラート表示
	if(document.frmSearch.hidHattyuCommentUseFlg.value == 1){
		if(document.frmSearch.chkHattyuCommentDisp.checked == true){
			if (((document.frmSearch.selSyuturyokuJyun.selectedIndex != 4)
					&& (document.frmSearch.selSyuturyokuJyun.selectedIndex != 5)
					&& (document.frmSearch.selSyuturyokuJyun.selectedIndex != 6))
					|| (document.frmSearch.hidDispNaiyou.value == 1)) {
				if (confirm("発注コメントは表示されません。よろしいですか？\n（詳細は 各項目の説明 を参照ください。）")==false){
					return false;
				}
			}
		}
	}
	parent.fraCommand.preview.disabled=true;
	parent.fraCommand.preview.src="../images/preview_disable.gif";
	if (intPhase=="0") {
		document.frmSearch.hidPhase.value="0"
	} else {
		document.frmSearch.hidPhase.value="2"
	}
//add sta Rev 10.12.28
	var xIdx;
	// 特定の出力順の場合、食材CD表示で固定
	if ((document.frmSearch.selSyuturyokuJyun.selectedIndex == 11)
			|| (document.frmSearch.selSyuturyokuJyun.selectedIndex == 12)
			|| (document.frmSearch.selSyuturyokuJyun.selectedIndex == 13)) {
		document.frmSearch.hidDisp.value = 1;
	}else{
		//現在選択されている値をｾｯﾄ
		for(xIdx = 0; xIdx < document.frmSearch.radDisp.length; xIdx++) {
			if(document.frmSearch.radDisp(xIdx).checked == true) {
				document.frmSearch.hidDisp.value = document.frmSearch.radDisp(xIdx).value;
			}
		}
	}
//add end Rev 10.12.28
	
}
//発注コメント表示チェックボックス押下時処理
function asChkHattyuComment(){
	//発注コメント
	if(document.frmSearch.chkHattyuCommentDisp.checked == true){
		document.frmSearch.hidHattyuCommentChkFlg.value = 1
	}else{
		document.frmSearch.hidHattyuCommentChkFlg.value = 0
	}
}
// 曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmSearch.selYear", _
					"document.frmSearch.selMonth", _
					"document.frmSearch.selDay","idYobi" %>
	return true;
}

var helpWin;
function ajOpenHelp(){
var xWidth
var xHeight
	ajCloseWin();
	if(document.frmPop.hidHattyuCommentReportFlg.value == 1){
		xWidth = 680;
		xHeight = 380;
	}else{
		xWidth = 600;
		xHeight = 300;
	}
	helpWin = window.open('',"HelpWin","width=" + xWidth + ",height=" + xHeight + ",toolbar=no,menubar=no,scrollbars=no,statusbar=no,locationbar=no,resizable=yes");
	frmPop.submit();
}

function ajCloseWin(){
	if (helpWin==null){
		return true;}
	helpWin.close();
}

function afGetCookie() {
	var xIdx;
	var apintShutsuryokuKubun = csGetCookie("DefaultShutsuryokuKubun");// 出力区分
	var apintShutsuryokuJun = csGetCookie("DefaultShutsuryokuJun");// 出力順
	var apintHyojiTani = csGetCookie("DefaultHyojiTani");// 表示単位
	var apintShokuzaiCD = csGetCookie("DefaultShokuzaiCD");// 食材CD表示
	var apintSelKikann = csGetCookie("DefaultSelKikann");// 期間
	var apintDispNaiyou = csGetCookie("DefaultDispNaiyou");// 表示内容
	var apintHattyuCommentFlg = csGetCookie("DefaultHattyuComment");// 出力区分(発注コメント表示)
	var xintPop       = csGetCookie("DefaultPop");// ポップアップ表示
	
	// 出力区分
	for(xIdx = 0; xIdx < document.frmSearch.radKubun.length; xIdx++) {
		if(document.frmSearch.radKubun(xIdx).value == apintShutsuryokuKubun) {
			document.frmSearch.radKubun(xIdx).checked = true;
			document.frmSearch.hidKubun.value = apintShutsuryokuKubun;
		}
	}
	// 出力順
	if(apintShutsuryokuJun == ""){apintShutsuryokuJun = "0";}
	for(xIdx = 0 ; xIdx < document.frmSearch.selSyuturyokuJyun.length ; xIdx++) {
		if(xIdx == parseInt(apintShutsuryokuJun)) {
			document.frmSearch.selSyuturyokuJyun.options[xIdx].selected = true;
			document.frmSearch.hidOrder.value = apintShutsuryokuJun
		}
	}
	// 表示単位
	for(xIdx = 0; xIdx < document.frmSearch.radTani.length; xIdx++) {
		if(document.frmSearch.radTani(xIdx).value == apintHyojiTani) {
			document.frmSearch.radTani(xIdx).checked = true;
			document.frmSearch.hidTani.value = apintHyojiTani;
		}
	}
	// 食材CD表示
	for(xIdx = 0; xIdx < document.frmSearch.radDisp.length; xIdx++) {
		if(document.frmSearch.radDisp(xIdx).value == apintShokuzaiCD) {
			document.frmSearch.radDisp(xIdx).checked = true;
			document.frmSearch.hidDisp.value = apintShokuzaiCD;
		}
	}
	// 期間
	if (document.frmSearch.selKikan[apintSelKikann] != undefined) {
		document.frmSearch.selKikan[apintSelKikann].selected = true;
	}
	// 表示内容
	if (document.frmSearch.radDispNaiyou[apintDispNaiyou] != undefined) {
		document.frmSearch.radDispNaiyou[apintDispNaiyou].checked = true;
		document.frmSearch.hidDispNaiyou.value = apintDispNaiyou;
	}
	//発注コメント
	if (document.frmSearch.chkHattyuCommentDisp != undefined) {
		if (document.frmSearch.hidHattyuCommentUseFlg.value == 1){
			if (apintHattyuCommentFlg == 1){
				document.frmSearch.chkHattyuCommentDisp.checked = true;
				document.frmSearch.hidHattyuCommentChkFlg.value = apintHattyuCommentFlg;
			}
		}else{
			document.frmSearch.chkHattyuCommentDisp.checked = false;
			document.frmSearch.hidHattyuCommentChkFlg.value = 0;
		}
	}
	// ポップアップ確認
	if (frmSearch.chkPop != undefined) {
		if (xintPop == 0) {	
			frmSearch.chkPop.checked = false;
			frmSearch.chkPop.value = xintPop;
			frmSearch.hidPop.value=0;
		} else {
			frmSearch.chkPop.checked = true;
			frmSearch.chkPop.value = xintPop;
			frmSearch.hidPop.value=1;
		} 
	}
}
// ポップアップ確認処理
function afPopChk()
{	
	// ポップアップ確認
	if (frmSearch.hidPop.value==1){
		return false;
	}
	return true;
}
//-->
</script>
</head>

<%
	
	'■ 関数呼び出し
	'クッキー処理
	Call csGetCookie
	Call csSetCookie
	'親子ドロップダウンリスト
    Call csChgSecondListValue
	
	'主処理
	Call asMain()
%>

<%
Sub asMain()
'************************************************************************
'*	関数名		: sub asMain()
'*	機能概要	: メイン処理
'*	引数		: 無し
'*	備考		:
'*	更新履歴	: 2010/03/04 Ver 001 新規作成 by 鈴木
'*				: Rev 12.6.26 【案件No.369】[アイビイケイ] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'引継情報を変数に格納
	aplngKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngTenpoCd = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apintComType = CInt(Trim(CStr(Session("wk_ComType"))))
	apstrUserId  = Trim(CStr(Session("LogonID")))
	
	'DB接続
	If Not cfConnectDatabase() Then
		Call csOutputLogTxt(err.number, "asMain(list.asp):DB接続エラー(" & err.Description & ")", "Error", "ghr193")
		Call asDispHTML(99)
		Exit Sub
	End If
	
	'納品日ラベル取得
	If Not afGetLblNouhinbiDate(SESSION("WK_ComCD"), apstrLblNouhinbiDate) Then
		apstrLblNouhinbiDate = "納品日"
	End If
	
	'基点日の取得
	Select Case cfGetKijunbi(aplngKigyoCd, apstrKitenbi, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "asMain(list.asp):基点日取得エラー(" & err.Description & ")", "Error", "ghr193")
			Call cfCloseDatabase
			Call asDispHTML(99)
			Exit Sub
		Case SQL_DATA_NONE
			Call cfCloseDatabase
			Call asDispHTML(0)
			Exit Sub
	End Select
	
	'店舗マスタの情報取得
	If Not afGetTenpo() Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'科目マスタを検索し、データを配列に格納
	If Not afGetKamoku() Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'部門マスタの情報取得
	If Not afGetBumon() Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'仕入先マスタを検索し、データを配列に格納
	If Not afGetShiire() Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'DB接続解除
	Call cfCloseDatabase
	
	'HTML生成
	Call asMakeHTML
	
End Sub



Function afGetLblNouhinbiDate(ByVal vKigyoCd, ByRef rValue)
'************************************************************************
'*	関数名		: Function afGetLblNouhinbiDate()
'*	機能概要	: 納品日ラベル取得
'*	引数		: ByVal vKigyoCd      :企業CD(IN)
'*				: ByRef rValue        :納品日ラベル(OUT)
'*	戻り値		: True:成功 False:失敗
'*	備考		: 
'*	更新履歴	: Rev 12.6.26 【案件No.369】[アイビイケイ] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
Dim xTemp
	
	afGetLblNouhinbiDate = False
	
	'M_部門検索
	xStr = ""
	xStr = xStr & "SELECT 置換ﾗﾍﾞﾙ"
	xStr = xStr & "  FROM MNT_特別ﾗﾍﾞﾙ置換"
	xStr = xStr & " WHERE 企業区分=3"
	xStr = xStr & "   AND 企業CD=" & vKigyoCd
	xStr = xStr & "   AND 元ﾗﾍﾞﾙ='納品日'"
	'SQL実行
	Select Case cfGetSearchData(xStr, xTemp, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetLblNouhinbiDate(list.asp):" & err.Description & "【SQL】" & xStr, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			rValue = "納品日"
		Case SQL_SUCCESS
			rValue = xTemp
	End Select
	
	'正常終了
	afGetLblNouhinbiDate = True
	
End Function


Function afGetTenpo()
'************************************************************************
'*	関数名		: Function afGetTenpo() 
'*	機能概要	: 検索条件の店舗データ取得
'*	引数		: 無し
'*	戻り値		: True:成功 False:失敗
'*	備考		:
'*	更新履歴	: 2010/03/04 Ver 001 新規作成 by 鈴木
'*  　　　　　　: Rev 12.8.24  発注コメント機能追加対応 by tamura
'************************************************************************
    Dim xSql
    Dim xIdx
	
	afGetTenpo = False
	
	'店舗配列取得
	Select Case cfGetTenpoSVR_withNoSelect(aplngKigyoCd, apstrUserId, apstrKitenbi, "", apintTenpoDataCnt, aparrTenpoDataTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpo(list.asp):店舗配列取得エラー(" & err.Description & ")", "Error","ghr193")
			Call asDispHTML(99)
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			Call asDispHTML(1)
			Exit Function
	End Select
	
	'全取得企業CD+店舗CDのCSVを生成
	apstrTenpoData = ""
	For xIdx = 0 To apintTenpoDataCnt - 1
		If apstrTenpoData <> "" Then
			apstrTenpoData = apstrTenpoData & ","
		End If
		apstrTenpoData = apstrTenpoData & "'" & Trim(CStr(aparrTenpoDataTbl(0,xIdx))) & "'"
	Next
	
	afGetTenpo = True
End Function
%>


<%
Function afGetKamoku()
'************************************************************************
'*	関数名		: Function afGetKamoku() 
'*	機能概要	: 検索条件部の科目名データセット
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*	更新履歴	: 2010/03/04 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xSql

	afGetKamoku = False

	xSql = ""
	xSql = xSql & "SELECT CASE WHEN M_店舗.企業CD = " & aplngKigyoCd
	xSql = xSql & "            THEN '00000000'"
	xSql = xSql & "            ELSE RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
	xSql = xSql & "        END + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) AS 企業店舗CD"
	xSql = xSql & "     , M_科目.科目CD"
	xSql = xSql & "     , M_科目.科目名称"
	xSql = xSql & "  FROM M_科目"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_科目.企業CD = M_店舗.企業CD"
	xSql = xSql & " WHERE Right('0000000' + Convert(Varchar, M_店舗.企業CD), 8)"
	xSql = xSql & "       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) IN (" & apstrTenpoData & ")"
	xSql = xSql & "   AND M_科目.集計区分=0"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       企業店舗CD"
	xSql = xSql & "     , M_科目.科目CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintKamokuDataCnt, aparrKamokuDataTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKamoku(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ghr193")
			Call asDispHTML(99)
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			Call asDispHTML(2)
			Exit Function
	End Select
	
	'子セレクトボックスの配列設定(店舗 - 科目)
	cgstrSecondValueNm	= "valKamoku"								'科目リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtKamoku"									'科目リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntKamoku"								'科目リストカウント JAVA格納配列名
	Call csMoveArray(aparrTenpoDataTbl,cgintFirst)					'配列セット(店舗)
	Call csMoveArray(aparrKamokuDataTbl,cgintSecond)				'配列セット(科目)
	Call csMakeSecondArray(SQL_SUCCESS, apintTenpoDataCnt,3,0,1,2)	'Java配列セット
	
	afGetKamoku = True
End Function
%>


<%
Function afGetBumon()
'************************************************************************
'*	関数名		: Function afGetBumon() 
'*	機能概要	: 検索条件の部門データ取得
'*	引数		: 無し
'*	戻り値		: True:成功 False:失敗
'*	備考		:
'*	更新履歴	: 2010/03/04 Ver 001 新規作成 by 鈴木
'*				: Rev 12.6.26 【案件No.369】[アイビイケイ] 終了日付を参照するように修正 by 吉村
'************************************************************************
    Dim xSql
	Dim xResult
	
	afGetBumon = False
	
	xSql = ""
	xSql = xSql & "SELECT CASE WHEN M_部門.企業CD = " & aplngKigyoCd
	xSql = xSql & "            THEN '00000000'"
	xSql = xSql & "            ELSE RIGHT('0000000' + CONVERT(Varchar, M_部門.企業CD), 8)"
	xSql = xSql & "        END + RIGHT('000' + CONVERT(Varchar, M_部門.店舗CD), 4) AS 企業店舗CD"
	xSql = xSql & "     , 部門CD"
	xSql = xSql & "     , 部門名称"
	xSql = xSql & "  FROM M_部門"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_部門.企業CD = M_店舗.企業CD"
	xSql = xSql & "   AND M_部門.店舗CD = M_店舗.店舗CD"
	xSql = xSql & " WHERE RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
	xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) IN (" & apstrTenpoData & ")"
	xSql = xSql & "   AND 終了日付 >= '" & Format(Now,"yyyy/mm/dd") & "'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       企業店舗CD"
	xSql = xSql & "     , 部門CD"
	'SQL実行
	xResult = cfMkArraySearchData(xSql, apintBumonDataCnt, aparrBumonDataTbl, False)
	Select Case xResult
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetBumon(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ghr193")
			Call asDispHTML(99)
			Exit Function
	End Select
	
	'子セレクトボックスの配列設定(店舗 - 部門)
	cgstrSecondValueNm	= "valBumon"								'部門リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtBumon"									'部門リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntBumon"								'部門リストカウント JAVA格納配列名
	Call csMoveArray(aparrTenpoDataTbl,cgintFirst)					'配列セット(店舗)
	Call csMoveArray(aparrBumonDataTbl,cgintSecond)					'配列セット(部門)
	Call csMakeSecondArray(xResult, apintTenpoDataCnt,3,0,1,2)		'Java配列セット
	
	afGetBumon = True
End Function
%>


<%
Function afGetShiire()
'************************************************************************
'*	関数名		: Function afGetShiire() 
'*	機能概要	: 検索条件の仕入先データ取得
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*	更新履歴	: 2010/03/04 Ver 001 新規作成 by 鈴木
'*				: Rev 12.6.26 【案件No.369】[アイビイケイ] 配送店舗が自分自身を選ばないように修正 by 吉村
'*  　　　　　　: Rev 12.8.24  発注コメント機能追加対応 by tamura
'************************************************************************
	Dim xIdx
	Dim xSql
	
	afGetShiire = False
	
	xSql = ""
	xSql = xSql & "SELECT 企業店舗CD,キーCD,仕入先略称,優先順位,表示順 "
	xSql = xSql & ",SUM(発注時コメント使用区分) AS 発注時コメント使用区分 "
	xSql = xSql & " FROM ( "
	'M_店舗仕入先選択から仕入先取得(店舗選択時のみ)
	xSql = xSql & "SELECT CASE WHEN M_店舗仕入先選択.企業CD = " & aplngKigyoCd
	xSql = xSql & "            THEN '00000000'"
	xSql = xSql & "            ELSE RIGHT('0000000' + CONVERT(Varchar, M_店舗仕入先選択.企業CD), 8)"
	xSql = xSql & "        END + RIGHT('000' + CONVERT(Varchar, M_店舗仕入先選択.店舗CD), 4) AS 企業店舗CD"
	xSql = xSql & "     , '0' + Right('00000000' + Convert(Varchar, M_店舗仕入先選択.仕入先CD), 8) AS キーCD"
	xSql = xSql & "     , M_企業仕入先.仕入先略称"
	xSql = xSql & "     , M_店舗仕入先選択.優先順位"
	xSql = xSql & "     , 2 AS 表示順 "
	xSql = xSql & "     , isnull(M_取引設定.発注時コメント使用区分,0) as 発注時コメント使用区分 "
	xSql = xSql & "  FROM M_店舗仕入先選択"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_企業仕入先"
	xSql = xSql & "    ON M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
	xSql = xSql & "   AND M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
	xSql = xSql & " LEFT JOIN M_取引設定 "
	xSql = xSql & " ON M_取引設定.企業CD = M_企業仕入先.企業CD "
	xSql = xSql & " AND M_取引設定.仕入先CD = M_企業仕入先.仕入先CD "
	xSql = xSql & " WHERE Right('00000000' + Convert(Varchar, M_店舗仕入先選択.企業CD), 8)" 
	xSql = xSql & "        + Right('0000' + Convert(Varchar, M_店舗仕入先選択.店舗CD), 4) IN (" & apstrTenpoData & ")"
	'M_企業仕入先から仕入先取得(店舗未選択時のみ)
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT DISTINCT '0' AS 企業店舗CD"
	xSql = xSql & "     , '0' + Right('00000000' + Convert(Varchar, M_企業仕入先.仕入先CD), 8) AS キーCD"
	xSql = xSql & "     , M_企業仕入先.仕入先略称"
	xSql = xSql & "     , 0 AS 優先順位"
	xSql = xSql & "     , 2 AS 表示順 "
	xSql = xSql & "     , isnull(M_取引設定.発注時コメント使用区分,0) as 発注時コメント使用区分 "
	xSql = xSql & "  FROM M_企業仕入先"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_企業仕入先.企業CD = M_店舗.企業CD"
	xSql = xSql & " LEFT JOIN M_取引設定 "
	xSql = xSql & " ON M_取引設定.企業CD = M_企業仕入先.企業CD "
	xSql = xSql & " AND M_取引設定.仕入先CD = M_企業仕入先.仕入先CD "
	xSql = xSql & " WHERE Right('00000000' + Convert(Varchar, M_店舗.企業CD), 8)" 
	xSql = xSql & "        + Right('0000' + Convert(Varchar, M_店舗.店舗CD), 4) IN (" & apstrTenpoData & ")"
	'配送部門を仕入先として絞込み条件項目に追加
	For xIdx = 0 To 1
		'xIdx=0:店舗選択有り 1:店舗選択無し
		xSql = xSql & " UNION "
		If xIdx = 0 Then
			xSql = xSql & "SELECT CASE WHEN M_店舗.企業CD = " & aplngKigyoCd
			xSql = xSql & "            THEN '00000000'"
			xSql = xSql & "            ELSE RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
			xSql = xSql & "        END + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) AS 企業店舗CD"
			xSql = xSql & "     , '1' + Right('00000000' + Convert(Varchar, 配送店舗.店舗CD), 8) AS キーCD"
			xSql = xSql & "     , '(配送)' + 配送店舗.店舗名称 AS 仕入先略称"
			xSql = xSql & "     , 99 AS 優先順位"
			xSql = xSql & "     , 3 AS 表示順 "
			xSql = xSql & "     , 0 as 発注時コメント使用区分 "
		Else
			xSql = xSql & "SELECT DISTINCT '0' AS 企業店舗CD"
			xSql = xSql & "     , '1' + Right('00000000' + Convert(Varchar, 配送店舗.店舗CD), 8) AS キーCD"
			xSql = xSql & "     , '(配送)' + 配送店舗.店舗名称 AS 仕入先略称"
			xSql = xSql & "     , 99 AS 優先順位"
			xSql = xSql & "     , 1 AS 表示順 "
			xSql = xSql & "     , 0 as 発注時コメント使用区分 "
		End If
		xSql = xSql & "  FROM M_店舗"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_店舗 配送店舗"
		xSql = xSql & "    ON M_店舗.企業CD = 配送店舗.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD <> 配送店舗.店舗CD"
		xSql = xSql & " WHERE 配送店舗.店舗区分 = 2"
		xSql = xSql & "   AND Right('00000000' + Convert(Varchar, M_店舗.企業CD), 8)" 
		xSql = xSql & "        + Right('0000' + Convert(Varchar, M_店舗.店舗CD), 4) IN (" & apstrTenpoData & ")"
	Next
	xSql = xSql & " ) AS 仕入先テーブル "
	xSql = xSql & " GROUP BY 企業店舗CD,キーCD,仕入先略称,優先順位,表示順 "
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       企業店舗CD"
	xSql = xSql & "     , 表示順"
	xSql = xSql & "     , 優先順位"
	xSql = xSql & "     , キーCD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintShiireDataCnt, aparrShiireDataTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ghr193")
			Call asDispHTML(99)
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			Call asDispHTML(3)
			Exit Function
	End Select
	
	'子セレクトボックスの配列設定(店舗 - 仕入先)
	cgstrSecondValueNm	= "valShiire"								'仕入先リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtShiire"									'仕入先リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntShiire"								'仕入先リストカウント JAVA格納配列名
	Call csMoveArray(aparrTenpoDataTbl,cgintFirst)					'配列セット(店舗)
	Call csMoveArray(aparrShiireDataTbl,cgintSecond)				'配列セット(仕入先)
	Call csMakeSecondArray(SQL_SUCCESS, apintTenpoDataCnt,3,0,1,2)	'Java配列セット
	
	afGetShiire = True
End Function
%>


<%
Sub asMakeHTML
'************************************************************************
'*	関数名		: asMakeHTML() 
'*	機能概要	: 検索条件の表示
'*	引数		: 無し
'*	備考		: 
'*	更新履歴	: 2010/03/04 Ver 001 新規作成 by 鈴木
'*				: Rev 12.6.26 【案件No.369】[アイビイケイ] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*  　　　　　　: Rev 12.8.24  発注コメント機能追加対応 by tamura
'*				: 2012/12/25 Rev 12.12.25 帳票のポップアップ機能追加　by 渡邉
'************************************************************************
	Dim xIdx
	Dim xNowYear 
	Dim xNowMonth
	Dim xNowDay
	Dim xSetSelBumon
	Dim xSetSelKamoku
	Dim xSetSelShiire
	Dim xHattyuCommentUseFlg
	Dim xHattyuCommentDisp
		
	'システム日付取得
	xNowYear  = CLng(DatePart("yyyy",now))
	xNowMonth = CInt(DatePart("m",now))
	xNowDay   = CInt(DatePart("d",now))
	
	'部門選択、仕入先選択のリスト更新関数のセット
	xSetSelKamoku = "csChgSecondListValue(frmSearch.selKamoku, frmSearch.selTenpo.selectedIndex, null, false, true, valKamoku, txtKamoku, cntKamoku);"
	xSetSelBumon  = "csChgSecondListValue(frmSearch.selBumon , frmSearch.selTenpo.selectedIndex, null, false, true, valBumon, txtBumon, cntBumon);"
	xSetSelShiire = "csChgSecondListValue(frmSearch.selShiire, frmSearch.selTenpo.selectedIndex, null, false, true, valShiire, txtShiire, cntShiire);"
	
	'発注コメント表示判断
	xHattyuCommentUseFlg = 0
	for xIdx = 0 to apintShiireDataCnt -1
		if cint(aparrShiireDataTbl(5,xIdx)) > 0 then
			xHattyuCommentUseFlg = 1
			exit for
		end if
	next
	if xHattyuCommentUseFlg = 1 then
		xHattyuCommentDisp = "block"
	else
		xHattyuCommentDisp = "none"
	end if
	
	'HTML生成開始
%>
<body onload="<%=xSetSelKamoku%><%=xSetSelBumon%><%=xSetSelShiire%>afGetYoubi();afGetCookie();" onunload="ajCloseWin();">
<form action="../ghr190/crw.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<table width="450px" border="1" cellspacing="1" cellpadding="0" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
	<%'出力区分(hidKubun) - 0:発注実績、1:納品予定%>
	<%'入力リセットボタン%>
	<tr height="20px">
		<td width="70px" bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">出力区分</font>
		</td>
		<td width="300px" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
			<table border="0" cellspacing="0" cellpadding="0">
				<tr>
					<td>
						<input type="radio" name="radKubun" id="radKubun_0" value="0" onclick="hidKubun.value=this.value" checked>
						<label for="radKubun_0">
							発注実績
						</label>
						<input type="radio" name="radKubun" id="radKubun_1" value="1" onclick="hidKubun.value=this.value" >
						<label for="radKubun_1">
							納品予定
						</label>
					</td>
					<td>
						<div id="divHattyuCommentCheckbox" style="display:<%=xHattyuCommentDisp%>;">
							&nbsp;<input type="checkbox" name="chkHattyuCommentDisp" id="HattyuCommentCheckbox" onclick="asChkHattyuComment();">
						</div>
					</td>
					<td>
						<label for="HattyuCommentCheckbox" style="display:<%=xHattyuCommentDisp%>;">
							発注コメント表示
						</label>
					</td>
				</tr>
			</table>
			<input type="hidden" name="hidHattyuCommentChkFlg">
			<input type="hidden" name="hidHattyuCommentUseFlg" value="<%=xHattyuCommentUseFlg%>">
			<input type="hidden" name="hidKubun" value="0" >
		</td>
		<td width="80px" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
			<input type="button" name="btnReset" value="リセット" onclick="ajCloseWin();reset();afGetYoubi();afGetCookie();<%=xSetSelKamoku%><%=xSetSelBumon%><%=xSetSelShiire%>" style="width:100%">
		</td>
	</tr>
	<%'表示単位(hidTani) - 0:発注単位、1:単価(在庫)単位%>
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">表示単位</font>
		</td>
		<td colspan="2" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
			<input type="radio" name="radTani" id="radTani_0" value="0" onclick="hidTani.value=this.value" checked>
			<label for="radTani_0">
				発注単位
			</label>
			<input type="radio" name="radTani" id="radTani_1" value="1" onclick="hidTani.value=this.value" >
			<label for="radTani_1">
				単価(在庫)単位
			</label>
			<input type="hidden" name="hidTani" value="0" >
		</td>
	</tr>
	<%'食材CD表示(hidDisp) - 0:非表示、1:表示%>
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">食材CD表示</font>
		</td>
		<td colspan="2" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
			<input type="radio" name="radDisp" id="radDisp_0" value="0" onclick="hidDisp.value=this.value" checked>
			<label for="radDisp_0">
				非表示
			</label>
			<input type="radio" name="radDisp" id="radDisp_1" value="1" onclick="hidDisp.value=this.value">
			<label for="radDisp_1">
				表示
			</label>
			<input type="hidden" name="hidDisp" value="0">
		</td>
	</tr>
	<%'表示内容(hidDispNaiyou) - 0:数量、1:金額%>
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">表示内容</font>
		</td>
		<td colspan="2" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
			<input type="radio" name="radDispNaiyou" id="radDispNaiyou_0" value="0" onclick="hidDispNaiyou.value=this.value" checked>
			<label for="radDispNaiyou_0">
				数量
			</label>
			<input type="radio" name="radDispNaiyou" id="radDispNaiyou_1" value="1" onclick="hidDispNaiyou.value=this.value">
			<label for="radDispNaiyou_1">
				金額
			</label>
			<input type="hidden" name="hidDispNaiyou" value="0">
		</td>
	</tr>
	<%'基点納品日(selYear, selMonth, selDay)、表示期間(selKikan)%>
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">基点<% = apstrLblNouhinbiDate %></font>
		</td>
		<td colspan="2" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
	 		<select size="1" name="selYear" style="height:20px; width:55px" onChange="afGetYoubi();">
				<%For xIdx = (xNowYear - 1) To (xNowYear + 1)%>
				<option value="<%=xIdx%>" <%If xIdx = xNowYear Then Response.Write("selected") End If%>><%=xIdx%></option>
				<%Next%> 
			</select>年
	 		<select size="1" name="selMonth" style="height:20px; width:40px" onChange="afGetYoubi();">
				<%For xIdx = 1 To 12%>
				<option value="<%=cfZeroFmt(xIdx,2)%>" <%If xIdx = xNowMonth Then Response.Write("selected") End If%>><%=xIdx%></option>
				<%Next%> 
			</select>月
	 		<select size="1" name="selDay" style="height:20px; width:40px" onChange="afGetYoubi();">
				<%For xIdx = 1 To 31%>
				<option value="<%=cfZeroFmt(xIdx,2)%>"  <%If xIdx = xNowDay Then Response.Write("selected") End If%>><%=xIdx%></option>
				<%Next%> 
			</select>日&nbsp;
			<font id="idYobi"></font>
			&nbsp;&nbsp;より
			<select size="1" name="selKikan" style="height:20px; width:35px">
				<%For xIdx = 1 To 7%>
				<option value="<%=xIdx%>" <%If xIdx = 7 Then Response.Write("selected") End If%>><%=xIdx%></option>
				<%Next%> 
			</select>日間
		</td>
	</tr>  
	<%'店舗選択(selTenpo) - NOSELECT:選択無し、その他:選択店舗CD%>
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">店舗名</font>
		</td>
		<td colspan="2" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
			<select size="1" name="selTenpo" style="width:100%" align="left" onchange="<%=xSetSelBumon%><%=xSetSelKamoku%><%=xSetSelShiire%>">
				<%Call csMakeList(aparrTenpoDataTbl, 0, 1, "0", False, apintTenpoDataCnt) %>
			</select>
		</td>
	</tr>
	<%'部門選択(selBumon) - NOSELECT:選択無し、その他:選択部門CD%>
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">部門名</font>
		</td>
		<td colspan="2" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
			<select size="1" name="selBumon" style="width:100%" align="left">
				<option value="NOSELECT" selected>選択なし</option>
			</select>
		</td>
	</tr>
	<%'科目選択(selKamoku) - NOSELECT:選択無し、その他:選択科目CD%>
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">科目名</font></td>
		<td colspan="2" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
			<select size="1" name="selKamoku" style="width:100%" align="left">
				<option value="NOSELECT" selected>選択なし</option>
			</select>
		</td>
	</tr>
	<%'仕入先選択(selShiire) - NOSELECT:選択無し、その他:選択仕入先CD%>
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">仕入先名</font>
		</td>
		<td colspan="2" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
			<select size="1" name="selShiire" style="WIDTH:100%" align="left">
				<option value="NOSELECT" selected>選択なし</option>
			</select>
		</td>
	</tr>
	<%'出力順(hidOrder) - 0～6%>
	<input type="hidden" name="hidOrder" value="0">
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">出力順</font></td>
		<td colspan="2" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
			<select name="selSyuturyokuJyun" id="idSyuturyokuJyun" style="width:100%" onchange="hidOrder.value=this.selectedIndex;">
				<option value="0" >科目CD、食材CD</option>
				<option value="1" >科目CD、仕入先CD、食材CD</option>
				<option value="2" >科目CD、仕入先CD、大分類CD、食材CD</option>
				<option value="3" >科目CD、仕入先CD、大分類CD、中分類CD、食材CD</option>
				<option value="4" >仕入先CD、食材CD</option>
				<option value="5" >仕入先CD、大分類CD、食材CD</option>
				<option value="6" >仕入先CD、大分類CD、中分類CD、食材CD</option>
				<option value="7" >食材CD、店舗CD</option>
				<option value="8" >店舗CD、食材CD</option>
				<option value="9" >店舗CD、大分類CD、食材CD</option>
				<option value="10" >店舗CD、大分類CD、中分類CD、食材CD</option>
				<option value="11" >仕入先CD、店舗CD</option>
				<option value="12">店舗CD、仕入先CD</option>
				<option value="13">仕入先CD</option>
				<option value="14">食材CD</option>
				<option value="15">大分類CD、食材CD</option>
				<option value="16">大分類CD、中分類CD、食材CD</option>
			</select>
		</td>
	</tr>
	<%'----- 出力方法(hidPop = 0:通常 1:ポップアップ) -----%>	
	<input type="hidden" name="hidPop" value="0">
	<input type="hidden" name="hidCheckPop" value="0">
	<tr>
		<td nowrap WIDTH="90px" bgcolor="<% = ORDER_TABLE_TITLE %>">
			<font color="white">出力方法</font>
		</td>
		<td nowrap WIDTH="250px" colspan="4" bgcolor="<% = ORDER_TABLE_FIELD %>">
			<label for="chkPop_0">
				<input type="checkbox" name="chkPop" id="chkPop_0" onclick="if(chkPop.checked==true){frmSearch.hidPop.value=1}else{frmSearch.hidPop.value=0};">ポップアップ
			</label>
		</td>
	</tr>
	<input type="hidden" name="hidPhase" value="0">
	<input type="hidden" name="selKigyo" value="0">
	</table>
	<a href="javascript:ajOpenHelp();">各項目の説明はここをクリックしてください</a>
</form>
<form action="../ghr190/pop.asp" method="post" name="frmPop" target="HelpWin" onsubmit="return false">
	<input type="hidden" name="hidHattyuCommentReportFlg" value="<%=xHattyuCommentUseFlg%>">
</form>
</body>
</center>
</html>
<%
End Sub
%>

<%
Sub asDispHTML(pErr)
'************************************************************************
'*	関数名		: asDispHTML() 
'*	機能概要	: ｴﾗｰ表示
'*	引数		: 無し
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2010/03/04 Ver 001 新規作成 by 鈴木
'************************************************************************
%>
<script language="JavaScript">
<!--
function ajErrSet() {
	parent.location.href="../ghr190/error.asp?hiErr=<%=pErr%>";
}
//-->
</script>
<body onload="ajErrSet();">
</body>
</html>
<%
End Sub
%>
