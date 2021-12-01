<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="./apcommon.asp"-->
<%
'************************************************************************
'* ファイル名   : meisai.asp
'* 機能概要     : 検索条件を表示
'* 備考         :
'* 更新履歴     : 2004/09/30 Rev 4.9.30 新規登録 by やまむら
'*              : 2004/11/09 Rev 4.11.9 処理ステータス見直し by やまむら
'*              : 2006/09/14 Ver 6.9.14 FC対応＆店舗利用対応  by T.Yoshimura
'*              : 2007/04/03 Rev 7.4.4  DLパターン機能追加 by 安倍
'*              : 2011/02/09 Rev 11.2.9 消費税項目追加対応 by 鈴木
'*              : 2011/03/17 Rev 11.3.17 SVR対応 by 樋野
'*              : Rev 12.5.31 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*              : Rev 13.1.29  納品先追加対応(広島駅弁当) by 渡邉
'*              : Rev 13.9.17  食材特殊フォーマット使用フラグが"2"の場合のバグ対応
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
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
	Dim apstrLblShiireDate			'仕入日ラベル
	Dim apintTokusyuFlg				'食材特殊フォーマット使用フラグ
	Dim apintNouhinFlg				'納品先使用フラグ
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<title>仕入実績ダウンロード</title>

<script Language="JavaScript">
<%	Call csFuncIsBlank %>
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajSubmit()
{
	var idx;
	var jdx;
	var checkedFlag;
	var headerSumaryItemCheckedFlag;
	
	// DL項目選択チェック
	checkedFlag = false;
	headerSumaryItemCheckedFlag = false
	for (idx=0; idx<frmDL.chkKoumoku.length; idx++) {
		if (frmDL.chkKoumoku[idx].checked == true) {
			checkedFlag = true;
			// チェックされた項目が伝票ヘッダ集計項目かどうか確認
			if ((frmDL.hidSumH != undefined) && (headerSumaryItemCheckedFlag == false)) {
				for (jdx=0; jdx<frmDL.hidSumH.length; jdx++) {
					if (frmDL.chkKoumoku[idx].value == frmDL.hidSumH[jdx].value) {
						headerSumaryItemCheckedFlag = true;
					}
				}
			}
		}
	}
	if (checkedFlag == false) {
		alert("ダウンロードする項目を選択してください");
		return;
	}
	
	// 伝票ヘッダ集計項目選択時の明細絞込み条件指定チェック
	if (headerSumaryItemCheckedFlag == true) {
		if ((parent.fraKensaku.frmKensaku.selDBunrui.value != 'NOSELECT') || (parent.fraKensaku.frmKensaku.txtSyokuFrom.value != '') 
			|| (parent.fraKensaku.frmKensaku.txtSyokuTo.value != '') || (parent.fraKensaku.frmKensaku.txtSyokuNm.value != '')) {
			if (confirm("消費税金額は伝票単位の値です　明細単位の絞込みは適用されません\nダウンロードしますか？")) {}else{return;}
		}
	}

	var xDLName = frmDL.txtDLName.value;
	var jNgMoji = '\\/:*?"<>\|';
	for (idx=0; idx<frmDL.txtDLName.value.length; idx++) {
		for (jdx=0; jdx<jNgMoji.length; jdx++) {
			if (xDLName.substring(idx,idx + 1) == jNgMoji.substring(jdx,jdx + 1)){
				alert("ダウンロードファイル名に  " + jNgMoji + "  は使用できません");
				return;
			}
		}
	}
	if (!parent.fraKensaku.afValidate()) {
		return;
	}

	frmDL.btnDL[0].disabled=true;
	frmDL.btnDL[1].disabled=true;
	frmDL.hidDLTouroku.value = 1;
	// DLパターン登録の場合はDLパターン名が入力されているかチェック
	if(frmDL.txtDLPattern.value.length > 0) {
		if(! csFuncIsBlank(frmDL.txtDLPattern, "ダウンロードパターン名")) {
			// 空白文字しか入力されていなかった場合
			frmDL.btnDL[0].disabled=false;
			frmDL.btnDL[1].disabled=false;
			return;
		}

		if(confirm("ダウンロードパターンの登録を行いますか？(キャンセルを選択した場合はダウンロードのみが行われます)")) {
			frmDL.hidDLTouroku.value = 0;
		}
	}

	ajStartDL();
	return;
}

function ajStartDL()
{
	var jIdx2;
	
	// 検索日付
	for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.rdoDatePtn.length;jIdx2++){
		if (parent.fraKensaku.frmKensaku.rdoDatePtn[jIdx2].checked==true){
			frmDL.rdoDatePtn.value=parent.fraKensaku.frmKensaku.rdoDatePtn[jIdx2].value;
		}
	}
	// 仕入日
	frmDL.hidFromDate.value=parent.fraKensaku.frmKensaku.hidFromDate.value;
	frmDL.hidToDate.value=parent.fraKensaku.frmKensaku.hidToDate.value;
	// 伝票
	for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.rdoDenpyo.length;jIdx2++){
		if (parent.fraKensaku.frmKensaku.rdoDenpyo[jIdx2].checked==true){
			frmDL.rdoDenpyo.value=parent.fraKensaku.frmKensaku.rdoDenpyo[jIdx2].value;
		}
	}

	<%If cint(Session("Wk_ComType"))=3 then%>
		
		<%If Request("selKigyo")<>"" Then%>
			
			// 企業
			jValue="";
			for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selKigyo.length;jIdx2++){
				if (parent.fraKensaku.frmKensaku.selKigyo[jIdx2].selected==true){
					jValue=parent.fraKensaku.frmKensaku.selKigyo[jIdx2].value;
				}
			}
			frmDL.selKigyo.value=jValue;
		
		<%End If%>
		
		// 地区
		jValue="";
		for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selChiku.length;jIdx2++){
			if (parent.fraKensaku.frmKensaku.selChiku[jIdx2].selected==true){
				if (jValue!=""){jValue=jValue+","}
				jValue=jValue+parent.fraKensaku.frmKensaku.selChiku[jIdx2].value;
			}
		}
		frmDL.selChiku.value=jValue;
		// 業態
		jValue="";
		for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selGyotai.length;jIdx2++){
			if (parent.fraKensaku.frmKensaku.selGyotai[jIdx2].selected==true){
				if (jValue!=""){jValue=jValue+","}
				jValue=jValue+parent.fraKensaku.frmKensaku.selGyotai[jIdx2].value;
			}
		}
		frmDL.selGyotai.value=jValue;
		// 店舗
		jValue="";
		for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selTenpo.length;jIdx2++){
			if (parent.fraKensaku.frmKensaku.selTenpo[jIdx2].selected==true){
				if (jValue!=""){jValue=jValue+","}
				jValue=jValue+parent.fraKensaku.frmKensaku.selTenpo[jIdx2].value;
			}
		}
		frmDL.selTenpo.value=jValue;
	
	<%End If%>
	
	// 部門
	jValue="";
	for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selBumon.length;jIdx2++){
		if (parent.fraKensaku.frmKensaku.selBumon[jIdx2].selected==true){
			if (jValue!=""){jValue=jValue+","}
			jValue=jValue+parent.fraKensaku.frmKensaku.selBumon[jIdx2].value;
		}
	}
	frmDL.selBumon.value=jValue;
	// 仕入先
	jValue="";
	for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selShiire.length;jIdx2++){
		if (parent.fraKensaku.frmKensaku.selShiire[jIdx2].selected==true){
			if (jValue!=""){jValue=jValue+","}
			jValue=jValue+parent.fraKensaku.frmKensaku.selShiire[jIdx2].value;
		}
	}
	frmDL.selShiire.value=jValue;
	// 科目
	jValue="";
	for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selKamoku.length;jIdx2++){
		if (parent.fraKensaku.frmKensaku.selKamoku[jIdx2].selected==true){
			if (jValue!=""){jValue=jValue+","}
			jValue=jValue+parent.fraKensaku.frmKensaku.selKamoku[jIdx2].value;
		}
	}
	frmDL.selKamoku.value=jValue;
	// 分類
	jValue="";
	for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selDBunrui.length;jIdx2++){
		if (parent.fraKensaku.frmKensaku.selDBunrui[jIdx2].selected==true){
			if (jValue!=""){jValue=jValue+","}
			jValue=jValue+parent.fraKensaku.frmKensaku.selDBunrui[jIdx2].value;
		}
	}
	frmDL.selDBunrui.value=jValue;
	// 食材コード
	frmDL.txtSyokuFrom.value=parent.fraKensaku.frmKensaku.txtSyokuFrom.value;
	frmDL.txtSyokuTo.value=parent.fraKensaku.frmKensaku.txtSyokuTo.value;
	// 食材名
	frmDL.txtSyokuNm.value=parent.fraKensaku.frmKensaku.txtSyokuNm.value;
	ajOpenWin();
	frmDL.submit();
}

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
	
	var screenh=(parent.window.screen.height-140)/2;
	var screenw=(parent.window.screen.width-400)/2;
	
	style = 'width=400,height=140'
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

//-->
</script>
</head>

<%
	'主処理
	Call asMain()
%>

<%
Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴	: 2004/10/04 Ver 001 版数を001とする  by 山村
'************************************************************************
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'引継値取得
	aplngKigyoCd = Session("WK_ComCD")
	apstrSession = Session.SessionID
	apstrDLPatternId = Left(Request("selDLPattern"), 3)
	If apstrDLPatternId = "" Or IsNull(apstrDLPatternId) Then
		apstrDLPatternId = 0
	End If
	apstrDLPatternNm = Mid(Request("selDLPattern"), 4)
	apintComType     = Session("Wk_ComType")
	apintPhase       = Request("hidPhase")

	'DB接続
	If Not(cfConnectDatabase) Then
		Call asErrorHTML(99)
		Exit Sub
	End If
	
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
	
	'DB接続解除
	Call cfCloseDatabase
	
End Sub

Function afGetData()
'************************************************************************
'*  関数名      : function afGetData()
'*  版数        : 003
'*  機能概要    : ダウンロード項目リスト取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴	: 2004/10/04 Ver 001    版数を001とする  by 山村
'*              : 2007/04/11 Rev7.4.4   DLﾊﾟﾀｰﾝ対応 by 安倍
'*				: 2011/02/09 Rev 11.2.9 消費税項目追加対応 by 鈴木
'*				: Rev 12.5.31 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*				: 2013/01/29 Ver 13.1.29 納品先追加対応(広島駅弁当) by 渡邉
'************************************************************************
	Dim xSql
	Dim xWhere
	Dim xWhere2
	Dim xTemp

	afGetData = False
	
	'発注基本データ取得
	If Not afGetHKihonDate() Then
		Call asErrorHTML(99)
		Exit Function
	End If
	
	'食材特殊フォーマットフラグと納品先使用フラグを考慮したM_仕入実績DL管理のWHERE文作成
	xWhere2 = ""
	If apintTokusyuFlg = 0 And apintNouhinFlg = 0 then
		'通常のみ
		xWhere2 = xWhere2 & " AND 出力フラグ=0"
	ElseIf apintTokusyuFlg <> 0 And apintNouhinFlg = 0 then
		'通常＋自社管理項目
		xWhere2 = xWhere2 & " AND (出力フラグ=0"
		xWhere2 = xWhere2 & " OR   出力フラグ=1)"
	ElseIf apintTokusyuFlg = 0 And apintNouhinFlg = 1 then
		'通常＋納品先情報
		xWhere2 = xWhere2 & " AND (出力フラグ=0"
		xWhere2 = xWhere2 & " OR   出力フラグ=2)"
	ElseIf apintTokusyuFlg <> 0 And apintNouhinFlg = 1 then
		'通常＋自社管理項目＋納品先情報
		xWhere2 = xWhere2 & " AND (出力フラグ=0"
		xWhere2 = xWhere2 & " OR   出力フラグ=1"
		xWhere2 = xWhere2 & " OR   出力フラグ=2)"
	End If
	
	xSql = ""
	xSql = xSql & "SELECT DL項目名 "
	xSql = xSql & "     , 項目列番 "
	xSql = xSql & "     , 集計区分 "
	xSql = xSql & "     , 表示順位 "
	xSql = xSql & "     , SUM(条件_伝票) AS 伝票フラグ "
	xSql = xSql & "     , SUM(条件_伝票明細) AS 明細フラグ "
	xSql = xSql & "  FROM (      SELECT * FROM M_仕入実績DL管理 WHERE 利用区分=0 AND 企業CD=0" & xWhere2
	xSql = xSql & "        UNION SELECT * FROM M_仕入実績DL管理 WHERE 利用区分=" & apintComType  & xWhere2
	xSql = xSql & "        UNION SELECT * FROM M_仕入実績DL管理 WHERE 利用区分=0 AND 企業CD=" & aplngKigyoCd  & xWhere2
	xSql = xSql & "        UNION SELECT * FROM M_仕入実績DL管理 WHERE 利用区分=" & apintComType & " AND 企業CD=" & aplngKigyoCd & xWhere2
	xSql = xSql & "       ) TBL_DL"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       DL項目名 "
	xSql = xSql & "     , 項目列番 "
	xSql = xSql & "     , 集計区分 "
	xSql = xSql & "     , 表示順位 "
	'条件句作成
	xWhere = ""
	If Request("chkSoshikiK")<>"" Then
		xWhere = xWhere & " OR SUM(条件_企業)>=1"
	End If	
	If Request("chkSoshikiC")<>"" Then
		xWhere = xWhere & " OR SUM(条件_地区)>=1"
	End If	
	If Request("chkSoshikiG")<>"" Then
		xWhere = xWhere & " OR SUM(条件_業態)>=1"
	End If	
	If Request("chkSoshikiT")<>"" Then
		xWhere = xWhere & " OR SUM(条件_店舗)>=1"
	End If	
	If Request("chkSoshikiB")<>"" Then
		xWhere = xWhere & " OR SUM(条件_部門)>=1"
	End If	
	If Request("chkDenpyoH")<>"" Then
		xWhere = xWhere & " OR SUM(条件_日付)>=1"
	End If	
	If Request("chkDenpyoS")<>"" Then
		xWhere = xWhere & " OR SUM(条件_仕入先)>=1"
	End If	
	If Request("chkDenpyoK")<>"" Then
		xWhere = xWhere & " OR SUM(条件_科目)>=1"
	End If	
	If Request("chkDenpyoD")<>"" Then
		xWhere = xWhere & " OR SUM(条件_伝票)>=1"
	End If	
	If Request("chkDenpyoDM")<>"" Then
		xWhere = xWhere & " OR SUM(条件_伝票明細)>=1"
	End If	
	If Request("chkSyokuzaiD")<>"" Then
		xWhere = xWhere & " OR SUM(条件_大分類)>=1"
	End If	
	If Request("chkSyokuzaiC")<>"" Then
		xWhere = xWhere & " OR SUM(条件_中分類)>=1"
	End If	
	If Request("chkSyokuzaiS")<>"" Then
		xWhere = xWhere & " OR SUM(条件_食材)>=1"
	End If
	If xWhere="" Then
		xWhere = " OR SUM(条件_基本)>=1"
	End If
	xSql = xSql & " HAVING (" & MID(xWhere,5) & ")"
	If (Request("chkDenpyoDM")<>"") Or (Request("chkSyokuzaiD")<>"") Or (Request("chkSyokuzaiC")<>"") Or (Request("chkSyokuzaiS")<>"") Then
		'伝票明細、大分類、中分類、食材のいずれかに入力がある場合、ヘッダのみ項目を出力しない
		xSql = xSql & "   AND NOT ((SUM(条件_伝票)>=1) AND (SUM(条件_伝票明細)<1))"
	End If
	xSql = xSql & " ORDER BY 表示順位"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, apstrKoumoku, False)
		Case SQL_NG
			Call csOutputLogtxt(Err.Number, "afGetData(meisai.asp) " & err.Description & "：" & xSql, "Error", SESSION("PROCID"))
			Call asErrorHTML(99)
			Exit Function
		Case SQL_DATA_NONE
			Call asErrorHTML(1)
			Exit Function
	End Select
	
	'仕入日ラベル取得
	If Not afGetLblShiireDate() Then
		Call asErrorHTML(99)
		Exit Function
	End If
	
	'正常終了
	afGetData = True

End Function


Function afGetHKihonDate()
'************************************************************************
'*  関数名		: Function afGetHKihonDate()
'*  機能概要	: 発注基本データ取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*				: 2013/01/29 Ver 13.1.29 納品先追加対応(広島駅弁当) by 渡邉
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult()
	
	afGetHKihonDate = False
	
	'M_部門検索
	xSql = ""
	xSql = xSql & "SELECT 食材特殊フォーマット使用フラグ,"
	xSql = xSql & "       納品先使用フラグ"
	xSql = xSql & "  FROM M_発注基本"
	xSql = xSql & " WHERE 企業CD=" & SESSION("WK_ComCD")

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xResult, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetLblShiireDate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			apintTokusyuFlg = 0
			apintNouhinFlg  = 0
		Case SQL_SUCCESS
			If IsNull(xResult(0,0)) then
				apintTokusyuFlg = 0
			Else
				apintTokusyuFlg = Cint(xResult(0,0))
			End if
			
			If IsNull(xResult(0,0)) then
				apintNouhinFlg  = 0
			Else
				apintNouhinFlg  = Cint(xResult(1,0))
			End if
	End Select	
	
	'正常終了
	afGetHKihonDate = True
	
End Function

Function afGetLblShiireDate()
'************************************************************************
'*  関数名		: Function asGetLblShiireDate()
'*  機能概要	: 仕入日ラベル取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*				: Rev 12.5.31 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult
	
	afGetLblShiireDate = False
	
	'M_部門検索
	xSql = ""
	xSql = xSql & "SELECT 置換ﾗﾍﾞﾙ"
	xSql = xSql & "  FROM MNT_特別ﾗﾍﾞﾙ置換"
	xSql = xSql & " WHERE 企業区分=3"
	xSql = xSql & "   AND 企業CD=" & SESSION("WK_ComCD")
	xSql = xSql & "   AND 元ﾗﾍﾞﾙ='仕入日'"
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetLblShiireDate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			apstrLblShiireDate = "仕入日"
		Case SQL_SUCCESS
			apstrLblShiireDate = xTemp
	End Select
	
	'正常終了
	afGetLblShiireDate = True
	
End Function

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
	
	xSql = ""
	xSql = xSql & "SELECT 項目列番"
	xSql = xSql & "  FROM M_仕入実績DLﾊﾟﾀｰﾝ管理"
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND 更新ﾕｰｻﾞID = '" & Session("LogonID") & "'"
	xSql = xSql & "   AND ﾊﾟﾀｰﾝID = " & CLng(apstrDLPatternId)
	Select Case cfMkArraySearchData(xSql, aplngDLPatternCnt, apstrDLPattern, False)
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
	
	'正常終了
	afGetDLPattern = True
	
End Function
%>

<%
Sub asMakeHTML
'************************************************************************
'*  関数名		: sub asMakeHTML()
'*  機能概要	: HTML文作成
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: 2004/10/04 Ver 001 版数を001とする  by 山村
'*				: 2011/03/17 Ver 002 版数を002とする  by 樋野
'*				: Rev 12.5.31 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	Dim xIdx
	Dim xBgColor
	Dim xCtlNm
	Dim xFlg
	Dim xChecked
	Dim xIdx2

	xFlg = False
%>
<body onunload="ajWindowClose();">
<center>
<form action="download.asp" method="POST" name="frmDL" onsubmit="return false" target="StatusWin">
	<input type="button" value="全選択" name="btnChecked_All" style="WIDTH: 75px" onclick="ajAllChk(true);">&nbsp;
	<input type="button" value="選択解除" name="btnChecked_None" style="WIDTH: 75px" onclick="ajAllChk(false);">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
	<input type="button" name="btnDL" value="ダウンロード" style="width:100px" onclick="ajSubmit();">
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
	<%For xIdx = 0 To UBound(apstrKoumoku,2) Step 2%>
	<tr height="22px">
		<%'**** １列目 ****%>
		<%
		'集計方法を取得
		Select Case CInt(apstrKoumoku(2,xIdx))
			Case 1		'集計項目
				xBgColor = "MediumBlue"
				If CInt(apstrKoumoku(4,xIdx)) > 0 And CInt(apstrKoumoku(5,xIdx)) = 0 Then
					'伝票項目
					xCtlNm = "hidSumH"
				Else
					'明細項目
					xCtlNm = "hidSum"
				End If
			Case 2		'選択集計項目
				xBgColor = "MidnightBlue"
				xFlg = True
				If CInt(apstrKoumoku(4,xIdx)) > 0 And CInt(apstrKoumoku(5,xIdx)) = 0 Then
					'伝票項目
					xCtlNm = "hidAvgH"
				Else
					'明細項目
					xCtlNm = "hidAvg"
				End If
			Case Else	'通常項目
				xBgColor=PURCHASE_TABLE_TITLE
				xCtlNm="hidNormal"
		End Select
		%>
		<td align="left" bgcolor="<% = xBgColor %>" nowrap>
			<font color="white"><% = Replace(apstrKoumoku(0,xIdx), "仕入日", apstrLblShiireDate) %></font>
		</td>
		<td align="center" bgcolor="<% = PURCHASE_TABLE_FIELD %>" nowrap>
			<%
			xChecked = "checked"
			For xIdx2 = 0 To aplngDLPatternCnt
				xChecked = ""
				If CStr(apstrKoumoku(1, xIdx)) = CStr(apstrDLPattern(0, xIdx2)) Then
					'DLﾊﾟﾀｰﾝ管理テーブルに登録があるので選択状態にする
					xChecked = "checked"
					Exit For
				End If
			Next
			%>
			<input type="checkbox" value="<%=apstrKoumoku(3,xIdx)%>" name="chkKoumoku" <%=xChecked%>>
			<input type="hidden" name="<%=xCtlNm%>" value="<%=apstrKoumoku(3,xIdx)%>" >
		</td>
		<%'**** ２列目 ****%>
		<%If xIdx+1 <= UBound(apstrKoumoku,2) Then%>
		<%
		'集計方法を取得
		Select Case CInt(apstrKoumoku(2,xIdx+1))
			Case 1		'集計項目
				xBgColor = "MediumBlue"
				If CInt(apstrKoumoku(4,xIdx+1)) > 0 And CInt(apstrKoumoku(5,xIdx+1)) = 0 Then
					'伝票項目
					xCtlNm = "hidSumH"
				Else
					'明細項目
					xCtlNm = "hidSum"
				End If
			Case 2		'選択集計項目
				xBgColor = "MidnightBlue"
				xFlg = True
				If CInt(apstrKoumoku(4,xIdx+1)) > 0 And CInt(apstrKoumoku(5,xIdx+1)) = 0 Then
					'伝票項目
					xCtlNm = "hidAvgH"
				Else
					'明細項目
					xCtlNm = "hidAvg"
				End If
			Case Else	'通常項目
				xBgColor=PURCHASE_TABLE_TITLE
				xCtlNm="hidNormal"
		End Select
		%>
		<td align="left" bgcolor="<% = xBgColor %>" nowrap>
			<font color="white"><% = Replace(apstrKoumoku(0,xIdx+1), "仕入日", apstrLblShiireDate) %></font>
		</td>
		<td align="center" bgcolor="<% = PURCHASE_TABLE_FIELD %>" nowrap>
			<%
			xChecked = "checked"
			For xIdx2 = 0 To aplngDLPatternCnt
				xChecked = ""
				If CStr(apstrKoumoku(1, xIdx+1)) = CStr(apstrDLPattern(0, xIdx2)) Then
					'DLﾊﾟﾀｰﾝ管理テーブルに登録があるので選択状態にする
					xChecked = "checked"
					Exit For
				End If
			Next
			%>
			<input type="checkbox" value="<%=apstrKoumoku(3,xIdx+1)%>" name="chkKoumoku" <%=xChecked%>>
			<input type="hidden" name="<%=xCtlNm%>" value="<%=apstrKoumoku(3,xIdx+1)%>" >
		</td>
		<%Else%>
		<td align="left" bgcolor="<% = PURCHASE_TABLE_FIELD %>" nowrap colspan="2">&nbsp;
		</td>
		<%End If%>
	</tr>
	<%Next%>
	</table>
	<table ALIGN="center" WIDTH="350px">
	<tr height="20px">
		<td align="center" WIDTH="10%" bgcolor="MediumBlue" nowrap>&nbsp;</td>
		<td align="left" WIDTH="*"  nowrap>集計項目</td>
		<%If xFlg = True Then%>
		<td align="center" WIDTH="10%" bgcolor="MidnightBlue" nowrap>&nbsp;</td>
		<td align="left" WIDTH="60%" nowrap>
			<input type="radio" name="rdoAvg" value="0" checked>集計無
			<!--<input type="radio" name="rdoAvg" value="1">平均-->
			<input type="radio" name="rdoAvg" value="2">最高値
			<input type="radio" name="rdoAvg" value="3">最安値
		</td>
		<%End If%>
	</tr>		
	</table>
	<table align="center" width="350px" border="0">
		<tr height="20px">
			<td align="right" width="20px"><input type="checkbox" name="chkSyokuzaiKakko" value="1" style="width:20px"></td>
			<td align="left" width="320px">食材CDを [] つきでダウンロード (例) [0000000000001]</td>
		</tr>
	</table>
	<table align="center" width="350px" border="0">
	<tr height="20px">
		<td align="right" width="140px">ダウンロードファイル名：</td>
		<td align="left" width="200px"><input type="text" name="txtDLName" value="仕入実績F" maxlength="30" style="width:150px"></td>
	</tr>
	<%If CStr(Session("ComType")) <> "1" Then%>
	<tr height="20px">
		<td align="right" width="140px">ダウンロードパターン名：</td>
		<td align="left" width="200px"><input type="text" name="txtDLPattern" value="<%=apstrDLPatternNm%>" maxlength="30" style="width:150px"></td>
	</tr>
	<%Else%>
	<input type="hidden" name="txtDLPattern" value="">
	<%End If %>
	</table>
	<br>
	<input type="button" name="btnChecked_All" value="全選択" style="WIDTH: 75px" onclick="ajAllChk(true);">&nbsp;
	<input type="button" name="btnChecked_None" value="選択解除" style="WIDTH: 75px" onclick="ajAllChk(false);">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
	<input type="button" name="btnDL" value="ダウンロード" style="width:100px" onclick="ajSubmit();">
	<input type="hidden" name="hidPhase"     value="1" >
	<input type="hidden" name="rdoDatePtn"   value="<%= Request("rdoDatePtn")%>" >
	<input type="hidden" name="hidFromDate"  value="<%= Request("hidFromDate")%>" >
	<input type="hidden" name="hidToDate"    value="<%= Request("hidToDate")%>" >
	<input type="hidden" name="rdoDenpyo"    value="<%= Request("rdoDenpyo")%>" >
	<input type="hidden" name="selKigyo"     value="<%= Request("selKigyo")%>" >
	<input type="hidden" name="selChiku"     value="<%= Request("selChiku")%>" >
	<input type="hidden" name="selGyotai"    value="<%= Request("selGyotai")%>" >
	<input type="hidden" name="selTenpo"     value="<%= Request("selTenpo")%>" >
	<input type="hidden" name="selBumon"     value="<%= Request("selBumon")%>" >
	<input type="hidden" name="selShiire"    value="<%= Request("selShiire")%>" >
	<input type="hidden" name="selKamoku"    value="<%= Request("selKamoku")%>" >
	<input type="hidden" name="selDBunrui"   value="<%= Request("selDBunrui")%>" >
	<input type="hidden" name="txtSyokuFrom" value="<%= Request("txtSyokuFrom")%>" >
	<input type="hidden" name="txtSyokuTo"   value="<%= Request("txtSyokuTo")%>" >
	<input type="hidden" name="txtSyokuNm"   value="<%= Request("txtSyokuNm")%>" >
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
	<%If SESSION("PROCID") = "GSF173" Then%>
		<input type="hidden" name="hidKigyoCsv" value="<%= Request("hidKigyoCsv") %>">
		<input type="hidden" name="hidTenpoCsv" value="<%= Request("hidTenpoCsv") %>">
	<%End If %>
	
	</center>
</form>
</body>
</html>
<%
End Sub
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
'************************************************************************
	Dim xMsg
	
	Select Case CInt(pErr)
		Case 1
			xMsg = "DLできる項目がありませんでした"
		Case 99
			xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select
	
%>
<body>
<center>
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<tr align="center">
	<td nowrap align="center">
		<font color="red"><strong><% = xMsg %><strong></font>
	</td>
</tr>
</table>
</center>
</body>
</html>
<%
End Sub
%>
