<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="const.asp"-->
<%
'************************************************************************
'*  ファイル名	: kensaku.asp
'*  機能概要	: 登録画面を表示
'*  備考		: 
'*  更新履歴	: 2009/02/12 Ver 001 版数を001とする by 鈴木
'*				: 2010/11/18 Ver 002 ロケーション対応 by 鈴木
'*				: Rev 12.5.29 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*				: Rev 12.8.1 [バックアップセンター] bkcenter.aspからの呼び出し時、
'*				:            gjp180.exeの代わりにgjp290.exeを呼び出すように修正 by 吉村
'*				: Rev 18.5.7 No.18_020 ルート別ピッキングリストの検索条件項目「出力順」追加(s-851) by 矢俣
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
</head>
<%
	'変数宣言
	Dim apintError			'ｴﾗｰｺｰﾄﾞ
	Dim	aplngShiireCd		'仕入先CD
	Dim aplngEigyouCd		'営業所コード
	'検索コンボボックス用テーブル
	Dim apstrSrcEigyouTbl()		'営業所テーブル
	Dim apintSrcEigyouCnt		'営業所テーブル取得数
	Dim apstrSrcRouteGpTbl()	'配送ﾙｰﾄｸﾞﾙｰﾌﾟテーブル
	Dim apintSrcRouteGpCnt		'配送ﾙｰﾄｸﾞﾙｰﾌﾟテーブル取得数
	Dim apstrSrcRouteTbl()		'配送ﾙｰﾄテーブル
	Dim apintSrcRouteCnt		'配送ﾙｰﾄテーブル取得数
	Dim apstrSrcShiwakeGpTbl()	'仕訳ｸﾞﾙｰﾌﾟテーブル
	Dim apintSrcShiwakeGpCnt	'仕訳ｸﾞﾙｰﾌﾟテーブル取得数
	Dim apstrSrcKigyouTbl()		'企業テーブル
	Dim apintSrcKigyouCnt		'企業テーブル取得数
	Dim apstrSrcLocationTbl()	'ロケーションテーブル
	Dim apintSrcLocationCnt		'ロケーションテーブル取得数
	'Cookie値
	Dim apstrCookieRadDisp			'表示条件①
	Dim apstrCookieChkGroup			'表示条件②
	Dim apstrCookieRadData			'納品日
	Dim apstrCookieRadLocation		'ロケーション
    Dim apstrCookieRadOutputOrder	'出力順
	Dim apstrCookieChkPageShiwake	'改ページ条件①
	Dim apstrCookieChkPageDisp		'改ページ条件②
	
	Dim apstrLblNouhinbiDate	'納品日ラベル
	
	'コンボボックスの連動JavaScriptを作成
	Call csChgSecondListValue
	Call csChgThirdListValue
	
	'クッキー値操作JavaScriptを作成
	Call csGetCookie
	Call csSetCookie
	
	'メイン
	Call asMain
%>

<%
Sub asMain()
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'ﾌｨｰﾙﾄﾞ設定
	aplngShiireCd = Session("wk_ComCD")	'仕入先コード
	If isnull(Session("wk_BrcCD")) Then
		'営業所CD未指定ログイン時
		aplngEigyouCd = 0
	Else
		'営業所CD指定ログイン時
		aplngEigyouCd = Session("wk_BrcCD")
	End If
	
	'Cookie値取得
	apstrCookieRadDisp = Request.Cookies("gjr180radDisp")
	If apstrCookieRadDisp = "" Then
		apstrCookieRadDisp = "1"
	End If
	apstrCookieChkGroup = Request.Cookies("gjr180chkGroup")
	If apstrCookieChkGroup = "" Then
		apstrCookieChkGroup = "false"
	End If
	apstrCookieRadData = Request.Cookies("gjr180radData")
	If apstrCookieRadData = "" Then
		apstrCookieRadData = "1"
	End If
	apstrCookieChkPageShiwake = Request.Cookies("gjr180chkPageShiwake")
	If apstrCookieChkPageShiwake = "" Then
		apstrCookieChkPageShiwake = "false"
	End If
	apstrCookieRadLocation = Request.Cookies("gjr180radLocation")
	If apstrCookieRadLocation = "" Then
		apstrCookieRadLocation = "0"
	End If
	apstrCookieChkPageDisp = Request.Cookies("gjr180chkPageDisp")
	If apstrCookieChkPageDisp = "" Then
		apstrCookieChkPageDisp = "false"
	End If
    apstrCookieRadOutputOrder = Request.Cookies("gjr180radOutputOrder")
	If apstrCookieRadOutputOrder = "" Then
		apstrCookieRadOutputOrder = "1"
	End If
	
	'ｾﾚｸﾄﾎﾞｯｸｽ用ﾃﾞｰﾀ取得
	If afGetSelectData() = False Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'納品日ラベル取得
	If Not afGetLblNouhinbiDate() Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'画面表示
	Call asKensakuHTML
	
End Sub

Function afGetSelectData()
'************************************************************************
'*  関数名　　: Function afGetSelectData() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/02/18 Ver 001 版数を001とする  by 鈴木
'************************************************************************
	Dim agstrResultFlg
	
On Error Resume Next
	
	afGetSelectData = False
	
	'データベース接続
	If Not(cfConnectDatabase) Then 
		apintError = 99
		Exit Function
	End If
	
	'営業所データ取得
	xStr = afGetSqlSelectEigyouList(aplngShiireCd, aplngEigyouCd, True)
	agstrResultFlg = cfMkArraySearchData(xStr, apintSrcEigyouCnt, apstrSrcEigyouTbl, False)
	Select Case agstrResultFlg
		Case SQL_NG	'取得ｴﾗｰ
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gjr180")
			apintError = 99
			Exit Function
		Case Else	'取得成功
			'営業所コンボボックス連動JavaScriptの準備
			Call csMoveArray(apstrSrcEigyouTbl, cgintFirst)
	End Select
	
	'配送ﾙｰﾄｸﾞﾙｰﾌﾟデータ取得
	xStr = afGetSqlSelectRouteGpList(aplngShiireCd, aplngEigyouCd, True)
	agstrResultFlg = cfMkArraySearchData(xStr, apintSrcRouteGpCnt, apstrSrcRouteGpTbl, False)
	Select Case agstrResultFlg
		Case SQL_NG	'取得エラー
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gjr180")
			apintError = 99
			Exit Function
		Case Else	'取得成功
			'営業所連動JavaScriptの準備
			cgstrSecondValueNm	= "agValRouteGp"	'子リストボックスVALUE JAVA格納配列名
			cgstrSecondTextNm = "agTxtRouteGp"		'子リストボックスTEXT JAVA格納配列名
			cgstrSecondCountNm	= "agCntRouteGp"	'子リスト親毎カウント JAVA格納配列名
			Call csMoveArray(apstrSrcRouteGpTbl, cgintSecond)
			Call csMakeSecondArray(agstrResultFlg, apintSrcEigyouCnt, 0, 0, 1, 2)
	End Select
	
	'配送ﾙｰﾄデータ取得
	xStr = afGetSqlSelectRouteList(aplngShiireCd, aplngEigyouCd)
	agstrResultFlg = cfMkArraySearchData(xStr, apintSrcRouteCnt, apstrSrcRouteTbl, False)
	Select Case agstrResultFlg
		Case SQL_NG	'取得エラー
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gjr180")
			apintError = 99
			Exit Function
		Case Else	'取得成功
			'営業所、配送ルートグループ連動JavaScriptの準備
			cgstrThirdValueNm = "agValRoute"	'孫リストボックスVALUE JAVA格納配列名
			cgstrThirdTextNm = "agTxtRoute"		'孫リストボックスTEXT JAVA格納配列名
			cgstrThirdCountNm = "agCntRoute"	'孫リスト親毎カウント JAVA格納配列名
			Call csMoveArray(apstrSrcRouteTbl, cgintThird)
			Call csMakeThirdArray(agstrResultFlg, apintSrcEigyouCnt, 0, 0, 1, 0, 1, 2, 3)
	End Select
	
	Call csChgSecondListValue
	Call csChgThirdListValue 
	
	'仕分ｸﾞﾙｰﾌﾟデータ取得
	xStr = afGetSqlSelectShiwakeGpList(aplngShiireCd, aplngEigyouCd)
	agstrResultFlg = cfMkArraySearchData(xStr, apintSrcShiwakeGpCnt, apstrSrcShiwakeGpTbl, False)
	Select Case agstrResultFlg
		Case SQL_NG	'取得エラー
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gjr180")
			apintError = 99
			Exit Function
		Case Else	'取得成功
			'営業所連動JavaScriptの準備
			cgstrSecondValueNm = "agValShiwakeGp"	'子リストボックスVALUE JAVA格納配列名
			cgstrSecondTextNm = "agTxtShiwakeGp"	'子リストボックスTEXT JAVA格納配列名
			cgstrSecondCountNm = "agCntShiwakeGp"	'子リスト親毎カウント JAVA格納配列名
			Call csMoveArray(apstrSrcEigyouTbl, cgintFirst)
			Call csMoveArray(apstrSrcShiwakeGpTbl, cgintSecond)
			Call csMakeSecondArray(agstrResultFlg, apintSrcShiwakeGpCnt, 0, 0, 1, 2)
	End Select
	
	'企業データ取得
	xStr = afGetSqlSelectKigyouList(aplngShiireCd, aplngEigyouCd)
	agstrResultFlg = cfMkArraySearchData(xStr, apintSrcKigyouCnt, apstrSrcKigyouTbl, False)
	Select Case agstrResultFlg
		Case SQL_NG	'取得エラー
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gjr180")
			apintError = 99
			Exit Function
		Case Else	'取得成功
			If apintSrcKigyouCnt <= 1 Then
				'企業の検索結果が1件もない場合、エラー画面表示
				apintError = 1
				Exit Function
			End If
	End Select
	
	'ロケーションデータ取得
	xStr = afGetSqlSelectLocationList(aplngShiireCd, aplngEigyouCd)
	agstrResultFlg = cfMkArraySearchData(xStr, apintSrcLocationCnt, apstrSrcLocationTbl, False)
	Select Case agstrResultFlg
		Case SQL_NG	'取得エラー
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gjr180")
			apintError = 99
			Exit Function
		Case Else	'取得成功
			'営業所連動JavaScriptの準備
			cgstrSecondValueNm = "agValLocation"	'子リストボックスVALUE JAVA格納配列名
			cgstrSecondTextNm = "agTxtLocation"		'子リストボックスTEXT JAVA格納配列名
			cgstrSecondCountNm = "agCntLocation"	'子リスト親毎カウント JAVA格納配列名
			Call csMoveArray(apstrSrcEigyouTbl, cgintFirst)
			Call csMoveArray(apstrSrcLocationTbl, cgintSecond)
			Call csMakeSecondArray(agstrResultFlg, apintSrcLocationCnt, 0, 0, 1, 2)
	End Select
	
	'データベース接続解除
	Call cfCloseDatabase
	
	'エラー発生時
	If Err.number <> 0 Then
		apintError = 99
		Exit Function
	End If
	
	'正常終了
	afGetSelectData = True
End Function

Function afGetLblNouhinbiDate()
'************************************************************************
'*  関数名		: Function afGetLblNouhinbiDate()
'*  機能概要	: 納品日ラベル取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*	更新履歴	: Rev 12.5.29 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*				: Rev 12.8.1 [バックアップセンター] bkcenter.aspからの呼び出し時、
'*				:            gjp180.exeの代わりにgjp290.exeを呼び出すように修正 by 吉村
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult
	
	afGetLblNouhinbiDate = False
	
	'M_部門検索
	xSql = ""
	xSql = xSql & "SELECT 置換ﾗﾍﾞﾙ"
	xSql = xSql & "  FROM MNT_特別ﾗﾍﾞﾙ置換"
	xSql = xSql & " WHERE 企業区分=2"
	xSql = xSql & "   AND 企業CD=" & SESSION("WK_ComCD")
	xSql = xSql & "   AND 元ﾗﾍﾞﾙ='納品日'"
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetLblNouhinbiDate(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintError = 99
			Exit Function
		Case SQL_DATA_NONE
			apstrLblNouhinbiDate = "納品日"
		Case SQL_SUCCESS
			apstrLblNouhinbiDate = xTemp
	End Select
	
	'正常終了
	afGetLblNouhinbiDate = True
	
End Function

Sub asKensakuHTML()
'************************************************************************
'*  関数名		: Sub asKensakuHTML() 
'*  版数		: 001
'*  機能概要	: 検索HTML文作成
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2009/02/18 Ver 001 版数を001とする  by 鈴木
'*				: Rev 12.5.29 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*				: Rev 18.5.7 No.18_020 ルート別ピッキングリストの検索条件項目「出力順」追加(s-851) by 矢俣
'************************************************************************
	Dim xIdx				'インデックス
	Dim xintYear			'システム日付(年) 
	Dim xintMonth			'システム日付(月) 
	Dim xintDay				'システム日付(日)
	Dim xstrCngRouteGp		'セレクトボックス更新JavaScript - 配送ルートグループ
	Dim xstrCngRoute		'セレクトボックス更新JavaScript - 配送ルート
	Dim xstrCngShiwakeGp	'セレクトボックス更新JavaScript - 仕分グループ
	Dim xstrCngLocation		'セレクトボックス更新JavaScript - ロケーション
	
	'システム日付取得 
	xintYear  = CInt(DatePart("yyyy", now))
	xintMonth = CInt(DatePart("m", now))
	xintDay   = CInt(DatePart("d", now))
	
	'セレクトボックス更新のJavaScriptをセット
	xstrCngRouteGp   = "csChgSecondListValue(frmKensaku.selRouteGp, frmKensaku.selEigyou.selectedIndex, null, false, false, agValRouteGp, agTxtRouteGp, agCntRouteGp)"
	xstrCngRoute     = "csChgThirdListValue(frmKensaku.selRoute, frmKensaku.selEigyou.selectedIndex, frmKensaku.selRouteGp.selectedIndex, null, false, false, true, agValRoute, agTxtRoute, agCntRoute, 1)"
	xstrCngShiwakeGp = "csChgSecondListValue(frmKensaku.selShiwakeGp, frmKensaku.selEigyou.selectedIndex, null, false, false, agValShiwakeGp, agTxtShiwakeGp, agCntShiwakeGp)"
	xstrCngLocation  = "csChgSecondListValue(frmKensaku.selLocation, frmKensaku.selEigyou.selectedIndex, null, false, false, agValLocation, agTxtLocation, agCntLocation)"
	
%>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//データチェック
function afChkData()
{
	//納品日・受注日 -- 日付妥当性
	<% csChkDate "document.frmKensaku.selYear","document.frmKensaku.selMonth","document.frmKensaku.selDay" %>
	return true;
}

// 表示条件押下時処理
function onClickRadioDisp(value)
{
    if (value == 2) {
        // "食材別"の場合ロケーションの"表示(明細)"は選択不可
        if (document.frmKensaku.rdbLocation[2].checked == true) {
            document.frmKensaku.rdbLocation[0].checked = true;
        }
        document.frmKensaku.rdbLocation[2].disabled = true;
    } else {
        document.frmKensaku.rdbLocation[2].disabled = false;
    }
    //出力順表示処理
    asDispControlOutputOrder();
}

//日付指定により、納品日と受注日の表示切替
function onClickRadioHiduke(value)
{
	var str
	if (value == 1) {
		str = "<% = apstrLblNouhinbiDate %>";
	} else {
		str = "受注日";
	}
	document.getElementById("hidukeName").innerHTML = str;
}

// ﾛｹｰｼｮﾝ変更時処理
function onClickRadioLocation()
{
    //出力順表示処理
    asDispControlOutputOrder();
}

//出力順表示・非表示処理
function asDispControlOutputOrder(){
    //食材単位と表示(明細)の両方にチェックが入っているか
    if(document.getElementsByName("rdbDisp")[2].checked && document.getElementsByName("rdbLocation")[2].checked){
        document.frmKensaku.rdbOutputOrder[0].disabled = false;
        document.frmKensaku.rdbOutputOrder[1].disabled = false;
    }else{
        //非活性時は「食材順」を選択して非活性に
        document.frmKensaku.rdbOutputOrder[0].checked  = true;
        document.frmKensaku.rdbOutputOrder[0].disabled = true;
        document.frmKensaku.rdbOutputOrder[1].disabled = true;
    }
}

//仕分ｸﾞﾙｰﾌﾟｾﾚｸﾄ変更時
function onChangeSelectShiwake(value)
{
    //非表示を選択した場合、仕分ｸﾞﾙｰﾌﾟ改ﾍﾟｰｼﾞﾁｪｯｸﾎﾞｯｸｽを無効化・ﾁｪｯｸ解除
    if (value == 0) {
        document.frmKensaku.chkPageShiwake.checked = false
        document.frmKensaku.chkPageShiwake.disabled = true
    } else {
        document.frmKensaku.chkPageShiwake.disabled = false
    }
}

//クッキー保存
function asjSetCookie()
{
    var i
    var rdbDispValue
    var chkGroupValue
    var rdbDateValue
    var chkPageShiwakeValue
    var rdbLocationValue
    var chkPageDispValue
    var rdbOutputOrderValue
    for (i = 0; i < document.frmKensaku.rdbDisp.length; i++ ) {
        if (document.frmKensaku.rdbDisp[i].checked) {
            rdbDispValue = document.frmKensaku.rdbDisp[i].value;
        }
    }
    for (i = 0; i < document.frmKensaku.rdbDate.length; i++ ) {
        if (document.frmKensaku.rdbDate[i].checked) {
            rdbDateValue = document.frmKensaku.rdbDate[i].value;
        }
    }
    for (i = 0; i < document.frmKensaku.rdbLocation.length; i++ ) {
        if (document.frmKensaku.rdbLocation[i].checked) {
            rdbLocationValue = document.frmKensaku.rdbLocation[i].value;
        }
    }
    for (i = 0; i < document.frmKensaku.rdbOutputOrder.length; i++ ) {
        if (document.frmKensaku.rdbOutputOrder[i].checked) {
            rdbOutputOrderValue = document.frmKensaku.rdbOutputOrder[i].value;
        }
    }
    csSetCookie("gjr180radDisp"       , rdbDispValue);
    csSetCookie("gjr180chkGroup"      , document.frmKensaku.chkGroup.checked);
    csSetCookie("gjr180radData"       , rdbDateValue);
    csSetCookie("gjr180chkPageShiwake", document.frmKensaku.chkPageShiwake.checked);
    csSetCookie("gjr180radLocation"   , rdbLocationValue);
    csSetCookie("gjr180chkPageDisp"   , document.frmKensaku.chkPageDisp.checked);
    csSetCookie("gjr180radOutputOrder", rdbOutputOrderValue);
}

    //-->
</script>
<body onload="<%= xstrCngRouteGp%>;<%= xstrCngRoute%>;<%= xstrCngShiwakeGp%>;<%= xstrCngLocation%>;onClickRadioDisp(<%= apstrCookieRadDisp%>);onClickRadioHiduke(<%= apstrCookieRadData%>);">
<table border="0" cellspacing="0" cellpadding="0" height="100%" width="100%" align="center">
<tr>
	<td>
		<form method="post" name="frmKensaku" target="fraMeisai" action="crw.asp?hidPhase=0">	
			<table width="550px" border="1" cellspacing="1" cellpadding="0" align="center" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
			<%'--表示条件--%>
			<tr>
				<td width="30%" rowspan="2" align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white">表示条件</font>
				</td>
				<td width="*" align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
					<label for="rdbDisp_1">
						<input type="radio" name="rdbDisp" id="rdbDisp_1" value="1" onclick="onClickRadioDisp(this.value);"
						 <%If apstrCookieRadDisp = "1" Then Response.Write("checked") End If%>>店舗別
					</label>
					<label for="rdbDisp_2">
						<input type="radio" name="rdbDisp" id="rdbDisp_2" value="2" onclick="onClickRadioDisp(this.value);"
						 <%If apstrCookieRadDisp = "2" Then Response.Write("checked") End If%>>食材別
					</label>
					<label for="rdbDisp_3">
						<input type="radio" name="rdbDisp" id="rdbDisp_3" value="3" onclick="onClickRadioDisp(this.value);"
						 <%If apstrCookieRadDisp = "3" Then Response.Write("checked") End If%>>食材単位
					</label>
				</td>
			</tr>
			<%'--食材大分類--%>
			<tr>
				<td align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
					<label for="chkGroup">
						<input type="checkbox" name="chkGroup" id="chkGroup"
						 <%If apstrCookieChkGroup = "true" Then Response.Write("checked") End If%>>食材大分類ごとに出力
					</label>
				</td>
			</tr>
			<%'--日付指定--%>
			<tr>
				<td align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white">日付指定</font>
				</td>
				<td align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
					<label for="rdbDate_1">
						<input type="radio" name="rdbDate" id="rdbDate_1" value="1" onclick="onClickRadioHiduke(this.value);"
						 <%If apstrCookieRadData = "1" Then Response.Write("checked") End If%>><% = apstrLblNouhinbiDate %>指定
					</label>
					<label for="rdbDate_2">
						<input type="radio" name="rdbDate" id="rdbDate_2" value="2" onclick="onClickRadioHiduke(this.value);"
						 <%If apstrCookieRadData = "2" Then Response.Write("checked") End If%>>受注日指定
					</label>
				</td>
			</tr>
			<%'--納品・受注日--%>
			<tr>
				<td align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white"><div id="hidukeName"><% = apstrLblNouhinbiDate %></div></font>
				</td>
				<td align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
					<select size="1" id="selYear" name="selYear">
						<%For xIdx = (xintYear - 1) To (xintYear + 1)%>
						<option value="<%= xIdx%>" <%If xintYear = xIdx Then Response.Write("selected") End If%> ><%= xIdx%></option>
						<%Next%>
					</select>年
					<select size="1" id="selMonth" name="selMonth">
						<%For xIdx = 1 To 12%>
						<option value="<%= xIdx%>" <%If xintMonth = xIdx Then Response.Write("selected") End If%> ><%= xIdx%></option>
						<%Next%>
					</select>月
					<select size="1" id="selDay" name="selDay">
						<%For xIdx = 1 To 31%>
						<option value="<%= xIdx%>" <%If xintDay = xIdx Then Response.Write("selected") End If%> ><%= xIdx%></option>
						<%Next%>
					</select>日
				</td>
			</tr>
			<%'--営業所--%>
			<tr>
				<td align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white">営業所</font>
				</td>
				<td align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
					<select size="1" id="selEigyou" name="selEigyou" style="width:100%"
						onchange="<%= xstrCngRouteGp%>;<%= xstrCngRoute%>;<%= xstrCngShiwakeGp%>;<%= xstrCngLocation%>;onChangeSelectShiwake(frmKensaku.selShiwakeGp.value);">
						<%For xIdx = 0 To (apintSrcEigyouCnt - 1)%>
						<option value="<% = apstrSrcEigyouTbl(0, xIdx) %>"><% = apstrSrcEigyouTbl(1, xIdx) %></option>
						<%Next%>
					</select>
				</td>
			</tr>
			<%'--配送ルートグループ--%>
			<tr>
				<td align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white">配送ﾙｰﾄｸﾞﾙｰﾌﾟ</font>
				</td>
				<td align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
					<select size="1" id="selRouteGp" name="selRouteGp" style="width:100%"
							onchange="<%= xstrCngRoute%>">
						<%For xIdx = 0 To (apintSrcRouteGpCnt - 1)%>
						<option value="<% = apstrSrcRouteGpTbl(1, xIdx) %>"><% = apstrSrcRouteGpTbl(2, xIdx) %></option>
						<%Next%>
					</select>
				</td>
			</tr>
			<%'--配送ルート--%>
			<tr>
				<td align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white">配送ﾙｰﾄ</font>
				</td>
				<td align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
					<select size="1" id="selRoute" name="selRoute" style="width:100%">
						<%For xIdx = 0 To (apintSrcRouteCnt - 1)%>
						<option value="<% = apstrSrcRouteTbl(2, xIdx) %>"><% = apstrSrcRouteTbl(3, xIdx) %></option>
						<%Next%>
					</select>
				</td>
			</tr>
			<%'--仕分グループ--%>
			<tr>
				<td align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white">仕分ｸﾞﾙｰﾌﾟ</font>
				</td>
				<td align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
					<select size="1" id="selShiwakeGp" name="selShiwakeGp" style="width:100%" onchange="onChangeSelectShiwake(this.value);">
						<%For xIdx = 0 To (apintSrcShiwakeGpCnt - 1)%>
						<option value="<% = apstrSrcShiwakeGpTbl(1, xIdx) %>"><% = apstrSrcShiwakeGpTbl(2, xIdx) %></option>
						<%Next%>
					</select>
				</td>
			</tr>
			<%'--企業名--%>
			<tr>
				<td align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white">企業名</font>
				</td>
				<td align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
					<select size="1" id="selKigyou" name="selKigyou" style="width:100%">
						<%For xIdx = 0 To (apintSrcKigyouCnt - 1)%>
						<option value="<% = apstrSrcKigyouTbl(0, xIdx) %>"><% = apstrSrcKigyouTbl(1, xIdx) %></option>
						<%Next%>
					</select>
				</td>
			</tr>
			<%'--ロケーション--%>
			<tr>
				<td width="30%" rowspan="2" align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white">ﾛｹｰｼｮﾝ</font>
				</td>
				<td width="*" align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
					<select size="1" id="selLocation" name="selLocation" style="width:100%">
						<%For xIdx = 0 To (apintSrcLocationCnt - 1)%>
						<option value="<% = apstrSrcLocationTbl(1, xIdx) %>"><% = apstrSrcLocationTbl(2, xIdx) %></option>
						<%Next%>
					</select>
				</td>
			</tr>
			<tr>
				<td align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
					<label for="rdbLocation_0">
						<input type="radio" name="rdbLocation" id="rdbLocation_0" value="0" onclick="onClickRadioLocation();"
						 <%If apstrCookieRadLocation = "0" Then Response.Write("checked") End If%>>非表示
					</label>
					<label for="rdbLocation_1">
						<input type="radio" name="rdbLocation" id="rdbLocation_1" value="1" onclick="onClickRadioLocation();"
						 <%If apstrCookieRadLocation = "1" Then Response.Write("checked") End If%>>表示(ﾍｯﾀﾞ)
					</label>
					<label for="rdbLocation_2">
						<input type="radio" name="rdbLocation" id="rdbLocation_2" value="2" onclick="onClickRadioLocation();"
						 <%If apstrCookieRadLocation = "2" Then Response.Write("checked") End If%>>表示(明細)
					</label>
				</td>
			</tr>
            <%'--出力順--%>
			<tr>
				<td align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white">出力順</font>
				</td>
				<td align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
					<label for="rdbOutputOrder_1">
						<input type="radio" name="rdbOutputOrder" id="rdbOutputOrder_1" value="1"
						 <%If apstrCookieRadOutputOrder = "1" Then Response.Write("checked") End If%>>食材順
					</label>
					<label for="rdbOutputOrder_2">
						<input type="radio" name="rdbOutputOrder" id="rdbOutputOrder_2" value="2"
						 <%If apstrCookieRadOutputOrder = "2" Then Response.Write("checked") End If%>>ﾛｹｰｼｮﾝ順
					</label>
				</td>
			</tr>
			<%'--改ページ条件--%>
			<tr>
				<td width="30%" rowspan="2" align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white">改ﾍﾟｰｼﾞ条件</font>
				</td>
				<td width="*" align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
					<label for="chkPageShiwake">
						<input type="checkbox" name="chkPageShiwake" id="chkPageShiwake" disabled>仕分ｸﾞﾙｰﾌﾟで改ﾍﾟｰｼﾞ
					</label>
				</td>
			</tr>
			<tr>
				<td align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
					<label for="chkPageDisp">
						<input type="checkbox" name="chkPageDisp" id="chkPageDisp"
						 <% If apstrCookieChkPageDisp = "true" Then Response.Write("checked") End If%>>表示条件単位で改ﾍﾟｰｼﾞ
					</label>
				</td>
			</tr>
			</TABLE>
			<input type="hidden" name="bkcenter" value="<% = Request("bkcenter") %>" />
		</form>
	</td>
</tr>
</table>
</body>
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
'*  更新履歴　: 2009/02/18 Ver 001 版数を001とする  by 鈴木
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "error.asp?errorCd=<% = apintError %>";
}
-->
</script>
<body onload="GotoError();"></body>
<%
End Sub
%>