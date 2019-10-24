

<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 1.0.0
'*  機能概要　　　: 登録画面を表示
'*  備考　　　　　:
'*  更新履歴　    : 2009/04/08 Ver 001 版数を001とする by 鈴木
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
</HEAD>

<SCRIPT Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();

// データチェック
function afChkData()
{
	// 納品日 -- 日付妥当性
	<% csChkDate "document.frmKensaku.selYear","document.frmKensaku.selMonth","document.frmKensaku.selDay" %>
	// 品名 -- SQL文字列チェック
	<% csChkSQL "document.frmKensaku.txtName" %>
	// 品名 -- 文字数チェック(50)
	<% csChkLength "document.frmKensaku.txtName","50" %>
	// 仕分店舗CD(From) -- SQL文字列チェック
	<% csChkSQL "document.frmKensaku.txtSTenCDFrom" %>
	// 仕分店舗CD(To) -- SQL文字列チェック
	<% csChkSQL "document.frmKensaku.txtSTenCDTo" %>
	// 仕分店舗CD -- 大小チェック
	<% csNumcompare "document.frmKensaku.txtSTenCDFrom","document.frmKensaku.txtSTenCDTo" %>
	
	return true;
}

// 納品日の曜日表示
function afOnChangeNouhinDate()
{
	<% csGetDayname "document.frmKensaku.selYear","document.frmKensaku.selMonth","document.frmKensaku.selDay","spanDayName" %>	
	return true;
}

// ラベルシート（ラジオボタン）クリック時の処理
function onClickRdbSheet (varIntCol, varIntRow)
{
	var i
	// hidden項目に値をセット
	document.frmKensaku.printColNum.value = varIntCol;
	document.frmKensaku.printRowNum.value = varIntRow;
	// 印刷開始位置コンボの中身をクリア
	while (document.frmKensaku.selCol.length > 0) {
		document.frmKensaku.selCol.options[document.frmKensaku.selCol.length - 1] = null;
	}
	while (document.frmKensaku.selRow.length > 0) {
		document.frmKensaku.selRow.options[document.frmKensaku.selRow.length - 1] = null;
	}
	// 印刷開始位置コンボの中身を生成
	document.frmKensaku.selCol.length = varIntCol
	document.frmKensaku.selRow.length = varIntRow
	for (i = 0; i<varIntCol; i++) {
		document.frmKensaku.selCol.options[i].text  = (i + 1)
		document.frmKensaku.selCol.options[i].value = (i + 1)
	}
	for (i = 0; i<varIntRow; i++) {
		document.frmKensaku.selRow.options[i].text  = (i + 1)
		document.frmKensaku.selRow.options[i].value = (i + 1)
	}
}
//-->
</SCRIPT>

<%	
	
	'■変数宣言
	'変数宣言
	Dim agintError			'ｴﾗｰｺｰﾄﾞ
	Dim	aglngShiireCd		'仕入先CD
	Dim aglngEigyouCd		'営業所コード
	Dim agstrWkDate			'システム日付
	'検索コンボボックス用テーブル
	Dim apstrSrcEigyouTbl()		'営業所テーブル
	Dim apintSrcEigyouCnt		'営業所テーブル取得数
	Dim apstrSrcKigyouTbl()		'企業テーブル
	Dim apintSrcKigyouCnt		'企業テーブル取得数
	Dim apstrSrcTenpoTbl()		'店舗テーブル
	Dim apintSrcTenpoCnt		'店舗テーブル取得数
	
	'コンボボックスの連動JavaScriptを作成
	Call csChgSecondListValue
	Call csChgThirdListValue

	Call csGetCookie
	Call csSetCookie
	
	'メイン
	Call asMain

Sub asMain()
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'ﾌｨｰﾙﾄﾞ設定
	aglngShiireCd = Session("wk_ComCD")	'仕入先コード
	If isnull(Session("wk_BrcCD")) Then
		'営業所CD未指定ログイン時
		aglngEigyouCd = 0
	Else
		'営業所CD指定ログイン時
		aglngEigyouCd = CLng(Session("wk_BrcCD"))
	End If
	
	'システム日付取得
	agstrWkDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	
	'ｾﾚｸﾄﾎﾞｯｸｽ用ﾃﾞｰﾀ取得
	If afGetSelectData() = False Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'画面表示
	Call asKensakuHTML
	
End Sub
%>

<%
Function afGetSelectData()
'************************************************************************
'*  関数名　　: Function afGetSelectData() 
'*  版数　　　: 001
'*  機能概要　:	セレクトボックス内のデータを取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/02/18 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim agstrResultFlg
	
	On Error Resume Next
	
	afGetSelectData = False
	
	'データベース接続
	If Not(cfConnectDatabase) Then 
		agintError = 99
		Exit Function
	End If
	
	'営業所データ取得
	xStr = ""
	xStr = xStr & "SELECT 0 AS 営業所CD"
	xStr = xStr & "     , '未設定' AS 営業所名称"
	xStr = xStr & " UNION "
	xStr = xStr & "SELECT 営業所CD"
	xStr = xStr & "     , 営業所名称"
	xStr = xStr & "  FROM M_仕入先営業所"
	xStr = xStr & " WHERE 仕入先CD = " & aglngShiireCd
	xStr = xStr & " ORDER BY 営業所CD"
	agstrResultFlg = cfMkArraySearchData(xStr, apintSrcEigyouCnt, apstrSrcEigyouTbl, False)
	Select Case agstrResultFlg
		Case SQL_NG	'取得ｴﾗｰ
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gjr230")
			agintError = 99
			Exit Function
		Case Else	'取得成功
			'営業所コンボボックス連動JavaScriptの準備
			Call csMoveArray(apstrSrcEigyouTbl, cgintFirst)
	End Select
	
	'企業データ取得
	xStr = ""
	xStr = xStr & "SELECT ISNULL(M_仕入先営業所設定.営業所CD, 0) AS 営業所CD"
	xStr = xStr & "     , M_企業.企業CD"
	xStr = xStr & "     , M_企業.企業名称"
	xStr = xStr & "  FROM M_店舗仕入先選択"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "       M_仕入先営業所設定"
	xStr = xStr & "    ON M_店舗仕入先選択.企業CD = M_仕入先営業所設定.企業CD"
	xStr = xStr & "   AND M_店舗仕入先選択.店舗CD = M_仕入先営業所設定.店舗CD"
	xStr = xStr & "   AND M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD"
	xStr = xStr & " INNER JOIN"
	xStr = xStr & "       M_企業仕入先"
	xStr = xStr & "    ON M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
	xStr = xStr & "   AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
	xStr = xStr & " INNER JOIN"
	xStr = xStr & "       M_企業"
	xStr = xStr & "    ON M_店舗仕入先選択.企業CD = M_企業.企業CD"
	xStr = xStr & " WHERE M_店舗仕入先選択.仕入先CD = " & aglngShiireCd
	xStr = xStr & " GROUP BY"
	xStr = xStr & "       営業所CD"
	xStr = xStr & "     , M_企業.企業CD"
	xStr = xStr & "     , M_企業.企業名称"
	xStr = xStr & " ORDER BY"
	xStr = xStr & "       営業所CD"
	xStr = xStr & "     , M_企業.企業CD"
	agstrResultFlg = cfMkArraySearchData(xStr, apintSrcKigyouCnt, apstrSrcKigyouTbl, False)
	Select Case agstrResultFlg
		Case SQL_NG	'取得エラー
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gjr230")
			agintError = 99
			Exit Function
		Case Else	'取得成功
			'企業コンボボックス連動JavaScriptの準備
			cgstrSecondValueNm	= "agValKigyou"	'子リストボックスVALUE JAVA格納配列名
			cgstrSecondTextNm = "agTxtKigyou"	'子リストボックスTEXT JAVA格納配列名
			cgstrSecondCountNm	= "agCntKigyou"	'子リスト親毎カウント JAVA格納配列名
			Call csMoveArray(apstrSrcKigyouTbl, cgintSecond)
			Call csMakeSecondArray(agstrResultFlg, apintSrcEigyouCnt, 0, 0, 1, 2)
	End Select
	
	'店舗データ取得
	xStr = ""
	xStr = xStr & "SELECT ISNULL(M_仕入先営業所設定.営業所CD, 0) AS 営業所CD"
	xStr = xStr & "     , M_店舗.企業CD"
	xStr = xStr & "     , M_店舗.店舗CD"
	xStr = xStr & "     , M_店舗.店舗名称"
	xStr = xStr & "  FROM M_店舗"
	xStr = xStr & " INNER JOIN"
	xStr = xStr & "       M_店舗仕入先選択"
	xStr = xStr & "    ON M_店舗.企業CD = M_店舗仕入先選択.企業CD"
	xStr = xStr & "   AND M_店舗.店舗CD = M_店舗仕入先選択.店舗CD"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "       M_仕入先営業所設定"
	xStr = xStr & "    ON M_店舗仕入先選択.企業CD = M_仕入先営業所設定.企業CD"
	xStr = xStr & "   AND M_店舗仕入先選択.店舗CD = M_仕入先営業所設定.店舗CD"
	xStr = xStr & "   AND M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "       M_店舗詳細"
	xStr = xStr & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xStr = xStr & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "       M_企業修正"
	xStr = xStr & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xStr = xStr & " WHERE M_店舗仕入先選択.仕入先CD = " & aglngShiireCd
	xStr = xStr & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99'"
	xStr = xStr & "             THEN CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付), 111)"
	xStr = xStr & "             ELSE '9999/99/99'"
	xStr = xStr & "         END ) >= '" & Format(Now(),"yyyy/mm/dd") & "'"
	xStr = xStr & " ORDER BY "
	xStr = xStr & "       営業所CD"
	xStr = xStr & "     , M_店舗.企業CD"
	xStr = xStr & "     , M_店舗.店舗CD"
	agstrResultFlg = cfMkArraySearchData(xStr, apintSrcTenpoCnt, apstrSrcTenpoTbl, False)
	Select Case agstrResultFlg
		Case SQL_NG	'取得エラー
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gjr230")
			agintError = 99
			Exit Function
		Case Else	'取得成功
			'企業コンボボックス連動JavaScriptの準備
			cgstrThirdValueNm = "agValTenpo"	'孫リストボックスVALUE JAVA格納配列名
			cgstrThirdTextNm = "agTxtTenpo"		'孫リストボックスTEXT JAVA格納配列名
			cgstrThirdCountNm = "agCntTenpo"	'孫リスト親毎カウント JAVA格納配列名
			Call csMoveArray(apstrSrcTenpoTbl, cgintThird)
			Call csMakeThirdArray(agstrResultFlg, apintSrcEigyouCnt, 0, 0, 1, 0, 1, 2, 3)
	End Select
	
	Call csChgSecondListValue
	Call csChgThirdListValue 
	
	'データベース接続解除
	Call cfCloseDatabase
	
	'エラー発生時
	If Err.number <> 0 Then
		agintError = 99
		Exit Function
	End If
	
	afGetSelectData = True
End Function
%>

<%
Sub asKensakuHTML()
'************************************************************************
'*  関数名　　: Sub asKensakuHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/18 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xIdx		'ﾙｰﾌﾟｶｳﾝﾀ
	Dim intYear		'システム日付(年) 
	Dim intMonth	'システム日付(月) 
	Dim intDay		'システム日付(日)
	
	'システム日付取得 
	intYear = Cint(DatePart("yyyy", now))
	intMonth = Cint(DatePart("m", now))
	intDay = Cint(DatePart("d", now))
%>
	<BODY onload="csChgSecondListValue(frmKensaku.selKigyou, frmKensaku.selEigyou.selectedIndex, null, false, true, agValKigyou, agTxtKigyou, agCntKigyou, 1);
				  csChgThirdListValue (frmKensaku.selTenpo,  frmKensaku.selEigyou.selectedIndex, frmKensaku.selKigyou.selectedIndex, null, false, true, true, agValTenpo, agTxtTenpo, agCntTenpo, 1);">
	<TABLE border="0" cellspacing="0" cellpadding="0" height="100%" width="100%" align="center">
	<TR><TD>
		<FORM method="post" name="frmKensaku" target="fraMeisai" onSubmit="fraMeisai.document.close();" action="crw.asp?hidPhase=0">	
		<TABLE width="470px" border="1" cellspacing="1" cellpadding="0" align="center" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
		<% '=========== 【ｾﾚｸﾄﾎﾞｯｸｽ】納品日 =========== %>
		<TR>
			<TD align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
				<FONT color="white"><DIV id="hidukeName">納品日</DIV></FONT></TD>
			<TD nowrap align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
				<TABLE border="0" cellspacing="0" cellpadding="0" width="100%">
					<TR>
						<TD>
							<SELECT size="1" id="selYear" name="selYear" onchange="afOnChangeNouhinDate();">
							<%For xIdx = (intYear - 1) To (intYear + 1)%>
								<OPTION value="<% = xIdx %>" <% If intYear = xIdx Then Response.Write("selected") End If %> ><% = xIdx %></OPTION>
							<%Next%>
							</SELECT>年
							<SELECT size="1" id="selMonth" name="selMonth" onchange="afOnChangeNouhinDate();">
							<%For xIdx = 1 To 12%>
								<OPTION value="<% = xIdx %>" <% If intMonth = xIdx Then Response.Write("selected") End If %> ><% = xIdx %></OPTION>
							<%Next%>
							</SELECT>月
							<SELECT size="1" id="selDay" name="selDay" onchange="afOnChangeNouhinDate();">
							<%For xIdx = 1 To 31%>
								<OPTION value="<% = xIdx %>" <% If intDay = xIdx Then Response.Write("selected") End If %> ><% = xIdx %></OPTION>
							<%Next%>
							</SELECT>日
							<SPAN id="spanDayName"></SPAN><TD>
						<TD align="right">
							<INPUT type="button" value="入力リセット" style="WIDTH:80px;" id="btnReset" name="btnReset" onclick="document.frmKensaku.reset();afOnChangeNouhinDate();"></TD>
					</TR>
				</TABLE></TD>
		</TR>
		<SCRIPT Language="JavaScript">
		<!--
			afOnChangeNouhinDate();
		//-->
		</SCRIPT>
		<% '=========== 【ｾﾚｸﾄﾎﾞｯｸｽ】営業所名(営業所指定ログイン時は非表示) =========== %>
		<TR <% If aglngEigyouCd <> 0 Then Response.Write("style=""display:none;""") End If %>>
			<TD align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
				<FONT color="white">営業所名</FONT></TD>
			<TD align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
				<SELECT size="1" id="selEigyou" name="selEigyou" style="width:80%"
						onchange="csChgSecondListValue(frmKensaku.selKigyou, frmKensaku.selEigyou.selectedIndex, null, false, true, agValKigyou, agTxtKigyou, agCntKigyou, 1);
								  csChgThirdListValue (frmKensaku.selTenpo,  frmKensaku.selEigyou.selectedIndex, frmKensaku.selKigyou.selectedIndex, null, false, true, true, agValTenpo, agTxtTenpo, agCntTenpo, 1);">
				<%For xIdx = 0 To (apintSrcEigyouCnt - 1)%>
					<OPTION value="<% = apstrSrcEigyouTbl(0, xIdx) %>" <% If aglngEigyouCd = CLng(apstrSrcEigyouTbl(0, xIdx)) Then Response.Write("selected") End If %>><% = apstrSrcEigyouTbl(1, xIdx) %></OPTION>
				<%Next%>
				</SELECT></TD>
		</TR>
		<% '=========== 【ｾﾚｸﾄﾎﾞｯｸｽ】企業名 =========== %>
		<TR>
			<TD align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
				<FONT color="white">企業名</FONT></TD>
			<TD align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
				<SELECT size="1" id="selKigyou" name="selKigyou" style="width:80%"
						onchange="csChgThirdListValue (frmKensaku.selTenpo,  frmKensaku.selEigyou.selectedIndex, frmKensaku.selKigyou.selectedIndex, null, false, true, true, agValTenpo, agTxtTenpo, agCntTenpo, 1);">
				<%For xIdx = 0 To (apintSrcKigyouCnt - 1)%>
					<OPTION value="<% = apstrSrcKigyouTbl(0, xIdx) %>"><% = apstrSrcKigyouTbl(1, xIdx) %></OPTION>
				<%Next%>
				</SELECT></TD>
		</TR>
		<% '=========== 【ｾﾚｸﾄﾎﾞｯｸｽ】店舗名 =========== %>
		<TR>
			<TD align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
				<FONT color="white">店舗名</FONT></TD>
			<TD align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
				<SELECT size="1" id="selTenpo" name="selTenpo" style="width:80%">
				<%For xIdx = 0 To (apintSrcTenpoCnt - 1)%>
					<OPTION value="<% = apstrSrcTenpoTbl(0, xIdx) %>"><% = apstrSrcTenpoTbl(1, xIdx) %></OPTION>
				<%Next%>
				</SELECT></TD>
		</TR>
		<% '=========== 【ﾃｷｽﾄﾎﾞｯｸｽ】名称 =========== %>
		<TR>
			<TD align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
				<FONT color="white">名称</FONT></TD>
			<TD align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
				＊ <INPUT type="text" name="txtName" style=" width:200px" onfocus="this.focus();" maxlength="50" value="<%=request("txtName")%>"> ＊</TD>
		</TR>
		<% '=========== 【ﾃｷｽﾄﾎﾞｯｸｽ】仕分店舗CD =========== %>
		<TR>
			<TD align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
				<FONT color="white">仕分店舗CD</FONT></TD>
			<TD align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
				<INPUT type="text" name="txtSTenCDFrom" style=" width:80px" onfocus="this.focus();" maxlength="8" value="<%=request("txtSTenCDFrom")%>">　～　
				<INPUT type="text" name="txtSTenCDTo" style=" width:80px" onfocus="this.focus();" maxlength="8" value="<%=request("txtSTenCDTo")%>"></TD>
		</TR>
		<% '=========== 【ﾗｼﾞｵﾎﾞﾀﾝ】ラベルシート =========== %>
		<TR>
			<TD align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
				<FONT color="white">ラベルシート</FONT></TD>
			<TD align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
				<TABLE border="0" cellspacing="0" cellpadding="0" width="100%">
					<TR>
						<TD>
							<INPUT type="radio" name="rdbSheet" onclick="onClickRdbSheet(3,7)" value=1 checked>21枚(3列7行)
							<INPUT type="radio" name="rdbSheet" onclick="onClickRdbSheet(2,6)" value=2        >12枚(2列6行)
						<TD align="right">
							（1シートあたりのラベル数）</TD>
					</TR>
				</TABLE></TD>
		</TR>
		<INPUT type="hidden" id="printColNum" name="printColNum" value="3">
		<INPUT type="hidden" id="printRowNum" name="printRowNum" value="7">
		<% '=========== 【ｾﾚｸﾄﾎﾞｯｸｽ】印刷開始位置 =========== %>
		<TR>
			<TD align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
				<FONT color="white">印刷開始位置</FONT></TD>
			<TD align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
				<SELECT size="1" id="selCol" name="selCol">
				<%For xIdx = 1 To 3%>
					<OPTION value="<% = xIdx %>"><% = xIdx %></OPTION>
				<%Next%>
				</SELECT>列
				<SELECT size="1" id="selRow" name="selRow">
				<%For xIdx = 1 To 7%>
					<OPTION value="<% = xIdx %>"><% = xIdx %></OPTION>
				<%Next%>
				</SELECT>行</TD>
		</TR>
		</TABLE>
		</FORM>
	</TD></TR>
	</TABLE>
	</BODY>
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
'*  更新履歴　: 2009/02/18 Ver 001 版数を001とする  by Suzuki
'************************************************************************
%>
	<SCRIPT Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</SCRIPT>
	<BODY onload="GotoError();"></BODY>
<%
End Sub
%>