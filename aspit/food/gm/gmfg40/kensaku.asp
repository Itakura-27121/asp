<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2009/05/20 Ver 9.5.20 新規作成 by 鈴木
'************************************************************************
%>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="const.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">

<SCRIPT Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//フォームサブミット処理(command.aspの検索ボタンから呼び出し)
function afFormSubmit(){
	// ☆入力チェック☆
	// 検索区分(必須チェック)
	if (frmKensaku.rdoUseKbn[2].checked == false) {
		// 使用中・終了分のとき1つ以上チェック必須
		<%If CON_ZAIKO_USE_FLG = 1 Then%>
		if ((frmKensaku.chkSrcKbnH.checked == false) && (frmKensaku.chkSrcKbnZ.checked == false)) {
		<%Else%>
		if (frmKensaku.chkSrcKbnH.checked == false) {
		<%End If%>
			alert("取扱区分が使用中または終了分の場合、検索区分にチェックが必要です");
			return;
		}
	}
	// 日付(妥当性チェック)
	if (csFuncChkDate(frmKensaku.selYear, frmKensaku.selMonth, frmKensaku.selDay) == false) {
		frmKensaku.selYear.focus();
		return;
	}
	// 店舗CDFrom(数値チェック)
	<% csIsNumeric "frmKensaku.txtTenpoCDFrom" %>
	// 店舗CDTo(数値チェック)
	<% csIsNumeric "frmKensaku.txtTenpoCDTo" %>
	// 店舗CD(大小チェック)
	<% csNumcompare "document.frmKensaku.txtTenpoCDFrom","document.frmKensaku.txtTenpoCDTo" %>
	// 店舗名称(禁則文字チェック)
	<% csChkSQL "document.frmKensaku.txtTenpoName" %>
	// 店舗名称(文字数チェック)
	<% csChkLength "document.frmKensaku.txtTenpoName",50 %>
	// 食材名称(未入力チェック)
	if (frmKensaku.hidShokuzaiCd.value == "") {
		alert("食材を選択してください");
		return false;
	}
	
	// 検索ボタンを無効化
	parent.fraCommand.asSetBtnEnabled(false);
	// フォームサブミット
	frmKensaku.submit();
}

var subWin;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}

//サブウィンドウから食材名表示 
function afSyokuzaiNmSet(aplngCode,aplngNM,aplngGyoshokuCd)
{
	parent.fraKensaku.document.frmKensaku.hidShokuzaiCd.value	= aplngCode;
	parent.fraKensaku.document.frmKensaku.hidShokuzaiNm.value	= aplngNM;
	parent.fraKensaku.document.frmKensaku.hidGyoshokuCd.value	= aplngGyoshokuCd;
	parent.fraKensaku.fntShokuzai.innerText	= aplngNM;
	return true;
}

//クッキー保存
function asjSetCookie()
{
	csSetCookie("gmfg40selMeisaiNumPerPage", frmKensaku.selMeisaiNumPerPage.value);
}

<% Call csFuncChkDate%>

-->
</SCRIPT>

</HEAD>
	
<%
	'■変数宣言
	Dim aglngKigyoCd			'企業CD
	Dim aglngTenpoCd			'店舗CD
	Dim agblnFCTenpoExists		'FC店舗存在ﾌﾗｸﾞ
	'クッキー値
	Dim asstrCookieNumPerPage	'表示件数
	'セレクト用変数
	Dim agarrstrGyotaiData()	'業態名リスト
	Dim agintGyotaiDataCnt		'業態名リスト件数
	Dim agarrstrAreaData()		'地区名リスト
	Dim agintAreaDataCnt		'地区名リスト件数
	
	
	Dim agstrTenpoNm						'所属店舗名
	
	Dim agintTenpoKbn						'店舗区
	
	'クッキー値操作JavaScriptを作成
	Call csGetCookie
	Call csSetCookie
	
	'主処理
	Call asMain()
	
	'食材検索サブウィンドウ表示
	Call csOpenKigyoSyokuzaiSubWin()
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/05/20 Ver 9.5.20 新規作成 by 鈴木
'************************************************************************
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'セッション値保存
	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd = Session("wk_BrcCD")
	
	'Cookie値取得(取得不可の場合、初期値をセット)
	asstrCookieNumPerPage = Request.Cookies("gmfg40selMeisaiNumPerPage")
	If asstrCookieNumPerPage = "" Then
		asstrCookieNumPerPage = "15"
	End If
	
	'検索条件の業態データ取得
	If Not afGetGyotai() Then Exit Sub
	
	'検索条件の地区データ取得
	If Not afGetArea() Then Exit Sub
	
	'FC店舗の存在ﾌﾗｸﾞ取得
	If Not afGetExistsFCTenpo() Then Exit Sub
	
	'HTML作成
	Call asMakeHTML
	
End Sub
%>

<%
Function afGetGyotai()
'************************************************************************
'*  関数名　　: function afGetGyotai() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の業態リスト取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴  : 2009/05/20 Ver 9.5.20 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	
On Error Resume Next
	
	afGetGyotai = false
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT 業態CD"
	xSql = xSql & "     , 業態名称"
	xSql = xSql & "  FROM M_業態"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	'SQL実行
	Select Case cfMkArraySearchData(xSql, agintGyotaiDataCnt, agarrstrGyotaiData, True)
		Case SQL_NG
			'エラー
			Call asErrorHTML(99)
			Call csOutputLogTxt(err.number, "afGetGyotai(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfg40")
			Exit Function
		Case SQL_DATA_NONE
			'検索データ無し
			Call asErrorHTML(1)
			Exit Function
	End Select
	
	afGetGyotai = True
	
End function
%>

<%
Function afGetArea()
'************************************************************************
'*  関数名　　: function afGetArea() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の地区リスト取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴  : 2009/05/20 Ver 9.5.20 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	
On Error Resume Next
	
	afGetArea = false
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT 地区CD"
	xSql = xSql & "     , 地区名称"
	xSql = xSql & "  FROM M_地区"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	'SQL実行
	Select Case cfMkArraySearchData(xSql, agintAreaDataCnt, agarrstrAreaData, True)
		Case SQL_NG
			'エラー
			Call asErrorHTML(99)
			Call csOutputLogTxt(err.number, "afGetArea(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfg40")
			Exit Function
		Case SQL_DATA_NONE
			'検索データ無し
			Call asErrorHTML(1)
			Exit Function
	End Select
	
	afGetArea = True
	
End function
%>

<%
Function afGetExistsFCTenpo()
'************************************************************************
'*  関数名　　: function afGetExistsFCTenpo() 
'*  版数　　　: 001
'*  機能概要　: FC店舗の有無を取得する
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴  : 2009/05/20 Ver 9.5.20 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	Dim agarrstrTempData()
	Dim agintTempDataCnt
	
On Error Resume Next
	
	afGetExistsFCTenpo = False
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT COUNT(*)"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & "   AND 真FC区分 = 1"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, agintTempDataCnt, agarrstrTempData, True)
		Case SQL_NG
			'エラー
			Call asErrorHTML(99)
			Call csOutputLogTxt(err.number, "afGetExistsFCTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfg40")
			Exit Function
		Case SQL_DATA_NONE
			'検索データ無し
			agblnFCTenpoExists = False
		Case SQL_SUCCESS
			'取得成功
			agblnFCTenpoExists = True
	End Select
	
	afGetExistsFCTenpo = True
	
End function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索HTML記述
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/05/20 Ver 9.5.20 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
%>
<BODY>
<FORM action="meisai.asp" method="POST" name="frmKensaku" target="fraMeisai" onsubmit="return false">
	
	<TABLE width="390px" border="1" cellspacing="1" cellpadding="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align="center">
		<%'============ 表示件数 ============%>
		<TR>	
			<TD nowrap width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">表示件数</FONT>
			</TD>
			<TD nowrap width="220px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<SELECT name="selMeisaiNumPerPage" style="width:45px;">
				<%For xIdx = 5 To 25 Step 5%>
					<OPTION value="<%=xIdx%>"<%If CStr(xIdx) = asstrCookieNumPerPage Then Response.Write(" selected")%>><%=xIdx%></OPTION>
				<%Next%>
				</SELECT>
				件
			</TD>
			<TD nowrap width="90px" bgcolor="<% = MASTER_TABLE_FIELD %>" align="center">
				<INPUT type="reset" value="入力リセット" name="resClear" style="width:90px;" onclick="fntShokuzai.innerHTML=''">
			</TD>
		</TR>
		<%'============ 検索区分 ============%>
		<TR>
			<TD nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">検索区分</FONT>
			</TD>
			<TD nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=2>
				<INPUT type="checkbox" name="chkSrcKbnH">発注・仕入
				<%If CON_ZAIKO_USE_FLG = 1 Then%>
				<INPUT type="checkbox" name="chkSrcKbnZ">在庫
				<%End If%>
			</TD>
		</TR>
		<%'============ 取扱区分 ============%>
		<TR>
			<TD nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">取扱区分</FONT>
			</TD>
			<TD nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=2>
				<INPUT type="radio" name="rdoUseKbn" value="0" checked>使用中
				<INPUT type="radio" name="rdoUseKbn" value="1">終了分
				<INPUT type="radio" name="rdoUseKbn" value="2">全件
			</TD>
		</TR>
		<%'============ 日付 ============%>
		<TR>
			<TD nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">日付</FONT>
			</TD>
			<TD nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=2>
				<SELECT name="selYear">
				<%For xIdx = CInt(Year(Now()))-1 To CInt(Year(Now()))+1%>
					<OPTION value="<%=xIdx%>"<%If xIdx = CInt(Year(Now())) Then Response.Write(" selected")%>><%=xIdx%></OPTION>
				<%Next%>
				</SELECT>年
				<SELECT name="selMonth">
				<%For xIdx = 1 To 12%>
					<OPTION value="<%=xIdx%>"<%If xIdx = CInt(Month(Now())) Then Response.Write(" selected")%>><%=xIdx%></OPTION>
				<%Next%>
				</SELECT>月
				<SELECT name="selDay">
				<%For xIdx = 1 To 31%>
					<OPTION value="<%=xIdx%>"<%If xIdx = CInt(Day(Now())) Then Response.Write(" selected")%>><%=xIdx%></OPTION>
				<%Next%>
				</SELECT>日　現在
			</TD>
		</TR>
		<%'============ 業態名 ============%>
		<TR>
			<TD nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">業態名</FONT>
			</TD>
			<TD nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=2>
				<SELECT name="selGyotaiList" style="width:300px;" multiple>
					<OPTION value='NOSELECT' selected>選択なし</OPTION>
					<%For xIdx = 0 To (agintGyotaiDataCnt - 1)%>
					<OPTION value=<% = agarrstrGyotaiData(0, xIdx) %>><%=agarrstrGyotaiData(1, xIdx)%></OPTION>
					<%Next%>
				</SELECT>
			</TD>
		</TR>
		<%'============ 地区名 ============%>
		<TR>
			<TD nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">地区名</FONT>
			</TD>
			<TD nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=2>
				<SELECT name="selAreaList" style="width:300px;" multiple>
					<OPTION value='NOSELECT' selected>選択なし</OPTION>
					<%For xIdx = 0 To (agintAreaDataCnt - 1)%>
					<OPTION value=<% = agarrstrAreaData(0, xIdx) %>><%=agarrstrAreaData(1, xIdx)%></OPTION>
					<%Next%>
				</SELECT>
			</TD>
		</TR>
		<%'============ 店舗コード ============%>
		<TR>
			<TD nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">店舗コード</FONT>
			</TD>
			<TD nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=2>
				<INPUT type="text" name="txtTenpoCDFrom" maxlength="4" style="width:40px;">
				　～　
				<INPUT type="text" name="txtTenpoCDTo" maxlength="4" style="width:40px;">
			</TD>
		</TR>
		<%'============ 店舗名称 ============%>
		<TR>
			<TD nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">店舗名称</FONT>
			</TD>
			<TD nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=2>
				＊<INPUT type="text" name="txtTenpoName" maxlength="50" style="width:200px;">＊
			</TD>
		</TR>
		<%'============ FC区分(FC店舗が存在する場合のみ表示) ============%>
		<%If agblnFCTenpoExists Then%>
		<TR>
			<TD nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">FC区分</FONT>
			</TD>
			<TD nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=2>
				<INPUT type="radio" name="rdoFCKbn" value="0" checked>直営
				<INPUT type="radio" name="rdoFCKbn" value="1">FC
				<INPUT type="radio" name="rdoFCKbn" value="2">全店
			</TD>
		</TR>
		<%End If%>
		<%'============ 食材名称 ============%>
		<TR>
			<TD nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">食材名</FONT>
			</TD>
			<TD nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<FONT id="fntShokuzai" style="width:100%;"></FONT>
			</TD>
			<TD nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<INPUT type="button" value="食材検索" name="btnSearchShokuzai" style="width:90px;" onclick="csOpenKigyoSyokuzaiSubWin('parent.opener.afSyokuzaiNmSet(apstrSyoCd,apstrSyoNm,apstrGyoshokuCd)')">
			</TD>
		</TR>
	</TABLE>
	<INPUT type="hidden" name="hidPhase" value="0">
	<%'食材検索結果保持項目%>
	<INPUT type="hidden" name="hidShokuzaiCd">
	<INPUT type="hidden" name="hidShokuzaiNm">
	<INPUT type="hidden" name="hidGyoshokuCd">
</FORM>
</BODY>	
</HTML>
<%
End Sub
%>


<% 
Sub asErrorHTML(pPhase)
'************************************************************************
'*  関数名　　: asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーメッセージ表示HTML文作成
'*  引数　　　: エラー番号
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/05/20 Ver 9.5.20 新規作成 by 鈴木
'************************************************************************
	Dim xMsg

	Select Case pPhase
		Case 1
			xMsg = "処理に必要なデータがマスタに存在しません。<BR>管理者にお問い合わせください。"
		Case Else
			xMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select
%>
<BODY>

<TABLE border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<TR align="center">
	<TD nowrap align="center">
		<FONT color="red"><B><%=xMsg%></B></FONT>
		<INPUT type="hidden" name="hidErr" value="<%=err.Description%>">
	</TD>
</TR>
</TABLE>

</BODY>
</HTML>
<%	
End Sub
%>
