<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : head.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索条件を表示
'*  備考　　　　　:
'*  更新履歴	  : 2009/08/31 Rev 9.8.31 新規作成 by 鈴木
'*  更新履歴　　　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../portal/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../vbscript.asp"-->
<%
	'■ 変数宣言
	Dim apintSrcKbn			'検索区分
	Dim apintMsgCd			'メッセージコード
	'表示データ
	Dim apintLoopStart		'表示開始ｲﾝﾃﾞｯｸｽ
	Dim apintLoopEnd		'表示終了ｲﾝﾃﾞｯｸｽ
	Dim apintListCnt		'取得データ件数
	Dim aparrListData()		'取得データ配列
	'ページ遷移関連
	Dim apintCurPage		'現在ページ数
	Dim apintMaxPage		'最大ページ数
	Dim apintDispPerPage	'表示件数
	Dim apblnFlgDispPrev	'前へボタン表示可否
	Dim apblnFlgDispNext	'次へボタン表示可否
	Dim apstrtProcid			'PGIDを設定
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = PORTAL_SUBWIN_STYLESHEET %>">
<SCRIPT Language="JavaScript">
<!--
// ページ遷移処理
function afMovePage(vPage)
{
	document.frmPage.hidCurPage.value = vPage
	document.frmPage.submit();
}

// 初期表示時、親画面の投稿先選択をｻﾌﾞｳｨﾝﾄﾞｳのﾁｪｯｸﾎﾞｯｸｽに反映
function afReadToukousakiSelect(vSelId)
{
	var xIdx = 0;
	var xJdx = 0;
	var xSelTarget = parent.window.opener.document.getElementById(vSelId);
	var xValueWindow;
	var xValueParent;
	
	while (document.getElementById('chkSelect' + xIdx) != undefined) {
		
		// ｻﾌﾞｳｨﾝﾄﾞｳ側ﾁｪｯｸﾎﾞｯｸｽのValueを取得
		xValueWindow = document.getElementById('chkSelect' + xIdx).value;
		
		// 対応する親画面のｾﾚｸﾄ項目を検索
		xJdx = 0;
		while (xSelTarget.options[xJdx] != undefined) {
			xValueParent = xSelTarget.options[xJdx].value;
			if (xValueParent.indexOf(xValueWindow) != -1) {
				// 対応する項目の場合、選択状態を取得しｻﾌﾞｳｨﾝﾄﾞｳに反映
				document.getElementById('chkSelect' + xIdx).checked = xSelTarget.options[xJdx].selected;
				// ﾙｰﾌﾟを抜ける
				break;
			}
			++xJdx;
		}
		++xIdx;
	}
	
}

// 個別ﾁｪｯｸの変更時処理
function afChangeCheck(vSelId, vChkId, vChecked)
{
	var xIdx = 0;
	var xSelTarget = parent.window.opener.document.getElementById(vSelId);
	var xValueWindow;
	var xValueParent;
	
	// ｻﾌﾞｳｨﾝﾄﾞｳ側ﾁｪｯｸﾎﾞｯｸｽのValueを取得
	var xValueWindow = document.getElementById('chkSelect' + vChkId).value;
	
	// 対応する親画面のｾﾚｸﾄ項目を検索
	while (xSelTarget.options[xIdx] != undefined) {
		xValueParent = xSelTarget.options[xIdx].value;
		if (xValueParent.indexOf(xValueWindow) != -1) {
			// 対応する項目の場合、ﾁｪｯｸ状態に合わせて選択状態を変更
			xSelTarget.options[xIdx].selected = vChecked;
			// ﾙｰﾌﾟを抜ける
			break;
		}
		++xIdx;
	}
	
	// チェックオン時、親画面セレクトボックスの『全て』選択を解除
	if (vChecked == true) {
		xSelTarget.options[0].selected = false;
	}
}

// 『全選択』『選択解除』押下時処理
function afChangeCheckAll(vSelId, vChecked)
{
	var xIdx = 0;
	var xJdx = 0;
	var xSelTarget = parent.window.opener.document.getElementById(vSelId);
	var xValueWindow;
	var xValueParent;

	while (document.getElementById('chkSelect' + xIdx) != undefined) {
		
		// ｻﾌﾞｳｨﾝﾄﾞｳ側ﾁｪｯｸﾎﾞｯｸｽのﾁｪｯｸ状態を変更、Valueを取得
		document.getElementById('chkSelect' + xIdx).checked = vChecked;
		xValueWindow = document.getElementById('chkSelect' + xIdx).value;
		
		// 対応する親画面のｾﾚｸﾄ項目を検索
		xJdx = 0;
		while (xSelTarget.options[xJdx] != undefined) {
			xValueParent = xSelTarget.options[xJdx].value;
			if (xValueParent.indexOf(xValueWindow) != -1) {
				// 対応する項目の場合、選択状態を変更
				xSelTarget.options[xJdx].selected = vChecked;
				// ﾙｰﾌﾟを抜ける
				break;
			}
			++xJdx;
		}
		++xIdx;
	}
	
	// チェックオン時、親画面セレクトボックスの『全て』選択を解除
	if (vChecked == true) {
		xSelTarget.options[0].selected = false;
	}
}

-->
</SCRIPT>
</HEAD>

<%	
	'メイン処理実行
	Call asMain
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする by 鈴木
'*  更新履歴　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'************************************************************************
	
	'引継ぎ値取得
	apintSrcKbn      = CInt(Request("hidSrcKbn"))
	If Request("selDispNum") <> "" Then
		apintDispPerPage = CInt(Request("selDispNum"))
	Else
		apintDispPerPage = 10
	End If
	apintCurPage     = CInt(Request("hidCurPage"))
	apstrtProcid	 = Request("hidProcid")			'PGIDを取得
	
	'一覧データ取得
	If Not afGetListData Then
		'エラー
		Call asMessageHTML()
		Exit Sub
	End If
	
	'検索結果を元にページ表示設定
	apintMaxPage = Fix(apintListCnt / apintDispPerPage)
	If (apintListCnt Mod apintDispPerPage) <> 0 Then
		apintMaxPage = apintMaxPage + 1
	End If
	apblnFlgDispPrev = (apintCurPage <> 1)
	apblnFlgDispNext = (apintCurPage <> apintMaxPage)
	apintLoopStart   = (apintCurPage - 1) * apintDispPerPage
	apintLoopEnd     = (apintCurPage * apintDispPerPage) - 1
	If apintCurPage = apintMaxPage Then
		apintLoopEnd = apintListCnt - 1
	End If
	
	'一覧表示HTML作成
	Call asMakeHTML()
	
End Sub
%>

<%
Function afGetListData()
'************************************************************************
'*  関数名　　: Function afGetListData() 
'*  版数　　　: 001
'*  機能概要　: 投稿先一覧取得処理
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'*  更新履歴　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'************************************************************************
	Dim xSql
	Dim xintUserKbn
	
	afGetListData = False
	
	'ログイン者の企業区分を設定
	If CInt(Session("ComType")) = 4 Then
		xintUserKbn = 3
	Else
		xintUserKbn = CInt(Session("ComType"))
	End If
	
	'一覧取得SQL作成
	xSql = xSql & "SELECT M_取引先.ｺｰﾄﾞ"
	xSql = xSql & "     , M_取引先.名称"
	xSql = xSql & "  FROM (" &  afGetSqlToukouSelectList(apintSrcKbn, False, apstrtProcid) & ") AS M_取引先"
	'検索条件設定
	xSql = xSql & " WHERE M_取引先.企業CD Is Not Null"
	'企業CDFrom
	If Request("txtKigyoCdFrom") <> "" Then
		xSql = xSql & "   AND M_取引先.企業CD >= " & Request("txtKigyoCdFrom")
	End If
	'企業CDTo
	If Request("txtKigyoCdTo") <> "" Then
		xSql = xSql & "   AND M_取引先.企業CD <= " & Request("txtKigyoCdTo")
	End If
	'企業名称
	If Request("txtKigyoName") <> "" Then
		xSql = xSql & "   AND M_取引先.企業名称 Like '%" & Request("txtKigyoName") & "%'"
	End If
	'店舗CDFrom
	If Request("txtTenpoCdFrom") <> "" Then
		xSql = xSql & "   AND M_取引先.店舗CD >= " & Request("txtTenpoCdFrom")
		xSql = xSql & "   AND M_取引先.店舗CD <> 99999"
	End If
	'店舗CDTo
	If Request("txtTenpoCdTo") <> "" Then
		xSql = xSql & "   AND M_取引先.店舗CD <= " & Request("txtTenpoCdTo")
		xSql = xSql & "   AND M_取引先.店舗CD <> 99999"
	End If
	'店舗名称
	If Request("txtTenpoName") <> "" Then
		xSql = xSql & "   AND M_取引先.店舗名称 Like '%" & Request("txtTenpoName") & "%'"
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_取引先.ｿｰﾄ順1"
	xSql = xSql & "     , M_取引先.ｿｰﾄ順2"
	xSql = xSql & "     , M_取引先.企業CD"
	xSql = xSql & "     , M_取引先.店舗CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintListCnt, aparrListData, True)
		Case SQL_NG
			'エラー
			apintMsgCd = 99
			Call asOutputDBErrLogBBS(Err, "body.asp", "afGetListData", xSql, apstrtProcid)
			Exit Function
		Case SQL_DATA_NONE
			apintMsgCd = 98
			Exit Function
	End Select
	
	'正常終了
	afGetListData = True
End Function
%>


<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 一覧表示HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする  by 鈴木
'*  更新履歴　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'************************************************************************
	Dim xIdx
%>
<BODY onload="afReadToukousakiSelect('<%= Request("hidSelId")%>')">
<%If apintMaxPage > 1 Then%>
<TABLE width="280px" align="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<TR>
		<TD nowrap align="center" height="27px" valign="top">
			<INPUT type="button" value="前のデータ" onclick="afMovePage(<%= apintCurPage - 1%>);" <%If Not apblnFlgDispPrev Then Response.Write("disabled") End If%>>
		</TD>
		<TD nowrap align="center" height="27px" valign="top">
			<INPUT type="button" value="次のデータ" onclick="afMovePage(<%= apintCurPage + 1%>);" <%If Not apblnFlgDispNext Then Response.Write("disabled") End If%>>
		</TD>
	</TR>
</TABLE>
<%End If%>
<TABLE width="280px">
<TR>
	<TD align="left">&nbsp;&nbsp;&nbsp;
		<INPUT type="button" width="70px" name="btnChkAll"  value="全選択"   onclick="afChangeCheckAll('<%= Request("hidSelId")%>',true);">
		<INPUT type="button" width="70px" name="btnChkNone" value="選択解除" onclick="afChangeCheckAll('<%= Request("hidSelId")%>',false);">
	</TD>
</TR>
</TABLE>
<TABLE WIDTH="280px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>>
<TR ALIGN="center">
	<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_TITLE %> height=15px>
		<FONT color=white>
		件数：<STRONG><%= apintListCnt %></STRONG>件（
		<SELECT size="1" name="selPage" onchange="afMovePage(this.value);">
			<%For xIdx = 1 To apintMaxPage%>
			<OPTION value="<%= xIdx%>" <%If apintCurPage = xIdx Then Response.Write("selected") End If%>><%= xIdx%></OPTION>
			<%Next%>
		</SELECT>
		/<%= apintMaxPage %>ページ）
		</FONT>
	</TD>
</TR>
</TABLE>
<%'****** 一覧表示 *****%>
<TABLE WIDTH="280px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>>
<TR>
	<TD width=30px height=15px align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>>
		<FONT color=white>&nbsp;</FONT>
	</TD>
	<TD width=250px height=15px align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>>
		<FONT color=white>
			<%
			Select Case apintSrcKbn
				Case 2
					Response.Write("仕入先名称(営業所名称)")
				Case 3
					Response.Write("企業名称(店舗名称)")
				Case 6
					Response.Write("メーカー名称")
			End Select
			%>
		</FONT>
	</TD>
</TR>
<%For xIdx = apintLoopStart To apintLoopEnd%>
<TR bgcolor=<% = SUBWIN_TABLE_FIELD %>>
	<TD align="center">
		<INPUT name="chkSelect" id="chkSelect<%= (xIdx - apintLoopStart)%>" type="checkbox" value="<%= aparrListData(0,xIdx)%>" onclick="afChangeCheck('<%= Request("hidSelId")%>',<%= (xIdx - apintLoopStart)%>,this.checked)">
	</TD>
	<TD>
		<%= aparrListData(1,xIdx) %>&nbsp;
	</TD>
</TR>
<%Next%>
</TABLE>
<%'****** 再検索フォーム *****%>
<FORM action="body.asp" method="post" name="frmPage" target="fraBody">
	<INPUT type="hidden" name="hidSrcKbn"      value="<%= Request("hidSrcKbn")%>">
	<INPUT type="hidden" name="hidSelId"       value="<%= Request("hidSelId")%>">
	<INPUT type="hidden" name="hidCurPage"     value="1">
	<INPUT type="hidden" name="selDispNum"     value="<%= Request("selDispNum")%>">
	<INPUT type="hidden" name="txtKigyoCdFrom" value="<%= Request("txtKigyoCdFrom")%>">
	<INPUT type="hidden" name="txtKigyoCdTo"   value="<%= Request("txtKigyoCdTo")%>">
	<INPUT type="hidden" name="txtKigyoName"   value="<%= Request("txtKigyoName")%>">
	<INPUT type="hidden" name="txtTenpoCdFrom" value="<%= Request("txtTenpoCdFrom")%>">
	<INPUT type="hidden" name="txtTenpoCdTo"   value="<%= Request("txtTenpoCdTo")%>">
	<INPUT type="hidden" name="txtTenpoName"   value="<%= Request("txtTenpoName")%>">
	<INPUT type="hidden" name="hidProcid"      value="<%= apstrtProcid%>">
</FORM>
</BODY>
</HTML>
<%
End Sub
%>


<%
Sub asMessageHTML()
'************************************************************************
'*  関数名　　: asMessageHTML 
'*  版数　　　: 001
'*  機能概要　: メッセージ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/06/04 Ver 001 版数を001とする  by 田中
'************************************************************************
	Dim xstrMsg
	
	'メッセージ文字列設定
	Select Case apintMsgCd
		Case 98
			xstrMsg = "検索データはありませんでした"
		Case 99
			xstrMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select
	
	'HTML作成
%>
<BODY>
<CENTER>
<STRONG><FONT color="red"><%= xstrMsg%></FONT></STRONG>
</CENTER>
</BODY>
</HTML>
<%
End Sub
%>
