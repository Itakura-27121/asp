<!-- Rev 20.7.31 jyoken_A4_01_KaikeiTanni.asp -->
<%
'************************************************************************
'*  ファイル名  : jyoken_A4_01_KaikeiTanni.asp
'*  機能概要    : 
'*  備考        : 更新履歴コメント部追記（Rev 20.7.31）
'*  更新履歴    : Rev 20.7.31  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************

Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_KaikeiTanni

'会計単位情報保持配列
' 列0 : 会計単位
' 列1 : 会計単位名
Dim apintKaikeiTanniCnt
Dim aparrKaikeiTanniTbl()
'会計単位初期選択値
Dim apstrKaikeiTanniInit
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_KaikeiTanni()
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()	
	afInitialize_Jyoken_KaikeiTanni = False
	'会計単位情報取得
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [会計単位]"
	xSql = xSql & ",[会計単位名]"
	xSql = xSql & " FROM [UM_K会計単位マスタ] WITH(NOLOCK)"
	xSql = xSql & " WHERE [仕入先CD] = ?"
	Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)	'仕入先CD:Numeric(8, 0)
	If Session("KokubuGroupType") = P_CON_KOKUBU_GROUPTYPE_GROUPOUT Then
	'自会計分のみ
		xSql = xSql & " AND EXISTS"
		xSql = xSql & " (SELECT * FROM UM_Kユーザーマスタ WITH(NOLOCK)"
		xSql = xSql & "   WHERE UM_Kユーザーマスタ.仕入先CD = UM_K会計単位マスタ.仕入先CD"
		xSql = xSql & "     AND UM_Kユーザーマスタ.会計単位 = UM_K会計単位マスタ.会計単位"
		xSql = xSql & "     AND UM_Kユーザーマスタ.ユーザーID = ?"
		xSql = xSql & " )"
		Call xParameterList.AddVarchar(Session("SSOLogonID"), 7)	'ユーザーID:Varchar(7)
	Else
		xSql = xSql & " AND ISNULL(予備エリア１,'') <> '" & P_CON_KOKUBU_GROUPTYPE_GROUPOUT & "'"
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       会計単位"
	
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintKaikeiTanniCnt, aparrKaikeiTanniTbl, "afInitialize_Jyoken_KaikeiTanni(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
			afInitialize_Jyoken_KaikeiTanni = True
			Set xParameterList = Nothing
			Exit Function
	End Select
	'初期選択を取得
	xParameterList.Clear
	xSql = ""
	xSql = xSql & "SELECT 会計単位"
	xSql = xSql & "  FROM UM_Kユーザーマスタ WITH(NOLOCK)"
	xSql = xSql & " WHERE 仕入先CD = ?"
	xSql = xSql & "   AND ユーザーID = ?"
	Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)	'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(Session("SSOLogonID"), 7)	'ユーザーID:Varchar(7)
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afInitialize_Jyoken_KaikeiTanni(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
			If apintKaikeiTanniCnt > 0 Then
				apstrKaikeiTanniInit = aparrKaikeiTanniTbl(0, 0)
			End If
		Case SQL_SUCCESS
			apstrKaikeiTanniInit = xTempTbl(0, 0)
	End Select
	Set xParameterList = Nothing
	'初期値をセット
	xstrInitJyoken_KaikeiTanni = apstrKaikeiTanniInit
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_KaikeiTanni = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KAIKEITANNI, 0)
	End If
	'正常終了
	afInitialize_Jyoken_KaikeiTanni = True
	
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_KaikeiTanni()
	Dim xIdx
%>
<select name="selKaikeiTanni" id="selKaikeiTanni" style="width:200px;">
	<%
	If apintKaikeiTanniCnt > 0 Then
		For xIdx = 0 To UBound(aparrKaikeiTanniTbl, 2)
			%>
			<option value="<%= aparrKaikeiTanniTbl(0, xIdx)%>" <%= cfCompareToSelected(aparrKaikeiTanniTbl(0, xIdx), apstrKaikeiTanniInit)%>><%= aparrKaikeiTanniTbl(0, xIdx)%>:<%= aparrKaikeiTanniTbl(1, xIdx)%></option>
			<%
		Next
	End If
	%>
</select>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_KaikeiTanni()
%>
<script type="text/javascript">
<!--

$(function(){
	// セレクト変更時処理
	$("#selKaikeiTanni").change(function(){
		afLoadYosanGroupSelect($("#selKaikeiTanni").val());
		afLoadYosanKanriSelect($("#selKaikeiTanni").val());
	})
	// キーアップ時処理
	$("#selKaikeiTanni").keyup(function(e){
		switch (e.keyCode) {
			case 38: // 『↑』押下時
			case 40: // 『↓』押下時
				$(this).trigger("click");
				break;
		}
	});
})

// 初期表示処理
function asInitDispJyoken_KaikeiTanni() {
	$("#selKaikeiTanni").val("<%= xstrInitJyoken_KaikeiTanni%>");
	// 連動セレクトボックスを生成
	afLoadYosanGroupSelect('<%= xstrInitJyoken_KaikeiTanni%>');
	afLoadYosanKanriSelect('<%= xstrInitJyoken_KaikeiTanni%>');
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_KaikeiTanni() {
	if ($("#selKaikeiTanni").length != 0) {
		$("#hidKaikeiTanni").val( $("#selKaikeiTanni").val() );
		//apInputJyokenCount += (($("#hidKaikeiTanni").val()=="") ? 0 : 1); ←会計単位は検索条件にカウントしない
	}
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_KaikeiTanni()
%>
, hidKaikeiTanni : $("#hidKaikeiTanni").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_KaikeiTanni()
	Dim xhidValue
	xhidValue = Trim(CStr(Request("hidKaikeiTanni")))
	If xhidValue = "" Then
		xhidValue = apstrKaikeiTanniInit
	End If
%>
<input type="hidden" id="hidKaikeiTanni" name="hidKaikeiTanni" value="<%= xhidValue%>">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_KaikeiTanni()
	'表示しない
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_KaikeiTanniに差し替え)
Function afCreateSQL_Where_KaikeiTanni(xSessionId, xWorkDateTime, xWorkIndex)
	afCreateSQL_Where_KaikeiTanni = ""
End Function

Sub asCreateSQL_Where_KaikeiTanni(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
End Sub
%>
