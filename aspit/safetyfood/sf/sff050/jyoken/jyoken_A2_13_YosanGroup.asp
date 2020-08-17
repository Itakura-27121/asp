<!-- Rev 20.7.31 jyoken_A2_13_YosanGroup.asp -->
<%
'************************************************************************
'*  ファイル名  : jyoken_A2_13_YosanGroup.asp
'*  機能概要    : 
'*  備考        : 更新履歴コメント部追記（Rev 20.7.31）
'*  更新履歴    : Rev 20.7.31  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************

Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_YosanGroup

%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_YosanGroup(xIndex)
	afInitialize_Jyoken_YosanGroup = False
	'初期値をセット
	xstrInitJyoken_YosanGroup  = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_YosanGroup = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOSAN_GROUP, 0)
	Else
		If xIndex = 1 Then
			If Request("flgYosanSelect")="1" Then
				xstrInitJyoken_YosanGroup  = "0,1,2,3"
			End If
		End If
	End If
	'正常終了
	afInitialize_Jyoken_YosanGroup = True
End Function
%>

<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_YosanGroup()
%>
<select size="4" name="selYosanGroup" id="selYosanGroup" class="MultipleSelectBox" multiple>
</select>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_YosanGroup()
	Dim xIdx
%>
<script type="text/javascript">
<!--
// 予算グループセレクトの再読込み処理（会計単位変更時）
var xJyoken_YosanGroup_InitFlag = true;
function afLoadYosanGroupSelect(xKaikeiTanni) {
	// 現在の表示をクリア
	$("#selYosanGroup").html("");
	$("#selYosanGroup").attr("disabled", "disabled");
	// Ajax処理実施
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#selYosanGroup").load
		(  "../sff050/ajax_reload_select_yosan_group.asp"
		 , {  hidKaikeiTanni : xKaikeiTanni
           }
         , function(text, status) {afLoadYosanGroupSelect_CallBack(text, status);}
        );
}
// 予算グループセレクトの再読込み(コールバック)
function afLoadYosanGroupSelect_CallBack(text, status) {
	if (status == "success") {
		$("#selYosanGroup").removeAttr("disabled");
		//初期選択処理（初回のみ）
		if (xJyoken_YosanGroup_InitFlag === true) {
			<%
			If xstrInitJyoken_YosanGroup <> "" Then
				Dim xArrayYosanGroup
				xArrayYosanGroup = Split(xstrInitJyoken_YosanGroup, ",")
				For xIdx = UBound(xArrayYosanGroup) To 0 Step -1
			%>
			$("#selYosanGroup option[value=\"<%= xArrayYosanGroup(xIdx)%>\"]").attr("selected", true);
			<%
				Next
			End If
			%>
			xJyoken_YosanGroup_InitFlag = false;
		}
	}
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_YosanGroup() {
	if ($("#selYosanGroup").length != 0) {
		$("#hidYosanGroup").val( $("#selYosanGroup").val() );
		apInputJyokenCount += (($("#hidYosanGroup").val()=="") ? 0 : 1);
	}
}

-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_YosanGroup()
%>
, hidYosanGroup : $("#hidYosanGroup").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_YosanGroup()
%>
<input type="hidden" id="hidYosanGroup" name="hidYosanGroup" value="">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_YosanGroup()
	Dim xIdx
	Dim xIdx2
	Dim xarrTemp
	Dim xSql
	Dim xParameterList
	Dim xTempTbl()
	Dim xTempCnt
	Dim xStr
	If Not cfConnectDatabaseSecond Then
		Call csOutputLogTxt(err.number, "asCreateHtml_JyokenDisplay_YosanGroup(include.asp):cfConnectDatabaseSecond:" & err.Description, "Error", SESSION("PROCID"))
		Exit Sub
	End If
	Set xParameterList = New ParameterList
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOSAN_GROUP, xIdx) <> "" Then
			xParameterList.Clear
			xarrTemp = Split(Replace(CStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOSAN_GROUP, xIdx)), " ", ""), ",")
			xSql = ""
			xSql = xSql & "SELECT UM_K予算グループマスタ.予算グループ名"
			xSql = xSql & "  FROM UM_K予算グループマスタ WITH(NOLOCK)"
			xSql = xSql & " WHERE 仕入先CD = ?"
			xSql = xSql & "   AND グループコード = ?"
			Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)	'仕入先CD:Numeric(8, 0)
			Call xParameterList.AddVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GROUP_CD, xIdx), 3)	'グループコード:Varchar(3)
			xSql = xSql & "   AND 予算グループコード IN ("
			For xIdx2 = 0 To UBound(xarrTemp)
				If xIdx2 <> 0 Then
					xSql = xSql & ", "
				End If
				xSql = xSql & "?"
				Call xParameterList.AddVarchar(xarrTemp(xIdx2), 2)		'予算グループコード:Varchar(2)
			Next
			xSql = xSql & ")"
			'SQL実行
			Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asCreateHtml_JyokenDisplay_YosanGroup(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
			Case SQL_NG
				Set xParameterList = Nothing
				Call cfCloseDatabase
				Exit Sub
			Case SQL_DATA_NONE
				Set xParameterList = Nothing
				Call cfCloseDatabase
				Exit Sub
			Case SQL_SUCCESS
					xStr = ""
					For xIdx2 = 0 To UBound(xTempTbl, 2)
						If xIdx2 <> 0 Then
							xStr = xStr & ", "
						End If
						xStr = xStr & xTempTbl(0, xIdx2)
					Next
				Call asCreateHtml_JyokenDisplay_Common("予算グループ", xStr)
			End Select
		End If
	Next
	Set xParameterList = Nothing
	Call cfCloseDatabase
End Sub
%>


<%
'SQLの条件文を作成する
Sub asCreateSQL_Where_YosanGroup(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xIdx
	Dim xarrTemp
	Dim xSql
	xSql = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOSAN_GROUP, vintWorkIndex) <> "" Then
		xarrTemp = Split(Replace(CStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOSAN_GROUP, vintWorkIndex)), " ", ""), ",")
		xSql = ""
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT *"
		xSql = xSql & "   FROM UM_K予算マスタ WITH(NOLOCK)"
		xSql = xSql & "  INNER"
		xSql = xSql & "   JOIN UM_K統計マスタ WITH(NOLOCK)"
		xSql = xSql & "     ON UM_K統計マスタ.仕入先CD = UM_K予算マスタ.仕入先CD"
		xSql = xSql & "    AND UM_K統計マスタ.グループコード = UM_K予算マスタ.グループコード"
		xSql = xSql & "    AND UM_K統計マスタ.予算コード = UM_K予算マスタ.予算コード"
		xSql = xSql & "  WHERE UM_K予算マスタ.仕入先CD = ?"
		xSql = xSql & "    AND UM_K予算マスタ.グループコード = ?"
		Call rSqlControlInfo.AddCommonNumeric(Session("wk_ComCD"), 8, 0)	'仕入先CD:Numeric(8, 0)
		Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GROUP_CD, vintWorkIndex), 3)	'グループコード:Varchar(3)
		xSql = xSql & "    AND UM_K予算マスタ.予算グループコード IN ("
		For xIdx = 0 To UBound(xarrTemp)
			If xIdx <> 0 Then
				xSql = xSql & ", "
			End If
			xSql = xSql & "?"
			Call rSqlControlInfo.AddCommonVarchar(xarrTemp(xIdx), 2)		'予算グループコード:Varchar(2)
		Next
		xSql = xSql & "        )"
		xSql = xSql & "    AND UM_K統計マスタ.統計コード = TBL_検索対象.統計コード"
		xSql = xSql & ")"
		Call rSqlControlInfo.AddCommonSql(xSql)
	End If
	
End Sub
%>
