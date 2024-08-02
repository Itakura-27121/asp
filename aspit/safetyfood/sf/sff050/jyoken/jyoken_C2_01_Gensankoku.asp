<!-- Rev 24.7.31 jyoken_C2_01_Gensankoku.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xintInitJyoken_GensankokuCnt
Dim xarrInitJyoken_GensankokuTbl()
Dim xintInitJyoken_GensankokuKubun
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_Gensankoku()
	Dim xIdx
	Dim xarrTemp
	Dim xSql
	Dim xParameterList
	afInitialize_Jyoken_Gensankoku = False
	'初期値をセット
	xintInitJyoken_GensankokuCnt = 0
	xintInitJyoken_GensankokuKubun = P_CON_SEARCH_KUBUN_TEXT_OR
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		If Trim(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENSANKOKU, 0)) <> "" Then
			xintInitJyoken_GensankokuKubun = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SPSPEC_KUBUN, 0))
			'リストを取得
			Set xParameterList = New ParameterList
			xarrTemp = Split(Replace(CStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENSANKOKU, 0)), " ", ""), ",")
			xSql = ""
			xSql = xSql & "SELECT"
			xSql = xSql & " 原産国コード"
			xSql = xSql & ",原産国"
			xSql = xSql & " FROM MNT_DFS原産国 WITH(NOLOCK)"
			xSql = xSql & " WHERE 原産国コード IN ("
			For xIdx = 0 To UBound(xarrTemp)
				If xIdx <> 0 Then
					xSql = xSql & ", "
				End If
				xSql = xSql & "?"
				Call xParameterList.AddVarchar(xarrTemp(xIdx), 3)		'原産国コード:Varchar(3)
			Next
			xSql = xSql & ")"
			xSql = xSql & " ORDER BY 原産国コード"
			'SQL実行
			Select Case cfMkArraySearchData_Param(xSql, xParameterList, xintInitJyoken_GensankokuCnt, xarrInitJyoken_GensankokuTbl, _
				"afInitialize_Jyoken_Gensankoku(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
				Case SQL_NG
					agintDefault_ErrCd = 99
					Set xParameterList = Nothing
					Exit Function
			End Select
		End If
	End If
	Set xParameterList = Nothing
	'正常終了
	afInitialize_Jyoken_Gensankoku = True
End Function
%>

<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_Gensankoku()
%>
<table>
<tr>
	<td>
		<select size="4" name="selGensankoku" id="selGensankoku" class="MultipleSelectBox" multiple>
		</select>
	</td>
	<td>
		<input type="radio" name="rdoGensankoku" id="rdoGensankoku_<%= P_CON_SEARCH_KUBUN_TEXT_OR%>"   value="<%= P_CON_SEARCH_KUBUN_TEXT_OR%>" checked><label for="rdoGensankoku_<%= P_CON_SEARCH_KUBUN_TEXT_OR%>">OR</label>
		<input type="radio" name="rdoGensankoku" id="rdoGensankoku_<%= P_CON_SEARCH_KUBUN_TEXT_NONE%>" value="<%= P_CON_SEARCH_KUBUN_TEXT_NONE%>"      ><label for="rdoGensankoku_<%= P_CON_SEARCH_KUBUN_TEXT_NONE%>">含まない</label>
		<br>
		<img src="<%= G_CON_IMG_BTN_SUB_CLEAR%>" name="imgClearGensanList" alt="クリア" class="img_button">
	</td>
</tr>
</table>
<%
End Sub
%>

<%
'条件入力用のHTMLを生成する(ヘッダ部)
Sub asCreateHtml_JyokenInput_Gensankoku_Header()
%>
<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" name="imgPopupGensanSearch" alt="検索" class="img_button MultipleSelectSearchButton">
<%
End Sub
%>


<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_Gensankoku()
	Dim xIdx
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_Gensankoku() {
	$("#rdoGensankoku_<%= xintInitJyoken_GensankokuKubun%>").attr("checked", true);
	<%
	If xintInitJyoken_GensankokuCnt > 0 Then
		For xIdx = 0 To UBound(xarrInitJyoken_GensankokuTbl, 2)
	%>
	$("#selGensankoku").append("<option value='<%= xarrInitJyoken_GensankokuTbl(0, xIdx)%>'><%= xarrInitJyoken_GensankokuTbl(1, xIdx)%></option>");
	<%
		Next
	End If
	%>
}
// 原産国の検索レイヤー関連処理
$(function(){
	// 検索レイヤー表示処理
	$("*[name=imgPopupGensanSearch]").click(function(){
		$("#idGensanSearchArea_MeisaiWrapper").html("");
		$("*[name=imgClearGensanSearchJyoken]").trigger("click");
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
		afDisplayLayer("idGensanSearchLayer");
		<%Else%>
		cfOpenPopup("idGensanSearchLayer", $(this).position().top-100, 200);
		<%End If%>
	})
	// セレクトボックス項目削除処理
	$("*[name=imgClearGensanList]").click(function(){
		$("#selGensankoku option:selected").each(function(index, ele) {
			ele.selected = false;
			ele.remove();
		});
	})
	// ブロックのクリアボタン押下時処理
	$("*[name=imgClear_C]").click(function(){
		$("#selGensankoku").children("option").remove();
	})
	// 検索処理実行
	$("*[name=imgSearchGensan]").click(function(){
		if(cfGensankokuSearchInputCheck() == true) {
			cfExecuteGensankokuSearch(0, 0);
		}
	})
	// 検索条件入力フォームクリア
	$("*[name=imgClearGensanSearchJyoken]").click(function(){
		document.frmGensanListSearch.reset();
	})
})
// 入力チェック、値セット処理
function afCheckAndSetJyoken_Gensankoku() {
	var xValue = "";
	$("#selGensankoku").children("option").each(function(){
		if (xValue != "") { xValue += "," }
		xValue += ("" + $(this).val() + "");
	});
	$("#hidGensankoku").val( xValue );
	$("#hidGensankokuKubun").val( $("input[name=rdoGensankoku]:checked").val() );
	apInputJyokenCount += (($("#hidGensankoku").val()=="") ? 0 : 1);
}

// 原産国検索処理前チェック
function cfGensankokuSearchInputCheck() {
	<%'禁則文字チェック(From・To・名称)%>
	cfValidateSQL_ById("txtGensankokuSearch_CodeFrom");
	cfValidateSQL_ById("txtGensankokuSearch_CodeTo");
	cfValidateSQL_ById("txtGensankokuSearch_Name");
	<%'全角文字から半角文字へ変換(From・To)%>
	cfConvertToHankaku_ById("txtGensankokuSearch_CodeFrom");
	cfConvertToHankaku_ById("txtGensankokuSearch_CodeTo");
	<%'半角文字数チェック(From・To)%>
	if (!cfValidateHankakuLength_ById("txtGensankokuSearch_CodeFrom", 3)) {
		return false;
	}
	if (!cfValidateHankakuLength_ById("txtGensankokuSearch_CodeTo", 3)) {
		return false;
	}
	<%'大小比較チェック%>
	if (!cfValidateNumCompare_ById("txtGensankokuSearch_CodeFrom", "txtGensankokuSearch_CodeTo")) {
		return false;
	}
	// 正常終了
	return true;
}

// 原産国検索処理
function cfExecuteGensankokuSearch(xHoukou, xStartNum) {
	// コマンドボタンを使用不可にする
	$("#idGensanSearchLayer image").attr("disabled", "disabled");
	// 現在セレクボックスに存在するvalue値のCSVを作成する
	var xOptionValCsv = "";
	$("#selGensankoku").children("option").each(function(){
		xOptionValCsv += ("," + $(this).val());
	});
	xOptionValCsv += ",";
	// Ajax処理実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idGensanSearchArea_MeisaiWrapper").load
		(  "../sff050/ajax_gensankoku_search.asp"
		 , {  hidCodeFrom      : $("#txtGensankokuSearch_CodeFrom").val()
		    , hidCodeTo        : $("#txtGensankokuSearch_CodeTo").val()
		    , hidName          : afAjaxSearch_EscapeSJIS($("#txtGensankokuSearch_Name").val())
		    , hidOrder         : $("input[name=rdoGensankokuSearch_Order]:checked").val()
		    , hidDispMaxCnt    : $("#selGensankokuSearch_DispNum").val()
		    , hidKensakuHoukou : xHoukou
		    , hidStartNum      : xStartNum
		    , hidOptionValCsv  : xOptionValCsv
		   }
         , function(text, status) {cfExecuteGensankokuSearch_CallBack(text, status);}
        );
}
// 原産国検索処理(コールバック)
function cfExecuteGensankokuSearch_CallBack(text, status) {
	if (status == "success") {
		$("#idGensanSearchLayer image").removeAttr("disabled");
		//画面ｻｲｽﾞを設定
		csSetPopupSize();
	}
}

// 原産国セレクトボックスに行を追加
function afCheckGensankoku(xValue, xText, xChecked) {
	if (xChecked) {
		// 指定されたvalue値のoptionが存在しない場合のみoptionを追加
		if ($("#selGensankoku").children("[value=" + xValue + "]").length == 0) {
			$("#selGensankoku").append("<option value='" + xValue + "'>" + xText + "</option>");
		}
	} else {
		$("#selGensankoku").children("[value=" + xValue + "]").remove();
	}
}

-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_Gensankoku()
%>
, hidGensankoku : $("#hidGensankoku").val()
, hidGensankokuKubun : $("#hidGensankokuKubun").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_Gensankoku()
%>
<input type="hidden" id="hidGensankoku"      name="hidGensankoku"      value="">
<input type="hidden" id="hidGensankokuKubun" name="hidGensankokuKubun" value="<%= P_CON_SEARCH_KUBUN_TEXT_OR%>">
<%
End Sub
%>


<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_Gensankoku()
	Dim xIdx
	Dim xIdx2
	Dim xarrTemp
	Dim xSql
	Dim xParameterList
	Dim xTempTbl()
	Dim xTempCnt
	Dim xStr
	If Not cfConnectDatabaseSecond Then
		Call csOutputLogTxt(err.number, "asCreateHtml_JyokenDisplay_Gensankoku(include.asp):cfConnectDatabaseSecond:" & err.Description, "Error", SESSION("PROCID"))
		Exit Sub
	End If
	Set xParameterList = New ParameterList
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENSANKOKU, xIdx) <> "" Then
			'選択原産国名を取得
			xParameterList.Clear
			xarrTemp = Split(Replace(CStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENSANKOKU, xIdx)), " ", ""), ",")
			xSql = ""
			xSql = xSql & "SELECT 原産国"
			xSql = xSql & "  FROM MNT_DFS原産国 WITH(NOLOCK)"
			xSql = xSql & " WHERE 原産国コード IN ("
			For xIdx2 = 0 To UBound(xarrTemp)
				If xIdx2 <> 0 Then
					xSql = xSql & ", "
				End If
				xSql = xSql & "?"
				Call xParameterList.AddVarchar(xarrTemp(xIdx2), 3)		'原産国コード:Varchar(3)
			Next
			xSql = xSql & ")"
			xSql = xSql & " ORDER BY 原産国コード"
			'SQL実行
			Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asCreateHtml_JyokenDisplay_Gensankoku(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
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
			End Select
			'選択区分を表示
			Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENSANKOKU_KUBUN, xIdx))
				Case P_CON_SEARCH_KUBUN_TEXT_OR   : xStr = xStr & " (OR)"
				Case P_CON_SEARCH_KUBUN_TEXT_NONE : xStr = xStr & " (含まない)"
			End Select
			'HTML出力
			Call asCreateHtml_JyokenDisplay_Common("原産国", xStr)
		End If
	Next
	Set xParameterList = Nothing
	Call cfCloseDatabase
End Sub
%>



<%
'検索レイヤーのHTMLを生成する
Sub asCreateHtml_GensanSearchLayer()
%>
<div id="idGensanSearchLayer" class="PopupWrapper" style="width:500px;">
	
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;">原産国選択</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button PopupCloser" alt="閉じる" style="float:right;">
		<div style="clear:both;">
		</div>
	</div>
	
	<div style="width:100%; height:100%; text-align:left;">
		<form name="frmGensanListSearch">
			<table class="GensanSearchArea_SearchTable" style="width:100%;">
			<colgroup>
				<col width="18%">
				<col width="20%">
				<col width="16%">
				<col width="*">
			</colgroup>
			<tr>
				<td colspan="4" class="common_search_cell_header">原産国検索</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					表示件数
				</td>
				<td class="common_search_cell_field">
					<select size="1" id="selGensankokuSearch_DispNum" name="selGensankokuSearch_DispNum" class="selNum2">
						<option value="5">5</option>
						<option value="10" selected>10</option>
						<option value="15">15</option>
						<option value="20">20</option>
						<option value="25">25</option>
					</select>件
				</td>
				<td class="common_search_cell_header">
					表示順
				</td>
				<td class="common_search_cell_field">
					<input type="radio" name="rdoGensankokuSearch_Order" id="rdoGensankokuSearch_Order_1" value="1"  checked><label for="rdoGensankokuSearch_Order_1">原産国コード</label>
					<input type="radio" name="rdoGensankokuSearch_Order" id="rdoGensankokuSearch_Order_2" value="2"         ><label for="rdoGensankokuSearch_Order_2">原産国名</label>
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					コード
				</td>
				<td class="common_search_cell_field" colspan="3">
					<input type="text" id="txtGensankokuSearch_CodeFrom" name="txtGensankokuSearch_CodeFrom" maxlength="3" class="txtNum4">
					～
					<input type="text" id="txtGensankokuSearch_CodeTo" name="txtGensankokuSearch_CodeTo" maxlength="3" class="txtNum4">
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					名称
				</td>
				<td class="common_search_cell_field" colspan="3">
					＊<input type="text" id="txtGensankokuSearch_Name" name="txtGensankokuSearch_Name" style="width:50%;">＊
				</td>
			</tr>
			</table>
		</form>
	</div>
		
	<%'明細部%>
	<div id="idGensanSearchArea_MeisaiWrapper" style="width:100%; margin-top:10px;">
	</div>

	<%'コマンドボタン部%>
	<div id="idGensanSearchArea_CommandWrapper" style="width:100%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>"  name="imgClearGensanSearchJyoken" style="margin-top:5px;" class="img_button" alt="クリア">
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" name="imgSearchGensan" style="margin-top:5px;" class="img_button" alt="検索">
			</td>
		</tr>
		</table>
	</div>
	
</div>
<%
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_Gensankokuに差し替え)
Function afCreateSQL_Where_Gensankoku(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_Gensankoku = ""
	
	xSql = ""
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENSANKOKU, xWorkIndex) <> "" Then
		Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENSANKOKU_KUBUN, xWorkIndex))
			Case P_CON_SEARCH_KUBUN_TEXT_OR
				xSql = " AND TBL_検索対象.原産国コード IN (" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENSANKOKU, xWorkIndex) & ")"
			Case P_CON_SEARCH_KUBUN_TEXT_NONE
				xSql = " AND TBL_検索対象.原産国コード NOT IN (" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENSANKOKU, xWorkIndex) & ")"
		End Select
	End If
	
	afCreateSQL_Where_Gensankoku = xSql
End Function

Sub asCreateSQL_Where_Gensankoku(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xIdx
	Dim xSql
	Dim xarrTemp
	xSql = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENSANKOKU, vintWorkIndex) <> "" Then
		Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENSANKOKU_KUBUN, vintWorkIndex))
			Case P_CON_SEARCH_KUBUN_TEXT_OR
				xSql = xSql & " AND TBL_検索対象.原産国コード IN "
			Case P_CON_SEARCH_KUBUN_TEXT_NONE
				xSql = xSql & " AND TBL_検索対象.原産国コード NOT IN "
		End Select
		xarrTemp = Split(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENSANKOKU, vintWorkIndex), ",")
		xSql = xSql & "("
		For xIdx = 0 To UBound(xarrTemp)
			If xIdx <> 0 Then
				xSql = xSql & ", "
			End If
			xSql = xSql & "?"
			Call rSqlControlInfo.AddCommonVarchar(xarrTemp(xIdx), 3)		'原産国コード:Varchar(3)
		Next
		xSql = xSql & ")"
		Call rSqlControlInfo.AddCommonSql(xSql)
	End If
	
End Sub
%>
