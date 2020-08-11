<!-- Rev 20.7.31 jyoken_A5_06_AlcoholDosu.asp -->
<%
'************************************************************************
'*  ファイル名  : jyoken_A5_06_AlcoholDosu.asp
'*  機能概要    : 
'*  備考        : 更新履歴コメント部追記（Rev 20.7.31）
'*  更新履歴    : Rev 20.7.31  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************

Response.Charset = "Shift_JIS"

'アルコール度数情報保持配列
' 列0 : アルコール度数(From値)
' 列1 : アルコール度数(To値)
Dim xstrInitJyoken_AlcoholDosuFrom
Dim xstrInitJyoken_AlcoholDosuTo
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_AlcoholDosu()
	Dim xSql
	Dim xParameterList
	afInitialize_Jyoken_AlcoholDosu = False
	'初期値をセット
	xstrInitJyoken_AlcoholDosuFrom = ""
	xstrInitJyoken_AlcoholDosuTo   = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_AlcoholDosuFrom  = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALCOHOL_DOSU_FROM, 0)
		xstrInitJyoken_AlcoholDosuTo    = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALCOHOL_DOSU_TO, 0)
	End If
	'正常終了
	afInitialize_Jyoken_AlcoholDosu = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_AlcoholDosu()

%>
<span style="width:100px;">
<input type="text"  name="txtAlcoholDosuFrom"  id="txtAlcoholDosuFrom"    value="" maxlength="5" style="width:110px;">
</span>
<span class="vertical_align_top">
&nbsp;～&nbsp;
<input type="text"   name="txtAlcoholDosuTo"    id="txtAlcoholDosuTo"      value="" maxlength="5" style="width:110px;">
</span>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_AlcoholDosu()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_AlcoholDosu() {
    $("#txtAlcoholDosuFrom").val("<%= xstrInitJyoken_AlcoholDosuFrom%>");
    $("#txtAlcoholDosuTo").val("<%= xstrInitJyoken_AlcoholDosuTo%>");
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_AlcoholDosu() {
    // アルコール度数From、Toの数値チェック
    if (csFuncIsNumeric($("#txtAlcoholDosuFrom")[0]) == false) { return false; }
    if (csFuncIsNumeric($("#txtAlcoholDosuTo")[0]) == false) { return false; }
    // アルコール度数From、Toの大小チェック	
    if (afFuncNumcompare($("#txtAlcoholDosuFrom")[0],$("#txtAlcoholDosuTo")[0]) == false){return false; }
    // アルコール度数From、Toの桁数チェック	
    if (csFuncIsNumeric2($("#txtAlcoholDosuFrom")[0], 3 , 1) == false) { return false; }
    if (csFuncIsNumeric2($("#txtAlcoholDosuTo")[0], 3 , 1) == false) { return false; }
    // 値セット処理
    $("#hidAlcoholDosuFrom").val( $("#txtAlcoholDosuFrom").val() );
    $("#hidAlcoholDosuTo").val( $("#txtAlcoholDosuTo").val() );
    apInputJyokenCount += ((($("#hidAlcoholDosuFrom").val()=="") && (($("#hidAlcoholDosuTo").val()==""))) ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_AlcoholDosu()
%>
, hidAlcoholDosuFrom : $("#hidAlcoholDosuFrom").val()
, hidAlcoholDosuTo : $("#hidAlcoholDosuTo").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_AlcoholDosu()
%>
<input type="hidden" id="hidAlcoholDosuFrom"  name="hidAlcoholDosuFrom"  value="">
<input type="hidden" id="hidAlcoholDosuTo"    name="hidAlcoholDosuTo"    value="">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_AlcoholDosu()
	Dim xIdx
	Dim xStr
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
			If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALCOHOL_DOSU_FROM, xIdx) <> "") Or (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALCOHOL_DOSU_TO, xIdx) <> "") Then
				xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALCOHOL_DOSU_FROM, xIdx) & " ～ " & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALCOHOL_DOSU_TO, xIdx)
		    End If 
		Call asCreateHtml_JyokenDisplay_Common("アルコール度数", xStr)
	Next
End Sub
%>

<%
'SQLの条件文を作成する)

Sub asCreateSQL_Where_AlcoholDosu(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xSql
	
    If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALCOHOL_DOSU_FROM , vintWorkIndex)) <> "" or (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALCOHOL_DOSU_TO , vintWorkIndex) <> "") Then
	    xSql = ""
	    xSql = xSql & " AND EXISTS "
	    xSql = xSql & "( "
	    xSql = xSql & "   SELECT 'x' "
	    xSql = xSql & "     FROM [UM_K商品マスタ基本属性部] WITH(NOLOCK) "     
	    xSql = xSql & "     FULL OUTER JOIN [M_DFS商品情報_酒類_調理_価格]WITH(NOLOCK) "
	    xSql = xSql & "       ON [UM_K商品マスタ基本属性部].[JIコード] = [M_DFS商品情報_酒類_調理_価格].[JIコード] "
	    xSql = xSql & "    WHERE [UM_K商品マスタ基本属性部].[仕入先CD] = " & Session("wk_ComCd")
	    xSql = xSql & "      AND [UM_K商品マスタ基本属性部].[グループコードD] = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GROUP_CD, vintWorkIndex) & "'"
        xSql = xSql & "      AND ISNULL([UM_K商品マスタ基本属性部].[JIコード], [M_DFS商品情報_酒類_調理_価格].[JIコード]) = [TBL_検索対象].[JIコード] "
        If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALCOHOL_DOSU_FROM, vintWorkIndex) <> "" Then
        'From指定時のみ
	        xSql = xSql & " AND ISNULL([UM_K商品マスタ基本属性部].[アルコール度数]"
	        xSql = xSql & " ,[M_DFS商品情報_酒類_調理_価格].[アルコール分]) >= ? "
	    Call rSqlControlInfo.AddCommonMoney(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALCOHOL_DOSU_FROM , vintWorkIndex)) 'アルコールFrom:Money
        End If
        If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALCOHOL_DOSU_TO, vintWorkIndex) <> "" Then
        'To指定時のみ
	        xSql = xSql & " AND ISNULL([UM_K商品マスタ基本属性部].[アルコール度数]"
	        xSql = xSql & " ,[M_DFS商品情報_酒類_調理_価格].[アルコール分]) <= ? "
	    Call rSqlControlInfo.AddCommonMoney(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_ALCOHOL_DOSU_TO , vintWorkIndex))	 'アルコールTo:Money
	    End If
	    xSql = xSql & ") "
	    Call rSqlControlInfo.AddCommonSql(xSql)
    End If

End Sub
%>
