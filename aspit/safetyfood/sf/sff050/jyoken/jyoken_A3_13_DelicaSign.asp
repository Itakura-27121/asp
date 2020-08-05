<!-- Rev 20.7.31 jyoken_A3_13_DelicaSign.asp -->
<%
'************************************************************************
'*  ファイル名  : jyoken_A3_13_DelicaSign.asp
'*  機能概要    : 
'*  備考        : 更新履歴コメント部追記（Rev 20.7.31）
'*  更新履歴    : Rev 20.7.31  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************

Response.Charset = "Shift_JIS"

Dim xintInitJyoken_DelicaSign
Dim xintInitJyoken_DelicaSignFlag
    
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_DelicaSign()
	afInitialize_Jyoken_DelicaSign = False
	'初期値をセット
	xintInitJyoken_DelicaSign = ""
    xintInitJyoken_DelicaSignFlag = 0
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xintInitJyoken_DelicaSign = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_DELICA_SIGN, 0)
        xintInitJyoken_DelicaSignFlag = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_DELICA_SIGN_FLAG, 0))
	End If
	'正常終了
	afInitialize_Jyoken_DelicaSign = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_DelicaSign()
%>
<input type="text" MAXLENGTH="1" class ="txtNum2 txt_left" name="txtDelicaSign" id="txtDelicaSign" value ="">
<input type="checkbox" name="chkDelicaSignFlag" id="chkDelicaSignFlag" value="1"><label for="chkDelicaSignFlag">含まない</label>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_DelicaSign()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_DelicaSign() {
    $("#txtDelicaSign").val("<%= xintInitJyoken_DelicaSign%>");
    $("#chkDelicaSignFlag").attr("checked", <%If xintInitJyoken_DelicaSignFlag = 1 Then%>true<%Else%>false<%End If%>);
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_DelicaSign() {
    // 入力チェック(全角チェック)
    if (csFuncChkZenkaku($("#txtDelicaSign")[0]) == false) { return false; }
    // 値セット処理
    $("#hidDelicaSign").val( $("#txtDelicaSign").val() );
    $("#hidDelicaSignFlag").val( "0" );
    if ($("#chkDelicaSignFlag").attr("checked") == true) {
        $("#hidDelicaSignFlag").val( $("#chkDelicaSignFlag").val() );
    } else {
        apInputJyokenCount += 1;
    }
    apInputJyokenCount += ($("#hidDelicaSign").val()==""  ? 0 : 1)
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_DelicaSign()
%>
, hidDelicaSign : $("#hidDelicaSign").val()
, hidDelicaSignFlag : $("#hidDelicaSignFlag").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_DelicaSign()
%>
<input type="hidden" id="hidDelicaSign"  name="hidDelicaSign"  value="">
<input type="hidden" id="hidDelicaSignFlag"  name="hidDelicaSignFlag"  value="0">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_DelicaSign()
	Dim xIdx
    For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
        If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_DELICA_SIGN, xIdx) <> "") Then
            xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_DELICA_SIGN, xIdx)
                If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_DELICA_SIGN_FLAG, xIdx) = "1") Then
                    xStr = xStr & "　" & "含まない"
                ELse
                    xStr = xStr & "　" & "含む"
                End If  
		Call asCreateHtml_JyokenDisplay_Common("デリカサイン", xStr)
        END If
	Next
End Sub
%>


<%
Sub asCreateSQL_Where_DelicaSign(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
    If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_DELICA_SIGN, vintWorkIndex) <> "" Then
Dim xSql
        xSql = ""
        xSql = xSql & " AND EXISTS "
	    xSql = xSql & "     (SELECT [UM_K商品マスタ基本属性部].[予備エリア（２）]"
	    xSql = xSql & "        FROM [UM_K商品マスタ基本属性部] WITH(NOLOCK) "
	    xSql = xSql & "       WHERE [UM_K商品マスタ基本属性部].[仕入先CD] = " & Session("wk_ComCd")
	    xSql = xSql & "         AND [UM_K商品マスタ基本属性部].[グループコード] = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GROUP_CD, vintWorkIndex) & "'"
	    xSql = xSql & "         AND [UM_K商品マスタ基本属性部].[JIコード] = [TBL_検索対象].[JIコード]"
        If Cint(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_DELICA_SIGN_FLAG, vintWorkIndex)) <> 1 Then
	        xSql = xSql & "         AND [UM_K商品マスタ基本属性部].[予備エリア（２）] = ? "
	        Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_DELICA_SIGN , vintWorkIndex),2)
        Else
	        xSql = xSql & "         AND [UM_K商品マスタ基本属性部].[予備エリア（２）] <> ? "
	        Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_DELICA_SIGN , vintWorkIndex),2) 
        End If  
        xSql = xSql & "     ) " 
    	Call rSqlControlInfo.AddCommonSql(xSql)
    END If
End Sub
%>
