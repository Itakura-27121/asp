<!-- Rev 21.11.11 jyoken_A3_14_NetTuhanSign.asp -->
<%
'************************************************************************
'*  ファイル名  : jyoken_A3_14_NetTuhanSign.asp
'*  機能概要    : 
'*  備考        : 更新履歴コメント部追記（Rev 20.7.31）
'*  更新履歴    : Rev 20.7.31  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'*              : Rev 21.11.11 【保守対応】「ネット通販サイン」ラベル変更のお願い by 鈴木
'************************************************************************

Response.Charset = "Shift_JIS"

Dim xintInitJyoken_NetTuhanSign
Dim xintInitJyoken_NetTuhanSignFlag

%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_NetTuhanSign()
	afInitialize_Jyoken_NetTuhanSign = False
	'初期値をセット
	xintInitJyoken_NetTuhanSign = ""
    xintInitJyoken_NetTuhanSignFlag = 0
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xintInitJyoken_NetTuhanSign = aparrJyoken_WorkJyokenTbl( P_CON_JYOKEN_NET_TSUHAN_SIGN, 0)
        xintInitJyoken_NetTuhanSignFlag = CInt(aparrJyoken_WorkJyokenTbl( P_CON_JYOKEN_NET_TSUHAN_SIGN_FLAG, 0))
	End If                                                                  
	'正常終了
	afInitialize_Jyoken_NetTuhanSign = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_NetTuhanSign()
%>
<input type="text" MAXLENGTH="1" class ="txtNum2 txt_left" name="txtNetTuhanSign" id="txtNetTuhanSign" value ="">
<input type="checkbox" name="chkNetTuhanSignFlag" id="chkNetTuhanSignFlag" value="1"><label for="chkNetTuhanSignFlag">含まない</label>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_NetTuhanSign()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_NetTuhanSign() {
    $("#txtNetTuhanSign").val("<%= xintInitJyoken_NetTuhanSign%>");
    $("#chkNetTuhanSignFlag").attr("checked", <%If xintInitJyoken_NetTuhanSignFlag = 1 Then%>true<%Else%>false<%End If%>);
}

// 入力チェック、値セット処理
function afCheckAndSetJyoken_NetTuhanSign() {
    // 入力チェック(全角チェック)
    if (csFuncChkZenkaku($("#txtNetTuhanSign")[0]) == false) { return false; }
    // 値セット処理
    $("#hidNetTuhanSign").val( $("#txtNetTuhanSign").val() );
    $("#hidNetTuhanSignFlag").val( "0" );
    if ($("#chkNetTuhanSignFlag").attr("checked") == true) {
        $("#hidNetTuhanSignFlag").val( $("#chkNetTuhanSignFlag").val() );
    } else {
        apInputJyokenCount += 1;
    }
    apInputJyokenCount += ($("#hidNetTuhanSign").val()==""  ? 0 : 1)
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_NetTuhanSign()
%>
, hidNetTuhanSign : $("#hidNetTuhanSign").val()
, hidNetTuhanSignFlag : $("#hidNetTuhanSignFlag").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_NetTuhanSign()
%>
<input type="hidden" id="hidNetTuhanSign"  name="hidNetTuhanSign"  value="">
<input type="hidden" id="hidNetTuhanSignFlag"  name="hidNetTuhanSignFlag"  value="0">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_NetTuhanSign()
	Dim xIdx
    For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
        If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_NET_TSUHAN_SIGN, xIdx) <> "") Then
            xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_NET_TSUHAN_SIGN, xIdx)
                If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_NET_TSUHAN_SIGN_FLAG, xIdx) = "1") Then
                    xStr = xStr & "　" & "含まない"
                ELse
                    xStr = xStr & "　" & "含む"
                End If  
		Call asCreateHtml_JyokenDisplay_Common("和日配サイン", xStr)
        END If
	Next
End Sub
%>


<%
Sub asCreateSQL_Where_NetTuhanSign(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
    If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_NET_TSUHAN_SIGN, vintWorkIndex) <> "" Then
Dim xSql
        xSql = ""
        xSql = xSql & " AND EXISTS "
	    xSql = xSql & "     (SELECT [UM_K商品マスタ基本属性部].[予備エリア（３）]"
	    xSql = xSql & "        FROM [UM_K商品マスタ基本属性部] WITH(NOLOCK) "
	    xSql = xSql & "       WHERE [UM_K商品マスタ基本属性部].[仕入先CD] = " & Session("wk_ComCd")
	    xSql = xSql & "         AND [UM_K商品マスタ基本属性部].[グループコード] = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GROUP_CD, vintWorkIndex) & "'"
	    xSql = xSql & "         AND [UM_K商品マスタ基本属性部].[JIコード] = [TBL_検索対象].[JIコード]"
        If Cint(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_NET_TSUHAN_SIGN_FLAG, vintWorkIndex)) <> 1 Then
	        xSql = xSql & "         AND [UM_K商品マスタ基本属性部].[予備エリア（３）] = ? "
	        Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_NET_TSUHAN_SIGN , vintWorkIndex),2)
        Else
	        xSql = xSql & "         AND [UM_K商品マスタ基本属性部].[予備エリア（３）] <> ? "
	        Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_NET_TSUHAN_SIGN , vintWorkIndex),2) 
        End If  
        xSql = xSql & "     ) " 
    	Call rSqlControlInfo.AddCommonSql(xSql)
    END If
End Sub
%>
