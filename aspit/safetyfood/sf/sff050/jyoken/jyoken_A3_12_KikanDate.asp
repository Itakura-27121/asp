<!-- Rev 16.11.16 jyoken_A3_12_KikanDate.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_KikanDate_From_Y
Dim xstrInitJyoken_KikanDate_From_M
Dim xstrInitJyoken_KikanDate_From_D
Dim xstrInitJyoken_KikanDate_To_Y
Dim xstrInitJyoken_KikanDate_To_M
Dim xstrInitJyoken_KikanDate_To_D

Dim xIsChecked_HatsubaiDate
Dim xIsChecked_TourokuDate
Dim xIsChecked_RenewalDate
Dim xIsChecked_SyubaiDate
Dim xIsChecked_KakakuKaiteiDate
%>

<%
'************************************************************************
'*  関数名      : Function afInitialize_Jyoken_KikanDate
'*  機能概要    : 画面表示用の初期処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 16.11.16 No.16_037 国分商品検索画面改修(新規作成) by 藤本 
'************************************************************************
Function afInitialize_Jyoken_KikanDate()
	afInitialize_Jyoken_KikanDate = False
	'初期値をセット
	xstrInitJyoken_KikanDate_From_Y = ""
	xstrInitJyoken_KikanDate_From_M = ""
	xstrInitJyoken_KikanDate_From_D = ""
	xstrInitJyoken_KikanDate_To_Y = ""
	xstrInitJyoken_KikanDate_To_M = ""
	xstrInitJyoken_KikanDate_To_D = ""


    xIsChecked_HatsubaiDate = False
    xIsChecked_TourokuDate = False
    xIsChecked_RenewalDate = False
    xIsChecked_SyubaiDate = False
    xIsChecked_KakakuKaiteiDate = False

	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_FROM, 0) <> "" Then
			xstrInitJyoken_KikanDate_From_Y = Split(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_FROM, 0), "/")(0)
			xstrInitJyoken_KikanDate_From_M = Split(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_FROM, 0), "/")(1)
			xstrInitJyoken_KikanDate_From_D = Split(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_FROM, 0), "/")(2)
		End If
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_TO, 0) <> "" Then
			xstrInitJyoken_KikanDate_To_Y = Split(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_TO, 0), "/")(0)
			xstrInitJyoken_KikanDate_To_M = Split(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_TO, 0), "/")(1)
			xstrInitJyoken_KikanDate_To_D = Split(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_TO, 0), "/")(2)
		End If

        xIsChecked_HatsubaiDate     = CBool(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_KUBUN_HATSUBAI_DATE, 0))
        xIsChecked_TourokuDate      = CBool(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_KUBUN_TOUROKU_DATE, 0))
        xIsChecked_RenewalDate      = CBool(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_KUBUN_RENEWAL_DATE, 0))
        xIsChecked_SyubaiDate       = CBool(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_KUBUN_SYUBAI_DATE, 0))
        xIsChecked_KakakuKaiteiDate = CBool(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_KUBUN_KAKAKU_KAITEI_DATE, 0))
	End If
	'正常終了
	afInitialize_Jyoken_KikanDate = True
End Function
%>


<%
'************************************************************************
'*  関数名      : Function asCreateHtml_JyokenInput_KikanDate
'*  機能概要    : 条件入力用のHTMLを生成する
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 16.11.16 No.16_037 国分商品検索画面改修(新規作成) by 藤本 
'************************************************************************
Sub asCreateHtml_JyokenInput_KikanDate()
	Dim xIdx
%>
<table style="margin:5px 0px 5px 0px" >
<tr>
    <td>
        <input type="text" name="txtKikanDateFromYear" id="txtKikanDateFromYear" class="txtNum4" maxlength="4" value="" onchange="cfGetYoubi_KikanDateFrom();">年
        <select name="selKikanDateFromMonth" id="selKikanDateFromMonth" onchange="cfGetYoubi_KikanDateFrom();">
	        <option value="" selected></option>
	        <%For xIdx = 1 To 12%>
	        <option value="<%=Right("0" & xIdx, 2)%>"><%=xIdx%></option>
	        <%Next%>
        </select>月
        <select name="selKikanDateFromDay" id="selKikanDateFromDay" onchange="cfGetYoubi_KikanDateFrom();">
	        <option value="" selected></option>
	        <%For xIdx = 1 To 31%>
	        <option value="<%=Right("0" & xIdx, 2)%>"><%=xIdx%></option>
	        <%Next%>
        </select>日
        <font id="idKikanDateFromYoubi"></font>&nbsp;
        <img id="idCalenderKikanDateFrom" src="<%= G_CON_IMG_CALENDER%>" class="img_button imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('txtKikanDateFromYear', 'selKikanDateFromMonth', 'selKikanDateFromDay', '期間From', '', cfGetYoubi_KikanDateFrom, '0', '9999', $(this).position().top-100, 400);<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>$('#divCalender').css('top', ($(this).position().top-100)+'px');<%End If%>">
　        ～　
        <input type="text" name="txtKikanDateToYear" id="txtKikanDateToYear" class="txtNum4" maxlength="4" value="" onchange="cfGetYoubi_KikanDateTo();">年
        <select name="selKikanDateToMonth" id="selKikanDateToMonth" onchange="cfGetYoubi_KikanDateTo();">
	        <option value="" selected></option>
	        <%For xIdx = 1 To 12%>
	        <option value="<%=Right("0" & xIdx, 2)%>"><%=xIdx%></option>
	        <%Next%>
        </select>月
        <select name="selKikanDateToDay" id="selKikanDateToDay" onchange="cfGetYoubi_KikanDateTo();">
	        <option value="" selected></option>
	        <%For xIdx = 1 To 31%>
	        <option value="<%=Right("0" & xIdx, 2)%>"><%=xIdx%></option>
	        <%Next%>
        </select>日
        <font id="idKikanDateToYoubi"></font>&nbsp;
        <img id="idCalenderKikanDateTo" src="<%= G_CON_IMG_CALENDER%>" class="img_button imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('txtKikanDateToYear', 'selKikanDateToMonth', 'selKikanDateToDay', '期間To', '', cfGetYoubi_KikanDateTo, '0', '9999', $(this).position().top-100, 400);<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>$('#divCalender').css('top', ($(this).position().top-100)+'px');<%End If%>">
    </td>
</tr>
<tr>
    <td>
        <input type="checkbox" id="chkKikanKubun_HatsubaiDate" ><label style="padding-right:10px;" for="chkKikanKubun_HatsubaiDate">発売日</label>
        <input type="checkbox" id="chkKikanKubun_TourokuDate" ><label style="padding-right:10px;" for="chkKikanKubun_TourokuDate">登録日</label>
        <input type="checkbox" id="chkKikanKubun_RenewalDate" ><label style="padding-right:10px;" for="chkKikanKubun_RenewalDate">ﾘﾆｭｰｱﾙ日</label>
        <input type="checkbox" id="chkKikanKubun_SyubaiDate" onclick="asChange_ChkBox_SyubaiDate();"><label style="padding-right:10px;" for="chkKikanKubun_SyubaiDate">終売日</label>
        <input type="checkbox" id="chkKikanKubun_KakakuKaiteiDate" ><label style="padding-right:10px;" for="chkKikanKubun_KakakuKaiteiDate">価格改定日</label>
    </td>
</tr>
</table>
<%
End Sub
%>

<%
'************************************************************************
'*  関数名      : Function asCreateHtml_JyokenInput_KikanDate
'*  機能概要    : 条件入力用のJavascriptを生成する
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 16.11.16 No.16_037 国分商品検索画面改修(新規作成) by 藤本 
'************************************************************************
Sub asCreateHtml_JyokenJavascript_KikanDate()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_KikanDate() {
	$("#txtKikanDateFromYear").val("<%= xstrInitJyoken_KikanDate_From_Y%>");
	$("#selKikanDateFromMonth").val("<%= xstrInitJyoken_KikanDate_From_M%>");
	$("#selKikanDateFromDay").val("<%= xstrInitJyoken_KikanDate_From_D%>");
	$("#txtKikanDateToYear").val("<%= xstrInitJyoken_KikanDate_To_Y%>");
	$("#selKikanDateToMonth").val("<%= xstrInitJyoken_KikanDate_To_M%>");
	$("#selKikanDateToDay").val("<%= xstrInitJyoken_KikanDate_To_D%>");

    $("#chkKikanKubun_HatsubaiDate").prop("checked",("<% cwStr(xIsChecked_HatsubaiDate) %>" == "True"))
    $("#chkKikanKubun_TourokuDate").prop("checked",("<% cwStr(xIsChecked_TourokuDate) %>" == "True"))
    $("#chkKikanKubun_RenewalDate").prop("checked",("<% cwStr(xIsChecked_RenewalDate) %>" == "True"))
    $("#chkKikanKubun_SyubaiDate").prop("checked",("<% cwStr(xIsChecked_SyubaiDate) %>" == "True"))
    $("#chkKikanKubun_KakakuKaiteiDate").prop("checked",("<% cwStr(xIsChecked_KakakuKaiteiDate) %>" == "True"))
    
    asChange_ChkBox_SyubaiDate();
}
// 曜日表示処理
function cfGetYoubi_KikanDateFrom() {
	<% csGetDayname "$('#txtKikanDateFromYear')[0]", "$('#selKikanDateFromMonth')[0]", "$('#selKikanDateFromDay')[0]", "idKikanDateFromYoubi" %>
}
function cfGetYoubi_KikanDateTo() {
	<% csGetDayname "$('#txtKikanDateToYear')[0]", "$('#selKikanDateToMonth')[0]", "$('#selKikanDateToDay')[0]", "idKikanDateToYoubi" %>
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_KikanDate() {
	$("#hidKikanDateFrom").val( "" );
	if (($("#txtKikanDateFromYear").val() != "") || ($("#selKikanDateFromMonth").val() != "") || ($("#selKikanDateFromDay").val() != "")) {
		if (csFuncChkDate($("#txtKikanDateFromYear")[0], $("#selKikanDateFromMonth")[0], $("#selKikanDateFromDay")[0]) == false) { $("#txtKikanDateFromYear")[0].focus(); return false; }
		$("#hidKikanDateFrom").val( $("#txtKikanDateFromYear").val() + "/" + $("#selKikanDateFromMonth").val() + "/" + $("#selKikanDateFromDay").val() );
	}
	$("#hidKikanDateTo").val( "" );
	if (($("#txtKikanDateToYear").val() != "") || ($("#selKikanDateToMonth").val() != "") || ($("#selKikanDateToDay").val() != "")) {
		if (csFuncChkDate($("#txtKikanDateToYear")[0], $("#selKikanDateToMonth")[0], $("#selKikanDateToDay")[0]) == false) { $("#txtKikanDateToYear")[0].focus(); return false; }
		$("#hidKikanDateTo").val( $("#txtKikanDateToYear").val() + "/" + $("#selKikanDateToMonth").val() + "/" + $("#selKikanDateToDay").val() );
	}
	// From, To共に入力が有る場合、範囲チェック
	if (($("#hidKikanDateFrom").val() != "") && ($("#hidKikanDateTo").val() != "")) {
		if (csFuncDatecompare($("#txtKikanDateFromYear")[0], $("#selKikanDateFromMonth")[0], $("#selKikanDateFromDay")[0], $("#txtKikanDateToYear")[0], $("#selKikanDateToMonth")[0], $("#selKikanDateToDay")[0]) == false) { $("#txtKikanDateFromYear")[0].focus(); return false; }
	}
	// 入力存在チェック
	apInputJyokenCount += ((($("#hidKikanDateFrom").val()=="") && (($("#hidKikanDateTo").val()==""))) ? 0 : 1);
}

// 終売日チェック変更時イベント
function asChange_ChkBox_SyubaiDate(){
    <%' 終売日チェックが入っている場合は、他のチェックボックスを非活性にする '%>
    if($("#chkKikanKubun_SyubaiDate").prop("checked")){
        $("#chkKikanKubun_HatsubaiDate").prop("disabled",true);
        $("#chkKikanKubun_TourokuDate").prop("disabled",true);
        $("#chkKikanKubun_RenewalDate").prop("disabled",true);
        $("#chkKikanKubun_KakakuKaiteiDate").prop("disabled",true);
    }else{
        $("#chkKikanKubun_HatsubaiDate").prop("disabled",false);
        $("#chkKikanKubun_TourokuDate").prop("disabled",false);
        $("#chkKikanKubun_RenewalDate").prop("disabled",false);
        $("#chkKikanKubun_KakakuKaiteiDate").prop("disabled",false);
    }
}
-->
</script>
<%
End Sub
%>

<%
'************************************************************************
'*  関数名      : Function asCreateHtml_AjaxPost_KikanDate
'*  機能概要    : AjaxでのPOST用のコードを生成する
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 16.11.16 No.16_037 国分商品検索画面改修(新規作成) by 藤本 
'************************************************************************
Sub asCreateHtml_AjaxPost_KikanDate()
%>
, hidKikanDateFrom               : $("#hidKikanDateFrom").val()
, hidKikanDateTo                 : $("#hidKikanDateTo").val()
<%' チェックボックスが活性状態でかつチェック状態の場合にtrue,それ以外の場合にはfalseを渡す '%>
, chkKikanKubun_HatsubaiDate     : ($("#chkKikanKubun_HatsubaiDate").prop("checked") && (!$("#chkKikanKubun_HatsubaiDate").prop("disabled")))
, chkKikanKubun_TourokuDate      : ($("#chkKikanKubun_TourokuDate").prop("checked") && (!$("#chkKikanKubun_TourokuDate").prop("disabled")))
, chkKikanKubun_RenewalDate      : ($("#chkKikanKubun_RenewalDate").prop("checked") && (!$("#chkKikanKubun_RenewalDate").prop("disabled")))
, chkKikanKubun_SyubaiDate       : ($("#chkKikanKubun_SyubaiDate").prop("checked") && (!$("#chkKikanKubun_SyubaiDate").prop("disabled")))
, chkKikanKubun_KakakuKaiteiDate : ($("#chkKikanKubun_KakakuKaiteiDate").prop("checked") && (!$("#chkKikanKubun_KakakuKaiteiDate").prop("disabled")))
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_KikanDate()
%>
<input type="hidden" id="hidKikanDateFrom" name="hidKikanDateFrom" value="">
<input type="hidden" id="hidKikanDateTo"   name="hidKikanDateTo"   value="">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_KikanDate()
	Dim xIdx
	Dim xStr
    Dim xCheckStr
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_FROM, xIdx) <> "") Or (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_TO, xIdx) <> "") Then
			xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_FROM, xIdx) & " ～ " & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_To, xIdx)
            
            If CBool(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_KUBUN_HATSUBAI_DATE, xIdx)) Then
                xCheckStr = "発売日"
            End If

            If CBool(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_KUBUN_TOUROKU_DATE, xIdx)) Then
                If xCheckStr <> "" Then
                    xCheckStr = xCheckStr & "、"
                End If
                xCheckStr = xCheckStr & "登録日"
            End If

            If CBool(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_KUBUN_RENEWAL_DATE, xIdx)) Then
                If xCheckStr <> "" Then
                    xCheckStr = xCheckStr & "、"
                End If
                xCheckStr = xCheckStr & "ﾘﾆｭｰｱﾙ日"
            End If

            If CBool(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_KUBUN_SYUBAI_DATE, xIdx)) Then
                If xCheckStr <> "" Then
                    xCheckStr = xCheckStr & "、"
                End If
                xCheckStr = xCheckStr & "終売日"
            End If

            If CBool(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_KUBUN_KAKAKU_KAITEI_DATE, xIdx)) Then
                If xCheckStr <> "" Then
                    xCheckStr = xCheckStr & "、"
                End If
                xCheckStr = xCheckStr & "価格改定日"
            End If
            
            If xCheckStr <> "" Then
                xStr = xStr & "(" & xCheckStr & ")"
            End If
			Call asCreateHtml_JyokenDisplay_Common("期間", xStr)
		End If
	Next
End Sub


'************************************************************************
'*  関数名      : Function asCreateSQL_Where_KikanDate
'*  機能概要    : SQLの条件文を作成する
'*  引数        : ByVal vstrSessionId    : セッションID
'*              : ByVal vstrWorkDateTime : 作成日時
'*              : ByVal vintWorkIndex    : 条件ワークテーブルのインデックス
'*              : ByVal rSqlControlInfo  : DBコントロール用のオブジェクト
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 16.11.16 No.16_037 国分商品検索画面改修(新規作成) by 藤本 
'************************************************************************
Sub asCreateSQL_Where_KikanDate(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xWhereSql

    Dim xKikanFrom
    Dim xKikanTo

    xWhereSql = ""

    xKikanFrom = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_FROM, vintWorkIndex)
    xKikanTo   = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_TO, vintWorkIndex) 
    
    xIsChecked_HatsubaiDate     = CBool(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_KUBUN_HATSUBAI_DATE, vintWorkIndex))
    xIsChecked_TourokuDate      = CBool(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_KUBUN_TOUROKU_DATE, vintWorkIndex))
    xIsChecked_RenewalDate      = CBool(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_KUBUN_RENEWAL_DATE, vintWorkIndex))
    xIsChecked_SyubaiDate       = CBool(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_KUBUN_SYUBAI_DATE, vintWorkIndex))
    xIsChecked_KakakuKaiteiDate = CBool(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAN_KUBUN_KAKAKU_KAITEI_DATE, vintWorkIndex))

    '期間FromToが指定されていない場合は条件生成無し
    If xKikanFrom = "" And xKikanTo = "" Then
        Exit Sub
    End If

    '期間区分のチェックがひとつもされていない場合も条件生成無し
    If (Not xIsChecked_HatsubaiDate) And (Not xIsChecked_TourokuDate) And (Not xIsChecked_RenewalDate) And (Not xIsChecked_SyubaiDate) And (Not xIsChecked_KakakuKaiteiDate) Then
        Exit Sub
    End If

    '---発売日
	If xIsChecked_HatsubaiDate Then
        xWhereSql = xWhereSql & asCreateSQL_Where_FromTblKensakuTaisho(xKikanFrom,xKikanTo,"発売日",rSqlControlInfo)
    End If


    '---登録日
	If xIsChecked_TourokuDate Then
        If xWhereSql <> "" Then
            xWhereSql = xWhereSql & " OR "
        End If
        xWhereSql = xWhereSql & asCreateSQL_Where_FromTblKensakuTaisho(xKikanFrom,xKikanTo,"登録日",rSqlControlInfo)
    End If
    
    '---ﾘﾆｭｰｱﾙ日
	If xIsChecked_RenewalDate Then
        If xWhereSql <> "" Then
            xWhereSql = xWhereSql & " OR "
        End If
        xWhereSql = xWhereSql & asCreateSQL_Where_FromTblKensakuTaisho(xKikanFrom,xKikanTo,"ﾘﾆｭｰｱﾙ日",rSqlControlInfo)
    End If
    
    '---終売日
	If xIsChecked_SyubaiDate Then
        If xWhereSql <> "" Then
            xWhereSql = xWhereSql & " OR "
        End If
        xWhereSql = xWhereSql & asCreateSQL_Where_FromTblKensakuTaisho(xKikanFrom,xKikanTo,"終売日",rSqlControlInfo)
    End If
    
    '---価格改定日
	If xIsChecked_KakakuKaiteiDate Then
        If xWhereSql <> "" Then
            xWhereSql = xWhereSql & " OR "
        End If

		xWhereSql = xWhereSql & " EXISTS "
		xWhereSql = xWhereSql & "(SELECT *"
		xWhereSql = xWhereSql & "   FROM UM_K商品マスタ仕入先別属性部 WITH(NOLOCK)"
		xWhereSql = xWhereSql & "  WHERE UM_K商品マスタ仕入先別属性部.仕入先CD = ?"
		Call rSqlControlInfo.AddCommonNumeric(Session("wk_ComCD"), 8, 0)																				'仕入先CD:Numeric(8, 0)
		If xKikanFrom <> "" Then
			xWhereSql = xWhereSql & " AND UM_K商品マスタ仕入先別属性部.新_適用開始日 >= ?"
			Call rSqlControlInfo.AddCommonVarchar(Replace(xKikanFrom, "/", ""), 8)	'新_適用開始日:Varchar(8)
		End If
		If xKikanTo <> "" Then
			xWhereSql = xWhereSql & " AND UM_K商品マスタ仕入先別属性部.新_適用開始日 <= ?"
			Call rSqlControlInfo.AddCommonVarchar(Replace(xKikanTo, "/", ""), 8)		'新_適用開始日:Varchar(8)
		End If
		xWhereSql = xWhereSql & "     AND UM_K商品マスタ仕入先別属性部.会計単位 = ?"
		Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KAIKEITANNI, vintWorkIndex), 2)									'会計単位:Varchar(2)
		xWhereSql = xWhereSql & "     AND UM_K商品マスタ仕入先別属性部.JIコード = TBL_検索対象.JIコード"
		xWhereSql = xWhereSql & " ) "
    End If

	Call rSqlControlInfo.AddCommonSql(" AND ( " & xWhereSql & " )")
	
End Sub

    
'************************************************************************
'*  関数名      : Function asCreateSQL_Where_FromTblKensakuTaisho
'*  機能概要    : WHERE句内で、テーブル[TBL_検索対象]のカラムからFromToを指定する条件を生成
'*  引数        : ByVal vKikanFrom : 期間From
'*              : ByVal vKikanTo   : 期間To
'*              : ByVal vColumnName: テーブルの項目名
'*              : ByVal rSqlControlInfo : DBコントロール用のオブジェクト
'*  戻り値      : Sql文字列
'*  備考        :
'*  更新履歴    : Rev 16.11.16 No.16_037 国分商品検索画面改修(新規作成) by 藤本 
'************************************************************************
Function asCreateSQL_Where_FromTblKensakuTaisho(ByVal vKikanFrom , ByVal vKikanTo , ByVal vColumnName , ByRef rSqlControlInfo )
    Dim xSql
    xSql = ""

	If vKikanFrom <> "" Then
        xSql = xSql & " TBL_検索対象." & vColumnName & " >= ? "
		Call rSqlControlInfo.AddCommonVarchar(Replace(vKikanFrom, "/", ""), 8)	'期間:Varchar(8)
	End If
	If vKikanTo <> "" Then
        If xSql <> "" Then
            xSql = xSql & " AND "
        End If
        xSql = xSql & " TBL_検索対象." & vColumnName & " <= ? "
		Call rSqlControlInfo.AddCommonVarchar(Replace(vKikanTo, "/", ""), 8)	'期間:Varchar(8)
	End If

    asCreateSQL_Where_FromTblKensakuTaisho = " ( " & xSql & " ) "

End Function
%>
