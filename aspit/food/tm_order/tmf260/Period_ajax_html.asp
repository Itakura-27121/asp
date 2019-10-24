<!-- Period_ajax_html.asp -->

<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateHtml_Period()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Period()
'*  機能概要    : 
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
    Call csConvertDateToYMD(left(apPeriodTbl(2,0),10),agYear_Last,agMonth_Last,agDay_Last)
    Call csConvertDateToYMD(left(apPeriodTbl(0,0),10),YearFrom,MonthFrom,DayFrom)
    Call csConvertDateToYMD(left(apPeriodTbl(1,0),10),YearTo,MonthTo,DayTo)
    If agYear_Last  = "" Then agYear_Last = "0"
    If agMonth_Last = "" Then agMonth_Last = "0"
    If agDay_Last   = "" Then agDay_Last = "0"
    If YearFrom     = "" Then YearFrom = "0000"
    If MonthFrom    = "" Then MonthFrom = "00"
    If DayFrom      = "" Then DayFrom = "00"
    If YearTo       = "" Then YearTo = "9999" 
    If MonthTo      = "" Then MonthTo = "99"
    If DayTo        = "" Then DayTo = "99"
%>
<script type="text/javascript">
    var xFrom = <%= YearFrom %> + "年" + <%= MonthFrom %> +"月"+ <%= DayFrom %> +"日";
    var xTo = <%= YearTo %> + "年" + <%= MonthTo %> +"月"+ <%= DayTo %> +"日";
    var xKikan
    
    //利用開始日が設定されていない場合
    if("<%= YearFrom %>" == "0000"){ xFrom = ""; }  
    
    //利用終了日が設定されていない場合
    if("<%= YearTo %>" == "9999"){ xTo = ""; }
    
    //開始日も終了日も設定されていない場合
    if(("<%= YearFrom %>" == "0000") && ("<%= YearTo %>" == "9999")){
        xKikan = '設定無し';   
    }else{
        xKikan = '&nbsp～&nbsp';
    } 
    
    <% If apstrComType_sub = CON_ASPIT Then %>
        $("#idLastUpdateYear").val("");
    <% Else %>
        $("#idLastUpdateYear").val(0);
    <% End If %>
    $("#idLastUpdateMonth").val(0);
    $("#idLastUpdateDay").val(0);
         
    //最終更新日が期間外の場合
    <% If CInt(agYear_Last) >= Year(cfSetDatetime())-2 THEN %>
        $("#idLastUpdateYear").val("<%= agYear_Last %>");
        $("#idLastUpdateMonth").val("<%= agMonth_Last %>");
        $("#idLastUpdateDay").val("<%= agDay_Last %>");
    <% End If %>
    afGetYoubi_U();
    
</script>

<% If apstrPhase = P_CON_UNIT_GYOTAI Then %>
    <script type="text/javascript">       
        document.getElementById("idUseTime_Gyotai").style.visibility="visible";
        $('#idPeriod_Gyotai_From').html(xFrom);
        $("#idKikan_Gyotai").html(xKikan);
        $('#idPeriod_Gyotai_To').html(xTo);
    </script>    
<% Else %>
    <script type="text/javascript">   
        document.getElementById("idUseTime_Tenpo").style.visibility="visible";
        $('#idPeriod_Tenpo_From').html(xFrom);
        $("#idKikan_Tenpo").html(xKikan);
        $('#idPeriod_Tenpo_To').html(xTo);
    </script>    
<% End If %>

<%
End Sub
%>


<%
Sub asCreateHtml_None()
'************************************************************************
'*  関数名      : Sub asCreateHtml_None()
'*  機能概要    : 
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
%>

    <script type="text/javascript">
        <% If apstrPhase = P_CON_UNIT_GYOTAI Then %>
            document.getElementById("idUseTime_Gyotai").style.visibility = "hidden";
        <% Else %>
            document.getElementById("idUseTime_Tenpo").style.visibility = "hidden";
        <% End If %>    
    
        <% If apstrComType_sub = CON_ASPIT Then %>
            $("#idLastUpdateYear").val("");
        <% Else %>
            $("#idLastUpdateYear").val(0);
        <% End If %>
        
        $("#idLastUpdateMonth").val(0);
        $("#idLastUpdateDay").val(0);
        afGetYoubi_U();
    </script>

<%
End Sub
%>
