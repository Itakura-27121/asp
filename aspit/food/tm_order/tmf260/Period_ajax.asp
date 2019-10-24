<!-- Period_ajax.asp -->

<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="const.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名  : Period_ajax.asp
'*  機能概要    : 発注分類変更時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************

	'■変数宣言
	Dim agResult                '処理結果
	Dim aglngKigyoCd            '企業CD
	Dim aglngGyoutaiIndex       '業態CD
	Dim aglngTenpoIndex         '店舗CD
	Dim aglngGyotaiHacchuCd     '業態発注分類CD
	Dim aglngTenpoHacchuCd      '店舗発注分類CD
	Dim aglngKitenDay           '基点日
	
	'＜検索結果表示用＞
	Dim apPeriodCount           '使用期間表示件数
	Dim apPeriodTbl()	        '使用期間リスト配列
	
	'POSTされた値を取得
	apstrLogName        = cfRequestToCStr("strLogName")
    aglngKigyoCd        = cfRequestToCLng("lngKigyoCd", 0)
    aglngGyoutaiCD      = cfRequestToCLng("lngGyotaiCd", "")
    aglngTenpoCD        = cfRequestToCLng("lngTenpoCd", "")
    aglngGyotaiHacchuCd = cfRequestToCLng("lngGyotaiHacchuCd", 0)
	aglngTenpoHacchuCd  = cfRequestToCLng("lngTenpoHacchuCd", 0)
    aglngKitenDay       = cfRequestToCStr("lngKitenDay")
    
    
    
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If

	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
    
	'--------------------------------------------------
	' 使用期間取得SQL
	'--------------------------------------------------
    Call asSearchPeriod()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成（HTML作成）
	'--------------------------------------------------------
		
    Response.Clear()
    
	Select Case agResult
	Case P_CON_MEISAI_RESULT_ERROR						'-- エラー発生
		Call asNone()	
	Case P_CON_MEISAI_RESULT_DATA_NONE					'-- データ無し
	    Call asNone()    
	Case P_CON_MEISAI_RESULT_SUCCESS					'-- 処理成功
        '◆処理成功◆
        Call asPeriod()
	End Select
%>

<%
Function asSearchPeriod()
'************************************************************************
'*	関数名		: Function asSearchPeriod()
'*	機能概要	: 使用期間取得SQLの作成
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'*  更新履歴    : Rev 14.01.28 ソース改修 by 原田
'*  更新履歴    : Rev 15.2.23  バグ修正 by 酒匂
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Dim xTable1
	Dim xTable2
	Dim xColumn
	Dim xCD
    Dim xHacchuCD
    
	Set xParameterList = New ParameterList			
	
	'■業態選択時
	If aglngGyoutaiCD <> "" Then
	    xTable1     = "M_業態発注分類"
	    xTable2     = "M_業態ｵｰﾀﾞﾌﾞｯｸ"
		xColumn     = "業態CD"
		xCD         = aglngGyoutaiCD
		xHacchuCD   = aglngGyotaiHacchuCd 
    '■店舗選択時
	Else
		xTable1     = "M_発注分類"
		xTable2     = "M_ｵｰﾀﾞﾌﾞｯｸ"
		xColumn     = "店舗CD"
		'xCD         = aglngTenpoCD
        If apstrComType = CON_HONBU then
            '店舗INDEXから店舗CD取得
            xCD =  cfGetTenpoCd_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, aglngKitenDay, aplngLogonKigyoCd, aglngTenpoCD, apblnConst_DebugMode)
        ELse
            xCD = aglngTenpoCD
        End If
		xHacchuCD   = aglngTenpoHacchuCd 
	End If
	
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & xTable1 & ".使用開始日 "
    xSql = xSql & " , " & xTable1 & ".使用終了日 "
    xSql = xSql & " , MAX(" & xTable2 & ".更新日付) AS 最終更新日"
    
    xSql = xSql & " FROM " & xTable1
    xSql = xSql & " LEFT JOIN " & xTable2
    xSql = xSql & " ON  " & xTable1 & ".企業CD = "          & xTable2 & ".企業CD"
    xSql = xSql & " AND " & xTable1 & "." & xColumn & " = " & xTable2 & "." & xColumn
    xSql = xSql & " AND " & xTable1 & ".発注分類CD = "      & xTable2 & ".発注分類CD" 
    
    xSql = xSql & " WHERE "
    xSql = xSql &           xTable1 & ".企業CD = ?"
    Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)
    xSql = xSql & " AND " & xTable1 & "." & xColumn & " =?"
    Call xParameterList.AddNumeric(xCD, 4, 0)                   '業態CD,店舗CD…Numeric(4, 0)
    xSql = xSql & " AND " & xTable1 & ".発注分類CD = ?"
    Call xParameterList.AddNumeric(xHacchuCD, 4, 0)             '業態発注分類CD,店舗発注分類CD…Numeric(4, 0)
        
    xSql = xSql & " GROUP BY 使用開始日, 使用終了日 "
    
    'SQL実行
    apintResult = cfMkArraySearchData_Param(xSql, xParameterList, apPeriodCount, apPeriodTbl, "asSearchPeriod(Period_ajax.asp)", apstrLogName, apblnConst_DebugMode)

	Select Case apintResult
	Case SQL_NG
		agResult = P_CON_MEISAI_RESULT_ERROR
	Case SQL_DATA_NONE
		agResult = P_CON_MEISAI_RESULT_DATA_NONE
	Case Else
		'SQL_SUCCESS
		agResult = P_CON_MEISAI_RESULT_SUCCESS
	End Select

	Set xParameterList = Nothing

End Function
%>

<% 
Sub asPeriod()
'************************************************************************
'*  関数名      : Sub asCreateHtml_None()
'*  機能概要    : 
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'*  更新履歴    : Rev 14.01.28 ソース改修 by 原田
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
    
    // 最終更新日
    <% If apstrComType_sub = CON_ASPIT Then %>
        $("#idLastUpdateYear").val("");
    <% Else %>
        $("#idLastUpdateYear").val(0);
    <% End If %>
    $("#idLastUpdateMonth").val(0);
    $("#idLastUpdateDay").val(0);
         
    //最終更新日が期間内の場合
    <% If CInt(agYear_Last) >= Year(cfSetDatetime())-2 THEN %>
        $("#idLastUpdateYear").val("<%= agYear_Last %>");
        $("#idLastUpdateMonth").val("<%= agMonth_Last %>");
        $("#idLastUpdateDay").val("<%= agDay_Last %>");
    <% End If %>
    afGetYoubi_U();
    
    //■業態選択時
    if("<%= aglngGyoutaiCD %>" != ""){        
	    document.getElementById("idUseTime_Gyotai").style.visibility = "visible";
        $('#idPeriod_Gyotai_From').html(xFrom);
        $('#idPeriod_Gyotai_To').html(xTo);
        $("#idKikan_Gyotai").html(xKikan);        
    //■店舗選択時		
    }else{        
		document.getElementById("idUseTime_Tenpo").style.visibility = "visible";
        $('#idPeriod_Tenpo_From').html(xFrom);
        $('#idPeriod_Tenpo_To').html(xTo);
        $("#idKikan_Tenpo").html(xKikan);
	}
</script>   

<% 
End Sub
%>

<%
Sub asNone()
'************************************************************************
'*  関数名      : Sub asCreateHtml_None()
'*  機能概要    : 
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'*  更新履歴    : Rev 14.01.28 ソース改修 by 原田
'************************************************************************
%>
<script type="text/javascript">
    if("<%= aglngGyoutaiCD %>" != ""){
        document.getElementById("idUseTime_Gyotai").style.visibility = "hidden";
    }else{  
        document.getElementById("idUseTime_Tenpo").style.visibility = "hidden";
    }    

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
