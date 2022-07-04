<!-- SenpouHutanTesuryoSettei_View.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*    ファイル名        : SenpouHutanTesuryoSettei_View.asp
'*    機能概要        : 会計連携ダウンロード：先方負担手数料設定HTML
'*    備考            : 
'*    更新履歴        : Rev 22.5.26  V2A9-300 新規作成 by 川上
'************************************************************************

Sub asCreateSenpouHutanTesuryoSetteiHtml()
'************************************************************************
'*    関数名            : Sub asCreateSenpouHutanTesuryoSetteiHtml
'*    機能概要        : 先方負担手数料設定の処理画面作成
'*    引数            : なし
'*    備考            :
'*    更新履歴        : Rev 22.5.26  V2A9-300 新規作成 by 川上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
Call csIncludeCommonCssHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<% = TS_CSS %>">
<link rel="StyleSheet" type="text/css" href="<% = P_CON_CSS_PATH %>">
<title>先方負担手数料設定</title>
<style>
    .kingaku-cell-container {
    display: flex;
    align-items:center;
    justify-content: space-between;
    }
</style>
</head>
<body>

<div class="divHeader">

    <%'コマンド画面%>
    <div class="divCommand">
    <!--#INCLUDE FILE="../tsf230/command.asp"-->
    </div>

    <%'タイトル画面%>
    <div class="divTitle">
    <!--#INCLUDE FILE="../tsf230/title.asp"-->
    </div>

</div>

<div class="divMain">
    
    <%
    If apstrMessage = "" Then
        Call asCreateSenpouHutanTesuryoSetteiHtml_Main()
    Else
        Call asMake_MessageHtml(apstrMessage)
    End If
    %>

</div>

<div id="idUploadHistoryLayer" class="PopupWrapper" style="width: 650px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">定期出力実行履歴</div>
		</div>
	</div>
	<div id="idUploadHistoryLayerMeisai" style="margin-top: 10px;">
	</div>
</div>

<%'Ajax処理待ちレイヤー%>
<div id="idAjaxResultBlock" style="display:none">
</div>
<img id="imgAjaxWait" src="<%= G_CON_IMG_ICON_AJAX_WAIT%>">
<div id="idAjaxWaitBlock">&nbsp;</div>

<%'共通使用div読込み用%>
<%Call csCommonDivHtml()%>
</body>
<%  Call asCreateJavascriptHtml_Common() %>
<%  Call cfChgNumToStr()  %>
<%  Call cfChgStrToNum()  %>
<%    Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie() %>
<script type="text/javascript" src="../../common/javascript/ecl.js"></script>
<script type="text/javascript" language="JavaScript">
<!--
    history.forward();
    
    <%
        If apstrMessage = "" Then
    Call asCreateSenpouHutanTesuryoSetteiJavascript()
    End If
%>
//-->
</script>
</html>
<%
End Sub

Sub asCreateSenpouHutanTesuryoSetteiHtml_Main()
'************************************************************************
'*    関数名          : Sub asCreateSenpouHutanTesuryoSetteiHtml_Main
'*    機能概要        : 先方負担手数料設定のHTMLメイン部分
'*    引数            : なし
'*    備考            :
'*    更新履歴        : Rev 22.5.26  V2A9-300 新規作成 by 川上
'************************************************************************
Dim xSelectCount
Dim xIdx
%>
<form action="default.asp" method="post" name="frmMain" onsubmit="return false">
    <div style="margin-bottom: 20px; margin-top: 20px;">
        <table class="tbl_radius tbl_shadow tbl_border">
        <tbody>
            <td class="cell_header" style="width:200px;">
                最低支払金額
            </td>
            <td class="cell_field" >
                <input type="text" name="txtSaiteiShiharaiKingaku" id="txtSaiteiShiharaiKingaku" class="txt_right" style="width:200px;margin-top:5px;margin-bottom:5px;" maxlength="10" value="<% = apSenpouHutanTesuryoSetteiTbl(1, 0) %>" onchange="afCanmaFormat($(this));" />
            </td>
        </tbody>
        </table>
    </div>
    <div style="margin-bottom: 20px;">
        <table id="tblSenpouHutanTesuryoSetteiDefine" class="tbl_radius tbl_shadow tbl_border">
        <tbody id="tbodySenpouHutanTesuryoSetteiDefine">
        <tr>
            <td width="250px" class="cell_header cell_center">基準振込金額</td>
            <td width="95px" class="cell_header cell_center">電信同店</td>
            <td width="95px" class="cell_header cell_center">電信同行</td>
            <td width="95px" class="cell_header cell_center">電信他行</td>
            <td width="95px" class="cell_header cell_center">文書同店</td>
            <td width="95px" class="cell_header cell_center">文書同行</td>
            <td width="95px" class="cell_header cell_center">文書他行</td>
        </tr>
<%
        For xIdx = 0 To apSenpouHutanTesuryoSetteiCnt
%>
        <tr>
            <td class="cell_field">
                <div class="kingaku-cell-container">
                    <span>
                        <%If xIdx = 0 Then%>
                            <input type="text" name="txtKijunHurikomiKingaku_0" id="txtKijunHurikomiKingaku_0" value="<% = apSenpouHutanTesuryoSetteiTbl(0, xIdx) %>" class="txt_right" data-index="<% = xIdx %>" style="width:95px;" maxlength="10" onchange="afCanmaFormat($(this));"/>
                        <%Else%>
                            <input type="text" name="txtKijunHurikomiKingaku_<% = xIdx %>" id="txtKijunHurikomiKingaku_<% = xIdx %>" value="<% = apSenpouHutanTesuryoSetteiTbl(0, xIdx) %>" class="txt_right" data-index="<% = xIdx %>" style="width:95px;" maxlength="10" onchange="afCanmaFormat($(this)); afToOutput($(this))"/>
                        <%End If%>
                        <span>以上</span>
                    </span>
                    <span id="lblKijunHurikomiKingakuTo_<% = xIdx %>" ></span>
                </div>
            </td>
            <td class="cell_field">
                <input type="text" name="txtDenshinDouten_<% = xIdx %>" id="txtDenshinDouten_<% = xIdx %>" value="<% = apSenpouHutanTesuryoSetteiTbl(2, xIdx) %>" class="txt_100per txt_right" maxlength="10" onchange="afCanmaFormat($(this));" />
            </td>
            <td class="cell_field">
                <input type="text" name="txtDenshinDoukou_<% = xIdx %>" id="txtDenshinDoukou_<% = xIdx %>" value="<% = apSenpouHutanTesuryoSetteiTbl(3, xIdx) %>" class="txt_100per txt_right" maxlength="10" onchange="afCanmaFormat($(this));" />
            </td>
            <td class="cell_field cell_center">
                <input type="text" name="txtDenshinTakou_<% = xIdx %>" id="txtDenshinTakou_<% = xIdx %>" value="<% = apSenpouHutanTesuryoSetteiTbl(4, xIdx) %>" class="txt_100per txt_right" maxlength="10" onchange="afCanmaFormat($(this));" />
            </td>
            <td class="cell_field cell_center">
                <input type="text" name="txtBunsyoDouten_<% = xIdx %>" id="txtBunsyoDouten_<% = xIdx %>" value="<% = apSenpouHutanTesuryoSetteiTbl(5, xIdx) %>" class="txt_100per txt_right" maxlength="10" onchange="afCanmaFormat($(this));" />
            </td>
            <td class="cell_field cell_center">
                <input type="text" name="txtBunsyoDoukou_<% = xIdx %>" id="txtBunsyoDoukou_<% = xIdx %>" value="<% = apSenpouHutanTesuryoSetteiTbl(6, xIdx) %>" class="txt_100per txt_right" maxlength="10" onchange="afCanmaFormat($(this));" />
            </td>
            <td class="cell_field cell_center">
                <input type="text" name="txtBunsyoTakou_<% = xIdx %>" id="txtBunsyoTakou_<% = xIdx %>" value="<% = apSenpouHutanTesuryoSetteiTbl(7, xIdx) %>" class="txt_100per txt_right" maxlength="10" onchange="afCanmaFormat($(this));" />
            </td>
        </tr>
<%      
        Next
        
        xSelectCount = apSenpouHutanTesuryoSetteiCnt 
        
%>
        </tbody>
        </table>
    </div>
    <div id="divAddUser" style="width: 240px;">
        <img src="<% = G_CON_IMG_BTN_SUB_ADD_ROW %>" id="imgAddRow" alt="行追加" class="img_button img_right"
         onclick="asjAddRow();" />
    </div>
    <table class="tbl_radius tbl_shadow tbl_border" id="tblAddBase" style="display: none;">
    <tbody id="tbodyAddBase">
    <tr>
        <td class="cell_field">
            <div class="kingaku-cell-container">
                <span>
                    <input type="text" value="" maxlength="10" class="txt_right txtKijunHurikomiKingaku" data-index="" style="width:95px;" onchange="afCanmaFormat($(this));afToOutput($(this))" disabled />
                    <span>以上</span>
                </span>
                <span class="lblKijunHurikomiKingakuTo"></span>
            </div>
        </td><td class="cell_field">
            <input type="text" value="" maxlength="10" class="txt_100per txt_right txtDenshinDouten" onchange="afCanmaFormat($(this));" disabled />
        </td><td class="cell_field">
            <input type="text" value="" maxlength="10" class="txt_100per txt_right txtDenshinDoukou" onchange="afCanmaFormat($(this));" disabled />
        </td><td class="cell_field">
            <input type="text" value="" maxlength="10" class="txt_100per txt_right txtDenshinTakou" onchange="afCanmaFormat($(this));" disabled />
        </td><td class="cell_field">
            <input type="text" value="" maxlength="10" class="txt_100per txt_right txtBunsyoDouten" onchange="afCanmaFormat($(this));" disabled />
        </td><td class="cell_field">
            <input type="text" value="" maxlength="10" class="txt_100per txt_right txtBunsyoDoukou" onchange="afCanmaFormat($(this));" disabled />
        </td><td class="cell_field">
            <input type="text" value="" maxlength="10" class="txt_100per txt_right txtBunsyoTakou" onchange="afCanmaFormat($(this));" disabled />
        </td>
    </tr>
    </tbody>
    </table>
    <input type="hidden" name="hidDispMode" value="3">
    <input type="hidden" name="hidShoriMode" value="0">
    <input type="hidden" id="hidSelectCount" name="hidSelectCount" value="<% = xSelectCount %>" />
    <input type="hidden" id="hidAddCount" name="hidAddCount" value="<% = xSelectCount + 1 %>" />

<%
    'セッションチェック用hidden項目
    Call csSessionCheck_hiddenHtml()
%>
</form>

<%
End Sub
%>