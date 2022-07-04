<!-- SenpouHutanTesuryoSettei_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*    ファイル名        : SenpouHutanTesuryoSettei_js.asp
'*    機能概要        : 会計連携ダウンロード：先方負担手数料設定JavaScript
'*    備考            : 
'*    更新履歴        : Rev 22.5.26  V2A9-300 新規作成 by 川上
'************************************************************************

Sub asCreateSenpouHutanTesuryoSetteiJavascript()
'************************************************************************
'*    関数名            : Sub asCreateSenpouHutanTesuryoSetteiJavascript
'*    機能概要        : 先方負担手数料設定のJavaScript定義
'*    引数            : なし
'*    備考            :
'*    更新履歴        : Rev 22.5.26  V2A9-300 新規作成 by 川上
'************************************************************************
    'ブランクチェック及びSQL文チェック
    Call csFuncIsBlank()
    'SQL文チェック
    Call csFuncChkSQL()
    '文字数をカウント(全角は2文字)
    Call csFuncChkLength()
    '全角のチェックを行う
    Call csFuncChkZenkaku()
    '全角→半角へ
    Call csFuncToHankaku()

%>
$(function() {
    var xSelectCount = $("#hidSelectCount").val();
    afCanmaFormat($("#txtSaiteiShiharaiKingaku"));
    for (xIdx = 0; xIdx <= xSelectCount; xIdx++) {
        afCanmaFormat($("#txtKijunHurikomiKingaku_" + xIdx));
        afCanmaFormat($("#txtDenshinDouten_" + xIdx));
        afCanmaFormat($("#txtDenshinDoukou_" + xIdx));
        afCanmaFormat($("#txtDenshinTakou_" + xIdx));
        afCanmaFormat($("#txtBunsyoDouten_" + xIdx));
        afCanmaFormat($("#txtBunsyoDoukou_" + xIdx));
        afCanmaFormat($("#txtBunsyoTakou_" + xIdx));
        afToOutput($("#txtKijunHurikomiKingaku_" + xIdx));
    }
    // 更新ボタン押下時処理
    $("#imgUpdate").click(function(){
        asjUpdate();
    });
})
<%
'************************************************************************
'*    Javascript関数名: asjUpdate
'*    機能概要        : 更新処理呼び出し
'*    引数            : なし
'*    備考            :
'*    更新履歴        : Rev 22.5.26  V2A9-300 新規作成 by 川上
'************************************************************************
%>
function asjUpdate() {
    if (!asjCheckUpdate()) {
        return false;
    }
    frmMain.hidShoriMode.value = 1;
    frmMain.submit();
    return true;
}
<%
'************************************************************************
'*    Javascript関数名: asjCheckUpdate
'*    機能概要        : 更新処理呼び出し前チェック処理
'*    引数            : なし
'*    戻り値            : チェック結果
'*    備考            :
'*    更新履歴        : Rev 22.5.26  V2A9-300 新規作成 by 川上
'************************************************************************
%>
function asjCheckUpdate() {
    var xIdx;
    var beforeValue=0; <%'一個前の値 %>
    var blankIndex=-1; <%'空白行のINDEX %>
    var xAddCount = $("#hidAddCount").val() - 0;

    <%'基準振込金額FROMの1行目は'1'であること %>
    if($("#txtKijunHurikomiKingaku_0").val() != '1'){
        alert('基準振込金額は1から設定してください。');
        $("#txtKijunHurikomiKingaku_0").focus();
        return false;
    }
    
    for (xIdx = 0; xIdx < xAddCount; xIdx++) {
        <%'空白チェック %>
        if($("#txtKijunHurikomiKingaku_" + xIdx).val() === ''){
                blankIndex = xIdx;
                $("#hidSelectCount").val($("#hidSelectCount").val() - 0 - 1);
        }else {
            if(blankIndex > -1){
                alert('基準振込金額を詰めて設定してください。');
                $("#txtKijunHurikomiKingaku_" + xIdx).focus();
                $("#hidSelectCount").val(xAddCount);
                return false;
            }
            <%'大小チェック %>
            if(Number( $("#txtKijunHurikomiKingaku_" + xIdx).val().replace(/,/, '') ) <= beforeValue){
                alert('基準振込金額を昇順で設定してください。');
                $("#txtKijunHurikomiKingaku_" + xIdx).focus();
                return false;
            }
            beforeValue = Number( $("#txtKijunHurikomiKingaku_" + xIdx).val().replace(/,/g, '') );
        }
    }
    
    if(blankIndex > -1){
        if(confirm('基準振込金額が未入力の行は設定されませんが、更新してもよろしいですか？') == false ){
        $("#txtKijunHurikomiKingaku_" + blankIndex).focus();
        $("#hidSelectCount").val(xAddCount);
        return false;
        }
    }
    
    return true;

}
<%
'************************************************************************
'*    Javascript関数名: asjAddRow
'*    機能概要        : 行追加処理呼び出し
'*    引数            : なし
'*    備考            :
'*    更新履歴        : Rev 22.5.26  V2A9-300 新規作成 by 川上
'************************************************************************
%>
function asjAddRow() {
    var xAddCount = $("#hidAddCount").val() - 0;
    var xClone = $("#tbodyAddBase > *").clone();
    xClone.find(".txtKijunHurikomiKingaku").removeAttr("disabled");
    xClone.find(".txtKijunHurikomiKingaku").attr("name","txtKijunHurikomiKingaku_"+xAddCount);
    xClone.find(".txtKijunHurikomiKingaku").attr("id","txtKijunHurikomiKingaku_"+xAddCount);
    xClone.find(".txtKijunHurikomiKingaku").val("");
    xClone.find(".txtKijunHurikomiKingaku").data("index", xAddCount);
    xClone.find(".lblKijunHurikomiKingakuTo").removeAttr("disabled");
    xClone.find(".lblKijunHurikomiKingakuTo").attr("name","lblKijunHurikomiKingakuTo_"+xAddCount);
    xClone.find(".lblKijunHurikomiKingakuTo").attr("id","lblKijunHurikomiKingakuTo_"+xAddCount);
    xClone.find(".lblKijunHurikomiKingakuTo").val("");
    xClone.find(".txtDenshinDouten").removeAttr("disabled");
    xClone.find(".txtDenshinDouten").attr("name","txtDenshinDouten_"+xAddCount);
    xClone.find(".txtDenshinDouten").attr("id","txtDenshinDouten_"+xAddCount);
    xClone.find(".txtDenshinDouten").val("0");
    xClone.find(".txtDenshinDoukou").removeAttr("disabled");
    xClone.find(".txtDenshinDoukou").attr("name","txtDenshinDoukou_"+xAddCount);
    xClone.find(".txtDenshinDoukou").attr("id","txtDenshinDoukou_"+xAddCount);
    xClone.find(".txtDenshinDoukou").val("0");
    xClone.find(".txtDenshinTakou").removeAttr("disabled");
    xClone.find(".txtDenshinTakou").attr("name","txtDenshinTakou_"+xAddCount);
    xClone.find(".txtDenshinTakou").attr("id","txtDenshinTakou_"+xAddCount);
    xClone.find(".txtDenshinTakou").val("0");
    xClone.find(".txtBunsyoDouten").removeAttr("disabled");
    xClone.find(".txtBunsyoDouten").attr("name","txtBunsyoDouten_"+xAddCount);
    xClone.find(".txtBunsyoDouten").attr("id","txtBunsyoDouten_"+xAddCount);
    xClone.find(".txtBunsyoDouten").val("0");
    xClone.find(".txtBunsyoDoukou").removeAttr("disabled");
    xClone.find(".txtBunsyoDoukou").attr("name","txtBunsyoDoukou_"+xAddCount);
    xClone.find(".txtBunsyoDoukou").attr("id","txtBunsyoDoukou_"+xAddCount);
    xClone.find(".txtBunsyoDoukou").val("0");
    xClone.find(".txtBunsyoTakou").removeAttr("disabled");
    xClone.find(".txtBunsyoTakou").attr("name","txtBunsyoTakou_"+xAddCount);
    xClone.find(".txtBunsyoTakou").attr("id","txtBunsyoTakou_"+xAddCount);
    xClone.find(".txtBunsyoTakou").val("0");
    $("#tbodySenpouHutanTesuryoSetteiDefine").append(xClone);
    $("#hidSelectCount").val($("#hidSelectCount").val() - 0 + 1);
    $("#hidAddCount").val($("#hidAddCount").val() - 0 + 1);
}
<%
'************************************************************************
'*    Javascript関数名: afCanmaFormat
'*    機能概要        : 入力値のカンマ編集処理
'*    引数            : 入力値
'*    戻り値          : 編集結果
'*    備考            :
'*    更新履歴        : Rev 22.5.26  V2A9-300 新規作成 by 川上
'************************************************************************
%>
function afCanmaFormat(vObject){
        var xId = vObject.prop("id");
        <%'入力時に付けたカンマは削除 %>
        vObject.val(vObject.val().replace(/,/, ''));
        <%'全角→半角へ %>
        csFuncToHankaku(vObject.get(0));
        <%'マイナス値チェック %>
        if(cfValidateMinus_ById(xId) == false){
            vObject.val('');
        }
        <%'数値チェック %>
        if(csIsNumeric2(xId,10,0)){
            <%'カンマ処理 %>
            vObject.val(cfChgNumToStr(vObject.val(), 1));
        }else {
            vObject.val('');
        }
        if (!vObject.prop("name").startsWith('txtKijunHurikomiKingaku_')){
            <%'基準振込金額以外の入力欄が空の場合は0にする %>
            if(vObject.val() == ''){
                vObject.val('0');
            }
        }
}

<%
'************************************************************************
'*    Javascript関数名: afToOutput
'*    機能概要        : 基準振込金額Toに設定
'*    引数            : 入力値
'*    戻り値          : 
'*    備考            :
'*    更新履歴        : Rev 22.5.26  V2A9-300 新規作成 by 川上
'************************************************************************
%>
function afToOutput(vObject){
    var dataIndex = vObject.data("index") -1;
    var xValue = vObject.val();
    if (xValue.length > 0) {
        xValue = xValue + '未満';
    }
    $("#lblKijunHurikomiKingakuTo_" + dataIndex).text(xValue);
}
<%
End Sub
%>