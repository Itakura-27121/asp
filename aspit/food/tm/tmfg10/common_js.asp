<!-- js_common.asp Rev 11.6.9 -->
<%
Response.Charset = "Shift_JIS"
%>

<%
'************************************************************************
'*  ファイル名  : common_js.asp
'*  機能概要    : 共通処理
'*  備考        :
'*  更新履歴    : Rev11.6.9 新規作成 by oisi
'*              : Rev 21.12.24 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
'************************************************************************
' 定数定義
'************************************************************************
CONST P_CON_PHASE_DISPLAY_LIST = 0  'リスト画面表示
CONST P_CON_PHASE_INSERT = 1        '登録処理
CONST P_CON_PHASE_UPDATE = 2        '更新処理
CONST P_CON_PHASE_DELETE = 3        '削除処理
CONST P_CON_PHASE_SELECT = 4        '検索処理
CONST P_CON_PHASE_INSERT_CHECK = 5  '登録チェック処理
CONST P_CON_PHASE_UPDATE_CHECK = 6  '更新チェック処理

'************************************************************************
'*  関数名      : asCreateJavascript
'*  機能概要    : JavaScript関数生成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev11.6.9 新規作成 by oisi
'*              : Rev 21.12.24 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
Sub asCreateJavascript()
%>
<script Language="JavaScript">
<!--
<%	Call csFuncIsBlank %>       //必須チェック
<%	Call csFuncChkZenkaku %>    //全角チェック
<%	Call csFuncIsNumeric %>     //数値チェック
<%	Call csFuncChkLength %>     //桁数チェック
<%	Call csFuncChkSQL %>        //SQL文チェック(禁則文字チェック)
<%	Call csFuncNumcompare %>    //数値大小比較チェック
<%	Call csFuncToHankaku %>     //全角文字から半角文字へ変換
<%	Call csMailAddChk %>	    //メールアドレスチェック

//ブラウザの戻るボタンを無効化
history.forward();

//window.onload
$(function(){

	// 閉じる(サブウィンドウ)ボタン押下時処理
	$("#imgSubClose").click(function(){
		asjCloseSubWin();
	});
	// クリアボタン押下時処理
	$("#imgSubClear").click(function(){
	    //クッキー取得
	    asjLoadCookieData();
	    
	    //入力項目をクリア
	    $(".ClearTarget").val('');
	    
	    //検索結果無しメッセージをクリア
        $("#KensakuKekka").html("");
	});
	// 入力リセットボタン押下時処理
	$("#imgSubReset").click(function(){
	    document.frmMain.reset();
	});
	// 検索ボタン押下時処理
	$("#imgSubSearch").click(function(){
	    asjSearch(1);
	});
	// 再検索ボタン押下時処理
	$("#imgSearchAgain").click(function(){
		asjSearchAgain();
	});
	// 更新ボタン押下時処理
	$("#imgUpdate").click(function(){
		asjUpdate();
	});
	// 削除ボタン押下時処理
	$("#imgDelete").click(function(){
		asjDelete();
	});
	// 値指定、範囲指定切替時処理
	$(".Search_Condition_rdo_Code").click(function(){
	    var text_to
	    text_to = "#txt" + $(this).attr('name').substring(3) + "_To";
        switch ($(this).val()){
        case "1":
            $(text_to).attr('disabled','disabled');
            $(text_to).addClass('txtDisabled');
            $(text_to).val('');
            break;
        case "2":
            $(text_to).attr('disabled','');
            $(text_to).removeClass('txtDisabled');
            break;
        }
	});
	
	//コマンドボタン表示・非表示
	if ($("#hidKensakuFlg").val() == 1) {
		$("#imgUpdate").hide();
		$("#imgDelete").hide();
		cfOpenPopup("divKensaku");
	}
	if ($("#hidExistFlg").val() == 1) {
		$("#imgDelete").hide();
	}
	if (<%=Session("wk_ComType")%>==2 && <%=Session("wk_BrcCd")%>==0) {
		$("#imgSearchAgain").show();
	}else if (<%=apintDefault_ErrCd%>==0) {
		$("#imgSearchAgain").hide();
	}
	// クッキー取得
	asjLoadCookieData();
	
})
//=================================================
// クッキー取得処理
//=================================================
function asjLoadCookieData() {
var xValue;
	// 表示件数
	xValue = csGetCookie("selDisplayCount");
	if (xValue == "") {xValue = "5";}
	$("#selDisplayCount").val(xValue);
	// 営業所CD
	asjLoadCookieData_rdo("rdoEigyoshoCode",2)
	// 営業所名
	asjLoadCookieData_rdo("rdoEigyoshoName",4)
	// メール送信設定
	asjLoadCookieData_rdo("rdoSendMailConfig",3)
}

//=================================================
// クッキー取得処理(ラジオボタン)
//=================================================
function asjLoadCookieData_rdo(jId,jMax){
var xValue
var xRdo
var re
	xValue = csGetCookie(jId);
	xRdo = "input[name=" + jId + "]";
    re = new RegExp("[1-" + jMax + "]");
	if (!re.test(xValue)){
		xValue = 1;
	}
	$("#" + jId + "_" + xValue).click();
}

//=================================================
// クッキー保存処理
//=================================================
function asjSaveCookieData() {
var xValue;
	// 表示件数
	xValue = $("#selDisplayCount").val();
	csSetCookie("selDisplayCount", xValue);
	// 営業所CD
	asjSetCookieData_rdo("rdoEigyoshoCode");
	// 営業所名称
	asjSetCookieData_rdo("rdoEigyoshoName");
	// メール送信設定
	asjSetCookieData_rdo("rdoSendMailConfig");
}

//=================================================
// クッキー保存処理(ラジオボタン)
//=================================================
function asjSetCookieData_rdo(jId){
	csSetCookie(jId, $("input[name=" + jId + "]:checked").val());
}

//=================================================
// 入力チェック
//=================================================
function asCheck(textBox,Name,chkIsBlank,chkZenkaku,chkIsNumeric,chkLength,chkSQL,ToHankaku,chkMailAdrs) {

    //全角文字から半角文字へ変換
    if (ToHankaku) {
        csFuncToHankaku(textBox)
    }

	//SQL文チェック(禁則文字チェック)
    if (chkSQL) {
	    csFuncChkSQL(textBox)
    }
    
    //必須チェック
    if (chkIsBlank) {
        if (!csFuncIsBlank(textBox,Name)){return false};    
    }

	//全角チェック
    if (chkZenkaku) {
	    if (!csFuncChkZenkaku(textBox)){return false};
    }

	//数値チェック
    if (chkIsNumeric) {
	    if (!csFuncIsNumeric(textBox)){return false};
    }

	//桁数チェック
    if (chkLength) {
	    if (!csFuncChkLength(textBox,textBox.maxLength)){return false};
    }
	//メールアドレスチェック
    if (chkMailAdrs) {
	    if (!csMailAddChk(textBox,Name)){return false};
    }
    
    return true;
}

//=================================================
// 入力チェック(FromTo)
//=================================================
function asCheckFromTo(textBoxFrom,textBoxTo) {

	//From
	if (!asCheck(textBoxFrom,"",false,false,true,false,false,true)){return false};
	
	//To
	if (!asCheck(textBoxTo,"",false,false,true,false,false,true)){return false};

	// 大小比較チェック
    if (!csFuncNumcompare(textBoxFrom,textBoxTo)) {return false};
    
    return true;
}

//=================================================
// 再検索
//=================================================
function asjSearchAgain() {
	$("#SelEigyoshoCd").val("");
	document.frmDummy.submit();
}

//=================================================
// 更新処理
//=================================================
function asjUpdate() {
	var xCnt
	xCnt=0
	//入力チェック
	for (xIdx=0;xIdx<=$("#hidCounter").val();xIdx++){
		//必須チェック
		if (document.getElementsByName("selHour")[xIdx].value=="" && document.getElementsByName("selMin")[xIdx].value=="" && $("input[name=txtMailAddress1]")[xIdx].value=="" && $("input[name=txtMailAddress2]")[xIdx].value=="") {
			//すべて空白はスルー
		} else if ($("input[name=txtMailAddress1]")[xIdx].value=="" && $("input[name=txtMailAddress2]")[xIdx].value!="") {
			//ﾒｰﾙｱﾄﾞﾚｽ2が入力されていてﾒｰﾙｱﾄﾞﾚｽ1が空白のとき
			if (!csFuncIsBlank($("input[name=txtMailAddress1]")[xIdx],"送信先ﾒｰﾙｱﾄﾞﾚｽ")){return false};
		} else if (true) {
			//空白チェック
			if (!csFuncIsBlank(document.getElementsByName("selHour")[xIdx],"ﾒｰﾙ送信時間帯")){return false};
			if (!csFuncIsBlank(document.getElementsByName("selMin")[xIdx],"ﾒｰﾙ送信時間帯")){return false};
			if (!csFuncIsBlank($("input[name=txtMailAddress1]")[xIdx],"送信先ﾒｰﾙｱﾄﾞﾚｽ")){return false};
			//送信時間可否チェック
			if (document.getElementsByName("selHour")[xIdx].value!="" && document.getElementsByName("selMin")[xIdx].value!="") {
				if ((document.getElementsByName("selHour")[xIdx].value+document.getElementsByName("selMin")[xIdx].value)>="0530" && (document.getElementsByName("selHour")[xIdx].value+document.getElementsByName("selMin")[xIdx].value)<="0630"){
					alert("05:30～06:30は設定できません");
					return false;
				}
			}
			//送信先メールアドレス
			if ($("input[name=txtMailAddress1]")[xIdx].value!="") {
				if (!asCheck($("input[name=txtMailAddress1]")[xIdx],"送信先ﾒｰﾙｱﾄﾞﾚｽ",false,false,false,true,true,false,true)){return false};
			}
			//副送信先メールアドレス
			if ($("input[name=txtMailAddress2]")[xIdx].value!="") {
				if (!asCheck($("input[name=txtMailAddress2]")[xIdx],"副送信先ﾒｰﾙｱﾄﾞﾚｽ",false,false,false,true,true,false,true)){return false};
			}
			xCnt++
		}
	}
	//登録件数0
	if (xCnt==0) {
		alert(MSG_ERR007.replace("{0}","更新"));
		return false;
	}
	//確認メッセージ
	if (!confirm("更新処理を行います。よろしいですか？")){
		return;
	}
	$("#SelEigyoshoCd").val("<%=apintEigyoshoCd%>");
    $("#hidPhase").val("<%=P_CON_PHASE_UPDATE%>");
	document.frmMain.submit();
}

//=================================================
// 削除処理
//=================================================
function asjDelete() {
    //確認メッセージ
    if (!confirm("削除処理を行います。よろしいですか？")){
        return;
    }
	$("#SelEigyoshoCd").val("<%=apintEigyoshoCd%>");
    $("#hidPhase").val("<%=P_CON_PHASE_DELETE%>");
	document.frmMain.submit();
}

//=================================================
// 検索処理
//=================================================
function asjSearch(vPage) {
    var jRcdNumber; //レコードナンバー
    var jCheckedCode
	
	//入力チェック
    //営業所CD
    if(!asCheckFromTo(document.frmMain.txtEigyoshoCode_From,document.frmMain.txtEigyoshoCode_To)){return false};

	//営業所名称
	if (!asCheck(document.frmMain.txtEigyoshoName,"営業所名称",false,false,false,false,true,false)){return false};
	
    //レコードナンバー設定
    jRcdNumber = $("#selDisplayCount").val() * (vPage - 2);
    
    jCheckedCode = $("#hid_CheckedCode").val();
    
    //明細クリア
    $("#KensakuKekka").html("");
    
    //検索実行
	$("#KensakuKekka").load(
		"ajax.asp",
		{processing				:<%= P_CON_PHASE_SELECT %>								//処理
		,DisplayCount			:$("#selDisplayCount").val()							//表示件数
		,EigyoshoCode_From		:$('#txtEigyoshoCode_From').val()						//営業所CD_From
		,EigyoshoCode_To		:$('#txtEigyoshoCode_To').val()							//営業所CD_To
		,EigyoshoCodeType		:$("input[name='rdoEigyoshoCode']:checked").val()		//営業所CD_Type
		,EigyoshoName			:EscapeSJIS($("#txtEigyoshoName").val())				//営業所名称
		,EigyoshoNameType		:$("input[name='rdoEigyoshoName']:checked").val()		//営業所名称_Type
		,SendMailConfig			:$("input[name='rdoSendMailConfig']:checked").val()		//メール送信設定
		,RcdNumber				:jRcdNumber												//レコードナンバー
		}
		,function(responseText, status, XMLHttpRequest) {
			if (!asjCallBack(status)){return;}}
		);
    //クッキー保存
   	asjSaveCookieData();
   	
	//検索条件と結果を表示切替
    $("#divKensakuKekka").show();
}
function asjOpenMeisai(vEigyoshoCd){
	$("#SelEigyoshoCd").val(vEigyoshoCd);
	document.frmMain.submit();
}

//=================================================
// 営業所検索画面クローズ
//=================================================
function asjCloseSubWin(){
	cfClosePopup();
}

//=================================================
// コールバック
//=================================================
function asjCallBack(status) {
	if (status == "success") {
		// 通信成功
		return true;
	} else {
		// 通信失敗
		alert("非同期通信に失敗しました");
		return false;
	}
}

-->
</script>
<%
End Sub
%>
