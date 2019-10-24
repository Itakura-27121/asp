<%
'************************************************************************
'*  ファイル名: common_js.asp
'*  機能概要　: 共通処理
'*  備考　　　:
'*  更新履歴　: Rev11.6.10 新規作成 by 田坂
'************************************************************************
'************************************************************************
' 定数定義
'************************************************************************
CONST P_CON_TITLE = "分析グループマスタ"    'プログラム名
CONST P_CON_PROGRAM_ID = "TMFI10"           'プログラムID

CONST P_CON_PHASE_DISPLAY_LIST = 0  'リスト画面表示
CONST P_CON_PHASE_INSERT = 1        '登録処理
CONST P_CON_PHASE_UPDATE = 2        '更新処理
CONST P_CON_PHASE_DELETE = 3        '削除処理
CONST P_CON_PHASE_SELECT = 4        '検索処理
CONST P_CON_PHASE_INSERT_CHECK = 5  '登録チェック処理
CONST P_CON_PHASE_UPDATE_CHECK = 6  '更新チェック処理

'************************************************************************
'*	関数名	  : asCreateJavascript
'*	機能概要  : JavaScript関数生成
'*  引数　　　: 無し
'*	備考	  :
'*	更新履歴  : Rev11.6.10 新規作成 by 田坂
'************************************************************************
Sub asCreateJavascript()
    Call csGetCookie
    Call csSetCookie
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

//=================================================
// 画面ロード時
//=================================================
$(function() {
    //リスト画面表示
    asjlistUpdate()

    //検索結果画面非表示
    $("#divKensakuKekka").hide()
        
//------------------------------------------------
// グループ追加ボタン押下時処理
//------------------------------------------------
    $("#imgAddGroup").live("click", function(){
        //クリア
        $(".insertcheck").html("");
        $("#txt_Touroku_AnalysisGroupCode").val("");
        $("#txt_Touroku_AnalysisGroupName").val("");
        
		cfOpenPopup("divTouroku");
	});	
	
//------------------------------------------------
// 登録ボタン押下時処理
//------------------------------------------------
	$("#imgRegistration").click(function(){
	    asjInsert();
	    asjlistUpdate();
	});

//------------------------------------------------
// 削除ボタン押下時処理
//------------------------------------------------
	$("#imgSubDelete").click(function(){
		asjDelete();
	    asjlistUpdate();
	});

//------------------------------------------------
// 更新ボタン押下時処理
//------------------------------------------------
	$("#imgSubUpdate").click(function(){
		asjUpdate();
	    asjlistUpdate();
	});

//------------------------------------------------
// クリアボタン押下時処理
//------------------------------------------------
	$("#imgClear").click(function(){
	    //クッキー取得
	    asjLoadCookieData();
	    
	    //入力項目をクリア
	    $(".ClearTarget").val('');
	    
	    //検索結果無しメッセージをクリア
        $("#KensakuKekkaTenpo").html("");
	});
	
//------------------------------------------------
// 検索ボタン押下時処理
//------------------------------------------------
	$("#imgSearch").click(function(){
	    //検索処理
	    asjSearch(1);
	});

//------------------------------------------------
// 再検索ボタン押下時処理
//------------------------------------------------
    $("#imgSearchAgain").live("click", function(){
	    //検索条件と結果を表示切替
        $(".Kensaku").toggle()
    });

//------------------------------------------------
// 業態、地区チェック時処理
//------------------------------------------------
    //全チェック
    $("input[name='chkSelectAll']").live("click", function(){
        var jchecked
        jchecked = $(this).attr("checked");
        
        $("." + $(this).val()).each(function() {
            if (jchecked != $(this).attr("checked")){
                $(this).attr("checked", jchecked);

//ここから・・・下の選択チェック時処理と同じ。関数化の方法が不明の為、コピペ
                var jArray
                if ($(this).attr("checked")){
                    if ($("#hid_CheckedCode").val() == ""){
                        jArray = new Array($(this).val());
                    }else{
                        jArray = $("#hid_CheckedCode").val().split(",");
                        jArray.push($(this).val());
                    }
                }else{
                    jArray = $("#hid_CheckedCode").val().split(",");
                    for(i = jArray.length - 1; i >= 0; i--){
                        if(jArray[i] == $(this).val()){
                            jArray.splice(i,1);
                        }
                    }
                }
                $("#hid_CheckedCode").val(jArray.join(","));
//ここまで
            }
		});
    });
    
//------------------------------------------------
// 選択チェック時処理
//------------------------------------------------
    $("input[name='chkSelect']").live("click", function(){
        var jArray
        if ($(this).attr("checked")){
            if ($("#hid_CheckedCode").val() == ""){
                jArray = new Array($(this).val());
            }else{
                jArray = $("#hid_CheckedCode").val().split(",");
                jArray.push($(this).val());
            }
        }else{
            jArray = $("#hid_CheckedCode").val().split(",");
            for(i = jArray.length - 1; i >= 0; i--){
                if(jArray[i] == $(this).val()){
                    jArray.splice(i,1);
                }
            }
        }
        $("#hid_CheckedCode").val(jArray.join(","));
    });
    
//------------------------------------------------
// 値指定、範囲指定切替時処理
//------------------------------------------------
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

//------------------------------------------------
// 閉じる(サブウィンドウ)ボタン押下時処理
//------------------------------------------------
	$(".btnSubClose").click(function(){
        asjlistUpdate();

	    cfClosePopup();
	});

//------------------------------------------------
// クッキー取得
//------------------------------------------------
	asjLoadCookieData();
	
})

//=================================================
// 検索画面表示
//=================================================
function asjOpenKensaku(vAnalysisGroupCode,vAnalysisGroupName){
    $("#txt_Kensaku_AnalysisGroupCode").text(vAnalysisGroupCode);
    $("#txt_Kensaku_AnalysisGroupName").val(vAnalysisGroupName);
    $("#divKensakuJouken").show()
    $("#divKensakuKekka").hide()
    $("#hid_Kensaku_AnalysisGroupName").val(vAnalysisGroupName);

    //クリア
    $(".updatecheck").html("");
    $("#hid_CheckedCode").val("");

	cfOpenPopup("divKensaku");
}

//=================================================
// 階層表示非表示
//=================================================
function asjHierarchy(vGroup){
    $(".Hierarchy" + vGroup).toggle()
    if ($(".Hierarchy" + vGroup).is(':visible')){
        $("#imgOpenHierarchy" + vGroup).attr("src","<%= G_CON_IMG_BTN_MINIMIZE %>");
        $("#imgOpenHierarchy" + vGroup).attr("alt","階層閉じる");
    }else{
        $("#imgOpenHierarchy" + vGroup).attr("src","<%= G_CON_IMG_BTN_MAXIMIZE %>");
        $("#imgOpenHierarchy" + vGroup).attr("alt","階層開く");
    }
}

//=================================================
// 入力チェック
//=================================================
function asCheck(textBox,Name,chkIsBlank,chkZenkaku,chkIsNumeric,chkLength,chkSQL,ToHankaku) {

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
// 登録処理
//=================================================
function asjInsert() {
	//入力チェック
	//分析グループコード
	if (!asCheck(frmMain.txt_Touroku_AnalysisGroupCode,"分析グループコード",true,true,true,true,false,false)){return false};
	
	//分析グループ名称
	if (!asCheck(frmMain.txt_Touroku_AnalysisGroupName,"分析グループ名称",true,false,false,true,true,false)){return false};

    //既存データの存在チェック
	$(".insertcheck").load("ajax.asp",
	                       {processing          :"<%= P_CON_PHASE_INSERT_CHECK %>"
	                       ,AnalysisGroupCode: $("#txt_Touroku_AnalysisGroupCode").val()
	                       }
    ,function(responseText, status, XMLHttpRequest) {
        if (!asjCallBack(responseText,status)){
            return;
        }
        if (responseText.indexOf("<span") != -1) {
        } else {
            //確認メッセージ
            if (!confirm(MSG_COMF002)){
                return;
            }
            //登録実行
            $("#divDummy").load("ajax.asp",
                                   {processing          :"<%= P_CON_PHASE_INSERT %>"
                                   ,AnalysisGroupCode: $("#txt_Touroku_AnalysisGroupCode").val()
                                   ,AnalysisGroupName: EscapeSJIS($("#txt_Touroku_AnalysisGroupName").val())
                                    }
                                ,function(responseText, status, XMLHttpRequest) {
                                     if (!asjCallBack(responseText,status)){
                                         return;
                                     }
                                 }
                               );
            //リスト画面更新
            asjlistUpdate();

            //検索画面表示
            asjOpenKensaku($("#txt_Touroku_AnalysisGroupCode").val(),$("#txt_Touroku_AnalysisGroupName").val());
                }
	}
	);
	                        
}

//=================================================
// 更新処理
//=================================================
function asjUpdate() {
	//入力チェック
	//分析グループ名称
	if (!asCheck(frmMain.txt_Kensaku_AnalysisGroupName,"分析グループ名称",true,false,false,true,true,false)){return false};

    //既存データの存在チェック
	$(".updatecheck").load("ajax.asp",
	                       {processing          :"<%= P_CON_PHASE_UPDATE_CHECK %>"
	                       ,AnalysisGroupCode: $("#txt_Kensaku_AnalysisGroupCode").text()
	                       }
                           ,function(responseText, status, XMLHttpRequest) {
                               if (!asjCallBack(responseText,status)){
                                   return;
                               }
                               if (responseText.indexOf("<span") != -1) {
                               } else {


                                    //確認メッセージ
                                    if (!confirm(MSG_COMF003)){
                                        return;
                                    }

    
                                    //更新実行
	                                $("#divDummy").load("ajax.asp",
	                                                       {processing          :"<%= P_CON_PHASE_UPDATE %>"                            //処理
	                                                       ,AnalysisGroupCode   :$("#txt_Kensaku_AnalysisGroupCode").text()             //分析グループコード
	                                                       ,AnalysisGroupName   :EscapeSJIS($("#txt_Kensaku_AnalysisGroupName").val())  //分析グループ名称
	                                                       ,DeleteStoreCD       :$("#hid_DeleteCode").val()                             //削除対象店舗CD
	                                                       ,InsertStoreCD       :$("#hid_CheckedCode").val()                            //挿入対象店舗CD
	                                                        }
                                                        ,function(responseText, status, XMLHttpRequest) {
                                                             if (!asjCallBack(responseText,status)){
                                                                 return;
                                                             }
                                                         }
	                                                   );





                                    $(".btnSubClose").click();
                               }
                           }
	                      );


}

//=================================================
// 削除処理
//=================================================
function asjDelete() {
    //確認メッセージ
    if (!confirm(MSG_COMF004)){
        return;
    }
    
	$("#divDummy").load("ajax.asp",
	                       {processing          :"<%= P_CON_PHASE_DELETE %>"                //処理
	                       ,AnalysisGroupCode   :$("#txt_Kensaku_AnalysisGroupCode").text() //分析グループコード
	                        }
                        ,function(responseText, status, XMLHttpRequest) {
                             if (!asjCallBack(responseText,status)){
                                 return;
                             }
                         }
	                   );
    $(".btnSubClose").click();
}

//=================================================
// 検索処理
//=================================================
function asjSearch(vPage) {
    var jRcdNumber; //レコードナンバー
    var jCheckedCode

    ///////////////////////////////
	//入力チェック
    ///////////////////////////////
	//分析グループ名称
	if (!asCheck(frmMain.txt_Kensaku_AnalysisGroupName,"分析グループ名称",true,false,false,true,true,false)){return false};

    //業態CD
    if(!asCheckFromTo(frmMain.txtCategoryCode_From,frmMain.txtCategoryCode_To)){return false};

	//業態名称
	if (!asCheck(frmMain.txtCategoryName,"業態名称",false,false,false,false,true,false)){return false};

    //地区CD
    if(!asCheckFromTo(frmMain.txtAreaCode_From,frmMain.txtAreaCode_To)){return false};

	//地区名称
	if (!asCheck(frmMain.txtAreaName,"地区名称",false,false,false,false,true,false)){return false};

    //店舗CD
    if(!asCheckFromTo(frmMain.txtStoreCode_From,frmMain.txtStoreCode_To)){return false};

	//店舗名称
	if (!asCheck(frmMain.txtStoreName,"店舗名称",false,false,false,false,true,false)){return false};

    //坪数
    if(!asCheckFromTo(frmMain.txtFloorSpace_From,frmMain.txtFloorSpace_To)){return false};

    //席数
    if(!asCheckFromTo(frmMain.txtSeats_From,frmMain.txtSeats_To)){return false};

    ///////////////////////////////
	//検索処理
    ///////////////////////////////
    //レコードナンバー設定
    jRcdNumber = $("#selDisplayCount").val() * (vPage - 2);
    
    jCheckedCode = $("#hid_CheckedCode").val();
    
    //明細クリア
    $("#KensakuKekkaTenpo").html("");
    
    //検索実行
	$("#KensakuKekkaTenpo").load("ajax.asp",
	                            {processing                  :<%= P_CON_PHASE_SELECT %>                          //処理
	                            ,AnalysisGroupCode           :$("#txt_Kensaku_AnalysisGroupCode").text()         //分析グループコード
	                            ,DisplayCount                :$("#selDisplayCount").val()                        //表示件数
	                            ,SortOrder                   :$("input[name='rdoSortOrder']:checked").val()      //表示順
	                            ,CategoryCode_From           :$("#txtCategoryCode_From").val()                   //業態CD_From
	                            ,CategoryCode_To             :$("#txtCategoryCode_To").val()                     //業態CD_To
	                            ,CategoryCode_SearchMethod   :$("input[name='rdoCategoryCode']:checked").val()   //業態CD_指定方法
	                            ,CategoryName                :EscapeSJIS($("#txtCategoryName").val())            //業態名称
	                            ,CategoryName_SearchMethod   :$("input[name='rdoCategoryName']:checked").val()   //業態名称_指定方法
	                            ,AreaCode_From               :$("#txtAreaCode_From").val()                       //地区CD_From
	                            ,AreaCode_To                 :$("#txtAreaCode_To").val()                         //地区CD_To
	                            ,AreaCode_SearchMethod       :$("input[name='rdoAreaCode']:checked").val()       //地区CD_指定方法
	                            ,AreaName                    :EscapeSJIS($("#txtAreaName").val())                //地区名称
	                            ,AreaName_SearchMethod       :$("input[name='rdoAreaName']:checked").val()       //地区名称_指定方法
	                            ,StoreCode_From              :$("#txtStoreCode_From").val()                      //店舗CD_From
	                            ,StoreCode_To                :$("#txtStoreCode_To").val()                        //店舗CD_To
	                            ,StoreCode_SearchMethod      :$("input[name='rdoStoreCode']:checked").val()      //店舗CD_指定方法
	                            ,StoreName                   :EscapeSJIS($("#txtStoreName").val())               //店舗名称
	                            ,StoreName_SearchMethod      :$("input[name='rdoStoreName']:checked").val()      //店舗名称_指定方法
	                            ,FloorSpace_From             :$("#txtFloorSpace_From").val()                     //坪数_From
	                            ,FloorSpace_To               :$("#txtFloorSpace_To").val()                       //坪数_To
	                            ,Seats_From                  :$("#txtSeats_From").val()                          //席数_From
	                            ,Seats_To                    :$("#txtSeats_To").val()                            //席数_To
	                            ,SetStore                    :$("input[name='rdoSetStore']:checked").val()       //設定店舗
	                            ,RcdNumber                   :jRcdNumber                                         //レコードナンバー
	                            ,CheckedCode                 :jCheckedCode                                       //チェック済み店舗コード
	                             }
                                ,function(responseText, status, XMLHttpRequest) {
                                     if (!asjCallBack(responseText,status)){
                                         return;
                                     }
                                     if (responseText.indexOf("<% = MSG_INF007 %>") == -1) {
                                         $("#divKensakuJouken").hide();
                                     }
                                 }
	                            );
    //クッキー保存
   	asjSaveCookieData();
   	
	//検索条件と結果を表示切替
    $("#divKensakuKekka").show()
}

//=================================================
// クッキー取得処理
//=================================================
function asjLoadCookieData() {
var xValue;
	// 表示件数
	xValue = csGetCookie("selDisplayCount");
	if (xValue == "") {
		xValue = "5";
	}
	$("#selDisplayCount").val(xValue);
	
	// 表示順
	asjLoadCookieData_rdo("rdoSortOrder",3)
	
	// 業態CDタイプ
	asjLoadCookieData_rdo("rdoCategoryCode",2)
	
	// 業態名称タイプ
	asjLoadCookieData_rdo("rdoCategoryName",4)
	
	// 地区CDタイプ
	asjLoadCookieData_rdo("rdoAreaCode",2)
	
	// 地区名称タイプ
	asjLoadCookieData_rdo("rdoAreaName",4)
	
	// 店舗CDタイプ
	asjLoadCookieData_rdo("rdoStoreCode",2)
	
	// 店舗名称タイプ
	asjLoadCookieData_rdo("rdoStoreName",4)
	
	// 設定店舗
	asjLoadCookieData_rdo("rdoSetStore",3)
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
	
	// 表示順
	asjSetCookieData_rdo("rdoSortOrder");
	
	// 業態CDタイプ
	asjSetCookieData_rdo("rdoCategoryCode");
	
	// 業態名称タイプ
	asjSetCookieData_rdo("rdoCategoryName");
	
	// 地区CDタイプ
	asjSetCookieData_rdo("rdoAreaCode");
	
	// 地区名称タイプ
	asjSetCookieData_rdo("rdoAreaName");
	
	// 店舗CDタイプ
	asjSetCookieData_rdo("rdoStoreCode");
	
	// 店舗名称タイプ
	asjSetCookieData_rdo("rdoStoreName");
	
	// 設定店舗
	asjSetCookieData_rdo("rdoSetStore");
}

//=================================================
// クッキー保存処理(ラジオボタン)
//=================================================
function asjSetCookieData_rdo(jId){
	csSetCookie(jId, $("input[name=" + jId + "]:checked").val());
}

//=================================================
// リスト表示
//=================================================
function asjlistUpdate(){
	$("#divlist").load("ajax.asp"
	                   ,{processing : <%= P_CON_PHASE_DISPLAY_LIST %>   //処理
	                    }
                       ,function(responseText, status, XMLHttpRequest) {
                            if (!asjCallBack(responseText,status)){
                                return;
                            }
                        }
	                  );
}

//=================================================
// コールバック
//=================================================
function asjCallBack(text,status) {
	//Ajax用セッションタイムアウトチェック
	if (!csSessionCheck_Ajax(text)) {
	    return;
	}

	if (status == "success") {
		// 通信成功
		return true;
	} else {
		// 通信失敗
		alert(MSG_ERR010);
		return false;
	}
}

-->
</script>
<%
End Sub
%>