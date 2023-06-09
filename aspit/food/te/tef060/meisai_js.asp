<!-- meisai_js.asp -->
<%
'************************************************************************
'*	ファイル名  : meisai_js.asp
'*  機能概要    : 明細画面のJavaScript関数
'*  備考        :
'*  更新履歴    : Rev 11.12.13 新規作成 by 神田
'*              : Rev 12.6.13  FL管理表からの遷移を追加 by 神田
'*              : Rev 12.9.14  新勤怠4次フェーズ対応 by 神田
'*              : Rev 13.10.4  シフト入力マス点滅制御Ver修正対応 by tamura
'*              : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*              : Rev 15.1.16 勤怠シフト改修５次 by 内田
'*              : Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No12 by 吉村
'*              : Rev 23.5.24  V2A9-419 iOS16・Android12対応（s-1161） by 川上
'************************************************************************
%>

<%
Sub asJavaScript_Meisai()
'************************************************************************
'*  関数名      : Sub asJavaScript_Meisai()
'*  機能概要    : 明細部のJavaScript関数
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 11.12.13 新規作成 by 神田
'*              : Rev 13.10.4  シフト入力マス点滅制御Ver修正対応 by tamura
'*              : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*              : Rev 15.1.16 勤怠シフト改修５次 by 内田
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No12 by 吉村
'************************************************************************
Dim xRow
Dim xCol2
Dim xCol

	Call cfFmtPoint()
	Call csRoundNumber()
%>
<script Language="JavaScript">
<!--

history.forward();
//シフトパターンリストデータ
var apShiftPatternData;

// シフトパターン
var P_CON_SHIFTPATTERN_DISPLAYSETTING		= "1"	//1:表示制御条件加味

//実労働時間による勤務時間自動ｾｯﾄﾌﾗｸﾞ判定
var P_CON_JUDGE_OFF = 0         //行わない
var P_CON_JUDGE_ON  = 1         //行う
var P_CON_JUDGE_OFF_CHANGE = 2  //複写元先切替時[判定行わない]

/*************************
　読込時処理
*************************/

$(function () {

/**画面表示処理**/

	//戻る画像が存在する場合は、"期間シフト入力"のリンクを非表示
	if ($('#imgBackToPreURL').length){
		$('#idLinkWeekShift').hide();
	}

	//空白divの縦幅設定
	$('#divShukeiTblNull').height( $('#idTblShuukei').height() );


	//①.検索部の社員名を表示
	$("#idSyainNm").text("<%=apstrSyainNm%>")

	//②申請・予定表示切替
	if (document.frmTime.chkShinseiYotei.value=='0'){
		//非表示にする
		$('.trField_Time_ShinseiYotei').hide();
	}

	//③スクロールDIV・テーブルセット
	//スクロールテーブルの横・縦幅セット
	asSetScrollDivPosition();
	//ポジションセット
	asSetScrollTablePosition();
	//集計テーブル横幅固定
	if ($('#idTblShuukei').length){
		$('#idTblShuukei').width($('#idTblShuukei').width());
	}
	//合計セル横幅固定
	if ($('#idLeftTotalHeader').length){
		$('#idLeftTotalHeader').width($('#idLeftTotalHeader').width());
	}
	if ($('#idRightTotalHeader').length){
		$('#idRightTotalHeader').width($('#idRightTotalHeader').width());
	}

	//④労働時間の表示セット
	asSetMeisaiOnLoad_RoudouTime()

	//⑤入替用変数のリセット
	document.frmTime.hidChangeMotoCode.value = ""	//入替元社員CD
	document.frmTime.hidChangeMotoDate.value = ""	//入替元年月日
	document.frmTime.hidChangeSakiCode.value = ""	//入替先社員CD
	document.frmTime.hidChangeMotoDateCopyTo.value = ""	//入替元年月日(複写先)

	//⑥人件費予算/予測,必要合計人数表示切替
	asSetShukeiTableMiniMaxize_Default();
    asSetTotalTableMiniMaxize_Default();
    
	//⑦一番下までスクロール
<%	If CStr(aplngChangeMotoCode) <> "" And CStr(aplngChangeSakiCode) <> "" Then%>
		//従業員入替時
		asScrollBottomMeisaiDataTable();
<%	End If%>
	if ( $('#idShainAddSearchDisplayFlg').val() == 1 ){
		//従業員追加の場合
		asScrollBottomMeisaiDataTable();
		//従業員追加フラグをリセット
		$('#idShainAddSearchDisplayFlg').val('');
	}

	//⑧検索ﾎﾞﾀﾝ・メール送信ﾎﾞﾀﾝ・更新ﾎﾞﾀﾝ・戻るﾎﾞﾀﾝ表示
	$('#imgSearch').show();
	$('#imgUpdate').show();
	$('#imgBackToPreURL').show();


/**ボタンイベント設定**/
	//再計算ボタン
	$('#idImgReCaluculationBtn').click(function (){

		var jRow
		//入力ﾁｪｯｸ
		for(jRow=0; jRow<=document.frmTime.hidMaxRow.value; jRow++){
			if (afCheckKinmuKubun(jRow)==false){return false;}
		}

		//24時間ﾁｪｯｸ
		if (afCheck24HourAll()==false){return false;}

		//再計算処理
		afKeisanNinzu();
	});

	//シフトパターンリスト作成
	asLoadShiftPattern();
	
	//■明細表示制御部(始)
	//明細項目表示・非表示制御処理
	var xCol;
	var xIdx;
	var xTbl_InfoHeaderWidth;
	var xDivMeisai_DataWidth;
	var xTbl_InfoDataWidth;
	var xDivMeisai_HeaderWidth;
	var xDivMeisai_TimeWidth;
	var xTotalMeisaiWidth      = 0;
	var xWidth = 0;
	
	<%' 全項目表示ボタン押下時処理 %>
	$("#idImgAllItemShow").click(function(){
		<%' 再表示を行う前のサイズを保持%>
		xTotalMeisaiWidth      = 0;
		xTbl_InfoHeaderWidth   = $("#tbl_InfoHeader").width();
		xDivMeisai_DataWidth   = $("#divMeisai_Data").width();
		xTbl_InfoDataWidth     = $("#tbl_InfoData").width();
		xDivMeisai_HeaderWidth = $("#divMeisai_Header").width();
		xDivMeisai_TimeWidth   = $("#divMeisai_Time").width();
		
		<%' 項目の再表示および項目のサイズを取得%>
		for(xIdx =0; xIdx < <%=P_CON_MEISAI_DISP_CONTROL_ITEM_COUNT%>; xIdx++){
			if($("#idHeaderClosable" + xIdx).css('display') == 'none'){
				xTotalMeisaiWidth = xTotalMeisaiWidth + asjToggleMeisaiItem(xIdx, true);
			}
		}
		
		<%' 再表示があった場合のみリサイズ処理を行う%>
		if(xTotalMeisaiWidth > 0){
			asjResizeMeisai(xTotalMeisaiWidth,true,xTbl_InfoHeaderWidth,xDivMeisai_DataWidth,xTbl_InfoDataWidth,xDivMeisai_HeaderWidth,xDivMeisai_TimeWidth);
		}
	});
	
	<%' 表示・非表示制御できる項目分ループ%>
	for(xIdx =0; xIdx < <%=P_CON_MEISAI_DISP_CONTROL_ITEM_COUNT%>; xIdx++){
	<%' 初期表示制御処理%>
		<%' ヘッダー項目表示制御%>
		$("#idHeaderClosable" + xIdx).toggle(asjGetColumnHideInfo(xIdx));

		<%' 明細項目表示制御%>
		<%' 明細項目ID取得%>
		xId = asjGetMeisaiId(xIdx)
		
		<%' 行数分ループして制御%>
		for(xCol =0; xCol < $("#idHiddenMeisaiRow").val(); xCol++){
			$("#" + xId + xCol).toggle(asjGetColumnHideInfo(xIdx));
		}
	}
	
	for(xCol =0; xCol < <%=P_CON_MEISAI_DISP_CONTROL_ITEM_COUNT%>; xCol++){
		<%' 明細閉じるボタン押下時処理 %>
		var xFuncId = "imgMeisaiItemClose" + xCol;
		$("#" + xFuncId).click((function(xColIdx) {
			return function(){
				<%' 項目の再表示および項目のサイズを取得%>
				xTbl_InfoHeaderWidth   = $("#tbl_InfoHeader").width();
				xDivMeisai_DataWidth   = $("#divMeisai_Data").width();
				xTbl_InfoDataWidth     = $("#tbl_InfoData").width();
				xDivMeisai_HeaderWidth = $("#divMeisai_Header").width();
				xDivMeisai_TimeWidth   = $("#divMeisai_Time").width();
				<%' 項目の再表示および項目のサイズを取得%>
				xTotalMeisaiWidth = asjToggleMeisaiItem(xColIdx, false);
				<%' 明細部サイズ変更%>
				asjResizeMeisai(xTotalMeisaiWidth,false,xTbl_InfoHeaderWidth,xDivMeisai_DataWidth,xTbl_InfoDataWidth,xDivMeisai_HeaderWidth,xDivMeisai_TimeWidth);
			};
		}).call(this, xCol));
	}
	
	<%' 初期表示サイズ変更処理%>
	xTbl_InfoHeaderWidth   = $("#tbl_InfoHeader").width();
	xDivMeisai_DataWidth   = $("#divMeisai_Data").width();
	xTbl_InfoDataWidth     = $("#tbl_InfoData").width();
	xDivMeisai_HeaderWidth = $("#divMeisai_Header").width();
	xDivMeisai_TimeWidth   = $("#divMeisai_Time").width();
	
	<%' 非表示の項目分、幅を小さくする%>
	for (xCol = 0; xCol < <%=P_CON_MEISAI_DISP_CONTROL_ITEM_COUNT%>; xCol++){
		if(!asjGetColumnHideInfo(xCol)){
			xWidth = xWidth + asjGetItemWidth(xCol);
		}
	}
	<%' 再表示があった場合のみリサイズ処理を行う%>
	if(xWidth > 0){
		$("#tbl_InfoHeader").width(xTbl_InfoHeaderWidth - xWidth);		//明細左上
		$("#divMeisai_Data").width(xDivMeisai_DataWidth - xWidth);		//明細左
		$("#tbl_InfoData").width(xTbl_InfoDataWidth - xWidth);			//明細左下
		$("#divMeisai_Header").width(xDivMeisai_HeaderWidth + xWidth);	//明細右上
		$("#divMeisai_Time").width(xDivMeisai_TimeWidth + xWidth);		//明細右下
	}
	//■明細表示制御部(終)

	//windowのリサイズ時処理
	$(window).resize(function(){
		asSetScrollDivPosition();
	});

	asSetScrollDivPosition();
	
	//処理のタイミング依存でレイアウトが正しくならないケースがあったので、1秒待つ
	setTimeout(function() {
		asSetScrollTablePosition(true);
	}, 1000);

})


/*************************
　画面読込時処理
*************************/

<%'
'************************************************************************
'*  JS関数名    : asSetMeisaiOnLoad_RoudouTime
'*  機能概要    : 画面読込時、労働時間、従業員追加画像の表示セット
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 14.9.22 勤怠シフト改修三次 by 内田
'************************************************************************
%>
function asSetMeisaiOnLoad_RoudouTime(){

	var jRow;
	var jHtml = '';
    var jRowNoTo;   //複写先の行番号
    var jCol
    var jCelObjct;      //実労働セル
    var jDefaultObjct;  //複写先実労働セル
    var jIsOuen;        //true:応援データあり false:応援データなし
    var jCelText;
    var jOtherKinmuKubun;
    var jShinseiKbn;
    var jIdx;
    var jShinseiOuenFlg;
    var jYoteiObjct     //申請セル

	for(jRow=0; jRow<=document.frmTime.hidMaxRow.value; jRow++){
		jCelText = $('#hidCellText' + jRow).val();
		//労働画像の表示非表示処理
		if ($('#idHidAutoYoteiKubunFlg' + jRow).length){
			if ($('#idHidAutoYoteiKubunFlg' + jRow).val()=='0'){
			    //自店舗通常申請ﾃﾞｰﾀ無し
			    if ($('#idTime' + jRow).length){
				    if ($('#idTimeRoudouImage' + jRow).length > 0){
				    //労働画像有り
					    if (jCelText.indexOf('1') >= 0){
						    //自店舗ﾃﾞｰﾀが存在
					    }else{
					        //自店舗ﾃﾞｰﾀが存在しない
					        if (jCelText.indexOf('2') >= 0 || jCelText.indexOf('3') >= 0){
				                //応援データが存在する→画像なくす
				                $('#idTime' + jRow).html('　');
				            }else{
						        //応援データが存在しない
                                if ($('#hidShinseiKbn' + jRow).val()=='0'){
	                                //休暇申請ﾃﾞｰﾀ無し
			                        //画像有り→なくす
			                        $('#idTime' + jRow).html('　');
	                            }else{
	                                if($('#hidShinsei_OuenKbn' + jRow).val() != "0"){
		                                //休暇申請データが応援データの場合
			                            //画像有り→なくす
			                            $('#idTime' + jRow).html('　');
	                                }else{
	                                    //申請データが自店舗データの場合
	                                    jShinseiOuenFlg = false;
	                                    for(jIdx = 0; jIdx <= <%=P_CON_TIMECELL_COUNT %>; jIdx++){
	                                        jYoteiObjct = document.getElementsByName('hidYoteiCel' + jRow)[jIdx];
	                                        if (jYoteiObjct.value == '2'){
	                                            jShinseiOuenFlg = true;
	                                        }else if(jYoteiObjct.value == '1' || jYoteiObjct.value == '4'){
	                                            jShinseiOuenFlg = false;
	                                            break;
	                                        }
	                                    }
	                                    //部署が選択なしで他部署申請データを応援申請とし反映ボタン非表示(hidShinsei_OuenKbnでは自店舗として判定してしまうため)
	                                    if(jShinseiOuenFlg){
			                                //画像有り→なくす
			                                $('#idTime' + jRow).html('　');
	                                    }
	                                }
	                            }
		                    }
					    }
				    }
			    }
			}
		}
		
		//労働時間の再セット
		//全労働時間(自店舗・自部署・他店舗)が24時間の場合で、修正可能データがある場合は、強制的に0.00にする
		if ($('#hidRoudouTimeValue' + jRow).val()==24){
			if ($('#idTime' + jRow).text() != '　'){
				//労働時間項目に表示項目が存在する場合
				jHtml = '';
		        jHtml = jHtml + '<div style="text-align:center;margin-left:auto;margin-right:auto;">';
				jHtml = jHtml + '0.00';
		        jHtml = jHtml + ' <br /><img src="<%= G_CON_IMG_BTN_MEISAI_KAIJO %>" class="img_button" alt="自店舗情報が破棄されます" onclick="afAutoKinmuSet(' + jRow + ', 0);" id="idTimeKaijoImage' + jRow + '">';
		        jHtml = jHtml + '</div>';
				$('#idTime' + jRow).html(jHtml);
			}
		}

		if ($('#idTimeKaijoImage' + jRow).length > 0){
		    //解除ボタンが表示されている
		    if ($('#hidselBusyo').val() == 'NOSELECT' && (jCelText.indexOf('1') < 0 && jCelText.indexOf('2') >= 0)){
		        //他部署データのみ存在
		        $('#idTimeKaijoImage' + jRow).css('visibility','hidden');
		    }
		}else if ($('#idTimeRoudouImage' + jRow).length > 0){
		    //反映ボタンが表示されている
		    jOtherKinmuKubun = $('#hidOtherKinmuKubun' + jRow).val();
		    jShinseiKbn = $('#hidShinseiKbn' + jRow).val();
		    if (jOtherKinmuKubun != '' && jShinseiKbn != '0'){
		        //応援データ・申請あり
		        if (jOtherKinmuKubun != jShinseiKbn){
		            if(jOtherKinmuKubun.substr(0,1) != jShinseiKbn.substr(0,1)){
                        //画像有り→なくす
                        $('#idTime' + jRow).html('　');
		            }
                }		
            }		
		}

		//従業員入替画像の非表示処理
		var jCelText = $('#hidCellText' + jRow).val();
		if (jCelText.indexOf('2') >= 0 || jCelText.indexOf('3') >= 0){
			//他店舗・他部署ﾃﾞｰﾀが存在
			$('#imgShainChange' + jRow).css('visibility','hidden');
		}
		if ($('#hidOuen' + jRow).val()=='1' && $('#hidKinmuKubun' + jRow).val().indexOf('O') >= 0 && $('#hidKinmuKubun' + jRow).val()!='O2' ){
			//他店舗・他部署の休暇ﾃﾞｰﾀが存在
			$('#imgShainChange' + jRow).css('visibility','hidden');
		}
	}

}


/*************************
　画面表示用処理
*************************/

//スクロール処理
function asScrollTables() {

  $('#divMeisai_Header').scrollLeft($('#divMeisai_Time').scrollLeft());
  $('#divMeisai_Data').scrollTop($('#divMeisai_Time').scrollTop());
}

//スクロールテーブルの横・縦幅セット
function asSetScrollDivPosition(){

<%	If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
//※PCログインのみ処理をする

var jDocmentHeight = $(window).height();
var jDocmentWidth  = $(window).width();
var jTableTop    = $('#divMeisai_Data').position().top;
var jTableLeft   = $('#divMeisai_Header').position().left;
var jTableHeight = $("#tbl_InfoData").height();
var jScroll      = 16;
var jMarginBig   = 10;
var jMarginSmall = 1;
var jOverHeaderWidth = 364;
var jOverTimeWidth = 380;
var jDivDataHeight;	//ﾃﾞｰﾀﾃｰﾌﾞﾙ Height
var jDivTimeHeight;	//ﾀｲﾑﾃｰﾌﾞﾙ  Height
var jDivHeaderWidth;//ﾍｯﾀﾞﾃｰﾌﾞﾙ Width
var jDivTimeWidth;	//ﾀｲﾑﾃｰﾌﾞﾙ  Width

	//Height算出
	jDivHeight     = (jDocmentHeight - jTableTop) - jMarginBig - jScroll;
	jDivTimeHeight = (jDocmentHeight - jTableTop) - jMarginBig;
	if (jDivHeight > jTableHeight){
		//Div高さ > ﾃｰﾌﾞﾙ高さの場合
		jDivHeight     = jTableHeight + jMarginSmall;
		jDivTimeHeight = jTableHeight + jMarginSmall + jScroll;
	}
	//Width算出
	jDivHeaderWidth = (jDocmentWidth - jTableLeft) - jMarginBig - jScroll;
	jDivTimeWidth   = (jDocmentWidth - jTableLeft) - jMarginBig;

	//Heightセット
	$('#divMeisai_Data').css('height', jDivHeight + 'px');
	$('#divMeisai_Time').css('height', jDivTimeHeight + 'px');
	//Widthセット
	if(jDivHeaderWidth >=0){
	    $('#divMeisai_Header').css('width', jDivHeaderWidth + 'px');
	    $('#divMeisai_Time').css('width', jDivTimeWidth + 'px');
	}else{
	    //左下の項目部分が画面からはみ出した場合は固定幅で表示
	    $('#divMeisai_Header').css('width', jOverHeaderWidth + 'px');
	    $('#divMeisai_Time').css('width', jOverTimeWidth + 'px');
	}

<%	End If%>
}

//テーブル縦・横幅セット
function asSetScrollTablePosition(){

	//★★左下テーブル・右下テーブルの高さを調整★★
	//テーブルの高さ
	var jMasterInfoHeight = $("#tbl_InfoData").height();

	//ヘッダの高さ
	var jTenpoHeight = $("#tbl_InfoData .tdTenpoHeaderColor").height();
	var jTenpoPer = (jTenpoHeight / jMasterInfoHeight) * 100
<%	If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
		jTenpoPer = csRoundNumber(jTenpoPer * 100, 1, 1)/100;
<%	End If%>
	jTenpoPer = jTenpoPer + '%';

	//高さ反映(テーブル)
	$("#tbl_InfoData").css("height",jMasterInfoHeight + 'px');
	$("#tbl_Meisai").css("height",jMasterInfoHeight + 'px');

	//高さ反映(ヘッダ)
	$(".tdDateHeaderColor").css("height",jTenpoPer);
	$(".tdTenpoHeaderColor").css("height",jTenpoPer);
	$(".tdBushoHeaderColor").css("height",jTenpoPer);

	//高さ反映(明細)
	var jLength = $('#tbl_InfoData').find('tr.trField').length;
	var jHeightAry = new Array(jLength);
	for (jIdx = 0; jIdx < jHeightAry.length; jIdx++){
		var jFieldHeight = $('#trField_' + jIdx).height();
		jHeightAry[jIdx] = jFieldHeight;
	}
	for (jIdx = 0; jIdx < jHeightAry.length; jIdx++){
		var jFieldHeight = jHeightAry[jIdx];
		$('#trField_Time_' + jIdx).height(jFieldHeight);
	}

	//★★左上テーブル・左下テーブルの横幅設定★★
	if ( $('#tbl_InfoData').width() > $('#tbl_InfoHeader').width() ){
		$('#tbl_InfoHeader').width( $('#tbl_InfoData').width() );
	}else{
		$('#tbl_InfoData').width( $('#tbl_InfoHeader').width() );
	}

}

//集計テーブルを隠す・表示する処理
function asSetShukeiTableMiniMaxize() {

	if ($('.trShuukeiMeisai').css('display')=='none'){
		//表示させる
		$('.trShuukeiMeisai').show();
		$('#idTblShuukei .nodisp').hide();
		//画像の変更
		$('#idImgMiniMaxize').attr('src','<%= G_CON_IMG_BTN_MINIMIZE_TB %>');
		$('#idImgMiniMaxize').attr('alt','集計表を隠します');
		//空白divを非表示にする
		$('#divShukeiTblNull').hide();
	}else{
		//非表示にする
		$('.trShuukeiMeisai').hide();
		//画像の変更
		$('#idImgMiniMaxize').attr('src','<%= G_CON_IMG_BTN_MAXIMIZE_TB %>');
		$('#idImgMiniMaxize').attr('alt','集計表を表示します');
		//空白divを表示する
		$('#divShukeiTblNull').show();
	}

	//スクロールテーブルの横・縦幅セット
	asSetScrollDivPosition();
}

//集計テーブルを隠す・表示する処理(初期表示)
function asSetShukeiTableMiniMaxize_Default() {

	if (document.frmTime.chkJinkenhi.value == '1'){
		//表示させる
		$('.trShuukeiMeisai').show();
		$('#idTblShuukei .nodisp').hide();
		//画像の変更
		$('#idImgMiniMaxize').attr('src','<%= G_CON_IMG_BTN_MINIMIZE_TB %>');
		$('#idImgMiniMaxize').attr('alt','集計表を隠します');
		//空白divを非表示にする
		$('#divShukeiTblNull').hide();
	}else{
		//非表示にする
		$('.trShuukeiMeisai').hide();
		//画像の変更
		$('#idImgMiniMaxize').attr('src','<%= G_CON_IMG_BTN_MAXIMIZE_TB %>');
		$('#idImgMiniMaxize').attr('alt','集計表を表示します');
		//空白divを表示する
		$('#divShukeiTblNull').show();
	}

	//スクロールテーブルの横・縦幅セット
	asSetScrollDivPosition();
}

//合計テーブルを隠す・表示する処理
function asSetTotalTableMiniMaxize() {

	if ($('.trTotalMeisai').css('display')=='none'){
		//表示させる
		$('.trTotalMeisai').show();
		//画像の変更
		$('#idImgMiniMaxize_Total').attr('src','<%= G_CON_IMG_BTN_MINIMIZE_TB %>');
		$('#idImgMiniMaxize_Total').attr('alt','合計表を隠します');
		//空白divを非表示にする
	}else{
		//非表示にする
		$('.trTotalMeisai').hide();
		//画像の変更
		$('#idImgMiniMaxize_Total').attr('src','<%= G_CON_IMG_BTN_MAXIMIZE_TB %>');
		$('#idImgMiniMaxize_Total').attr('alt','合計表を表示します');
		//空白divを表示する
	}

	//スクロールテーブルの横・縦幅セット
	asSetScrollDivPosition();
}

//合計テーブルを隠す・表示する処理
function asSetTotalTableMiniMaxize_Default() {

	if (document.frmTime.chkHituyoNinzu.value == '1'){
		//表示させる
		$('.trTotalMeisai').show();
		//画像の変更
		$('#idImgMiniMaxize_Total').attr('src','<%= G_CON_IMG_BTN_MINIMIZE_TB %>');
		$('#idImgMiniMaxize_Total').attr('alt','合計表を隠します');
		//空白divを非表示にする
	}else{
		//非表示にする
		$('.trTotalMeisai').hide();
		//画像の変更
		$('#idImgMiniMaxize_Total').attr('src','<%= G_CON_IMG_BTN_MAXIMIZE_TB %>');
		$('#idImgMiniMaxize_Total').attr('alt','合計表を表示します');
		//空白divを表示する
	}

	//スクロールテーブルの横・縦幅セット
	asSetScrollDivPosition();
}

//明細テーブルを一番下までスクロール
function asScrollBottomMeisaiDataTable(){

<%	If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
		//PCの場合
		var jScrollHeight = $('#divMeisai_Time').attr('scrollHeight');
		$('#divMeisai_Time').scrollTop(jScrollHeight);
<%	Else%>
		//ﾀﾌﾞﾚｯﾄの場合
		setTimeout("$(window).scrollTop($(document).height());",100);
<%	End If%>
}


/*************************
　実働時間セット処理
*************************/

var apExtFlg = false;
var apObjectNameFrom = '';
var apFromRow = '';
var apFromCol = '';
var apToRow = '';
var apToCol = '';
var apBlinkTimer='';
var apBlinkObject;
//実働時間クリック時処理
function asSetJitudouTime(vRow,vCol){

var jCelVal =  document.getElementsByName('hidcel' + vRow)[vCol].value;

	if (apExtFlg==false){
	//Fromを押下した場合
		//応援の時は処理ｽﾙｰ
		if (jCelVal=="2" || jCelVal=="3"){return}

		//応援休暇がある場合はメッセージ表示後処理終了
		if ($('#hidOtherKinmuKubun' + vRow).val()!=''){
			if ($('#hidOtherKinmuKubun' + vRow).val().indexOf('O',0) > -1){
				alert('既に休暇のデータが存在するため、出勤は登録できません。');
				return false;
			}
		}

		//ﾌﾗｸﾞをｾｯﾄ
		apExtFlg = true;
		//From 名称を保持
		apObjectNameFrom = "cel" + vRow + "_" + vCol
		apFromRow = vRow;
		apFromCol = vCol;
		//点滅処理
		apBlinkObject = $('#' + apObjectNameFrom);
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
		if (cfEqBrowserType(G_CON_BROWSER_IE6)==true || cfEqBrowserType(G_CON_BROWSER_IE8)==true){
			var jBrowser = cfGetBrowserType();
			//IE6,8の場合、点滅処理 (IE10の互換表示でIE7と認識されるためIE7も除外)
			apBlinkObject.css("background-color","<%= P_CON_COLOR_SHIFT %>");
			asSetBlink();
		}else{
			//上記以外、点滅無し
			if (apBlinkObject.css('background-color')=='<%= P_CON_COLOR_SHIFT %>'){
				apBlinkObject.css("background-color","<%= P_CON_COLOR_NULL %>");
			}else{
				apBlinkObject.css("background-color","<%= P_CON_COLOR_SHIFT %>");
			}
		}
		<%else%>
			//PC以外のデバイス、点滅処理
			apBlinkObject.css("background-color","<%= P_CON_COLOR_SHIFT %>");
			asSetBlink();
		<%end if%>
	}else{
	//Toを押下した場合
		//FromToをｾｯﾄ
		var jFrom = apObjectNameFrom
		var jTo   = "cel" + vRow + "_" + vCol
		apToRow = vRow;
		apToCol = vCol;
		//点滅処理解除
		if (apBlinkTimer!=''){clearTimeout(apBlinkTimer);}
		$("#" + apObjectNameFrom).css('visibility','visible');
		//ﾌﾗｸﾞをﾘｾｯﾄ
		apExtFlg = false;
		
		//配色ｾｯﾄ
		if (apFromRow != apToRow){
			//行が違う場合は、Fromをﾘｾｯﾄ
			asSetJitudouFromReset();

		}else{
			//行が同じ場合
			//配色・値ｾｯﾄ
			asSetJitudouColor(apFromRow, apFromCol, apToCol);
			asKeisanRoudou(apFromRow, P_CON_JUDGE_ON);
			//勤務区分ｾｯﾄ
			asSetAutoKinmuKubunTextValue(apFromRow);
			//シフト変更確認ﾌﾗｸﾞセット
            asSetConfirmFlg(vRow)
		}

		//FromToをﾘｾｯﾄ
		apFromRow = '';
		apFromCol = '';
		apToRow = '';
		apToCol = '';
	}
}

//実働時間クリックのFrom解除処理
function asSetJitudouFromReset(){

	if (String(apFromRow) != '' && String(apFromCol) != ''){
		if (document.getElementsByName('hidcel' + apFromRow)[apFromCol].value != ""){
			setTimeout( function(){ $("#" + apObjectNameFrom).css("background-color","<%= P_CON_COLOR_SHIFT %>") },100);
		}else{
			setTimeout( function(){ $("#" + apObjectNameFrom).css("background-color","<%= P_CON_COLOR_NULL %>")  },100);
		}
	}
}

//点滅処理
var apBlinkFlg = true;
function asSetBlink(){

	if (apBlinkFlg){
		apBlinkObject.css('visibility','visible');
		apBlinkFlg = false;
	}else{
		apBlinkObject.css('visibility','hidden');
		apBlinkFlg = true;
	}

	//点滅させる
	apBlinkTimer = setTimeout("asSetBlink()", 400);
}

//配色・値ｾｯﾄ
function asSetJitudouColor(vRow, vFromCol, vToCol){

var jFromCol
var jToCol
var jCol
var jCelText = '';
var jJitudouFlg = 0;
var jCelObjct;
var jMotoObjct;
var jChangeVal;
var jChangeColor;

	//変換する値と色を設定
	jMotoObjct = document.getElementsByName('hidcel' + vRow)[vFromCol];
	if ( jMotoObjct.value == '' ){
		//元がNull(白)→実働(赤)にする
		jChangeVal   = '1';
		jChangeColor = '<%= P_CON_COLOR_SHIFT %>';
	}else{
		//元が実働(赤)→Null(白)にする
		jChangeVal   = '';
		jChangeColor = '<%= P_CON_COLOR_NULL %>';
	}

	if (vFromCol < vToCol){
	//ColのFromToを設定
		jFromCol = vFromCol;
		jToCol   = vToCol;
	}else{
	//ColのFromToを設定
		jFromCol = vToCol;
		jToCol   = vFromCol;
	}

	for (jCol = 0; jCol <= <%=P_CON_TIMECELL_COUNT %>; jCol++){
		if (jCol > <%=P_CON_TIMECELL_COUNT %>){break;}

		jCelObjct = document.getElementsByName('hidcel' + vRow)[jCol];

		//配色・値ｾｯﾄ
		if (jFromCol <= jCol && jCol <= jToCol){
			switch (jCelObjct.value){
			case "2":
			case "3":
				//何もしない
				break;
			default:
				//値と色をセット
				jCelObjct.value = jChangeVal;
				$("#cel" + vRow + "_" + jCol).css("background-color",jChangeColor);
			}
		}
	}
}

//指定した従業員の全てのシフトをクリア(変更可能分のみ)
function asClearJitudouColor(vRow){

var jCol;
var jCelText = '';
var jJitudouFlg = 0;
var jCelObjct;

	for (jCol = 0; jCol <= <%=P_CON_TIMECELL_COUNT %>; jCol++){
		if (jCol > <%=P_CON_TIMECELL_COUNT %>){break;}

		jCelObjct = document.getElementsByName('hidcel' + vRow)[jCol];

		switch (jCelObjct.value){
		case "2":
		case "3":
			//何もしない
			break;
		default:
			//値をﾘｾｯﾄし白色に
			jCelObjct.value = '';
			$("#cel" + vRow + "_" + jCol).css("background-color","<%= P_CON_COLOR_NULL %>");
		}

		//hidcelﾃｷｽﾄ値ｾｯﾄ処理
		if (jCol == 0){
			jCelText = jCelObjct.value;
		}else{
			jCelText = jCelText + ',' + jCelObjct.value;
		}
		//実働時間ﾌﾗｸﾞのﾁｪｯｸ
		if (jCelObjct.value != ''){
			jJitudouFlg = 1;
		}
	}

	//hidcelﾃｷｽﾄ値ｾｯﾄ処理
	$('#hidCellText' + vRow).val(jCelText);
	//実働時間ﾌﾗｸﾞの設定
	$("#hidJitudouTimeExistFlg" + vRow).val(jJitudouFlg);
}

<%'
'************************************************************************
'*  JS関数名    : afAutoKinmuSet
'*  機能概要    : 勤務時間自動セット(反映・解除ボタン押下処理)
'*  引数        : vRow:該当行番号
'*              : vBtnFlg:0→解除ボタン押下時 1→反映ボタン押下時
'*  備考        : 
'*  更新履歴    : Rev 14.9.22 勤怠シフト改修三次 by 内田
'************************************************************************
%>
function afAutoKinmuSet(vRow, vBtnFlg){

var jCol;
var jCelObjct;
var jYoteiObjct;
var jYoteiType = 0;     //1:申請 4:勤務設定
var jOtherKinmuKubun = $('#hidOtherKinmuKubun' + vRow).val();
var jShinseiKbn = $('#hidShinseiKbn' + vRow).val();

	//実働時間クリック途中はリセットされる
	apExtFlg = false;
	if (apBlinkTimer!=''){clearTimeout(apBlinkTimer);}
	if (apObjectNameFrom!=''){$("#" + apObjectNameFrom).css('visibility','visible');}

	//申請ﾃﾞｰﾀを反映時に応援データがあれば勤務区分変更確認を行う
	if ($('#idHidAutoKinmuKubunFlg' + vRow).val() == '0'){
	    if($('#hidShinsei_OuenKbn' + vRow).val() == 0){
	        //自店舗の申請
		    if (jOtherKinmuKubun != '' && jShinseiKbn != '0'){
                //応援データがある場合
                if(jOtherKinmuKubun != jShinseiKbn){
                    //勤務区分が違う場合
                    if(jOtherKinmuKubun.substr(0,1) == jShinseiKbn.substr(0,1)){
                        //勤務種別が同じ場合
				        if (!confirm('他店舗でシフト設定されていますが、勤務区分を上書きしてよろしいですか？')){
					        return false;
				        }
                    }else{
                        return false;
                    }
                }
            }        
        }        
    }

	//変更可能ﾃﾞｰﾀをﾘｾｯﾄ
	asClearJitudouColor(vRow);

	//ﾌﾗｸﾞが0の場合、申請ﾃﾞｰﾀを反映
	if ($('#idHidAutoKinmuKubunFlg' + vRow).val() == '0'){
	    //反映ボタン押下
		for(jCol = 0; jCol <= <%=P_CON_TIMECELL_COUNT %>; jCol++){

			jCelObjct   = document.getElementsByName('hidcel' + vRow)[jCol];
			jYoteiObjct = document.getElementsByName('hidYoteiCel' + vRow)[jCol];

			if ((jYoteiObjct.value=='1' || jYoteiObjct.value=='4') && jCelObjct.value==''){
				jCelObjct.value = '1';
				$("#cel" + vRow + "_" + jCol).css("background-color","<%= P_CON_COLOR_SHIFT %>");
				jYoteiType = jYoteiObjct.value;
			}
		}
		//ﾌﾗｸﾞの値ｾｯﾄ
		$('#idHidAutoKinmuKubunFlg' + vRow).val(1);
		if(jYoteiType == '4' && $('#hidShukkinShiftPatternCD' + vRow).val() != '0'){
		    //勤務設定がある＆ｼﾌﾄﾊﾟﾀｰﾝCDが設定ありの場合、ｼﾌﾄﾊﾟﾀｰﾝCDを反映
		    $('#idShiftPattern_' + vRow).val($('#hidShukkinShiftPatternCD' + vRow).val());
		    $('#hidPatternCD' + vRow).val($('#hidShukkinShiftPatternCD' + vRow).val());
		}
	}else{
	    //解除ボタン押下
		//ﾌﾗｸﾞの値ｾｯﾄ
	    $('#idHidAutoKinmuKubunFlg' + vRow).val(0);
	}

	//労働時間算出
	asKeisanRoudou(vRow, P_CON_JUDGE_OFF);

	//勤務区分textの設定
	asSetAutoKinmuKubunTextValue_Shinsei(vRow, vBtnFlg);

	//シフト変更確認ﾌﾗｸﾞセット
    asSetConfirmFlg(vRow)
}

//勤務区分text&value自動セット処理(ｼﾌﾄ手動設定時)
function asSetAutoKinmuKubunTextValue(vRow){

var jCelText = $('#hidCellText' + vRow).val();
	if (jCelText.indexOf('1') >= 0 && jCelText.indexOf('2') < 0 && jCelText.indexOf('3') < 0 ){
		//自店舗ﾃﾞｰﾀのみ存在
		//通常
		if ($('#idKinmuKubun' + vRow).length){
		    if($('#hidKinmuKubun' + vRow).val().indexOf('O') >= 0){
    			//勤務区分が休暇の場合のみ「通常」に変更
    			$('#idKinmuKubun' + vRow).text('通常');
    		}
		}
	    if($('#hidKinmuKubun' + vRow).val().indexOf('O') >= 0){
	    	//勤務区分が休暇の場合のみ「通常」に変更
    		$('#hidKinmuKubun' + vRow).val('I0');
    	}
	}
	if (jCelText.indexOf('1') < 0 && jCelText.indexOf('2') < 0 && jCelText.indexOf('3') < 0 ){
		//一つもﾃﾞｰﾀ無し
		//公休
		if ($('#idKinmuKubun' + vRow).length){
			$('#idKinmuKubun' + vRow).text('公休');
		}
		$('#hidKinmuKubun' + vRow).val('O2');
	}
}

<%'
'************************************************************************
'*  JS関数名    : asSetAutoKinmuKubunTextValue_Shinsei
'*  機能概要    : 勤務区分text&value自動セット処理(反映・解除ボタン押下時)
'*  引数        : vRow:該当行番号
'*              : vBtnFlg:0→解除ボタン押下時 1→反映ボタン押下時
'*  備考        : 
'*  更新履歴    : Rev 14.9.22 勤怠シフト改修三次 by 内田
'************************************************************************
%>
function asSetAutoKinmuKubunTextValue_Shinsei(vRow, vBtnFlg){

var jCelText = $('#hidCellText' + vRow).val();

    if(vBtnFlg == 1){
        //反映ボタン押下時
		if ($('#hidShinseiKbn' + vRow).val() == "0"){
    		//申請がない場合は通常
	        if (jCelText.indexOf('2') < 0 && jCelText.indexOf('3') < 0 ){
			    $('#idKinmuKubun' + vRow).text('通常');
    		    $('#hidKinmuKubun' + vRow).val('I0');
    		}
		}else{
    		//申請があれば申請の区分
			$('#idKinmuKubun' + vRow).text($('#hidShinseiText' + vRow).val());
    		$('#hidKinmuKubun' + vRow).val($('#hidShinseiKbn' + vRow).val());
		}

	    if (jCelText.indexOf('1') < 0 && jCelText.indexOf('2') < 0 && jCelText.indexOf('3') < 0 ){
		    //休暇申請
		    $('#idKinmuKubun' + vRow).text($('#hidShinseiText' + vRow).val());
		    $('#hidKinmuKubun' + vRow).val($('#hidShinseiKbn' + vRow).val());
	    }
    }else{
        //解除ボタン押下時
	    if (jCelText.indexOf('1') < 0 && jCelText.indexOf('2') < 0 && jCelText.indexOf('3') < 0 ){
		    //一つもﾃﾞｰﾀ無し
	        $('#idKinmuKubun' + vRow).text('公休');
	        $('#hidKinmuKubun' + vRow).val('O2');
	    }
    }

}

<%'
'************************************************************************
'*  JS関数名    : asSetConfirmFlg
'*  機能概要    : 確認メッセージﾌﾗｸﾞ設定処理
'*  引数        : vRow:該当行番号
'*  備考        : 
'*  更新履歴    : Rev 14.9.22 新規作成 by 内田
'************************************************************************
%>
function asSetConfirmFlg(vRow){
var jCol;
var jCelVal;
var jLeftCellPos = -1;
var jRightCellPos = -1;

	for(jCol = 0; jCol <= <%=P_CON_TIMECELL_COUNT %>; jCol++){

		jCelVal     = document.getElementsByName('hidcel' + vRow)[jCol].value;

		if ( jCelVal == '1'){
		    //シフト設定あり
			if(jLeftCellPos == -1){
			    //出勤時間セル位置設定
			    jLeftCellPos = jCol;
			}
			//退勤時間セル位置設定
			jRightCellPos = jCol;
		}
    }
    
    if($('#hidShukkinCellPos' + vRow).val() != jLeftCellPos || $('#hidTaikinCelPos' + vRow).val() != jRightCellPos){
        $('#hidPatternChangeConfirmFlg' + vRow).val(1);
        
        $('#hidShukkinCellPos' + vRow).val(jLeftCellPos);
        $('#hidTaikinCelPos' + vRow).val(jRightCellPos);
    }
}

<%'
'************************************************************************
'*  JS関数名    : asKeisanRoudou
'*  機能概要    : 労働時間計算
'*  引数        : vRow:該当行番号
'*              : vJudgeKbn:実労働時間による勤務時間自動ｾｯﾄﾌﾗｸﾞ判定(1:行う 0:行わない 2:複写元先切替時[判定行わない])
'*  備考        : 
'*  更新履歴    : Rev 14.9.22 勤怠シフト改修三次 by 内田
'************************************************************************
%>
function asKeisanRoudou(vRow, vJudgeKbn){

var jCol;
var jCount = 0;
var jAllCount = 0;
var jShinseiFlg = false;
var jCelText;
var jJitudouFlg;
var jHtml = ''
var jCelVal;
var jShinseiVal;
var jVisible;

	for(jCol = 0; jCol <= <%=P_CON_TIMECELL_COUNT %>; jCol++){

		jCelVal     = document.getElementsByName('hidcel' + vRow)[jCol].value;
		jShinseiVal = document.getElementsByName('hidYoteiCel' + vRow)[jCol].value;

		//労働時間算出
		if ( jCelVal=='1' ||
		    (jCelVal=='2' && document.frmTime.selBusyo.value=='0')){
			jCount++;
		}

		//全労働時間算出
		if ( jCelVal=='1' || jCelVal=='2' || jCelVal=='3'){
			jAllCount++;
		}

		//hidcelﾃｷｽﾄ値ｾｯﾄ処理
		if (jCol == 0){
			jCelText = jCelVal;
		}else{
			jCelText = jCelText + ',' + jCelVal;
		}

		//実働時間ﾌﾗｸﾞのﾁｪｯｸ
		if ( jCelVal != ''){
			jJitudouFlg = 1;
		}
		//自店舗申請ﾃﾞｰﾀが存在するかﾁｪｯｸ
		if ( jShinseiVal == '1' || jShinseiVal == '4' ){
			jShinseiFlg = true;
		}
	}

	//hidcelﾃｷｽﾄ値ｾｯﾄ処理
	$('#hidCellText' + vRow).val(jCelText);
	//実働時間ﾌﾗｸﾞの設定
	$("#hidJitudouTimeExistFlg" + vRow).val(jJitudouFlg);

    if(vJudgeKbn == P_CON_JUDGE_ON && jCount == 0){
        $('#idHidAutoKinmuKubunFlg' + vRow).val(0);
    }
    if (jCount==0){
        //労働時間無し
        if (jShinseiFlg){
            //自店舗申請ﾃﾞｰﾀ有り→画像を表示
            jHtml = ''
            jHtml = jHtml + '<div style="text-align:center;margin-left:auto;margin-right:auto;">';
            jHtml = jHtml + '<img src="<%= G_CON_IMG_BTN_MEISAI_HANEI %>" class="img_button" alt="申請予定データを反映します" onclick="afAutoKinmuSet(' + vRow + ', 1);">';
            jHtml = jHtml + '</div>';
            //ﾌﾗｸﾞの値ｾｯﾄ
            $('#idHidAutoKinmuKubunFlg' + vRow).val(0);
        }else{
            //自店舗申請ﾃﾞｰﾀ無し
            if($('#hidShinseiKbn' + vRow).val().indexOf('O') >= 0){
                //休暇申請あり
                if($('#idHidAutoKinmuKubunFlg' + vRow).val() == "1" && vJudgeKbn != P_CON_JUDGE_OFF_CHANGE){
                    //データ設定
                    jHtml = '　';
                    //ﾌﾗｸﾞの値ｾｯﾄ
                    $('#idHidAutoKinmuKubunFlg' + vRow).val(1);
                }else{
                    //設定解除
                    if($('#hidOuen' + vRow).val() == "0"){
                        if($('#hidOtherKinmuKubun' + vRow).val() != '' && $('#hidOtherKinmuKubun' + vRow).val().substr(0,1) != $('#hidShinseiKbn' + vRow).val().substr(0,1)){
                            jHtml = '　';
                            //ﾌﾗｸﾞの値ｾｯﾄ
                            $('#idHidAutoKinmuKubunFlg' + vRow).val(1);
                        }else{
                            jHtml = ''
                            jHtml = jHtml + '<div style="text-align:center;margin-left:auto;margin-right:auto;">';
                            jHtml = jHtml + '<img src="<%= G_CON_IMG_BTN_MEISAI_HANEI %>" class="img_button" alt="申請予定データを反映します" onclick="afAutoKinmuSet(' + vRow + ', 1);">';
                            jHtml = jHtml + '</div>';
                            //ﾌﾗｸﾞの値ｾｯﾄ
                            $('#idHidAutoKinmuKubunFlg' + vRow).val(0);
                        }
                    }else{
                        //休暇申請は自店舗、自部署のみなので応援者は反映ボタン無し
                        jHtml = '　';
                        //ﾌﾗｸﾞの値ｾｯﾄ
                        $('#idHidAutoKinmuKubunFlg' + vRow).val(1);
                    }
                }
            }else{
                //休暇申請もなし→何も表示しない
                jHtml = '　';
                //ﾌﾗｸﾞの値ｾｯﾄ
                $('#idHidAutoKinmuKubunFlg' + vRow).val(1);
            }
        }
    }else{
        //労働時間有り
        jHtml = jHtml + '<div style="text-align:center;margin-left:auto;margin-right:auto;">';
        if (jAllCount/4 == 24){
            //全労働時間が24.00の場合は0.00にする
            <%	If (apintTimeDisp = P_CON_TIMEDISP_10) Then%>
                //10進
                jHtml = jHtml + '0.00';
            <%	Else %>
                //60進
                jHtml = jHtml + '0:00';
            <%	End If%>

			
            }else{
		    
            <%	If (apintTimeDisp = P_CON_TIMEDISP_10) Then%>
                //10進
                jHtml = jHtml + cfFmtPoint(String(jCount/4),2);
            <%	Else %>
                //60進
                jHtml = jHtml + afConvertDecimalToSexagesimal(jCount/4);
		    
		    <%	End If%>
			
		}
	    if ($('#hidselBusyo').val() == 'NOSELECT' && (jCelText.indexOf('1') < 0 && jCelText.indexOf('2') >= 0 && jCelText.indexOf('3') < 0)){
	        //他部署データのみ存在
	        jVisible = "hidden";
	    }else{
	        jVisible = "visible";
	    }
		jHtml = jHtml + '<br /><img src="<%= G_CON_IMG_BTN_MEISAI_KAIJO %>" class="img_button" alt="自店舗情報が破棄されます" onclick="afAutoKinmuSet(' + vRow + ', 0);" style="visibility:' + jVisible + ';">';
		jHtml = jHtml + '</div>';

		//ﾌﾗｸﾞの値ｾｯﾄ
		$('#idHidAutoKinmuKubunFlg' + vRow).val(1);
	}
	$('#idTime' + vRow).html(jHtml);
	
	//全労働時間を値にセット
	$('#hidRoudouTimeValue' + vRow).val(jAllCount/4);


}

<%'
'************************************************************************
'*  JS関数名    : afConvertDecimalToSexagesimal
'*  機能概要    : 時間表示を10進法から60進法に変換
'*  引数        : vTime10 : 10進法の時間
'*  戻り値      : 60進法の時間
'*  備考        : 
'*  更新履歴    : Rev 15.9.3 №15_035 店舗ごとに部署作成・時間表記対応 新規作成 by 佐藤
'************************************************************************
%>
function afConvertDecimalToSexagesimal(vTime10) {
    var xTime60 = 0;

    if (vTime10 - Math.floor(vTime10) == 0) {
        xTime60 = Math.floor(vTime10) + ':' + '00';
    }else{
        xTime60 = Math.round(((vTime10 - Math.floor(vTime10)) * 0.6) * 100) / 100;
        xTime60 = String(xTime60) + '0';
        xTime60 = cfNumericToCommaString(Math.floor(vTime10),0) + ':' + String(xTime60).substring(2,4);
    }

    return xTime60;

}

<%'
'************************************************************************
'*  JS関数名    : afChangeCopy
'*  機能概要    : 複写元先の切替処理
'*  引数        : vRow:該当行番号
'*  備考        : 
'*  更新履歴    : Rev 14.9.22 勤怠シフト改修三次 by 内田
'************************************************************************
%>
function afChangeCopy(vRow){

var jCol;
var jCelObjct;
var jDefaultObjct;
var jRowNoTo;   //複写先の行番号
var jRowNoFrom; //複写元の行番号
var jHtml;
var jConfMsg;
var jAlertMsg;

    //対応する複写先行番号取得
    if ($('#hidHyojiJouken_ForCheck').val() == "1"){
        //日付指定の場合は対象の行番号を取得
        jRowNoTo = afGetRowNo(vRow, true);
        jRowNoFrom = afGetRowNo(vRow, false);
    }else{
        //従業員指定の場合は引数の行番号を指定
        jRowNoTo = vRow;
        jRowNoFrom = vRow;
    }
    
    //応援データが存在する場合は切替不可
    if($('#hidOtherKinmuKubun' + vRow).val() != '' ){
        jAlertMsg = "複写先に応援出のデータが存在するため、複写元のシフトデータを反映できません。\n";
        jAlertMsg = jAlertMsg + "必要な場合は従業員の追加、代替にて対応してください。\n";
        if($('#hidKinmuKbnDefaultCopyFrom' + jRowNoFrom).val().indexOf('O') >= 0){
            jAlertMsg = jAlertMsg + "■複写元情報：勤務区分：" + $('#hidKinmuKbnTextCopyFrom' + jRowNoFrom).val();
        }else{
            jAlertMsg = jAlertMsg + "■複写元情報：" + $('#hidCellTextcopyfrom' + jRowNoFrom).val() + "（勤務区分：" + $('#hidKinmuKbnTextCopyFrom' + jRowNoFrom).val() + "）";
        }
        alert(jAlertMsg);
        if($('#idChkCopy' + vRow).attr('checked')){
            $('#idChkCopy' + vRow).attr('checked', false);
        }else{
            $('#idChkCopy' + vRow).attr('checked', true);
        }
        return false;
    }

    if ($('#idCheckText' + vRow).text() == '(元)'){
        jConfMsg = '複写先のシフト時間に変更しますが、よろしいですか？';
    }else{
        jConfMsg = '複写元のシフト時間に変更しますが、よろしいですか？';
    }
    if (confirm(jConfMsg)==false){
        if($('#idChkCopy' + vRow).attr('checked')){
            $('#idChkCopy' + vRow).attr('checked', false);
        }else{
            $('#idChkCopy' + vRow).attr('checked', true);
        }
        return false;
    }
    

	//実働時間クリック途中はリセットされる
	apExtFlg = false;
	if (apBlinkTimer!=''){clearTimeout(apBlinkTimer);}
	if (apObjectNameFrom!=''){$("#" + apObjectNameFrom).css('visibility','visible');}

	//変更可能ﾃﾞｰﾀをﾘｾｯﾄ
	asClearJitudouColor(vRow);

    if ($('#hidCopyFromToFlg' + vRow).val() == '1'){
	    //ﾌﾗｸﾞが1の場合、複写元ﾃﾞｰﾀを反映
	    if ($('#hidJitudouTimeExistFlgDefaultCopyFrom' + jRowNoFrom).val() == '1'){
		    for(jCol = 0; jCol <= <%=P_CON_TIMECELL_COUNT %>; jCol++){

			    jCelObjct   = document.getElementsByName('hidcel' + vRow)[jCol];
			    jDefaultObjct = document.getElementsByName('hidDefaultCelCopyFrom' + jRowNoFrom)[jCol];

			    if (jDefaultObjct.value != '' && jCelObjct.value==''){
				    jCelObjct.value = jDefaultObjct.value;
				    if(jCelObjct.value == 1){
				        $("#cel" + vRow + "_" + jCol).css("background-color","<%= P_CON_COLOR_SHIFT %>");
				    }else if(jCelObjct.value == 2){
				        $("#cel" + vRow + "_" + jCol).css("background-color","<%= P_CON_COLOR_SHIFT_OUEN %>");
				    }else{
				        $("#cel" + vRow + "_" + jCol).css("background-color","<%= P_CON_COLOR_SHIFT_TENPO %>");
				    }
			    }
		    }
		    //ﾌﾗｸﾞの値ｾｯﾄ(シフトあり)
		    $('#idHidAutoKinmuKubunFlg' + vRow).val(1);
	    }else{
		    //ﾌﾗｸﾞの値ｾｯﾄ(シフトなし)
		    $('#idHidAutoKinmuKubunFlg' + vRow).val(0);
	    }
	    if($('#hidOuenDataOn' + vRow).val() == 0){
	        //応援データが存在しない場合、勤務区分変更
	        $('#hidKinmuKubun' + vRow).val( $('#hidKinmuKbnDefaultCopyFrom' + jRowNoFrom).val() );
	        $('#idKinmuKubun' + vRow).text( $('#hidKinmuKbnTextCopyFrom' + jRowNoFrom).val() );
        }
	    
        $('#hidPatternCD' + vRow).val($('#hidPatternCDCopyFrom' + jRowNoFrom).val());
        $('#idShiftPattern_' + vRow).val($('#hidPatternCDCopyFrom' + jRowNoFrom).val());
	    
	    $('#hidCopyFromToFlg' + vRow).val(0);
	}else{
	    //ﾌﾗｸﾞが0の場合、複写先ﾃﾞｰﾀを反映
	    if ($('#idHidAutoKinmuKubunFlgDefaultCopyTo' + jRowNoTo).val() == '1'){
		    for(jCol = 0; jCol <= <%=P_CON_TIMECELL_COUNT %>; jCol++){

			    jCelObjct   = document.getElementsByName('hidcel' + vRow)[jCol];
			    jDefaultObjct = document.getElementsByName('hidDefaultCelCopyTo' + jRowNoTo)[jCol];

			    if (jDefaultObjct.value != '' && jCelObjct.value==''){
				    jCelObjct.value = jDefaultObjct.value;
				    if(jCelObjct.value == 1){
				        $("#cel" + vRow + "_" + jCol).css("background-color","<%= P_CON_COLOR_SHIFT %>");
				    }else if(jCelObjct.value == 2){
				        $("#cel" + vRow + "_" + jCol).css("background-color","<%= P_CON_COLOR_SHIFT_OUEN %>");
				    }else{
				        $("#cel" + vRow + "_" + jCol).css("background-color","<%= P_CON_COLOR_SHIFT_TENPO %>");
				    }
			    }
		    }
		    //ﾌﾗｸﾞの値ｾｯﾄ(シフトあり)
		    $('#idHidAutoKinmuKubunFlg' + vRow).val(1);
	    }else{
		    //ﾌﾗｸﾞの値ｾｯﾄ(シフトなし)
		    $('#idHidAutoKinmuKubunFlg' + vRow).val(0);
	    }
	    if($('#hidOuenDataOn' + vRow).val() == 0){
	        //応援データが存在しない場合、勤務区分変更
	        $('#hidKinmuKubun' + vRow).val( $('#hidKinmuKbnDefaultCopyTo' + jRowNoTo).val() );
	        $('#idKinmuKubun' + vRow).text( $('#hidKinmuKbnTextCopyTo' + jRowNoTo).val() );
        }

        $('#hidPatternCD' + vRow).val($('#hidPatternCDCopyTo' + jRowNoTo).val());
        $('#idShiftPattern_' + vRow).val($('#hidPatternCDCopyTo' + jRowNoTo).val());
	    
	    $('#hidCopyFromToFlg' + vRow).val(1);
	}

    //チェックボックス下のテキスト変更
    if ($('#idCheckText' + vRow).text() == '(元)'){
        $('#idCheckText' + vRow).text('(先)');
    }else{
        $('#idCheckText' + vRow).text('(元)');
    }
    
	//労働時間算出
	$('#idHidAutoKinmuKubunFlg' + vRow).val(1);
	asKeisanRoudou(vRow, P_CON_JUDGE_OFF_CHANGE);

	//シフト変更確認ﾌﾗｸﾞセット
    asSetConfirmFlg(vRow)
    
    if($('#hidKinmuKubun' + vRow).val().indexOf('O') >= 0){
        //切り替えた先が休日設定
        $('#hidPatternChangeConfirmFlg' + vRow).val(0);
    }else{
        $('#hidPatternChangeConfirmFlg' + vRow).val(1);
    }

}

<%'
'************************************************************************
'*  JS関数名    : afAllApplyReflection
'*  機能概要    : 申請(休暇)一括反映処理
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 14.9.22 新規作成 by 内田
'************************************************************************
%>
function afAllApplyReflection(){

var jRow;
var jConfFlg = false;

	for(jRow=0; jRow<=document.frmTime.hidMaxRow.value; jRow++){
		if ($('#hidShinseiType' + jRow).val() == 1){
		    //申請情報が休暇の場合
		    if ($('#hidCellText' + jRow).val().indexOf('2') < 0 && $('#hidCellText' + jRow).val().indexOf('3') < 0 && $('#hidShinsei_OuenKbn' + jRow).val() == '0'){
		        //応援ﾃﾞｰﾀが存在しない
		        if(jConfFlg == false){  //一度確認したらその後は確認しない
		            jConfFlg = true;
		            if (confirm('設定されているシフト時間が休暇申請に変わります。よろしいですか？')==false){
			            return false;
		            }
		        }
	            //変更可能ﾃﾞｰﾀをﾘｾｯﾄ
	            asClearJitudouColor(jRow);
    	        
	            $('#idHidAutoKinmuKubunFlg' + jRow).val(1);
	            //労働時間算出
	            asKeisanRoudou(jRow, P_CON_JUDGE_OFF);
			    //シフト変更確認ﾌﾗｸﾞセット
                asSetConfirmFlg(jRow)
                $('#hidPatternChangeConfirmFlg' + jRow).val(0);

	            $('#hidKinmuKubun' + jRow).val( $('#hidShinseiKbn' + jRow).val() );
	            $('#idKinmuKubun' + jRow).text( $('#hidShinseiText' + jRow).val() );
		    }
		}
	}
}

//
<%'
'************************************************************************
'*  JS関数名    : afGetRowNo
'*  機能概要    : 対象の複写元・先のインデックスを取得する
'*  引数        : vRow:該当行番号
'*              : vFlg:true→複写先 false:複写元
'*  備考        : 
'*  更新履歴    : Rev 14.9.22 新規作成 by 内田
'************************************************************************
%>
function afGetRowNo(vRow, vFlg){

var jRowNo;
var jRetVal;

	if(vFlg){
        //対象の社員CDと一致する複写先の社員CDを検索
	    for(jRowNo=0; jRowNo<=document.frmTime.hidMaxRow.value; jRowNo++){
            if($("#hidSyaiCd" + vRow).val() == $("#hidSyaiCdCopyTo" + jRowNo).val()){
                jRetVal = jRowNo;
                break;
            }
        }
    }else{
        //対象の社員CDと一致する複写元の社員CDを検索
	    for(jRowNo=0; jRowNo<=document.frmTime.hidMaxRow.value; jRowNo++){
            if($("#hidSyaiCd" + vRow).val() == $("#hidSyaiCdCopyFrom" + jRowNo).val()){
                jRetVal = jRowNo;
                break;
            }
        }
    }
    return jRetVal;
}

function afFocusOn(vRow){
    //変更キャンセル時のために変更前の値を保持する
    $('#hidBeforePatten_' + vRow).val($('#idShiftPattern_' + vRow).val())
}

<%'
'************************************************************************
'*  JS関数名    : afChangePattern
'*  機能概要    : ｼﾌﾄﾊﾟﾀｰﾝ変更処理
'*  引数        : vRow:該当行番号
'*  備考        : 
'*  更新履歴    : Rev 14.9.22 新規作成 by 内田
'*  　　　　　  : Rev 15.1.16 勤怠シフト改修５次 by 内田
'*  　　　　　  : Rev 15.8.24 部署管理単位を引き継ぐよう修正 by 藤本
'************************************************************************
%>
//
function afChangePattern(vRow){
var jTrRow;
var jStartTime = $('input[name=hidafTimeShiftTime]').val();
var jColSTime;
var jColETime;
var jColSIdx;
var jColEIdx;


	//シフトパターンの選択行を取得
	var xShiftPatternRow = $("#idShiftPattern_" + vRow).prop("selectedIndex") -1;//-1 自由設定を省く

    if($('#idShiftPattern_' + vRow).val() != 0){
        //自由設定選択時以外
	    //ColIndexを取得
	    jColSTime = apShiftPatternData.shiftPatternData[xShiftPatternRow].shiftStartTime;
	    jColETime = apShiftPatternData.shiftPatternData[xShiftPatternRow].shiftEndTime;

	    if (apShiftPatternData.shiftPatternData[xShiftPatternRow].restStartTime1 != ""){
		    //休憩1が設定されている
		    jColETime = apShiftPatternData.shiftPatternData[xShiftPatternRow].restStartTime1;

		    //開始時間～休憩1開始時間まで
		    if (afCheckShiftStartOver(jColSTime, jColETime, jStartTime)==false){
			    alert('選択されたシフトパターンは、シフト開始時間(' + jStartTime + ')を\nまたいでいるため設定できません。');
                $('#idShiftPattern_' + vRow).val($('#hidBeforePatten_' + vRow).val());
			    return false;
		    }

		    jColSTime = apShiftPatternData.shiftPatternData[xShiftPatternRow].restEndTime1;
		    jColETime = apShiftPatternData.shiftPatternData[xShiftPatternRow].shiftEndTime;

		    if (apShiftPatternData.shiftPatternData[xShiftPatternRow].restStartTime2 != ""){
			    //休憩2が設定されている
			    jColETime = apShiftPatternData.shiftPatternData[xShiftPatternRow].restStartTime2;

			    //休憩1終了時間～休憩2開始時間まで
		        if (afCheckShiftStartOver(jColSTime, jColETime, jStartTime)==false){
			        alert('選択されたシフトパターンは、シフト開始時間(' + jStartTime + ')を\nまたいでいるため設定できません。');
                    $('#idShiftPattern_' + vRow).val($('#hidBeforePatten_' + vRow).val());
			        return false;
		        }

			    jColSTime = apShiftPatternData.shiftPatternData[xShiftPatternRow].restEndTime2;
			    jColETime = apShiftPatternData.shiftPatternData[xShiftPatternRow].shiftEndTime;
    		
		        if (apShiftPatternData.shiftPatternData[xShiftPatternRow].restStartTime3 != ""){
			        //休憩3が設定されている
			        jColETime = apShiftPatternData.shiftPatternData[xShiftPatternRow].restStartTime3;

			        //休憩2終了時間～休憩3開始時間までを設定
		            if (afCheckShiftStartOver(jColSTime, jColETime, jStartTime)==false){
			        alert('選択されたシフトパターンは、シフト開始時間(' + jStartTime + ')を\nまたいでいるため設定できません。');
                        $('#idShiftPattern_' + vRow).val($('#hidBeforePatten_' + vRow).val());
			            return false;
		            }

			        jColSTime = apShiftPatternData.shiftPatternData[xShiftPatternRow].restEndTime3;
			        jColETime = apShiftPatternData.shiftPatternData[xShiftPatternRow].shiftEndTime;
                }
		    }
	    }

		if (afCheckShiftStartOver(jColSTime, jColETime, jStartTime)==false){
		    alert('選択されたシフトパターンは、シフト開始時間(' + jStartTime + ')を\nまたいでいるため設定できません。');
            $('#idShiftPattern_' + vRow).val($('#hidBeforePatten_' + vRow).val());
			return false;
		}

    }
	//応援休暇がある場合はメッセージ表示後処理終了
	if ($('#hidOtherKinmuKubun' + vRow).val()!=''){
		if ($('#hidOtherKinmuKubun' + vRow).val().indexOf('O',0) > -1){
			alert('既に休暇のデータが存在するため、出勤は登録できません。');
            $('#idShiftPattern_' + vRow).val($('#hidBeforePatten_' + vRow).val());
			return false;
		}
	}

    if($('#hidPatternChangeConfirmFlg' + vRow).val() == "1"){
        if (!confirm('ｼﾌﾄﾊﾟﾀｰﾝが変更されますがよろしいですか？')){
            $('#idShiftPattern_' + vRow).val($('#hidBeforePatten_' + vRow).val());
            return false;
        }
    }

    if($('#idShiftPattern_' + vRow).val() == 0){
        //自由設定選択時
    	$('#hidPatternCD' + vRow).val($('#idShiftPattern_' + vRow).val());
        //変更キャンセル時のために変更前の値を保持する
        $('#hidBeforePatten_' + vRow).val($('#idShiftPattern_' + vRow).val())
        //シフト変更確認ﾌﾗｸﾞを変更(確認しない)
        $('#hidPatternChangeConfirmFlg' + vRow).val("0");
        return false;
    }

	//セレクトボックスの値を反映
	if($('#hidKinmuKubun' + vRow).val().indexOf('O') >= 0){
	    //勤務区分が休暇の場合のみ「通常」に変更
	    $('#hidKinmuKubun' + vRow).val('I0');
	    $('#idKinmuKubun' + vRow).text('通常');
    }
	$('#hidPatternCD' + vRow).val($('#idShiftPattern_' + vRow).val());
	
	//全てのシフトをクリア(変更可能分のみ)
	asClearJitudouColor(vRow);

    //ColIndexを取得
    jColSTime = apShiftPatternData.shiftPatternData[xShiftPatternRow].shiftStartTime;
    jColETime = apShiftPatternData.shiftPatternData[xShiftPatternRow].shiftEndTime;

	if (apShiftPatternData.shiftPatternData[xShiftPatternRow].restStartTime1 != ""){
		//休憩1が設定されている
		jColETime = apShiftPatternData.shiftPatternData[xShiftPatternRow].restStartTime1;

		//開始時間～休憩1開始時間までを設定
		jColSIdx = afGetColMeisai(jColSTime, jStartTime, 0);
		jColEIdx = afGetColMeisai(jColETime, jStartTime, 1);

		//配色・値ｾｯﾄ
		asSetJitudouColor(vRow, jColSIdx, jColEIdx);

		jColSTime = apShiftPatternData.shiftPatternData[xShiftPatternRow].restEndTime1;
		jColETime = apShiftPatternData.shiftPatternData[xShiftPatternRow].shiftEndTime;

		if (apShiftPatternData.shiftPatternData[xShiftPatternRow].restStartTime2 != ""){
			//休憩2が設定されている
			jColETime = apShiftPatternData.shiftPatternData[xShiftPatternRow].restStartTime2;

			//休憩1終了時間～休憩2開始時間までを設定
			jColSIdx = afGetColMeisai(jColSTime, jStartTime, 0);
			jColEIdx = afGetColMeisai(jColETime, jStartTime, 1);

			//配色・値ｾｯﾄ
			asSetJitudouColor(vRow, jColSIdx, jColEIdx);

			jColSTime = apShiftPatternData.shiftPatternData[xShiftPatternRow].restEndTime2;
			jColETime = apShiftPatternData.shiftPatternData[xShiftPatternRow].shiftEndTime;
		
		    if (apShiftPatternData.shiftPatternData[xShiftPatternRow].restStartTime3 != ""){
			    //休憩3が設定されている
			    jColETime = apShiftPatternData.shiftPatternData[xShiftPatternRow].restStartTime3;

			    //休憩2終了時間～休憩3開始時間までを設定
			    jColSIdx = afGetColMeisai(jColSTime, jStartTime, 0);
			    jColEIdx = afGetColMeisai(jColETime, jStartTime, 1);

			    //配色・値ｾｯﾄ
			    asSetJitudouColor(vRow, jColSIdx, jColEIdx);

			    jColSTime = apShiftPatternData.shiftPatternData[xShiftPatternRow].restEndTime3;
			    jColETime = apShiftPatternData.shiftPatternData[xShiftPatternRow].shiftEndTime;
            }
		}
	}

	if (jColSTime == jColETime){
		//開始・終了が同じ時刻の場合、シフト開始時間をセット
		jColSTime = jStartTime;
		jColETime = jStartTime;
	}
	//開始時間～終了時間までを設定
	jColSIdx = afGetColMeisai(jColSTime, jStartTime, 0);
	jColEIdx = afGetColMeisai(jColETime, jStartTime, 1);

	//配色・値ｾｯﾄ
	asSetJitudouColor(vRow, jColSIdx, jColEIdx);
	
	//労働時間をセット
	asKeisanRoudou(vRow, P_CON_JUDGE_ON);
    //シフト変更確認ﾌﾗｸﾞセット
    asSetConfirmFlg(vRow)

    //シフト変更確認ﾌﾗｸﾞを変更(確認しない)
    $('#hidPatternChangeConfirmFlg' + vRow).val("0");
}

//時間からcolspanを取得
//vTime=取得したい時間[hh:mm] vLeftTime=開始時間[hh:mm] vFlg=From Or To ﾌﾗｸﾞ[0:From 1:To]
function afGetColMeisai(vTime, vLeftTime, vFlg){

var jReturnVal;
var jLeftTimeLength = vLeftTime.length;
var jLeftTimeCol = ( Number(vLeftTime.substr(0,2)) + Number(vLeftTime.substr(jLeftTimeLength-2,2)) / 60 ) * 4;
var jTimeLength = vTime.length;
var jTempCol = ( Number(vTime.substr(0,2)) + Number(vTime.substr(jTimeLength-2,2)) / 60 ) * 4;
	if (vFlg == 1){
		jTempCol = jTempCol - 1;
	}

	if (jTempCol < jLeftTimeCol){
		jReturnVal = (jTempCol - jLeftTimeCol) + 96;
	}else{
		jReturnVal = jTempCol - jLeftTimeCol
	}

	return jReturnVal;
}

/*************************
　入力チェック・画面遷移処理
*************************/

//勤務区分・入力内容チェック
function afCheckKinmuKubun(vRow){

var jCheckText;

	switch ($('#hidKensakuJouken_ForCheck').val()){
	case "1":
	case "2":
        if ($('#hidHyojiJouken_ForCheck').val() == "1"){
		    //「年月日」
		    jCheckText = '(' + $('#hidShainCode_ForCheck' + vRow).val() + ')' + $('#hidShainName_ForCheck' + vRow).val();
        }else{
		    //「従業員」
		    jCheckText = $('#hidDate_ForCheck' + vRow).val();
        }
		break;
	case "3":
		//「警告」
		jCheckText = $('#hidDate_ForCheck' + vRow).val();
		jCheckText = jCheckText + '　'
		jCheckText = jCheckText + '(' + $('#hidShainCode_ForCheck' + vRow).val() + ')' + $('#hidShainName_ForCheck' + vRow).val();
		break;
	}

	if ($('#hidKinmuKubun' + vRow).val().indexOf('I') >= 0){
	//出勤の場合
		if ( Number($("#hidJitudouTimeExistFlg" + vRow).val()) == 0 ){
			//実績が一つも入力されていない
			alert(jCheckText + 'のデータが不正です。\n勤務区分が出勤の場合は、時間を入力して下さい。');
			return false;
		}
	}else{
	//休暇の場合
		if ( Number($("#hidJitudouTimeExistFlg" + vRow).val()) != 0 ){
			//実績が入力されている
			alert(jCheckText + 'のデータが不正です。\n勤務区分が休暇の場合は、時間を入力できません。');
			return false;
		}
	}

	return true;
}

//労働時間24時間チェック
function afCheck24Hour(vRow){

	if ($('#hidRoudouTimeValue' + vRow).val() == 24){
		if (confirm('２４時間シフトはエラーデータとして更新されます。\n※時間：０、人件費：０')==false){
			return false;
		}
	}
}

//労働時間24時間チェック(全件)※複数24時間データがある場合でも、メッセージは一つ
function afCheck24HourAll(){

var jRow;

	for(jRow=0; jRow<=document.frmTime.hidMaxRow.value; jRow++){
		if ($('#hidRoudouTimeValue' + jRow).val() == 24){
			if (afCheck24Hour(jRow)==false){return false;}
			break;
		}
	}
	return true;
}


//再計算処理
function afKeisanNinzu(){

	//ﾌｪｰｽﾞの設定
	if (document.frmTime.hidPhase.value != 3){
		document.frmTime.hidPhase.value = 1;
	}

	//更新処理
	afMeisaiExecute();
}

//明細読込処理
function afMeisaiExecute(){

	//明細HTMLをｸﾘｱにするように値ｾｯﾄ
	$("#idMeisaiHtmlClearFlg").val('1');

	//Ajax開始処理
	asExexute_AjaxStart();

	 //Ajax処理
	 $("#divMeisai").load("../tef060/meisai.asp"
	, {
//検索画面からの引継---------
	 radKensakuJyouken : document.frmTime.radKensakuJyouken.value	//検索条件(1:シフトを作成する 2:シフトを作成する(複写) 3:警告者を表示する 4:メールを送信する)
	,radHyojiJyouken   : document.frmTime.radHyojiJyouken.value	    //表示条件(1:日付指定 2:従業員指定)
	,selKigyo          : document.frmTime.selKigyo.value			//選択企業CD
	,selTenpo          : document.frmTime.selTenpo.value			//選択店舗INDEX
	,selBusyo          : document.frmTime.selBusyo.value			//選択部署CD
	,rdoSyainKbn       : document.frmTime.rdoSyainKbn.value			//従業員区分
	,txtSyainCd        : document.frmTime.txtSyainCd.value			//従業員CD
	,rdoBirthDay       : document.frmTime.rdoBirthDay.value			//年齢(0:18歳以上 1:18歳未満 2:全員)
	,hidDateFrom       : document.frmTime.hidDateFrom.value			//対象日付(from)
	,hidDateTo         : document.frmTime.hidDateTo.value			//対象日付(to)
	,hidDateCopyS      : document.frmTime.hidDateCopyS.value		//対象先対象日付(from)
	,hidDateCopyE      : document.frmTime.hidDateCopyE.value		//複写先対象日付(to)
	,selKanriKubun_1   : document.frmTime.selKanriKubun_1.value		//管理区分1
	,selKanriKubun_2   : document.frmTime.selKanriKubun_2.value		//管理区分2
	,selKanriKubun_3   : document.frmTime.selKanriKubun_3.value		//管理区分3
	,hidSort           : document.frmTime.hidSort.value				//ソート順
	,chkShinseiYotei   : document.frmTime.chkShinseiYotei.value		//申請・予定表示
	,chkJinkenhi       : document.frmTime.chkJinkenhi.value		    //人件費予算/予測表示
	,chkHituyoNinzu    : document.frmTime.chkHituyoNinzu.value		//必要合計人数表示
	,chkKeikokusha     : document.frmTime.chkKeikokusha.value		//警告者のみ表示
	,chkShozokuTanni_Tenpo : document.frmTime.chkShozokuTanni_Tenpo.value	//所属単位表示(店舗)
	,chkShozokuTanni_Busho : document.frmTime.chkShozokuTanni_Busho.value	//所属単位表示(部署)
	,rdoNyuryoku       : document.frmTime.rdoNyuryoku.value	        //入力方法
	,rdoCopyToDisplay  : document.frmTime.rdoCopyToDisplay.value	//複写先表示内容
	,txtTimeFrom       : document.frmTime.txtTimeFrom.value			//警告条件 時間(from)
	,txtTimeTo         : document.frmTime.txtTimeTo.value			//警告条件 時間(to)
	,txtWorkTimeFrom   : document.frmTime.txtWorkTimeFrom.value		//警告条件 労働時間(from)
	,txtWorkTimeTo     : document.frmTime.txtWorkTimeTo.value		//警告条件 労働時間(to)
	,txtRestTime       : document.frmTime.txtRestTime.value			//警告条件 休憩時間
	,hidShiftRestCheck : document.frmTime.hidShiftRestCheck.value	//ｼﾌﾄ可能時間
	,hidKitenbi        : document.frmTime.hidKitenbi.value			//基点日
//明細画面からの引継---------
	,hidPhase            : document.frmTime.hidPhase.value				//ﾌｪｰｽﾞ
	,hidShiftTime        : document.frmTime.hidShiftTime.value			//ｼﾌﾄ開始時間
	,hidMaxRow           : document.frmTime.hidMaxRow.value				//表示行数
	,hidSessionId        : document.frmTime.hidSessionId.value			//ﾜｰｸ作成時SESSIONID
	,hidCreateDate       : document.frmTime.hidCreateDate.value			//ﾜｰｸ作成日時
	,hidChangeMotoCode   : document.frmTime.hidChangeMotoCode.value		//入替元社員CD
	,hidChangeMotoDate   : document.frmTime.hidChangeMotoDate.value		//入替元年月日
	,hidChangeMotoDateCopyTo   : document.frmTime.hidChangeMotoDateCopyTo.value		//入替元年月日(複写先)
	,hidChangeSakiCode   : document.frmTime.hidChangeSakiCode.value		//入替先社員CD
	,hidDateSpanFrom     : document.frmTime.hidDateSpanFrom.value		//『年月日⇔従業員』用日付(From)
	,hidDateSpanTo       : document.frmTime.hidDateSpanTo.value			//『年月日⇔従業員』用日付(To)
	,hidRadHyojiJouken   : document.frmTime.hidRadHyojiJouken.value	    //『年月日⇔従業員』用表示条件
	,hidSwitchShainCd    : document.frmTime.hidSwitchShainCd.value		//『年月日⇔従業員』用社員CD
	,hidSwitchDate       : document.frmTime.hidSwitchDate.value			//『年月日⇔従業員』用年月日
<%For xRow = 0 To cfArrayCount(apstrShiftData,2) / 2 - 1%>
	,hidKinmuKubun<%=xRow%> : $('#hidKinmuKubun<%=xRow%>').val()	//勤務区分
	,hidDay<%=xRow%>        : $('#hidDay<%=xRow%>').val()			//日付
	,hidOuen<%=xRow%>       : $('#hidOuen<%=xRow%>').val()			//応援ﾌﾗｸﾞ
	,hidSyaiCd<%=xRow%>     : $('#hidSyaiCd<%=xRow%>').val()		//社員CD
	,hidKigyo<%=xRow%>      : $('#hidKigyo<%=xRow%>').val()			//企業CD
	,hidTenpo<%=xRow%>      : $('#hidTenpo<%=xRow%>').val()			//店舗CD
	,hidBusyo<%=xRow%>      : $('#hidBusyo<%=xRow%>').val()			//部署CD
	,hidcel<%=xRow%>        : $('#hidCellText<%=xRow%>').val()		//選択時間
	,hidPatternCD<%=xRow%>  : $('#hidPatternCD<%=xRow%>').val()		//選択ﾊﾟﾀｰﾝCD
	,hidCopyFromToFlg<%=xRow%>  : $('#hidCopyFromToFlg<%=xRow%>').val()		//複写元先ﾌﾗｸﾞ
<%Next%>
	,hidFlagManageBusho : $("#idBushoSelector_FlagManageBusho").val()		//部署管理単位
    ,hidStartMode       : '<%=CStr(Request("hidStartMode"))%>'
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)){
			//処理正常
		}
	})


	if ($("#Ajax_divWait").css('display') == 'block'){
		//Wait画像が見えている場合、明細クリア
		$("#divMeisai").html('');
	}

}

//「シフト時間設定」読込処理
function afShiftSetExecute(vRow){

	//実働時間クリック途中はリセットされる
	apExtFlg = false;
	if (apBlinkTimer!=''){clearTimeout(apBlinkTimer);}
	if (apObjectNameFrom!=''){$("#" + apObjectNameFrom).css('visibility','visible');}
	asSetJitudouFromReset();

	//リセット
	$("#divShiftSet").html('');

	 //Ajax処理
	 $("#divShiftSet").load("../tef060/shiftSet.asp"
	, {
	 RowNumber         : vRow	//表示する行
	,hidKinmuKubun     : $('#hidKinmuKubun' + vRow).val()			//選択勤務区分
	,hidDay            : $('#hidDay' + vRow).val()					//日付
	,hidSyaiCd         : $('#hidSyaiCd' + vRow).val()				//社員CD
	,hidSyainNm        : EscapeSJIS($('#hidSyainNm' + vRow).val())	//氏名
	,hidKigyo          : $('#hidKigyo' + vRow).val()				//企業CD
	,hidTenpo          : $('#hidTenpo' + vRow).val()				//店舗CD
	,hidcel            : $('#hidCellText' + vRow).val()				//選択時間
	,hidShiftTime      : document.frmTime.hidShiftTime.value		//ｼﾌﾄ開始時間
	,selTenpo          : document.frmTime.selTenpoCd.value			//選択店舗CD
	,selBusyo          : document.frmTime.selBusyo.value			//選択部署CD
	,hidShiftPatternCd : $('#hidPatternCD' + vRow).val()			//シフトパターンCD
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)){
		//処理正常
			//Android2.x 対応
			agOpenPopupHideIdName = 'idDivMain';
			//画面表示
			cfOpenPopup('divShiftSet');
		}
	})
}

<%'
'************************************************************************
'*  JS関数名    : afShainAddExecute
'*  機能概要    : 「従業員追加 or 入替」読込処理
'*  引数        : vShainCode:入替元の社員CD
'*              : vRow:該当行番号
'*  備考        : 
'*  更新履歴    : Rev 14.9.22 勤怠シフト改修三次 by 内田
'************************************************************************
%>
function afShainAddExecute(vShainCode, vRow){

	//入力ﾁｪｯｸ
	for(jRow=0; jRow<=document.frmTime.hidMaxRow.value; jRow++){
		if (afCheckKinmuKubun(jRow)==false){return false;}
	}

	if (vShainCode == 0){
		//従業員追加の場合
		if ($('#idShainAddChangeFlg').val() == '0' && $('#idShainAddErrTable').val() == undefined){
			//一度読み込まれていて、前回エラー終了ではない場合はそのまま表示
			//Android2.x 対応
			agOpenPopupHideIdName = 'idDivMain';
			//画面表示
			cfOpenPopup('divShainAdd');
			return;
		}
		//ﾌﾗｸﾞをｾｯﾄ
		$('#idShainAddChangeFlg').val('0');
	}else{
		//従業員入替の場合
		if ($('#hidOuen' + vRow).val()=='1' && $('#hidKinmuKubun' + vRow).val().indexOf('O') >= 0 && $('#hidKinmuKubun' + vRow).val()!='O2' ){
            //応援者で勤務区分が公休以外の休暇設定の場合、入替不可
            alert("応援者で休暇のデータが存在する場合\n従業員の入替はできません。");
            return false;
		}
		//ﾌﾗｸﾞをｾｯﾄ
		$('#idShainAddChangeFlg').val('1');
	}

	//リセット
	$("#divShainAdd").html('');

	 //Ajax処理
	 $("#divShainAdd").load("../tef060/shain_add/shainAdd.asp"
	, {
	 hidShainCode   : vShainCode									//社員CD(0:従業員追加 1～:従業員入替)
	,hidKensaku     : document.frmSubShainAdd.hidKensaku.value	    //検索条件
	,selKigyo       : document.frmSubShainAdd.selKigyo.value		//選択企業CD
	,selTenpo       : document.frmSubShainAdd.selTenpo.value		//選択店舗INDEX
	,selTenpoCd     : document.frmSubShainAdd.selTenpoCd.value		//選択店舗CD
	,selBusyo       : document.frmSubShainAdd.selBusyo.value		//選択部署CD
	,hidDate        : document.frmSubShainAdd.hidDate.value			//選択日付(From)
	,hidDateCopyTo  : document.frmSubShainAdd.hidDateCopyTo.value	//複写先選択日付(From)
	,hidBaseDate    : document.frmSubShainAdd.hidBaseDate.value		//基点日
	,hidSessionId   : document.frmSubShainAdd.hidSessionId.value	//ﾜｰｸ作成時SESSIONID
	,hidCreateDate  : document.frmSubShainAdd.hidCreateDate.value	//ﾜｰｸ作成日時
	,hidcel         : $('#hidCellText' + vRow).val()				//選択時間
	,hidKaisiTime   : document.frmSubShainAdd.hidKaisiTime.value	//ｼﾌﾄ開始時間
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)){
		//処理正常
			//Android2.x 対応
			agOpenPopupHideIdName = 'idDivMain';
			//画面表示
			cfOpenPopup('divShainAdd');
		}
	})
}

<%'
'************************************************************************
'*  JS関数名    : asColorDiscription
'*  機能概要    : 時間設定色の説明レイヤー
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.22 新規作成 by 内田
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No12 by 吉村
'*              : Rev 23.5.24  V2A9-419 iOS16・Android12対応（s-1161） by 川上
'************************************************************************
%>
function asColorDiscription(){

var xHtml = "";

    //画面表示
    cfOpenPopup('divColorDescription', 50 , 100);

xHtml = xHtml + '<div class="common_search_div_title">';
xHtml = xHtml + '   <div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>';
xHtml = xHtml + '   <div style="float: left;">時間設定色の説明</div>';
xHtml = xHtml + '   <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubClose" alt="閉じる" class="PopupCloser img_right img_button" onclick="cfClosePopup();" />';
xHtml = xHtml + '   <div style="clear:both;"></div>';
xHtml = xHtml + '</div>';
xHtml = xHtml + '<table width="75%">';
xHtml = xHtml + '<tr>';
xHtml = xHtml + '<td width="65%">';
xHtml = xHtml + '<table width="90%">';
//自店舗情報
xHtml = xHtml + '<tr>';
xHtml = xHtml + '   <td width="25%" style="padding-top:10px;padding-bottom:10px;">';
xHtml = xHtml + '       <table width="100%" height="100%">';
xHtml = xHtml + '       <tr>';
xHtml = xHtml + '           <td style="height:10px" style="cursor:text;" class="border_Schedule_bold">';
xHtml = xHtml + '               <table height="100%" width="100%" style="border-collapse:collapse;">';
xHtml = xHtml + '               <tr>';
xHtml = xHtml + '               <td class="border_Schedule" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_YOTEI%>">&nbsp;</td>';
xHtml = xHtml + '               <td class="border_Schedule" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_YOTEI%>">&nbsp;</td>';
xHtml = xHtml + '               <td class="border_Schedule" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_YOTEI%>">&nbsp;</td>';
xHtml = xHtml + '               <td class="border_Schedule" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_YOTEI%>">&nbsp;</td>';
xHtml = xHtml + '               </tr>';
xHtml = xHtml + '               </table>';
xHtml = xHtml + '           </td>';
xHtml = xHtml + '       </tr>';
xHtml = xHtml + '       <tr>';
xHtml = xHtml + '           <td bgcolor="white" style="cursor:default;" class="border_Shift_bold">';
xHtml = xHtml + '               <table height="100%" width="100%" style="border-collapse:collapse;" class="border_Shift">';
xHtml = xHtml + '               <tr>';
xHtml = xHtml + '               <td class="border_Shift" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_SHIFT%>">&nbsp;</td>';
xHtml = xHtml + '               <td class="border_Shift" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_SHIFT%>">&nbsp;</td>';
xHtml = xHtml + '               <td class="border_Shift" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_SHIFT%>">&nbsp;</td>';
xHtml = xHtml + '               <td class="border_Shift" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_SHIFT%>">&nbsp;</td>';
xHtml = xHtml + '               </tr>';
xHtml = xHtml + '               </table>';
xHtml = xHtml + '           </td>';
xHtml = xHtml + '       </tr>';
xHtml = xHtml + '       </table>';
xHtml = xHtml + '   </td>';
xHtml = xHtml + '   <td width="10%" class="cell_center">&nbsp;</td>';
xHtml = xHtml + '   <td width="*" class="cell_left">自店舗情報</td>';
xHtml = xHtml + '</tr>';
//他部署情報
xHtml = xHtml + '<tr>';
xHtml = xHtml + '   <td width="25%" style="padding-top:10px;padding-bottom:10px;">';
xHtml = xHtml + '       <table width="100%" height="100%">';
xHtml = xHtml + '       <tr>';
xHtml = xHtml + '           <td style="height:10px" style="cursor:text;" class="border_Schedule_bold">';
xHtml = xHtml + '               <table height="100%" width="100%" style="border-collapse:collapse;">';
xHtml = xHtml + '               <tr>';
xHtml = xHtml + '               <td class="border_Schedule" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_YOTEI_OUEN%>">&nbsp;</td>';
xHtml = xHtml + '               <td class="border_Schedule" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_YOTEI_OUEN%>">&nbsp;</td>';
xHtml = xHtml + '               <td class="border_Schedule" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_YOTEI_OUEN%>">&nbsp;</td>';
xHtml = xHtml + '               <td class="border_Schedule" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_YOTEI_OUEN%>">&nbsp;</td>';
xHtml = xHtml + '               </tr>';
xHtml = xHtml + '               </table>';
xHtml = xHtml + '           </td>';
xHtml = xHtml + '       </tr>';
xHtml = xHtml + '       <tr>';
xHtml = xHtml + '           <td bgcolor="white" style="cursor:default;" class="border_Shift_bold">';
xHtml = xHtml + '               <table height="100%" width="100%" style="border-collapse:collapse;" class="border_Shift">';
xHtml = xHtml + '               <tr>';
xHtml = xHtml + '               <td class="border_Shift" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_SHIFT_OUEN%>">&nbsp;</td>';
xHtml = xHtml + '               <td class="border_Shift" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_SHIFT_OUEN%>">&nbsp;</td>';
xHtml = xHtml + '               <td class="border_Shift" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_SHIFT_OUEN%>">&nbsp;</td>';
xHtml = xHtml + '               <td class="border_Shift" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_SHIFT_OUEN%>">&nbsp;</td>';
xHtml = xHtml + '               </tr>';
xHtml = xHtml + '               </table>';
xHtml = xHtml + '           </td>';
xHtml = xHtml + '       </tr>';
xHtml = xHtml + '       </table>';
xHtml = xHtml + '   </td>';
xHtml = xHtml + '   <td width="10%" class="cell_center">&nbsp;</td>';
xHtml = xHtml + '   <td width="*" class="cell_left">他部署情報</td>';
xHtml = xHtml + '</tr>';
//他店舗情報
xHtml = xHtml + '<tr>';
xHtml = xHtml + '   <td width="25%" style="padding-top:10px;padding-bottom:10px;">';
xHtml = xHtml + '       <table width="100%" height="100%">';
xHtml = xHtml + '       <tr>';
xHtml = xHtml + '           <td style="height:10px" style="cursor:text;" class="border_Schedule_bold">';
xHtml = xHtml + '               <table height="100%" width="100%" style="border-collapse:collapse;">';
xHtml = xHtml + '               <tr>';
xHtml = xHtml + '               <td class="border_Schedule" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_YOTEI_TENPO%>">&nbsp;</td>';
xHtml = xHtml + '               <td class="border_Schedule" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_YOTEI_TENPO%>">&nbsp;</td>';
xHtml = xHtml + '               <td class="border_Schedule" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_YOTEI_TENPO%>">&nbsp;</td>';
xHtml = xHtml + '               <td class="border_Schedule" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_YOTEI_TENPO%>">&nbsp;</td>';
xHtml = xHtml + '               </tr>';
xHtml = xHtml + '               </table>';
xHtml = xHtml + '           </td>';
xHtml = xHtml + '       </tr>';
xHtml = xHtml + '       <tr>';
xHtml = xHtml + '           <td bgcolor="white" style="cursor:default;" class="border_Shift_bold">';
xHtml = xHtml + '               <table height="100%" width="100%" style="border-collapse:collapse;" class="border_Shift">';
xHtml = xHtml + '               <tr>';
xHtml = xHtml + '               <td class="border_Shift" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_SHIFT_TENPO%>">&nbsp;</td>';
xHtml = xHtml + '               <td class="border_Shift" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_SHIFT_TENPO%>">&nbsp;</td>';
xHtml = xHtml + '               <td class="border_Shift" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_SHIFT_TENPO%>">&nbsp;</td>';
xHtml = xHtml + '               <td class="border_Shift" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_SHIFT_TENPO%>">&nbsp;</td>';
xHtml = xHtml + '               </tr>';
xHtml = xHtml + '               </table>';
xHtml = xHtml + '           </td>';
xHtml = xHtml + '       </tr>';
xHtml = xHtml + '       </table>';
xHtml = xHtml + '   </td>';
xHtml = xHtml + '   <td width="10%" class="cell_center">&nbsp;</td>';
xHtml = xHtml + '   <td width="*" class="cell_left">他店舗情報</td>';
xHtml = xHtml + '</tr>';
//従業員マスタの勤務設定
xHtml = xHtml + '<tr>';
xHtml = xHtml + '   <td width="25%" style="padding-top:10px;padding-bottom:10px;">';
xHtml = xHtml + '       <table width="100%" height="100%">';
xHtml = xHtml + '       <tr>';
xHtml = xHtml + '           <td style="height:10px" style="cursor:text;" class="border_Schedule_bold">';
xHtml = xHtml + '               <table height="100%" width="100%" style="border-collapse:collapse;">';
xHtml = xHtml + '               <tr>';
xHtml = xHtml + '               <td class="border_Schedule" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_KINMU%>">&nbsp;</td>';
xHtml = xHtml + '               <td class="border_Schedule" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_KINMU%>">&nbsp;</td>';
xHtml = xHtml + '               <td class="border_Schedule" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_KINMU%>">&nbsp;</td>';
xHtml = xHtml + '               <td class="border_Schedule" style="height:10px" width="25%" bgcolor="<%=P_CON_COLOR_KINMU%>">&nbsp;</td>';
xHtml = xHtml + '               </tr>';
xHtml = xHtml + '               </table>';
xHtml = xHtml + '           </td>';
xHtml = xHtml + '       </tr>';
xHtml = xHtml + '       </table>';
xHtml = xHtml + '   </td>';
xHtml = xHtml + '   <td width="10%" class="cell_center">&nbsp;</td>';
xHtml = xHtml + '   <td width="*" class="cell_left">従業員マスタの勤務設定</td>';
xHtml = xHtml + '</tr>';
xHtml = xHtml + '</table>';
xHtml = xHtml + '</td>';
xHtml = xHtml + '<td width="*">上段：申請情報<BR />下段：シフト設定時間</td>';
xHtml = xHtml + '</tr>';
xHtml = xHtml + '</table>';

	//リセット
	$("#divColorDescription").html(xHtml);

}

//『年月日⇔従業員』切替処理
function asSwitchDateToShain(vJoukenVal, vShainCd, vDate){

	//表示条件を設定[1:年月日 2:従業員]
	if (vJoukenVal == '1'){
		document.frmTime.hidRadHyojiJouken.value = 2;
	}else{
		document.frmTime.hidRadHyojiJouken.value = 1;
	}
	//社員CDを設定
	document.frmTime.hidSwitchShainCd.value = vShainCd;
	//年月日を設定
	document.frmTime.hidSwitchDate.value = vDate;

	//ﾌｪｰｽﾞの設定
	document.frmTime.hidPhase.value = 3;

var jRow

	//入力ﾁｪｯｸ
	for(jRow=0; jRow<=document.frmTime.hidMaxRow.value; jRow++){
		if (afCheckKinmuKubun(jRow)==false){return false;}
	}

	//更新処理
	afMeisaiExecute();
}

//『週間シフト入力』リンク押下時
function asClickWeekShiftLink(){

	if (confirm('入力途中のデータはクリアされます。よろしいですか？')==false){
		return false;
	}

	//Submit()
	$('#idfrmMoveToTEF210').submit();
}

//『申請』リンク押下時
function asShowShinseiComment(){

	var jOption
	jOption = ''
	jOption = jOption + ',menubar = no'
	jOption = jOption + ',toolbar = no'
	jOption = jOption + ',location = no'
	jOption = jOption + ',status = no'
	jOption = jOption + ',resizable = yes'
	jOption = jOption + ',scrollbars = no'

	var jShain =  '';
	var jIdx;
	for (jIdx=0; jIdx<=document.frmTime.hidMaxRow.value; jIdx++){
		if (jShain==''){
			jShain = $('#hidSyaiCd' + jIdx).val();
		}else{
			jShain = jShain + ',' + $('#hidSyaiCd' + jIdx).val();
		}
	}
	document.frmShinseiComment.txtSyainCd.value = jShain;

	window.open('','subWindow',jOption);
	document.frmShinseiComment.target = 'subWindow';
	document.frmShinseiComment.submit();
}


/*---------------------------------------------*/
//休憩最大回数チェック ※Ajaxを用いて使用する
function afCheckRestMax_ByAjax(vMsgFlg){
var jConfirmMsg = MSG_COMF003;
	 //Ajax処理
	 $("#divRestMaxCheck").load("../tef060/checkrest_max.asp"
	, {
	 hidShiftTime    : document.frmTime.hidShiftTime.value			//ｼﾌﾄ開始時間
	,hidMaxRow       : document.frmTime.hidMaxRow.value				//表示行数
<%For xRow = 0 To cfArrayCount(apstrShiftData,2) / 2 - 1%>
	,hidcel<%=xRow%> : $('#hidCellText<%=xRow%>').val()		//選択時間
<%Next%>
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)){
			if ($('#hidRestCheckMax_Flag').val()==''){
				//更新確認メッセージ
				if(vMsgFlg == false){
				    jConfirmMsg = "複写元の合計シフト人数と表示の合計シフト人数が一致しませんが、\n更新してもよろしいですか？";
				}
				if (confirm(jConfirmMsg)==false){return false;}
				//更新処理
				afMeisaiExecute();
			}
		}
	})

	return true;
}
/*---------------------------------------------*/

/****** 休憩最大3回までチェック処理の関数 ******/

//シフト開始時間をセット
var STARTTIME = document.frmTime.hidafTimeShiftTime.value;

//休憩最大3回までチェック処理
function afCheckRestMax3(vArray){

	var jArr  = vArray;

	if (jArr.length > 0){
		//並び替え
		jArr = jArr.sort(func);

		//休憩の回数を計算
		var jIdx;
		var jRestCount = 0;
		var jEndTime = jArr[0][0];
		for (jIdx=0; jIdx<jArr.length; jIdx++){

			if ( jEndTime != jArr[jIdx][0] ){
				jRestCount = jRestCount + 1;
			}
			jEndTime = jArr[jIdx][1];
		}

		if (jRestCount > 3){
			alert('休憩時間は3回までしか入力できません。');
			return false;
		}
	}
	return true;
}

//sortする関数
function func(a,b){

	var jVal1 = a[0];
	var jVal2 = b[0];

	return asCompareTime(jVal1, jVal2);
}

//引数1の時間 - 引数2の時間 を算出(※戻り値の単位は分)
function asCompareTime(vTime1, vTime2){

	var jVal1 = vTime1;
	var jVal2 = vTime2;

	if (jVal1 < STARTTIME){
		jVal1 = String(Number(jVal1.substr(0,2)) + 24) + ':' + jVal1.substr(3,2);
	}
	if (jVal2 < STARTTIME){
		jVal2 = String(Number(jVal2.substr(0,2)) + 24) + ':' + jVal2.substr(3,2);
	}

	return asChangeTimeToMinute(jVal1) - asChangeTimeToMinute(jVal2);
}

//時分を分に変更
function asChangeTimeToMinute(vTime){

	return Number(vTime.substr(0,2)) * 60 + Number(vTime.substr(3,2));
}
/*********************************/


//シフトパターンリスト作成
function asLoadShiftPattern() {
    //パラメータ取得 
    var xDataMap = {
       lngLogonKigyoCd	    : document.frmTime.selKigyo.value
	  ,intSelTenpo		    : document.frmTime.selTenpoCd.value
	  ,intDisplaySetting	: P_CON_SHIFTPATTERN_DISPLAYSETTING
	}
    //Ajax実行
    $.ajaxSetup({timeout:10000, type:"POST", cache: false});
    $.ajax({
        url: "../../te/common/shift_pattern/ShiftPatternData_ajax.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            asConsoleLog(text);
            try {
                apShiftPatternData = $.parseJSON(text);
				for (xIdx = 0; xIdx < $("[name=selShiftPattern]").length; xIdx++) {
					//シフトパターンリスト作成
					asCreateOptions_ShiftType("idShiftPattern_" + xIdx,apShiftPatternData,true);
                }
                $("#idShiftPattern_0").hide();
                $("#idShiftPattern_0").show();
            } catch (e) {
                asConsoleLog(e);
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            //F12開発者ツールのコンソールにエラー内容を出力
            asConsoleLog(xhr);
            asConsoleLog(errorThrown);
        },
        complete: function(xhr, textStatus) {
            csSessionCheck_Ajax(xhr.responseText);
        }
    });
}

//F12開発者ツールのコンソールにエラー内容を出力
function asConsoleLog(vMessage) {
    if (window.console) {
        var xTmp = "[" + (+new Date()) + "]";
        window.console.log(xTmp, vMessage);
    }
}

<%
'************************************************************************
'*	Javascript関数名: asjGetColumnHideInfo
'*	機能概要		: 明細項目の非表示制御をクッキーから取得する
'*	引数			: vIdx ：INDEX(0～8)
'*	戻り値			: 表示する場合true
'*	備考			:
'*	更新履歴		: Rev 14.9.22 新規作成(勤怠シフト改善３次) by tamura
'************************************************************************
%>
function asjGetColumnHideInfo(vIdx) {
	var xVal = csGetCookie("HideDetail_" + $('#idSelect_Common_LogonKigyoCd').val());
	if (xVal == null) {
		return true;
	}
	return (xVal.charAt(vIdx) != "1");
}

<%
'************************************************************************
'*	Javascript関数名: asjGetMeisaiId
'*	機能概要		: 明細ID取得処理
'*	引数			: vIdx ：INDEX(0～8)
'*	備考			:
'*	更新履歴		: Rev 14.9.22 新規作成(勤怠シフト改善３次) by tamura
'************************************************************************
%>
function asjGetMeisaiId(vIdx) {

	var xId;
	switch(vIdx){
		case <%=P_CON_DISP_IDX_JYUGYOINKBN%>:
			xId = "idJyoinKbn" + vIdx;
			break;
		case <%=P_CON_DISP_IDX_JUGYOINCD%>:
			xId = "idJyugyoinCd";
			break;
		case <%=P_CON_DISP_IDX_SEINENGAPPI%>:
			xId = "idJyoinKbn" + vIdx;
			break;
		case <%=P_CON_DISP_IDX_KANRIKBN%>:
			xId = "idKanriKbn";
			break;
		case <%=P_CON_DISP_IDX_RANK%>:
			xId = "idJyoinKbn" + vIdx;
			break;
		case <%=P_CON_DISP_IDX_HYOUKA%>:
			xId = "idJyoinKbn" + vIdx;
			break;
		case <%=P_CON_DISP_IDX_SHINSEI%>:
			xId = "idShinsei";
			break;
		case <%=P_CON_DISP_IDX_KINMUKBN%>:
			xId = "idKinmuKubun";
			break;
		case <%=P_CON_DISP_IDX_PATTERN%>:
			xId = "idJyoinKbn" + vIdx;
			break;
	}
	return xId;
}
<%
'************************************************************************
'*	Javascript関数名: asjGetItemWidth
'*	機能概要		: 明細項目の幅を取得する
'*	引数			: vIdx ：INDEX(0～8)
'*	戻り値			: 該当列の幅を返す
'*	備考			:
'*	更新履歴		: Rev 14.9.22 新規作成(勤怠シフト改善３次) by tamura
'************************************************************************
%>
function asjGetItemWidth(vIdx){
	var xWidth;
	switch (vIdx -0){
		case 0:
			xWidth = <%=P_CON_WIDTH_JYUGYOINKBN%>;
			break;
		case 1:
			xWidth = <%=P_CON_WIDTH_JUGYOINCD%>;
			break;
		case 2:
			xWidth = <%=P_CON_WIDTH_SEINENGAPPI%>;
			break;
		case 3:
			xWidth = <%=P_CON_WIDTH_KANRIKBN%>;
			break;
		case 4:
			xWidth = <%=P_CON_WIDTH_RANK%>;
			break;
		case 5:
			xWidth = <%=P_CON_WIDTH_HYOUKA%>;
			break;
		case 6:
			xWidth = <%=P_CON_WIDTH_SHINSEI%>;
			break;
		case 7:
			xWidth = <%=P_CON_WIDTH_KINMUKBN%>;
			break;
		case 8:
			xWidth = <%=P_CON_WIDTH_PATTERN%>;
			break;
		defalut:
			xWidth = 0;
			break;
	}
	return xWidth;
}

<%
'************************************************************************
'*	Javascript関数名: asjToggleMeisaiItem
'*	機能概要		: 明細開閉処理、クッキー保存および項目サイズの取得
'*	引数			: vIdx ：INDEX(0～8)
'*					: vShow：表示する場合true
'*	備考			:
'*	更新履歴		: Rev 14.9.22 新規作成(勤怠シフト改善３次) by tamura
'************************************************************************
%>
function asjToggleMeisaiItem(vIdx, vShow) {
	//ヘッダー項目表示制御
	$("#idHeaderClosable" + vIdx).toggle(vShow);
	
	var xId;
	//明細ID取得
	xId = asjGetMeisaiId(vIdx);
	//明細表示制御
	for(var xCol =0; xCol < $("#idHiddenMeisaiRow").val(); xCol++){
		$("#" + xId + xCol).toggle(vShow);
	}

	var xWidth;	
	//該当項目の幅取得
	xWidth = asjGetItemWidth(vIdx);
	
	<%'クッキー保存 %>
	asjSaveColumnHideInfo(vIdx, vShow);
	return xWidth
}

<%
'************************************************************************
'*	Javascript関数名: asjResizeMeisai
'*	機能概要		: 明細開閉処理
'*	引数			: vWidth ：表示制御での可変サイズ
'*					: vShow  ：表示する場合true(サイズの調整で使用)
'*					: vTbl_InfoHeaderWidth  ：tbl_InfoHeader  の項目制御前サイズ
'*					: vDivMeisai_DataWidth  ：divMeisai_Data  の項目制御前サイズ
'*					: vTbl_InfoDataWidth    ：tbl_InfoData    の項目制御前サイズ
'*					: vDivMeisai_HeaderWidth：divMeisai_Headerの項目制御前サイズ
'*					: vDivMeisai_TimeWidth  ：divMeisai_Time  の項目制御前サイズ
'*	備考			:
'*	更新履歴		: Rev 14.9.22 新規作成(勤怠シフト改善３次) by tamura
'************************************************************************
%>
function asjResizeMeisai(vWidth, vShow, vTbl_InfoHeaderWidth, vDivMeisai_DataWidth, vTbl_InfoDataWidth, vDivMeisai_HeaderWidth, vDivMeisai_TimeWidth) {
	
	var xTbl_InfoHeaderWidth;
	var xDivMeisai_DataWidth;
	var xTbl_InfoDataWidth;
	var xDivMeisai_HeaderWidth;
	var xDivMeisai_TimeWidth;

	//表示・非表示の項目分幅調整
	if(vShow){
		xTbl_InfoHeaderWidth   = vTbl_InfoHeaderWidth   + vWidth -0;
		xDivMeisai_DataWidth   = vDivMeisai_DataWidth   + vWidth -0;
		xTbl_InfoDataWidth     = vTbl_InfoDataWidth     + vWidth -0;
		xDivMeisai_HeaderWidth = vDivMeisai_HeaderWidth - vWidth -0;
		xDivMeisai_TimeWidth   = vDivMeisai_TimeWidth   - vWidth -0;
	}else{
		xTbl_InfoHeaderWidth   = vTbl_InfoHeaderWidth   - vWidth -0;
		xDivMeisai_DataWidth   = vDivMeisai_DataWidth   - vWidth -0;
		xTbl_InfoDataWidth     = vTbl_InfoDataWidth     - vWidth -0;
		xDivMeisai_HeaderWidth = vDivMeisai_HeaderWidth + vWidth -0;
		xDivMeisai_TimeWidth   = vDivMeisai_TimeWidth   + vWidth -0;
	}
	//明細部サイズ変更
	$("#tbl_InfoHeader").width(xTbl_InfoHeaderWidth);
	$("#divMeisai_Data").width(xDivMeisai_DataWidth);
	$("#tbl_InfoData").width(xTbl_InfoDataWidth);
	$("#divMeisai_Header").width(xDivMeisai_HeaderWidth);
	$("#divMeisai_Time").width(xDivMeisai_TimeWidth);
	
	//幅再調整
	asSetScrollTablePosition(vShow);
	asSetScrollDivPosition();
	
}

<%
'************************************************************************
'*	Javascript関数名: asjSaveColumnHideInfo
'*	機能概要		: 明細項目の表示・非表示制御をクッキーに保存する
'*	引数			: vIdx ：INDEX(0～8)
'*					: vShow：表示する場合true
'*	備考			:
'*	更新履歴		: Rev 14.9.22 新規作成(勤怠シフト改善３次) by tamura
'************************************************************************
%>
function asjSaveColumnHideInfo(vIdx, vShow) {
	var xVal = csGetCookie("HideDetail_" + $('#idSelect_Common_LogonKigyoCd').val());
	if (xVal.length < <%=P_CON_MEISAI_DISP_CONTROL_ITEM_COUNT%>) {
		xVal = "000000000";
	}
	var newVal = "";
	for (var xCol = 0; xCol < <%=P_CON_MEISAI_DISP_CONTROL_ITEM_COUNT%>; xCol++) {
		if (xCol == vIdx) {
			newVal = newVal + (vShow ? "0" : "1");
		} else {
			newVal = newVal + xVal.charAt(xCol);
		}
	}
	<%'クッキー保存 %>
	csSetCookie("HideDetail_" + $('#idSelect_Common_LogonKigyoCd').val(), newVal);
}
//-->
</script>
<%
End Sub
%>

<%
Sub asJavaScript_MeisaiMail()
'************************************************************************
'*  関数名　　: Sub asJavaScript_MeisaiMail()
'*  機能概要　: 明細部(メール送信)のJavaScript関数
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.9.14 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

/*************************
　読込時処理
*************************/

$(function () {

/**画面表示処理**/

	//検索ﾎﾞﾀﾝ・メール送信ﾎﾞﾀﾝ・更新ﾎﾞﾀﾝ・戻るﾎﾞﾀﾝ表示
	$('#imgSearch').show();
	$('#imgMailSend').show();
	$('#imgBackToPreURL').show();


	//------------------------------------------------
	// 全選択ボタン押下時処理
	//------------------------------------------------
	$("#btnSelectAll").click(function () {
		$('[name=chkMailSend]:enabled').attr('checked',true);
	});

	//------------------------------------------------
	// 全選択解除ボタン押下時処理
	//------------------------------------------------
	$("#btnSelectCancel").click(function () {
		$('[name=chkMailSend]:enabled').attr('checked',false);
	});

})

//-->
</script>
<%
End Sub
%>