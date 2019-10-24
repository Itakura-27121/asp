<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/haisocommon2.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="common/html.asp"-->
<!--#INCLUDE FILE="common/javascript.asp"-->
<!--#INCLUDE FILE="common/vbscript_meisai.asp"-->
<!--#INCLUDE FILE="common/UserActionLog.asp"-->
<%
'************************************************************************
'*  ファイル名	: meisai_iphone.asp
'*  機能概要	: 明細画面を表示(iphone向け)
'*  備考		:
'*  更新履歴	: 2011/03/31 Rev 11.3.31 新規作成 by 鈴木
'*				: Rev 11.11.9 ﾏﾙﾁ端末対応 by 神田
'*				: Rev 12.2.14 操作ログ出力対応
'*				:             haisocommon→haisocommon2に変更 kensakuと合わせる為で内容の変更は無い by 田坂
'*				: Rev 12.5.31 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	Dim agResWKTime

	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	If Session("Wk_ComType") = "3" Then
		Call csCheckUseFunction("GHF010")
	Else
		Call csCheckUseFunction("GHF110")
	End If

	'DB接続
	If Not(cfConnectDatabase) Then
		'ｴﾗｰﾛｸﾞ出力
		Call csOutputLogTxt(err.number, "asMain(meisai.asp):ﾃﾞｰﾀﾍﾞｰｽ接続失敗", "Error","ghf110")
		Call asDisplayMsg(99)
		Response.End
	End If
	
	'ﾒｲﾝ処理
	Call asMain
	
	Call cfSrchWriteEndLog(false,agResWKTime)
	
	'DB接続解除
	Call cfCloseDatabase

%>

<%
Sub asMain()

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub
	
	Server.ScriptTimeout=600
	
	'引継値取得
	Call asGetPostValues()
	
	'M_店舗から地区CDを抽出
	If Not afGetChikuCode Then
		Call asDisplayMsg(agintError)
		Exit Sub
	End If
	
	' 発注入力日が過去になっていないかチェック
	If afChkHacchuDay() = False Then
		Call asDisplayMsg(agintError)
		Exit Sub
	End If
	
	If agintWkFlg = "1" Then
		'ワーク未作成の場合
		
        '操作ログ出力(検索開始時)
        Call asPutUserActionLog_Search_Start(Request.Form("hidZumi"),Request.Form("selKensu"),Request.Form("hidPhase"),Request.Form("selHBunrui"),Request.Form("selShiiresaki"),Request.Form("selDaibunrui"),Request.Form("txtSyokuzai"),Request.Form("hidBaseDay"))

		'操作監視履歴作成処理－検索実行時にログ作成
		agResWKTime = Format(Now, "yyyy/mm/dd") & " " & Format(Now,"hh:nn:ss")
		Call cfSrchWriteLog(False, agResWKTime)
		
		'WK作成
		If Not afCreateWK() Then
			Call asDisplayMsg(agintError)
			Exit Sub
		End If
		
	Else
		'ワークが既に作成されている場合
		Select Case agintPhase
			Case 1,0
				
				'WKの更新
				If Not afUpdateWK() Then
					Call asDisplayMsg(agintError)
					Exit Sub
				End If
				
			Case 3
				
				'WKの更新
				If Not afUpdateWK() Then
					Call asDisplayMsg(agintError)
					Exit Sub
				End If
				
				'WK→H_発注予定F
				If Not afUpdateYoteiF() Then
					Call asDisplayMsg(agintError)
					Exit Sub
				End If
				
				'メッセージ表示
				Call asDisplayMsg(1)
				
				Exit Sub
		End Select
	End If	

	'WKﾃﾞｰﾀ取得
	If Not afGetWK() Then
	    If (agintWkFlg = "1") And (agintError = SQL_DATA_NONE) Then
            '操作ログ出力(検索終了時)
            Call asPutUserActionLog_Search_End(aglngRecCnt)
	    End If
		Call asDisplayMsg(agintError)
		Exit Sub
	End If

	'納品日ラベル取得
	If Not afGetLblNouhinbiDate() Then
		Call asDisplayMsg(agintError)
		Exit Sub
	End If

	'HTML作成
	Call asMakeHTML
	
	If agintWkFlg = "1" Then
        '操作ログ出力(検索終了時)
        Call asPutUserActionLog_Search_End(aglngRecCnt)
	End If

End Sub
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: asMakeHTML() 
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/09/24 Ver 001 版数を001とする  by 山村
'*  　　　　　: 2005/07/12 Ver 002 科目対応  by toho大森
'*            : 2008/04/25 Rev 8.4.25 [食材名]での絞込機能追加対応　by 大庭 
'*            : 2009/01/18 Rev 9.2.18 イートアンド対応　by M.Iiduka
'*            : Rev 12.2.27 金額入力チェック変更(10桁→8桁)by 田坂
'************************************************************************
%>
<html>
<head>
<%
' ヘッダ出力
Call asHTMLHeaderMeisai_Webkit()
%>
<script Language="JavaScript">
<!--
// 開いている食材詳細インデックス
var openedIndex = ""
// 初期選択日付インデックス
var selectedIndex = 0
// サブウィンドウ
var subWin;
function asWindowClose()
{
	if (subWin != null){
		if (subWin.closed == false){
			subWin.close();
		}
	}
}

// 摘要入力ポップアップを開く
function afPopupTekiyou(xShokuCd, xDisp){
	var xURL;
	
	xURL = "../ghf270/update.asp";
	xURL = xURL + "?hidSakuseiDate=<%= agstrWkTime%>";
	xURL = xURL + "&hidSyokuzaiCd=" + xShokuCd;
	xURL = xURL + "&hidTable=WH_週間発注入力";
	xURL = xURL + "&hidBaseday=<%= agstrBaseDay%>";
	xURL = xURL + "&hidDispFlg=" + xDisp;
	asWindowClose();
//	subWin = window.open(xURL, 'winTekiyoMongon', 'Width=850,Height=400');
	subWin = window.open(xURL, 'winTekiyoMongon', '');
	subWin.focus();
}

// 更新前チェック
function ChkKoushin()
{
	var result = true;
	var xSeigen;
	var xSeigenWeek;
	var xSuSummary;
	var xFocusDay;
	// テキストボックスを順次チェック
	$(".txtAmount").each(function(){
		
		// インデックス取得
		var indexDay = $(this).attr("id").slice(-1);
		var indexFood = $(this).attr("id").slice(-5).slice(0,3);
		
		// 発注量制限チェック用の変数取得・初期化（週の最初のみ）
		if (indexDay == "0") {
			xSeigen     = parseFloat($("#idSeigenCalc_Seigen_" +indexFood).val());
			xSeigenWeek = parseFloat($("#idSeigenCalc_SeigenWeek_" +indexFood).val());
			xSuSummary  = 0;
			xFocusDay   = "";
		}
		
		// 入力可の場合のみチェック実行
		if ($(this).attr("disabled") != true) {
			
			// 発注数量チェック
			if (csIsNumeric2($(this).attr("id"), 7, 1) == false) {
				//BtnDisabledChange(false);
				result = false;
				return false;
			}
			// 桁数チェック
			var xAmount = $(this).val();
			if (xAmount > 9999999.9){
				alert("入力桁数の制限を超えています");
				$(this).focus();
				result = false;
				return false;
			}
			// マイナスチェック
			if (xAmount < 0){
				alert("発注量はマイナス入力できません");
				$(this).focus();
				result = false;
				return false;
			}
			// 金額桁数チェック
			var xIrisu = $("#idIrisu_" +indexFood).val();
			var xTanka = $("#idTanka_" +indexFood).val();
			if (xAmount*xIrisu*xTanka >99999999) {
				alert("金額桁数が制限を超えています");
				$(this).focus();
				result = false;
				return false;
			}
			// 発注量制限チェック ※制限設定ありかつ入力有りの場合のみ
			//if ((xSeigen > 0) && (xAmount > xSeigen)) {
			//	alert("発注量制限数を超えています");
			//	$(this).focus();
			//	result = false;
			//	return false;
			//}
			// 週間発注量制限チェック用のデータを取得
			if ((xAmount != '') && (xFocusDay == "")) {
				// フォーカス移動可能な日を保持しておく
				xFocusDay = indexDay;
			}
		}
		
		// 週間発注量制限チェック
		if ((xSeigenWeek > 0) && ($(this).val() != "")) {
			xSuSummary += parseFloat($(this).val());
			if (xSuSummary > xSeigenWeek) {
				alert("週間合計の発注量制限数を超えています");
				$("#idFoodAmount_" + indexFood + "_" + xFocusDay).focus();
				result = false;
				return false;
			}
		}
		
	});
	// チェック結果返却
	return result;
}

// 食材詳細の表示切替処理
function afFoodDetailToggle(index) {
	// 既に開いている食材詳細を閉じる
    if ((openedIndex != "") && (openedIndex != index)) {
         afFoodDetailToggle(openedIndex);
    }
    // 指定インデックスの食材詳細の表示切替
    if (document.getElementById("divFoodDetail_" + index).style.display == "none") {
		$("#fontDispSwitch_" + index).css("-webkit-transform", "rotate(0deg)");
		document.getElementById("divFoodDetail_" + index).style.display = "block";
		openedIndex = index;
    } else {
		$("#fontDispSwitch_" + index).css("-webkit-transform", "rotate(-90deg)");
		document.getElementById("divFoodDetail_" + index).style.display = "none";
		openedIndex = "";
    }
}

$(function(){
	
	// 選択日付変更時処理(iPhone)
	$(".btnShiftDate").click(function() {
		// 選択中の日付を非表示
		$(".divDay_" + selectedIndex).css("display", "none");
		// 次の選択日付を表示
		if ($(this).attr("id") == "btnShiftDateLeft") {
			afChgFoodDetailHeaderColor(selectedIndex-1, selectedIndex);
			selectedIndex = selectedIndex - 1;
		} else {
			afChgFoodDetailHeaderColor(selectedIndex+1, selectedIndex);
			selectedIndex = selectedIndex + 1;
		}
		$(".divDay_" + selectedIndex).css("display", "block");
		// 選択日付変更ボタンのdisabled制御
		$("#btnShiftDateLeft").attr("disabled", (selectedIndex == 0));
		$("#btnShiftDateRight").attr("disabled", (selectedIndex == 6));
		
		//選択日付を保持
		document.frmKoushin.hidDaySelectIndex.value = selectedIndex;
	});
	
	// 初期表示
	if (document.frmKoushin.hidDaySelectIndex.value != ''){
	//選択日付有り
		selectedIndex = Number(document.frmKoushin.hidDaySelectIndex.value);
		$(".divDay_0").css("display", "none");
		$(".divDay_" + selectedIndex).css("display", "block");
		afChgFoodDetailHeaderColor(selectedIndex, "0");
		// 選択日付変更ボタンのdisabled制御
		$("#btnShiftDateLeft").attr("disabled", (selectedIndex == 0));
		$("#btnShiftDateRight").attr("disabled", (selectedIndex == 6));
	}else{
	//選択日付無し
		afChgFoodDetailHeaderColor("0", "");
	}
	
	// 加減算ボタン押下時処理
    $(".btnAmountAdd, .btnAmountMinus").click(function(){
		// インデックス取得
        var indexDay = selectedIndex;
        var indexFood = $(this).attr("id").slice(-3);
        var idFoodAmount = "idFoodAmount_" + indexFood + "_" + indexDay
        // 入力不可
        if ($("#" + idFoodAmount).attr("disabled") == true) {
			return;
        }
        // 数値操作
        var oldAmount
        var newAmount
        oldAmount = $("#" + idFoodAmount).val();
        if ($(this).val() == "＋") {
            // 加算処理
            if (oldAmount == "") {
                newAmount = 1;
            } else {
                newAmount = parseFloat(oldAmount) + 1;
            }
            
        } else {
            // 減算処理
            if (oldAmount == "") {
                newAmount = "";
            } else {
                newAmount = parseFloat(oldAmount) - 1;
                if (newAmount < 0) {
                    newAmount = 0;
                }
            }
        }
        if (isNaN(newAmount) == false) {
			$("#" + idFoodAmount).val(newAmount);
			$("#" + idFoodAmount).change();
        }
    });
    
    // テキスト入力変更時処理
    $(".txtAmount").change(function() {
		// 詳細情報の週間表示に変更を反映
		var number = $(this).attr("value");
		if (number == "") {
			$("#tdFoodDetailField_" + $(this).attr("id").slice(-5)).html("");
		}
		 else {
			if (isNaN(parseFloat(number)) == false)  {
				$("#tdFoodDetailField_" + $(this).attr("id").slice(-5)).html(number);
			}
		}
		
    });
    
    // テキスト入力ブラー時処理
    /*
    $(".txtAmount").focus(function(event) {
		// 表示場所を移動
		var indexFood = $(this).attr("id").slice(-5).slice(0,3);
		myScroll.scrollToElement(document.getElementById('anchor_' + indexFood), '0');
    });
    */
    
    // ページ変更ボタン押下時処理
	$(".btnPageChange").click(function(event) {
		// 入力チェック
		if (ChkKoushin() == false) {
			return;
		}
		// 再読込み
		if ($(this).val() == "次のデータ") {
			frmKoushin.hidPageHoukou.value = 1;
		} else {
			frmKoushin.hidPageHoukou.value = 2;
		}
		frmKoushin.submit();
	})
	
    // 更新ボタン押下時処理
    var jSubmitFlg = true;
    $(".tblSubmitBtn").click(function(){
		//押下不可判断
		if (jSubmitFlg == false){
			//処理終了
			return;
		}
		//押下不可処理
		jSubmitFlg = false;
		// 入力チェック
		if (ChkKoushin() == false) {
			//押下可
			jSubmitFlg = true;
			return;
		}
		// 再読込み
		frmKoushin.hidPhase.value=3;
		frmKoushin.submit();
    });
    
    // 戻るボタン押下時処理
    $("#fontArrowBtnBack").click(function(){
		// 確認メッセージ表示
		if(confirm("更新されていないデータは破棄されます。週間発注入力を続けますか？") == true) {
			return ;
		}
		// 戻るフォームをサブミット
		document.frmBackKensaku.submit();
    });
    
});

// 選択日付変更時、詳細情報部のテーブルヘッダ色を変更
function afChgFoodDetailHeaderColor(xDay, xDayPrev) {
	$(".tdFoodDetailHeader_" + xDay).css("background", "-webkit-gradient(linear, left top, left bottom, from(#9370db), to(#4b0082))");
	$(".tdFoodDetailHeader_" + xDayPrev).css("background", "-webkit-gradient(linear, left top, left bottom, from(#0000ff), to(#191970))");
}

<%
Call csFuncIsNumeric
%>
//-->
</script>
<style type="text/css">
<!--

.divDay_0{display:block;}
.divDay_1{display:none;}
.divDay_2{display:none;}
.divDay_3{display:none;}
.divDay_4{display:none;}
.divDay_5{display:none;}
.divDay_6{display:none;}

.txtAmount_0 {width:100%;}
.txtAmount_1 {width:100%;}
.txtAmount_2 {width:100%;}
.txtAmount_3 {width:100%;}
.txtAmount_4 {width:100%;}
.txtAmount_5 {width:100%;}
.txtAmount_6 {width:100%;}

.tdFoodDetailHeader_0 {font-size: 9pt;}
.tdFoodDetailHeader_1 {font-size: 9pt;}
.tdFoodDetailHeader_2 {font-size: 9pt;}
.tdFoodDetailHeader_3 {font-size: 9pt;}
.tdFoodDetailHeader_4 {font-size: 9pt;}
.tdFoodDetailHeader_5 {font-size: 9pt;}
.tdFoodDetailHeader_6 {font-size: 9pt;}

table.TblFntSize_10 tr td{
	font-size:10pt;
}

-->
</style>
</head>
<body>
	<%' ヘッダ部%>
	<div id="header">
		<%Call asMakeCommandHtml()%>
	</div>
	<%
	'戻るフォームの作成
	Call asHTMLReturnForm_Webkit()
	%>

	<%'明細部%>
	<div id="wrapper">
	    <div id="scroller">
			<%Call asMakeMeisaiHtml()%>
		</div>
	</div>

	<%'フッタ部%>
	<div id="footer">
		<%Call asMakeFooterHtml()%>
	</div>
</body>
<%
End Sub
%>

<%
Sub asMakeCommandHtml()
'************************************************************************
'*	関数名		: Sub asMakeCommandHtml()
'*	機能概要	: コマンド部作成HTML
'*	引数		: 無し
'*	備考		: 
'*	更新履歴	: Rev 11.11.9 新規作成 by 神田
'*				: Rev 12.5.31 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
Dim xIdx
%>
	<table width="100%" style="position:relative; top:1px;">
	<tr>
	    <td width="5px">
	    </td>
	    <%'戻るボタン%>
	    <td align="left" width="85px">
			<div id="divArrowBtnBack" style="width:60px; height:36px; position:relative; top:0px; left:0px;" >
				<canvas id="canvasArrowBtnBack" width="60px" height="36px"></canvas>
				<font class="arrowBtn" id="fontArrowBtnBack">戻　る</font>
				<script>
				<!--
				cfArrowBoxFill("canvasArrowBtnBack", 60, 36, 9, 4, "left");
				cfArrowBoxStroke("canvasArrowBtnBack", 60, 36, 9, 4, "left", "dimgray");
				-->
				</script>
			</div>
	    </td>
	    <%'日付選択ボタン%>
	    <td align="right" width="20px">
            <button class="btnShiftDate" id="btnShiftDateLeft" disabled>
				<font> < </font>
			</button>
        </td>
	    <td width="*">
			<%For xIdx = 0 To 6%>
				<%
				Dim dayWeekDayNumber
				Dim dayFontColor
				dayWeekDayNumber = WeekDay(DateAdd("d", xIdx, agstrBaseDay))
				Select Case dayWeekDayNumber
					Case 7
						dayFontColor = "blue"
					Case 1
						dayFontColor = "red"
					Case Else
						dayFontColor = "white"
				End Select
				%>
			<div class="divDay_<%= xIdx%>" align="center">
				<p style="line-height:15px;">
					<font style="color:white;font-size:8pt;margin-top:-3px;"><% = apstrLblNouhinbiDate %></font><br>
					<font style="color:white;font-size:12pt;"><%= Right(Format(DateAdd("d", xIdx, agstrBaseDay), "yyyy/mm/dd"), 5)%></font><br>
					<font style="color:<%= dayFontColor%>;font-size:11pt;">(<%= WeekDayName(dayWeekDayNumber, True)%>)</font><br>
				</p>
			</div>
            <%Next%>
        </td>
		<td align="left" width="20px">
            <button class="btnShiftDate" id="btnShiftDateRight">
				<font> > </font>
			</button>
        </td>
        <%'更新ボタン%>
	    <td align="right" width="95px">
	        <table width="80px" class="tblSubmitBtn" align="right">
	            <tr><td nowrap align="center">更　新</td></tr>
	        </table>
	    </td>
	    <td width="5px">
	    </td>
	</tr>
	</table>
<%
End Sub
%>

<%
Sub asMakeMeisaiHtml()
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiHtml()
'*  機能概要　: 明細部作成HTML
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.11.9 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xCol
Dim xLoopCnt
Dim xType(6,1)		'予約数量表示用
Dim xWeekDay		'発注曜日
Dim xTekiyoDisp		'摘要有無表示
Dim xTekiyoInputKbn	'摘要入力用引数
Dim xTextType		'ﾃｷｽﾄﾀｲﾌﾟ(iPad:number / Android:text)
	
	'ﾃｷｽﾄﾀｲﾌﾟ
	If cfEqDeviceType(G_CON_DEVICE_IOS) Then
		xTextType = "number"
	Else
		xTextType = "text"
	End If

	xWeekDay = WeekDay(agstrHattyuDay)
%>
		<div id="divFoodMeisaiBody" class="foodMeisaiBody" style="margin-top:7px;">
			<form action="meisai_iphone.asp" method="post" name="frmKoushin" target="_self">
				<%'▼▼▼▼▼▼▼ 食材別ループ ▼▼▼▼▼▼▼%>
				<%For xLoopCnt = 0 To UBound(agstrWkData,2)%>
					<%
					'インデックス
					Dim index
					Dim index2
					index  = Right("000" & CStr(xLoopCnt), 3)
					index2  = Right("000" & CStr(xLoopCnt+1), 3)
					'日付別に表示方法を設定
					xTekiyoInputKbn=""
					'▽▽▽▽▽▽▽ 日別ループ ▽▽▽▽▽▽▽
					For xCol = 0 To 6
						xType(xCol,0) = ""
						xType(xCol,1) = "idFoodAmount_" & index & "_" & xCol
						Select Case agstrWkData(xCol+G_CON_WKCOL_NOUHIN0,xLoopCnt)
							Case "-1", "0"	'範囲外、入力不可
								xType(xCol,0) = "disabled"
							Case Else	'入力可
								If agintPhase <> "0" Then	
									'確定入力
									If CStr(agstrWkData(xCol+G_CON_WKCOL_NOUHIN0,xLoopCnt)) <> CStr(xWeekDay) Then
										xType(xCol,0) = "disabled"
									End If
								End If					
						End Select
						agstrWkData(xCol+G_CON_WKCOL_SU0,xLoopCnt) = afNull(agstrWkData(xCol+G_CON_WKCOL_SU0,xLoopCnt))
						If xType(xCol,0) = "" Then
							xTekiyoInputKbn=xTekiyoInputKbn & "1"
						Else
							xTekiyoInputKbn=xTekiyoInputKbn & "0"
						End If
					Next
					'△△△△△△△ 日別ループ △△△△△△△
					'規格に入力が存在する場合【】で囲む
					If agstrWkData(G_CON_WKCOL_KIKAKU,xLoopCnt) <> "" Then
						agstrWkData(G_CON_WKCOL_KIKAKU,xLoopCnt) = "&nbsp;【" & agstrWkData(G_CON_WKCOL_KIKAKU,xLoopCnt) & "】"
					End If
					'適用表示の判断
					If Request("hidTekiyoDispKbn")="1" then
						If agstrWkData(G_CON_WKCOL_TEKIYOCD0,xLoopCnt)<>"0" or agstrWkData(G_CON_WKCOL_TEKIYOCD1,xLoopCnt)<>"0" or agstrWkData(G_CON_WKCOL_TEKIYOCD2,xLoopCnt)<>"0" or agstrWkData(G_CON_WKCOL_TEKIYOCD3,xLoopCnt)<>"0" or agstrWkData(G_CON_WKCOL_TEKIYOCD4,xLoopCnt)<>"0" or agstrWkData(G_CON_WKCOL_TEKIYOCD5,xLoopCnt)<>"0" or agstrWkData(G_CON_WKCOL_TEKIYOCD6,xLoopCnt)<>"0" _
						  or agstrWkData(G_CON_WKCOL_TEKIYO0,xLoopCnt)<>"" or agstrWkData(G_CON_WKCOL_TEKIYO1,xLoopCnt)<>"" or agstrWkData(G_CON_WKCOL_TEKIYO2,xLoopCnt)<>"" or agstrWkData(G_CON_WKCOL_TEKIYO3,xLoopCnt)<>"" or agstrWkData(G_CON_WKCOL_TEKIYO4,xLoopCnt)<>"" or agstrWkData(G_CON_WKCOL_TEKIYO5,xLoopCnt)<>"" or agstrWkData(G_CON_WKCOL_TEKIYO6,xLoopCnt)<>"" Then
							xTekiyoDisp = "有"
						Else
							xTekiyoDisp ="&nbsp;"
						End If
					End If
					%>
				<%'食材情報表示部%>
				<a id="anchor_<%= index2%>"></a>
				<table class="tbl_radius tbl_shadow tbl_foodmeisai" style="width:97%;">
				<tr style="height:24px;">
				    <td width="35px" align="center">
				        <button class="disabledSwitchBtn" onclick="afFoodDetailToggle('<%=index%>');return false;" id=button1 name=button1>
				            <font id="fontDispSwitch_<%=index%>">▼</font>
				        </button>
				    </td>
				    <td align="left">
				        <font style="font-size:10pt; font-weight:bolder;">
							<%= agstrWkData(G_CON_WKCOL_SYOKUNM, xLoopCnt) & agstrWkData(G_CON_WKCOL_KIKAKU, xLoopCnt)%>
							<%'　入り数が1以外の場合表示%>
							<%If (agstrWkData(G_CON_WKCOL_IRISU,xLoopCnt) <> "1") Then%>
							<font color="blue">(入数:<%= agstrWkData(G_CON_WKCOL_IRISU,xLoopCnt)%>)</font>
							<%End If%>
						</font>
				    </td>
				</tr>
				<tr>
				    <td colspan="3">
				        <div id="divFoodDetail_<%=index%>" style="display:none;">
				            <table align="center" style="width:97%; margin-bottom:5px;" class="TblFntSize_10">
				            <tr>
				                <td colspan="3"><hr size="1"></td>
				            </tr>
				            <tr>
								<td width="60px">食材CD</td>
								<td width="10px">：</td>
								<td width="*"><%= agstrWkData(G_CON_WKCOL_SYOKUCD, xLoopCnt)%></td>
							</tr>
							<tr>
								<td>仕入先名</td>
								<td>：</td>
								<td><%= agstrWkData(G_CON_WKCOL_GYOSYANM, xLoopCnt)%></td>
							</tr>
							<tr>
								<td>単価</td>
								<td>：</td>
								<td><%= FormatNumber(agstrWkData(G_CON_WKCOL_TANKA,xLoopCnt),2,,,-1)%></td>
							</tr>
							<tr>
								<td>
									<%If agstrWkData(G_CON_WKCOL_TEKIYO,xLoopCnt)<>"0" And xTekiyoInputKbn<>"0000000" Then%>
									<a href="javascript:afPopupTekiyou('<%=agstrWkData(G_CON_WKCOL_SYOKUCD,xLoopCnt)%>', '<%=xTekiyoInputKbn%>');">摘要</a>
									<%Else%>
									摘要
									<%End If%>
								</td>
								<td>：</td>
								<td><%= xTekiyoDisp%></td>
							</tr>
							<tr>
				                <td colspan="3">
									<table width="100%" class="tbl_radius tbl_border">
									<tr align="center" class="cell_header" style="height:20px;font-size:9pt;">
										<%For xIdx = 0 To 6%>
										<td class="tdFoodDetailHeader_<%=xIdx%>"><%= Right(Format(DateAdd("d", xIdx, agstrBaseDay), "yyyy/mm/dd"), 5)%></td>
										<%Next%>
									</tr>
									<tr align="right" class="cell_field" style="height:20px;">
										<%For xIdx = 0 To 6%>
										<td id="tdFoodDetailField_<%=index%>_<%=xIdx%>"><%=agstrWkData(xIdx+G_CON_WKCOL_SU0,xLoopCnt)%></td>
										<%Next%>
									</tr>
									</table>
								<td>
				            </tr>
				            </table>
				        </div>
				    </td>
				</tr>
				</table>
				<%'発注数量入力部%>
				<table style="width:97%;">
				<tr style="height:40px;">
				    <td align="right" width="*">
						<font style="font-size:8pt;">当週累計</font><br>
						<font style="font-size:11pt;"><%= agstrWkData(G_CON_WKCOL_RUIKEI, xLoopCnt)%></font>
				    </td>
				    <td width="5px">
						</td>
				    <td width="75px">
						<%For xCol = 0 To 6%>
						<div class="divDay_<%= xCol%>" align="center">
							<%If xType(xCol,0) = "disabled" Then%>
							<input type="<%=xTextType%>" style="width:100%" id="<%= xType(xCol,1)%>" class="txtAmount number" value="<%=agstrWkData(xCol+G_CON_WKCOL_SU0,xLoopCnt)%>" disabled>
							<input type="hidden" name="txtSu<%= xCol%>" value="<%=agstrWkData(xCol+G_CON_WKCOL_SU0,xLoopCnt)%>">
							<%Else%>
							<input type="<%=xTextType%>" name="txtSu<%= xCol%>" value="<%=agstrWkData(xCol+G_CON_WKCOL_SU0,xLoopCnt)%>" id="<%= xType(xCol,1)%>" maxlength="9" class="txtAmount txtAmount_<%= xCol%> number">
							<%End If%>
						</div>
						<%Next%>
				    </td>
				    <td width="50px" align="left">
						<font style="font-size:9pt;"><%= agstrWkData(G_CON_WKCOL_TANI,xLoopCnt)%></font>
				    </td>
					<%If Request("chkBtnDisp") = "1" Then%>
					<td width="55px">
						<input type="button" id="inputFoodAmountAdd_<%=index%>" class="btnAmountAdd"   value="＋" />
				    </td>
				    <td width="55px">
						<input type="button" id="inputFoodAmountMinus_<%=index%>" class="btnAmountMinus" value="－" />
				    </td>
				    <%End If%>
				</tr>
				<tr style="height:1px;">
					<%If Request("chkBtnDisp") = "1" Then%>
					<td colspan="6">
					<%Else%>
					<td colspan="4">
					<%End If%>
						<input type="text" onfocus="this.blur();" style="height:1px;width:1px; position:relative; left:-500px;" id=text1 name=text1><%'← "次へ"、"前へ"で移動させないためのテキストボックス%>
					</td>
				</tr>
				</table>
				<%'hidden項目 (食材別)%>
				<input type="hidden" id="idIrisu_<%=index%>"                 name="hidIrisu"                 value="<%= agstrWkData(G_CON_WKCOL_IRISU, xLoopCnt)%>">
				<input type="hidden" id="idTanka_<%=index%>"                 name="hidTanka"                 value="<%= agstrWkData(G_CON_WKCOL_TANKA, xLoopCnt)%>">
				<input type="hidden"                                         name="hidShiireCd"              value="<%= agstrWkData(G_CON_WKCOL_GYOSYACD, xLoopCnt)%>">
				<input type="hidden"                                         name="hidSyokuzaiCd"            value="<%= agstrWkData(G_CON_WKCOL_SYOKUCD, xLoopCnt)%>">
				<input type="hidden"                                         name="hidGSyokuzaiCd"           value="<%= agstrWkData(G_CON_WKCOL_GYOSYOKUCD, xLoopCnt)%>">
				<%'発注量制限計算用%>
				<input type="hidden" id="idSeigenCalc_Seigen_<%=index%>"     name="hidSeigenCalc_Seigen"     value="<%=agstrWkData(G_CON_WKCOL_SEIGEN, xLoopCnt)%>">
				<input type="hidden" id="idSeigenCalc_SeigenWeek_<%=index%>" name="hidSeigenCalc_SeigenWeek" value="<%=agstrWkData(G_CON_WKCOL_SEIGENWEEK, xLoopCnt)%>">
				<%Next%>
				<%'余白%>
				<table>
				<tr style="height:200px;">
					<td></td>
				</tr>
				</table>
				<%'▲▲▲▲▲▲▲ 食材別ループ ▲▲▲▲▲▲▲%>
				<%'hidden項目%>
				<input type="hidden" name="hidTenpoCd"       value="<%= aglngTenpoCd %>">
				<input type="hidden" name="hidBumonCd"       value="<%= aglngBumonCd %>">
				<input type="hidden" name="hidKamokuCd"      value="<%= aglngKamokuCd %>">
				<input type="hidden" name="selShiiresaki"    value="<%= Request("selShiiresaki") %>">
				<input type="hidden" name="selDaibunrui"     value="<%= aglngBunruiCd %>">
				<input type="hidden" name="selHBunrui"       value="<%= aglngHBunruiCd %>">
				<input type="hidden" name="hidPhase"         value="<%= agintPhase %>">
				<input type="hidden" name="hidBaseDay"       value="<%= agstrBaseDay %>">
				<input type="hidden" name="hidHattyuDay"     value="<%= agstrHattyuDay %>">
				<input type="hidden" name="hidWkTime"        value="<%= agstrWkTime %>">
				<input type="hidden" name="hidPageHoukou"    value="0">
				<input type="hidden" name="selKensu"         value="<%= agintHyojiKensu%>">
				<input type="hidden" name="hidRecNum"        value="<%= aglngRecNum %>">
				<input type="hidden" name="hidRecCnt"        value="<%= aglngRecCnt %>">
				<input type="hidden" name="hidResult"        value="<%= agstrHyojiResult %>">
				<input type="hidden" name="hidZumi"          value="<%= Request("hidZumi") %>">
				<input type="hidden" name="hidTekiyoDispKbn" value="<%= Request("hidTekiyoDispKbn") %>">
				<input type="hidden" name="txtSyokuzai"      value="<%= Request("txtSyokuzai") %>">
				<input type="hidden" name="hidRowCount"      value="<%= UBound(agstrWkData,2)%>">
				<input type="hidden" name="hidHBunruiCd"     value="<%= Request("hidHBunruiCd")%>">
				<input type="hidden" name="hidSyokiHyoji"    value="<%= Request("hidSyokiHyoji")%>">
				<input type="hidden" name="hidTenpoKbn"      value="<%= agintTenpoKbn%>">
				<input type="hidden" name="hidTotalKingaku"  value="<%= agstrWkData(G_CON_WKCOL_RUIKEIKIN,0) %>">
				<input type="hidden" name="chkBtnDisp"       value="<%= Request("chkBtnDisp")%>">
				<input type="hidden" name="hidTenpoNm"       value="<%= Request("hidTenpoNm")%>">
				<input type="hidden" name="txtCalender"      value="<%= Request("txtCalender") %>">
				<input type="hidden" name="hidDispJyoken"    value="<%= Request("hidDispJyoken")%>">
				<input type="hidden" name="hidFlgGhf010"     value="<%= Request("hidFlgGhf010")%>">
				<input type="hidden" name="hidDaySelectIndex"value="<%= Request("hidDaySelectIndex")%>">
			</form>
		</div>
<%
End Sub
%>

<%
Sub asMakeFooterHtml()
'************************************************************************
'*  関数名　　: Sub asMakeFooterHtml()
'*  機能概要　: フッター部作成HTML
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.11.9 新規作成 by 神田
'************************************************************************
Dim xButtonBack		'前へﾎﾞﾀﾝ
Dim xButtonNext		'次へﾎﾞﾀﾝ

	'改ページボタン表示判別
	Select Case agstrHyojiResult
		Case BUTTON_NONE	'ボタン無し
			xButtonBack="&nbsp;"
			xButtonNext="&nbsp;"
		Case BUTTON_NEXT	'次へボタン
			xButtonBack="&nbsp;"
			xButtonNext="<input type='button' class='btnPageChange btnPageChangeColor' value='次のデータ' id='button'1 name='button'1>"
		Case BUTTON_BACK	'前へボタン
			xButtonBack="<input type='button' class='btnPageChange btnPageChangeColor' value='前のデータ' id='button'1 name='button'1>"
			xButtonNext="&nbsp;"
		Case BUTTON_BOTH	'両ボタン
			xButtonBack="<input type='button' class='btnPageChange btnPageChangeColor' value='前のデータ' id='button'1 name='button'1>"
			xButtonNext="<input type='button' class='btnPageChange btnPageChangeColor' value='次のデータ' id='button'1 name='button'1>"
	End Select
%>
    <table height="100%" width="100%">
    <tr>
        <td width="5px">
        </td>
        <td width="90px" align="left">
            <%=xButtonBack%>
        </td>
        <td width="*" align="center">
            <font size="4pt" color="white"><%=CLng(aglngRecNum)/CLng(agintHyojiKensu)+1%> / <%= (CLng(aglngRecCnt)+CLng(agintHyojiKensu)-1)\CLng(agintHyojiKensu)%></font>
        </td>
        <td width="90px" align="right">
            <%=xButtonNext%>
        </td>
        <td width="5px">
        </td>
    </tr>
    </table>
<%
End Sub
%>

<%
Sub asDisplayMsg(pMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: pMsgCd:ﾒｯｾ-ｼﾞｺｰﾄﾞ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/09/20 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xMsg	'ｴﾗｰﾒｯｾｰｼﾞ
	Dim xIdx		'ｶｳﾝﾀ
	Dim xShiiresaki '仕入先CD
	
	Response.Clear()
	
	Select Case pMsgCd
		Case 1
			xMsg = "発注データを確かに更新しました"
		Case 3
			xMsg = "店舗マスタに必要なデータが存在しませんでした"
		Case 5
			xMsg = "更新するデータがありませんでした"
		Case 10
			xMsg = "他ユーザからの更新がありました<br>検索からやり直してください"
		Case 11
			xMsg = "下記の仕入先が締時間を過ぎました<br>検索からやり直してください"
		Case 12
			xMsg = "日付をまたいでの入力はできません<br>検索からやり直してください"
		Case 20
			xMsg = "仕入先関連マスタに必要なデータが存在しませんでした"
		Case 21
			xMsg = "仕入先関連マスタが変更されています<br>	検索からやり直してください"
		Case SQL_DATA_NONE
			xMsg = "検索データはありませんでした"
		Case Else
			xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select
	
	'HTML出力
%>
<html>
<head>
<%
'ヘッダHTML読込み
Call asHTMLHeaderKensaku_Webkit()
%>
<script type="text/javascript">
<!--
function afAskEnd()
{
	<% csAskEnd "週間発注入力" %>
	return true;
}
//-->
</script>

</head>
<body>

<header class="global-header">
	<table width="100%">
	<tr>
		<td width="5px">
		</td>
		<td align="left">
	        <table>
	        <tr>
			    <td>
			        <div id="divArrowBtnTop" style="width:58px; height:36px; position:relative; top:0px; left:0px;">
						<canvas id="canvasArrowBtnTop" width="80px" height="36px"></canvas>
						<font class="arrowBtn" onclick="if(afAskEnd()){frmBackTop.submit();}">トップ</font>
						<script>
						<!--
						cfArrowBoxFill("canvasArrowBtnTop", 70, 36, 9, 4, "left");
						cfArrowBoxStroke("canvasArrowBtnTop", 70, 36, 9, 4, "left", "dimgray");
						-->
						</script>
			        </div>
			    </td>
			    <td>
			        <div id="divArrowBtnMenu" style="width:70px; height:36px; position:relative; top:0px; left:0px;">
						<canvas id="canvasArrowBtnMenu" width="85px" height="36px"></canvas>
						<font class="arrowBtn" onclick="if(afAskEnd()){frmBackMenu.submit();}">メニュー</font>
						<script>
						<!--
						cfArrowBoxFill("canvasArrowBtnMenu", 90, 36, 9, 4, "left");
						cfArrowBoxStroke("canvasArrowBtnMenu", 90, 36, 9, 4, "left", "dimgray");
						-->
						</script>
			        </div>
			    </td>
			    <td>
			        <div id="divArrowBtnBack" style="width:60px; height:36px; position:relative; top:0px; left:0px;" >
						<canvas id="canvasArrowBtnBack" width="60px" height="36px"></canvas>
						<font class="arrowBtn" onclick="document.frmBackKensaku.submit();">戻　る</font>
						<script>
						<!--
						cfArrowBoxFill("canvasArrowBtnBack", 60, 36, 9, 4, "left");
						cfArrowBoxStroke("canvasArrowBtnBack", 60, 36, 9, 4, "left", "dimgray");
						-->
						</script>
			        </div>
			    </td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
</header>

<%
'戻るフォームの作成
Call asHTMLReturnForm_Webkit()
%>

<div class="global-main">
	<table width="100%" height="100%">
	<tr>
		<%If pMsgCd = 11 Then%>
		<%'締時間を過ぎた仕入先の一覧を表示%>
		<td valign="top">
			<table width="100%">
			<tr>
				<td align="center">
					<font class="fontErrorMessage"><%=xMsg%></font>
				</td>
			</tr>
			<tr>
				<td align="center">
					<table class="tbl_radius tbl_border" width="100%">
					<tr class="cell_header" style="height:25px;">
						<td align="center" width="100px">
							仕入先ｺｰﾄﾞ
						</td>
						<td align="center" width="*">
							仕入先名称
						</td>
					</tr>
					<%
					xShiiresaki = ""
					for xIdx = 0 to Ubound(agstrShimeOut,2)
						if CStr(xShiiresaki) <> CStr(agstrShimeOut(0,xIdx)) then
					%>
					<tr class="cell_field" style="height:25px;">
						<td align="right"><%=agstrShimeOut(0,xIdx)%></td>
						<td align="left"><%=agstrShimeOut(1,xIdx)%></td>
					</tr>
					<%
							xShiiresaki = agstrShimeOut(0,xIdx)
						end if
					next
					%>
					</table>
				</td>
			</tr>
			</table>
		</td>
		<%Else%>
		<%'通常のメッセージ表示%>
		<td valign="center" align="center">
			<font class="fontErrorMessage" style="position:relative; top:-70px;"><%=xMsg%></font>
		</td>
		<%End If%>	
	</tr>
	</table>
</div>

</body>
</html>
<%
End Sub
%>
