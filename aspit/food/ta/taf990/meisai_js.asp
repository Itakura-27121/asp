<!-- meisai_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: meisai_js.asp
'*  機能概要　　　: 明細画面用JavaScript
'*  備考　　　　　:
'*  更新履歴　　　: Rev 13.3.25 新規作成 by 田坂
'*                : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*                : Rev 22.6.3   V2A9-386 売上日報入力の入力欄移動でEnterキーが使えない件（help-7873） by 松尾
'************************************************************************
Dim xIdx
Sub asMeisaiJavaScript()
'************************************************************************
'*  関数名　　　: Sub asMeisaiJavaScript()
'*  機能概要　　: 明細画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.3.25 新規作成 by 田坂
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
%>
<script type="text/javascript">
<!--

<%
Call csFuncIsNumeric2()//整数桁指定,小数桁指定を含んだ数値チェック
Call csFuncChkSQL()    //SQL文チェック
Call csFuncChkComma()  //カンマ有無チェック
Call csFuncChkLength() //文字数をカウント
Call csFuncIsBlank()   //ブランクチェック
Call csFuncChkDate()   //日付の妥当チェック
%>

//読込時処理
$(function () {

	if (document.frmMeisai){

        // 初期表示時に登録用の記入者名をhiddenにセット
        $('#idhidKinyushamei').val($('#idselKinyushamei option:selected').text());

		//------------------------------------------------
        // 記入者名変更時処理
		//------------------------------------------------
        $('#idselKinyushamei').change(function () {
            $('#idhidKinyushamei').val($('#idselKinyushamei option:selected').text());
        });

		//------------------------------------------------
        // 明細部取得
		//------------------------------------------------
        asjLoadMeisai("<%= apstrSelUriage %>",false);

		//------------------------------------------------
		// 複写ボタン押下処理
		//------------------------------------------------
		$("#imgCopy").click(function () {
            var xFukushabi

            if (csFuncChkDate(document.frmMeisai.selFukushabi_Year,document.frmMeisai.selFukushabi_Month,document.frmMeisai.selFukushabi_Day)) {
                if (confirm('指定日のデータで上書きしますが、よろしいですか？')) {
                    //複写日生成
                    xFukushabi = document.frmMeisai.selFukushabi_Year.value + '/'
                               + document.frmMeisai.selFukushabi_Month.value + '/'
                               + document.frmMeisai.selFukushabi_Day.value
                    //明細部取得
			        asjLoadMeisai(xFukushabi,true);
                }
            }
		});

		//------------------------------------------------
        // 使用量の計算(電気)
		//------------------------------------------------
		$('.CalcDenki').change(function () {
            asjCalcSiyouryou('Denki');
            asjCalcKingaku('Denki');
		});
		//------------------------------------------------
        // 使用量の計算(ガス)
		//------------------------------------------------
		$(".CalcGas").change(function () {
            asjCalcSiyouryou('Gas');
            asjCalcKingaku('Gas');
		});
		//------------------------------------------------
        // 使用量の計算(水道)
		//------------------------------------------------
		$(".CalcSuidou").change(function () {
            asjCalcSiyouryou('Suidou');
            asjCalcKingaku('Suidou');
		});
	}
})

//使用量を計算
function asjCalcSiyouryou(jId) {
    var jSiyouryou

    //今回メーターが空または前回メーターが空の場合、空をセット
    if ($('#id' + jId +'Meter').val() == '' || $('#id' + jId +'Meter_Zenkai').text() == ''){
        jSiyouryou = '';
    } else {

        //全角→半角
	    $('#id' + jId +'Meter').each(function(){
            csFuncToHankaku(this);
	    });

        //カンマ削除
        $('#id' + jId +'Meter').val($('#id' + jId +'Meter').val().replace(/,/g,''));
        $('#id' + jId +'Meter_Zenkai').text($('#id' + jId +'Meter_Zenkai').text().replace(/,/g,''));
//        $('#id' + jId +'Meter').val(cfChgStrToNum($('#id' + jId +'Meter').val()));
//        $('#id' + jId +'Meter_Zenkai').text(cfChgStrToNum($('#id' + jId +'Meter_Zenkai').text()));

        //使用量 = 今回メーター - 前回メーター
        jSiyouryou = $('#id' + jId +'Meter').val() - $('#id' + jId +'Meter_Zenkai').text();

        //数値でない場合、空白
        if (isNaN(jSiyouryou)) {
            jSiyouryou = '';
        } else {
            //マイナスの場合、使用量　＝　（取得したメーター最大値　－　前回メーター）　＋　今回メーター
            if (jSiyouryou < 0) {
                jSiyouryou = ($('#id' + jId +'Meter_Max').val() - $('#id' + jId +'Meter_Zenkai').text()) +  + $('#id' + jId +'Meter').val();
            }

            //小数点第3位以下を四捨五入
            jSiyouryou = jSiyouryou * 100;
            jSiyouryou = Math.round(jSiyouryou);
            jSiyouryou = jSiyouryou / 100;
        }

        //カンマ編集
        $('#id' + jId +'Meter').val(cfChgNumToStr($('#id' + jId +'Meter').val()));
        $('#id' + jId +'Meter_Zenkai').text(cfChgNumToStr($('#id' + jId +'Meter_Zenkai').text()));
    }

    //計算値をセット
    $('#id' + jId +'Siyouryou').text(cfChgNumToStr(jSiyouryou));
    $('#idhid' + jId +'Siyouryou').val(jSiyouryou);
}

//金額を計算
function asjCalcKingaku(jId) {
    var jKingaku

    //今回メーターが空または前回メーターが空の場合、空をセット
    if ($('#idhid' + jId +'Siyouryou').val() == '' || $('#id' + jId +'Tanka').val() == ''){
        jKingaku = '';
    } else {

        //全角→半角
	    $('#id' + jId +'Meter').each(function(){
            csFuncToHankaku(this);
	    });
	    $('#id' + jId +'Tanka').each(function(){
            csFuncToHankaku(this);
	    });

        //カンマ削除
        $('#id' + jId +'Siyouryou').val($('#id' + jId +'Siyouryou').val().replace(/,/g,''));
        $('#id' + jId +'Tanka').val($('#id' + jId +'Tanka').val().replace(/,/g,''));
    //    $('#id' + jId +'Siyouryou').val(cfChgStrToNum($('#id' + jId +'Siyouryou').val()));
    //    $('#id' + jId +'Tanka').val(cfChgStrToNum($('#id' + jId +'Tanka').val()));

        //金額 = 使用量 * 単価
        jKingaku = $('#idhid' + jId +'Siyouryou').val() * $('#id' + jId +'Tanka').val()

        //数値でない場合、空白
        if (isNaN(jKingaku)) {
            jKingaku = '';
        }

        //小数点以下を切捨て
        jKingaku = Math.floor(jKingaku);

        //カンマ編集
        $('#id' + jId +'Siyouryou').val(cfChgNumToStr($('#id' + jId +'Siyouryou').val()));
        $('#id' + jId +'Tanka').val(cfChgNumToStr($('#id' + jId +'Tanka').val()));
    }
    //計算値をセット
    $('#id' + jId +'Kingaku').text(cfChgNumToStr(jKingaku));
    $('#idhid' + jId +'Kingaku').val(jKingaku);
}


//複写日変更後の処理
function afAfterChangeFukushabi(){

	//複写ボタン制御
	asjControlFukushaButton();

    //複写日曜日名表示
	<% csGetDayname "document.frmMeisai.selFukushabi_Year", _
					"document.frmMeisai.selFukushabi_Month", _
					"document.frmMeisai.selFukushabi_Day","idFukushabi_Youbi" %>
}

<%If apintShoriMode = P_CON_PHASE_SEARCH Then %>
//=================================================
// 明細部を取得
//=================================================
function asjLoadMeisai(vUriagebi,vFukushaFlg){

	// Ajax処理実施
	$("#divMeisaiMF").load
		("ajax.asp"
		 , { processing		: <%= P_CON_PHASE_LAOD_MF %>
		    , KigyouCode    : <%= aplngKigyoCd %>
		    , TenpoCode     : <%= aplngSelTenpo %>
		    , Uriagebi      : vUriagebi
		    , InputControl  : '<%= apblnInputControl %>'
            , DataExistFlg  : '<%= apblnDataExistFlg %>'
            , FukushaFlg    : vFukushaFlg
           }
         , function(text, status) {
	            if (!csjLoadCommonCallBack(text)) {
	                return;
	            }
				cfLoadMeisai_CallBack(text, status);
			}
        );
}
// loadMeisaiコールバック
function cfLoadMeisai_CallBack(text, status) {
    var xTabIndex = 1;
    //tabindex付番
    $("#idFrmMeisai").find("input:text").each(function() {
        $(this).attr("tabindex", xTabIndex++);
    });
    //複写日変更後の処理
    afAfterChangeFukushabi();
}

//=================================================
// 複写ボタンを制御
//=================================================
function asjControlFukushaButton(){
    var jFukushabi

    //複写日生成
    jFukushabi = document.frmMeisai.selFukushabi_Year.value + '/'
                + document.frmMeisai.selFukushabi_Month.value + '/'
                + document.frmMeisai.selFukushabi_Day.value

	// Ajax処理実施
	$("#divControlFukushaButton").load
		("ajax.asp"
		 , { processing		: <%= P_CON_PHASE_CTRL_COPY %>
		    , KigyouCode    : <%= aplngKigyoCd %>
		    , TenpoCode     : <%= aplngSelTenpo %>
		    , Uriagebi      : jFukushabi
           }
         , function(text, status) {
	            if (!csjLoadCommonCallBack(text)) {
	                return;
	            }
				cfControlFukushaButton_CallBack(text, status);
			}
        );
}
// ControlFukushaButtonコールバック
function cfControlFukushaButton_CallBack(text, status) {

}

//共通コールバック
function csjLoadCommonCallBack(jText) {
	//Ajax用セッションタイムアウトチェック
	if (!csSessionCheck_Ajax(jText)) {
	　　return false;
	}
    
    return true;
}
<%End If %>

//★★★更新時入力チェック用関数★★★
//数値チェック
function afNumCheck(vObject , vKeta, vShousuKeta){

	//入力が無い場合、チェックを抜ける
	if (vObject.value == ''){
        return true;
    }
	
    //全角→半角へ
	csFuncToHankaku(vObject);
	//カンマ編集からカンマをはずす
	if (cfChgStrToNum(vObject.value)==null){
		alert("正しい数値を入力してください");
		if(vObject.disabled == false){
			vObject.focus();
		}
		return false;
	}
	vObject.value = cfChgStrToNum(vObject.value);
	//数値チェック
	if (csFuncIsNumeric2(vObject , vKeta , vShousuKeta)==false){
		afCanmaFormat(vObject);
		return false;
	}
	//正数チェック
	if (afPluschk(vObject)==false){
		afCanmaFormat(vObject);
		return false;
	}
	
	return true;
}

//マイナスチェック
function afPluschk(vObject){

	if(vObject.value < 0){
		alert("0以上を入力して下さい");
		if(vObject.disabled == false){
			vObject.focus();
		}
		return false;
	}
	return true;
}

//文字列チェック
function afStrCheck(vObject,vKeta){
    csFuncChkSQL(vObject);
    csFuncChkComma(vObject);
    if (csFuncChkLength(vObject,vKeta)==false){return false};
}


//更新ボタン押下時入力チェック処理
function afTourokuChk(){
	
    //記入者名チェック
    if (document.frmMeisai.selKinyushamei.value == 0){
        alert('記入者名を選択してください');
        document.frmMeisai.selKinyushamei.focus();
        return false;
    }

    if (afNumCheck(document.frmMeisai.txtHaikiKingaku    ,  9  ) == false){return false;}			    //廃棄金額
    if (afNumCheck(document.frmMeisai.txtKeikakuTRjikan  ,  3,2) == false){return false;}			    //計画TR時間
    if (afNumCheck(document.frmMeisai.txtTRjikan         ,  3,2) == false){return false;}			    //TR時間
    <%For xIdx = 0 To 9 %>
        //出数が入っていない場合、その行はチェックしない
        if (document.frmMeisai.txtFearShutuSu<%=xIdx %>.value != ''){
            if (csFuncIsBlank(document.frmMeisai.txtFearShouhinMei<%=xIdx %> ,'フェアー商品') == false){return false;}
            if (csFuncIsBlank(document.frmMeisai.txtFearBaika<%=xIdx %>      ,'売価(税抜)'  ) == false){return false;}
            if (csFuncIsBlank(document.frmMeisai.txtFearGenka<%=xIdx %>      ,'原価'        ) == false){return false;}
            if (afStrCheck(document.frmMeisai.txtFearShouhinMei<%=xIdx %>              ,50  ) == false){return false;}	//商品名(フェアー)
            if (afNumCheck(document.frmMeisai.txtFearBaika<%=xIdx %>                   , 6,0) == false){return false;}	//売価(フェアー)
            if (afNumCheck(document.frmMeisai.txtFearShutuSu<%=xIdx %>                 , 6,0) == false){return false;}	//出数(フェアー)
            if (cfValidateIsNumeric2(document.frmMeisai.hidFearUriageKingaku<%=xIdx %> , 9,0) == false){                //売上金額(フェアー)
                document.frmMeisai.txtFearShutuSu<%=xIdx %>.focus();
                return false;
            }
            if (afNumCheck(document.frmMeisai.txtFearGenka<%=xIdx %>                   , 6,2) == false){return false;}	//原価(フェアー)
        }
        //出数が入っていない場合、その行はチェックしない
        if (document.frmMeisai.txtShutuSu<%=xIdx %>.value != ''){
            if (csFuncIsBlank(document.frmMeisai.txtShouhinMei<%=xIdx %> ,'商品') == false){return false;}
            if (csFuncIsBlank(document.frmMeisai.txtBaika<%=xIdx %>      ,'売価(税抜)'  ) == false){return false;}
            if (csFuncIsBlank(document.frmMeisai.txtGenka<%=xIdx %>      ,'原価'        ) == false){return false;}
            if (afStrCheck(document.frmMeisai.txtShouhinMei<%=xIdx %>              ,50  ) == false){return false;}	//商品名
            if (afNumCheck(document.frmMeisai.txtBaika<%=xIdx %>                   , 6,0) == false){return false;}	//売価
            if (afNumCheck(document.frmMeisai.txtShutuSu<%=xIdx %>                 , 6,0) == false){return false;}	//出数
            if (cfValidateIsNumeric2(document.frmMeisai.hidUriageKingaku<%=xIdx %> , 9,0) == false){                //売上金額
                document.frmMeisai.txtShutuSu<%=xIdx %>.focus();
                return false;
            }
            if (afNumCheck(document.frmMeisai.txtGenka<%=xIdx %>                   , 6,2) == false){return false;}	//原価
        }
    <%Next %>
    
    //いずれかの今回メーターの入力が有った場合、光熱費全てを必須入力とする
    if (document.frmMeisai.txtDenkiMeter.value != '' || document.frmMeisai.txtGasMeter.value != '' || document.frmMeisai.txtSuidouMeter.value != ''){

        //必須入力チェック
        if (csFuncIsBlank(document.frmMeisai.txtDenkiMeter   ,'今回メーター') == false){return false;}
        if (csFuncIsBlank(document.frmMeisai.txtDenkiTanka   ,'単価'        ) == false){return false;}
        if (csFuncIsBlank(document.frmMeisai.txtGasMeter     ,'今回メーター') == false){return false;}
        if (csFuncIsBlank(document.frmMeisai.txtGasTanka     ,'単価'        ) == false){return false;}
        if (csFuncIsBlank(document.frmMeisai.txtSuidouMeter  ,'今回メーター') == false){return false;}
        if (csFuncIsBlank(document.frmMeisai.txtSuidouTanka  ,'単価'        ) == false){return false;}

        //数値桁数チェック
        if (afNumCheck(document.frmMeisai.txtDenkiMeter      ,  8,2) == false){return false;}			    //今回メーター(電気)
        if (afNumCheck(document.frmMeisai.txtDenkiTanka      ,  6,2) == false){return false;}			    //単価(電気)
        if (cfValidateIsNumeric2(document.frmMeisai.hidDenkiSiyouryou , 6,2) == false){                     //使用量(電気)
            document.frmMeisai.txtDenkiMeter.focus();
            return false;
        }
        if (cfValidateIsNumeric2(document.frmMeisai.hidDenkiKingaku   , 9,0) == false){                     //金額(電気)
            document.frmMeisai.txtDenkiMeter.focus();
            return false;
        }
        if (afNumCheck(document.frmMeisai.txtGasMeter        ,  8,2) == false){return false;}			    //今回メーター(ガス)
        if (afNumCheck(document.frmMeisai.txtGasTanka        ,  6,2) == false){return false;}			    //単価(ガス)
        if (cfValidateIsNumeric2(document.frmMeisai.hidGasSiyouryou , 6,2) == false){                       //使用量(ガス)
            document.frmMeisai.txtGasMeter.focus();
            return false;
        }
        if (cfValidateIsNumeric2(document.frmMeisai.hidGasKingaku   , 9,0) == false){                       //金額(ガス)
            document.frmMeisai.txtGasMeter.focus();
            return false;
        }
        if (afNumCheck(document.frmMeisai.txtSuidouMeter     ,  8,2) == false){return false;}			    //今回メーター(水道)
        if (afNumCheck(document.frmMeisai.txtSuidouTanka     ,  6,2) == false){return false;}			    //単価(水道)
        if (cfValidateIsNumeric2(document.frmMeisai.hidSuidouSiyouryou , 6,2) == false){                    //使用量(水道)
            document.frmMeisai.txtSuidouMeter.focus();
            return false;
        }
        if (cfValidateIsNumeric2(document.frmMeisai.hidSuidouKingaku   , 9,0) == false){                    //金額(水道)
            document.frmMeisai.txtSuidouMeter.focus();
            return false;
        }

        //メーター最大値超えチェック
        if (csjIsOverMeterMax('Denki')  == true){return false;} //電気
        if (csjIsOverMeterMax('Gas')    == true){return false;} //ガス
        if (csjIsOverMeterMax('Suidou') == true){return false;} //水道
    } else {
        if (afNumCheck(document.frmMeisai.txtDenkiTanka      ,  6,2) == false){return false;}			    //単価(電気)
        if (afNumCheck(document.frmMeisai.txtGasTanka        ,  6,2) == false){return false;}			    //単価(ガス)
        if (afNumCheck(document.frmMeisai.txtSuidouTanka     ,  6,2) == false){return false;}			    //単価(水道)
    }

    if (afStrCheck(document.frmMeisai.txtTokushuGyouji   , 100  ) == false){return false;}	            //特殊行事
    if (afStrCheck(document.frmMeisai.txaQSC             ,1000  ) == false){return false;}	            //QSC
    if (afStrCheck(document.frmMeisai.txaOperation       ,1000  ) == false){return false;}	            //オペレーション
    if (afStrCheck(document.frmMeisai.txaOkyakusamanoKoe ,1000  ) == false){return false;}	            //お客様の声
    if (afStrCheck(document.frmMeisai.txaTraining        ,1000  ) == false){return false;}	            //トレーニング
    if (afStrCheck(document.frmMeisai.txaKiduitakoto     ,1000  ) == false){return false;}	            //気付いたこと

	return true;
}

//入力チェックが妥当でない場合、全ての項目をカンマ編集に再セット
function asAllCanmaFormat(){
	$(".CanmaFormat").each(function(){
        afCanmaFormat(this);
	});
}

function csjIsOverMeterMax(jKounetuhiName) {
    if (parseFloat($('#id'+jKounetuhiName+'Meter_Max').val()) <= parseFloat($('#id'+jKounetuhiName+'Meter').val().replace(/,/g,''))) {
        alert('メーターの最大値を超えています');
        $('#id'+jKounetuhiName+'Meter').focus();
        return true;
    }
    return false;
}
//-->
</script>
<%
End Sub
%>