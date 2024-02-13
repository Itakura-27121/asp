<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : pop.asp
'*  機能概要    : 請求調整金額入力
'*  備考        :
'*  更新履歴    : 2004/12/22 Ver 001 版数を001とする  by 山村
'*              : 2005/11/29 Ver 002 システム明細対応  by toho大森
'*              : 2006/06/22 Rev 6.6.22 表示項目(合計金額,前月課金金額,当月消費税額,前月消費税額,前月調整消費税額)
'*              : 2009/05/08 Rev 9.5.8 請求先にメーカーを追加 by 鈴木
'*              : 2011/05/24 Rev 11.5.24 金額項目に数値以外を入力した場合のバグ対応 by 高木
'*              : Rev 14.8.28  調整金額の最大入力桁数変更(7桁→8桁) by 田坂
'*              : Rev 15.8.19  No.15_024 請求業務改善(二次)対応 調整金額入力画面の請求書名の取得方法変更  by 森川
'*              : Rev 17.2.27  当月請求金額の計算ﾁｪｯｸ処理追加 by 末永
'*              : Rev 19.10.3  No.18_015 軽減税率対応(s-57)  by 吉村
'*              : Rev 22.6.15　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'*              : Rev 23.7.12　V2A9-467 アスピットからの請求書におけるレイアウト変更（s-1211） by 横尾
'*              : Rev 24.2.6  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
'デバッグログ用
agblnDebugMode = False
'agblnDebugMode = True
agstrLogName = "gdf020"
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">
<title>請求金額内訳入力</title>
<script Language="JavaScript">
resizeTo(680,900);
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajSubmit(){
	var jIdx;
	var xValue;
	frmUpdate.txtGokei.value=cfChgStrToNum(frmUpdate.txtGokei.value);
	frmUpdate.txtZenGokei.value=cfChgStrToNum(frmUpdate.txtZenGokei.value);
	for (jIdx=0;jIdx<10;jIdx++){
		
		//---「cfChgStrToNum」の戻り値がnullの場合、エラー
		if (cfChgStrToNum(frmUpdate.txtChosei[jIdx].value) == null){
			alert("正しい数値を入力してください");
			frmUpdate.txtChosei[jIdx].focus();
			return false;
		}else{
			frmUpdate.txtChosei[jIdx].value=cfChgStrToNum(frmUpdate.txtChosei[jIdx].value);
		}
		if (csFuncIsNumeric2(frmUpdate.txtChosei[jIdx],8,0)==false){return false;}
		if(frmUpdate.txtChosei[jIdx].value != 0) {
			// 調整金額が設定されている場合は調整項目名は必須とする
			if(frmUpdate.txtChoseiNm[jIdx].value.length == 0) {
				alert("調整金額を設定している項目には調整項目名を設定してください");
				frmUpdate.txtChoseiNm[jIdx].focus();
				return false;
			}
		}
		if(csFuncChkLength(frmUpdate.txtChoseiNm[jIdx], 50) == false){return false;}
	}

    //適格請求書開始前の場合
	if(frmUpdate.hidAfterTekikaku.value == "False"){

	    //---「cfChgStrToNum」の戻り値がnullの場合、エラー
	    if (cfChgStrToNum(frmUpdate.txtZengetsuTyouseiSyouhizeigaku.value) == null){
	        //frmUpdate.txtZengetsuTyouseiSyouhizeigaku.value = "0";
	        alert("正しい数値を入力してください");
	        frmUpdate.txtZengetsuTyouseiSyouhizeigaku.focus();
	        return false;
	    }else{
	        frmUpdate.hidZengetsuTyouseiSyouhizeigaku.value = cfChgStrToNum(frmUpdate.txtZengetsuTyouseiSyouhizeigaku.value);
	    }
	    if (csFuncIsNumeric2(frmUpdate.hidZengetsuTyouseiSyouhizeigaku, 9, 0) == false){return false;}
	}
	//---「cfChgStrToNum」の戻り値がnullの場合、エラー
	if (cfChgStrToNum(frmUpdate.txtMst.value) == null){
		alert("正しい数値を入力してください");
		frmUpdate.txtMst.focus();
		return false;
	}else{
		frmUpdate.txtMst.value=cfChgStrToNum(frmUpdate.txtMst.value);
	}
	if (csFuncIsNumeric2(frmUpdate.txtMst,7,0)==false){return false;}
	
	//---「cfChgStrToNum」の戻り値がnullの場合、エラー
	if (cfChgStrToNum(frmUpdate.txtShido.value) == null){
		alert("正しい数値を入力してください");
		frmUpdate.txtShido.focus();
		return false;
	}else{
		frmUpdate.txtShido.value=cfChgStrToNum(frmUpdate.txtShido.value);
	}
	if (csFuncIsNumeric2(frmUpdate.txtShido,7,0)==false){return false;}
	for(jIdx = 0 ; jIdx < 3 ; jIdx++){
		if(csFuncChkLength(frmUpdate.txtBiko[jIdx], 100) == false){return false;}
	}
	
	frmUpdate.submit();
}

function ajKeisan(){
	var jIdx;
	var jKingaku;
	var zKingaku;
	var zZeigaku;
	var zDmyKingaku;

	// 当月金額に課金額と加入金額を足す
	jKingaku=Number(frmUpdate.hidKakin.value);
	jKingaku=jKingaku+Number(frmUpdate.hidKanyu.value);
	zKingaku=0;

	// 調整金額を当月分と前月分でそれぞれ足す
	for (jIdx=0;jIdx<10;jIdx++){
		if (frmUpdate.txtChosei[jIdx].value==''){frmUpdate.txtChosei[jIdx].value=0}
		if (Number(frmUpdate.elements['hidChoseiKb'+Number(jIdx+1)].value)==0){
			jKingaku=jKingaku+Number(cfChgStrToNum(frmUpdate.txtChosei[jIdx].value));}
		else{
			zKingaku=zKingaku+Number(cfChgStrToNum(frmUpdate.txtChosei[jIdx].value));}
	}

	// マスタ登録料と操作指導料を当月金額に足す
	if (frmUpdate.txtMst.value==''){frmUpdate.txtMst.value=0}
	jKingaku=jKingaku+Number(cfChgStrToNum(frmUpdate.txtMst.value));
	if (frmUpdate.txtShido.value==''){frmUpdate.txtShido.value=0}
	jKingaku=jKingaku+Number(cfChgStrToNum(frmUpdate.txtShido.value));

	// 合計金額
	frmUpdate.txtGokei.value=jKingaku;
	cfFormatNumber(frmUpdate.txtGokei,9,0,1,false);
	idGokei.innerText=frmUpdate.txtGokei.value;

    // 前月課金金額を計算(前月課金金額(初期表示値) - (初期表示時)調整金額 + 調整金額)
    frmUpdate.txtZenGokei.value = cfChgStrToNum(frmUpdate.hidZenGokei.value) - cfChgStrToNum(frmUpdate.hidDefaultTyouseiKingaku.value) + zKingaku;
    cfFormatNumber(frmUpdate.txtZenGokei, 9, 0, 1, false);
    idZenGokei.innerText = frmUpdate.txtZenGokei.value;

    //適格請求書開始後の場合
    if(frmUpdate.hidAfterTekikaku.value == "True"){
	
        //標準税率対象合計を計算して設定
        frmUpdate.txtHyojunGokei.value = cfChgStrToNum(frmUpdate.txtGokei.value) + cfChgStrToNum(frmUpdate.txtZenGokei.value);
        cfFormatNumber(frmUpdate.txtHyojunGokei, 9, 0, 1, false);
        idHyojunGokei.innerText = frmUpdate.txtHyojunGokei.value;
        
        //標準税率消費税を計算して設定
        frmUpdate.txtHyojunZeigaku.value = csRoundNumber(cfChgStrToNum(frmUpdate.txtHyojunGokei.value) * cfChgStrToNum(frmUpdate.hidTaxRateTou.value) / 100, 1, 1);
        cfFormatNumber(frmUpdate.txtHyojunZeigaku, 9, 0, 1, false);
        idHyojunZeigaku.innerText = frmUpdate.txtHyojunZeigaku.value;
        	   
    }
    else{

        // 当月消費税額を計算して設定
	    frmUpdate.txtSyouhizeigaku.value= csRoundNumber(jKingaku * (frmUpdate.hidTaxRateTou.value / 100), 1, 1);
        cfFormatNumber(frmUpdate.txtSyouhizeigaku, 9, 0, 1, false)
        idSyouhizeigaku.innerText = frmUpdate.txtSyouhizeigaku.value;

	    // 前月消費税額を計算(前月課金税差額 - 前月調整金税差額 + 調整金額(税))
	    zDmyKingaku = cfChgStrToNum(frmUpdate.hidZenKakinZeisagaku.value) - cfChgStrToNum(frmUpdate.hidZenChoseiZeisagaku.value);
	    zDmyKingaku = zDmyKingaku + csRoundNumber((zKingaku * (frmUpdate.hidTaxRateZen.value / 100)), 1, 1)
	    frmUpdate.txtZenSyouhizeigaku.value = zDmyKingaku;
	    cfFormatNumber(frmUpdate.txtZenSyouhizeigaku, 9, 0, 1, false);
	    idZenSyouhizeigaku.innerText = frmUpdate.txtZenSyouhizeigaku.value;

	    frmUpdate.hidZengetsuTyouseiKingaku.value = zKingaku;
	    // 前月調整消費税額を計算
	    frmUpdate.txtZengetsuTyouseiSyouhizeigaku.value = csRoundNumber((zKingaku * (frmUpdate.hidTaxRateZen.value / 100)), 1, 1);
	    cfFormatNumber(frmUpdate.txtZengetsuTyouseiSyouhizeigaku, 9, 0, 1, false);

	}
}

function asChangeZengetsuTyouseiSyouhizeigaku(){
	var xDmyKingaku
	// 前月調整消費税額に直接金額を入力された場合の前月消費税額の計算
	xDmyKingaku = cfChgStrToNum(frmUpdate.hidZenKakinZeisagaku.value)
				- cfChgStrToNum(frmUpdate.hidZenChoseiZeisagaku.value)
				+ cfChgStrToNum(frmUpdate.txtZengetsuTyouseiSyouhizeigaku.value);
	frmUpdate.txtZenSyouhizeigaku.value = xDmyKingaku;
	//---「cfFormatNumber」の戻り値がfalseの場合、処理終了
	if (cfFormatNumber(frmUpdate.txtZenSyouhizeigaku, 9, 0, 1, false) == false){return false;}
	idZenSyouhizeigaku.innerText = frmUpdate.txtZenSyouhizeigaku.value;
}

function asReset() {
	frmUpdate.reset();

	// 合計金額に初期表示時金額を設定
	frmUpdate.txtGokei.value = frmUpdate.hidGokei.value;
	cfFormatNumber(frmUpdate.txtGokei, 9, 0, 1, false);
	idGokei.innerText = frmUpdate.txtGokei.value;

    // 前月課金金額に初期表示時金額を設定
	frmUpdate.txtZenGokei.value = frmUpdate.hidZenGokei.value;
	cfFormatNumber(frmUpdate.txtZenGokei, 9, 0, 1, false);
	idZenGokei.innerText = frmUpdate.txtZenGokei.value;

    //適格請求書開始後の場合
	if(frmUpdate.hidAfterTekikaku.value == "True"){
	 
	    // 標準税率対象合計に初期表示時金額を設定
	    frmUpdate.txtHyojunGokei.value = csRoundNumber(frmUpdate.hidHyojunGokei.value, 1, 1);
	    cfFormatNumber(frmUpdate.txtHyojunGokei, 9, 0, 1, false);
	    idHyojunGokei.innerText = frmUpdate.txtHyojunGokei.value;

	    // 標準税率消費税に初期表示時金額を設定
	    frmUpdate.txtHyojunZeigaku.value = csRoundNumber(frmUpdate.hidHyojunZeigaku.value, 1, 1);
	    cfFormatNumber(frmUpdate.txtHyojunZeigaku, 9, 0, 1, false);
	    idHyojunZeigaku.innerText = frmUpdate.txtHyojunZeigaku.value;
        
	}
    else{
	    
	    // 当月消費税額に初期表示時金額を設定
	    frmUpdate.txtSyouhizeigaku.value = csRoundNumber(frmUpdate.hidSyouhizeigaku.value, 1, 1);
	    cfFormatNumber(frmUpdate.txtSyouhizeigaku, 9, 0, 1, false);
	    idSyouhizeigaku.innerText = frmUpdate.txtSyouhizeigaku.value;
	
	    // 前月消費税額に初期表示時金額を設定
	    frmUpdate.txtZenSyouhizeigaku.value = csRoundNumber(frmUpdate.hidZenKakinZeisagaku.value, 1, 1);
	    cfFormatNumber(frmUpdate.txtZenSyouhizeigaku, 9, 0, 1, false);
	    idZenSyouhizeigaku.innerText = frmUpdate.txtZenSyouhizeigaku.value;
	}
//	ajKeisan();
}

function ajPopWin(jNo, jMonth, jKbn)
{
    var Win;
    Win = window.open('../gdf020/pop.asp?hidNo='+jNo+'&hidKbn='+jKbn+'&hidMonth='+jMonth,'winMeisai','Width=600,Height=710,toolbar=no,menubar=no,scrollbars=1,status=no,location=no,resizable=yes');

}

/**
 * 呼出元画面(list.asp)の再表示
 */
function asOpenerReload()
{
	// 呼出元画面側で行っている下記処理を回避するため.hidPhase.value = "99"を設定
	// 請求処理：Main()内　請求書発行：asMain()内
	window.opener.document.frmIchiran.hidPhase.value = "99";
	window.opener.document.frmIchiran.submit();
}

<% call csFuncToHankaku %>
<% call csFuncIsNumeric2
   Call csFuncChkLength %>

//-->
</script>
</head>
<%
call cfFormatNumber
Call csRoundNumber

Dim apSeikyuNo          '請求書番号
Dim apstrSeikyuYm       '請求年月
Dim apDenpData()
Dim apDispFlg           '企業区分
Dim apMonth

Dim apcurTaxRateTou     '消費税率（当月分）
Dim apcurTaxRateZen     '消費税率（前月分）
Dim apblnAfterReduced   '軽減税率開始後の場合True
Dim apblnAfterTekikaku  '適格請求開始後の場合True
Dim apWkTime  			'作成日時
Dim apCallProgramId  	'呼出元画面ID



	'ﾒｲﾝ
	call Main
	call cfCloseDataBase
	
Sub Main()
'************************************************************************
'*  関数名      : Main
'*  機能概要    : ﾒｲﾝ処理
'*  備考        :
'*  更新履歴    : 2004/12/22 Ver 001 版数を001とする  by 山村
'*              : 2006/06/22 Rev 6.2.22 税額取得処理を更新処理から分離
'*              : Rev 17.2.27 当月請求金額の計算ﾁｪｯｸ処理追加 by 末永
'*              : Rev 19.10.3  No.18_015 軽減税率対応(s-57)  by 吉村
'************************************************************************

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
	'ﾃﾞｰﾀﾍﾞｰｽ接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(999)
		exit sub
	end if
	
	
	'請求書番号
	apSeikyuNo=Request("hidNo")
    If Request("hidPhase") = "1" Then
        apSeikyuNo = Request("hidSeikyuNo")
    End If
	apDispFlg=Request("hidKbn")
	apMonth=Request("hidMonth")
	apstrSeikyuYm = Left(apMonth,4) & "/" & Right(apMonth,2)

	'設定情報を取得
	If Not afGetSetting Then
		Exit Sub
	End If

	if Request("hidPhase")="" then
		'ﾃﾞｰﾀ取得
		if Not(afGetData) then
			exit sub
		end if
		'HTML表示
		call asEditHTML
	else
        'ﾃﾞｰﾀﾁｪｯｸ
        if Not(afChkData) then
            exit sub
        end if
        'ﾃﾞｰﾀ更新
		if Not(afUpdData) then
			exit sub
		end if
		call asDisplayMsg(1)
	end if

End sub
%>

<%
Function afGetSetting()
'************************************************************************
'*  関数名      : afGetSetting() 
'*  機能概要    : 設定情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常, False:異常
'*  備考        :
'*  更新履歴    : 2006/06/22 Rev 6.6.22 新規作成 by Abe
'*              : 2007/05/29 Rev 7.5.29 消費税率取得バグ修正 by Yamamura
'*              : Rev 19.10.3  No.18_015 軽減税率対応(s-57)  by 吉村
'************************************************************************
    Dim xstrTaxBaseDateTou
    Dim xstrTaxBaseDateZen
    Dim xintSeikyuKikanKubun
    Dim xstrReducedTaxRateStartDate
    Dim xTekikakuSeikyuStartDate
    Dim xSql
    Dim xTemp()
    Dim xCnt

    afGetSetting = False

    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [請求期間区分]"
    xSql = xSql & " FROM [D_請求] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業区分] = " & apDispFlg
    xSql = xSql & " AND [企業CD] = (SELECT [企業CD] FROM [D_請求書履歴] WHERE [請求書番号] = '" & apSeikyuNo & "')"
    Call csWriteDebugLog("afGetSetting(pop.asp)", "【SQL】" & xSql)
    
    Select Case cfGetSearchData(xSql, xintSeikyuKikanKubun, False)
    Case SQL_SUCCESS
        'OK
    Case Else
        'SQL_NG,SQL_DATA_NONE
        Call csOutputLogTxt(err.number, "afGetSetting(pop.asp):" & err.Description & "【SQL】" & xSQL, "Error", agstrLogName)
        Call asDisplayMsg(99)
        Exit Function
    End Select

    xstrTaxBaseDateTou = Format(DateAdd("d",-1,DateAdd("m",1,apstrSeikyuYm & "/01")),"yyyy/mm/dd")
    Select Case CInt(xintSeikyuKikanKubun)
    Case 0:
        '毎月
        xstrTaxBaseDateZen = Format(DateAdd("d", -1, apstrSeikyuYm & "/01"), "yyyy/mm/dd")
    Case 1:
        '半年
        xstrTaxBaseDateZen = Format(DateAdd("d", -1, DateAdd("m", -5, apstrSeikyuYm & "/01")), "yyyy/mm/dd")
    Case 2:
        '一年
        xstrTaxBaseDateZen = Format(DateAdd("d", -1, DateAdd("m", -11, apstrSeikyuYm & "/01")), "yyyy/mm/dd")
    End Select

    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " CASE WHEN '" & xstrTaxBaseDateTou & "' >= [新消費税率適用日] THEN [新消費税率] ELSE [消費税率] END AS 消費税率_当月分"
    xSql = xSql & ",CASE WHEN '" & xstrTaxBaseDateZen & "' >= [新消費税率適用日] THEN [新消費税率] ELSE [消費税率] END AS 消費税率_前月分"
    xSql = xSql & " FROM [D_請求ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [ID] = 0"
    Call csWriteDebugLog("afGetSetting(pop.asp)", "【SQL】" & xSql)
    
    Select Case cfMkArraySearchData(xSql, xCnt, xTemp, false)
    Case SQL_DATA_NONE, SQL_DATA_DEL
        Call asDisplayMsg(2)
        Exit Function
    Case SQL_SUCCESS
        apcurTaxRateTou = CCur(xTemp(0, 0))
        apcurTaxRateZen = CCur(xTemp(1, 0))
    Case Else
        Call csOutputLogTxt(err.number, "afGetSetting(pop.asp):" & err.Description & "【SQL】" & xSQL, "Error", agstrLogName)
        Call asDisplayMsg(99)
        Exit Function
    End Select
    Call csWriteDebugLog("afGetSetting(pop.asp)", "消費税率（当月分）＝" & apcurTaxRateTou & "％")
    Call csWriteDebugLog("afGetSetting(pop.asp)", "消費税率（前月分）＝" & apcurTaxRateZen & "％")

    xSql = "SELECT [軽減税率開始日] FROM [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK) WHERE [ID] = 1"
    Select Case cfGetSearchData(xSql, xstrReducedTaxRateStartDate, False)
    Case SQL_SUCCESS
        'OK
        If apstrSeikyuYm >= LEFT(xstrReducedTaxRateStartDate, 7) Then
            '軽減税率開始後
            Call csWriteDebugLog("afGetSetting(pop.asp)", "軽減税率開始後")
            apblnAfterReduced = True
        Else
            '軽減税率開始前
            Call csWriteDebugLog("afGetSetting(pop.asp)", "軽減税率開始前")
            apblnAfterReduced = False
        End If
    Case Else
        'SQL_NG,SQL_DATA_NONE
        Call csOutputLogTxt(err.number, "afGetSetting(pop.asp):" & err.Description & "【SQL】" & xSQL, "Error", agstrLogName)
        Call asDisplayMsg(99)
        Exit Function
    End Select


    xSql = "SELECT CONVERT(Varchar, DATEADD(Month, -1, 適格請求書開始日), 111) FROM [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK) WHERE [ID] = 1"
    Select Case cfGetSearchData(xSql, xTekikakuSeikyuStartDate, False)
    Case SQL_SUCCESS
        'OK
        If apstrSeikyuYm >= LEFT(xTekikakuSeikyuStartDate, 7) Then
            '適格請求書開始後
            Call csWriteDebugLog("afGetSetting(pop.asp)", "適格請求書開始後")
            apblnAfterTekikaku = True
        Else
            '適格請求書開始前
            Call csWriteDebugLog("afGetSetting(pop.asp)", "適格請求書開始前")
            apblnAfterTekikaku = False
        End If
    Case Else
        'SQL_NG,SQL_DATA_NONE
        Call csOutputLogTxt(err.number, "afGetSetting(pop.asp):" & err.Description & "【SQL】" & xSQL, "Error", agstrLogName)
        Call asDisplayMsg(99)
        Exit Function
    End Select

    afGetSetting = True

End Function
%>

<%
Function afChkData()
'************************************************************************
'*  関数名　　: afChkData() 
'*  版数　　　: 001
'*  機能概要　: 処理対象ﾃﾞｰﾀのﾁｪｯｸ
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 17.2.27 当月請求金額の計算ﾁｪｯｸ処理追加 by 末永
'************************************************************************    
    Dim xIdx
    Dim xChosei
    Dim xChoseiGokei
    Dim xChoseiKb
    Dim xSeikyuKingaku
    Dim xKakinKingaku
    Dim xKanyuKingaku
    Dim xMstKingaku
    Dim xShidoKingaku


	afChkData=false
 
    xSeikyuKingaku = CLng(Request("txtGokei"))  '当月請求金額
    xKakinKingaku = CLng(Request("hidKakin"))   '課金金額
    xKanyuKingaku = CLng(Request("hidKanyu"))   '加入金額
    xMstKingaku = CLng(Request("txtMst"))       'ﾏｽﾀ登録料
    xShidoKingaku = CLng(Request("txtShido"))   '指導料
	xChosei=Split(Request("txtChosei"),",")
    xChoseiGokei = 0                            '調整金額
           
	for xIdx=0 to 9
        '調整金額計算
		if Request("hidChoseiKb"&cstr(xIdx+1))="" then
			xChoseiKb=0
		else
			xChoseiKb=Request("hidChoseiKb"&cstr(xIdx+1))
		end if
        if xChoseiKb = 0 then
            xChoseiGokei = xChoseiGokei + xChosei(xIdx)
        end if
	next    

    if xSeikyuKingaku <> xKakinKingaku + xKanyuKingaku + xChoseiGokei + xMstKingaku + xShidoKingaku then
        Call csOutputLogTxt(0,  "【当月請求金額】: " & xSeikyuKingaku, "Error", "gdf020")
        Call csOutputLogTxt(0,  "【課金金額】: " & xKakinKingaku & "【加入金額】:" & xKanyuKingaku & "【ﾏｽﾀ登録料】:" & xMstKingaku & "【指導料】:" & xShidoKingaku & "【調整金額】:" & xChoseiGokei, "Error", "gdf020")
		call asDisplayMsg(3)
		exit function
    end if
	afChkData=true


End Function    
%>


<%
function afUpdData()
'************************************************************************
'*  関数名      : afUpdData() 
'*  機能概要    : 処理対象ﾃﾞｰﾀの更新
'*  引数        : 無し
'*  戻り値      : True:正常, False:異常
'*  備考        :
'*  更新履歴    : 2004/12/22 Ver 001 版数を001とする  by 山村
'*              : 2006/01/23 Rev 6.1.23 D_請求書履歴明細テーブルの項目追加に対応 by 安倍
'*              : Rev 19.10.3  No.18_015 軽減税率対応(s-57)  by 吉村
'*              : Rev 24.2.6  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
Dim xSql
Dim xIdx
Dim xChosei
Dim xChoseiNm
Dim xChoseiKb()	'追加
Dim xBiko
Dim xZei
Dim xResult
Dim xDay
Dim xSysDay
Dim xZeroSeikyuFlg

Const CON_CHOSEI1   = 9987   '調整項目名1
Const CON_CHOSEI2   = 9988   '調整項目名2
Const CON_CHOSEI3   = 9989   '調整項目名3
Const CON_CHOSEI4   = 9990   '調整項目名4
Const CON_CHOSEI5   = 9991   '調整項目名5
Const CON_CHOSEI6   = 9992   '調整項目名6
Const CON_CHOSEI7   = 9993   '調整項目名7
Const CON_CHOSEI8   = 9994   '調整項目名8
Const CON_CHOSEI9   = 9995   '調整項目名9
Const CON_CHOSEI0   = 9996   '調整項目名10
Const CON_MST		= 9997   'マスタ登録料
Const CON_SHIDO     = 9998   '操作指導料
Const CON_ZEI		= 9999   '消費税

	afUpdData=false
	
	xSysDay=Format(Now,"yyyy/mm/dd") & " " & Format(Now,"hh:nn:ss")
	xZei = Request("txtGokei") * CCur(apcurTaxRateTou) / 100
	xChosei=Split(Request("txtChosei"),",")
	xChoseiNm=Split(Request("txtChoseiNm"),",")
	xBiko=Split(Request("txtBiko"),",")
	
	objConn.BeginTrans
	
	xSql = " UPDATE D_請求書履歴 SET"
	xSql = xSql & " 当月請求金額=" & Request("txtGokei")
    if not apblnAfterTekikaku then
        xSql = xSql & ",当月消費税=" & xZei
    end if
	xSql = xSql & ",ﾏｽﾀ登録料=" & Request("txtMst")
	xSql = xSql & ",操作指導料=" & Request("txtShido")
	for xIdx=0 to 9
		'追加
		redim preserve xChoseiKb(xIdx+1)
		if Request("hidChoseiKb"&cstr(xIdx+1))="" then
			xChoseiKb(xIdx)=0
		else
			xChoseiKb(xIdx)=Request("hidChoseiKb"&cstr(xIdx+1))
		end if
		xSql = xSql & ",調整金額" & xIdx+1 & "=" & xChosei(xIdx)
		xSql = xSql & ",調整項目名" & xIdx+1 & "='" &  LTrim(xChoseiNm(xIdx)) & "'"
		xSql = xSql & ",前月調整区分" & xIdx+1 & "=" &  xChoseiKb(xIdx)	'追加
	next
	xSql = xSql & ",前月課金差額=" & Replace(Request("txtZenGokei"),",","")
	xSql = xSql & ",前月再計算請求金額=前月請求金額+" & Replace(Request("txtZenGokei"),",","")
    if not apblnAfterTekikaku then
	    xSql = xSql & ", 前月課金税差額 = " & Replace(Request("txtZenSyouhizeigaku"), ",", "")
    	xSql = xSql & ", 前月調整金差額 = " & Replace(Request("hidZengetsuTyouseiKingaku"), ",", "")
        xSql = xSql & ", 前月調整金税差額 = " & Replace(Request("txtZengetsuTyouseiSyouhizeigaku"), ",", "")
    end if
	for xIdx=0 to 2
		xSql = xSql & ",備考" & xIdx+1 & "='" &  LTrim(xBiko(xIdx)) & "'"
	next
	xSql = xSql & ",発行ﾌﾗｸﾞ=0"
	xSql = xSql & ",更新日付='" & xSysDay & "'"
	xSql = xSql & " WHERE 請求書番号='" & Request("hidSeikyuNo") & "'"
	Call csWriteDebugLog("afUpdData(pop.asp)", "【SQL】" & xSql)
	
	objConn.execute xSql
	if Err<>0 then
		objConn.RollBackTrans
        Call csOutputLogTxt(err.number, "afUpdData(pop.asp):" & err.Description & "【SQL】" & xSQL, "Error", agstrLogName)
		call asDisplayMsg(99)
		exit function
	end if

	for xIdx=0 to 9
		xSql = " UPDATE D_請求書履歴明細 SET"
		xSql = xSql & " 請求金額=" & xChosei(xIdx)
		xSql = xSql & ",明細名称='" &  LTrim(xChoseiNm(xIdx)) & "'"
		xSql = xSql & ",前月フラグ=" & Trim(xChoseiKb(xIdx)) 
		xSql = xSql & ",更新日付='" & xSysDay & "'"
		xSql = xSql & " WHERE 請求書番号='" & Request("hidSeikyuNo") & "'"
		xSql = xSql & " AND 行番号=" & CON_CHOSEI1+xIdx 
		Call csWriteDebugLog("afUpdData(pop.asp)", "【SQL】" & xSql)
		
		objConn.execute xSql
		if Err<>0 then
			objConn.RollBackTrans
            Call csOutputLogTxt(err.number, "afUpdData(pop.asp):" & err.Description & "【SQL】" & xSQL, "Error", agstrLogName)
			call asDisplayMsg(99)
			exit function
		end if
	Next
	
	'ﾏｽﾀ登録料
	xSql = " UPDATE D_請求書履歴明細 SET"
	xSql = xSql & " 請求金額=" & Request("txtMst")
	xSql = xSql & ",更新日付='" & xSysDay & "'"
	xSql = xSql & " WHERE 請求書番号='" & Request("hidSeikyuNo") & "'"
	xSql = xSql & " AND 行番号=" & CON_MST 
	Call csWriteDebugLog("afUpdData(pop.asp)", "【SQL】" & xSql)
	
	objConn.execute xSql
	if Err<>0 then
		objConn.RollBackTrans
        Call csOutputLogTxt(err.number, "afUpdData(pop.asp):" & err.Description & "【SQL】" & xSQL, "Error", agstrLogName)
		call asDisplayMsg(99)
		exit function
	end if

	'操作指導料
	xSql = " UPDATE D_請求書履歴明細 SET"
	xSql = xSql & " 請求金額=" & Request("txtShido")
	xSql = xSql & ",更新日付='" & xSysDay & "'"
	xSql = xSql & " WHERE 請求書番号='" & Request("hidSeikyuNo") & "'"
	xSql = xSql & " AND 行番号=" & CON_SHIDO 
	Call csWriteDebugLog("afUpdData(pop.asp)", "【SQL】" & xSql)
	
	objConn.execute xSql
	if Err<>0 then
		objConn.RollBackTrans
        Call csOutputLogTxt(err.number, "afUpdData(pop.asp):" & err.Description & "【SQL】" & xSQL, "Error", agstrLogName)
		call asDisplayMsg(99)
		exit function
	end if

    If apblnAfterReduced Then
        '税率別対象合計
        xSql = " UPDATE D_請求書履歴明細 SET"
        xSql = xSql & " 請求金額=" & Request("txtGokei")
        xSql = xSql & ",更新日付='" & xSysDay & "'"
        xSql = xSql & " WHERE 請求書番号='" & Request("hidSeikyuNo") & "'"
        xSql = xSql & " AND 行番号 = 9999"
        xSql = xSql & " and 前月ﾌﾗｸﾞ = 0 "
        Call csWriteDebugLog("afUpdData(pop.asp)", "【SQL】" & xSql)
        
        objConn.execute xSql
        if Err<>0 then
            objConn.RollBackTrans
            Call csOutputLogTxt(err.number, "afUpdData(pop.asp):" & err.Description & "【SQL】" & xSQL, "Error", agstrLogName)
            call asDisplayMsg(99)
            exit function
        end if
        
        '税率別対象合計前月差額
        xSql = " UPDATE D_請求書履歴明細 SET"
        xSql = xSql & " 請求金額=" & Request("txtZenGokei")
        xSql = xSql & ",更新日付='" & xSysDay & "'"
        xSql = xSql & " WHERE 請求書番号='" & Request("hidSeikyuNo") & "'"
        xSql = xSql & " AND 行番号 = 9999"
        xSql = xSql & " and 前月ﾌﾗｸﾞ = 1 "
        Call csWriteDebugLog("afUpdData(pop.asp)", "【SQL】" & xSql)
        
        objConn.execute xSql
        if Err<>0 then
            objConn.RollBackTrans
            Call csOutputLogTxt(err.number, "afUpdData(pop.asp):" & err.Description & "【SQL】" & xSQL, "Error", agstrLogName)
            call asDisplayMsg(99)
            exit function
        end if
        
        '税率別消費税、消費税
        xSql = " UPDATE D_請求書履歴明細 SET"
        xSql = xSql & " 請求金額=" & xZei
        xSql = xSql & ",更新日付='" & xSysDay & "'"
        xSql = xSql & " WHERE 請求書番号='" & Request("hidSeikyuNo") & "'"
        xSql = xSql & " AND 行番号 IN (10000, 10001)"
        xSql = xSql & " and 前月ﾌﾗｸﾞ = 0 "
        Call csWriteDebugLog("afUpdData(pop.asp)", "【SQL】" & xSql)
        
        objConn.execute xSql
        if Err<>0 then
            objConn.RollBackTrans
            Call csOutputLogTxt(err.number, "afUpdData(pop.asp):" & err.Description & "【SQL】" & xSQL, "Error", agstrLogName)
            call asDisplayMsg(99)
            exit function
        end if
        
        if not apblnAfterTekikaku then
            '税率別消費税前月差額、消費税前月差額
            xSql = "update D_請求書履歴明細 set "
            xSql = xSql & " 請求金額 = " & Replace(Request("txtZenSyouhizeigaku"), ",", "")
            xSql = xSql & ", 更新日付 = '" & xSysDay & "' "
            xSql = xSql & " where 請求書番号 = '" & Request("hidSeikyuNo") & "' "
            xSql = xSql & " AND 行番号 IN (10000, 10001)"
            xSql = xSql & " and 前月ﾌﾗｸﾞ = 1 "
            Call csWriteDebugLog("afUpdData(pop.asp)", "【SQL】" & xSql)
        
            objConn.Execute xSql
            If Err <> 0 Then
                objConn.RollBackTrans
                Call csOutputLogTxt(err.number, "afUpdData(pop.asp):" & err.Description & "【SQL】" & xSQL, "Error", agstrLogName)
                Call asDisplayMsg(99)
                Exit Function
            End If
        end if

    Else
        '消費税
        xSql = " UPDATE D_請求書履歴明細 SET"
        xSql = xSql & " 請求金額=" & xZei
        xSql = xSql & ",更新日付='" & xSysDay & "'"
        xSql = xSql & " WHERE 請求書番号='" & Request("hidSeikyuNo") & "'"
        xSql = xSql & " AND 行番号=" & CON_ZEI 
        xSql = xSql & " and 前月ﾌﾗｸﾞ = 0 "
        Call csWriteDebugLog("afUpdData(pop.asp)", "【SQL】" & xSql)
        
        objConn.execute xSql
        if Err<>0 then
            objConn.RollBackTrans
            Call csOutputLogTxt(err.number, "afUpdData(pop.asp):" & err.Description & "【SQL】" & xSQL, "Error", agstrLogName)
            call asDisplayMsg(99)
            exit function
        end if

        if not apblnAfterTekikaku then
            ' 前月消費税
            xSql = "update D_請求書履歴明細 set "
            xSql = xSql & " 請求金額 = " & Replace(Request("txtZenSyouhizeigaku"), ",", "")
            xSql = xSql & ", 更新日付 = '" & xSysDay & "' "
            xSql = xSql & " where 請求書番号 = '" & Request("hidSeikyuNo") & "' "
            xSql = xSql & " and 行番号 = " & CON_ZEI
            xSql = xSql & " and 前月ﾌﾗｸﾞ = 1 "
            Call csWriteDebugLog("afUpdData(pop.asp)", "【SQL】" & xSql)
        
            objConn.Execute xSql
            If Err <> 0 Then
                objConn.RollBackTrans
                Call csOutputLogTxt(err.number, "afUpdData(pop.asp):" & err.Description & "【SQL】" & xSQL, "Error", agstrLogName)
                Call asDisplayMsg(99)
                Exit Function
            End If
        end if
    End IF

	xSql = " SELECT 計算列_ゼロ円請求書ﾌﾗｸﾞ"
	xSql = xSql & " FROM D_請求書履歴"
	xSql = xSql & " WHERE 請求書番号='" & Request("hidSeikyuNo") & "'"
	Call csWriteDebugLog("afUpdData(pop.asp)", "【SQL】" & xSql)

	'SQL実行
	Select Case cfGetSearchData(xSql,xZeroSeikyuFlg,False)
		Case SQL_SUCCESS
			Select Case Request("hidCallProgramId")
				Case "GDF020"
					xSql = " UPDATE WD_請求処理"
					xSql = xSql & " SET ゼロ円請求書ﾌﾗｸﾞ=" & xZeroSeikyuFlg
					xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
					xSql = xSql & "   AND 作成日時 = '" & Request("hidWkTime") & "'"
					xSql = xSql & "   AND 請求書番号 ='" & Request("hidSeikyuNo") & "'"
					Call csWriteDebugLog("afUpdData(pop.asp)", "【SQL】" & xSql)
				Case "GDR060"
					xSql = " UPDATE WD_請求書再発行"
					xSql = xSql & " SET ゼロ円請求書ﾌﾗｸﾞ=" & xZeroSeikyuFlg
					xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
					xSql = xSql & "   AND 作成日時 = '" & Request("hidWkTime") & "'"
					xSql = xSql & "   AND 請求書番号 ='" & Request("hidSeikyuNo") & "'"
					Call csWriteDebugLog("afUpdData(pop.asp)", "【SQL】" & xSql)
			End Select

			objConn.execute xSql
			if Err<>0 then
				objConn.RollBackTrans
				Call csOutputLogTxt(err.number, "afUpdData(pop.asp):" & err.Description & "【SQL】" & xSQL, "Error", agstrLogName)
				call asDisplayMsg(99)
				exit function
			end if
		Case SQL_NG
			'エラー時
            Call csOutputLogTxt(err.number, "afUpdData(pop.asp):" & err.Description & "【SQL】" & xSQL, "Error", agstrLogName)
			Call asDisplayMsg(99)
	End Select

	objConn.CommitTrans
		
	afUpdData=true	

end function
%>


<%
function afGetData()
'************************************************************************
'*  関数名      : afGetData() 
'*  機能概要    : 表示ﾃﾞｰﾀの取得
'*  引数        : 無し
'*  戻り値      : True:正常, False:異常
'*  備考        :
'*  更新履歴    : 2004/12/22 Ver 001 版数を001とする  by 山村
'*              : 2009/05/08 Rev 9.5.8 請求先にメーカーを追加 by 鈴木
'*              : Rev 15.8.19 No.15_024 請求業務改善(二次)対応 調整金額入力画面の請求書名の取得方法変更  by 森川
'*              : Rev 19.10.3  No.18_015 軽減税率対応(s-57)  by 吉村
'*              : Rev 24.2.6  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
	Const X_CON_SETTEIKBN_TENPOEIGYOSHO = 2 '[D_請求個別].[設定区分]：店舗営業所

    Dim xSql
	Dim xCnt
	Dim xIdx

	afGetData=False
	apWkTime=Request("apWkTime")
	apCallProgramId=Request("apCallProgramId")
	
	'SQL作成(請求先別)
	xSql = ""
	xSql = xSql & "SELECT TBL_請求書.請求書番号"
	xSql = xSql & "     , TBL_請求書.企業CD"
	xSql = xSql & "     , TBL_企業名.企業名称"
	xSql = xSql & "     , IsNull(TBL_請求書.社名,IsNull(TBL_請求店舗.社名,IsNull(TBL_請求企業.社名,'')))"
	xSql = xSql & "     , 課金額"
	xSql = xSql & "     , 加入金額"
	xSql = xSql & "     , ﾏｽﾀ登録料"
	xSql = xSql & "     , 操作指導料"
	xSql = xSql & "     , TBL_請求書.備考1"
	xSql = xSql & "     , TBL_請求書.備考2"
	xSql = xSql & "     , TBL_請求書.備考3"
	xSql = xSql & "     , 当月請求金額"
	xSql = xSql & "     , 前月課金差額"
	For xIdx = 1 To 10
		xSql = xSql & "     , TBL_請求書.調整金額" & xIdx
		xSql = xSql & "     , TBL_請求書.調整項目名" & xIdx
		xSql = xSql & "     , TBL_請求書.前月調整区分" & xIdx
	Next
	xSql = xSql & "     , 前月課金税差額"
	xSql = xSql & "     , 前月調整金税差額"
	xSql = xSql & "     , 前月調整金差額"
	xSql = xSql & "  FROM (SELECT *"
	xSql = xSql & "          FROM D_請求書履歴"
	xSql = xSql & "         WHERE 請求書番号 = '" & apSeikyuNo & "'"
	xSql = xSql & "       ) TBL_請求書"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT"
    xSql = xSql & "          D_請求.企業CD"
    xSql = xSql & "         ,D_請求.社名"
	xSql = xSql & "          FROM D_請求"
	xSql = xSql & "         WHERE 企業区分 = " & apDispFlg
	xSql = xSql & "       ) TBL_請求企業"
	xSql = xSql & "    ON TBL_請求書.企業CD = TBL_請求企業.企業CD"
    xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT"
    xSql = xSql & "          D_請求個別.企業CD"
    xSql = xSql & "         ,D_請求個別.店舗CD"
    xSql = xSql & "         ,D_請求個別.社名"
	xSql = xSql & "          FROM D_請求個別"
	xSql = xSql & "         WHERE 企業区分 = " & apDispFlg
    xSql = xSql & "         AND 設定区分 = " & X_CON_SETTEIKBN_TENPOEIGYOSHO
	xSql = xSql & "       ) TBL_請求店舗"
	xSql = xSql & "    ON TBL_請求書.企業CD = TBL_請求店舗.企業CD"
    xSql = xSql & "    AND TBL_請求書.店舗CD = TBL_請求店舗.店舗CD"
	'企業・業者・メーカーごとの名称取得
	Select Case CInt(apDispFlg)
		Case 3	'企業請求
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT 企業CD"
			xSql = xSql & "             , 企業名称"
			xSql = xSql & "          FROM M_企業"
			xSql = xSql & "       ) TBL_企業名"
			xSql = xSql & "    ON TBL_請求書.企業CD = TBL_企業名.企業CD"
		Case 2	'業者請求
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT 仕入先CD 企業CD"
			xSql = xSql & "             , 仕入先名称 企業名称"
			xSql = xSql & "          FROM M_仕入先"
			xSql = xSql & "       ) TBL_企業名"
			xSql = xSql & "    ON TBL_請求書.企業CD = TBL_企業名.企業CD"
		Case 6	'メーカー請求
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT ASPITﾒｰｶｰCD 企業CD"
			xSql = xSql & "             , ﾒｰｶｰ名称 企業名称"
			xSql = xSql & "          FROM M_ﾒｰｶｰ"
			xSql = xSql & "       ) TBL_企業名"
			xSql = xSql & "    ON TBL_請求書.企業CD = TBL_企業名.企業CD"
	End Select
	Call csWriteDebugLog("afGetData(pop.asp)", "【SQL】" & xSql)
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xCnt,apDenpData,False)
		Case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
			Call asDisplayMsg(2)
		Case SQL_NG
			'エラー時
            Call csOutputLogTxt(err.number, "afGetData(pop.asp):" & err.Description & "【SQL】" & xSQL, "Error", agstrLogName)
			Call asDisplayMsg(99)
	End Select
	
	afGetData = True
	
End Function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTMLHed() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/12/22 Ver 001 版数を001とする  by 山村
'*	 	   　: Rev 24.2.6  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
Dim xButtonNext
Dim xButtonBack
Dim xIdx
Dim xTotalChoseiKingaku

CONST CON_NO = 0		'請求書番号	
CONST CON_CD = 1		'請求先企業CD	
CONST CON_NM = 2		'請求先企業名	
CONST CON_SNM = 3		'請求書名	
CONST CON_KAKIN = 4		'課金額	
CONST CON_KANYU = 5		'加入金額	
CONST CON_MST = 6		'ﾏｽﾀ登録料	
CONST CON_SHIDO = 7		'操作指導料	
CONST CON_BIKO = 8		'備考1
CONST CON_SEIKYU = 11	'当月請求金額
CONST CON_ZENKAKINSAGAKU = 12 '前月課金差額
CONST CON_CHOSEI = 13	'調整金額
CONST CON_CHOSEINM = 14 '調整項目名	
CONST CON_CHOSEIKB = 15 '前月調整区分
Const CON_KAKINZEISAGAKU  = 43  ' 前月課金税差額
Const CON_CHOSEIZEISAGAKU = 44  ' 前月調整金税差額
Const CON_CHOSEISAGAKU    = 45  ' 前月調整金差額

	if apDenpData(CON_SNM,0)="" then
		apDenpData(CON_SNM,0)=apDenpData(CON_NM,0)
	end if

	' 初期表示時の前月調整金額の合計金額を取得
	xTotalChoseiKingaku = 0
	For xIdx = 1 To 10
		If apDenpData(CON_CHOSEIKB+(xIdx*3)-3,0) = "1" Then
			xTotalChoseiKingaku = xTotalChoseiKingaku + CCur(apDenpData(CON_CHOSEI+(xIdx * 3) - 3, 0))
		End If
	Next
%>

<body>
	<form action="pop.asp" method="post" name="frmUpdate" target="_self" onsubmit="return false">
	<table WIDTH="100%" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1">
	<tr height="23px">
		<td width="20%" bgcolor="<% = GD_TABLE_TITLE %>" align="left">
			<font color="white">請求書番号</font></td>
		<td width="30%" bgcolor="<% = GD_TABLE_FIELD %>" align="left" NOWRAP><%=apDenpData(CON_NO,0)%>
			<input type="hidden" name="hidSeikyuNo" value="<%=apDenpData(CON_NO,0)%>">
			<input type="hidden" name="hidMonth" value="<%=apstrSeikyuYm %>">
			<input type="hidden" name="hidPhase" value="1">
            <input type="hidden" name="hidKbn" value="<% = apDispFlg %>">
            <input type="hidden" name="hidWkTime" value="<% = apWkTime %>">
            <input type="hidden" name="hidCallProgramId" value="<% = apCallProgramId %>"></td>
		<td width="20%" bgcolor="<% = GD_TABLE_TITLE %>" align="left">
			<font color="white">請求先企業ｺｰﾄﾞ</font></td>
		<td width="30%" bgcolor="<% = GD_TABLE_FIELD %>" align="left" NOWRAP><%=apDenpData(CON_CD,0)%></td></tr>
	<tr height="23px">
		<td bgcolor="<% = GD_TABLE_TITLE %>" align="left">
			<font color="white">請求先企業名</font></td>
		<td bgcolor="<% = GD_TABLE_FIELD %>" align="left" NOWRAP colspan="3"><%=apDenpData(CON_NM,0)%></td></tr>
	<tr height="23px">
		<td bgcolor="<% = GD_TABLE_TITLE %>" align="left">
			<font color="white">(請求書名)</font></td>
		<td bgcolor="<% = GD_TABLE_FIELD %>" align="left" NOWRAP colspan="3"><%=apDenpData(CON_SNM,0)%></td></tr>
	<tr height="23px">
		<td bgcolor="<% = GD_TABLE_TITLE %>" align="left">
			<font color="white">課金額</font></td>
		<td bgcolor="<% = GD_TABLE_FIELD %>" align="right" NOWRAP><%=FormatNumber(apDenpData(CON_KAKIN,0),0,-1,0,-1)%>
			<input type="hidden" value="<%=apDenpData(CON_KAKIN,0)%>" name="hidKakin"></td>
		<td bgcolor="<% = GD_TABLE_TITLE %>" align="left">
			<font color="white" >加入金額</font></td>
		<td bgcolor="<% = GD_TABLE_FIELD %>" align="right" NOWRAP><%=FormatNumber(apDenpData(CON_KANYU,0),0,-1,0,-1)%>
			<input type="hidden" value="<%=apDenpData(CON_KANYU,0)%>" name="hidKanyu"></td></tr>
<!-- add-sta 2006/06/22 by Abe -->
	<tr height="23px">
		<td width="20%" bgcolor="<% = GD_TABLE_TITLE %>" align="left">
			<input type="hidden" name="hidGokei" value="<%=apDenpData(CON_SEIKYU,0)%>">
			<input type="hidden" name="txtGokei" value="<%=apDenpData(CON_SEIKYU,0)%>">
			<font color="white" >合計金額</font></td>
		<td width="30%" bgcolor="Honeydew" align="right" NOWRAP id="idGokei"><%=FormatNumber(apDenpData(CON_SEIKYU,0),0,-1,0,-1)%></td>
		<% If apblnAfterTekikaku Then%>
            <td bgcolor="<% = GD_TABLE_TITLE %>" align="left">
			    <input type="hidden" name="hidHyojunGokei" value="<%=CCur(apDenpData(CON_SEIKYU,0)) + CCur(apDenpData(CON_ZENKAKINSAGAKU,0))%>">
			    <input type="hidden" name="txtHyojunGokei" value="<%=CCur(apDenpData(CON_SEIKYU,0)) + CCur(apDenpData(CON_ZENKAKINSAGAKU,0))%>">
			    <font color="white"><% =apcurTaxRateTou%>%対象合計</font></td>
		    <td width="30%" bgcolor="Honeydew" align="right" NOWRAP id="idHyojunGokei"><%=FormatNumber(CCur(apDenpData(CON_SEIKYU,0)) + CCur(apDenpData(CON_ZENKAKINSAGAKU,0)),0,-1,0,-1)%></td></tr>
        <% Else %>
		    <td bgcolor="<% = GD_TABLE_TITLE %>" align="left">
			    <input type="hidden" name="hidSyouhizeigaku" value="<%=CCur(apDenpData(CON_SEIKYU,0)) * (CCur(apcurTaxRateTou) / 100)%>">
			    <input type="hidden" name="txtSyouhizeigaku" value="<%=CCur(apDenpData(CON_SEIKYU,0)) * (CCur(apcurTaxRateTou) / 100)%>">
			    <font color="white">当月消費税額</font></td>
		    <td width="30%" bgcolor="Honeydew" align="right" NOWRAP id="idSyouhizeigaku"><%=FormatNumber(CCur(apDenpData(CON_SEIKYU,0)) * (CCur(apcurTaxRateTou) / 100),0,-1,0,-1)%></td></tr>
        <% End If %>
	<tr height="23px">
		<!-- 前月課金金額 -->
		<td width="20%" bgcolor="<% = GD_TABLE_TITLE %>" align="left" rowspan="2">
			<input type="hidden" name="hidZenGokei" value="<%=apDenpData(CON_ZENKAKINSAGAKU,0)%>">
			<input type="hidden" name="txtZenGokei" value="<%=apDenpData(CON_ZENKAKINSAGAKU,0)%>">
			<font color="white" >前月課金金額</font></td>
		<td width="30%" bgcolor="Honeydew" align="right" NOWRAP id="idZenGokei" rowspan="2"><%=FormatNumber(apDenpData(CON_ZENKAKINSAGAKU,0),0,-1,0,-1)%></td>

		<% If apblnAfterTekikaku Then%>
 		    <td bgcolor="<% = GD_TABLE_TITLE %>" align="left">
			    <input type="hidden" name="hidHyojunZeigaku" value="<%=(CCur(apDenpData(CON_SEIKYU,0)) + CCur(apDenpData(CON_ZENKAKINSAGAKU,0))) * CCur(apcurTaxRateTou) / 100 %>">
			    <input type="hidden" name="txtHyojunZeigaku" value="<%=(CCur(apDenpData(CON_SEIKYU,0)) + CCur(apDenpData(CON_ZENKAKINSAGAKU,0))) * CCur(apcurTaxRateTou) / 100 %>">
			    <font color="white"><% =apcurTaxRateTou%>%消費税額</font></td>
			<td width="30%" bgcolor="Honeydew" align="right" NOWRAP id="idHyojunZeigaku"><%=FormatNumber((CCur(apDenpData(CON_SEIKYU,0)) + CCur(apDenpData(CON_ZENKAKINSAGAKU,0))) * CCur(apcurTaxRateTou) / 100,0,-1,0,-1) %></td></tr>
        <% Else %>
		    <!-- 前月消費税額 -->
		    <td bgcolor="<% = GD_TABLE_TITLE %>" align="left">
			    <input type="hidden" name="hidZenKakinZeisagaku" value="<%= CCur(apDenpData(CON_KAKINZEISAGAKU, 0)) %>">
			    <input type="hidden" name="hidZenChoseiZeisagaku" value="<%= CCur(apDenpData(CON_CHOSEIZEISAGAKU, 0)) %>">
			    <input type="hidden" name="txtZenSyouhizeigaku" value="<%= CCur(apDenpData(CON_KAKINZEISAGAKU,0)) %>">
			    <font color="white">前月消費税額</font></td>
		    <td width="30%" bgcolor="Honeydew" align="right" NOWRAP id="idZenSyouhizeigaku"><%=FormatNumber(CCur(apDenpData(CON_KAKINZEISAGAKU,0)),0,-1,0,-1)%></td></tr>
	    <tr height="23px">
		    <!-- 前月調整消費税額 -->
		    <td bgcolor="<% = GD_TABLE_TITLE %>" align="left">
			    <font color="white">前月調整消費税額</font></td>
		    <td bgcolor="<% = GD_TABLE_FIELD %>" align="left">
			    <input type="hidden" name="hidZengetsuTyouseiKingaku" value="<%= CCur(apDenpData(CON_CHOSEISAGAKU, 0)) %>">
			    <input type="hidden" name="hidZengetsuTyouseiSyouhizeigaku" value="<%= CCur(apDenpData(CON_CHOSEIZEISAGAKU, 0)) %>">
			    <input type="text" maxlength="9" style="text-align:right; width:100%" name="txtZengetsuTyouseiSyouhizeigaku" onchange="asChangeZengetsuTyouseiSyouhizeigaku();"
				    value="<%= FormatNumber(CCur(apDenpData(CON_CHOSEIZEISAGAKU, 0)),0,-1,0,-1) %>"></td></tr>
        <% End If %>

<!-- add-end 2006/06/22 by Abe -->
	</table>
	<br>
	<table WIDTH="100%" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1">
	<tr height="23px" bgcolor="<% = GD_TABLE_TITLE %>">
		<td width="20%" align="center" colspan="4">
			<font color="white">調整内容</font></td></tr>
<%	for xIdx=1 to 10	%>
	<tr height="23px">
		<td width="13%" bgcolor="<% = GD_TABLE_TITLE %>" align="left">
			<font color="white">調整金額<%=xIdx%></font></td>
		<td width="15%" bgcolor="<% = GD_TABLE_FIELD %>" align="left" NOWRAP>
			<input type="text" name="txtChosei" value="<%=FormatNumber(apDenpData(CON_CHOSEI+(xIdx*3)-3,0),0,-1,0,-1)%>" style="Width:100%;text-align:right"
			onchange="ajKeisan();cfFormatNumber(this,7,0,1,false);" maxlength="9"></td>
		<td width="13%" bgcolor="<% = GD_TABLE_TITLE %>" align="left">
			<font color="white" >調整項目<%=xIdx%></font></td>
		<td width="59%" bgcolor="<% = GD_TABLE_FIELD %>" align="left" NOWRAP>
			<input type="text" name="txtChoseiNm" value="<%=apDenpData(CON_CHOSEINM+(xIdx*3)-3,0)%>" style="Width:80%">
			<input type="checkbox" name="chkChoseiKb"
			<%if apDenpData(CON_CHOSEIKB+(xIdx*3)-3,0)="1" then%>
				checked
			<%end if%>
			onclick="if (this.checked==true){hidChoseiKb<%=xIdx%>.value=1}else{hidChoseiKb<%=xIdx%>.value=0}
			ajKeisan();">
			<input type="hidden" name="hidChoseiKb<%=xIdx%>"
			value="<%=apDenpData(CON_CHOSEIKB+(xIdx*3)-3,0)%>"
			>
			前月</td></tr>
<%	next	%>
	</table>
	<br>
	<table WIDTH="100%" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1">
	<tr height="23px" bgcolor="<% = GD_TABLE_TITLE %>">
		<td width="20%" align="center" colspan="4">
			<font color="white">その他</font></td></tr>
	<tr height="23px">
		<td width="20%" bgcolor="<% = GD_TABLE_TITLE %>" align="left">
			<font color="white">マスタ登録料</font></td>
		<td width="30%" bgcolor="<% = GD_TABLE_FIELD %>" align="right" NOWRAP>
			<input type="text" name="txtMst" value="<%=FormatNumber(apDenpData(CON_MST,0),0,-1,0,-1)%>" style="Width:100%;text-align:right" onchange="ajKeisan();cfFormatNumber(this,7,0,1,false);" maxlength="9"></td>
		<td width="20%" bgcolor="<% = GD_TABLE_TITLE %>" align="left">
			<font color="white" >操作指導料</font></td>
		<td width="30%" bgcolor="<% = GD_TABLE_FIELD %>" align="right" NOWRAP>
			<input type="text" name="txtShido" value="<%=FormatNumber(apDenpData(CON_SHIDO,0),0,-1,0,-1)%>" style="Width:100%;text-align:right" onchange="ajKeisan();cfFormatNumber(this,7,0,1,false);" maxlength="9"></td></tr>
<%	for xIdx=1 to 3	%>
	<tr height="23px">
		<td width="20%" bgcolor="<% = GD_TABLE_TITLE %>" align="left">
			<font color="white">備考<%=xIdx%></font></td>
		<td width="80%" bgcolor="<% = GD_TABLE_FIELD %>" align="left" NOWRAP colspan="3">
			<input type="text" name="txtBiko" value="<%=apDenpData(CON_BIKO+xIdx-1,0)%>" style="Width:100%;text-align:left"></td></tr>
<%	next	%>
	</table><br>
	<center>
		<input type="button" name="btnUpdate" value="更新" style="width:80px;height:25px" onclick="ajSubmit();asOpenerReload();">&nbsp;&nbsp;
		<input type="button" name="btnReset" value="リセット" style="width:80px;height:25px" onclick="asReset();">&nbsp;&nbsp;
		<input type="button" name="btnClose" value="閉じる" style="width:80px;height:25px" onclick="parent.window.close();">
		<input type="hidden" name="hidTaxRateTou" value="<%= apcurTaxRateTou %>">
		<input type="hidden" name="hidTaxRateZen" value="<%= apcurTaxRateZen %>">
		<input type="hidden" name="hidDefaultTyouseiKingaku" value="<%= xTotalChoseiKingaku %>">
		<input type="hidden" name="hidAfterTekikaku" value="<%= apblnAfterTekikaku %>">

	</center>
	</form>
</body>
</html>

<%

	
end sub
%>


<%
Sub asDisplayMsg(pErr)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/12/22 Ver 001 版数を001とする  by 山村
'*  更新履歴　: Rev 17.2.27 当月請求金額の計算ﾁｪｯｸ処理追加 by 末永
'************************************************************************
Dim xMsg

	select case pErr
	case 1
		xMsg = "更新が正常に終了しました"
	case 2
		xMsg = "請求ｺﾝﾄﾛｰﾙが設定されていません"
    case 3
        xMsg = "請求金額の計算に失敗しました。再入力してください。"
	case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	case 999
		xMsg = "データベースの接続に失敗しました。管理者にご連絡ください"
	end select
	
%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=xMsg%></strong></font><br><br>
            <% if pErr = 3 then %>
			    <input type="button" name="btnClose" value="入力画面に戻る" style="width:100px;height:25px" onclick="ajPopWin('<%=Request("hidSeikyuNo")%>', '<%=apMonth%>', '<%=apDispFlg%>');">
            <% else %>
			    <input type="button" name="btnClose" value="閉じる" style="width:80px;height:25px" onclick="parent.window.close();">
            <% end if %>
			</center></td></tr>
	</table>
</body>
</html>

<%
end sub
%>

