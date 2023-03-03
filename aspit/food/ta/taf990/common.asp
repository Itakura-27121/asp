<!-- common.asp -->
<%
'************************************************************************
'*  ファイル名: common.asp
'*  機能概要　: 共通処理
'*  備考　　　:
'*  更新履歴　: Rev.13.3.25 新規作成 by 田坂
'*            : Rev 22.6.3   V2A9-386 売上日報入力の入力欄移動でEnterキーが使えない件（help-7873） by 松尾
'*            : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************
'************************************************************************
' 定数定義
'************************************************************************
CONST P_CON_TITLE = "営業日報入力"		'プログラム名
CONST P_CON_PROGRAM_ID       = "TAF990"	'プログラムID

CONST P_CON_PHASE_SEARCH     = 1    '検索実行
CONST P_CON_PHASE_UPDATE     = 2	'更新
CONST P_CON_PHASE_LAOD_MF    = 3    '明細部取得
CONST P_CON_PHASE_CTRL_COPY  = 4    '複写ボタン制御

CONST P_CON_SHOHIN_KUBUN_FEAR   = 1 'フェアー商品
CONST P_CON_SHOHIN_KUBUN_TUUJOU = 2 '通常商品

CONST P_CON_ERR_NODATA			= 0		'対象なし
CONST P_CON_ERR_MNT_NODATA	    = 1		'MNT_光熱費管理なし
CONST P_CON_ERR_TENPO_NODATA	= 2		'店舗マスタ関連なし
CONST P_CON_ERR_DATABASE_ERROR	= 99	'データベースエラー

'************************************************************************
'*	関数名		: asOutputLogTxt 
'*	機能概要	: エラーログ出力
'*	引数		: vFunctionName	：ファンクション名
'*              : vFileName		：ファイル名
'*              : vSql			：SQL文
'*              : vMessage		：エラー内容
'*	備考		: 
'*	更新履歴	: Rev.13.3.25 新規作成 by 田坂
'************************************************************************
Sub asOutputLogTxt(ByVal vFunctionName,ByVal vFileName,ByVal vSql,ByVal vMessage)
	Dim xMessage

	xMessage = vFunctionName
	xMessage = xMessage & "(" & vFileName & ")"
	If Len(xMessage) Then
		xMessage = xMessage & "：" & vMessage
	End If
	xMessage = xMessage & "【Err.Description】" & Err.Description
	If Len(vSql) Then
		xMessage = xMessage & "【SQL】" & vSql
	End If

	'エラーログ
	Call csOutputLogTxt(Err.Number,xMessage,"Error",P_CON_PROGRAM_ID)
End Sub


%>
<script type="text/javascript">
<!--
<%Call csFuncToHankaku() %> //全角文字から半角文字へ変換

    function asjDisableText() {
        //TextBoxを入力不可に
        $("#divMeisai").find('input[type="text"]').each(function () {
            $(this).attr("readonly", "readonly");
            $(this).css("border", "none");
            $(this).css("background-color", "transparent");
        });
    }

    //数値チェック & カンマ編集　※入力チェックは行わない
    function afCanmaFormat(vObjct) {
       
        if (afDeleteCanma(vObjct) == false) { return false; }
        vObjct.value = cfChgNumToStr(vObjct.value, 1);
        return true;
    }

    //カンマ編集span用
    function afCanmaFormat_span(vObjct) {
        //二重にカンマ編集されないように先にカンマを削除
        vObjct.innerText = vObjct.innerText.replace(/,/g,'');
        //カンマ編集
        vObjct.innerText = cfChgNumToStr(vObjct.innerText, 1);
        return true;
    }

    function afDeleteCanma(vObjct) {
        vObjct.value = vObjct.value.split(",").join("");
        //入力が無い場合、処理を抜ける
	    if (vObjct.value == ''){
            return true;
        }

        //全角→半角へ
        csFuncToHankaku(vObjct);
        //カンマ編集からカンマをはずす
        if (cfChgStrToNum(vObjct.value) == null) { return false; }
        vObjct.value = cfChgStrToNum(vObjct.value);

        return true;
    }
    
    //Enter押下でフォーカス移動
    function afEnterToTab(vObject){
        var xNextTabIndex = vObject.tabIndex + 1;
        $(vObject).change();
        $("[tabindex=" + xNextTabIndex + "]").focus().select();
    }
//-->
</script>
