<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../ggf209/common_vbscript.asp"-->
<!--#INCLUDE FILE="../ggf209/common_javascript.asp"-->

<%
'************************************************************************
'*  ファイル名	    : meisai_tablet.asp
'*  機能概要		: 明細画面を表示(ﾀﾌﾞﾚｯﾄ)
'*  備考			:
'*  更新履歴		: Rev 11.9.8 新規作成 by 神田
'*				    : Rev 11.12.8 単価洗替え対応 by 酒匂
'*				    : Rev 13.11.6 棚卸実施日のチェック処理対応 by 原田
'*				    : Rev 14.1.20 入力状況チェック機能追加 by 酒匂
'*		            : Rev 14.2.20 入力状況検索機能追加 by 福岡
'************************************************************************
%>

<%
Dim aplngKigyoCd                    '企業コード
Dim apintFcKbn						'FCｵｰﾅｰ区分(0:直営,1:FCｵｰﾅｰ)
Dim apintKessanbi                   '決算日
Dim apintGetsudoFlg                 '月度フラグ
Dim apintRironchiKbn				'理論値表示区分
Dim aplngTenpoCd                    '店舗コード
Dim apstrTenpoNm					'店舗名称
Dim apintTenpoKbn			        '店舗区分【0：店舗 1：本部】
Dim aplngBumonCd                    '部門コード
Dim aplngHBunruiCd					'発注分類コード
Dim apintHBunruiKbn					'発注分類登録区分(0:店舗発注分類,1:業態発注分類)
Dim aplngDBunruiCd					'大分類コード
Dim aplngCBunruiCd					'中分類コード
Dim apstrSessionID                  'セッションID
Dim apstrSysDate                    'システム日付(WK作成日付)
Dim apintKensu                      '表示件数
Dim apintKensakuHoukou              '検索方向
Dim apintRcdNumber                  '表示データ先頭
Dim apintKensakuJyouken             '検索条件(ソート順)
Dim apintKensakuJyouken2            '検索条件
Dim apintYear                       '年
Dim apintMonth                      '月
Dim apintDay                        '日
Dim apstrTanaoroshiDay              '棚卸日
Dim apstrTanaGetudo					'棚卸月度
Dim apstrErrMsgSub                  'エラー補助
Dim aplngMidashiCnt                 '見出数
Dim aplngMeisaiCnt                  '明細行数
Dim aplngFoodCnt                    '食材単位の件数
Dim apstrDataTbl()                  '検索結果データ
Dim aplngDataCnt                    '検索データ総数
Dim apEditFlg                       '編集フラグ
Dim apstrNow
Dim apstrPrcId						'プロジェクトID
Dim apintTankaTaniKbn            
Dim apintHacchuTaniKbn  
Dim apintChoriTaniKbn
Dim apintTanaTaniKbn
Dim apintBunruiBetsuKbn
Dim apintCdDispKbn
Dim apintTankaKeisanKbn             '単価計算区分（0:最終仕入単価　1:月別総平均単価）

'----------Rev 13.11.6--------------------------------
Dim apintDayKubun                   '棚卸日設定区分
Dim apstrInitDate                   '初期日付
Dim apintSeigyo                     '棚卸制御区分
'-----------------------------------------------------

Dim apintErrCd						'ｴﾗｰｺｰﾄﾞ
Dim apintSelTenpoIdx				'店舗Index
Dim apstrBunruiName					'発注分類名称
Dim apintFcMode			'(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim apstrLogonUserId	'ﾛｸﾞｵﾝﾕｰｻﾞID
Dim apintSelTenpoKbn	'店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)

Dim apCheckUseFlg                   '入力チェック機能を使う：1　使わない：0
Dim apTanaKbn(7)                    '月末棚卸区分,曜日棚卸区分1～7
Dim apCalenderKbn                   '棚卸ｶﾚﾝﾀﾞｰ使用区分
Dim apCntMinyuryoku                 '未入力件数
Dim apCntFuseigou                   '数量不整合件数
Dim apintNyuryokuJokyo
Dim apintMinyuryokuHyouji

' Add -S- Rev 14.2.20
Dim apintFlgSearchWarning           '実績有かつ今棚未入力/前棚+入庫＜今棚/全件 検索フラグ
' Add -E- Rev 14.2.20

Const COLIDX_SYOKUZAICD = 0         '食材名称
Const COLIDX_SYOKUZAINM = 1         '食材名称
Const COLIDX_RIRONZAIKO = 2         '理論在庫数
Const COLIDX_TANAOROSHISUU = 3      '棚卸数量
Const COLIDX_TANNI = 4              '単位
Const COLIDX_TANAOROSHITANKA = 5    '単価
Const COLIDX_TANAOROSHIKINGAKU = 6  '金額
Const COLIDX_DAIBUNRUICD = 7        '大分類CD
Const COLIDX_DAIBUNRUINM = 8        '大分類名称
Const COLIDX_TYUUBUNRUICD = 9       '中分類CD
Const COLIDX_TYUUBUNRUINM = 10      '中分類名称
Const COLIDX_RECKBN = 11            'レコード区分
Const COLIDX_BAIRITSU = 12          '変換倍率
Const COLIDX_HYOJITANKA = 13        '単価（変換後）
Const COLIDX_TANKATANIFLG = 14      '単価単位ﾌﾗｸﾞ
Const COLIDX_TANNICD = 15           '単位CD(変換後）
Const COLIDX_ROWSPAN = 16           '単位数
Const COLIDX_ZAIKOSUFORCHECK = 17        '入力チェック用在庫数
Const COLIDX_TANAOROSHISUFORCHECK = 18   '入力チェック用棚卸数
Const COLIDX_ZENTANASU = 19              '前回棚卸数
Const COLIDX_NYUKOSU = 20                '棚卸後入庫数
%>

<%
'----------Rev 13.11.6--------------------------------
	apstrInitDate = format(Request("selYear") + "/" + Request("selMonth") + "/" + Request("selDay"),"yyyy/mm/dd")
	apintSeigyo   = Request("hidSeigyo")
'-----------------------------------------------------
%>

<%
	'情報取得
	Call asGetParams_Multi()
%>
<!--#INCLUDE FILE="../ggf209/common_meisai.asp"-->
<%
	'JavaScript関数作成
	Call cfFormatNumber()
	Call csRoundNumber()

	'セッションチェック
	If cfSessionChk Then 
		'DB接続
		Call cfConnectDatabase()

		Call asMain()

		'DB切断
		Call cfCloseDatabase()
	End If
%>

<%If cfEnable_iScroll Then
  'iScrollを使用している場合%>
	<script Language="JavaScript">
	<!--
		$(function(){

			//iScrollのﾘｾｯﾄ
			setTimeout(function () { myScroll.refresh(); }, 0);

			//iScrollをﾄｯﾌﾟに移動
			myScroll.scrollTo(0,0,'0')
		})
	-->
	</script>
<%End If%>


<%
Sub asMain()
'************************************************************************
'*  関数名　　　: Sub asMain() 
'*  機能概要　　: ﾒｲﾝ処理
'*  引数　　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: Rev 11.9.8 新規作成 by 神田
'*              : Rev 13.11.6 棚卸実施日のチェック処理追加 by 原田
'*			  　: Rev 14.2.20 入力状況検索機能追加 by 福岡
'************************************************************************

	apstrNow= Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")

	apintFcMode      = CInt(Right(Session("PROCID"),1))
	if apintFcMode = 9 then
		apintFcMode = 0
	end if
	apstrLogonUserId = Session("LOGONID")
	apintSelTenpoKbn = 9
    
	'店舗CD取得
	If Not afGetTenpoCd() Then Exit Sub

	'マスタデータ取得
	If Not afGetMst() Then Exit Sub
    
    '棚卸実施日のチェック---------Rev 13.11.6
	If Not apstrInitDate = "" Then      '--初期日付が空白でない時
        If Trim(Session("ComType")) = CON_TENPO AND apintSeigyo = "1" Then '--店舗ﾛｸﾞｲﾝ時
            If Not (DateCheck()) Then
                apstrErrMsgSub = Cstr(Year(apstrInitDate)) + "年" + Cstr(Month(apstrInitDate)) + "月" + Cstr(Day(apstrInitDate)) + "日"
                asErrorHTML(13)
                Exit Sub
            End If
        End If    
    End If
        
	'検索実行時はワーク作成
' Upd -S- Rev 14.2.20
'	If apintKensakuHoukou = "0" Then
    if (apintKensakuHoukou = "0" And apintFlgSearchWarning = "0") then
' Upd -E- Rev 14.2.20

		'操作監視履歴(検索開始)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteLog(False,apstrNow)
		End If

		'WK作成
		If Not afCreateWkData() Then Exit Sub

		'WK(WG_中間棚卸F)作成
		If Not afCreateWkData_Chukan() Then Exit Sub

	End If

	Select Case Request("hidUpFlg")
		Case "0"
		'データ取得
			If Not afGetData() Then Exit Sub

			'HTML編集
			Call asEditMeisaiHTML_Tablet()

		Case "1"
			'ワーク更新
			If Not afWkUpdate() Then Exit Sub

			'データ取得
			If Not afGetData() Then Exit Sub

			'HTML編集
			Call asEditMeisaiHTML_Tablet()

		Case "2"

			'ワーク更新
			If Not afWkUpdate() Then Exit Sub

			'データ更新
			If afUpdate = False Then Exit Sub

			'結果表示
			asErrorHTML(11)
			Exit Sub

	End Select

	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False,apstrNow)
	End If

End Sub
%>

<%
Sub asEditMeisaiHTML_Tablet()
'************************************************************************
'*  関数名　　　: Sub asEditHTML_Tablet() 
'*  機能概要　　: 明細表示HTML
'*  引数　　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: Rev 11.9.8 新規作成 by 神田
'*				: Rev 14.1.20 入力状況チェック機能追加 by 酒匂
'*			  　: Rev 14.2.20 入力状況検索機能追加 by 福岡
'************************************************************************
Dim xIdx        'ループカウンタ
Dim xMidashi
Dim xMeisai
Dim xNextTab
Dim xFoodIdx    '食材内でのカウント
Dim xOldCd
Dim xTanaOroshiDate
Dim xPage
Dim xTxtType
Dim xWidthCol
Dim xColSpan
    
    apEditFlg = true

	xTanaOroshiDate = apintYear & "年" & apintMonth & "月" & apintDay & "日("
	xTanaOroshiDate = xTanaOroshiDate & Format(apintYear & "/" & apintMonth & "/" & apintDay,"aaa") & ")"

	xPage = Clng(apintRcdNumber)/Clng(apintKensu)+1 & "/" & (Clng(aplngDataCnt)+Clng(apintKensu)-1)\Clng(apintKensu)
	
    xWidthCol = "170px"
    If apCheckUseFlg = 0 Then
        xColSpan= "5"
    Else
        xColSpan= "7"
    End If    
%>
<script Language="JavaScript">
<!--
	//更新ﾌﾗｸﾞのﾘｾｯﾄ
	$('input[name=hidUpFlg]').val(0);

	//ﾎﾞﾀﾝの設定
	$("#idUpdateBtn").show();

	//ﾍｯﾀﾞｰ部の設定
	$("#divMeisaiHeader").show();
<%If apintKensakuHoukou = "0" And apintFlgSearchWarning = "0" Then%>
	$("#idTanaOroshiDate").text('<%=xTanaOroshiDate%>');
	$("#idTenpoName").text('<%=apstrTenpoNm%>');
	$("#idBunruiName").text('<%=apstrBunruiName%>');
<%End If%>
	
	<%If apintRironchiKbn = "1" Then%>
		$("#tdRironZaiko").show();
	<%Else%>
		$("#tdRironZaiko").hide();
	<%End If%>
	
	<%If apCheckUseFlg <> 0 Then%>
		$("#tdNyuryokuJokyo").show();
	    $("#idCntMinyuryoku").text('<%=apCntMinyuryoku%>');
	    $("#idCntFuseigou").text('<%=apCntFuseigou%>');
		$("#tdZenTanaSu").show();
		$("#tdNyukoSu").show();
		$("#tdTenpoName").hide();
	<%Else%>
		$("#tdNyuryokuJokyo").hide();
		$("#tdZenTanaSu").hide();
		$("#tdNyukoSu").hide();
		$("#tdTenpoName").show();
	<%End If%>	


	//ﾌｯﾀｰ部の設定
	$("#divMeisaiFooter").show();
	<%If (apintRcdNumber+Cint(apintKensu)-1)\apintKensu+1 <> 1 Then%>
		$("#idbtnBefore").show();
	<%Else%>
		$("#idbtnBefore").hide();
	<%End If%>
	<%If apintRcdNumber/apintKensu+1 < (Clng(aplngDataCnt)+apintKensu-1)\apintKensu Then%>
		$("#idbtnAfter").show();
	<%Else%>
		$("#idbtnAfter").hide();
	<%End If%>

	$("#idPage").text('<%= xPage %>');
//-->
</script>

<%
'HTML文作成
%>
<div style="margin-left:10px;margin-right:10px;margin-bottom:10px;">
<form action="default.asp" method="POST" name="frmMeisai" id="idFrmMeisai" target="_self" onsubmit="return false;">
<%'** 明細部 **%>
	<table class="tbl_radius tbl_shadow tbl_border" width="100%" cellpadding="0" cellspacing="0" id="idTblMeisai">
<%
'Add -S- Rev.14.2.20
If aplngDataCnt > 0 Then
'Add -E- Rev.14.2.20
%>
<%
aplngMeisaiCnt = 0
aplngFoodCnt = -1
xFoodidx = 0
Dim xOldDaiCd
Dim xOldTyuuCd
Dim xClassName
Dim xTaniColor
xOldDaiCd = ""
xOldTyuuCd = ""
xClassName = "cell_field_2"
xTaniColor = ""
For xIdx = 0 To Ubound(apstrDataTbl,2)

	'大分類ヘッダ
	If apintKensakuJyouken = 1 And Trim(xOldDaiCd) <> Trim(apstrDataTbl(COLIDX_DAIBUNRUICD,xIdx)) Then
		xMidashi="大分類:" & apstrDataTbl(COLIDX_DAIBUNRUICD,xIdx) & " " & apstrDataTbl(COLIDX_DAIBUNRUINM,xIdx)
%>
	<tr>
	<!--大分類名-->
		<td class="cell_header cell_left" colspan="<%=xColSpan %>"><%= xMidashi %></td>
	</tr>
<%			
	End If

	'中分類ヘッダ
	If apintKensakuJyouken = 1 And (Trim(xOldDaiCd) <> Trim(apstrDataTbl(COLIDX_DAIBUNRUICD,xIdx)) Or Trim(xOldTyuuCd) <> Trim(apstrDataTbl(COLIDX_TYUUBUNRUICD,xIdx))) Then
		If apstrDataTbl(COLIDX_TYUUBUNRUICD,xIdx) = "0" Then
			xMidashi="中分類:未設定"
		Else
			xMidashi="中分類:" & apstrDataTbl(COLIDX_TYUUBUNRUICD,xIdx) & " " & apstrDataTbl(COLIDX_TYUUBUNRUINM,xIdx)
		End If
%>
	<tr>
	<!--中分類名-->
		<td class="cell_header cell_left" colspan="<%=xColSpan %>"><%= xMidashi %></td>
	</tr>
<%
	End If
	xOldDaiCd = apstrDataTbl(COLIDX_DAIBUNRUICD,xIdx)
	xOldTyuuCd = apstrDataTbl(COLIDX_TYUUBUNRUICD,xIdx)

'-- 明細データ ----------

	'単価単位行
	If Trim(xOldCd) <> Trim(apstrDataTbl(COLIDX_SYOKUZAICD,xIdx)) Then
		aplngFoodCnt = aplngFoodCnt + 1
%>
		<!--更新フラグ-->
		<input type="hidden" name="hidUpFlg_Row<%=aplngFoodCnt%>" value="0">
		<!--食材CD-->
		<input type="hidden" name="hidSyokuzaiCd<%=aplngFoodCnt%>" value="<%=apstrDataTbl(COLIDX_SYOKUZAICD,xIdx)%>">
		<!--棚卸金額-->   
		<input type="hidden" name="hidTanaoroshiKingaku<%=aplngFoodCnt%>" value="<%=FormatNumber(apstrDataTbl(COLIDX_TANAOROSHIKINGAKU,xIdx),0)%>">
		<!--棚卸単価--> 
		<input type="hidden" name="hidTanaoroshiTanka<%=aplngFoodCnt%>" value="<%=apstrDataTbl(COLIDX_TANAOROSHITANKA,xIdx)%>">
<%
	End If

	If IsNull(apstrDataTbl(COLIDX_RIRONZAIKO,xIdx)) = False Then
		xMeisai = FormatNumber(apstrDataTbl(COLIDX_RIRONZAIKO,xIdx),3)
	Else
		xMeisai = "&nbsp;"
	End If
%>
	<tr>
<%	If Trim(xOldCd) <> Trim(apstrDataTbl(COLIDX_SYOKUZAICD,xIdx)) Then%>
<%		If xClassName = "cell_field_2" Then
			xClassName = "cell_field"
		Else
			xClassName = "cell_field_2"
		End If%>
		<td width="*" class="<%=xClassName%> cell_left" rowspan="<%=apstrDataTbl(COLIDX_ROWSPAN,xIdx)%>">
			<table width="100%">
			<tr>
				<td class="cell_left" width="50px">
					<button class="disabledSwitchBtn" onclick="disabledSwitch('<%=xIdx%>');" id="btnYajirushi_<%=xIdx%>" name="btnYajirushi_<%=xIdx%>">
					<font id="fontYajirushi_<%=xIdx%>">▼</font>
					</button>
				</td>
			<!--食材名-->
				<td class="cell_left"><%=apstrDataTbl(COLIDX_SYOKUZAINM,xIdx)%></td>
			</tr>
			<tr>
				<td colspan="2">
				<div id="divDenpyou_<%=xIdx%>" style="display:none;">
					<table width="100%">
					<tr>
						<td colspan="2"><hr size="1"></td>
					</tr>
					<tr>
						<td class="cell_left" width="100px">食材コード</td>
						<td class="cell_left">：<%=apstrDataTbl(COLIDX_SYOKUZAICD,xIdx)%></td>
					</tr>
					</table>
				</div>
				</td>
			</tr>
			</table>
		</td>    
<% If apCheckUseFlg <> 0 Then %>	
        <td width="100px" class="<%=xClassName%> cell_right" nowrap rowspan="<%=apstrDataTbl(COLIDX_ROWSPAN,xIdx)%>">
            <%
            if IsNull(apstrDataTbl(COLIDX_ZENTANASU,xIdx)) = false then
                Response.write(FormatNumber(apstrDataTbl(COLIDX_ZENTANASU,xIdx),3))
            End If
            %>
        </td>
        <td width="110px" class="<%=xClassName%> cell_right" nowrap rowspan="<%=apstrDataTbl(COLIDX_ROWSPAN,xIdx)%>">
            <%
            if IsNull(apstrDataTbl(COLIDX_NYUKOSU,xIdx)) = false  AND apstrDataTbl(COLIDX_NYUKOSU,xIdx) <> "0" then
                Response.write(FormatNumber(apstrDataTbl(COLIDX_NYUKOSU,xIdx),3))
            End If   
            %>                
        </td>                
<% End If %>			
		
<%		If apintRironchiKbn = "1" Then%>
	<!--理論在庫数-->
		<td width="100px" class="<%=xClassName%> cell_right" nowrap rowspan="<%=apstrDataTbl(COLIDX_ROWSPAN,xIdx)%>">
			<%=xMeisai%>
		</td>
<%		End If
	End If%>
<%	If cfEqDeviceType(G_CON_DEVICE_ANDROID) Then
		xTxtType = "text"
	Else
		xTxtType = "number"
	End If%>
	<!--棚卸数量-->
	<td width="170px" class="<%=xClassName%> cell_leftt" nowrap>
		<input type="<%=xTxtType%>" name="txtTanaoroshiSuu<%=aplngFoodCnt%>" style="text-align:right; width:100px;" maxlength="15" 
<%	If IsNumeric(apstrDataTbl(COLIDX_TANAOROSHISUU,xIdx)) Then%>
		 value="<%=cfSetFormatNumber(FormatNumber(Ccur(apstrDataTbl(COLIDX_TANAOROSHISUU,xIdx)),3))%>"
<%	End If%>
		 onchange="afChkClear(<%=aplngFoodCnt%>);$('input[name=hidUpFlg]').val(1);
				   asCngTanaoroshiSuu(<%=aplngFoodCnt%>,false);
				   $('input[name=hidUpFlg_Row<%=aplngFoodCnt%>]').val('1');">		   
	<!--単位-->
<%	If Trim(apstrDataTbl(COLIDX_TANKATANIFLG,xIdx)) = "1" Then
		xTaniColor = "FontTanni"
	Else
		xTaniColor = ""
	End If%>
		<font class="<%=xTaniColor%>"><%=cfSetSpace(apstrDataTbl(COLIDX_TANNI,xIdx))%></font>
	<!--入力状況-->
	<% If apCheckUseFlg <> 0 Then
	%>  <span id="spnIcon<%=aplngFoodCnt%>" name="spnIcon<%=aplngFoodCnt%>"> 
        &nbsp;
        </span>
    <%	End If%>
        
	</td>
	<!--単価-->
	<td width="100px" class="<%=xClassName%> cell_right" nowrap>
		<%=FormatNumber(Ccur(apstrDataTbl(COLIDX_HYOJITANKA,xIdx)),2)%>
	</td>          
	<!--金額-->
<%	If Trim(xOldCd) <> Trim(apstrDataTbl(COLIDX_SYOKUZAICD,xIdx)) Then%>
	<td width="100px" class="<%=xClassName%> cell_right" nowrap rowspan="<%=apstrDataTbl(COLIDX_ROWSPAN,xIdx)%>">
		<span id="spnTanaoroshiKingaku<%=aplngFoodCnt%>" name="spnTanaoroshiKingaku<%=aplngFoodCnt%>">
			<%=FormatNumber(apstrDataTbl(COLIDX_TANAOROSHIKINGAKU,xIdx),0)%>
		</span>
	</td>
<%	End If%>
	<!--変換倍率-->
	<input type="hidden" name="hidBairitsu<%=aplngFoodCnt%>" value="<%=apstrDataTbl(COLIDX_BAIRITSU,xIdx)%>">
	<!--単位CD-->
	<input type="hidden" name="hidTanniCd<%=aplngFoodCnt%>" value="<%=apstrDataTbl(COLIDX_TANNICD,xIdx)%>" >
	<input type="hidden" name="hidTanaoroshiSuu<%=aplngFoodCnt%>"
	<%if isnumeric(apstrDataTbl(COLIDX_TANAOROSHISUU,xIdx)) then %>
		value="<%=FormatNumber(ccur(apstrDataTbl(COLIDX_TANAOROSHISUU,xIdx)),3)%>" />
    <%end if%>
<% If apCheckUseFlg <> 0 Then%>
	<!--在庫数FOR入力ﾁｪｯｸ-->
	<input type="hidden" name="hidZaikoSuForCheck<%=aplngFoodCnt%>" value="<%=CCUR(apstrDataTbl(COLIDX_ZAIKOSUFORCHECK,xIdx))%>" >
<% 'Add -S- Rev.14.2.20 %>
	<input type="hidden" name="hidChkWarning1<%=aplngFoodCnt%>" value="" >
	<input type="hidden" name="hidChkWarning2<%=aplngFoodCnt%>" value="" >
<% 'Add -E- Rev.14.2.20 %>
<%	End If%>	
</tr>
<%
	aplngMeisaiCnt = aplngMeisaiCnt + 1
	xOldCd = trim(apstrDataTbl(COLIDX_SYOKUZAICD,xIdx))

Next
%>
<%
'Add -S- Rev.14.2.20
Else
%>
	<input type="hidden" name="hidFlgDataNone" value="1" >
<%
End If
'Add -E- Rev.14.2.20
%>
	</table>
		<input type="hidden" name="hidFoodCnt" value="<%=aplngFoodCnt%>">
		<input type="hidden" name="hidBunruiBetsuKbn" value="<%=apintBunruiBetsuKbn%>">
<% 'Add -S- Rev.14.2.20 %>
		<input type="hidden" name="hidFlgSearchWarning" value="<%= apintFlgSearchWarning %>">
		<input type="hidden" name="hidCheckUseFlg" value="<%= apCheckUseFlg %>">
<% 'Add -E- Rev.14.2.20 %>
<table>
	<tr>
		<td>
			<input type="button" name="warning" style="font-size:14pt;width:60px;color:blue;background-color:#b3b3b3;vertical-align:middle;" value="W" onclick="afMeisaiWarning(1);">
		</td>
		<td>
			<span width="80px" align="left" style="height:30px;font-size:8pt;">&nbsp;前回棚卸数または入庫数があり棚卸数量が未入力</span><br>
		</td>
	</tr>
	<tr>
		<td>
			<input name="siyosumainasu" type="button" style="font-size:14pt;width:60px;color:red;background-color:#b3b3b3;vertical-align:middle;" value="E" onclick="afMeisaiWarning(2);">
		</td>
		<td>
			<span width="80px" align="left" style="height:50px;font-size:8pt;">&nbsp;前回棚卸数＋入庫数＜棚卸数量</span>
		</td>
	</tr>
</table>
</form>
</div>

<%'Script作成
Call asMakeJavaScript()
%>
<script Language="JavaScript">
<!--

	//Ajax Load処理
	function asAjaxMeisaiLoad()
	{
		//Ajax設定・開始処理
		asStartAjax();

		 //Ajax処理
		 $("#divMain").load("../ggf209/meisai_tablet.asp"
		, {
		 radKensakuJyouken    : <%=apintKensakuJyouken%>   //検索条件
		,radKensakuJyouken2   : <%=apintKensakuJyouken2%>  //検索条件2
		,selYear              : '<%=apintYear%>'           //棚卸日(年)
		,selMonth             : '<%=apintMonth%>'          //棚卸日(月)
		,selDay               : '<%=apintDay%>'            //棚卸日(日)
		,selKigyo             : '<%=Request("selKigyo")%>' //企業(FCｻﾞｰ)コード
		,selTenpo             : <%=apintSelTenpoIdx%>      //店舗Index
		,selBumon             : <%=aplngBumonCd%>          //部門コード
		,selBunrui            : <%=aplngHBunruiCd%>        //発注分類コード
		,selDaiBunrui         : <%=aplngDBunruiCd%>        //大分類コード
		,selChuBunrui         : <%=aplngCBunruiCd%>        //中分類コード
		,selKensu             : <%=apintKensu%>            //件数
		,hidKensakuHoukou     : $("input[name=hidKensakuHoukou]").val() //検索方向
		,hidRcdNumber         : <%=apintRcdNumber%>        //開始ﾚｺｰﾄﾞ位置
		,hidUpFlg             : $("input[name=hidUpFlg]").val()         //更新フラグ
		,hidSysDate           : '<%=apstrSysDate%>'        //作成日付
		,hidMeisaiCnt         : <%=aplngMeisaiCnt%>        //表示明細行数
		,hidRironchiHyoujiKbn : <%=apintRironchiKbn%>      //理論在庫表示区分
//		,hidTenpoNm           : '<%=apstrTenpoNm%>'        //店舗名称
		,hidFoodCnt           : <%=aplngFoodCnt%>          //表示食材行数
		,hidHBunruiKbn        : <%=apintHBunruiKbn%>       //
		,radSyokuzaiCd        : <%=apintCdDispKbn%>        //
		,hidTankaUpdFlg       : $("input[name=hidTankaUpdFlg]").val()       //
	    ,chkMinyuryokuHyouji  : $("[name=hidMinyuryokuHyouji]").val()        //未入力表示
	    ,hidFlgSearchWarning  : $("input[name=hidFlgSearchWarning]").val()  // Add Rev.14.2.20
	<%
If aplngDataCnt > 0 Then  ' Add Rev.14.2.20
	For xIdx = 0 To aplngFoodCnt%>
		,hidUpFlg_Row<%=xIdx%>         : afSetShokuzaiData($("input[name=hidUpFlg_Row<%=xIdx%>]"))         //更新フラグ
		,hidSyokuzaiCd<%=xIdx%>        : afSetShokuzaiData($("input[name=hidSyokuzaiCd<%=xIdx%>]"))        //食材CD
		,hidTanaoroshiKingaku<%=xIdx%> : afSetShokuzaiData($("input[name=hidTanaoroshiKingaku<%=xIdx%>]")) //棚卸金額
		,hidTanaoroshiTanka<%=xIdx%>   : afSetShokuzaiData($("input[name=hidTanaoroshiTanka<%=xIdx%>]"))   //棚卸単価
		,txtTanaoroshiSuu<%=xIdx%>     : afSetShokuzaiData($("input[name=txtTanaoroshiSuu<%=xIdx%>]"))     //棚卸数量
		,hidTanaoroshiSuu<%=xIdx%>     : afSetShokuzaiData($("input[name=hidTanaoroshiSuu<%=xIdx%>]"))     //棚卸数量
		,hidBairitsu<%=xIdx%>          : afSetShokuzaiData($("input[name=hidBairitsu<%=xIdx%>]"))          //変換倍率
		,hidTanniCd<%=xIdx%>           : afSetShokuzaiData($("input[name=hidTanniCd<%=xIdx%>]"))           //単位CD
	<%
	Next
End If                  ' Add Rev.14.2.20
	%>

		}
		, function(text, status) {
		    asExecute_CallBack(text, status);
		})
	}

	function afSetShokuzaiData(vObject){
	//値の設定
	var jIdx
	var jLength
	var jValue

		jLength = vObject.length;
		//初期値
		jValue = vObject[0].value;

		//ｶﾝﾏ編集でﾙｰﾌﾟ
		for (jIdx = 1 ; jIdx < jLength ; jIdx++){
			jValue = jValue + ', ' + vObject[jIdx].value;
		}
		
		//戻り値ｾｯﾄ
		return jValue;
	}

-->
</script>
<%
End Sub
%>