<!-- meisai.asp -->
<% 
'************************************************************************
'*  ファイル名      : meisai.asp
'*  機能概要        : 明細画面を表示する
'*  備考            :
'*  更新履歴　      : Rev 12.6.7 新規作成 by 小川
'*					: Rev 12.6.7 検索条件を明細に表示 by 高木
'*  　　　　        : Rev 15.8.19 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************

'************************************************************************
' ■変数宣言 
'************************************************************************
Dim apMeisaiMsgCd           '明細処理時メッセージ表示用コード

'画面からの引継ぎ項目
Dim apstrReqSelTenpoCd      '選択店舗CD(INDEX)
Dim apstrReqSelBushoCd      '選択部署CD(企業CD8桁＋部署CD4桁)
Dim apstrReqSelRecCnt	    'ﾚｺｰﾄﾞ件数

'検索結果ﾃﾞｰﾀ
Dim apstrGetTenpoCd			'店舗CD
Dim apstrGetTenpoNm			'店舗名称
Dim apstrGetBushoNm			'部署名称
Dim apstrGetAnalyzeTime     '分析時間単位(勤怠基本M)
Dim apStartTime				'開始時間(勤怠基本M)
Dim apEndTime				'終了時間(勤怠基本M)
Dim aplngTimeCnt			'検索結果データ件数

'配列
Dim apvalTimeTbl()			'データ保存配列
							'0:【時間】
							'1:【99時 or 99時99分】
							'2:【必要人員】
Dim apvalMakeTbl()			'データ保存配列
							'0:【WK時間】
							'1:【99時 or 99時99分】
							'2:【必要人員】

'--- 明細カラム数定義 ---
Const P_CON_COL_TIME         = 0  '時間(0000)
Const P_CON_COL_TIME_DISP    = 1  '表示用時間(00時00分)
Const P_CON_COL_WORKER2      = 2  '入力データ(月)
Const P_CON_COL_WORKER3      = 3  '入力データ(火)
Const P_CON_COL_WORKER4      = 4  '入力データ(水)
Const P_CON_COL_WORKER5      = 5  '入力データ(木)
Const P_CON_COL_WORKER6      = 6  '入力データ(金)
Const P_CON_COL_WORKER7      = 7  '入力データ(土)
Const P_CON_COL_WORKER8      = 8  '入力データ(日)
Const P_CON_COL_NUM          = 8  '明細データ配列のカラム数

%>

<%
Sub asMeisaiInit()
'************************************************************************
'*  関数名　　: Sub asMeisaiInit() 
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.6.7 新規作成 by 小川
'*			  : Rev 12.6.7 検索条件を明細に表示 by 高木
'************************************************************************

	'メッセージコード初期化
    apMeisaiMsgCd = 0
	
	'検索条件
	apstrReqSelTenpoCd = CStr(Request("selTenpoList"))			'引継選択店舗CD
	apstrReqSelBushoCd = CStr(Request("selBushoList"))			'引継選択部署CD

	'店舗Indexから店舗CDを取得
	If Not afGetTenpoCdFromIndex Then
		Exit Sub
	End If
    	
    '選択部署情報取得
    If Not afGetBusyoInfo Then
        Exit Sub
    End If

	'勤怠基本マスタ取得
	If Not afGetKintaiM Then
		Exit Sub
	End If
	
	'処理フェーズにより、処理を振り分ける
	Select Case apstrPhase
        Case P_CON_PHASE_SELECT
			'----------------------------------------------
			'　検索、画面表示処理
			'----------------------------------------------
			'時間配列を作成
			If Not afCreateKintaiTime Then
				Exit Sub
			End If
			
			'明細表示データ取得
			If Not afDataGet Then
				Exit Sub
			End If
			
			
        Case P_CON_PHASE_UPDATE
			'----------------------------------------------
			'　更新処理
			'----------------------------------------------
            If Not afUpdate Then
				Exit Sub
            End If
            
            '正常終了時、「更新処理が終了しました」を表示するためコードをセット
            apMeisaiMsgCd = P_CON_UPDATE_SUCCESS 
    End Select
	
End Sub
%>

<%
Function afGetTenpoCdFromIndex()
'************************************************************************
'*  関数名　　: Function afGetTenpoCdFromIndex()
'*  機能概要　: 店舗INDEXから店舗CDの取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.6.7 新規作成 by 小川
'*			　: Rev 12.6.7 検索条件を明細に表示 by 高木
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afGetTenpoCdFromIndex = False
	
	xSql = ""
	xSql = xSql & "SELECT  表示店舗CD,"
	xSql = xSql & "        表示名称"
	xSql = xSql & "  FROM " & 	cfGetTargetMasterTableName(apintFcKbn)
    xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd
    xSql = xSql & "   AND 表示順 = " &  apstrReqSelTenpoCd

	'店舗CD取得
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'ｴﾗｰ
			apMeisaiMsgCd = SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpoCdFromIndex(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPGID)
			Exit Function
		Case SQL_DATA_NONE
			apMeisaiMsgCd = SQL_DATA_NONE
			Exit Function
		Case SQL_SUCCESS
	End Select
	
	'取得した店舗CDを設定
	apstrGetTenpoCd = xData(0, 0)
	apstrGetTenpoNm = xData(1, 0)
	
	afGetTenpoCdFromIndex = True

End Function
%>

<%
Function afGetBusyoInfo()
'************************************************************************
'*  関数名　　: Function afGetBusyoInfo() 
'*  機能概要　: 部署情報を取得する
'*  引数　　　: なし
'*  戻り値    : 成功時 true / 失敗時 false
'*  備考　　　:
'*  更新履歴　: Rev 12.6.7 新規作成 by 高木
'************************************************************************
Dim xSql

    afGetBusyoInfo = False

    '店舗名を取得する
    xSql = ""
    xSql = xSql & " SELECT 部署名称"
    xSql = xSql & " FROM M_部署 "
    xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
    xSql = xSql & "   AND 部署CD = " & Right(apstrReqSelBushoCd, 4)
    Select Case cfGetSearchData(xSql,apstrGetBushoNm, False)
        Case SQL_NG
            'ｴﾗｰ
            apMeisaiMsgCd = SQL_NG
            Call csOutputLogTxt(err.number,"afGetBusyoInfo(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPGID)
            Exit Function
        Case SQL_DATA_NONE
            '検索ﾃﾞｰﾀ無し
            apMeisaiMsgCd = SQL_DATA_NONE
            Exit Function
    End Select

    afGetBusyoInfo = True
    
End Function
%>

<%
Function afGetKintaiM()
'************************************************************************
'*  関数名　　: Function afGetKintaiM() 
'*  機能概要　: 勤怠基本マスタから分析時間、開始・終了時間を取得
'*  引数　　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 12.6.7 新規作成 by 小川
'************************************************************************
Dim xSql	'SQL文字列
Dim xCnt	'取得件数
Dim xArr()	'取得データ配列

	'初期化
	afGetKintaiM = False
	
	'SQL作成
    xSql = "SELECT 分析時間単位,開始時間,終了時間 FROM VM_店舗別勤怠設定"
    xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
    xSql = xSql & "   AND 店舗CD = " & apstrGetTenpoCd
    
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xCnt,xArr,False)
		Case SQL_NG
			'ｴﾗｰ
			apMeisaiMsgCd = SQL_NG
			Call csOutputLogTxt(err.number,"afGetKintaiM(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPGID)
			Exit Function
		Case SQL_DATA_NONE
			'ﾃﾞｰﾀなし ⇒ 「勤怠基本マスタにデータがありません」
			apMeisaiMsgCd = 3
			Exit Function
		Case SQL_SUCCESS
			'データ取得成功 ⇒ 取得項目をセット
		    apstrGetAnalyzeTime = xArr(0,0)
			apStartTime = xArr(1,0)
		    apEndTime = xArr(2,0)
	End Select
	
	'戻り値設定
	afGetKintaiM = True
	
End Function
%>

<%
Function afCreateKintaiTime()
'************************************************************************
'*  関数名　　: afCreateKintaiTime()
'*  機能概要　: 勤怠基本マスタのデータを元に時間配列を作成
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.6.12 新規作成 by 小川
'*  　　　　  : Rev 15.8.19 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
Dim xIdx		'添え字

	afCreateKintaiTime = False

	'配列の初期化
	Erase apvalTimeTbl
	'カウントの初期化
	xIdx = 0

	Do 
	'時間単位の編集
		ReDim Preserve apvalTimeTbl(2,xIdx * 7 + 1)
		
		apvalTimeTbl(0,xIdx) = Left(apStartTime,2) & Right(apStartTime,2)   '時間

		'分析時間単位
		If apstrGetAnalyzeTime = "0" Then
		'1時間単位
			apvalTimeTbl(1,xIdx) = Left(apStartTime,2) & "時"
		Else
		'30分単位
			apvalTimeTbl(1,xIdx) = Left(apStartTime,2) & "時" & Right(apStartTime,2) & "分"
		End If

		'必要人員の初期化
		apvalTimeTbl(2,xIdx) = 0
		'カウントアップ
		xIdx = xIdx + 1
		
		'時間の繰り上げ
		'ＷＫ時間の作成
		If (apstrGetAnalyzeTime = "0") Or (apstrGetAnalyzeTime = "1" And Right(apStartTime,2) = "30") Then
			If CLng(Left(apStartTime,2)) < 23 Then
				apStartTime = Right("0" & (Left(apStartTime,2) + 1) & "00" ,4)
			Else
				apStartTime = "0000"
			End If
		Else
			apStartTime = Left(apStartTime, 2) & "30"
		End If

		'終了チェック
		If apstrGetAnalyzeTime = "0" Then
			If Left(apStartTime,2) = Left(apEndTime,2) Then
				aplngTimeCnt = xIdx
				Exit Do
			End If
		Else
			If apStartTime = Left(apEndTime, 2) & Right(apEndTime, 2) Then
				aplngTimeCnt = xIdx
				Exit Do
			End If
		End If
	Loop

	afCreateKintaiTime = True

End Function
%>

<%
Sub asMeisaiForDisplay()
'************************************************************************
'*  関数名　　: Sub asMeisaiForDisplay() 
'*  機能概要　: 明細HTML作成メイン処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.6.7 新規作成 by 小川
'************************************************************************

    If apMeisaiMsgCd = 0 Then
        'エラーなし、かつ検索実行時は明細HTML作成
        If apstrPhase = P_CON_PHASE_SELECT Then
        
            '明細メイン部HTML作成
            Call asMakeMeisaiHTML()
        End If
    Else
        'メッセージコードが設定されている場合、メッセージを表示
        Call asEditError(apMeisaiMsgCd)
    End If
    
End Sub
%>

<%
Function afDataGet()
'************************************************************************
'*  関数名　　: Sub afDataGet() 
'*  機能概要　: 明細データの取得（E_曜日別時間別最少人員F）
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.6.8 新規作成 by 小川
'*  　　　　  : Rev 15.8.19 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
Dim xTimeIdx	'ｼﾌﾄ時間帯件数
Dim xDataIdx	'データ件数
Dim xChgTime	'分析が1時間単位の時 0分,30分単位の時 0or30分がセット
Dim xBunbo		'分析が1時間単位の時 4,30分単位の時 2
Dim xCnt
Dim xArr()
Dim xWkSize

	afDataGet = False

	xWkSize = UBound(apvalTimeTbl, 2)

	'配列の設定
	'ReDim Preserve apvalMakeTbl(2,336)
	ReDim Preserve apvalMakeTbl(P_CON_COL_NUM, xWkSize) 

	'テーブルデータの初期化(時間のみをセット)
	For xTimeIdx = 0 To UBound(apvalTimeTbl, 2)
		apvalMakeTbl(P_CON_COL_TIME, CLng(xTimeIdx)) = apvalTimeTbl(0, xTimeIdx)
		apvalMakeTbl(P_CON_COL_TIME_DISP, CLng(xTimeIdx)) = apvalTimeTbl(1, xTimeIdx)
		apvalMakeTbl(P_CON_COL_WORKER2, CLng(xTimeIdx)) = 0
		apvalMakeTbl(P_CON_COL_WORKER3, CLng(xTimeIdx)) = 0
		apvalMakeTbl(P_CON_COL_WORKER4, CLng(xTimeIdx)) = 0
		apvalMakeTbl(P_CON_COL_WORKER5, CLng(xTimeIdx)) = 0
		apvalMakeTbl(P_CON_COL_WORKER6, CLng(xTimeIdx)) = 0
		apvalMakeTbl(P_CON_COL_WORKER7, CLng(xTimeIdx)) = 0
		apvalMakeTbl(P_CON_COL_WORKER8, CLng(xTimeIdx)) = 0
	Next

	
	'分析時間単位により、変数をセット
	If apstrGetAnalyzeTime = "0" Then
		'時間単位
		xChgTime = 0
		xBunbo   = 4
	Else
		'時分単位
		xChgTime = 30
		xBunbo   = 2
	End If

	'--*---*---ファイル検索--*---*---
	'SQL文作成
	xStr = ""
	xStr = xStr & " SELECT 時間 "
	xStr = xStr & "      , CASE 分 WHEN 0 THEN 0 "
	xStr = xStr & "                WHEN 15 THEN 0 "
	xStr = xStr & "                WHEN 30 THEN " & xChgTime
	xStr = xStr & "                WHEN 45 THEN " & xChgTime
	xStr = xStr & "                ELSE 0 END AS 分 "
	xStr = xStr & "      , SUM(必要人数) / " & xBunbo & " AS 必要人数 "
	xStr = xStr & "      , CASE 曜日 WHEN 1 THEN 8 "
	xStr = xStr & "                  ELSE 曜日 END AS 曜日 "
	xStr = xStr & "   FROM E_曜日別時間別最少人員F "
	xStr = xStr & "  WHERE 企業CD = " & aplngKigyoCd
	xStr = xStr & "    AND 店舗CD = " & apstrGetTenpoCd
	xStr = xStr & "    AND 部署CD = " & CLng(RIGHT(apstrReqSelBushoCd,4))
	xStr = xStr & "  GROUP BY 時間 "
	xStr = xStr & "         , CASE 分 WHEN 0 THEN 0 "
	xStr = xStr & "                   WHEN 15 THEN 0 "
	xStr = xStr & "                   WHEN 30 THEN " & xChgTime
	xStr = xStr & "                   WHEN 45 THEN " & xChgTime
	xStr = xStr & "                   ELSE 0 END "
	xStr = xStr & "         , CASE 曜日 WHEN 1 THEN 8 "
	xStr = xStr & "                     ELSE 曜日 END "
	xStr = xStr & "  ORDER BY 時間 "
	xStr = xStr & "         , CASE 分 WHEN 0 THEN 0 "
	xStr = xStr & "                   WHEN 15 THEN 0 "
	xStr = xStr & "                   WHEN 30 THEN " & xChgTime
	xStr = xStr & "                   WHEN 45 THEN " & xChgTime
	xStr = xStr & "                   ELSE 0 END "
	xStr = xStr & "         , CASE 曜日 WHEN 1 THEN 8 "
	xStr = xStr & "                     ELSE 曜日 END"
	
	'データ取得
	Select Case cfMkArraySearchData(xStr, xCnt, xArr, False)
		Case SQL_NG
		'エラー⇒ログ出力・メッセージ表示
			apMeisaiMsgCd = SQL_NG
			Call csOutputLogTxt(err.number, "afDataGet(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error",apstrPGID)
			Exit Function
		Case SQL_SUCCESS
		'--*---*---ＷＫ領域へデータ格納--*---*---
			'レコード取得件数分繰り返す
			For xDataIdx = 0 To xCnt - 1 step 1
				For xTimeIdx = 0 To aplngTimeCnt - 1 step 1
					If Right("0" & Trim(xArr(0,xDataIdx)),2) & Right("0" & Trim(xArr(1,xDataIdx)),2) _
							= Trim(apvalTimeTbl(0,xTimeIdx)) Then
						apvalMakeTbl(CStr(xArr(3, xDataIdx)), xTimeIdx) = xArr(2, xDataIdx)
						Exit For
					End If
				Next
			Next
	End Select

	afDataGet = True

End Function
%>

<%
Sub asMakeMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiHTML() 
'*  機能概要　: 明細HTML作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.6.8 新規作成 by 小川
'*  　　　　  : Rev 15.8.19 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
Dim xIdx        'ﾙｰﾌﾟｶｳﾝﾀ
Dim xRecCnt     '最少人数ﾚｺｰﾄﾞｶｳﾝﾄ
Dim xMaxLength  '最大桁数

	'初期値設定(明細画面表示用)
	xMaxLength = 3

%>
  <form name="frmMeisai" id="idFrmMeisai" action="../<%=apstrPGID%>/default.asp"
		target="_self" method="POST" onsubmit="return false">
<!-- 明細部 -->
	<br>

	<label class="forMessage">店舗名 ： <%= apstrGetTenpoNm %>　　部署名 ： <%= apstrGetBushoNm %></label>

		<table class="tbl_radius tbl_shadow tbl_border">
		    
			<tr>
				<td width="100px" class="cell_header cell_center">時間</td>
				<td width="70px" class="cell_header cell_center">月</td>
				<td width="70px" class="cell_header cell_center">火</td>
				<td width="70px" class="cell_header cell_center">水</td>
				<td width="70px" class="cell_header cell_center">木</td>
				<td width="70px" class="cell_header cell_center">金</td>
				<td width="70px" class="cell_header cell_center">土</td>
				<td width="70px" class="cell_header cell_center">日</td>
			</tr>
			
<%
		For xIdx = 0 to aplngTimeCnt - 1 step 1
%>
			
			<tr>
			    <td class="cell_field cell_center"><%=apvalTimeTbl(1,xIdx)%></td>
			    	<input type="hidden" name="hidHour" value="<%=CStr(Left(apvalMakeTbl(P_CON_COL_TIME, xIdx), 2))%>">
				    <input type="hidden" name="hidMinute" value="<%=CStr(Right(apvalMakeTbl(P_CON_COL_TIME, xIdx), 2))%>">
			    
			    <!-- 月曜日 -->
			    <td class="cell_field cell_right">
					<input type="text" class="txtNum7" name="txtNinzu" id="idTxtNinzu<%=(xIdx + 1)%>" 
						   maxlength="<%=xMaxLength%>" onblur="afFormatNinzu(<%=xIdx * 7%>)" 
					       value="<%=cfRoundFormatNumber(apvalMakeTbl(P_CON_COL_WORKER2, xIdx), 0)%>">
				</td>
			    <!-- 火曜日 -->
			    <td class="cell_field cell_right">
					<input type="text" class="txtNum7" name="txtNinzu" id="idTxtNinzu<%=(xIdx + 1) + aplngTimeCnt%>" 
						   maxlength="<%=xMaxLength%>" onblur="afFormatNinzu(<%=xIdx * 7 + 1%>)" 
					       value="<%=cfRoundFormatNumber(apvalMakeTbl(P_CON_COL_WORKER3, xIdx), 0)%>">
				</td>
				<!-- 水曜日 -->
			    <td class="cell_field cell_right">
					<input type="text" class="txtNum7" name="txtNinzu" id="idTxtNinzu<%=((xIdx + 1) + aplngTimeCnt * 2)%>" 
						   maxlength="<%=xMaxLength%>" onblur="afFormatNinzu(<%=xIdx * 7 + 2%>)"
					       value="<%=cfRoundFormatNumber(apvalMakeTbl(P_CON_COL_WORKER4, xIdx), 0)%>">
			    </td>
			    <!-- 木曜日 -->
			    <td class="cell_field cell_right">
					<input type="text" class="txtNum7" name="txtNinzu" id="idTxtNinzu<%=((xIdx + 1) + aplngTimeCnt * 3)%>" 
						   maxlength="<%=xMaxLength%>" onblur="afFormatNinzu(<%=xIdx * 7 + 3%>)"
						   value="<%=cfRoundFormatNumber(apvalMakeTbl(P_CON_COL_WORKER5, xIdx), 0)%>">
			    </td>
			    <!-- 金曜日 -->
			    <td class="cell_field cell_right">
					<input type="text" class="txtNum7" name="txtNinzu" id="idTxtNinzu<%=((xIdx + 1) + aplngTimeCnt * 4)%>"
						   maxlength="<%=xMaxLength%>" onblur="afFormatNinzu(<%=xIdx * 7 + 4%>)"
						   value="<%=cfRoundFormatNumber(apvalMakeTbl(P_CON_COL_WORKER6, xIdx), 0)%>">
			    </td>
			    <!-- 土曜日 -->
			    <td class="cell_field cell_right">
					<input type="text" class="txtNum7" name="txtNinzu" id="idTxtNinzu<%=((xIdx + 1) + aplngTimeCnt * 5)%>"
						   maxlength="<%=xMaxLength%>" onblur="afFormatNinzu(<%=xIdx * 7 + 5%>)"
						   value="<%=cfRoundFormatNumber(apvalMakeTbl(P_CON_COL_WORKER7, xIdx), 0)%>">
			    </td>
			    <!-- 日曜日 -->
			    <td class="cell_field cell_right">
					<input type="text" class="txtNum7" name="txtNinzu" id="idTxtNinzu<%=((xIdx + 1) + aplngTimeCnt * 6)%>"
						   maxlength="<%=xMaxLength%>" onblur="afFormatNinzu(<%=xIdx * 7 + 6%>)"
						   value="<%=cfRoundFormatNumber(apvalMakeTbl(P_CON_COL_WORKER8, xIdx), 0)%>">
			    </td>
			</tr>
<%		Next
		
		'最少人数のｾﾙｶｳﾝﾄ
		xRecCnt = aplngTimeCnt * 7
%>
		
		</table>
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidRecCnt" value="<%=xRecCnt%>">
		<input type="hidden" name="selTenpoList" value="<%=Request("selTenpoList")%>">
		<input type="hidden" name="selBushoList" value="<%=Request("selBushoList")%>">
		
<%     'セッションチェック用hidden
        Call csSessionCheck_hiddenHtml() %>
  </form>
<%
End Sub 
%>

<%
Function afUpdate()
'************************************************************************
'*  関数名　　: afUpdate()
'*  機能概要　: 明細データの登録処理
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.6.7 新規作成 by 小川
'*  　　　　  : Rev 15.8.19 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
Dim xRecCount		'登録対象のデータ件数(Requestﾊﾟﾗﾒｰﾀ)
Dim xTourokuKensu	'登録件数
Dim xRecIndex		'添え字
Dim xIndex			'添え字
Dim xCnt            '削除件数

On Error Resume Next

	afUpdate = false
	
	'登録するデータの数を設定
	xRecCount = CLng(Request("hidRecCnt"))

	'ﾄﾗﾝｻﾞｸｼｮﾝ
	objConn.BeginTrans

	'--*---*---全件削除処理--*---*---
	xStr = ""
	xStr = xStr & " DELETE FROM E_曜日別時間別最少人員F "
	xStr = xStr & "  WHERE 企業CD = " & aplngKigyoCd
	xStr = xStr & "    AND 店舗CD = " & apstrGetTenpoCd
	xStr = xStr & "    AND 部署CD = " & CLng(RIGHT(apstrReqSelBushoCd,4))
	
	'SQL実行(DELETE)
	objConn.Execute xStr,xCnt
	
	If err<>0 Then
		'ｴﾗｰﾒｯｾｰｼﾞｺｰﾄﾞ設定、ﾛｸﾞ出力
		apMeisaiMsgCd = SQL_NG
		Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error", apstrPGID)
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		Exit Function
	End If


	'--*---*---全件登録処理--*---*---
	'分析時間単位が１時間の時は４件登録
	'３０分の時は２件登録
	If apstrGetAnalyzeTime = "0" Then
		xTourokuKensu = 4
	Else
		xTourokuKensu = 2
	End If
	
	'登録するデータの数を設定
	For xRecIndex = 1 To xRecCount
		For xIndex = 1 To xTourokuKensu step 1
			xStr = "INSERT INTO E_曜日別時間別最少人員F "
			xStr = xStr & " ( 企業CD "
			xStr = xStr & " , 店舗CD "
			xStr = xStr & " , 部署CD "
			xStr = xStr & " , 曜日 "
			xStr = xStr & " , 時間 "
			xStr = xStr & " , 分 "
			xStr = xStr & " , 必要人数 "
			xStr = xStr & " , ﾕｰｻﾞID "
			xStr = xStr & " , 更新日付 "
			xStr = xStr & " ) VALUES ( "
			xStr = xStr & aplngKigyoCd					'企業CD
			xStr = xStr & "," & apstrGetTenpoCd	        '店舗CD
			xStr = xStr & "," & CLng(RIGHT(apstrReqSelBushoCd,4))	'部署CD
			xStr = xStr & "," & (xRecIndex  Mod 7) + 1	'曜日
			If xRecIndex Mod 7 = 0 Then
				xStr = xStr & "," & Request("hidHour")(xRecIndex / 7 )
				xStr = xStr & "," & CLng(Request("hidMinute")(xRecIndex / 7 )) + 15 * (xIndex - 1)
			Else
				xStr = xStr & "," & Request("hidHour")((xRecIndex + (7 - xRecIndex Mod 7)) / 7 )
				xStr = xStr & "," & CLng(Request("hidMinute")((xRecIndex + (7 - xRecIndex Mod 7)) / 7 )) + 15 * (xIndex - 1)
			End If
			xStr = xStr & "," & Request("txtNinzu")(xRecIndex)
			xStr = xStr & ",'" & Session("LogonID") & "'"
			xStr = xStr & ",'" & cfSetDateTime() & "')"
			
			'SQL実行
			objConn.Execute xStr,xCnt
			If err<>0 Then
				'ｴﾗｰﾒｯｾｰｼﾞｺｰﾄﾞ設定、ﾛｸﾞ出力
				apMeisaiMsgCd = SQL_NG
				Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error", apstrPGID)
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				Exit Function
			End If
		Next
	Next

	'ｺﾐｯﾄ
	objConn.CommitTrans
	
	afUpdate = True

End Function
%>


