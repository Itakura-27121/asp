<!-- const.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<%
'************************************************************************
'*	ファイル名  : const.asp
'*  機能概要    : 共通定数の設定
'*  備考        :
'*  更新履歴    : Rev 11.12.13 新規作成 by 神田
'*              : Rev 12.6.13  FL管理表からの遷移を追加 by 神田
'*              : Rev 12.9.14  新勤怠4次フェーズ対応 by 神田
'*              : Rev 14.07.25 勤怠シフト改修一次 by 樋野
'*              : Rev 14.9.22  勤怠シフト改修三次 by 内田
'*              : Rev 15.1.16  勤怠シフト改修５次 by 内田
'*              : Rev 15.8.24  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 21.8.4   No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'*              : Rev 21.10.14 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'*              : Rev 24.11.14 V2A9-1157 勤怠シフトアプリの申請機能強化_フェーズ１（s-1176） by 吉村
'************************************************************************
%>

<%
'●●定数●●
Const P_CON_TITLE = "シフト入力"

'* 検索部 *
Const P_CON_SHUKKIN  = 1	'出勤時間まるめ(1分)
Const P_CON_REST     = 1	'休憩時間まるめ(1分)
Const P_CON_KIRIAGE  = 0	'Fromは切上げ
Const P_CON_KIRISUTE = 1	'Toは切捨て

'* 明細部 *
'取得データ列インデックス
Const P_CON_IDX_SYAINCD   = 0	'社員CD
Const P_CON_IDX_SYAINNM   = 1	'氏名
Const P_CON_IDX_SYAINKBN  = 2	'社員区分
Const P_CON_IDX_KINMUKBN  = 3	'勤務区分
Const P_CON_IDX_ROUDOTIME = 4	'労働時間
Const P_CON_IDX_STARTTIME = 5	'開始時間(従業員マスタ)
Const P_CON_IDX_ENDTIME   = 6	'終了時間(従業員マスタ)
Const P_CON_IDX_TENPO     = 7	'店舗(従業員マスタ)
Const P_CON_IDX_BUSYO     = 8	'部署(従業員マスタ)
Const P_CON_IDX_TENPO_NM  = 9	'店舗名称()
Const P_CON_IDX_BUSYO_NM  = 10	'部署名称()
Const P_CON_IDX_BIRTHDAY  = 11	'年齢['' or '18歳未満']
Const P_CON_IDX_KANRI_1   = 12	'管理区分名称1
Const P_CON_IDX_KANRI_2   = 13	'管理区分名称2
Const P_CON_IDX_KANRI_3   = 14	'管理区分名称3
Const P_CON_IDX_RANK      = 15	'ﾗﾝｸ[A or B or C]
Const P_CON_IDX_HYOUKA    = 16	'評価
Const P_CON_IDX_SHINSEI   = 17	'申請['' or '申請' or '休暇申請']
Const P_CON_IDX_SHINSEIFLG= 18	'申請ﾌﾗｸﾞ[0:ﾘﾝｸ無 1:ﾘﾝｸ有]
Const P_CON_IDX_KINMUNAME = 19	'勤務区分名称
Const P_CON_IDX_DATE      = 20	'日付

Const P_CON_IDX_KINMU_SHIFT_PT = 21 '出勤ｼﾌﾄﾊﾟﾀｰﾝCD
Const P_CON_IDX_COPY      = 22  '複写
Const P_CON_IDX_PATTERN   = 23  'パターン
Const P_CON_IDX_SENTAKU   = 24  '選択
Const P_CON_IDX_SHINSEITYPE = 25  '申請種別
Const P_CON_IDX_SHINSEIKBN = 26   '申請区分
Const P_CON_IDX_TAISHOKUFLG = 27  '退職者ﾌﾗｸﾞ
Const P_CON_IDX_FUKUSHAFLG = 28   '複写ﾌﾗｸﾞ(0:複写元 1:複写先)
Const P_CON_IDX_SHINSEI_KINMU = 29  '申請_勤務区分(-1:申請以外 -1以外:申請データ)
Const P_CON_IDX_SHINSEI_OUEN_KBN = 30	'申請データ応援区分
Const P_CON_IDX_OUEN_NG          = 31	'応援不可ﾌﾗｸﾞ(0:応援可 1:応援不可)
Const P_CON_IDX_TENPO_COPY_TO    = 32	'複写先店舗(従業員マスタ)
Const P_CON_IDX_BUSYO_COPY_TO    = 33	'複写先部署(従業員マスタ)

Const P_CON_IDX_ADD_FLG   = 34	'社員追加順
Const P_CON_IDX_OWNER_FLG = 35	'FCｵｰﾅｰﾌﾗｸﾞ(0:従業員入替可能 1:従業員入替不可)
Const P_CON_IDX_LEFTTIME  = 36	'ﾀｲﾑﾃｰﾌﾞﾙ最左列
Const P_CON_IDX_HYOJISYAINCD  = 132	'表示用社員CD
Const P_CON_IDX_LASTCOL       = 132 '最終行


'ワークデータ用インデックス
Const P_CON_WK_KIGYO_CD    = 0	'企業CD
Const P_CON_WK_SHAIN_CD    = 1	'社員CD
Const P_CON_WK_TENPO_CD    = 2	'店舗CD
Const P_CON_WK_BUSHO_CD    = 3	'部署CD
Const P_CON_WK_TENPO_NM    = 4	'店舗名称
Const P_CON_WK_BUSHO_NM    = 5	'部署名称
Const P_CON_WK_BIRTH       = 6	'18歳以上(成年) or 18歳未満(年少者) or ''
Const P_CON_WK_KANRI_1     = 7	'管理区分1
Const P_CON_WK_KANRI_2     = 8	'管理区分2
Const P_CON_WK_KANRI_3     = 9	'管理区分3
Const P_CON_WK_RANK        = 10	'ﾗﾝｸ
Const P_CON_WK_HYOUKA      = 11	'評価
Const P_CON_WK_SHINSEI     = 12	'申請
Const P_CON_WK_SHINSEI_FLG = 13	'申請ﾌﾗｸﾞ[0:ﾗﾍﾞﾙ 1:ﾘﾝｸ]
Const P_CON_WK_KINMUNAME   = 14	'勤務区分名称
Const P_CON_WK_ADD_FLG     = 15	'社員追加順
Const P_CON_WK_KINMUKUBUN  = 16	'勤務区分
Const P_CON_WK_OWNER_FLG   = 17	'FCｵｰﾅｰﾌﾗｸﾞ(0:従業員入替可能 1:従業員入替不可)
Const P_CON_WK_PATTERN_NM  = 18	'ﾊﾟﾀｰﾝ略称
Const P_CON_WK_PATTERN_CD  = 19	'ﾊﾟﾀｰﾝCD
Const P_CON_WK_SHINSEI_TYPE = 20	'申請種別
Const P_CON_WK_SHINSEI_KBN = 21	    '申請区分
Const P_CON_WK_TAISHOKU_FLG = 22	'退職者ﾌﾗｸﾞ
Const P_CON_WK_FUKUSHA_FLG = 23	    '複写ﾌﾗｸﾞ(0:複写元 1:複写先)
Const P_CON_WK_SHINSEI_KINMU = 24	'申請_勤務区分(-1:申請以外 -1以外:申請データ)
Const P_CON_WK_SHINSEI_TENPO_CD = 25	'E_申請F_店舗CD
Const P_CON_WK_SHINSEI_BUSHO_CD = 26	'E_申請F_部署CD
Const P_CON_WK_HYOUJIYOSHAIN_CD = 27	'表示用社員CD  

'シフトデータ用INDEX
Const P_CON_S_SYAIN_CD          = 0	'社員CD
Const P_CON_S_SYAIN_NM          = 1	'氏名
Const P_CON_S_SYAIN_KBN         = 2	'社員区分
Const P_CON_S_KINMU_KBN         = 3	'勤務区分
Const P_CON_S_ROUDOTIME         = 4	'労働時間
Const P_CON_S_STARTTIME         = 5	'開始時間
Const P_CON_S_ENDTIME           = 6	'終了時間
Const P_CON_S_TENPO_CD          = 7	'店舗CD
Const P_CON_S_BUSYO_CD          = 8	'部署CD
Const P_CON_S_REST_S1           = 9	'休憩1開始
Const P_CON_S_REST_E1           = 10	'休憩1終了
Const P_CON_S_JH_KINMU_KBN      = 11	'自配置勤務区分
Const P_CON_S_JS_KINMU_KBN      = 12	'自申請勤務区分
Const P_CON_S_M_NEW_TENPO_DATE  = 13	'社員M新店舗開始日
Const P_CON_S_M_NEW_TENPO_CD    = 14	'社員M新店舗CD
Const P_CON_S_M_TENPO_CD        = 15	'社員M店舗CD
Const P_CON_S_M_SYAIN_KBN       = 16	'社員M社員区分
Const P_CON_S_M_NEW_BUSYO_CD    = 17	'社員M新部署CD
Const P_CON_S_M_BUSYO_CD        = 18	'社員M部署CD
Const P_CON_S_SYAIN_ADD         = 19	'社員追加順
Const P_CON_S_SYAIN_DATE        = 20	'年月日
Const P_CON_S_REST_S2           = 21	'休憩2開始
Const P_CON_S_REST_E2           = 22	'休憩2終了
Const P_CON_S_REST_S3           = 23	'休憩3開始
Const P_CON_S_REST_E3           = 24	'休憩3終了
Const P_CON_S_PATTERN_CD        = 25	'出勤ｼﾌﾄﾊﾟﾀｰﾝCD
Const P_CON_S_SHINSEI_OUEN_KBN  = 26	'申請応援区分(0:自店舗申請or申請なし 1:応援申請)
Const P_CON_S_HYOJISYAIN_CD     = 27	'表示用社員CD
Const P_CON_S_ROUDOTIME_COPY    = 28	'労働時間_複写
Const P_CON_S_KINMU_KBN_COPY    = 29	'勤務区分_複写
Const P_CON_S_TENPO_CD_COPY     = 30	'複写元店舗CD
Const P_CON_S_BUSYO_CD_COPY     = 31	'複写元部署CD
Const P_CON_S_OUEN_NG           = 32	'応援不可ﾌﾗｸﾞ(0:応援可 1:応援不可)

'シフトカラー
Const P_CON_COLOR_SHIFT       = "red"
Const P_CON_COLOR_SHIFT_TENPO = "blue"
Const P_CON_COLOR_SHIFT_OUEN  = "orange"
Const P_CON_COLOR_YOTEI       = "CornflowerBlue"
Const P_CON_COLOR_YOTEI_TENPO = "pink"
Const P_CON_COLOR_YOTEI_OUEN  = "Gold"
Const P_CON_COLOR_NULL        = "white"
Const P_CON_COLOR_KINMU       = "saddlebrown"

'シフトフラグ
Const P_CON_FLG_JIBUSHO = "1"		'自部署
Const P_CON_FLG_JITENPO = "2"		'自店舗応援(労働時間に含む)
Const P_CON_FLG_OUEN    = "3"		'応援行(労働時間に含まない)
Const P_CON_FLG_KINMU   = "4"		'勤務設定

Dim P_CON_FIELD_HEIGHT
Dim P_CON_TIMETABLE_WIDTH

'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000

'* レイヤー部 *
Const P_CON_TIME_START = 0	'開始時間
Const P_CON_TIME_END   = 1	'終了時間
Const P_CON_TIME_OUEN  = 2	'応援ﾌﾗｸﾞ
Const P_CON_TIME_MAX   = 2


'明細項目幅(width)
Const P_CON_WIDTH_JYUGYOINKBN = 65	'従業員区分
Const P_CON_WIDTH_JUGYOINCD   = 90	'従業員CD
Const P_CON_WIDTH_SEINENGAPPI = 75 	'生年月日
Const P_CON_WIDTH_KANRIKBN    = 95 	'管理区分
Const P_CON_WIDTH_RANK        = 55 	'ﾗﾝｸ
Const P_CON_WIDTH_HYOUKA      = 60 	'評価
Const P_CON_WIDTH_SHINSEI     = 65 	'申請
Const P_CON_WIDTH_KINMUKBN    = 100	'勤務区分
Const P_CON_WIDTH_PATTERN     = 70 	'パターン
Const P_CON_WIDTH_NENGAPPI    = 85 	'年月日
Const P_CON_WIDTH_SHIMEI      = 150 '氏名
Const P_CON_WIDTH_NYUURYOKU   = 85 	'入力

'明細項目表示・非表示制御用インデックス(クッキー保存等で使用）
Const P_CON_DISP_IDX_JYUGYOINKBN = 0	'従業員区分
Const P_CON_DISP_IDX_JUGYOINCD   = 1	'従業員CD
Const P_CON_DISP_IDX_SEINENGAPPI = 2 	'生年月日
Const P_CON_DISP_IDX_KANRIKBN    = 3 	'管理区分
Const P_CON_DISP_IDX_RANK        = 4 	'ﾗﾝｸ
Const P_CON_DISP_IDX_HYOUKA      = 5 	'評価
Const P_CON_DISP_IDX_SHINSEI     = 6 	'申請
Const P_CON_DISP_IDX_KINMUKBN    = 7 	'勤務区分
Const P_CON_DISP_IDX_PATTERN     = 8 	'パターン

'明細項目表示・非表示数
Const P_CON_MEISAI_DISP_CONTROL_ITEM_COUNT  = 9
Const P_CON_TIMECELL_COUNT = 95         'シフト時間セル最大インデックス
Const P_CON_DAY_HOURS = 23              '24時間
Const P_CON_QUARTER_HOURS = 3           '1/4時間

'M_勤怠基本・時間表示方法
Const P_CON_TIMEDISP_10 = 1             '10進表示

'M_勤怠基本・部署管理単位
Const P_CON_BUSHO_MANAGE_FLAG_KIGYO = 0	'企業単位で管理
Const P_CON_BUSHO_MANAGE_FLAG_TENPO = 1	'店舗単位で管理


'●●変数●●
Dim aplngErrorCd		'エラーCD
Dim apblnBackFlag_tar94	'FL管理表(tar94*)画面遷移ﾌﾗｸﾞ[True:FL管理表から画面遷移 / False:ﾒﾆｭｰから起動]
'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = false
'apblnConst_DebugMode = True
agblnDebugMode = False
'agblnDebugMode = True
agstrLogName = SESSION("PROCID")

'  デバッグ情報コレクション
Dim apDebugInformation

Dim apRequestDataMap            'パラメータリスト取得用'
Dim apPageMoveUtil              '画面遷移用'
Dim apintPageMove               '画面遷移モード'

Dim aplngNaibuSyainCd		      'M_社員.表示用社員CDからM_社員.社員CDに変換した値
Dim aplngNaibuChangeSakiSyainCd   'M_社員.表示用社員CDからM_社員.社員CDに変換した値(従業員入替用)

Dim apblnUseAppApply            'アプリ申請機能の利用企業の場合にTrue
%>



<%
Sub asMakeHtml_WaitSecond()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_WaitSecond()
'*  機能概要　: Wait画像の作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'************************************************************************
%>
<%'Wait画像%>
<div id="Ajax_divWait_Second" style="position:absolute; top: 50%; left: 45%; display:none;">
	<table>
	<tr>
		<td>
			<table class="tbl_radius tbl_border" align="center">
			<tr>
				<td style="padding:10px; background: white;">
					<img src="<%=G_CON_IMG_ICON_AJAX_WAIT%>" style="width:30px;height:30px;" WIDTH="32" HEIGHT="32">
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
</div>
<%
End Sub
%>

<%
Sub asSetTimeData(ByVal vTimeArray() , ByVal vShiftStartTime , ByRef vTimeData())
'************************************************************************
'*  関数名　　: Sub asSetTimeData() 
'*  機能概要　: シフト時間開始・終了を取得
'*  引数　　　: vTimeArray      : 選択時間配列
'*  　　　　　: vShiftStartTime : シフト開始時間
'*  　　　　　: vTimeData       : 算出した時間配列
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xRow
Dim xStartVal
Dim xStime
Dim xEtime

	'初期値
	xStartVal = ""
	xStime = ""
	xEtime = ""
	For xIdx = 0 To Ubound(vTimeArray)
		'開始時間をｾｯﾄ
		If CStr(vTimeArray(xIdx)) <> "" And xStartVal = "" Then
			xStime    = cfGetTime(xIdx,vShiftStartTime,0)
			xStartVal = CStr(vTimeArray(xIdx))
		End If

		'終了時間をｾｯﾄ
		If CStr(vTimeArray(xIdx)) <> CStr(xStartVal) _
		  Or xIdx = P_CON_TIMECELL_COUNT Then
			
			If xIdx = P_CON_TIMECELL_COUNT Then
				xEtime = cfGetTime(0,vShiftStartTime,0)
			Else
				xEtime = cfGetTime(xIdx,vShiftStartTime,0)
			End If
		End If

		'開始・終了時間を配列にｾｯﾄ
		If xStime <> "" And xEtime <> "" Then
			xRow = cfArrayCount(vTimeData,2)
			ReDim Preserve vTimeData(P_CON_TIME_MAX,xRow)
			vTimeData(P_CON_TIME_START,xRow) = xStime		'出勤時間
			vTimeData(P_CON_TIME_END,xRow)   = xEtime		'退勤時間
			vTimeData(P_CON_TIME_OUEN,xRow)  = xStartVal	'応援ﾌﾗｸﾞ

			'時間ﾘｾｯﾄ
			xStartVal = ""
			xStime = ""
			xEtime = ""
		End If
		
		'開始時間をｾｯﾄ(自ﾃﾞｰﾀと応援ﾃﾞｰﾀの開始終了が重なっている場合)
		If CStr(vTimeArray(xIdx)) <> "" And xStartVal = "" Then
			xStime    = cfGetTime(xIdx,vShiftStartTime,0)
			xStartVal = CStr(vTimeArray(xIdx))
		End If
	Next

End Sub
%>

<%
Function afSearchShiftDataExist(vKigyoCd, vTenpoCd, vBushoCd, vShainCd, vDate, vKbn)
'************************************************************************
'*  関数名　　: Function afSearchShiftDataExist()
'*  機能概要　: シフトデータ(E_人員配置F)存在チェック
'*  引数　　　: vKigyoCd : 企業CD
'*  　　　　　: vTenpoCd : 店舗CD
'*  　　　　　: vBushoCd : 部署CD
'*  　　　　　: vShainCd : 社員CD
'*  　　　　　: vDate    : 年月日
'*  　　　　　: vKbn     : 処理判定区分
'*  戻り値　　: SQL_NG : DBｴﾗｰ / SQL_DATA_NONE : ﾃﾞｰﾀ無し / SQL_SUCCESS : ﾃﾞｰﾀ有り
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'************************************************************************
Dim xSql
Dim xCount
Dim xData()
Dim xResult

	xSql = ""
	xSql = xSql & " SELECT TOP(1)* "
	xSql = xSql & "   FROM E_人員配置F "
	If vKbn = P_CON_ADD_MOTO Then
	    '複写元の場合、応援データは対象外
	    xSql = xSql & " INNER JOIN M_社員 "
	    xSql = xSql & "    ON E_人員配置F.企業CD = M_社員.企業CD "
	    xSql = xSql & "   AND E_人員配置F.社員CD = M_社員.社員CD "
	    If vBushoCd <> "NOSELECT" Then
	        xSql = xSql & "   AND E_人員配置F.部署CD = " & vBushoCd
	    Else
	        xSql = xSql & "   AND E_人員配置F.部署CD = CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END "
	    End If
	    xSql = xSql & " WHERE E_人員配置F.企業CD = " & vKigyoCd
	    xSql = xSql & "   AND E_人員配置F.社員CD = " & vShainCd
	    xSql = xSql & "   AND E_人員配置F.店舗CD = " & vTenpoCd
	    xSql = xSql & "   AND E_人員配置F.年月日 = '" & vDate & "'"
	    xSql = xSql & "   AND E_人員配置F.勤務区分 <> 2 "
	Else
	    xSql = xSql & "  WHERE E_人員配置F.企業CD = " & vKigyoCd
	    xSql = xSql & "    AND E_人員配置F.社員CD = " & vShainCd
	    xSql = xSql & "    AND E_人員配置F.年月日 = '" & vDate & "'"
	    xSql = xSql & "    AND E_人員配置F.勤務区分 <> 2 "
    End If
	xResult = cfMkArraySearchData(xSql, xCount, xData, False)
	Select Case xResult
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "afSearchShiftDataExist(const.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
	End Select

	afSearchShiftDataExist = xResult

End Function
%>

<%
Function afGetOtherData(ByVal vKigyoCd, ByVal vShainCd, ByVal vDate, ByVal vTenpo, ByVal vBusho, ByRef rKinmuKubun)
'************************************************************************
'*  関数名　　: Function afGetOtherData()
'*  機能概要　: 他店・他部署データの存在チェック
'*  引数　　　: vKigyoCd : 企業CD
'*  　　　　　: vShainCd : 社員CD
'*  　　　　　: vDate    : 年月日
'*  　　　　　: vTenpo   : 店舗CD
'*  　　　　　: vBusho   : 部署CD
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.9.14 新規作成 by 神田
'************************************************************************
Dim xSql

	afGetOtherData = False

	xSql = ""
	xSql = xSql & " SELECT CASE WHEN 種別 = 0 "
	xSql = xSql & "             THEN 'I' + CONVERT(VARCHAR,区分) "	'出勤(IN)
	xSql = xSql & "             ELSE 'O' + CONVERT(VARCHAR,区分) "	'休暇(OUT)
	xSql = xSql & "         END AS 勤務区分 "
	xSql = xSql & "   FROM E_人員配置F "
	xSql = xSql & "   LEFT JOIN M_社員 "
	xSql = xSql & "     ON E_人員配置F.企業CD = M_社員.企業CD "
	xSql = xSql & "    AND E_人員配置F.社員CD = M_社員.社員CD "
	xSql = xSql & "   LEFT JOIN VM_勤怠基本勤務区分設定 "
	xSql = xSql & "     ON VM_勤怠基本勤務区分設定.企業CD = E_人員配置F.企業CD "
	xSql = xSql & "    AND VM_勤怠基本勤務区分設定.店舗CD = CASE WHEN M_社員.新店舗開始日 <= '" & CStr(vDate) & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END "
	xSql = xSql & "    AND VM_勤怠基本勤務区分設定.区分 = E_人員配置F.勤務区分 "
	xSql = xSql & "  WHERE E_人員配置F.企業CD = " & CLng(vKigyoCd)
	xSql = xSql & "    AND E_人員配置F.社員CD = " & CLng(vShainCd)
	xSql = xSql & "    AND E_人員配置F.年月日 = '" & CStr(vDate) & "' "
	xSql = xSql & "    AND E_人員配置F.勤務区分 <> 2 "	'←公休以外
	xSql = xSql & "    AND NOT ( "
	xSql = xSql & "              E_人員配置F.店舗CD = " & vTenpo
	If CStr(vBusho) <> "0" Then
		xSql = xSql & " AND E_人員配置F.部署CD = " & vBusho
	Else
		xSql = xSql & " AND E_人員配置F.部署CD = CASE WHEN M_社員.新店舗開始日 <= '" & CStr(vDate) & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END "
	End If
	xSql = xSql & "            ) "
	xSql = xSql & "  ORDER BY 区分 "
	'検索データの取得
	Select Case cfGetSearchData(xSql, rKinmuKubun, False)
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "afGetOtherData(const.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			aplngErrorCd = 99
			Exit Function
		Case SQL_DATA_NONE
		'データ無し
			rKinmuKubun = ""
	End Select

	afGetOtherData = True

End Function
%>