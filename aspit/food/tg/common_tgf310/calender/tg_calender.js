/* このファイルの修正時はtg_calender_js.aspを更新すること！！ */
var G_CON_TG_TANAOROSHI_COUNT = 0;
var G_CON_TG_URIAGE_JISSEKI_KINGAKU = 1;
//機能概要 カレンダーAjaxURL取得関数
function cfGetTgCalendarUrl(vType) {
	var xstrAjaxUrl;
	switch(vType) {
	case G_CON_TG_TANAOROSHI_COUNT:
		xstrAjaxUrl = "../../../food/tg/common/calender/tg_calender_tanaoroshiCount_ajax.asp";
		break;
	case G_CON_TG_URIAGE_JISSEKI_KINGAKU:
		xstrAjaxUrl = "../../../food/tg/common/calender/tg_calender_uriageJissekiKingaku_ajax.asp";
		break;
	default:
		xstrAjaxUrl = "";
		break;
	}
	return xstrAjaxUrl;
}
//機能概要 カレンダーオブジェクト取得関数
function cfGetTgCalenderObj(vType) {
	var _TgCalenderObj = {
		 "intType"			: vType
		,"strCalenderId"	: "tgCalendar"
		,"intTop"			: 10
		,"intLeft"			: 10
		,"blnIsSecond"		: false
		,"intFcMode"		: 0
		,"intTenpoKbn"		: 9
		,"strKitenDay"		: ""
		,"strKigyoId"		: ""
		,"strTenpoId"		: ""
		,"strNameFrom"		: "対象期間From"
		,"strIdFromY"		: "idFromY"
		,"strIdFromM"		: "idFromM"
		,"strIdFromD"		: "idFromD"
		,"intMinYearFrom"	: 1900
		,"intMaxYearFrom"	: 2999
		,"callbackFrom"		: function() {}
		,"strNameTo"		: "対象期間To"
		,"strIdToY"			: "idToY"
		,"strIdToM"			: "idToM"
		,"strIdToD"			: "idToD"
		,"intMinYearTo"		: 1900
		,"intMaxYearTo"		: 2999
		,"callbackTo"		: function() {}
		,"status"			: ""
		,"sendData"			: {}
	};
	_TgCalenderObj.createSendData = function() {
		var xstrKigyo = "0";
		var xstrTenpo = "0";
		if (this.strKigyoId != "") {
			xstrKigyo = $("#" + this.strKigyoId).val();
		}
		if (this.strTenpoId != "") {
			var $strTenpo = $("#" + this.strTenpoId);
			if ($strTenpo.prop("multiple")) {
				xstrTenpo = $strTenpo.val().join();
			} else {
				xstrTenpo = $strTenpo.val();
			}
		}
		this.sendData = {
			  strSecond		: (this.blnIsSecond ? "Second" : "")
			, intFcMode		: this.intFcMode
			, intTenpoKbn	: this.intTenpoKbn
			, strKitenDay	: this.strKitenDay
			, strKigyo		: xstrKigyo
			, strTenpo		: xstrTenpo
		};
		return this.sendData;
	}
	_TgCalenderObj.showFrom = function() {
		this.status = "showFrom";
		this.createSendData();
		this.sendData.strNengetsu = $("#" + this.strIdFromY).val() + "/" + $("#" + this.strIdFromM).val();
		this.sendData.intMinYear = this.intMinYearFrom;
		this.sendData.intMaxYear = this.intMaxYearFrom;
		this.showTgCalenderAjax();
	};
	_TgCalenderObj.showTo = function() {
		this.status = "showTo";
		this.createSendData();
		this.sendData.strNengetsu = $("#" + this.strIdToY).val() + "/" + $("#" + this.strIdToM).val();
		this.sendData.intMinYear = this.intMinYearTo;
		this.sendData.intMaxYear = this.intMaxYearTo;
		this.showTgCalenderAjax();
	};
	_TgCalenderObj.show = function() {
		this.status = "showFrom";
		this.createSendData();
		this.sendData.strNengetsu = $("#" + this.strIdFromY).val() + "/" + $("#" + this.strIdFromM).val();
		this.sendData.intMinYear = this.intMinYearFrom;
		this.sendData.intMaxYear = this.intMaxYearFrom;
		this.showTgCalenderAjax();
	};
	_TgCalenderObj.showPrev = function() {
		var xDate = cfDateAdd('m', -1, _TgCalenderObj.sendData.strNengetsu + "/01");
		_TgCalenderObj.sendData.strNengetsu = xDate.substring(0, 7)
		_TgCalenderObj.showTgCalenderAjax();
	};
	_TgCalenderObj.showNext = function() {
		var xDate = cfDateAdd('m', 1, _TgCalenderObj.sendData.strNengetsu + "/01");
		_TgCalenderObj.sendData.strNengetsu = xDate.substring(0, 7)
		_TgCalenderObj.showTgCalenderAjax();
	};
	_TgCalenderObj.setDate = function(vTdObj) {
		var xstrDate = $(vTdObj).find(".hidDay").val();
		switch(this.status) {
		case "showFrom":
		case "show":
			$("#" + this.strIdFromY).val(xstrDate.substring(0, 4));
			$("#" + this.strIdFromM).val(xstrDate.substring(5, 7));
			$("#" + this.strIdFromD).val(xstrDate.substring(8, 10));
			this.callbackFrom();
			if (this.blnIsSecond) {
				cfClosePopupSecond();
			} else {
				cfClosePopup();
			}
			if (this.status == "show") {
				this.showTo();
			}
			return;
		case "showTo":
			$("#" + this.strIdToY).val(xstrDate.substring(0, 4));
			$("#" + this.strIdToM).val(xstrDate.substring(5, 7));
			$("#" + this.strIdToD).val(xstrDate.substring(8, 10));
			this.callbackTo();
			if (this.blnIsSecond) {
				cfClosePopupSecond();
			} else {
				cfClosePopup();
			}
			return;
		}
	};
	_TgCalenderObj.showTgCalenderAjax = function(vText, vIsFrom, vIsFirst) {
		var xId = "divCalendar_" + this.strCalenderId + "_" + (this.blnIsSecond ? 2 : 1);
		var $divCalendar = $("#" + xId);
		var xIsFirst = true;
		if ($divCalendar.length === 1) {
			xIsFirst = false;
		} else if ($divCalendar.length > 1) {
			$divCalendar.remove();
		}
		var xOptions = {
			  url		: cfGetTgCalendarUrl(this.intType)
			, cache		: false
			, data		: this.sendData
			, timeout	: 10000
			, type		: "POST"
		};
		if ($.fn.jquery === "1.5.1") {
			$.ajax(xOptions)
			.success(function(text) {_TgCalenderObj.showTgCalender_Do(text, xIsFirst);})
			.error(function(text) {_TgCalenderObj.showTgCalender_Fail(text, xIsFirst);})
		} else {
			$.ajax(xOptions)
			.done(function(text) {_TgCalenderObj.showTgCalender_Do(text, xIsFirst);})
			.fail(function(text) {_TgCalenderObj.showTgCalender_Fail(text, xIsFirst);})
		}
	}
	
	_TgCalenderObj.showTgCalender_Fail = function(vText, vIsFirst) {
		if (window.console) {
			window.console.log(vText);
		}
		this.showTgCalender_Do("処理がタイムアウトになりました。<br>時間をおいて再度実行してください。", vIsFirst);
	};
	_TgCalenderObj.showTgCalender_Do = function(vText, vIsFirst) {
		if (vText === "") {
			return;
		}
		var xCalName;
		switch(this.status) {
		case "showFrom":
		case "show":
			xCalName = this.strNameFrom;
			break;
		case "showTo":
			xCalName = this.strNameTo;
			break;
		}
		var xId = "divCalendar_" + this.strCalenderId + "_" + (this.blnIsSecond ? 2 : 1);
		var $div = $("#" + xId);
		if (vIsFirst) {
			var xDiv = "";
			xDiv = xDiv + "<div id='" + xId + "' class='PopupWrapper" + (this.blnIsSecond ? "Second" : "") + " divLayerBase' style='width:350px'>";
			xDiv = xDiv + vText;
			xDiv = xDiv + "</div>";
			$("#idPopupBackgroundWrapper").after(xDiv);
		} else {
			$div.html(vText);
		}
		$("#" + xId +" span.calName").text(xCalName);
		$("#" + xId +" td.cell_PrevMonth").click(_TgCalenderObj.showPrev);
		$("#" + xId +" td.cell_NextMonth").click(_TgCalenderObj.showNext);
		$("#" + xId +" td.cell_setDate").click(function(){_TgCalenderObj.setDate(this)});
		if (this.blnIsSecond) {
			cfOpenPopupSecond(xId, this.intTop, this.intLeft);
		} else {
			cfOpenPopup(xId, this.intTop, this.intLeft);
		}
	};
	return _TgCalenderObj;
}

