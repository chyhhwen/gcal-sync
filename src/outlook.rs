//! 傳統版 Outlook 的行事曆讀寫。
//!
//! 規則（見 plan.md「不能違反的」）：
//! - 只動專用資料夾裡、帶 `PROP_ID` 標記的行程。預設行事曆只讀不寫。
//! - 不碰受保護成員（`PropertyAccessor`、`Body`、與會者），
//!   否則防毒狀態不是「良好」時會跳安全提示，排程會卡住。
//! - 副本一律關提醒，不寫與會者。

use windows::core::{w, IUnknown, Interface};
use windows::Win32::Foundation::MK_E_UNAVAILABLE;
use windows::Win32::System::Com::{
    CLSIDFromProgID, CoInitializeEx, IDispatch, COINIT_APARTMENTTHREADED,
};
use windows::Win32::System::Ole::GetActiveObject;

use crate::com::{ComError, Dispatch, Result, Var};

/// Google ID 標記（自訂欄位，`UserProperties`）
pub const PROP_ID: &str = "GcalSyncId";
/// 內容雜湊（自訂欄位）
pub const PROP_HASH: &str = "GcalSyncHash";

const OL_FOLDER_CALENDAR: i32 = 9;
const OL_TEXT: i32 = 1;

pub enum ConnectError {
    /// Outlook 沒開，或程式和 Outlook 的權限層級不同
    NotRunning,
    Com(ComError),
}

impl From<ComError> for ConnectError {
    fn from(e: ComError) -> Self {
        ConnectError::Com(e)
    }
}

pub struct Outlook {
    app: Dispatch,
    ns: Dispatch,
}

impl Outlook {
    /// 連到已開啟的 Outlook。不會自己開 Outlook。
    pub fn connect() -> std::result::Result<Self, ConnectError> {
        unsafe {
            CoInitializeEx(None, COINIT_APARTMENTTHREADED)
                .ok()
                .map_err(|e| ComError::new("CoInitializeEx", &e))?;
        }
        let clsid = unsafe { CLSIDFromProgID(w!("Outlook.Application")) }
            .map_err(|e| ComError::new("CLSIDFromProgID(Outlook.Application)", &e))?;
        let mut unk: Option<IUnknown> = None;
        match unsafe { GetActiveObject(&clsid, None, &mut unk) } {
            Err(e) if e.code() == MK_E_UNAVAILABLE => return Err(ConnectError::NotRunning),
            Err(e) => return Err(ComError::new("GetActiveObject", &e).into()),
            Ok(()) => {}
        }
        let unk = unk.ok_or(ConnectError::NotRunning)?;
        let disp: IDispatch = unk
            .cast()
            .map_err(|e| ComError::new("IUnknown → IDispatch", &e))?;
        let app = Dispatch(disp);
        let ns = app.call_obj("GetNamespace", &[Var::Str("MAPI".into())])?;
        Ok(Self { app, ns })
    }

    pub fn version(&self) -> Result<String> {
        self.app.get_str("Version")
    }

    /// 預設行事曆。IMAP 設定檔裡就是「僅限此電腦」那本。只讀。
    pub fn default_calendar(&self) -> Result<Dispatch> {
        self.ns
            .call_obj("GetDefaultFolder", &[Var::I4(OL_FOLDER_CALENDAR)])
    }

    /// 預設行事曆底下名為 `name` 的子資料夾；`create` 時沒有就建立。
    pub fn calendar_subfolder(&self, name: &str, create: bool) -> Result<Option<Dispatch>> {
        let cal = self.default_calendar()?;
        if let Some(found) = find_subfolder(&cal, name)? {
            return Ok(Some(found));
        }
        if !create {
            return Ok(None);
        }
        let folders = cal.get_obj("Folders")?;
        let added =
            folders.call_obj("Add", &[Var::Str(name.into()), Var::I4(OL_FOLDER_CALENDAR)])?;
        Ok(Some(added))
    }
}

impl Outlook {
    /// 預設行事曆底下的所有子資料夾：(資料夾, 名稱, 描述)。只讀。
    pub fn calendar_subfolders(&self) -> Result<Vec<(Dispatch, String, String)>> {
        let folders = self.default_calendar()?.get_obj("Folders")?;
        let count = folders.get_i32("Count")?;
        let mut out = Vec::with_capacity(count.max(0) as usize);
        for i in 1..=count {
            let f = folders.call_obj("Item", &[Var::I4(i)])?;
            let name = f.get_str("Name")?;
            let desc = f.get_str("Description")?;
            out.push((f, name, desc));
        }
        Ok(out)
    }

    /// 在預設行事曆底下建子資料夾，寫入描述，再重新找一次確認描述有存進去。
    /// 存不進去就回錯，免得下次對不上又建一個新的。
    pub fn add_calendar_subfolder(&self, name: &str, description: &str) -> Result<Dispatch> {
        let folders = self.default_calendar()?.get_obj("Folders")?;
        let added =
            folders.call_obj("Add", &[Var::Str(name.into()), Var::I4(OL_FOLDER_CALENDAR)])?;
        added.put("Description", Var::Str(description.into()))?;
        let again = self
            .calendar_subfolders()?
            .into_iter()
            .find(|(_, n, _)| n == name);
        match again {
            Some((f, _, d)) if d == description => Ok(f),
            _ => Err(ComError {
                context: format!("資料夾「{name}」的描述"),
                hresult: 0,
                message: "寫入後讀不回來，這個 Outlook 資料檔可能存不了資料夾描述".into(),
            }),
        }
    }
}

fn find_subfolder(parent: &Dispatch, name: &str) -> Result<Option<Dispatch>> {
    let folders = parent.get_obj("Folders")?;
    let count = folders.get_i32("Count")?;
    for i in 1..=count {
        let f = folders.call_obj("Item", &[Var::I4(i)])?;
        if f.get_str("Name")? == name {
            return Ok(Some(f));
        }
    }
    Ok(None)
}

/// 要寫進 Outlook 的時間。
#[derive(Debug, Clone, Copy)]
pub enum When {
    /// 一般行程：UTC 的 OLE 日期，寫 `StartUTC`／`EndUTC`
    Timed { start_utc: f64, end_utc: f64 },
    /// 全天行程：本地日期 00:00 的 OLE 日期，結束日不含當天（和 Google 一樣）
    AllDay { start: f64, end: f64 },
}

#[derive(Debug, Clone)]
pub struct NewAppt {
    pub sync_id: String,
    pub hash: String,
    pub subject: String,
    pub location: String,
    pub when: When,
}

/// 從 Outlook 讀回的一筆行程。
#[derive(Debug, Clone)]
pub struct Appt {
    pub sync_id: Option<String>,
    pub hash: Option<String>,
    pub subject: String,
    pub location: String,
    pub all_day: bool,
    pub start: f64,
    pub end: f64,
    pub start_utc: f64,
    pub end_utc: f64,
}

/// 在資料夾新增一筆並存檔。
pub fn create(folder: &Dispatch, appt: &NewAppt) -> Result<Dispatch> {
    let items = folder.get_obj("Items")?;
    let item = items.call_obj("Add", &[])?;
    write_fields(&item, appt)?;
    item.call("Save", &[])?;
    Ok(item)
}

/// 改寫一筆並存檔。
pub fn update(item: &Dispatch, appt: &NewAppt) -> Result<()> {
    write_fields(item, appt)?;
    item.call("Save", &[])?;
    Ok(())
}

pub fn delete(item: &Dispatch) -> Result<()> {
    item.call("Delete", &[]).map(|_| ())
}

fn write_fields(item: &Dispatch, appt: &NewAppt) -> Result<()> {
    item.put("Subject", Var::Str(appt.subject.clone()))?;
    item.put("Location", Var::Str(appt.location.clone()))?;
    match appt.when {
        When::Timed { start_utc, end_utc } => {
            item.put("AllDayEvent", Var::Bool(false))?;
            item.put("StartUTC", Var::Date(start_utc))?;
            item.put("EndUTC", Var::Date(end_utc))?;
        }
        When::AllDay { start, end } => {
            // 先設全天再設日期，否則 Outlook 會把時間對齊到午夜而動到日期
            item.put("AllDayEvent", Var::Bool(true))?;
            item.put("Start", Var::Date(start))?;
            item.put("End", Var::Date(end))?;
        }
    }
    item.put("ReminderSet", Var::Bool(false))?;
    set_user_prop(item, PROP_ID, &appt.sync_id)?;
    set_user_prop(item, PROP_HASH, &appt.hash)?;
    Ok(())
}

fn set_user_prop(item: &Dispatch, name: &str, value: &str) -> Result<()> {
    let props = item.get_obj("UserProperties")?;
    let prop = match props.call("Find", &[Var::Str(name.into())])? {
        Var::Obj(Some(p)) => p,
        _ => props.call_obj(
            "Add",
            &[Var::Str(name.into()), Var::I4(OL_TEXT), Var::Bool(true)],
        )?,
    };
    prop.put("Value", Var::Str(value.into()))
}

fn get_user_prop(item: &Dispatch, name: &str) -> Result<Option<String>> {
    let props = item.get_obj("UserProperties")?;
    match props.call("Find", &[Var::Str(name.into())])? {
        Var::Obj(Some(p)) => match p.get("Value")? {
            Var::Str(s) => Ok(Some(s)),
            Var::Empty => Ok(None),
            other => Ok(Some(format!("{other:?}"))),
        },
        _ => Ok(None),
    }
}

pub fn read(item: &Dispatch) -> Result<Appt> {
    Ok(Appt {
        sync_id: get_user_prop(item, PROP_ID)?,
        hash: get_user_prop(item, PROP_HASH)?,
        subject: item.get_str("Subject")?,
        location: item.get_str("Location")?,
        all_day: item.get_bool("AllDayEvent")?,
        start: item.get_date("Start")?,
        end: item.get_date("End")?,
        start_utc: item.get_date("StartUTC")?,
        end_utc: item.get_date("EndUTC")?,
    })
}

/// 逐筆走過資料夾（GetFirst／GetNext），每筆讀出欄位交給 `f`。
pub fn scan(folder: &Dispatch, mut f: impl FnMut(&Dispatch, Appt)) -> Result<usize> {
    let items = folder.get_obj("Items")?;
    let mut n = 0;
    let mut cur = items.call("GetFirst", &[])?;
    while let Var::Obj(Some(item)) = cur {
        let appt = read(&item)?;
        f(&item, appt);
        n += 1;
        cur = items.call("GetNext", &[])?;
    }
    Ok(n)
}

/// 找標記等於 `sync_id` 的那一筆。
pub fn find(folder: &Dispatch, sync_id: &str) -> Result<Option<(Dispatch, Appt)>> {
    let mut hit = None;
    scan(folder, |item, appt| {
        if hit.is_none() && appt.sync_id.as_deref() == Some(sync_id) {
            hit = Some((item.clone(), appt));
        }
    })?;
    Ok(hit)
}
