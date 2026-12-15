//! IDispatch 的薄包裝：用名稱呼叫 Outlook 物件模型的屬性和方法。
//!
//! Outlook 的物件模型是 late binding（VBA 那種 `item.Subject`），
//! Rust 沒有現成包裝，這裡只做本專案用得到的型別。

use std::fmt;
use std::mem::ManuallyDrop;

use windows::core::{BSTR, GUID, HSTRING, PCWSTR};
use windows::Win32::Foundation::{DISP_E_EXCEPTION, VARIANT_FALSE, VARIANT_TRUE};
use windows::Win32::System::Com::{
    IDispatch, DISPATCH_FLAGS, DISPATCH_METHOD, DISPATCH_PROPERTYGET, DISPATCH_PROPERTYPUT,
    DISPPARAMS, EXCEPINFO,
};
use windows::Win32::System::Ole::DISPID_PROPERTYPUT;
use windows::Win32::System::Variant::{
    VariantClear, VARIANT, VT_BOOL, VT_BSTR, VT_DATE, VT_DISPATCH, VT_EMPTY, VT_I2, VT_I4, VT_INT,
    VT_NULL, VT_R4, VT_R8, VT_UI1, VT_UI4,
};

const LOCALE_USER_DEFAULT: u32 = 0x0400;

/// 呼叫失敗：哪個屬性或方法、HRESULT、Outlook 給的說明。
#[derive(Debug, Clone)]
pub struct ComError {
    pub context: String,
    pub hresult: i32,
    pub message: String,
}

impl fmt::Display for ComError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(f, "{}：0x{:08X}", self.context, self.hresult as u32)?;
        if !self.message.is_empty() {
            write!(f, " {}", self.message)?;
        }
        Ok(())
    }
}

impl std::error::Error for ComError {}

impl ComError {
    pub fn new(context: impl Into<String>, err: &windows::core::Error) -> Self {
        Self {
            context: context.into(),
            hresult: err.code().0,
            message: err.message().trim().to_string(),
        }
    }

    fn type_mismatch(context: &str, expected: &str, got: &Var) -> Self {
        Self {
            context: context.to_string(),
            hresult: 0,
            message: format!("預期 {expected}，拿到 {got:?}"),
        }
    }
}

pub type Result<T> = std::result::Result<T, ComError>;

/// COM VARIANT 裡本專案用得到的幾種值。
#[derive(Clone)]
pub enum Var {
    Empty,
    Bool(bool),
    I4(i32),
    R8(f64),
    /// OLE 日期，見 `oledate`
    Date(f64),
    Str(String),
    /// `None` 是 VBA 的 Nothing
    Obj(Option<Dispatch>),
    /// 沒處理的型別，留 VARTYPE 方便除錯
    Other(u16),
}

impl fmt::Debug for Var {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Var::Empty => write!(f, "Empty"),
            Var::Bool(b) => write!(f, "Bool({b})"),
            Var::I4(i) => write!(f, "I4({i})"),
            Var::R8(r) => write!(f, "R8({r})"),
            Var::Date(d) => write!(f, "Date({d})"),
            Var::Str(s) => write!(f, "Str({s:?})"),
            Var::Obj(Some(_)) => write!(f, "Obj"),
            Var::Obj(None) => write!(f, "Nothing"),
            Var::Other(vt) => write!(f, "VARTYPE({vt})"),
        }
    }
}

/// 一個 COM 物件（Application、Folder、AppointmentItem…）。
#[derive(Clone)]
pub struct Dispatch(pub IDispatch);

impl Dispatch {
    pub fn get(&self, name: &str) -> Result<Var> {
        self.invoke(name, DISPATCH_PROPERTYGET, &[], false)
    }

    /// 方法呼叫，也用在帶參數的屬性（例如 `Folders.Item(1)`）。
    pub fn call(&self, name: &str, args: &[Var]) -> Result<Var> {
        self.invoke(name, DISPATCH_METHOD | DISPATCH_PROPERTYGET, args, false)
    }

    pub fn put(&self, name: &str, value: Var) -> Result<()> {
        self.invoke(name, DISPATCH_PROPERTYPUT, &[value], true)
            .map(|_| ())
    }

    pub fn get_obj(&self, name: &str) -> Result<Dispatch> {
        let v = self.get(name)?;
        v.into_obj(name)
    }

    pub fn call_obj(&self, name: &str, args: &[Var]) -> Result<Dispatch> {
        let v = self.call(name, args)?;
        v.into_obj(name)
    }

    pub fn get_str(&self, name: &str) -> Result<String> {
        match self.get(name)? {
            Var::Str(s) => Ok(s),
            Var::Empty => Ok(String::new()),
            other => Err(ComError::type_mismatch(name, "字串", &other)),
        }
    }

    pub fn get_i32(&self, name: &str) -> Result<i32> {
        match self.get(name)? {
            Var::I4(i) => Ok(i),
            other => Err(ComError::type_mismatch(name, "整數", &other)),
        }
    }

    pub fn get_bool(&self, name: &str) -> Result<bool> {
        match self.get(name)? {
            Var::Bool(b) => Ok(b),
            other => Err(ComError::type_mismatch(name, "布林", &other)),
        }
    }

    pub fn get_date(&self, name: &str) -> Result<f64> {
        match self.get(name)? {
            Var::Date(d) | Var::R8(d) => Ok(d),
            other => Err(ComError::type_mismatch(name, "日期", &other)),
        }
    }

    fn dispid(&self, name: &str) -> Result<i32> {
        let wide = HSTRING::from(name);
        let names = [PCWSTR(wide.as_ptr())];
        let mut id = 0i32;
        unsafe {
            self.0.GetIDsOfNames(
                &GUID::zeroed(),
                names.as_ptr(),
                1,
                LOCALE_USER_DEFAULT,
                &mut id,
            )
        }
        .map_err(|e| ComError::new(format!("找不到成員 {name}"), &e))?;
        Ok(id)
    }

    fn invoke(&self, name: &str, flags: DISPATCH_FLAGS, args: &[Var], is_put: bool) -> Result<Var> {
        let id = self.dispid(name)?;
        // IDispatch 的參數是倒過來放的
        let mut vargs: Vec<VARIANT> = args.iter().rev().map(to_variant).collect();
        let mut named = DISPID_PROPERTYPUT;
        let params = DISPPARAMS {
            rgvarg: if vargs.is_empty() {
                std::ptr::null_mut()
            } else {
                vargs.as_mut_ptr()
            },
            rgdispidNamedArgs: if is_put {
                &mut named
            } else {
                std::ptr::null_mut()
            },
            cArgs: vargs.len() as u32,
            cNamedArgs: u32::from(is_put),
        };
        let mut result = VARIANT::default();
        let mut excep = EXCEPINFO::default();
        let mut arg_err = 0u32;
        let outcome = unsafe {
            self.0.Invoke(
                id,
                &GUID::zeroed(),
                LOCALE_USER_DEFAULT,
                flags,
                &params,
                if is_put { None } else { Some(&mut result) },
                Some(&mut excep),
                Some(&mut arg_err),
            )
        };
        for v in vargs.iter_mut() {
            unsafe {
                let _ = VariantClear(v);
            }
        }
        let description = take_excepinfo(&mut excep);
        match outcome {
            Ok(()) => {
                let out = from_variant(&result);
                unsafe {
                    let _ = VariantClear(&mut result);
                }
                Ok(out)
            }
            Err(e) => {
                let mut err = ComError::new(name, &e);
                if e.code() == DISP_E_EXCEPTION {
                    if excep.scode != 0 {
                        err.hresult = excep.scode;
                    }
                    if !description.is_empty() {
                        err.message = description;
                    }
                }
                Err(err)
            }
        }
    }
}

impl Var {
    pub fn into_obj(self, context: &str) -> Result<Dispatch> {
        match self {
            Var::Obj(Some(d)) => Ok(d),
            other => Err(ComError::type_mismatch(context, "物件", &other)),
        }
    }
}

fn bstr_to_string(b: &BSTR) -> String {
    String::from_utf16_lossy(b)
}

/// 釋放 EXCEPINFO 裡的三個 BSTR，傳回說明文字。
fn take_excepinfo(excep: &mut EXCEPINFO) -> String {
    unsafe {
        let description = bstr_to_string(&excep.bstrDescription);
        ManuallyDrop::drop(&mut excep.bstrSource);
        ManuallyDrop::drop(&mut excep.bstrDescription);
        ManuallyDrop::drop(&mut excep.bstrHelpFile);
        description.trim().to_string()
    }
}

fn to_variant(v: &Var) -> VARIANT {
    let mut out = VARIANT::default();
    unsafe {
        let inner = &mut *out.Anonymous.Anonymous;
        match v {
            Var::Empty | Var::Other(_) => inner.vt = VT_EMPTY,
            Var::Bool(b) => {
                inner.vt = VT_BOOL;
                inner.Anonymous.boolVal = if *b { VARIANT_TRUE } else { VARIANT_FALSE };
            }
            Var::I4(i) => {
                inner.vt = VT_I4;
                inner.Anonymous.lVal = *i;
            }
            Var::R8(r) => {
                inner.vt = VT_R8;
                inner.Anonymous.dblVal = *r;
            }
            Var::Date(d) => {
                inner.vt = VT_DATE;
                inner.Anonymous.date = *d;
            }
            Var::Str(s) => {
                inner.vt = VT_BSTR;
                inner.Anonymous.bstrVal = ManuallyDrop::new(BSTR::from(s.as_str()));
            }
            Var::Obj(o) => {
                inner.vt = VT_DISPATCH;
                inner.Anonymous.pdispVal = ManuallyDrop::new(o.as_ref().map(|d| d.0.clone()));
            }
        }
    }
    out
}

/// 讀出值並複製一份；原本的 VARIANT 由呼叫端 VariantClear。
fn from_variant(v: &VARIANT) -> Var {
    unsafe {
        let inner = &*v.Anonymous.Anonymous;
        let u = &inner.Anonymous;
        match inner.vt {
            VT_EMPTY | VT_NULL => Var::Empty,
            VT_BOOL => Var::Bool(u.boolVal.0 != 0),
            VT_I4 | VT_INT => Var::I4(u.lVal),
            VT_I2 => Var::I4(i32::from(u.iVal)),
            VT_UI1 => Var::I4(i32::from(u.bVal)),
            VT_UI4 => Var::I4(u.ulVal as i32),
            VT_R8 => Var::R8(u.dblVal),
            VT_R4 => Var::R8(f64::from(u.fltVal)),
            VT_DATE => Var::Date(u.date),
            VT_BSTR => Var::Str(bstr_to_string(&u.bstrVal)),
            VT_DISPATCH => Var::Obj((*u.pdispVal).clone().map(Dispatch)),
            other => Var::Other(other.0),
        }
    }
}
