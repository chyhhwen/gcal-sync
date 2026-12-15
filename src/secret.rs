//! refresh token 存在 Windows 認證管理員（一般認證），只有登入的這個使用者讀得到。
//!
//! 在「控制台 → 認證管理員 → Windows 認證」看得到名稱，看不到內容。
//! 指令列可用 `cmdkey /list:gcal-sync*` 確認有沒有存。

use windows::core::{HSTRING, PWSTR};
use windows::Win32::Foundation::ERROR_NOT_FOUND;
use windows::Win32::Security::Credentials::{
    CredDeleteW, CredFree, CredReadW, CredWriteW, CREDENTIALW, CRED_PERSIST_LOCAL_MACHINE,
    CRED_TYPE_GENERIC,
};

/// 認證管理員裡的名稱
pub const TARGET: &str = "gcal-sync/google";

pub fn save(refresh_token: &str) -> Result<(), String> {
    let mut target: Vec<u16> = TARGET.encode_utf16().chain([0]).collect();
    let mut user: Vec<u16> = "refresh-token".encode_utf16().chain([0]).collect();
    let mut blob = refresh_token.as_bytes().to_vec();
    let cred = CREDENTIALW {
        Type: CRED_TYPE_GENERIC,
        TargetName: PWSTR(target.as_mut_ptr()),
        UserName: PWSTR(user.as_mut_ptr()),
        CredentialBlobSize: blob.len() as u32,
        CredentialBlob: blob.as_mut_ptr(),
        // 只存在這台電腦、這個 Windows 使用者，不跟著漫遊設定檔走
        Persist: CRED_PERSIST_LOCAL_MACHINE,
        ..Default::default()
    };
    unsafe { CredWriteW(&cred, 0) }.map_err(|e| format!("寫入認證管理員失敗：{e}"))
}

/// 沒存過傳回 `Ok(None)`。
pub fn load() -> Result<Option<String>, String> {
    let mut ptr: *mut CREDENTIALW = std::ptr::null_mut();
    let res = unsafe { CredReadW(&HSTRING::from(TARGET), CRED_TYPE_GENERIC, None, &mut ptr) };
    if let Err(e) = res {
        if e.code() == ERROR_NOT_FOUND.to_hresult() {
            return Ok(None);
        }
        return Err(format!("讀認證管理員失敗：{e}"));
    }
    let value = unsafe {
        let c = &*ptr;
        let bytes = std::slice::from_raw_parts(c.CredentialBlob, c.CredentialBlobSize as usize);
        let s = String::from_utf8(bytes.to_vec());
        CredFree(ptr as *const _);
        s
    };
    value
        .map(Some)
        .map_err(|_| "認證管理員裡的內容不是 gcal-sync 寫的格式".into())
}

/// 刪掉本機存的 token。本來就沒有也算成功，傳回是否真的刪了。
pub fn delete() -> Result<bool, String> {
    match unsafe { CredDeleteW(&HSTRING::from(TARGET), CRED_TYPE_GENERIC, None) } {
        Ok(()) => Ok(true),
        Err(e) if e.code() == ERROR_NOT_FOUND.to_hresult() => Ok(false),
        Err(e) => Err(format!("刪除認證管理員項目失敗：{e}")),
    }
}
