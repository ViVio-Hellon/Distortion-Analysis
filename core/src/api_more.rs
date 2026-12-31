//! まだ移していない機能の API(移すたびに機能ごとのファイルへ分ける)。

use crate::router::{ApiResult, App, Ctx};

pub fn dispatch(_app: &App, _ctx: &Ctx) -> Option<ApiResult> {
    None
}
