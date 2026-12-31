//! 業務の API(機能ごとのファイルへ振り分ける)。まだ移していない経路は None。

use crate::router::{ApiResult, App, Ctx};

pub fn dispatch(_app: &App, _ctx: &Ctx) -> Option<ApiResult> {
    None
}
