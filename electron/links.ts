/** 帮助中心（官网），在系统浏览器打开。 */
export const HELP_URL = "https://doc-studio.owlpin.cn/help";

/** 隐私政策与用户协议（官网 /privacy，内容在 ../doc-studio-site/src/pages/Privacy.tsx），在系统浏览器打开。 */
export const PRIVACY_URL = "https://doc-studio.owlpin.cn/privacy";

/** 意见反馈表单（金数据），在系统浏览器打开。 */
export const FEEDBACK_URL = "https://mjparfoz.jsjform.com/f/TYYjvn";

/**
 * The feedback form with the app version and system filled in: 金数据 records `x_field_1` from the URL as the
 * entry's 扩展属性, so every entry says which build it came from without the user typing it.
 */
export function feedbackUrl(appVersion: string, system: string): string {
  const url = new URL(FEEDBACK_URL);
  url.searchParams.set("x_field_1", `Doc Studio ${appVersion} · ${system}`);
  return url.toString();
}

/** 购买积分兑换码的发卡店铺（catfk），付款后自动发码；兑换码在 Owlpin Gateway 控制台兑换。 */
export const CREDITS_SHOP_URL = "https://catfk.com/shop/J017GXIM";

/** Owlpin Gateway 控制台的充值页：兑换码充值、积分流水；用量明细在同站的 /usage。 */
export const OWLPIN_BILLING_URL = "https://gateway.owlpin.cn/billing";
