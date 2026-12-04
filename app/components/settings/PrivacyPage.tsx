/**
 * 隐私说明与用户协议, shown in Settings and linked from the welcome dialog. Keep it true to the code: what the app
 * keeps on the machine (paths in About), what goes to the model service, and what Owlpin Gateway stores
 * (cn-owlpin-gateway: request metadata only, kept 180 days). Change UPDATED when the text changes.
 */
const UPDATED = "2026 年 12 月 4 日";
const OPERATOR = "云鸮小助（Owlpin）";
const CONTACT_EMAIL = "moxxo@qq.com";

export function PrivacyPage() {
  return (
    <div className="space-y-6 text-sm leading-relaxed">
      <p className="text-xs text-muted-foreground">
        Doc Studio 由 {OPERATOR}提供。更新日期：{UPDATED}。如有疑问，请发邮件到 {CONTACT_EMAIL}。
      </p>

      <div className="rounded-lg border border-amber-500/40 bg-amber-500/[0.07] px-4 py-3 text-[13px]">
        <b>Owlpin Gateway 仅供测试使用。</b>
        它的可用性、模型和额度都不作保证，可能随时调整或停止服务。日常和正式使用，请在「设置 → 模型」中接入你自己的官方 API（DeepSeek、通义千问等），请求直接发给模型服务商，不经过我们的服务器。
      </div>

      <Section title="隐私说明">
        <H>保存在你电脑上的内容</H>
        <ul>
          <li>导入的文件会复制到本机的文档目录，AI 生成的新版本、对话记录也保存在本机。原文件只有在你点「保存到原文件」时才会被改动。</li>
          <li>登录信息只保存在本机，并且只有当前系统用户可以读取。自己填写的 API Key 用系统的加密存储保存。</li>
          <li>日志只保存在本机，用来排查问题，会去掉账号令牌、密钥和邮箱。只有你主动「导出诊断信息」并发给我们，我们才会看到。</li>
          <li>Doc Studio 不收集使用统计，也不上传崩溃报告。</li>
        </ul>

        <H>会发送出去的内容</H>
        <ul>
          <li>
            <b>向 AI 提问时</b>：你的问题、对话记录，以及 AI 处理时读取的文档内容（例如表格的结构和部分单元格、Word 的段落），会发给你在设置中选择的模型服务。整份文件不会一次性上传，但 AI 读到的内容都会经过模型服务。
          </li>
          <li>
            <b>使用 Owlpin Gateway 测试账号时</b>：请求经过 Owlpin Gateway 转发给第三方模型服务商（包括模型官方接口和第三方转接服务）。网关<b>不保存</b>你的问题、文档内容和 AI 的回答，只记录用于计费的信息：时间、模型、用量（token 数）、扣除的积分和请求状态。这些记录保留 180 天；积分流水长期保留，用于对账。
          </li>
          <li>
            <b>Owlpin Gateway 账号信息</b>：注册和登录时会保存你的邮箱（或手机号）、登录设备的 IP 地址和客户端信息，以及积分余额。验证码通过邮件或短信服务发送，注册时可能使用第三方人机验证服务。
          </li>
          <li>
            <b>使用自己的官方 API Key 时（推荐）</b>：请求直接从你的电脑发给对应的模型服务商，不经过 Owlpin Gateway，也不经过我们的任何服务器；内容的处理和保存由该服务商的隐私政策约束。
          </li>
          <li>
            <b>使用 WorkBuddy、千问办公订阅时</b>：请求直接发给对应的服务商，不经过 Owlpin Gateway，由该服务商的隐私政策约束。
          </li>
          <li>
            <b>检查更新</b>：应用会定期访问 download.owlpin.cn 获取最新版本信息，请求中不包含你的文档和账号信息。
          </li>
          <li>
            <b>意见反馈</b>：反馈表单由金数据提供，会自动带上应用版本和系统版本；你填写的内容和上传的附件按金数据的隐私政策处理。
          </li>
        </ul>

        <H>你的权利</H>
        <ul>
          <li>可以随时在文档列表中删除文档，或者直接删除本机的文档目录。</li>
          <li>可以在设置中退出登录，本机的登录信息会被清除。</li>
          <li>如需注销 Owlpin Gateway 账号，或者查询、删除与你有关的记录，请发邮件到 {CONTACT_EMAIL}。</li>
        </ul>
      </Section>

      <Section title="用户协议">
        <ol>
          <li>Doc Studio 是测试中的软件，按「现状」提供。功能可能调整，也可能出现错误。重要文件请自行备份，并在使用 AI 修改的结果前核对。</li>
          <li>AI 生成的分析、数字和文字可能有误，不构成专业意见（包括财务、法律、医疗等）。你需要自行判断，并对使用结果负责。</li>
          <li>请只处理你有权使用的文件。不得利用 Doc Studio 处理违法内容、侵犯他人权益，或违反所用模型服务商的使用规则。</li>
          <li>
            Owlpin Gateway 仅供测试使用，不承诺服务的可用性、稳定性、模型种类和长期提供，可能随时调整或停止。请不要把它作为日常或正式工作的唯一依赖，长期使用请接入你自己的官方 API。
          </li>
          <li>
            积分用于支付 Owlpin Gateway 的模型调用费用，按实际用量扣除，扣除记录可以在 Owlpin 控制台查看。已经使用的积分不退还；兑换码一经兑换不能撤销。
          </li>
          <li>使用自己的官方 API 时，费用由你与模型服务商直接结算，你需要遵守该服务商的用户协议和使用规则。</li>
          <li>通过 WorkBuddy、千问办公订阅使用属于非官方接入，可能违反其服务条款，账号存在被限制的风险，由你自行决定是否使用。</li>
          <li>在法律允许的范围内，因使用或无法使用 Doc Studio 造成的数据丢失或其他间接损失，我们不承担责任。</li>
          <li>我们可能更新本说明和协议，更新后会在这里修改更新日期。继续使用即表示你接受更新后的内容。</li>
        </ol>
      </Section>
    </div>
  );
}

function Section({ title, children }: { title: string; children: React.ReactNode }) {
  return (
    <section className="space-y-2 [&_li]:pl-1 [&_ol]:list-decimal [&_ol]:space-y-1.5 [&_ol]:pl-5 [&_ul]:list-disc [&_ul]:space-y-1.5 [&_ul]:pl-5">
      <h2 className="text-base font-semibold">{title}</h2>
      {children}
    </section>
  );
}

function H({ children }: { children: React.ReactNode }) {
  return <h3 className="pt-2 font-medium">{children}</h3>;
}
