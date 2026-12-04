# 最终结果审计输入

`scripts/audit_results.py input.json --root evidence-root --final` 只检查结构、状态与证据文件，不执行产品或审核图片含义。JSON 是内部审计数据，不直接展示给报告读者。先按实际证据完成裁定，再导出这个结构；不要为了通过审计编造 checks。

```json
{
  "products": ["sjs", "uni"],
  "versions": {"sjs": "本轮实际版本", "uni": "本轮实际版本"},
  "cases": [{
    "id": "sort-01",
    "module": "table",
    "baseline": true,
    "goal": "按金额升序后修改一行，再按原规则排序",
    "targets": ["firstSort", "repeatSort"],
    "requiresPublicApi": true,
    "results": {
      "sjs": {
        "status": "pass",
        "observation": "两次操作后行序均符合 Excel 预期，详见证据",
        "checks": {"firstSort": true, "repeatSort": true},
        "documents": ["https://example.invalid/replace-with-actual-official-api"],
        "evidence": ["sort-01-sjs.json"]
      },
      "uni": {
        "status": "partial",
        "observation": "首次排序符合预期，修改后再次排序未达到预期，详见证据",
        "checks": {"firstSort": true, "repeatSort": false},
        "failureReviewComplete": true,
        "evidence": ["sort-01-uni.json"]
      }
    }
  }]
}
```

这是虚构结构示例，不是产品结论；必须替换版本、官方链接、检查项与实际文件。

- `conditional` 额外要求非空 `condition` 和 `conditionVerified: true`，且所有 checks 为真。
- `partial/fail` 必须完成测试方法、API、环境复核，设置 `failureReviewComplete: true`。
- `na` 不可用于共同基准中某产品缺能力；整项排除用 `baseline:false` 和 `exclusionReason`。
- `unverified/blocked` 在普通审计中保留并从双方共同分母一起排除；`--final` 会拒绝范围内未完成项。确实无法解除的阻塞应如实向用户报告，而非改状态骗过最终检查。
- 相同模块内 ID 唯一。文档 URL 仅检查格式，是否官方且适用该版本仍需实际查证。证据文件必须位于 `--root` 目录内。
- 结果摘要返回每模块共同分母、双方完整达到数、各状态数量和排除 ID；出现任何错误时不得使用摘要发布结果。
