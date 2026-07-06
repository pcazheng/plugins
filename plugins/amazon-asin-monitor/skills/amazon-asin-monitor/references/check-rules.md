# Check Rules

## Fixed Headers

Daily detail sheet headers must exactly equal:

```python
['日期/检查内容', '父ASIN', '子SKU', '子ASIN', '是否异常', '购物车', '文案', 'A+是否显示', '评分星级', '评论数', '评论新增数', '星级占比截图', '是否来新的差评', '跟卖情况', '类目节点', '大类排名', '小类排名', 'List Price', 'Typical Price', '是否有划线', '当前/Buy Box价格', '划线百分比', 'Prime专享折扣', 'Coupon', '买赠/多买折扣', '价格截图', '备注', '本周异常是否处理完毕']
```

Exception summary headers must exactly equal:

```python
['日期', '父ASIN', '子ASIN', '健康状态', '最高优先级', '问题模块', '是否需处理', '问题摘要', '关键变化', '证据/截图', '建议动作', '责任跟进项', '处理状态', '备注']
```

## Browser And Screenshot Checks

- Must use Playwright to open real Amazon pages.
- Price screenshot must capture the top viewport covering main image, title, price, Coupon, and right-side Buy Box/Add to Cart area.
- Star distribution evidence should be generated as a stable `520x380` Pillow image from DOM-extracted rating, review count, and star percentages.
- Do not capture a full reviews container or very tall image.
- Excel must embed images; it must not only write image paths.
- Clear old sheet image objects before writing: `ws._images = []`.
- Keep image aspect ratio. Do not distort images.
- Recommended displayed width:
  - Star image: about `360`
  - Price image: about `560`

## Parent Review Cache

Maintain `parent_review_cache`.

For the first child ASIN under a parent ASIN:

- Generate and embed the star distribution image.

For later child ASINs under the same parent:

- If review count equals the first child ASIN, leave the star screenshot cell blank and do not embed an image.
- If review count differs, generate and embed a new image.

## Buy Box Checks

Do not infer Buy Box from price.

Check independently for:

- `#add-to-cart-button`
- `#buy-now-button`
- `#desktop_buybox`
- `#buybox`
- `See All Buying Options`
- `Add to Cart`
- `Buy Now`

Unavailable signals:

- `Currently unavailable`
- `No featured offers available`
- `We don't know when or if this item will be back in stock`

Zipcodes to try in order:

- `90012`
- `10001`
- `91748`

If any zipcode yields Buy Box, write:

`有购物车`

Remarks must record the zipcode path, for example:

- `邮编检查：90012`
- `邮编检查：90012 / 10001 / 91748`

## Category Breadcrumb Checks

`类目节点` must come only from top breadcrumb selectors:

- `#wayfinding-breadcrumbs_feature_div`
- `#wayfinding-breadcrumbs_container`
- `.a-breadcrumb`
- `#wayfinding-breadcrumbs_feature_div ul.a-unordered-list a`
- `#wayfinding-breadcrumbs_container ul.a-unordered-list a`

Output the full breadcrumb path with `›`.

Do not infer category from Best Sellers Rank.

## Ranking Checks

Best Sellers Rank is used only for:

- `大类排名`
- `小类排名`

Parse from:

- `#productDetails_detailBullets_sections1`
- `#detailBulletsWrapper_feature_div`
- `#productDetails_db_sections`
- `#prodDetails`
- `page.content()` near `Best Sellers Rank`

Output ranks as:

`#17,567`

If baseline exists:

```text
#17,567
较上次：#17,567 不变0名（0.0%）
```

If change ratio is greater than 10%, make the Excel cell font red.

## Price Checks

`是否有划线` is true only when the main price module contains a standard `List Price` or `Was` amount.

Main price module selectors:

- `#corePriceDisplay_desktop_feature_div`
- `#corePrice_feature_div`
- `#apex_desktop`

`Typical Price` can be recorded in the `Typical Price` field, but must not independently set `是否有划线=是`.

Coupon must be cleaned to formats such as:

- `Apply 5% coupon`
- `Apply $10 coupon`

Prime member price must only include explicit Prime Member Price or exclusive Prime price, not ordinary Prime shipping text.

## Seller Checks

Only match explicit new offers:

`New (2) from`

If `n > 1`, write:

`疑似跟卖：New (2) from`

Do not classify Used, Resale, or Renewed as seller hijacking.

## Bad Review Checks

Estimated bad reviews:

`review_count * (1-star + 2-star + 3-star percentages)`

If the estimate is greater than yesterday's baseline:

- Daily sheet `是否来新的差评` = `是`
- Exception sheet priority = `P1`
- Problem module = `新增差评`

## Baseline Checks

Cache directory:

`D:\Codex\<项目名称>\3_系统运行缓存`

Required files:

- `latest_snapshot.json`
- `snapshot_YYYY-MM-DD_<timestamp>.json`
- `raw_results_YYYY-MM-DD_<timestamp>.json`

Only overwrite `latest_snapshot.json` when:

- valid result count `>= max(1, total // 2)`
- CAPTCHA ratio `< 40%`

Do not overwrite latest baseline during large CAPTCHA, blocked pages, page-open failures, or major key-field loss.

## Stability Checks

`page.goto` must retry up to 3 times to avoid one transient `net::ERR_ABORTED` turning the row into a false failure.

## Scheduling Checks

- Do not create Windows Task Scheduler tasks.
- Codex automation should be active for daily 08:00 Asia/Shanghai.
- If a previous Windows task named `Amazon ASIN Frontend Monitor 0800` exists from an older deployment, remove it or report it clearly.

## Required Verification

After deployment:

1. Run `python -m py_compile D:\Codex\amazon_frontend_check.py`.
2. Run `python D:\Codex\amazon_frontend_check.py`.
3. Inspect `D:\Codex\<项目名称>\2_输出信息` when projects exist.
4. Read the latest sheet and confirm:
   - Buy Box was not inferred from price.
   - Category breadcrumb came from top breadcrumb selectors.
   - Big/small ranks came from Best Sellers Rank.
   - Star evidence image is about `520x380`, not a tall page capture.
   - If the first row has no main price module `List Price` or `Was`, `是否有划线` is `否`.
5. If an `_updated` workbook was produced because Excel was open, report that path and tell the user to close Excel before the next run.

## Final Reply Contract

Final responses after deployment or run must include:

1. Script path.
2. Whether Codex scheduled automation is active.
3. Output workbook paths.
4. Latest sheet name.
5. Exception count.
6. Whether any `_updated` file was saved.
7. Any ASIN whose Buy Box depended on a zipcode, with the zipcode.
8. Confirmation that category nodes are read from top breadcrumb paths.
