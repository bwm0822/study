# 音節欄位規則

使用專案的自然發音拆法，手動用 `-` 標記。`script/add_syllables.js` 填入的是單字原樣，音節拆法依下表逐字完成。

| 情況 | 拆法與已確認範例 |
| --- | --- |
| 單音節與原字帶連字號 | 保留 `waste`、`serve`、`T-shirt`、`sister-in-law`、`begin-began-begun`。 |
| 母音間的單一子音 | 子音歸下一節，短母音後也一樣。例 `pla-net`、`mo-dern`、`ho-nest`、`ce-le-brate`、`fi-gure`。 |
| 雙寫子音 | 兩個字母一起歸下一節。例 `su-dden`、`ca-rry`、`pa-ssen-ger`、`su-ccess`、`o-ppor-tu-ni-ty`。`-lly` 採 `fi-na-lly`、`ac-tu-a-lly`。 |
| 相鄰不同子音 | 通常在中間拆開。例 `cap-tain`、`far-mer`、`hun-ting`。 |
| 固定字母組合與 `x` | `sh`、`th`、`ch`、`ck`、`ph`、`ea`、`ai`、`tion`、`cial` 等整組保留，`x` 歸下一節，例如 `e-xer-cise`。 |
| 後綴與複合詞 | 依組成拆分。例 `love-ly`、`use-ful`、`soft-ball`、`pass-port`。 |
| 片語 | 保留空格，逐一拆多音節詞。例 `wea-ther re-port`、`get ma-rri-ed`，`sign up` 原樣保留。 |
| `-ed` | 未獨立發成一節時，仍把 `ed` 標成一段。依實際拼字去掉詞幹的無聲 `e`、把 `y` 改成 `i`，如 `sur-pris-ed`、`wo-rri-ed`、`sa-tis-fi-ed`、`con-fus-ed`、`im-press-ed`。發 /ɪd/ 時依發音拆，例如 `ex-ci-ted`、`in-te-res-ted`、`bran-ded`。KK 音標的成音節 `l` 計作一節，已確認的寫法是 `trou-bl-ed`。 |

依已確認的寫法處理 `pre-fer`、`ne-ce-ssa-ry`、`neigh-bor`、`bu-si-ness-man`、`tra-di-tion-al-ly`、`en-vi-ron-ment` 和 `con-tain`。規則與既有例字仍不足以定案時，將候選拆法標在預覽，請使用者確認。
