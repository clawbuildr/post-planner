# Post planner

A free skill for [Claude](https://claude.ai) that plans your next month from your own posts. Export your last 50 posts from Instagram or LinkedIn and drop in the file. It ranks every post by saves, shares and new followers, and finds what your best ones have in common: the topic, the first line, the format. Then it writes 12 posts, each with an opening line, the caption and what to film.

**[Download post-planner.zip](https://github.com/clawbuildr/post-planner/raw/main/post-planner.zip)**

## Example

From [an export with 50 posts](examples/posts.csv) of a made-up kitchen company:

- **Best post:** "What does it cost to move a sink?"
- **What the best ones share:** 11 of the 12 best open with a question, against 2 of the other 38.
- **One of the 12 new posts:** "What makes one worktop cost twice another?" Film: two samples side by side, point to the material, the edge and the cut-out.

Try the skill on that file first if you like.

## Setup

### In Claude (web or desktop app)

1. [Download the zip](https://github.com/clawbuildr/post-planner/raw/main/post-planner.zip). Do not unpack it. (GitHub's green **Code** button gives you the whole project instead of the skill.)
2. In Claude, open **Settings**, then **Capabilities**, and switch on code execution and file creation.
3. Open **Plugins** in the sidebar, choose **Add**, then **Upload plugin**, and pick the zip. If your sidebar says **Customize** instead: **Customize**, **Skills**, **+**, **Create skill**, **Upload a skill**.
4. Start a new chat and use one of the lines under Usage.

On a Team or Enterprise plan, an admin may have to switch on skills first. Steps checked on 25 December 2026 against [Claude's help page](https://support.claude.com/en/articles/12512180-use-skills-in-claude).

### In Claude Code

```bash
git clone https://github.com/clawbuildr/post-planner ~/.claude/skills/post-planner
```

Then type `/post-planner`.

## Usage

Say one of these:

- "Use post-planner on this export." (add the file)
- "What worked in my posts, and what should I post next month?" (add the file)

## Good to know

- **How to get the export** is in [references/exports.md](references/exports.md). The skill also tells you.
- **Missing numbers are said, not guessed.** If your export has no saves or shares, it ranks with what is there and tells you.
- **LinkedIn personal profiles** may need two files: one with the numbers, one with the texts.
- **Patterns, not laws.** They come from one account. With fewer than 20 posts, every pattern is a guess to test.
- **Any language.** The posts are written in the language of your own.
- **Your data.** The skill sends nothing to ClawBuildr. What you paste or upload goes to Claude under the terms of your own account. Claude can be wrong, so check before you send.

## Architecture

```
SKILL.md                the instructions Claude follows
references/             background it reads when needed
scripts/rank_posts.py   reads the export and ranks the posts
post-planner.zip        the skill, ready to upload
post-planner.skill      the same file under another name
examples/               made-up data
tests/, tools/          checks, and the script that packs the download
```

The script uses only the Python standard library, opens no network connection and writes only the file you name. After a change, run:

```bash
python3 tools/package.py
python3 -m unittest discover tests
```

## Credits

Claude is a product of Anthropic, which has no part in this project.

MIT licence, see [LICENSE](LICENSE). Questions: info@clawbuildr.com

## More free skills

- [company-map](https://github.com/clawbuildr/company-map): your recurring tasks on one page, marked for what Claude can do
- [spin-questions](https://github.com/clawbuildr/spin-questions): questions for your next sales call, and a review afterwards
- [sound-like-you](https://github.com/clawbuildr/sound-like-you): the signs of AI writing out, your voice in
- [get-found](https://github.com/clawbuildr/get-found): does AI name your business, and what to fix

These skills each do one job. Connecting the tools and data of a whole company is what we do at [clawbuildr.com](https://clawbuildr.com).
