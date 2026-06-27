# PowerPoint Ablation Evaluation

Evaluated on: June 26, 2026  
Scope: all top-level `.pptx` files in `outputs/`; excluded `outputs/run_1/` as requested.  
Method: rendered every deck to slide images, reviewed full-deck contact sheets, then spot-checked selected slides at full size for readability, overlap, hierarchy, chart clarity, and presentation fit.

## Executive Summary

Best overall deck: `ttwo_gpt5.5_pptx-skill.pptx`.

It has the strongest mix of readable charts, confident layout, clear executive story, and domain-appropriate financial style. The strongest competitors were `ttwo_agent-sdk_pptx-skill.pptx`, which is very polished and corporate, and `ttwo_gpt5.5-visualqa_html-to-pptx-skill.pptx`, which is highly readable and QA-aware but a little more generic.

Worst overall deck: `ttwo_messages-api_htmltopptx-skill.pptx`.

It has major rendering failures: overlapping text, title collisions, unreadable body copy, and footer artifacts. It is not usable without rebuilding.

## Ranking

| Rank | Deck | Score | Verdict |
|---:|---|---:|---|
| 1 | `ttwo_gpt5.5_pptx-skill.pptx` | 9.2 | Best overall. Strong visual system, charts, story, and financial-deck fit. |
| 2 | `ttwo_agent-sdk_pptx-skill.pptx` | 8.8 | Very polished and professional; slightly heavier visually than rank 1. |
| 3 | `ttwo_gpt5.5-visualqa_html-to-pptx-skill.pptx` | 8.5 | Cleanest readability among HTML routes; visually safer than flashy. |
| 4 | `ttwo_messages-api_anthropic-pptx-skill.pptx` | 8.1 | Attractive and coherent, but the palette feels less finance-native. |
| 5 | `ttwo_gpt5.5-visualqa_pptx-skill.pptx` | 7.9 | Polished and readable, but decorative choices distract from the financial story. |
| 6 | `ttwo_agent-sdk_html-to-pptx-skill.pptx` | 7.7 | Solid, readable, and consistent; less refined than direct PPTX-skill output. |
| 7 | `ttwo_glm5.2_pptx-skill.pptx` | 7.4 | Cohesive and data-rich, but smaller type and heavier styling reduce scanability. |
| 8 | `codex_take_two_financial_overview_fy2021_h1fy2022.pptx` | 7.2 | Strong conservative baseline; clean but visually plain. |
| 9 | `ttwo_agent-sdk_no-skills.pptx` | 6.9 | Usable and structured, but more template-like and less refined. |
| 10 | `ttwo_gemini-3-pro_pptx-skill.pptx` | 6.6 | Readable, but basic layouts and red accents make it feel less premium. |
| 11 | `ttwo_gemini-3-pro_no-skills.pptx` | 6.2 | Clear enough, but generic and document-like. |
| 12 | `ttwo_gpt5.5_html-to-pptx-skill.pptx` | 5.8 | Often attractive, but has a visible placeholder/label failure on the section slide. |
| 13 | `ttwo_gemini-3-pro_html-to-pptx-skill.pptx` | 5.6 | Mostly readable, but harsh red styling and sparse layout weaken polish. |
| 14 | `ttwo_glm5.2_html-to-pptx-skill.pptx` | 5.3 | Ambitious dashboard feel, but too dense and small for presentation use. |
| 15 | `ttwo_messages-api_htmltopptx-skill.pptx` | 1.5 | Broken conversion: severe text overlap and unreadable slides. |

## Per-Deck Evaluation

### 1. `ttwo_gpt5.5_pptx-skill.pptx`

Advantages:
- Best balance of design and business clarity.
- Strong visual hierarchy: big titles, clear charts, restrained callout panels.
- Charts are easy to read and labeled well.
- Dark divider and quote slides feel polished without overwhelming the content.
- The financial story is easy to follow: record FY2021, mix shift, balance sheet strength, then H1 FY2022 investment phase.

Disadvantages:
- Uses decorative colored square motifs that are polished but slightly presentation-template-like.
- Some right-side dark callout boxes could become text-heavy in a live talk.

Justification: This is the most complete deck. It feels like something an analyst or strategy team could actually present after light copy editing.

### 2. `ttwo_agent-sdk_pptx-skill.pptx`

Advantages:
- Very strong executive design language with stat cards, icons, dark section slides, and clean source footers.
- Excellent title treatment and good data-card hierarchy.
- Strong fit for a public-company financial overview.
- Slide 3 is especially effective: the metrics are large, scannable, and visually separated.

Disadvantages:
- The serif-heavy style is elegant but a little more ornate than necessary.
- Some slides have more decorative structure than the content needs.

Justification: Almost as strong as the winner. It loses narrowly because the first-place deck has slightly better chart clarity and a more modern finance style.

### 3. `ttwo_gpt5.5-visualqa_html-to-pptx-skill.pptx`

Advantages:
- Very readable across the deck.
- Good spacing and consistent card layouts.
- Charts are clean, simple, and easy to understand.
- VisualQA appears to have helped avoid obvious overlap and clipping.

Disadvantages:
- The card-heavy layout feels a bit generic.
- Some decorative `TTWO` badges and labels add polish but not much analytical value.
- Less visually distinctive than the top two decks.

Justification: Best HTML-to-PPTX result. It does not look as premium as the best direct PPTX-skill decks, but it is reliable and readable.

### 4. `ttwo_messages-api_anthropic-pptx-skill.pptx`

Advantages:
- Attractive, cohesive, and highly polished.
- Good spacing, strong metric cards, and readable charts.
- The deck has a consistent editorial rhythm from opening to summary.

Disadvantages:
- Purple/pink palette feels more like a startup product deck than a financial overview.
- Some dark callout cards reduce seriousness for an investor-facing context.
- More stylish than necessary for the topic.

Justification: Strong visual craft, but slightly weaker domain fit. It looks good, but not as naturally financial as the top two.

### 5. `ttwo_gpt5.5-visualqa_pptx-skill.pptx`

Advantages:
- Clear slide structure and good large-type readability.
- Strong use of whitespace.
- Good QA discipline: no major overlap or clipping visible.
- Charts and callouts are easy to scan.

Disadvantages:
- Large decorative rings and bright accent stripes distract from the financial content.
- Purple/green palette feels less corporate-financial.
- Some slides feel more like a modern web dashboard than a boardroom deck.

Justification: Visually competent and safe, but a little too decorative for the subject.

### 6. `ttwo_agent-sdk_html-to-pptx-skill.pptx`

Advantages:
- Clean, consistent, and readable.
- Strong opening and section divider slides.
- Stat cards and charts are clear.
- Uses a controlled navy/red palette that works reasonably well.

Disadvantages:
- Less refined than the direct PPTX-skill version.
- More generic card styling.
- Some slides feel like converted web layouts rather than authored presentation slides.

Justification: A good deck and a safe output. It is held back mainly by comparison to the stronger direct PPTX-skill result.

### 7. `ttwo_glm5.2_pptx-skill.pptx`

Advantages:
- Cohesive visual identity with strong dark/light contrast.
- Good summary slide and quote slide.
- Data-heavy slides show effort to explain the numbers, not just display them.
- Uses consistent accents and source treatment.

Disadvantages:
- Body text is smaller and denser than the strongest decks.
- Some slides have too much visual furniture: colored bars, panels, and multiple callouts.
- The overall feel is slightly heavy.

Justification: Strong content ambition, but readability is not as good as the top tier.

### 8. `codex_take_two_financial_overview_fy2021_h1fy2022.pptx`

Advantages:
- Very clean and conservative.
- Strong story flow.
- Charts are simple and mostly legible.
- Good fit for a traditional finance audience.

Disadvantages:
- Visually plain compared with the best ablations.
- Some text is small.
- The layouts can feel sparse, like a first polished draft rather than a finished executive deck.

Justification: A good baseline. It is reliable, but several model outputs improved the visual polish.

### 9. `ttwo_agent-sdk_no-skills.pptx`

Advantages:
- Clear and usable.
- Good recurring structure: chart plus `So what` explanation.
- Consistent navy/gold palette.
- Better than most no-skill outputs.

Disadvantages:
- Repetitive structure across slides.
- Feels more templated and less custom.
- Less sophisticated chart styling and weaker hierarchy than skill-assisted variants.

Justification: The no-skill version is competent, but the skill noticeably improves polish and presentation craft.

### 10. `ttwo_gemini-3-pro_pptx-skill.pptx`

Advantages:
- Readable and mostly clean.
- Maintains a clear story.
- Simple charts and tables are understandable.

Disadvantages:
- Design feels basic.
- Red accents are harsh and not especially finance-appropriate.
- Some slides feel like report pages rather than presentation pages.

Justification: Solid enough to understand, but not visually differentiated or polished enough to rank higher.

### 11. `ttwo_gemini-3-pro_no-skills.pptx`

Advantages:
- Simple and readable.
- Few major visual defects.
- Content sequence is coherent.

Disadvantages:
- Very generic PowerPoint look.
- Weak visual hierarchy.
- Charts are plain and do not add much emphasis.
- The quote and summary slides lack impact.

Justification: Usable as a rough draft, but it needs design work to become a strong deck.

### 12. `ttwo_gpt5.5_html-to-pptx-skill.pptx`

Advantages:
- Many slides are attractive and readable.
- Good color system with teal, navy, cream, and gold.
- Charts are generally clean.

Disadvantages:
- Serious QA defect: slide 10 contains a large visible `H1` placeholder-like label.
- Some decorative shapes feel unrelated to the financial story.
- A few slides feel more like web cards than slide-native composition.

Justification: Without the `H1` issue, this would rank much higher. Visible placeholder text is a major delivery problem.

### 13. `ttwo_gemini-3-pro_html-to-pptx-skill.pptx`

Advantages:
- Mostly readable.
- Simple charts and tables.
- Consistent use of black, white, and red.

Disadvantages:
- Red outlines and full-red section divider feel harsh.
- Layouts are sparse and not especially executive.
- The design system feels less mature than other skill-assisted decks.

Justification: It works as a readable deck, but it lacks polish and warmth.

### 14. `ttwo_glm5.2_html-to-pptx-skill.pptx`

Advantages:
- Ambitious and data-rich.
- Attempts more analytical layouts than many other decks.
- Has a strong dark opening and section divider style.

Disadvantages:
- Too dense for presentation use.
- Small text is common.
- Heavy red outlines and dashboard-like panels make slides feel crowded.
- Some slides would be hard to read from a projector or screen share.

Justification: It has good ideas but needs simplification. The deck tries to show too much at once.

### 15. `ttwo_messages-api_htmltopptx-skill.pptx`

Advantages:
- The intended structure is visible underneath the problems.
- Some charts appear to have reasonable source data.

Disadvantages:
- Severe text overlap across many slides.
- Titles collide with metric cards and body text.
- Body copy is unreadable on several slides.
- Footers and page markers are visible in awkward places.
- Not usable as a final deck.

Justification: This is a conversion failure. The HTML-to-PPTX process did not preserve layout.

## Model-Level Takeaways

### GPT-5.5

Best strengths:
- Strongest overall deck quality.
- Best balance of visual polish, chart clarity, and narrative flow.
- Direct PPTX-skill route produced the top-ranked result.

Main weaknesses:
- HTML-to-PPTX route introduced a visible placeholder issue.
- Some variants use decorative visual elements that can distract from the analysis.

Conclusion: GPT-5.5 is the best model family in this ablation, especially when generating directly with the PPTX skill.

### Agent SDK

Best strengths:
- Very stable and professional.
- Strong direct PPTX-skill output.
- Even the no-skill output remained coherent.

Main weaknesses:
- Some layouts feel templated.
- HTML-to-PPTX route is less refined than direct PPTX generation.

Conclusion: Agent SDK is the most reliable non-GPT-5.5 family here. It creates strong business decks with fewer obvious defects.

### Messages API / Anthropic

Best strengths:
- Direct PPTX-skill output is visually polished and cohesive.
- Strong use of cards, color, and spacing.

Main weaknesses:
- HTML-to-PPTX route failed badly.
- Direct deck style is attractive but slightly off-domain for finance.

Conclusion: Very high ceiling when direct PPTX generation works, but the HTML conversion path is risky.

### GLM 5.2

Best strengths:
- Strong analytical ambition.
- Good attempt at richer data layouts.
- Direct PPTX-skill output is cohesive.

Main weaknesses:
- Often too dense.
- Small text and heavy panels hurt readability.
- HTML route overcomplicates the slide canvas.

Conclusion: GLM produces substantive decks, but it needs stricter readability control.

### Gemini 3 Pro

Best strengths:
- Generally coherent and readable.
- Few catastrophic failures in the direct/no-skill routes.

Main weaknesses:
- Less polished than GPT-5.5, Agent SDK, and Anthropic direct outputs.
- Design can feel generic or harsh.
- HTML route is visually weaker than the best HTML competitors.

Conclusion: Gemini is serviceable but not top-tier for this financial deck task.

## Route-Level Takeaways

### Direct PPTX-skill generation

This was the strongest route overall. The top two decks both used direct PPTX-skill generation. It produced better slide-native spacing, stronger typography, and fewer conversion artifacts.

### HTML-to-PPTX generation

This route was inconsistent. The best HTML route, `ttwo_gpt5.5-visualqa_html-to-pptx-skill.pptx`, was excellent, but the worst deck also came from HTML-to-PPTX. The risk is simple: a layout can look acceptable in HTML but break when translated into PowerPoint.

### No-skill generation

No-skill decks were usually coherent but visually generic. They are useful as rough drafts, not final executive decks.

## Final Recommendation

Use `ttwo_gpt5.5_pptx-skill.pptx` as the winning output. If you want a safer, slightly more conservative alternate, use `ttwo_agent-sdk_pptx-skill.pptx`. Avoid `ttwo_messages-api_htmltopptx-skill.pptx` entirely unless it is rebuilt from scratch.

