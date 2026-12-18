# Third-party notices

K-SACCR is distributed under the Mozilla Public License 2.0 (`LICENSE`). The
files below are adapted from software published under other licenses; each
notice applies only to the files it lists.

## Keep milestones issue-only workflow

`.github/workflows/pr-milestones.yml` is adapted from a workflow by the same
author published under the MIT License. The modifications are a
header comment, the removal of the pull request trigger and of the refusal
it accepts, a condition that limits the job to the schedule and the default
branch, a single concurrency group that never cancels a scan, a watch job
that names the workflow it checks (its script is also run by
`.github/workflows/labels-drift.yml`), and an explicit `issues: read`
permission. The original is distributed under the
MIT License:

```text
MIT License

Copyright (c) 2026 Daniele Penza

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```
