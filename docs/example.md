# Example review artifact

Generated from a small test fixture in a temporary Git repository. This shows
text-diff readability, not validation in Word or Desktop.

```text
# Study results

Dr. Kaya measured 3.14 units.
The treatment did not improve the outcome.
The control was unchanged.

- Review the result.

[Table]

| Treatment | 12 participants |

[/Table]
```

After changing one sentence, ordinary `git diff` produced:

```diff
diff --git a/.pilcrow/research.docx.prose.md b/.pilcrow/research.docx.prose.md
index 0e719c3..7159403 100644
--- a/.pilcrow/research.docx.prose.md
+++ b/.pilcrow/research.docx.prose.md
@@ -1,7 +1,7 @@
 # Study results

 Dr. Kaya measured 3.14 units.
-The treatment improved the outcome.
+The treatment did not improve the outcome.
 The control was unchanged.

 - Review the result.
```

A table row whose cells are each one line is one prose line, so changing a cell
from 12 to 14 participants shows the whole row:

```diff
diff --git a/.pilcrow/research.docx.prose.md b/.pilcrow/research.docx.prose.md
index 7159403..d57ef25 100644
--- a/.pilcrow/research.docx.prose.md
+++ b/.pilcrow/research.docx.prose.md
@@ -8,6 +8,6 @@ The control was unchanged.

 [Table]

-| Treatment | 12 participants |
+| Treatment | 14 participants |

 [/Table]
```

and `pilcrow review --word-diff --rev HEAD~1 research.docx` marks only the changed cell:

```text
~ | Treatment | [-12-]{+14+} participants |
```
