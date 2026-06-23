# Repository Notes

## Cursor Cloud specific instructions

- This repository currently holds **isolated Java source files extracted from a much larger proprietary Spring/MyBatis project** (`cn.com.picc.newelife.*`). The surrounding classes, `pom.xml`/Gradle build, and runtime dependencies are **not** present here, so the code **cannot be compiled or run standalone** and there is no application/dev server to start.
- Files live under the conventional Maven layout `src/main/java/<package-path>/...` to keep package declarations valid.
- To sanity-check edits to a single file, use the JDK directly (JDK 21 is available):
  - `javac -Xmaxerrs 10000 -d /tmp/out <file.java>`
  - Expect thousands of `package ... does not exist` / `cannot find symbol` errors for the missing proprietary dependencies — these are normal. What matters is that **no syntax-level errors** appear (e.g. `expected`, `illegal start`, `reached end of file`) and that the **total error count does not increase** after a change. Removing a still-used local variable, for example, surfaces a new `cannot find symbol: variable ...` error.
- Source files were imported from UTF-8 uploads that already contain some mojibake (`�?`) inside Chinese comments. Preserve bytes when copying; avoid reformatting whole files.
