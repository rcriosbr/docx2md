package br.com.rcrios;

import org.junit.jupiter.api.Test;

class MainTests {

    @Test
    void testMain() {
        String[] args = { "/home/rrios/dev/workspaces/vscode/java/docx2md/docx2md/src/main/resources/application.properties", "/home/rrios/dev/workspaces/vscode/java/docx2md/docx2md/src/main/resources/sample.docx", "/home/rrios/Public/output.md" };
        Main.main(args);
    }
}
