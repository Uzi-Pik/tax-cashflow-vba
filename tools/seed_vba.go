// Place in cmd/taxseed/main.go in the pinned xlflow checkout. No Excel needed.
package main

import (
    "fmt"
    "os"
    "github.com/harumiWeb/xlflow/internal/pack/vbaproject"
)

func run() error {
    if len(os.Args) != 2 { return fmt.Errorf("usage: taxseed /path/to/seed.bin") }
    names := []string{"ThisWorkbook", "Sheet1", "Sheet2", "Sheet3", "Sheet4", "Sheet5", "Sheet6", "Sheet7"}
    modules := make([]vbaproject.Module, 0, len(names))
    for i, name := range names {
        module, err := vbaproject.NewDocumentModule(name, "Option Explicit\n", i > 0)
        if err != nil { return err }
        modules = append(modules, module)
    }
    project, err := vbaproject.NewProject(vbaproject.NewProjectSpec{Name: "VBAProject", CodePage: 1252, Modules: modules})
    if err != nil { return err }
    contents, err := vbaproject.Write(project)
    if err != nil { return err }
    return os.WriteFile(os.Args[1], contents, 0644)
}

func main() {
    if err := run(); err != nil { fmt.Fprintln(os.Stderr, err); os.Exit(1) }
}
