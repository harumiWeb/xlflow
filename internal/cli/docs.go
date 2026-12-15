package cli

import (
	"embed"
	"fmt"
	"slices"

	"github.com/spf13/cobra"

	"github.com/harumiWeb/xlflow/internal/output"
)

//go:embed guides/*.md
var developmentGuides embed.FS

type docsTopic struct {
	Topic       string `json:"topic"`
	Description string `json:"description"`
}

var docsTopics = []docsTopic{
	{"start-project", "Start a project and check its state"},
	{"linux-saved-workbook", "Edit VBA in a saved .xlsm on Linux or macOS"},
	{"validate-source", "Format, lint, analyze, and fix VBA source"},
	{"trace-impact", "Understand call paths, dependencies, and change impact"},
	{"sync-workbook", "Sync source, a saved workbook, and live Excel"},
	{"run-and-test", "Find, run, and test macros in Excel"},
	{"inspect-workbook", "Inspect workbook contents and choose a UserForm update path"},
	{"release-artifacts", "Produce a separate release workbook and verify the result"},
	{"recover-workbook", "Find backups and recover a workbook after a failure"},
}

func (a *app) docsCommand() *cobra.Command {
	cmd := &cobra.Command{
		Use:   "docs",
		Short: "Read built-in task guides (start with xlflow docs list)",
	}
	cmd.AddCommand(
		&cobra.Command{
			Use:   "list",
			Short: "List available task guides",
			Args:  cobra.NoArgs,
			RunE: func(cmd *cobra.Command, args []string) error {
				if a.json {
					env := output.New("docs list")
					env.Docs = struct {
						Topics []docsTopic `json:"topics"`
					}{Topics: docsTopics}
					return a.write(env, output.ExitSuccess)
				}
				w := a.stdoutWriter()
				if _, err := fmt.Fprintln(w, "Read a guide with xlflow docs show <topic>."); err != nil {
					return err
				}
				for _, topic := range docsTopics {
					if _, err := fmt.Fprintf(w, "\n  %-18s %s", topic.Topic, topic.Description); err != nil {
						return err
					}
				}
				_, err := fmt.Fprintln(w)
				return err
			},
		},
		&cobra.Command{
			Use:   "show <topic>",
			Short: "Show a task guide in Markdown",
			Args:  cobra.ExactArgs(1),
			RunE: func(cmd *cobra.Command, args []string) error {
				index := slices.IndexFunc(docsTopics, func(topic docsTopic) bool { return topic.Topic == args[0] })
				if index < 0 {
					return a.writeFailure("docs show", output.ExitConfig, "docs_topic_unknown",
						fmt.Errorf("unknown docs topic %q. Run xlflow docs list for available topics", args[0]))
				}
				topic := docsTopics[index]
				markdown, err := developmentGuides.ReadFile("guides/" + topic.Topic + ".md")
				if err != nil {
					return a.writeFailure("docs show", output.ExitEnvironment, "docs_read_failed", err)
				}
				if a.json {
					env := output.New("docs show")
					env.Docs = struct {
						docsTopic
						Markdown string `json:"markdown"`
					}{docsTopic: topic, Markdown: string(markdown)}
					return a.write(env, output.ExitSuccess)
				}
				_, err = a.stdoutWriter().Write(markdown)
				return err
			},
		},
	)
	return cmd
}
