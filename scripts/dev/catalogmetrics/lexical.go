package main

import (
	"encoding/json"
	"os"
	"path/filepath"
	"strings"

	"github.com/harumiWeb/xlflow/internal/typedb"
	"github.com/harumiWeb/xlflow/internal/vbadb"
)

type lexicalQuery struct {
	Kind        string          `json:"kind"`
	Name        string          `json:"name"`
	Receiver    string          `json:"receiver,omitempty"`
	Library     string          `json:"library"`
	Occurrences int             `json:"occurrences"`
	Evidence    json.RawMessage `json:"evidence"`
}
type lexicalResult struct {
	lexicalQuery
	CatalogPositive bool   `json:"catalog_positive"`
	QueryState      string `json:"query_state"`
}

// Replay the pinned 200-query bounded research workload separately from IR
// facts. Its historical source-known labels are not project binding evidence.
func lexical(repo, out, metadata string) error {
	path := filepath.Join(repo, "scripts/dev/catalogmetrics/lexical-workload.json")
	body, err := os.ReadFile(path)
	if err != nil {
		return err
	}
	var queries []lexicalQuery
	if err := json.Unmarshal(body, &queries); err != nil {
		return err
	}
	db, err := vbadb.LoadBuiltin()
	if err != nil {
		return err
	}
	loaded, err := typedb.LoadForProject(metadata, typedb.ReferenceInventory{References: typedb.PortableReferences(), Complete: true})
	if err != nil {
		return err
	}
	results := []lexicalResult{}
	for _, q := range queries {
		r := lexicalResult{lexicalQuery: q, QueryState: "compatibility-member-presence-only"}
		switch q.Kind {
		case "constant":
			parts := strings.Split(q.Name, ".")
			for _, c := range db.ResolveConstants(parts[len(parts)-1]) {
				if strings.EqualFold(c.Library, q.Library) {
					r.CatalogPositive = true
					break
				}
			}
			r.QueryState = string(loaded.Symbols.Resolve(q.Name, typedb.SymbolValue).State)
		case "type":
			_, r.CatalogPositive = db.ResolveType(q.Name)
			r.QueryState = string(loaded.Symbols.Resolve(q.Name, typedb.SymbolType).State)
		case "member":
			_, r.CatalogPositive = db.ResolveMember(q.Receiver, q.Name)
		}
		results = append(results, r)
	}
	return writeJSON(filepath.Join(out, "lexical-results.json"), map[string]any{"workload_sha256": digest(body), "interpretation": "Bounded lexical demand and compatibility presence, not authoritative corpus references or semantic accuracy.", "rows": results})
}
