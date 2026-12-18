package vbadb

import "testing"

func TestInvalidEnvelopeDoesNotMutateExistingDB(t *testing.T) {
	for _, symbols := range []string{`null`, `[]`, `"text"`, `true`, `{"types":"invalid"}`} {
		db := New()
		if err := db.MergeJSON([]byte(`{"schema_version":2,"symbols":{"constants":[{"name":"Retained","library":"Example"}]}}`)); err != nil {
			t.Fatal(err)
		}
		db.GeneratedSchema = 0
		if err := db.MergeJSON([]byte(`{"schema_version":2,"symbols":` + symbols + `}`)); err == nil {
			t.Errorf("invalid symbols accepted: %s", symbols)
		}
		if db.GeneratedSchema != 0 {
			t.Error("failed decode changed schema")
		}
		if _, ok := db.ResolveConstant("Retained"); !ok {
			t.Error("failed decode changed data")
		}
	}
	for _, body := range []string{`{}`, `{"schema_version":2,"symbols":{}}`} {
		if err := New().MergeJSON([]byte(body)); err != nil {
			t.Fatal(err)
		}
	}
}
