package excel

// Items returns items as a []any, for [FromCollection.Collection] to return
// a slice of models or other values.
func Items[T any](items []T) []any {
	return anys(items)
}
