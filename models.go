package excel

import (
	"context"
	"reflect"

	"go.laravel.com/model"
)

// Models are the models a [ToModel] import makes of a row. Make them with
// [ModelsOf].
type Models interface {
	len() int
	// create creates each model, with its hooks and events.
	create(ctx context.Context) error
	// merge returns the models with other's appended, if other holds models
	// of the same type.
	merge(other Models) (Models, bool)
	// insert inserts the models in one query, or upserts them on unique.
	insert(ctx context.Context, unique, update []string) error
}

// ModelsOf returns models for [ToModel.Model] to return: values of a model
// type, such as models.User{Name: row.String("name")}. With none, the row
// is skipped.
func ModelsOf[M any](models ...M) Models {
	if len(models) == 0 {
		return nil
	}

	return modelSet[M](models)
}

type modelSet[M any] []M

func (s modelSet[M]) len() int { return len(s) }

func (s modelSet[M]) create(ctx context.Context) error {
	for i := range s {
		if err := model.Create(ctx, &s[i]); err != nil {
			return err
		}
	}

	return nil
}

func (s modelSet[M]) merge(other Models) (Models, bool) {
	more, ok := other.(modelSet[M])
	if !ok {
		return s, false
	}

	return append(s[:len(s):len(s)], more...), true
}

func (s modelSet[M]) insert(ctx context.Context, unique, update []string) error {
	if len(unique) > 0 {
		_, err := model.Upsert(ctx, []M(s), unique, update...)

		return err
	}

	return model.InsertMany(ctx, []M(s))
}

// groupModels returns batch with the models of each type together, in the
// order each type first appears.
func groupModels(batch []Models) []Models {
	var groups []Models
	index := map[reflect.Type]int{}
	for _, models := range batch {
		t := reflect.TypeOf(models)
		if i, ok := index[t]; ok {
			groups[i], _ = groups[i].merge(models)

			continue
		}
		index[t] = len(groups)
		groups = append(groups, models)
	}

	return groups
}
