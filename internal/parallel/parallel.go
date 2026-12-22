package parallel

import (
	"sync"
	"sync/atomic"
)

func Map[T, R any](limit int, items []T, work func(T) (R, error)) ([]R, error) {
	results := make([]R, len(items))
	errs := make([]error, len(items))
	slots := make(chan struct{}, limit)
	var failed atomic.Bool
	var running sync.WaitGroup
	for i, item := range items {
		slots <- struct{}{}
		if failed.Load() {
			break
		}
		running.Add(1)
		go func() {
			defer running.Done()
			results[i], errs[i] = work(item)
			if errs[i] != nil {
				failed.Store(true)
			}
			<-slots
		}()
	}
	running.Wait()
	for _, err := range errs {
		if err != nil {
			return nil, err
		}
	}
	return results, nil
}
