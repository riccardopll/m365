package parallel

import (
	"errors"
	"slices"
	"sync/atomic"
	"testing"
)

func TestMapKeepsOrderWithinItsLimit(t *testing.T) {
	var running, highest atomic.Int32
	full := make(chan struct{})
	doubled, err := Map(3, []int{1, 2, 3, 4, 5, 6}, func(item int) (int, error) {
		now := running.Add(1)
		defer running.Add(-1)
		for {
			seen := highest.Load()
			if now <= seen || highest.CompareAndSwap(seen, now) {
				break
			}
		}
		if now == 3 {
			select {
			case <-full:
			default:
				close(full)
			}
		}
		<-full
		return item * 2, nil
	})
	if err != nil || !slices.Equal(doubled, []int{2, 4, 6, 8, 10, 12}) {
		t.Fatalf("got %v %v", doubled, err)
	}
	if highest.Load() != 3 {
		t.Fatalf("expected 3 at once, got %d", highest.Load())
	}
}

func TestMapStopsAfterAFailure(t *testing.T) {
	refused := errors.New("refused")
	calls := 0
	_, err := Map(1, []int{1, 2, 3}, func(int) (int, error) {
		calls++
		return 0, refused
	})
	if !errors.Is(err, refused) || calls != 1 {
		t.Fatalf("got %v after %d calls", err, calls)
	}
}
