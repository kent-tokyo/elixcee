//! The random numbers behind `RAND` and VBA's `Rnd`.

use std::cell::Cell;
thread_local! {
    static RAND_STATE: Cell<u64> = const { Cell::new(0) };
}

pub fn next_rand_f64() -> f64 {
    RAND_STATE.with(|state| {
        let mut s = state.get();
        if s == 0 {
            // Seed once from the system clock (nanosecond resolution).
            s = std::time::SystemTime::now()
                .duration_since(std::time::UNIX_EPOCH)
                .map(|d| {
                    let ns = d.subsec_nanos() as u64;
                    let secs = d.as_secs().wrapping_mul(6_364_136_223_846_793_005);
                    ns ^ secs ^ 0x9e37_79b9_7f4a_7c15
                })
                .unwrap_or(0xdead_beef_cafe_1234);
            if s == 0 {
                s = 1;
            }
        }
        // xorshift64
        s ^= s << 13;
        s ^= s >> 7;
        s ^= s << 17;
        state.set(s);
        // Map to [0, 1)
        (s >> 11) as f64 / (1u64 << 53) as f64
    })
}

thread_local! {
    static RAND_LAST: Cell<f64> = const { Cell::new(0.0) };
}

pub fn seed_rand(seed: u64) {
    // splitmix64 spreads small seeds (`Randomize 1`, `Rnd(-1)`) across the state.
    let mut z = seed.wrapping_add(0x9e37_79b9_7f4a_7c15);
    z = (z ^ (z >> 30)).wrapping_mul(0xbf58_476d_1ce4_e5b9);
    z = (z ^ (z >> 27)).wrapping_mul(0x94d0_49bb_1331_11eb);
    z ^= z >> 31;
    RAND_STATE.with(|state| state.set(if z == 0 { 1 } else { z }));
}

/// VBA `Rnd([number])`: below zero reseeds from the number, so the same
/// negative argument always gives the same value; zero repeats the most
/// recent value; above zero or omitted gives the next value. Values are in
/// [0, 1). The sequence is not the one Excel's VBA produces.
pub fn vba_rnd(number: Option<f64>) -> f64 {
    match number {
        Some(0.0) => RAND_LAST.with(Cell::get),
        Some(n) if n < 0.0 => {
            seed_rand(n.to_bits());
            let v = next_rand_f64();
            RAND_LAST.with(|last| last.set(v));
            v
        }
        _ => {
            let v = next_rand_f64();
            RAND_LAST.with(|last| last.set(v));
            v
        }
    }
}

/// VBA `Randomize [seed]`: reseeds the generator, from the seed when given
/// and from the clock otherwise.
pub fn vba_randomize(seed: Option<f64>) {
    match seed {
        Some(n) => seed_rand(n.to_bits() ^ 0x5a5a_5a5a_5a5a_5a5a),
        None => RAND_STATE.with(|state| state.set(0)),
    }
}
