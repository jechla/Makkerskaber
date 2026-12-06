#![warn(clippy::all, rust_2018_idioms)]

/// This module contains functions for creating pairs of students.
/// Given a list of n students, we will create all pairs of students in the following manner:
/// If the students are called A,B,C,D,E,F, then a possible pairing is (A,B), (C,D) and (E,F).
/// However we want all students to be paired with every other student. Hence we divide pairings into periodes.
/// That is in the first periode students are in the group (A,B), (C,D) and (E,F). In the second periode the pairs might be:
/// (A,C), (B,E), (D,F) and so on. With 6 students we would expect 6-1=5 periodes, in general n students gives us n-1 periodes.
///
/// If there is an odd number of students, the last one is paired with a "dummy"-student. For each period we create a single group
/// of 3 students by placing the odd-one-out in the second-to-last pair (e.i. the last pair without a dummy).
mod app;
pub use app::App;

use std::collections::HashSet;

#[derive(Clone, Debug)]
enum Parity {
    Even,
    Odd,
}

#[derive(Clone, Debug)]
struct Pairs {
    pairs: Vec<Vec<Option<usize>>>,
    size: usize,
}

impl Pairs {
    /// This is the constructor for the Pairs struct. It creates a n x n matrix (in case n is even) or a (n+1) x (n+1) matrix (in case n is odd).
    /// The Pairs struct contains a Vec<Vec<Option<usize>>> called pairs.
    /// pairs[3][4] contains the period where student number 3 and 4 are paired e.g. pairs[3][4] =Some(7).
    /// We have pairs[3][4]=pairs[4][3] and pairs[i][i]= Nome
    fn new(org_size: usize) -> Self {
        let size = if org_size.is_multiple_of(2) {
            org_size
        } else {
            1 + org_size
        };
        let mut pairs = vec![vec![None; size]; size];
        for i in 0..size {
            for j in 0..size {
                if i == j {
                    if i == size - 1 {
                        continue;
                    }
                    let nr = (i + j) % (size - 1);
                    pairs[i][size - 1] = Some(nr);
                    pairs[size - 1][j] = Some(nr);
                } else if pairs[i][j].is_some() {
                } else {
                    pairs[i][j] = Some((i + j) % (size - 1));
                    pairs[j][i] = Some((i + j) % (size - 1));
                }
            }
        }
        Self { pairs, size }
    }
}

fn list_of_pairs(pairs: &Pairs, nr: usize) -> Vec<(usize, usize)> {
    let mut pair: Vec<(usize, usize)> = Vec::new();
    let mut taken: HashSet<usize> = HashSet::new();
    for i in 0..pairs.size {
        if taken.contains(&i) {
            continue;
        }
        for j in 0..pairs.size {
            if pairs.pairs[i][j] == Some(nr) {
                pair.push((i, j));
                taken.insert(j);
            }
        }
    }
    pair
}

fn generate_groups(mut names: Vec<&str>) -> Vec<Vec<Vec<String>>> {
    let mut matrix_of_groups = Vec::<Vec<Vec<String>>>::new();
    let parity = if names.len().is_multiple_of(2) {
        Parity::Even
    } else {
        names.push(""); //dummy
        Parity::Odd
    };
    let pair_matrix = Pairs::new(names.len());
    for nr in 0..pair_matrix.size - 1 {
        let mut pairs = Vec::<Vec<String>>::new();
        let pairing = list_of_pairs(&pair_matrix, nr);
        match parity {
            Parity::Even => {
                for item in &pairing {
                    let pair = vec![names[item.0].to_owned(), names[item.1].to_owned()];
                    pairs.push(pair);
                }
            }
            Parity::Odd => {
                //change find the dummy i = size - 1
                let dummy = names.len() - 1;
                let mut alone_index = 0;
                for i in 0..pairing.len() {
                    if pairing[i].0 != dummy && pairing[i].1 != dummy {
                        let pair = vec![
                            names[pairing[i].0].to_owned(),
                            names[pairing[i].1].to_owned(),
                        ];
                        pairs.push(pair);
                    } else if pairing[i].0 == dummy {
                        alone_index = pairing[i].1;
                    } else {
                        alone_index = pairing[i].0;
                    }
                }
                pairs[0].push(names[alone_index].to_owned());
            }
        }
        fastrand::shuffle(&mut pairs);
        matrix_of_groups.push(pairs);
    }
    matrix_of_groups
}

fn generate_list_of_names(namestr: &str) -> Vec<String> {
    //let list_of_names = Vec::new();
    let name_list = namestr
        .trim()
        .lines()
        .map(|line| line.trim().to_owned())
        .collect::<Vec<String>>();
    let mut new_name_list = Vec::new();
    for name in &name_list {
        new_name_list.push(name.replace(char::is_whitespace, " "));
    }
    new_name_list
}

use rust_xlsxwriter::{Workbook, XlsxError};

fn create_xlsx(all_pairs: &[Vec<Vec<String>>]) -> Result<Vec<u8>, XlsxError> {
    let mut workbook = Workbook::new();

    for periode in 0..all_pairs.len() {
        let worksheet = workbook
            .add_worksheet()
            .set_name(format!("{}", periode + 1))?;
        let mut row: usize = 1;

        let mut col = 1;
        for (grp_nr, grp) in (1..).zip(all_pairs[periode].iter()) {
            if (row / 4) as f32 >= (all_pairs[0].len() / 2) as f32 {
                col += 4;
                row = 1;
            }

            worksheet.write_string(
                u32::try_from(row).unwrap_or(0),
                col,
                format!("Par {grp_nr}"),
            )?;
            for name in grp.iter().enumerate() {
                worksheet.write_string(
                    u32::try_from(row + name.0 + 1).unwrap_or(0),
                    col,
                    name.1,
                )?;
            }

            row += 4;
        }
    }

    let buf = workbook.save_to_buffer()?;
    Ok(buf)
}
