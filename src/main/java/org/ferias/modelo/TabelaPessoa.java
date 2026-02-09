package org.ferias.modelo;

import lombok.AllArgsConstructor;
import lombok.Getter;
import lombok.Setter;

import java.time.LocalDate;


@Getter
@Setter
@AllArgsConstructor
public class TabelaPessoa {
    String nome;
    int idade;
    LocalDate data;
    String projeto;
}
