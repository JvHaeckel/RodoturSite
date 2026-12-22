
/* ============================================================
   TARIFAS DAS LINHAS RODOVIÁRIAS - RODOTUR
   ============================================================ */

// Aguarda o HTML ser completamente carregado antes de executar.
document.addEventListener("DOMContentLoaded", carregarTarifas);


// ============================================================
// 1. CARREGAMENTO DO ARQUIVO JSON
// ============================================================

async function carregarTarifas() {

    // Define o caminho do arquivo JSON.
    // Como linhas.html está dentro de Html, usamos ../dados/.
    const caminhoJSON = "../dados/tarifas.json";

    try {

        // Solicita o arquivo JSON ao servidor.
        const resposta = await fetch(caminhoJSON);

        // Verifica se o servidor conseguiu localizar o arquivo.
        if (!resposta.ok) {
            throw new Error("Não foi possível carregar o arquivo de tarifas.");
        }

        // Converte a resposta recebida para um objeto JavaScript.
        const dados = await resposta.json();

        // Envia os dados para a função que preencherá os cards.
        preencherTarifas(dados);

    } catch (erro) {

        // Exibe o erro no console do navegador.
        console.error("Erro ao carregar tarifas:", erro);

    }
}


// ============================================================
// 2. PREENCHIMENTO DOS CARDS
// ============================================================

function preencherTarifas(dados) {

    // Localiza todos os cards que possuem o atributo data-linha.
    const cards = document.querySelectorAll(".card-linha[data-linha]");

    // Percorre cada card encontrado na página.
    cards.forEach(card => {

        // Obtém o número da linha definido no HTML.
        const numeroLinha = card.dataset.linha;

        // Busca no JSON as tarifas correspondentes àquela linha.
        const tarifas = dados[numeroLinha];

        // Localiza a lista <ul> dentro do card atual.
        const lista = card.querySelector("ul");

        // Verifica se a linha existe no JSON e se possui tarifas.
        if (!tarifas || !lista) {

            // Informa que não há tarifas cadastradas para essa linha.
            lista.innerHTML = "<li>Tarifas indisponíveis.</li>";

            return;
        }

        // Limpa o conteúdo anterior da lista.
        // Evita duplicar tarifas caso a função seja executada novamente.
        lista.innerHTML = "";

        // Percorre todas as tarifas daquela linha.
        tarifas.forEach(tarifa => {

            // Cria um novo elemento <li>.
            const item = document.createElement("li");

            // Cria o texto com origem e destino.
            const trecho = document.createTextNode(
                `${tarifa["Seção de Origem"]} X ${tarifa["Seção de Destino"]} - `
            );

            // Cria o elemento <strong> para destacar o preço.
            const valor = document.createElement("strong");

            // Formata o valor como moeda brasileira.
            valor.textContent = Number(tarifa["Valor"]).toLocaleString(
                "pt-BR",
                {
                    style: "currency",
                    currency: "BRL"
                }
            );

            // Adiciona o trecho ao item da lista.
            item.appendChild(trecho);

            // Adiciona o valor destacado ao item.
            item.appendChild(valor);

            // Insere o item completo dentro da lista do card.
            lista.appendChild(item);

        });

    });

}
