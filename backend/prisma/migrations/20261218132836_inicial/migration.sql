-- CreateEnum
CREATE TYPE "categoria" AS ENUM ('Masculino', 'Feminino');

-- CreateEnum
CREATE TYPE "status_atleta" AS ENUM ('ATIVO', 'INATIVO', 'AFASTADO');

-- CreateEnum
CREATE TYPE "papel_usuario" AS ENUM ('Admin', 'Atleta');

-- CreateEnum
CREATE TYPE "status_usuario" AS ENUM ('AGUARDANDO_APROVACAO', 'APROVADO');

-- CreateEnum
CREATE TYPE "status_ciclo" AS ENUM ('EM_ANDAMENTO', 'ENCERRADO');

-- CreateTable
CREATE TABLE "atletas" (
    "id" SERIAL NOT NULL,
    "codigo" TEXT NOT NULL,
    "nome" TEXT NOT NULL,
    "categoria" "categoria" NOT NULL,
    "status" "status_atleta" NOT NULL,
    "data_cadastro" TIMESTAMP(3) NOT NULL,
    "observacoes" TEXT,
    "ordem_entrada" INTEGER,

    CONSTRAINT "atletas_pkey" PRIMARY KEY ("id")
);

-- CreateTable
CREATE TABLE "usuarios" (
    "id" SERIAL NOT NULL,
    "google_id" TEXT,
    "email" TEXT NOT NULL,
    "senha_hash" TEXT,
    "nome" TEXT NOT NULL,
    "papel" "papel_usuario" NOT NULL DEFAULT 'Atleta',
    "status" "status_usuario" NOT NULL DEFAULT 'AGUARDANDO_APROVACAO',
    "atleta_id" INTEGER,

    CONSTRAINT "usuarios_pkey" PRIMARY KEY ("id")
);

-- CreateTable
CREATE TABLE "ciclos" (
    "id" SERIAL NOT NULL,
    "numero" INTEGER NOT NULL,
    "nome" TEXT,
    "data_inicio" TIMESTAMP(3) NOT NULL,
    "data_fim" TIMESTAMP(3),
    "data_limite_entrada" TIMESTAMP(3),
    "status" "status_ciclo" NOT NULL DEFAULT 'EM_ANDAMENTO',

    CONSTRAINT "ciclos_pkey" PRIMARY KEY ("id")
);

-- CreateTable
CREATE TABLE "grupos" (
    "id" SERIAL NOT NULL,
    "ciclo_id" INTEGER NOT NULL,
    "categoria" "categoria" NOT NULL,
    "numero" INTEGER NOT NULL,

    CONSTRAINT "grupos_pkey" PRIMARY KEY ("id")
);

-- CreateTable
CREATE TABLE "membros_grupo" (
    "id" SERIAL NOT NULL,
    "grupo_id" INTEGER NOT NULL,
    "atleta_id" INTEGER NOT NULL,
    "vaga" INTEGER NOT NULL,
    "desempate_manual" INTEGER,

    CONSTRAINT "membros_grupo_pkey" PRIMARY KEY ("id")
);

-- CreateTable
CREATE TABLE "partidas" (
    "id" SERIAL NOT NULL,
    "grupo_id" INTEGER NOT NULL,
    "rodada" INTEGER NOT NULL,
    "lado_a_jogador1_id" INTEGER NOT NULL,
    "lado_a_jogador2_id" INTEGER NOT NULL,
    "lado_b_jogador1_id" INTEGER NOT NULL,
    "lado_b_jogador2_id" INTEGER NOT NULL,
    "games_a" INTEGER,
    "games_b" INTEGER,

    CONSTRAINT "partidas_pkey" PRIMARY KEY ("id")
);

-- CreateTable
CREATE TABLE "substituicoes" (
    "id" SERIAL NOT NULL,
    "grupo_id" INTEGER NOT NULL,
    "atleta_ausente_id" INTEGER NOT NULL,
    "nome_coringa" TEXT,

    CONSTRAINT "substituicoes_pkey" PRIMARY KEY ("id")
);

-- CreateTable
CREATE TABLE "movimentacoes" (
    "id" SERIAL NOT NULL,
    "membro_grupo_id" INTEGER NOT NULL,
    "grupo_destino_manual" INTEGER NOT NULL,

    CONSTRAINT "movimentacoes_pkey" PRIMARY KEY ("id")
);

-- CreateTable
CREATE TABLE "historico_ciclos" (
    "id" SERIAL NOT NULL,
    "ciclo_id" INTEGER NOT NULL,
    "atleta_id" INTEGER NOT NULL,
    "categoria" "categoria" NOT NULL,
    "grupo_numero" INTEGER NOT NULL,
    "posicao" INTEGER NOT NULL,
    "jogos" INTEGER NOT NULL,
    "vitorias" INTEGER NOT NULL,
    "derrotas" INTEGER NOT NULL,
    "games_pro" INTEGER NOT NULL,
    "games_contra" INTEGER NOT NULL,
    "saldo" INTEGER NOT NULL,
    "grupo_destino" INTEGER,

    CONSTRAINT "historico_ciclos_pkey" PRIMARY KEY ("id")
);

-- CreateIndex
CREATE UNIQUE INDEX "atletas_codigo_key" ON "atletas"("codigo");

-- CreateIndex
CREATE UNIQUE INDEX "atletas_categoria_ordem_entrada_key" ON "atletas"("categoria", "ordem_entrada");

-- CreateIndex
CREATE UNIQUE INDEX "usuarios_google_id_key" ON "usuarios"("google_id");

-- CreateIndex
CREATE UNIQUE INDEX "usuarios_email_key" ON "usuarios"("email");

-- CreateIndex
CREATE UNIQUE INDEX "usuarios_atleta_id_key" ON "usuarios"("atleta_id");

-- CreateIndex
CREATE UNIQUE INDEX "ciclos_numero_key" ON "ciclos"("numero");

-- CreateIndex
CREATE UNIQUE INDEX "grupos_ciclo_id_categoria_numero_key" ON "grupos"("ciclo_id", "categoria", "numero");

-- CreateIndex
CREATE UNIQUE INDEX "membros_grupo_grupo_id_atleta_id_key" ON "membros_grupo"("grupo_id", "atleta_id");

-- CreateIndex
CREATE UNIQUE INDEX "membros_grupo_grupo_id_vaga_key" ON "membros_grupo"("grupo_id", "vaga");

-- CreateIndex
CREATE UNIQUE INDEX "partidas_grupo_id_rodada_key" ON "partidas"("grupo_id", "rodada");

-- CreateIndex
CREATE UNIQUE INDEX "movimentacoes_membro_grupo_id_key" ON "movimentacoes"("membro_grupo_id");

-- CreateIndex
CREATE UNIQUE INDEX "historico_ciclos_ciclo_id_atleta_id_key" ON "historico_ciclos"("ciclo_id", "atleta_id");

-- AddForeignKey
ALTER TABLE "usuarios" ADD CONSTRAINT "usuarios_atleta_id_fkey" FOREIGN KEY ("atleta_id") REFERENCES "atletas"("id") ON DELETE SET NULL ON UPDATE CASCADE;

-- AddForeignKey
ALTER TABLE "grupos" ADD CONSTRAINT "grupos_ciclo_id_fkey" FOREIGN KEY ("ciclo_id") REFERENCES "ciclos"("id") ON DELETE RESTRICT ON UPDATE CASCADE;

-- AddForeignKey
ALTER TABLE "membros_grupo" ADD CONSTRAINT "membros_grupo_grupo_id_fkey" FOREIGN KEY ("grupo_id") REFERENCES "grupos"("id") ON DELETE RESTRICT ON UPDATE CASCADE;

-- AddForeignKey
ALTER TABLE "membros_grupo" ADD CONSTRAINT "membros_grupo_atleta_id_fkey" FOREIGN KEY ("atleta_id") REFERENCES "atletas"("id") ON DELETE RESTRICT ON UPDATE CASCADE;

-- AddForeignKey
ALTER TABLE "partidas" ADD CONSTRAINT "partidas_grupo_id_fkey" FOREIGN KEY ("grupo_id") REFERENCES "grupos"("id") ON DELETE RESTRICT ON UPDATE CASCADE;

-- AddForeignKey
ALTER TABLE "partidas" ADD CONSTRAINT "partidas_lado_a_jogador1_id_fkey" FOREIGN KEY ("lado_a_jogador1_id") REFERENCES "atletas"("id") ON DELETE RESTRICT ON UPDATE CASCADE;

-- AddForeignKey
ALTER TABLE "partidas" ADD CONSTRAINT "partidas_lado_a_jogador2_id_fkey" FOREIGN KEY ("lado_a_jogador2_id") REFERENCES "atletas"("id") ON DELETE RESTRICT ON UPDATE CASCADE;

-- AddForeignKey
ALTER TABLE "partidas" ADD CONSTRAINT "partidas_lado_b_jogador1_id_fkey" FOREIGN KEY ("lado_b_jogador1_id") REFERENCES "atletas"("id") ON DELETE RESTRICT ON UPDATE CASCADE;

-- AddForeignKey
ALTER TABLE "partidas" ADD CONSTRAINT "partidas_lado_b_jogador2_id_fkey" FOREIGN KEY ("lado_b_jogador2_id") REFERENCES "atletas"("id") ON DELETE RESTRICT ON UPDATE CASCADE;

-- AddForeignKey
ALTER TABLE "substituicoes" ADD CONSTRAINT "substituicoes_grupo_id_fkey" FOREIGN KEY ("grupo_id") REFERENCES "grupos"("id") ON DELETE RESTRICT ON UPDATE CASCADE;

-- AddForeignKey
ALTER TABLE "substituicoes" ADD CONSTRAINT "substituicoes_atleta_ausente_id_fkey" FOREIGN KEY ("atleta_ausente_id") REFERENCES "atletas"("id") ON DELETE RESTRICT ON UPDATE CASCADE;

-- AddForeignKey
ALTER TABLE "movimentacoes" ADD CONSTRAINT "movimentacoes_membro_grupo_id_fkey" FOREIGN KEY ("membro_grupo_id") REFERENCES "membros_grupo"("id") ON DELETE RESTRICT ON UPDATE CASCADE;

-- AddForeignKey
ALTER TABLE "historico_ciclos" ADD CONSTRAINT "historico_ciclos_ciclo_id_fkey" FOREIGN KEY ("ciclo_id") REFERENCES "ciclos"("id") ON DELETE RESTRICT ON UPDATE CASCADE;

-- AddForeignKey
ALTER TABLE "historico_ciclos" ADD CONSTRAINT "historico_ciclos_atleta_id_fkey" FOREIGN KEY ("atleta_id") REFERENCES "atletas"("id") ON DELETE RESTRICT ON UPDATE CASCADE;
