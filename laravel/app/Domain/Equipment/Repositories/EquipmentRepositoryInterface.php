<?php

namespace App\Domain\Equipment\Repositories;

use App\Domain\Equipment\Entities\Equipment;
use Illuminate\Pagination\LengthAwarePaginator;

interface EquipmentRepositoryInterface
{
    public function all(array $filters = []): LengthAwarePaginator;
    public function findById(int $id): ?Equipment;
    public function findByTombo(int $tombo): ?Equipment;
    public function create(Equipment $equipment): Equipment;
    public function update(int $id, Equipment $equipment): Equipment;
    public function delete(int $id): bool;
    public function existsByTombo(int $tombo, ?int $excludeId = null): bool;
    public function countByType(): array;
    public function countBySituation(): array;
    public function countByManufacturer(): array;
    public function recentlyAdded(int $limit = 5): array;
}
