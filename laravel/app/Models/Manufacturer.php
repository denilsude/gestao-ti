<?php

namespace App\Models;

use Illuminate\Database\Eloquent\Model;
use Illuminate\Database\Eloquent\Relations\HasMany;

class Manufacturer extends Model
{
    protected $fillable = ['name', 'contact_email', 'contact_phone', 'website', 'active'];
    protected $casts = ['active' => 'boolean'];

    public function equipments(): HasMany
    {
        return $this->hasMany(Equipment::class);
    }

    public function scopeActive($query)
    {
        return $query->where('active', true);
    }
}
